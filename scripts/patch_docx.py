#!/usr/bin/env python3
# Copyright 2026 The office-doc-automation Authors
#
# Licensed under the Apache License, Version 2.0 (the "License");
# you may not use this file except in compliance with the License.
# You may obtain a copy of the License at
#
#     http://www.apache.org/licenses/LICENSE-2.0
#
# Unless required by applicable law or agreed to in writing, software
# distributed under the License is distributed on an "AS IS" BASIS,
# WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
# See the License for the specific language governing permissions and
# limitations under the License.
"""Apply a spec to a Word document through COM.

Word differs from Excel in ways that matter, and the differences are the
reason this file is separate:

* Chinese and Latin fonts live in separate slots. ``Font.Name`` writes only
  the Latin one, so Chinese text keeps its old font while the dialog shows
  the new one -- and the screen looks right. ``NameFarEast`` is what reaches
  Chinese text, and reading ``Name`` back will not reveal the mistake.
* A spec names a paragraph by a text fragment, not by index, because
  inserting one paragraph shifts every index after it.
* ``F8`` is a half-point count: 28 means 14 pt. That is the package's
  convention, not COM's; COM takes points.
* Styles must be reached by built-in index, not by name. On a localised
  install ``Styles("Title")`` fails, and on an English one
  ``Styles("标题")`` fails -- on **both** engines. The negative
  ``WdBuiltinStyle`` indices behave identically everywhere, so they are the
  primary path and a name is only a fallback.

Not every kind is implemented. Shapes, footnotes and page-number fields need
detail the spec does not carry, so those report ``UNSUPPORTED`` rather than a
silent success. A run that claims to have done them would be worse than one
that says it did not.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import spec as specmod                                        # noqa: E402
from engine import WD_ALIGN, WD_STYLE, document, rgb_int      # noqa: E402


def open_style(doc, name: str):
    """Return a style by built-in index, falling back to the given name.

    The index lookup goes first on purpose. Names are localised, and a name
    that works on this machine is exactly the name that fails on the next
    one, on either engine.
    """
    key = str(name).strip().lower()
    index = WD_STYLE.get(key)
    if index is not None:
        try:
            return doc.Styles(index)
        except Exception:              # noqa: BLE001
            pass
    for candidate in (name, str(name).replace(" ", "")):
        try:
            return doc.Styles(candidate)
        except Exception:              # noqa: BLE001
            continue
    raise KeyError(name)


def half_points_to_pt(value) -> float:
    return float(value) / 2.0


def find_paragraph(doc, check: dict, fields: dict):
    """Locate a paragraph by text fragment, then by style."""
    fragment = specmod.role(check, "object", fields)
    if not fragment:
        return None
    fragment = str(fragment)
    for i in range(1, doc.Paragraphs.Count + 1):
        paragraph = doc.Paragraphs(i)
        if fragment in paragraph.Range.Text:
            return paragraph
    try:
        return open_style(doc, fragment)
    except Exception:                  # noqa: BLE001
        return None


def _set_font(font, check: dict, fields: dict, actions: list,
              prefix: str = "") -> None:
    name = specmod.role(check, "font_name", fields)
    if name:
        # Both slots, always. Setting only Name leaves Chinese text in its
        # old font while the font dialog reports the new one.
        font.NameFarEast = str(name)
        font.NameAscii = str(name)
        actions.append("%sfont=%s" % (prefix, name))

    size = specmod.role(check, "font_size", fields)
    if size:
        font.Size = half_points_to_pt(size)
        actions.append("%ssize=%spt" % (prefix, half_points_to_pt(size)))

    colour = specmod.role(check, "color", fields)
    if colour and len(str(colour)) >= 6:
        font.Color = rgb_int(str(colour))
        actions.append("%scolor=%s" % (prefix, colour))

    if specmod.truthy(specmod.role(check, "bold", fields)):
        font.Bold = True
        actions.append("%sbold" % prefix)

    if specmod.truthy(specmod.role(check, "italic", fields)):
        font.Italic = True
        actions.append("%sitalic" % prefix)


def apply_check(doc, check: dict, fields: dict) -> list:
    kind = str(specmod.role(check, "kind", fields) or "").strip()
    actions = []

    if kind == "pPr":
        style = specmod.role(check, "style_name", fields)
        align = specmod.role(check, "align", fields)
        if style and align and str(align).lower() in WD_ALIGN:
            try:
                open_style(doc, str(style)).ParagraphFormat.Alignment = \
                    WD_ALIGN[str(align).lower()]
                actions.append("style %s align=%s" % (style, align))
            except Exception as exc:   # noqa: BLE001
                actions.append("SKIP style %s (%s)" % (style, str(exc)[:40]))
        return actions

    if kind == "hpPr":
        fragment = specmod.role(check, "object", fields)
        align = specmod.role(check, "align", fields)
        if align and str(align).lower() in WD_ALIGN:
            target = None
            for section in doc.Sections:
                for part in (section.Headers(1), section.Footers(1)):
                    if fragment and str(fragment) in part.Range.Text:
                        target = part.Range
                        break
                if target is not None:
                    break
            if target is None:
                return ["SKIP header target not found"]
            target.ParagraphFormat.Alignment = WD_ALIGN[str(align).lower()]
            actions.append("header align=%s" % align)
        return actions

    if kind == "rPr":
        style = specmod.role(check, "style_name", fields)
        if not style:
            return actions
        try:
            target = open_style(doc, str(style))
        except Exception as exc:       # noqa: BLE001
            return ["SKIP style %s (%s)" % (style, str(exc)[:40])]
        _set_font(target.Font, check, fields, actions, "style %s " % style)
        return actions

    if kind == "fmt":
        paragraph = find_paragraph(doc, check, fields)
        if paragraph is None:
            return ["SKIP paragraph not found"]
        try:
            paragraph.Range.ListFormat.ApplyBulletDefault()
            actions.append("bullet default")
        except Exception as exc:       # noqa: BLE001
            actions.append("SKIP bullet (%s)" % str(exc)[:40])
        for role, label in (("symbol_font", "bullet font"),
                            ("color", "bullet color")):
            value = specmod.role(check, role, fields)
            if value:
                actions.append("%s=%s (needs manual confirm)" % (label, value))
        return actions

    if kind:
        return ["UNSUPPORTED kind=%s (needs manual work)" % kind]
    return actions


def apply_spec(path: str, paper: dict, fields: dict = None,
               engine: str = "auto", app=None, dry: bool = False,
               kind: str = None) -> dict:
    fields = fields or specmod.DEFAULT_FIELDS["word"]
    log = []

    def run(doc):
        for check in paper.get("checks", []):
            actions = apply_check(doc, check, fields)
            if actions:
                log.append({"index": check.get("index"),
                            "target": str(check.get("target", ""))[:40],
                            "actions": actions})
        if not dry:
            doc.Saved = False

    with document("word", path, engine=engine, app=app, readonly=dry,
                  kind=kind) as doc:
        run(doc)

    unsupported = sum(1 for entry in log for action in entry["actions"]
                      if action.startswith("UNSUPPORTED"))
    return {"path": path, "qid": paper.get("qid"), "applied": log,
            "unsupported": unsupported}


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("spec")
    ap.add_argument("document")
    ap.add_argument("--qid", required=True)
    ap.add_argument("--field-map")
    ap.add_argument("--engine", default="auto", choices=("auto", "ms", "wps"))
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    data = specmod.load(args.spec)
    try:
        paper = specmod.paper(data, args.qid)
    except KeyError as exc:
        print(exc, file=sys.stderr)
        return 1

    fields = specmod.field_map("word", args.field_map)
    print(json.dumps(apply_spec(args.document, paper, fields,
                                engine=args.engine, dry=args.dry_run),
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
