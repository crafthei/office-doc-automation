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
"""Apply a spec to a PowerPoint deck through COM.

Three differences from the other components, each of which silently produces
the wrong file rather than an error:

* Font size is hundredths of a point in the file but points at the COM
  boundary. Setting 18 writes ``sz="1800"``. A shared helper that multiplied
  here as well produced ``sz="280000"``, which renders as an absurd size.
* The font colour is reached through ``Font.Color.RGB``, not ``Font.Color``
  as in Excel and Word. The integer encoding is the same.
* Chinese and Latin fonts are again separate slots, and again both must be
  set: ``NameFarEast`` and ``NameAscii``.

Two limitations are reported rather than worked around:

* ``Font.Underline`` accepts every enum value and writes ``u="sng"``
  regardless. Values 1 through 5 were each saved to a separate file and the
  XML inspected: all five produced a single underline. **This is not a WPS
  weakness** -- Microsoft PowerPoint behaves identically. The style cannot be
  set through COM on either engine, so it is reported unsupported instead of
  a single line being passed off as a double one.
* ``Shapes.AddChart`` and ``AddChart2`` fail with `E_FAIL` on both engines,
  on a fresh deck as well as an existing one. Charts have to come from
  elsewhere.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import spec as specmod                                        # noqa: E402
from engine import document, rgb_int, supports                # noqa: E402

PP_ALIGN = {"left": 1, "center": 2, "right": 3, "justify": 4}


def find_shape(slide, check: dict, fields: dict):
    """Return the shape a check names, by text fragment then by index."""
    fragment = specmod.role(check, "text", fields)
    if fragment:
        for i in range(1, slide.Shapes.Count + 1):
            shape = slide.Shapes(i)
            try:
                if (shape.HasTextFrame
                        and str(fragment) in shape.TextFrame.TextRange.Text):
                    return shape
            except Exception:          # noqa: BLE001
                continue
    index = specmod.role(check, "shape", fields)
    if index is not None:
        try:
            n = int(index)
            if 1 <= n <= slide.Shapes.Count:
                return slide.Shapes(n)
        except (TypeError, ValueError):
            pass
    return None


def apply_check(pres, check: dict, fields: dict, engine: str) -> list:
    index = specmod.role(check, "slide", fields)
    try:
        slide = pres.Slides(int(index)) if index is not None else pres.Slides(1)
    except Exception:                  # noqa: BLE001
        slide = pres.Slides(1)

    shape = find_shape(slide, check, fields)
    if shape is None:
        return ["SKIP shape not found"]
    try:
        text_range = shape.TextFrame.TextRange
    except Exception:                  # noqa: BLE001
        return ["SKIP shape has no text"]

    actions = []
    font = text_range.Font

    name = specmod.role(check, "font_name", fields)
    if name:
        font.NameFarEast = str(name)
        font.NameAscii = str(name)
        actions.append("font=%s" % name)

    size = specmod.role(check, "font_size", fields)
    if size:
        # Points straight through: COM performs the hundredths conversion.
        font.Size = float(size)
        actions.append("size=%spt" % size)

    if specmod.truthy(specmod.role(check, "bold", fields)):
        font.Bold = -1
        actions.append("bold")

    if specmod.truthy(specmod.role(check, "italic", fields)):
        font.Italic = -1
        actions.append("italic")

    colour = specmod.role(check, "color", fields)
    if colour and len(str(colour)) >= 6:
        font.Color.RGB = rgb_int(str(colour))
        actions.append("color=%s" % colour)

    underline = specmod.role(check, "underline_code", fields)
    if underline:
        if supports("ppt", "underline_style", engine):
            font.Underline = 4
            actions.append("underline")
        else:
            actions.append(
                "UNSUPPORTED underline style (both engines write a single "
                "line for every value; the style cannot be set through COM)")

    align = specmod.role(check, "align", fields)
    if align and str(align).lower() in PP_ALIGN:
        # ParagraphFormat on the TextRange accepts the assignment and writes
        # nothing; the shape's TextFrame is what reaches <a:pPr algn="...">.
        shape.TextFrame.TextRange.ParagraphFormat.Alignment = \
            PP_ALIGN[str(align).lower()]
        actions.append("align=%s" % align)

    return actions


def apply_spec(path: str, paper: dict, fields: dict = None,
               engine: str = "auto", app=None, dry: bool = False,
               kind: str = None) -> dict:
    fields = fields or specmod.DEFAULT_FIELDS["ppt"]
    log = []

    def run(pres):
        for check in paper.get("checks", []):
            actions = apply_check(pres, check, fields, kind or engine)
            if actions:
                log.append({"index": check.get("index"),
                            "target": str(check.get("target", ""))[:40],
                            "actions": actions})
        # No explicit save: the document context manager owns the PowerPoint
        # save sequence, which differs between engines. Saving here as well
        # fails with "file in use" on Microsoft PowerPoint.

    with document("ppt", path, engine=engine, app=app, readonly=dry,
                  kind=kind) as pres:
        run(pres)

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
    ap.add_argument("deck")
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

    fields = specmod.field_map("ppt", args.field_map)
    print(json.dumps(apply_spec(args.deck, paper, fields,
                                engine=args.engine, dry=args.dry_run),
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
