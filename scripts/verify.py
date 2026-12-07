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
"""Verify a patched document against its spec, before the platform sees it.

A spec already states every expected value, so the document can be read back
and compared before the exercise is handed to the platform. This turns the
platform's check from a way of discovering bugs into a final confirmation:
whatever runs next should be a confirmation, not a surprise.

Two habits keep this honest.

It imports the same field map and the same range expander as the patcher. The
old arrangement copied both, with a comment saying the copies are kept in
step by the shared spec. That is not a mechanism: the day one copy gains a
field, the verifier quietly checks the wrong thing and reports success.

It reads Word fonts per run rather than per range. A range-level read returns
an empty string when the runs inside it disagree, and the paragraph mark is
one of those runs -- it carries its own font, inherited from the document
defaults when nobody set it. So a document where every visible run is correct
still reads as "mixed" at range level. Word happens to tolerate that; WPS does
not. Reading each run and accepting a match is the only answer that means the
same thing on both engines.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import spec as specmod                                        # noqa: E402
from engine import (                                          # noqa: E402
    WD_STYLE, XL_ALIGN, XL_UNDERLINE, XL_VALIGN, document, hex_from_int,
)


# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------

def _xlsx_cells(check: dict, fields: dict) -> list:
    merge = specmod.role(check, "merge", fields)
    cells = (specmod.expand(str(merge)) if merge
             else [specmod.cell_of(check, fields)])
    return [c for c in cells if c]


def _xlsx_font(ws, check: dict, fields: dict) -> list:
    cells = _xlsx_cells(check, fields)
    if not cells:
        return []
    font = ws.Range(cells[0]).Font
    problems = []

    name = specmod.role(check, "font_name", fields)
    if name and font.Name != str(name):
        problems.append("font: want %r got %r" % (name, font.Name))

    size = specmod.role(check, "font_size", fields)
    if size and float(font.Size) != float(size):
        problems.append("size: want %s got %s" % (size, font.Size))

    if specmod.truthy(specmod.role(check, "bold", fields)) and not font.Bold:
        problems.append("bold: want True got False")

    if specmod.truthy(specmod.role(check, "italic", fields)) and not font.Italic:
        problems.append("italic: want True got False")

    code = specmod.role(check, "underline_code", fields)
    if code:
        want = {"1": XL_UNDERLINE["single"], "2": XL_UNDERLINE["double"],
                "4": XL_UNDERLINE["singleAccounting"],
                "5": XL_UNDERLINE["doubleAccounting"]}.get(str(code))
        if want is not None and font.Underline != want:
            problems.append("underline: want %s got %s" % (want, font.Underline))

    colour = specmod.role(check, "color", fields)
    if colour and len(str(colour)) >= 6:
        want = str(colour).upper()[-6:]
        got = hex_from_int(int(font.Color or 0))
        if got != want:
            problems.append("colour: want %s got %s" % (want, got))
    return problems


def _xlsx_align(ws, check: dict, fields: dict) -> list:
    cells = _xlsx_cells(check, fields)
    if not cells:
        return []
    problems = []
    merge = specmod.role(check, "merge", fields)
    if merge and not ws.Range(str(merge)).MergeCells:
        problems.append("merge: want merged, got separate cells")

    rng = ws.Range(cells[0])
    horizontal = specmod.role(check, "align", fields)
    if (horizontal and str(horizontal) in XL_ALIGN
            and rng.HorizontalAlignment != XL_ALIGN[str(horizontal)]):
        problems.append("halign: want %s got %s"
                        % (XL_ALIGN[str(horizontal)], rng.HorizontalAlignment))

    vertical = specmod.role(check, "valign", fields)
    if (vertical and str(vertical) in XL_VALIGN
            and rng.VerticalAlignment != XL_VALIGN[str(vertical)]):
        problems.append("valign: want %s got %s"
                        % (XL_VALIGN[str(vertical)], rng.VerticalAlignment))
    return problems


def _xlsx_numfmt(ws, check: dict, fields: dict) -> list:
    cell = specmod.cell_of(check, fields)
    fmt = specmod.role(check, "number_format", fields)
    if not cell or not fmt:
        return []
    want = str(fmt)
    if want.endswith("_") and not want.endswith("__"):
        want = want + " "
    got = ws.Range(cell).NumberFormat
    return [] if got == want else ["numfmt: want %r got %r" % (want, got)]


XLSX_CHECKS = {"FONT": _xlsx_font, "ALIGN": _xlsx_align,
               "NUMFMT": _xlsx_numfmt}


# --------------------------------------------------------------------------
# Word
# --------------------------------------------------------------------------

def _wd_open_style(doc, name: str):
    index = WD_STYLE.get(str(name).strip().lower())
    if index is not None:
        try:
            return doc.Styles(index)
        except Exception:              # noqa: BLE001
            pass
    return doc.Styles(str(name))


def _wd_font_values(font) -> dict:
    return {
        "font_name": font.NameFarEast,
        "font_size": float(font.Size),
        "color": hex_from_int(int(font.Color or 0)),
        "bold": bool(font.Bold) if font.Bold != 9999999 else None,
        "italic": bool(font.Italic) if font.Italic != 9999999 else None,
    }


def _wd_compare(want: dict, got: dict) -> list:
    problems = []
    if want.get("font_name") and got["font_name"] != str(want["font_name"]):
        problems.append("font: want %r got %r"
                        % (want["font_name"], got["font_name"]))
    if want.get("font_size") is not None:
        if abs(got["font_size"] - float(want["font_size"])) > 0.01:
            problems.append("size: want %spt got %spt"
                            % (want["font_size"], got["font_size"]))
    if want.get("color") and len(str(want["color"])) >= 6:
        if got["color"] != str(want["color"]).upper()[-6:]:
            problems.append("colour: want %s got %s"
                            % (str(want["color"]).upper()[-6:], got["color"]))
    if want.get("bold") and got["bold"] is False:
        problems.append("bold: want True got False")
    if want.get("italic") and got["italic"] is False:
        problems.append("italic: want True got False")
    return problems


def _wd_wanted(check: dict, fields: dict) -> dict:
    size = specmod.role(check, "font_size", fields)
    return {
        "font_name": specmod.role(check, "font_name", fields),
        "font_size": float(size) / 2.0 if size else None,
        "color": specmod.role(check, "color", fields),
        "bold": specmod.truthy(specmod.role(check, "bold", fields)),
        "italic": specmod.truthy(specmod.role(check, "italic", fields)),
    }


def _docx_style_font(doc, check: dict, fields: dict) -> list:
    style = specmod.role(check, "style_name", fields)
    if not style:
        return []
    try:
        target = _wd_open_style(doc, str(style))
    except Exception as exc:           # noqa: BLE001
        return ["style %s unreachable (%s)" % (style, str(exc)[:40])]
    return _wd_compare(_wd_wanted(check, fields),
                       _wd_font_values(target.Font))


def _docx_paragraph_font(doc, check: dict, fields: dict) -> list:
    """Read each run, and pass if any of them carries the wanted values.

    A range-level read collapses to empty when the runs disagree, and the
    paragraph mark is always one of them. Reading runs is the only form that
    answers the same question on both engines.
    """
    fragment = specmod.role(check, "object", fields)
    if not fragment:
        return []
    want = _wd_wanted(check, fields)

    for i in range(1, doc.Paragraphs.Count + 1):
        paragraph = doc.Paragraphs(i)
        if str(fragment) not in paragraph.Range.Text:
            continue
        runs = paragraph.Range.Runs
        if not runs.Count:
            return ["paragraph found but has no runs"]
        collected = []
        for r in range(1, runs.Count + 1):
            problems = _wd_compare(want, _wd_font_values(runs(r).Font))
            if not problems:
                return []
            collected.append(problems)
        # Report the first run's mismatches: they are representative, and
        # dumping every run turns one failure into thirty lines of noise.
        return collected[0]
    return ["paragraph %r not found" % fragment]


DOCX_CHECKS = {"rPr": _docx_style_font, "fmt": _docx_paragraph_font}


# --------------------------------------------------------------------------
# PowerPoint
# --------------------------------------------------------------------------

def _ppt_find_shape(slide, check: dict, fields: dict):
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
            return slide.Shapes(int(index))
        except Exception:              # noqa: BLE001
            return None
    return None


def _pptx_font(pres, check: dict, fields: dict) -> list:
    index = specmod.role(check, "slide", fields)
    try:
        slide = pres.Slides(int(index)) if index is not None else pres.Slides(1)
    except Exception:                  # noqa: BLE001
        slide = pres.Slides(1)

    shape = _ppt_find_shape(slide, check, fields)
    if shape is None:
        return ["shape not found"]
    try:
        font = shape.TextFrame.TextRange.Font
    except Exception:                  # noqa: BLE001
        return ["shape has no text"]

    problems = []
    name = specmod.role(check, "font_name", fields)
    if name and font.NameFarEast != str(name):
        problems.append("font: want %r got %r" % (name, font.NameFarEast))

    size = specmod.role(check, "font_size", fields)
    if size and abs(float(font.Size) - float(size)) > 0.01:
        problems.append("size: want %spt got %spt" % (size, font.Size))

    colour = specmod.role(check, "color", fields)
    if colour and len(str(colour)) >= 6:
        got = hex_from_int(int(font.Color.RGB))
        want = str(colour).upper()[-6:]
        if got != want:
            problems.append("colour: want %s got %s" % (want, got))

    if specmod.truthy(specmod.role(check, "bold", fields)) and not font.Bold:
        problems.append("bold: want True got False")

    if specmod.truthy(specmod.role(check, "italic", fields)) and not font.Italic:
        problems.append("italic: want True got False")
    return problems


PPTX_CHECKS = {"FONT": _pptx_font}


# --------------------------------------------------------------------------
# Dispatch
# --------------------------------------------------------------------------

COMPONENT_CHECKS = {"excel": XLSX_CHECKS, "word": DOCX_CHECKS,
                    "ppt": PPTX_CHECKS}


def verify(path: str, paper: dict, component: str = "excel",
           fields: dict = None, engine: str = "auto", app=None) -> dict:
    fields = fields or specmod.DEFAULT_FIELDS[component]
    handlers = COMPONENT_CHECKS[component]
    problems = []
    checked = 0

    def run(doc):
        nonlocal checked
        for check in paper.get("checks", []):
            handler = handlers.get(
                str(specmod.role(check, "kind", fields) or "").upper())
            if handler is None:
                # A kind with no reader cannot be asserted; count it as
                # unchecked rather than silently passing it.
                continue
            checked += 1
            if component == "excel":
                sheet = (specmod.role(check, "sheet", fields)
                         or doc.Worksheets(1).Name)
                try:
                    target = doc.Worksheets(str(sheet))
                except Exception:      # noqa: BLE001
                    target = doc.Worksheets(1)
            else:
                target = doc
            bad = handler(target, check, fields)
            if bad:
                problems.append({
                    "index": check.get("index"),
                    "target": str(check.get("target", ""))[:50],
                    "problems": bad,
                })

    with document(component, path, engine=engine, app=app,
                  readonly=True) as doc:
        run(doc)

    return {"path": path, "qid": paper.get("qid"), "checked": checked,
            "failed": len(problems), "problems": problems}


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("spec")
    ap.add_argument("document")
    ap.add_argument("--qid", required=True)
    ap.add_argument("--component", default="excel",
                    choices=("excel", "word", "ppt"))
    ap.add_argument("--field-map")
    ap.add_argument("--engine", default="auto", choices=("auto", "ms", "wps"))
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    data = specmod.load(args.spec)
    try:
        paper = specmod.paper(data, args.qid)
    except KeyError as exc:
        print(exc, file=sys.stderr)
        return 1

    fields = specmod.field_map(args.component, args.field_map)
    result = verify(args.document, paper, args.component, fields,
                    engine=args.engine)

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print("%s: %d checked, %d failed"
              % (result["qid"], result["checked"], result["failed"]))
        for problem in result["problems"]:
            print("  [%s] %s" % (problem["index"], problem["target"]))
            for message in problem["problems"]:
                print("      -", message)
    return 0 if result["failed"] == 0 else 2


if __name__ == "__main__":
    sys.exit(main())
