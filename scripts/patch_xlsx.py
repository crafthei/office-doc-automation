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
"""Apply a spec to an Excel workbook through COM.

Excel's object model differs from the other two in ways that cost points when
missed, so each one is stated where it bites:

* ``centerContinuous`` is not a merge. A check asking for cross-column
  centring carries no merge range and wants ``HorizontalAlignment = 7`` on
  every cell. A check asking for merge-and-centre carries an F18 range and
  wants a real ``Merge()``. Getting these backwards scores zero while
  looking correct on screen, because the text still appears centred.
* Number formats are copied verbatim, with one repair. ``0.00_`` ends in a
  fill character that must be followed by the character to pad with; the
  package stores the format with the pad character lost and both engines
  reject it outright. Appending a space restores the intent and changes
  nothing visible.
* A theme colour stays a theme reference. Converting ``accent6`` to RGB pins
  one shade, and the platform may compare the theme slot, which resolves to
  different RGB values under different colour schemes.

Field meanings come from the field map, never from this file. The numbers
differ between platforms, and a hard-coded table silently verifies the wrong
thing after an upgrade.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import spec as specmod                                        # noqa: E402
from engine import (                                          # noqa: E402
    XL_ALIGN, XL_UNDERLINE, XL_VALIGN, document, rgb_int, session,
)


def normalise_number_format(code: str) -> str:
    """Repair the one malformation both engines reject.

    A trailing underscore is Excel's fill character and must be followed by
    the character to pad with. The package stores ``0.00_`` with that
    character lost, and both Excel and WPS refuse it. Appending a space
    restores the original intent: pad to the width of a space.
    """
    text = str(code)
    if text.endswith("_") and not text.endswith("__"):
        return text + " "
    return text


def _font_targets(ws, check: dict, fields: dict):
    merge = specmod.role(check, "merge", fields)
    if merge:
        return specmod.expand(str(merge))
    cell = specmod.cell_of(check, fields)
    return [cell] if cell else []


def _apply_font(ws, check: dict, fields: dict) -> list:
    targets = _font_targets(ws, check, fields)
    if not targets:
        return []

    rng = (ws.Range(targets[0]) if len(targets) == 1
           else ws.Range("%s:%s" % (targets[0], targets[-1])))
    font = rng.Font
    actions = []

    name = specmod.role(check, "font_name", fields)
    if name:
        # Excel needs only Name: unlike Word and PowerPoint it has no
        # separate slot for the East Asian font.
        font.Name = str(name)
        actions.append("font=%s" % name)

    size = specmod.role(check, "font_size", fields)
    if size:
        font.Size = float(size)
        actions.append("size=%s" % size)

    if specmod.truthy(specmod.role(check, "bold", fields)):
        font.Bold = True
        actions.append("bold")

    if specmod.truthy(specmod.role(check, "italic", fields)):
        font.Italic = True
        actions.append("italic")

    code = specmod.role(check, "underline_code", fields)
    if code and str(code) in ("1", "2", "4", "5"):
        font.Underline = {"1": XL_UNDERLINE["single"],
                          "2": XL_UNDERLINE["double"],
                          "4": XL_UNDERLINE["singleAccounting"],
                          "5": XL_UNDERLINE["doubleAccounting"]}[str(code)]
        actions.append("underlineCode=%s" % code)

    style = specmod.role(check, "underline_style", fields)
    if style and str(style).lower() in XL_UNDERLINE:
        font.Underline = XL_UNDERLINE[str(style).lower()]
        actions.append("underline=%s" % style)

    theme = specmod.role(check, "theme_color", fields)
    colour = specmod.role(check, "color", fields)
    if theme and str(theme).lower().startswith("accent"):
        index = int(str(theme).lower().replace("accent", "")) + 1
        font.ColorIndex = index
        actions.append("themeColor=%s" % theme)
    elif colour and len(str(colour)) >= 6:
        font.Color = rgb_int(str(colour))
        actions.append("color=%s" % colour)

    return actions


def _apply_align(ws, check: dict, fields: dict) -> list:
    merge = specmod.role(check, "merge", fields)
    actions = []

    if merge:
        cells = specmod.expand(str(merge))
        # F18 means the platform expects one merged cell. Aligning without
        # merging leaves them separate and the platform reports both the merge
        # list and the alignment as unanswered -- while the text on screen
        # looks perfectly centred.
        try:
            rng = ws.Range(str(merge))
            if not rng.MergeCells:
                rng.Merge()
                actions.append("merge %s" % merge)
        except Exception as exc:       # noqa: BLE001
            actions.append("SKIP merge %s (%s)" % (merge, str(exc)[:40]))
    else:
        cell = specmod.cell_of(check, fields)
        cells = [cell] if cell else []

    if not cells:
        return actions

    horizontal = specmod.role(check, "align", fields)
    vertical = specmod.role(check, "valign", fields)

    # Set the whole span at once. Touching a single cell inside a merged
    # block raises "cannot set HorizontalAlignment", and the platform reads
    # the merged anchor anyway.
    span = ("%s:%s" % (cells[0], cells[-1]) if len(cells) > 1 else cells[0])
    rng = ws.Range(span)
    if horizontal and str(horizontal) in XL_ALIGN:
        rng.HorizontalAlignment = XL_ALIGN[str(horizontal)]
        actions.append("%s h=%s" % (span, horizontal))
    if vertical and str(vertical) in XL_VALIGN:
        rng.VerticalAlignment = XL_VALIGN[str(vertical)]
        actions.append("%s v=%s" % (span, vertical))
    return actions


def _apply_number_format(ws, check: dict, fields: dict) -> list:
    cell = specmod.cell_of(check, fields)
    fmt = specmod.role(check, "number_format", fields)
    if not cell or not fmt:
        return []
    try:
        ws.Range(cell).NumberFormat = normalise_number_format(fmt)
        return ["%s fmt=%s" % (cell, fmt)]
    except Exception as exc:           # noqa: BLE001
        # A cell inside a merged block refuses NumberFormat just as it
        # refuses alignment. Report it instead of aborting the batch: one
        # unreachable cell must not cost the other twenty.
        return ["SKIP %s fmt=%s (%s)" % (cell, fmt, str(exc)[:40])]


def _apply_text(ws, check: dict, fields: dict) -> list:
    text = specmod.role(check, "text", fields)
    cell = specmod.cell_of(check, fields)
    if text is None or not cell:
        return []
    ws.Range(cell).Value2 = text
    return ["%s := %r" % (cell, text)]


HANDLERS = {
    "FONT": _apply_font,
    "ALIGN": _apply_align,
    "NUMFMT": _apply_number_format,
}


def apply_check(ws, check: dict, fields: dict) -> list:
    kind = str(specmod.role(check, "kind", fields) or "").upper()
    actions = []
    handler = HANDLERS.get(kind)
    if handler:
        actions += handler(ws, check, fields)
    actions += _apply_text(ws, check, fields)
    return actions


def apply_spec(path: str, paper: dict, fields: dict = None, engine: str = "auto",
               app=None, dry: bool = False, kind: str = None) -> dict:
    fields = fields or specmod.DEFAULT_FIELDS["excel"]
    log = []

    def run(wb):
        by_sheet = {}
        for check in paper.get("checks", []):
            sheet = specmod.role(check, "sheet", fields) or wb.Worksheets(1).Name
            by_sheet.setdefault(str(sheet), []).append(check)

        for sheet_name, checks in by_sheet.items():
            try:
                ws = wb.Worksheets(sheet_name)
            except Exception:          # noqa: BLE001
                ws = wb.Worksheets(1)
            for check in checks:
                actions = apply_check(ws, check, fields)
                if actions:
                    log.append({"index": check.get("index"),
                                "target": str(check.get("target", ""))[:40],
                                "actions": actions})
        if not dry:
            wb.Save()

    if dry:
        with document("excel", path, engine=engine, app=app,
                      readonly=True) as wb:
            run(wb)
    else:
        with document("excel", path, engine=engine, app=app,
                      kind=kind) as wb:
            run(wb)
    return {"path": path, "qid": paper.get("qid"), "applied": log}


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("spec", help="spec.json from decode.py")
    ap.add_argument("workbook", help="the .xlsx to patch")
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

    fields = specmod.field_map("excel", args.field_map)
    result = apply_spec(args.workbook, paper, fields, engine=args.engine,
                        dry=args.dry_run)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
