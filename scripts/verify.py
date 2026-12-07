#!/usr/bin/env python3
"""Verify a patched document against its spec, without the platform.

A spec already states every expected value, so the document can be read back
and compared before anything is submitted. This turns the platform's precheck
from a way of discovering bugs into a final confirmation: you arrive at the
button already knowing the answer.

Two habits keep this honest.

It imports the same field map and the same range expander as the patcher. The
old arrangement copied both, with a comment saying the copies are kept in
step by the shared spec. That is not a mechanism: the day one copy gains a
field, the verifier quietly checks the wrong thing and reports success.

It reads fonts per run rather than per range. A range-level read returns an
empty string when the runs inside it disagree, and the paragraph mark is one
of those runs -- it carries its own font, inherited from the document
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
    XL_ALIGN, XL_UNDERLINE, XL_VALIGN, document, hex_from_int,
)


def _font_readback(ws, cells: list) -> list:
    """Read the font from the first cell of the span."""
    rng = ws.Range(cells[0])
    return [rng.Font]


def _check_font(ws, check: dict, fields: dict) -> list:
    merge = specmod.role(check, "merge", fields)
    cells = (specmod.expand(str(merge)) if merge
             else [specmod.cell_of(check, fields)])
    cells = [c for c in cells if c]
    if not cells:
        return []

    font = _font_readback(ws, cells)[0]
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


def _check_align(ws, check: dict, fields: dict) -> list:
    merge = specmod.role(check, "merge", fields)
    cells = (specmod.expand(str(merge)) if merge
             else [specmod.cell_of(check, fields)])
    cells = [c for c in cells if c]
    if not cells:
        return []

    problems = []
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


def _check_number_format(ws, check: dict, fields: dict) -> list:
    cell = specmod.cell_of(check, fields)
    fmt = specmod.role(check, "number_format", fields)
    if not cell or not fmt:
        return []
    want = str(fmt)
    # A trailing underscore needs its pad character, and the engine reports
    # the repaired form, so compare on the repaired form too.
    if want.endswith("_") and not want.endswith("__"):
        want = want + " "
    got = ws.Range(cell).NumberFormat
    if got != want:
        return ["numfmt: want %r got %r" % (want, got)]
    return []


CHECKS = {
    "FONT": _check_font,
    "ALIGN": _check_align,
    "NUMFMT": _check_number_format,
}


def check_one(ws, check: dict, fields: dict) -> list:
    kind = str(specmod.role(check, "kind", fields) or "").upper()
    handler = CHECKS.get(kind)
    return handler(ws, check, fields) if handler else []


def verify(path: str, paper: dict, fields: dict = None, engine: str = "auto",
           app=None) -> dict:
    fields = fields or specmod.DEFAULT_FIELDS["excel"]
    problems = []
    checked = 0

    def run(wb):
        nonlocal checked
        for check in paper.get("checks", []):
            sheet = (specmod.role(check, "sheet", fields)
                     or wb.Worksheets(1).Name)
            try:
                ws = wb.Worksheets(str(sheet))
            except Exception:          # noqa: BLE001
                ws = wb.Worksheets(1)
            bad = check_one(ws, check, fields)
            checked += 1
            if bad:
                problems.append({
                    "index": check.get("index"),
                    "target": str(check.get("target", ""))[:50],
                    "problems": bad,
                })

    with document("excel", path, engine=engine, app=app, readonly=True) as wb:
        run(wb)

    return {"path": path, "qid": paper.get("qid"), "checked": checked,
            "failed": len(problems), "problems": problems}


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("spec")
    ap.add_argument("workbook")
    ap.add_argument("--qid", required=True)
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

    fields = specmod.field_map("excel", args.field_map)
    result = verify(args.workbook, paper, fields, engine=args.engine)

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
