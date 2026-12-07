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
"""End-to-end check: build a fixture, patch it, verify it, then look at the bytes.

This deliberately does not ship binary fixtures. A committed .xlsx carries
whatever was in it when it was made, and a repository that only exists to
show how a document is edited should not accumulate somebody's documents. The
fixture is built at run time, so the test is also honest about what it
depends on: a working engine.

The last stage is the one that matters. Patching and verifying both go
through COM, so both can agree while the saved package is wrong -- a library
that rewrites the package can drop a part, and every check still passes in
memory. Only the bytes know.
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import spec as specmod                                        # noqa: E402
from engine import document, identify, rgb_int, session       # noqa: E402
import patch_xlsx                                             # noqa: E402
import verify                                                 # noqa: E402

FIXTURE_SHEET = "Sheet1"
FIXTURE_VALUES = [
    ("A1", "标题"),
    ("A2", "第二行"),
    ("B2", "1234.5"),
    ("C2", "0.125"),
]

# A spec written by hand rather than decoded from a package: the point is to
# exercise the patch and verify path, and a hand-written spec states its own
# expectations instead of inheriting whatever a package happened to contain.
FIXTURE_SPEC = {
    "package": "<generated>",
    "papers": [{
        "qid": "SELFTEST",
        "task_text": ["synthetic fixture"],
        "checks": [
            {"index": 1, "target": "A1",
             "fields": {"F15": "FONT", "F3": "A1", "F16": "微软雅黑",
                        "F22": "18", "F11": "1", "F14": "0070C0"}},
            {"index": 2, "target": "A1:C1",
             "fields": {"F15": "ALIGN", "F14": "centerContinuous"}},
            {"index": 3, "target": "A2",
             "fields": {"F15": "ALIGN", "F18": "A2:B2", "F14": "center"}},
            {"index": 4, "target": "B2",
             "fields": {"F15": "NUMFMT", "F3": "B2", "F14": "0.00_"}},
            {"index": 5, "target": "C2",
             "fields": {"F15": "NUMFMT", "F3": "C2", "F14": "0.00%"}},
        ],
    }],
}


def build_fixture(path: str, engine: str) -> None:
    """Create a small workbook with values already in it."""
    with session("excel", engine=engine) as app:
        wb = app.Workbooks.Add()
        ws = wb.Worksheets(1)
        ws.Name = FIXTURE_SHEET
        for cell, value in FIXTURE_VALUES:
            if value.replace(".", "", 1).replace("-", "", 1).isdigit():
                ws.Range(cell).Value2 = float(value)
            else:
                ws.Range(cell).Value2 = value
        # A5 is deliberately left empty so the merge check has room.
        wb.SaveAs(path)
        wb.Close(SaveChanges=False)


def package_parts(path: str) -> list:
    with zipfile.ZipFile(path) as zf:
        return sorted(n for n in zf.namelist() if not n.endswith("/"))


RESULTS = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, ok, detail))
    print("  %s  %s%s" % ("PASS" if ok else "FAIL", name,
                         "" if not detail else "  (%s)" % detail))


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--engine", default="auto", choices=("auto", "ms", "wps"))
    ap.add_argument("--keep", action="store_true",
                    help="keep the temporary directory")
    args = ap.parse_args()

    tmp = tempfile.mkdtemp(prefix="oda-selftest-")
    book = os.path.join(tmp, "fixture.xlsx")
    spec_path = os.path.join(tmp, "spec.json")

    try:
        print("engine:")
        build_fixture(book, args.engine)
        with session("excel", engine=args.engine) as app:
            info = identify(app)
        print("  using %s (%s)" % (info["engine"], info["evidence"].get("Path")))
        check("fixture built", os.path.isfile(book))

        before = package_parts(book)
        with open(spec_path, "w", encoding="utf-8") as fh:
            json.dump(FIXTURE_SPEC, fh, ensure_ascii=False)

        print("patch:")
        fields = specmod.field_map("excel")
        paper = FIXTURE_SPEC["papers"][0]
        result = patch_xlsx.apply_spec(book, paper, fields, engine=args.engine)
        check("patch produced actions", len(result["applied"]) >= 5,
              "%d checks touched" % len(result["applied"]))

        print("verify:")
        report = verify.verify(book, paper, "excel", fields,
                               engine=args.engine)
        check("every check passes", report["failed"] == 0,
              "%d checked, %d failed"
              % (report["checked"], report["failed"]))
        for problem in report["problems"]:
            print("       [%s] %s: %s" % (problem["index"],
                                          problem["target"],
                                          "; ".join(problem["problems"])))

        print("package:")
        after = package_parts(book)
        check("no part was dropped", [p for p in before if p not in after] == [],
              "before %d, after %d" % (len(before), len(after)))
        check("sharedStrings preserved", "xl/sharedStrings.xml" in after)
        with zipfile.ZipFile(book) as zf:
            sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8",
                                                                  "replace")
        check("strings still shared", 't="s"' in sheet_xml,
              "inline strings would mean the package was rewritten")
        check("no inlineStr", "inlineStr" not in sheet_xml)

        # A test that only ever passes proves nothing. Break one value on
        # purpose and confirm the verifier notices: if it does not, every
        # green result above is worthless.
        print("negative control:")
        with session("excel", engine=args.engine) as app:
            with document("excel", book, app=app,
                          kind=identify(app)["engine"]) as wb:
                wb.Worksheets(1).Range("A1").Font.Size = 9
        broken = verify.verify(book, paper, "excel", fields,
                               engine=args.engine)
        caught = any("size" in msg for p in broken["problems"]
                     for msg in p["problems"])
        check("verifier catches a wrong value", caught,
              "size was changed to 9 behind its back")

    finally:
        if args.keep:
            print("kept:", tmp)
        else:
            shutil.rmtree(tmp, ignore_errors=True)

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    failed = len(RESULTS) - passed
    print("\nPASS %d  FAIL %d" % (passed, failed))
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
