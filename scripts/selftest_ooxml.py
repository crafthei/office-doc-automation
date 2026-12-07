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
"""Prove the direct-edit track works, and that its guard actually fires.

Two things are tested here that the COM track cannot test:

1. The package is byte-for-byte unchanged in structure. Same parts, same
   order, same count. A library that rebuilds the package fails this.
2. The stray-prefix guard rejects the exact mistake that produces a valid
   but ignored file. A guard that has never fired is indistinguishable from
   one that does not work, so the negative case is constructed on purpose.

The fixture is generated rather than committed: a repository about editing
documents should not accumulate documents.
"""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from lxml import etree                                    # noqa: E402
import ooxml                                              # noqa: E402

RESULTS = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, ok))
    print("  %s  %s%s" % ("PASS" if ok else "FAIL", name,
                         "" if not detail else "  (%s)" % detail))


def build_xlsx(path: str) -> None:
    """A minimal workbook with one shared string, written by hand."""
    ct = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    wb = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"""
    wb_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
    shared = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
<si><t>fixture text</t></si></sst>"""
    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"""
    sheet = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" t="s" s="0"><v>0</v></c></row></sheetData>
</worksheet>"""

    order = ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml",
             "xl/_rels/workbook.xml.rels", "xl/sharedStrings.xml",
             "xl/styles.xml", "xl/worksheets/sheet1.xml"]
    blobs = {"[Content_Types].xml": ct, "_rels/.rels": rels,
             "xl/workbook.xml": wb, "xl/_rels/workbook.xml.rels": wb_rels,
             "xl/sharedStrings.xml": shared, "xl/styles.xml": styles,
             "xl/worksheets/sheet1.xml": sheet}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in order:
            zf.writestr(name, blobs[name])


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

    tmp = tempfile.mkdtemp(prefix="oda-ooxml-")
    book = os.path.join(tmp, "fixture.xlsx")
    try:
        build_xlsx(book)
        before_names, before_parts = ooxml.read_parts(book)
        print("structure:")

        names, parts = ooxml.read_parts(book)
        styles = ooxml.parse(parts, "xl/styles.xml")
        font_index = ooxml.add_xlsx_font(styles, name="微软雅黑", size=18,
                                         bold=True, colour="0070C0")
        xf_index = ooxml.add_xlsx_xf(styles, font_index)
        parts["xl/styles.xml"] = ooxml.serialise(styles)

        sheet = ooxml.parse(parts, "xl/worksheets/sheet1.xml")
        found = ooxml.set_xlsx_cell_style(sheet, "A1", xf_index)
        parts["xl/worksheets/sheet1.xml"] = ooxml.serialise(sheet)

        # Every writer runs the guard before handing back bytes.
        ooxml.assert_no_stray_prefix(parts["xl/styles.xml"], "xl/styles.xml")
        ooxml.assert_no_stray_prefix(parts["xl/worksheets/sheet1.xml"],
                                     "xl/worksheets/sheet1.xml")
        ooxml.write_parts(book, names, parts)

        after_names, after_parts = ooxml.read_parts(book)
        check("cell existed and was restyled", found)
        check("part list unchanged", before_names == after_names,
              "%d parts" % len(after_names))
        check("sharedStrings kept",
              "xl/sharedStrings.xml" in after_parts)
        check("string value untouched",
              b"fixture text" in after_parts["xl/sharedStrings.xml"])

        styles_xml = after_parts["xl/styles.xml"].decode("utf-8")
        check("font written", 'val="18"' in styles_xml
              and "微软雅黑" in styles_xml and 'rgb="FF0070C0"' in styles_xml)
        sheet_xml = after_parts["xl/worksheets/sheet1.xml"].decode("utf-8")
        check("cell points at the new format",
              's="%d"' % xf_index in sheet_xml)
        check("no namespace prefix leaked", "ns0:" not in styles_xml)

        # Negative control: reproduce the mistake on purpose.
        print("guard:")
        broken = ooxml.parse(parts, "xl/styles.xml")
        fonts = broken.find(ooxml.sml("fonts"))
        bad = etree.SubElement(fonts, ooxml.sml("font"))
        etree.SubElement(bad, ooxml.sml("sz")).set(ooxml.sml("val"), "9")
        blob = ooxml.serialise(broken)
        try:
            ooxml.assert_no_stray_prefix(blob, "xl/styles.xml")
            check("guard rejects a qualified attribute", False,
                  "it let ns0: through")
        except ooxml.SurgeryError:
            check("guard rejects a qualified attribute", True,
                  "qualified attribute produced ns0:")

    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    passed = sum(1 for _, ok in RESULTS if ok)
    failed = len(RESULTS) - passed
    print("\nPASS %d  FAIL %d" % (passed, failed))
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
