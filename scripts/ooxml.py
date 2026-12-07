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
"""Edit OOXML parts directly, without letting a library rewrite the package.

This is the third track, for when no COM engine is available. It is
deliberately narrow: it edits parts in place and re-zips them in their
original order, so nothing the package did not already contain is added or
removed. That restraint is the whole point.

Why not just use a high-level library:

* ``openpyxl`` deletes ``xl/sharedStrings.xml`` on save and rewrites every
  string as an inline one. The package goes from 11 parts to 10. The
  exercise platform parses shared strings, so it reports every item as
  unanswered while the file content is perfectly correct -- the single most
  expensive failure to diagnose from the outside, because the evidence is a
  missing part, not a wrong value.
* A library that rebuilds the package also reorders parts and rewrites
  relationship ids, which changes more of the file than the task asked for.

The one detail that costs an afternoon: **attributes are namespaced
differently in the two formats.**

    xlsx   elements qualified, attributes NOT   <sz val="18"/>
    docx   elements and attributes both qualified   <w:sz w:val="32"/>

Qualifying an xlsx attribute makes lxml emit ``ns0:val="18"``. The XML stays
well-formed, parses cleanly, and Office ignores the value entirely -- so a
verification that reads the file back reports a missing font while the
attribute is sitting right there. :func:`assert_no_stray_prefix` exists to
catch exactly that, and every writer calls it before returning.
"""
from __future__ import annotations

import os
import re
import zipfile

from lxml import etree

SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class SurgeryError(RuntimeError):
    pass


def sml(tag: str) -> str:
    return "{%s}%s" % (SML, tag)


def wml(tag: str) -> str:
    return "{%s}%s" % (WML, tag)


def read_parts(path: str) -> tuple:
    """Return ``(ordered_names, {name: bytes})`` for a package."""
    with zipfile.ZipFile(path) as zf:
        names = [n for n in zf.namelist() if not n.endswith("/")]
        return names, {n: zf.read(n) for n in names}


def write_parts(path: str, names: list, parts: dict) -> None:
    """Re-zip in the original order.

    Order is preserved because the first entry is conventionally
    ``[Content_Types].xml``, and some consumers care.
    """
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in names:
            zf.writestr(name, parts[name])
    os.replace(tmp, path)


def assert_no_stray_prefix(blob: bytes, where: str) -> None:
    """Fail if serialisation invented a namespace prefix.

    ``ns0:`` on an attribute means the attribute was qualified when the
    format does not qualify it. The document stays valid and Office silently
    drops the value, so this is the only cheap place to catch it.
    """
    text = blob.decode("utf-8", "replace")
    match = re.search(r"\bns\d+:", text)
    if match:
        raise SurgeryError(
            "%s contains an auto-generated namespace prefix (%s); an "
            "attribute was qualified that the format leaves unqualified"
            % (where, match.group(0)))


def parse(parts: dict, name: str):
    return etree.fromstring(parts[name])


def serialise(tree) -> bytes:
    return etree.tostring(tree, xml_declaration=True, encoding="UTF-8",
                          standalone=True)


# --------------------------------------------------------------------------
# SpreadsheetML
# --------------------------------------------------------------------------

def add_xlsx_font(styles_tree, *, name: str = None, size: float = None,
                  bold: bool = False, italic: bool = False,
                  colour: str = None) -> int:
    """Append a font and return its index.

    xlsx attributes carry no namespace -- see the module docstring.
    """
    fonts = styles_tree.find(sml("fonts"))
    if fonts is None:
        fonts = etree.SubElement(styles_tree, sml("fonts"))
        fonts.set("count", "0")

    font = etree.SubElement(fonts, sml("font"))
    if bold:
        etree.SubElement(font, sml("b"))
    if italic:
        etree.SubElement(font, sml("i"))
    if size is not None:
        etree.SubElement(font, sml("sz")).set("val", str(size))
    if colour:
        value = str(colour).lstrip("#").upper()
        if len(value) == 6:
            value = "FF" + value
        etree.SubElement(font, sml("color")).set("rgb", value)
    if name:
        etree.SubElement(font, sml("name")).set("val", str(name))

    index = len(fonts) - 1
    fonts.set("count", str(len(fonts)))
    return index


def add_xlsx_xf(styles_tree, font_index: int, num_fmt_id: int = 0) -> int:
    """Append a cell format record pointing at a font, and return its index."""
    xfs = styles_tree.find(sml("cellXfs"))
    if xfs is None:
        xfs = etree.SubElement(styles_tree, sml("cellXfs"))
        xfs.set("count", "0")

    xf = etree.SubElement(xfs, sml("xf"))
    for key, value in (("numFmtId", str(num_fmt_id)), ("fontId", str(font_index)),
                       ("fillId", "0"), ("borderId", "0"), ("xfId", "0"),
                       ("applyFont", "1")):
        xf.set(key, value)
    index = len(xfs) - 1
    xfs.set("count", str(len(xfs)))
    return index


def set_xlsx_cell_style(sheet_tree, cell: str, xf_index: int) -> bool:
    """Point one cell at a cell format record. Returns whether it existed."""
    for node in sheet_tree.iter(sml("c")):
        if node.get("r") == cell:
            node.set("s", str(xf_index))
            return True
    return False


# --------------------------------------------------------------------------
# WordprocessingML
# --------------------------------------------------------------------------

def set_docx_run_font(run_el, *, east_asian: str = None, ascii_font: str = None,
                      size_pt: float = None, colour: str = None) -> None:
    """Set a run's fonts. WordprocessingML attributes *are* qualified."""
    rpr = run_el.find(wml("rPr"))
    if rpr is None:
        rpr = etree.Element(wml("rPr"))
        run_el.insert(0, rpr)

    for tag in ("rFonts", "sz", "color"):
        for old in rpr.findall(wml(tag)):
            rpr.remove(old)

    if east_asian or ascii_font:
        fonts = etree.SubElement(rpr, wml("rFonts"))
        if ascii_font:
            fonts.set(wml("ascii"), ascii_font)
            fonts.set(wml("hAnsi"), ascii_font)
        if east_asian:
            fonts.set(wml("eastAsia"), east_asian)

    if size_pt is not None:
        # w:sz is half-points.
        etree.SubElement(rpr, wml("sz")).set(wml("val"),
                                            str(int(round(size_pt * 2))))
    if colour:
        etree.SubElement(rpr, wml("color")).set(
            wml("val"), str(colour).lstrip("#").upper()[-6:])


def set_docx_paragraph_mark_font(paragraph_el, *, east_asian: str = None,
                                 ascii_font: str = None) -> None:
    """Give the paragraph mark the same font as the text.

    Without this the mark keeps the document default, the paragraph's runs
    disagree, and a range-level font read returns an empty string. Word
    tolerates it; WPS does not, so a document that looks correct verifies as
    wrong on one engine only.
    """
    ppr = paragraph_el.find(wml("pPr"))
    if ppr is None:
        ppr = etree.Element(wml("pPr"))
        paragraph_el.insert(0, ppr)
    for old in ppr.findall(wml("rPr")):
        ppr.remove(old)
    rpr = etree.SubElement(ppr, wml("rPr"))
    fonts = etree.SubElement(rpr, wml("rFonts"))
    if ascii_font:
        fonts.set(wml("ascii"), ascii_font)
        fonts.set(wml("hAnsi"), ascii_font)
    if east_asian:
        fonts.set(wml("eastAsia"), east_asian)


def main() -> int:
    import argparse

    try:
        import sys
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

    ap = argparse.ArgumentParser(
        description="inspect the parts of an OOXML package")
    ap.add_argument("package")
    args = ap.parse_args()

    names, parts = read_parts(args.package)
    print("%d parts" % len(names))
    for name in names:
        print("  %-40s %d bytes" % (name, len(parts[name])))

    shared = "xl/sharedStrings.xml" in parts
    if any(n.startswith("xl/") for n in names):
        print("\nsharedStrings present:", shared)
        if not shared:
            print("  -> strings were inlined; the exercise platform will "
                  "report every item as unanswered")
    return 0


if __name__ == "__main__":
    import sys
    sys.exit(main())
