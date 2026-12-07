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
"""Decode a rule package into a spec.

The checker's expected values ship inside the package. Reading them beats
guessing from the task prose: the prose says "standard light blue" and the
package says a specific eight-digit colour; the prose says "light green,
tint 6" and the package names a theme slot such as ``accent6``. Only one of
those survives a checker that compares theme slots.

Two stages, kept separate on purpose:

    decode   package -> raw field records   (this file)
    apply    raw records -> document edits  (patch_*.py)

Nothing here assumes what a field means. ``--field-map`` supplies names and
the output stays faithful either way.

The default layout is a CAB archive holding ``dat/<QID>/paper/opde.xml``,
one ``<Item>`` per checked cell. A directory is accepted too, and is searched
for ``opde.xml`` at any depth, so an already-unpacked package works without
7-Zip being installed.
"""
from __future__ import annotations

import argparse
import base64
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET

SEVEN_CANDIDATES = [
    shutil.which("7z") or "",
    r"C:\Program Files\7-Zip\7z.exe",
    r"C:\Program Files\NanaZip\7z.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\WindowsApps\7z.exe"),
]

# Fields whose value is a hex colour rather than base64 text. Content alone
# cannot decide: an eight-digit hex string is also valid base64, so a font
# name and a colour can be byte-identical. The field number has to
# disambiguate.
COLOR_FIELDS = {"F14", "F36"}

NULL_VALUES = {"", "-1", "FALSE", "NONE", "NULL", "-"}


def find_seven() -> str:
    for candidate in SEVEN_CANDIDATES:
        if candidate and os.path.isfile(candidate):
            return candidate
    raise FileNotFoundError(
        "7z not found; install 7-Zip/NanaZip, add 7z to PATH, or pass a "
        "directory-shaped package")


def decode_value(value: str, field: str = ""):
    """Return the text behind a base64 field, or None if it is not text.

    Numbers and sentinels are not base64; requiring a real decode keeps
    ``"18"`` from turning into garbage.
    """
    if not value or not re.fullmatch(r"[A-Za-z0-9+/=]{4,}", value):
        return None
    if re.fullmatch(r"-?\d+", value):
        return None
    if field in COLOR_FIELDS and re.fullmatch(r"[0-9A-Fa-f]{6}|[0-9A-Fa-f]{8}",
                                              value):
        return None
    try:
        raw = base64.b64decode(value, validate=True)
    except Exception:                  # noqa: BLE001 - many non-base64 strings
        return None
    for encoding in ("gb18030", "utf-8"):
        try:
            text = raw.decode(encoding)
        except UnicodeDecodeError:
            continue
        if text.strip():
            return text
    return None


def parse_items(path: str) -> list:
    raw = open(path, "rb").read().decode("gb18030", errors="replace")
    # A package is data, not a document; an entity declaration in one is not
    # something to expand.
    if "<!DOCTYPE" in raw or "<!ENTITY" in raw:
        raise ValueError("unexpected DTD/entity in %s" % path)
    raw = re.sub(r"^\s*<\?xml[^>]*\?>", "", raw)
    return list(ET.fromstring(raw))


def extract_package(package: str, workdir: str) -> list:
    """Unpack the package and return the paper directories inside it."""
    if os.path.isdir(package):
        return [os.path.dirname(p) for p in
                glob.glob(os.path.join(package, "**", "opde.xml"),
                          recursive=True)]
    seven = find_seven()
    out = os.path.join(workdir, "pkg")
    subprocess.run([seven, "x", "-y", package, "-o" + out],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                   check=False)
    return [os.path.dirname(p) for p in
            glob.glob(os.path.join(out, "**", "opde.xml"), recursive=True)]


def decode_paper(paper_dir: str, field_map: dict, raw: bool = False) -> dict:
    qid = os.path.basename(os.path.dirname(paper_dir))
    record = {"qid": qid, "paper_dir": paper_dir, "task_text": [], "checks": []}

    optm = os.path.join(paper_dir, "optm.xml")
    if os.path.isfile(optm):
        for item in parse_items(optm):
            text = decode_value(item.get("STT", ""), "STT")
            if text:
                record["task_text"].append(text.strip())

    opde = os.path.join(paper_dir, "opde.xml")
    if os.path.isfile(opde):
        for index, item in enumerate(parse_items(opde), 1):
            fields = {}
            for key, value in item.attrib.items():
                if not re.fullmatch(r"F\d+", key):
                    continue
                decoded = decode_value(value, key)
                resolved = decoded if decoded is not None else value
                # Filter after decoding: the package encodes FALSE as base64,
                # so comparing the raw attribute never matches.
                if not raw and str(resolved).strip().upper() in NULL_VALUES:
                    continue
                fields[key] = resolved
            check = {
                "index": index,
                "target": decode_value(item.get("P1", "")) or item.get("P1", ""),
                "fields": fields,
                "type_idx": item.get("TPI", ""),
            }
            if field_map:
                check["named"] = {field_map[k]: v for k, v in fields.items()
                                  if k in field_map}
            record["checks"].append(check)

    return record


def load_field_map(path: str) -> dict:
    if not path:
        return {}
    data = json.loads(open(path, encoding="utf-8").read())
    if not isinstance(data, dict):
        raise ValueError("--field-map must contain a JSON object")
    return {str(k): str(v) for k, v in data.items()}


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("package", help="rule package file or directory")
    ap.add_argument("--qid", help="only this paper id")
    ap.add_argument("--raw", action="store_true", help="keep unset fields too")
    ap.add_argument("--field-map", help="JSON file naming the F fields")
    ap.add_argument("--out", help="write the spec here instead of stdout")
    ap.add_argument("--pretty", action="store_true")
    args = ap.parse_args()

    if not os.path.exists(args.package):
        print("not found: %s" % args.package, file=sys.stderr)
        return 1

    field_map = load_field_map(args.field_map)
    spec = {"package": os.path.abspath(args.package), "papers": []}

    with tempfile.TemporaryDirectory() as tmp:
        for paper_dir in sorted(extract_package(args.package, tmp)):
            record = decode_paper(paper_dir, field_map, args.raw)
            if args.qid and record["qid"] != args.qid:
                continue
            spec["papers"].append(record)

    spec["papers"].sort(key=lambda r: r["qid"])
    text = json.dumps(spec, ensure_ascii=False,
                      indent=2 if args.pretty else None)

    if args.out:
        with open(args.out, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(text)
        total = sum(len(p["checks"]) for p in spec["papers"])
        print("wrote %s (%d papers, %d checks)"
              % (args.out, len(spec["papers"]), total))
    else:
        print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
