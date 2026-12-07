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
"""The spec: what the document should look like, in one place.

A spec is a list of checks. Each check names a target and carries a bag of
fields; a field map gives those fields meaning. Nothing here knows what a
field number means -- that belongs to a platform adapter, because the numbers
differ between platforms and between components, and a hard-coded table
becomes wrong the moment the platform is upgraded.

The old arrangement duplicated the field map in the patcher and in the
verifier, with a comment saying the two are kept in step by the shared spec.
That is not a mechanism, it is a hope: the day one copy gains a field the
other silently verifies the wrong thing. One copy, imported by both.

Sentinels deserve their own note. The package spells "not set" as ``-1``,
``FALSE``, an empty string, or base64 for ``FALSE``. A truthy string like
``"FALSE"`` is what once made an unmerged range look like a merge range, so
normalisation happens here, once, instead of at every call site.
"""
from __future__ import annotations

import json

# Field numbers to role names. These are one platform's observed mapping, not
# a standard; pass --field-map to override without editing this file.
DEFAULT_FIELDS = {
    "excel": {
        "sheet": "F1",
        "cell": "F3",
        "text": "F6",
        "bold": "F11",
        "italic": "F10",
        "underline_code": "F12",
        "font_name": "F16",
        "font_size": "F22",
        "color": "F14",
        "align": "F14",
        "number_format": "F14",
        "theme_color": "F28",
        "merge": "F18",
        "kind": "F15",
        "valign": "F27",
        "underline_style": "F27",
    },
    "word": {
        "kind": "F15",
        "object": "F1",
        "style_name": "F1",
        "align": "F2",
        "font_size": "F8",
        "color": "F14",
        "symbol_font": "F18",
        "font_name": "F31",
    },
    "ppt": {
        "kind": "F15",
        "slide": "F1",
        "shape": "F2",
        "text": "F6",
        "font_name": "F16",
        "font_size": "F22",
        "color": "F14",
        "bold": "F11",
        "italic": "F10",
        "underline_code": "F12",
        "align": "F7",
    },
}

# Everything that means "this field was not set".
ABSENT = {"", "-1", "FALSE", "NONE", "NULL", "-"}

TRUTHY = {"1", "TRUE", "YES", "T", "ON"}


def truthy(value) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    return str(value).strip().upper() in TRUTHY


def load(path: str) -> dict:
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def paper(spec: dict, qid: str) -> dict:
    """Return the one paper with this id, or fail loudly.

    Returning the first paper when the id does not match would apply the
    wrong expectations to the wrong document, which is worse than stopping.
    """
    for p in spec.get("papers", []):
        if str(p.get("qid")) == str(qid):
            return p
    known = ", ".join(str(p.get("qid")) for p in spec.get("papers", []))
    raise KeyError("qid %s is not in the spec (have: %s)" % (qid, known or "none"))


def field_map(component: str, override_path: str = None) -> dict:
    fields = dict(DEFAULT_FIELDS[component])
    if override_path:
        with open(override_path, encoding="utf-8") as fh:
            fields.update(json.load(fh))
    return fields


def role(check: dict, name: str, fields: dict):
    """Read a field by its role name, normalising sentinels to None.

    A role that the field map does not define returns None rather than
    raising: adapters legitimately omit fields they do not use, and a missing
    role should mean "nothing to do", not "crash halfway through a batch".
    """
    key = fields.get(name)
    if not key:
        return None
    value = check.get("fields", {}).get(key)
    if value is None:
        return None
    if str(value).strip().upper() in ABSENT:
        return None
    return value


def col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        if not ch.isalpha():
            raise ValueError("not a column: %r" % col)
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    s = ""
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def split_ref(ref: str):
    col = "".join(ch for ch in ref if ch.isalpha())
    row = "".join(ch for ch in ref if ch.isdigit())
    if not col or not row:
        raise ValueError("not a cell reference: %r" % ref)
    return col_to_num(col), int(row)


def expand(range_ref: str) -> list:
    """Expand ``A1:K1`` to every cell it covers.

    Doing this here means the patcher and the verifier iterate the same set.
    A range that expands differently in two places produces a check that
    passes in one and fails in the other, on the same file.
    """
    if ":" not in range_ref:
        return [range_ref]
    a, b = range_ref.split(":", 1)
    c1, r1 = split_ref(a)
    c2, r2 = split_ref(b)
    out = []
    for r in range(min(r1, r2), max(r1, r2) + 1):
        for c in range(min(c1, c2), max(c1, c2) + 1):
            out.append("%s%d" % (num_to_col(c), r))
    return out


def cell_of(check: dict, fields: dict):
    """The single cell a check refers to, from the field or from the target."""
    value = role(check, "cell", fields)
    if value:
        return str(value)
    target = str(check.get("target", "")).strip()
    # The target text is sometimes the cell reference itself.
    if len(target) <= 8:
        try:
            split_ref(target)
            return target
        except ValueError:
            pass
    return None
