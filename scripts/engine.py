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
"""One implementation, two ProgID sets.

WPS Office registers COM servers that are clones of the Microsoft Office
object model: ``KET.Application`` for spreadsheets, ``KWPS.Application``
for documents, ``KWPP.Application`` for presentations. Every call this
repository makes works on both, so there is a single engine layer and a
ProgID table rather than a parallel WPS implementation. A second
implementation would drift within a week.

What does not carry over is named here rather than papered over:

* ``Range.Subtotal`` raises ``RPC_E_SERVERFAULT`` on WPS. Same workbook,
  same call, works on Excel.
* PowerPoint chart insertion fails on **both** engines. It is a COM gap, not
  a WPS weakness, and the old habit of blaming WPS for it was wrong.
* ``Font.Underline`` writes a single line for every value from 1 to 5 on
  both engines. Verified by saving each value separately and reading the XML.

Engine identity comes from ``app.Path``. ``app.Name`` and ``app.Version``
are useless: WPS reports ``Microsoft Excel`` and version ``12.0``, so a
version check against 16 would reject a perfectly capable install.
"""
from __future__ import annotations

import contextlib
import sys
import time

try:
    import win32com.client as win32
    import pythoncom
except ImportError:  # pragma: no cover - reported by require_com()
    win32 = None
    pythoncom = None

COMPONENTS = ("excel", "word", "ppt")

# ProgIDs are explicit, never the bare default. Inside a sandbox both sets
# are registered and ``Word.Application`` resolves to the host's Microsoft
# Word, not to WPS, so an implicit ProgID silently picks the wrong program.
PROGIDS = {
    "ms": {
        "excel": "Excel.Application",
        "word": "Word.Application",
        "ppt": "PowerPoint.Application",
    },
    "wps": {
        "excel": "KET.Application",
        "word": "KWPS.Application",
        "ppt": "KWPP.Application",
    },
}

# Engine preference. Microsoft Office is the main track because it is the
# functional superset; WPS is what remains when only WPS is installed.
ORDER = ("ms", "wps")

ENGINE_LABEL = {"ms": "Microsoft Office", "wps": "WPS Office",
                "unknown": "unrecognised COM server"}

# Excel constants. ``centerContinuous`` is 7. Do not reach for -4107: that is
# xlVAlignBottom, and assigning it to HorizontalAlignment fails on both
# engines (Excel says "cannot set the property", WPS says "value out of
# range") -- the same fix, two different messages.
XL_ALIGN = {
    "general": 1,
    "left": -4131,
    "center": -4108,
    "right": -4152,
    "fill": 5,
    "justify": -4130,
    "centerContinuous": 7,
    "distributed": -4117,
}

XL_VALIGN = {
    "top": -4160,
    "center": -4108,
    "bottom": -4107,
    "justify": -4130,
    "distributed": -4117,
}

XL_UNDERLINE = {
    "none": -4142,
    "single": 2,
    "double": -4119,
    "singleAccounting": 4,
    "doubleAccounting": 5,
}

WD_ALIGN = {"left": 0, "center": 1, "right": 2, "justify": 3, "distributed": 4}

# Word built-in style indices (WdBuiltinStyle). These are the only reliable
# way to reach a style: the English names fail on a localised install and the
# localised names fail on an English one, on *both* engines. The negative
# indices behave identically and language-independently.
WD_STYLE = {
    "normal": -1,
    "heading 1": -2,
    "heading 2": -3,
    "heading 3": -4,
    "heading 4": -5,
    "heading 5": -6,
    "heading 6": -7,
    "heading 7": -8,
    "heading 8": -9,
    "heading 9": -10,
    "title": -63,
    "subtitle": -74,
    "caption": -35,
}

# Features that are not uniformly available. Anything absent is assumed to
# work on both engines; only the exceptions are listed, because a matrix that
# enumerates everything goes stale and stops being read.
FEATURE_GAPS = {
    ("excel", "subtotal"): {"ms"},
    ("ppt", "chart"): set(),
    ("ppt", "underline_style"): set(),
}

PP_ALIGN = {"left": 1, "center": 2, "right": 3, "justify": 4}


class EngineError(RuntimeError):
    pass


def require_com() -> None:
    if win32 is None:
        raise EngineError(
            "pywin32 is not installed. Run: python -m pip install pywin32")


def rgb_int(hex_rgb: str) -> int:
    """Convert ``"0070C0"`` to the COM colour integer.

    The integer is blue-high, red-low: ``B*65536 + G*256 + R``. Getting this
    backwards produces a plausible-looking but wrong colour, which is why the
    inverse function exists for verification.
    """
    h = hex_rgb.strip().lstrip("#").upper()
    if len(h) == 8:
        h = h[2:]                      # drop the alpha byte Office ignores
    if len(h) != 6:
        raise ValueError("expected 6 or 8 hex digits, got %r" % hex_rgb)
    r = int(h[0:2], 16)
    g = int(h[2:4], 16)
    b = int(h[4:6], 16)
    return b * 65536 + g * 256 + r


def hex_from_int(value: int) -> str:
    """Inverse of :func:`rgb_int`, for verification output."""
    v = int(value)
    return "%02X%02X%02X" % (v & 0xFF, (v >> 8) & 0xFF, (v >> 16) & 0xFF)


def identify(app) -> dict:
    """Work out which engine a live application object belongs to.

    Only ``Path`` is trustworthy. ``Name`` is the Microsoft product name on
    both, and ``Version`` is 12.0 on WPS -- a value that reads as Office 2007
    and would trip any "version >= 16" gate.

    The raw evidence is returned alongside the verdict so a human can
    disagree with it, which matters because this decides which engine gets
    used for a whole batch.
    """
    evidence = {}
    for attr in ("Path", "Name", "Version", "Build"):
        try:
            evidence[attr] = getattr(app, attr)
        except Exception:              # noqa: BLE001 - COM property failures vary
            evidence[attr] = None

    path = str(evidence.get("Path") or "").lower()
    if "kingsoft" in path:
        kind = "wps"
    elif "microsoft" in path and "office" in path:
        kind = "ms"
    else:
        kind = "unknown"
    return {"engine": kind, "evidence": evidence}


def probe(component: str, timeout: float = 0.0) -> dict:
    """Try to start each engine for one component, without keeping it alive.

    Returns a mapping of engine name to a small report. This is the honest
    way to ask "what is installed here": a ProgID either starts or it does
    not, and no registry reading is needed.
    """
    require_com()
    out = {}
    for kind in ORDER:
        progid = PROGIDS[kind][component]
        started = None
        try:
            pythoncom.CoInitialize()
            started = win32.Dispatch(progid)
            info = identify(started)
            out[kind] = {
                "progid": progid,
                "ok": True,
                "reported": info["engine"],
                "evidence": info["evidence"],
            }
        except Exception as exc:       # noqa: BLE001
            out[kind] = {"progid": progid, "ok": False, "error": str(exc)[:200]}
        finally:
            if started is not None:
                with contextlib.suppress(Exception):
                    started.Quit()
                with contextlib.suppress(Exception):
                    del started
            with contextlib.suppress(Exception):
                pythoncom.CoUninitialize()
    return out


def resolve(component: str, engine: str = "auto") -> str:
    """Pick the engine to use, or fail with the evidence that led here.

    ``auto`` prefers Microsoft Office. That is deliberate even inside a
    sandbox, where both are registered: Microsoft Office is the functional
    superset, so choosing it first means the WPS track only carries the tasks
    that genuinely need it.
    """
    if engine not in ("auto",) + ORDER:
        raise EngineError("unknown engine %r; expected auto, %s"
                          % (engine, ", ".join(ORDER)))
    if engine != "auto":
        return engine

    report = probe(component)
    for kind in ORDER:
        if report[kind]["ok"]:
            return kind
    raise EngineError(
        "no engine could start %s: %s"
        % (component, "; ".join("%s -> %s" % (k, report[k].get("error", "?"))
                                for k in ORDER)))


def supports(component: str, feature: str, engine: str) -> bool:
    """Whether ``feature`` is expected to work on ``engine``.

    Unknown pairs default to True: the gap list is the exception list, and a
    feature that has not been tested is not the same as a feature that is
    known broken.
    """
    gap = FEATURE_GAPS.get((component, feature))
    if gap is None:
        return True
    return engine in gap


@contextlib.contextmanager
def session(component: str, engine: str = "auto", visible: bool = False,
            retries: int = 3):
    """Open one application instance, yield it, and always release it.

    One instance serves a whole batch: starting costs 1-3 s, and a leaked
    instance keeps every file it touched locked, so the next run fails with a
    sharing violation that looks like a permissions problem.

    ``Quit`` runs in ``finally`` even on error.
    """
    require_com()
    kind = resolve(component, engine)
    progid = PROGIDS[kind][component]

    app = None
    last = None
    for attempt in range(retries):
        try:
            pythoncom.CoInitialize()
            app = win32.Dispatch(progid)
            break
        except Exception as exc:       # noqa: BLE001
            last = exc
            time.sleep(0.6 * (attempt + 1))
    if app is None:
        raise EngineError("cannot start %s: %s" % (progid, last))

    try:
        with contextlib.suppress(Exception):
            app.Visible = visible
        with contextlib.suppress(Exception):
            app.DisplayAlerts = False
        yield app
    finally:
        with contextlib.suppress(Exception):
            app.Quit()
        with contextlib.suppress(Exception):
            del app
        with contextlib.suppress(Exception):
            pythoncom.CoUninitialize()


def open_doc(component: str, app, path: str, readonly: bool = False):
    if component == "excel":
        return app.Workbooks.Open(path, UpdateLinks=0, ReadOnly=readonly)
    if component == "word":
        return app.Documents.Open(path, ReadOnly=readonly,
                                  AddToRecentFiles=False)
    return app.Presentations.Open(path, ReadOnly=readonly, WithWindow=False)


def close_doc(component: str, doc, readonly: bool) -> None:
    if component == "excel":
        doc.Close(SaveChanges=False)
    elif component == "word":
        doc.Close(0)
    else:
        doc.Close()


def save_doc(component: str, engine: str, doc, path: str = None) -> None:
    """Save a document, using the sequence that works on the given engine.

    PowerPoint is where the engines differ. Microsoft PowerPoint refuses
    ``Save()`` on a file it opened -- it reports the path as in use -- so the
    only reliable sequence is ``SaveAs`` to a sibling that keeps the
    `.pptx` extension, close, then move the result over the original. WPS
    Presentation accepts ``Save()`` directly, and running the dance there
    still works, just with an extra copy.

    Excel and Word behave the same on both engines. Word needs
    ``Saved = False`` first: a document opened and never edited ignores
    ``Save()``, so the change would appear to succeed and never reach disk.
    """
    if component == "excel":
        if path:
            doc.SaveAs(path)
        doc.Save()
        return

    if component == "word":
        if path:
            doc.SaveAs2(path)
            return
        with contextlib.suppress(Exception):
            doc.Saved = False
        doc.Save()
        return

    # PowerPoint.
    target = path or doc.FullName
    if engine == "wps":
        if path:
            doc.SaveAs(target)
        doc.Save()
        return

    import os
    import shutil
    tmp = (target[:-5] + ".saving.pptx"
           if target.lower().endswith(".pptx") else target + ".saving.pptx")
    with contextlib.suppress(Exception):
        if os.path.exists(tmp):
            os.remove(tmp)
    doc.SaveAs(tmp)
    doc.Close()
    shutil.move(tmp, target)


@contextlib.contextmanager
def document(component: str, path: str, engine: str = "auto", app=None,
             readonly: bool = False, save_as: str = None, kind: str = None):
    """Open a document, yield it, then save and close it.

    Pass ``app`` to reuse an open instance; omit it to start a private one
    for this single file. When an instance is supplied, pass ``kind`` too so
    the save sequence can be chosen without probing again.
    """
    if app is not None:
        if kind is None:
            kind = identify(app)["engine"]
        doc = open_doc(component, app, path, readonly)
        try:
            yield doc
        finally:
            if readonly:
                close_doc(component, doc, True)
            elif component == "ppt" and kind != "wps":
                # save_doc closes the deck itself after the SaveAs dance.
                save_doc(component, kind, doc, save_as)
            else:
                save_doc(component, kind, doc, save_as)
                close_doc(component, doc, False)
        return

    with session(component, engine) as own:
        with document(component, path, app=own, readonly=readonly,
                      save_as=save_as, kind=identify(own)["engine"]) as doc:
            yield doc


def main() -> int:
    import argparse
    import json

    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="report which engines can start")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    report = {}
    for component in COMPONENTS:
        try:
            report[component] = probe(component)
        except EngineError as exc:
            report[component] = {"error": str(exc)}

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2, default=str))
        return 0

    for component, engines in report.items():
        print("%s:" % component)
        if "error" in engines:
            print("   %s" % engines["error"])
            continue
        for kind in ORDER:
            r = engines[kind]
            if r["ok"]:
                ev = r["evidence"]
                print("   %-4s ok   %s  (reports %r, version %r)"
                      % (kind, ev.get("Path"), ev.get("Name"),
                         ev.get("Version")))
            else:
                print("   %-4s no   %s" % (kind, r.get("error", "")[:90]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
