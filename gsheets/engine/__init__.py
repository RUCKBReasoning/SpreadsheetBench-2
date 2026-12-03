"""The spreadsheet engine the Sheets pipeline checks against: desktop Excel or LibreOffice.

    from gsheets import engine
    eng = engine.get("auto")          # Excel where it is installed (Windows), else LibreOffice
    out = eng.recalc("book.xlsx", "out/")
    eng.rebuild("book.xlsx", "fixed.xlsx", [{"sheet": "Model", "cell": "I121", "formula": "=IFERROR(...,0)"}],
                calc=(True, 100, 0.001))
    eng.scenarios("book.xlsx", [{"name": "base"}, {"name": "up", "sets": {"Inputs!C4": 0.08}}], ["Model!X20:AX27"])

Excel is the reference: the dataset was built and reviewed in Excel. LibreOffice runs the verifier's own recalculation
(evaluation/), so it matches what the xlsx grader computes; where the two engines disagree (some functions, circular
loops) a check can pass on one and fail on the other, which is why every report names its engine.

Choose with --engine or SSB_ENGINE (excel | libreoffice | auto).
"""

from __future__ import annotations

import os

from . import excel, libreoffice

NAMES = ("auto", "excel", "libreoffice")


def available() -> dict[str, tuple[bool, str]]:
    return {"excel": excel.available(), "libreoffice": libreoffice.available()}


def get(name: str | None = None):
    name = (name or os.environ.get("SSB_ENGINE") or "auto").lower()
    if name not in NAMES:
        raise SystemExit(f"unknown engine {name!r}: choose from {', '.join(NAMES)}")
    avail = available()
    if name == "auto":
        name = "excel" if avail["excel"][0] else "libreoffice"
    ok, why = avail[name]
    if not ok:
        raise SystemExit(f"engine {name} is not available here: {why}")
    return excel.Excel() if name == "excel" else libreoffice.LibreOffice()
