"""Reading a workbook's formulas and values, and comparing values the way the Sheets checks do."""

from __future__ import annotations

import datetime as dt
import re
from collections import Counter

import openpyxl
from openpyxl.utils.datetime import to_excel

from .common import FLOAT_NOISE, SOFT_KINDS, VOLATILE_RE

REL_TOL, ABS_TOL = 1e-6, 1e-9
EDIT_FACTOR = 1.1
REF_RE = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_][\w\.]*))?(!)?\$?([A-Z]{1,3})\$?(\d+)")


def read_workbook(path):
    """({(sheet, A1): formula}, {(sheet, A1): value}) for every non-empty cell; dates as Excel serials."""
    wb_f = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wb_v = openpyxl.load_workbook(path, data_only=True, read_only=True)
    formulas, values = {}, {}
    try:
        for ws_f in wb_f.worksheets:
            ws_v = wb_v[ws_f.title]
            for row_f, row_v in zip(ws_f.iter_rows(), ws_v.iter_rows()):
                for cf, cv in zip(row_f, row_v):
                    if getattr(cf, "coordinate", None) is None:
                        continue
                    key = (ws_f.title, cf.coordinate)
                    if cf.data_type == "f" or (isinstance(cf.value, str) and cf.value.startswith("=")):
                        formulas[key] = cf.value if isinstance(cf.value, str) else f"<{type(cf.value).__name__}>"
                    v = cv.value
                    if isinstance(v, (dt.datetime, dt.date, dt.time)):
                        v = to_excel(v)
                    if v is not None:
                        values[key] = v
    finally:
        wb_f.close()
        wb_v.close()
    return formulas, values


def norm(v):
    if v is None or v == "":
        return ""
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    m = re.match(r"#[A-Z0-9/]+[!?]?", s)  # Sheets appends a description: "#DIV/0! (Function DIVIDE ...)"
    return m.group(0) if m else s


def same(a, b) -> bool:
    a, b = norm(a), norm(b)
    if isinstance(a, float) and isinstance(b, float):
        return abs(a - b) <= ABS_TOL + REL_TOL * max(abs(a), abs(b))
    return a == b


def is_err(v) -> bool:
    return isinstance(v, str) and v.startswith("#")


def tiny_vs_text(a, b) -> bool:
    """One engine shows a text, the other a non-zero number of at most FLOAT_NOISE: a check such as
    =IF(x=y,"Yes",y-x) whose two sides differ by float residue lands on either side of the exact comparison."""
    a, b = norm(a), norm(b)
    return any(isinstance(n, float) and 0 < abs(n) <= FLOAT_NOISE and isinstance(t, str) and t and not is_err(t)
               for n, t in ((a, b), (b, a)))


def compare(cells, ref, got, formulas, label, ref_needs_value=False):
    """Compare got with ref on `cells`. Returns ({compared, mismatches, blank_vs_zero}, mismatch rows)."""
    rows, n = [], 0
    for key in cells:
        if ref_needs_value and key not in ref:
            continue
        n += 1
        a, b = ref.get(key), got.get(key)
        if not same(a, b):
            if {norm(a), norm(b)} == {"", 0.0}:
                kind = "blank_vs_zero"  # e.g. =A1 on an empty cell: Excel shows 0, Sheets shows blank
            else:
                kind = ("sheets_error" if is_err(b) else "ref_error" if is_err(a)
                        else "numeric" if isinstance(norm(a), float) and isinstance(norm(b), float)
                        else "type/blank")
            rows.append({"compare": label, "sheet": key[0], "cell": key[1], "ref": a, "got": b,
                         "kind": kind, "formula": formulas.get(key, "")})
    soft = sum(1 for r in rows if r["kind"] == "blank_vs_zero")
    return {"compared": n, "mismatches": len(rows) - soft, "blank_vs_zero": soft}, rows


def classify(rows, in_loops=frozenset()):
    """Re-label rows that are not wrong values: float residue, the same error under another code, volatile
    functions, and cells in a loop of a model with iteration off (no engine can compute those)."""
    for x in rows:
        if x["kind"] == "numeric":
            try:
                if abs(float(x["ref"]) - float(x["got"])) <= FLOAT_NOISE:
                    x["kind"] = "float_noise"
            except (TypeError, ValueError):
                pass
        if x["kind"] == "type/blank" and tiny_vs_text(x["ref"], x["got"]):
            x["kind"] = "float_noise"
        if x["kind"] == "sheets_error" and is_err(norm(x["ref"])):
            x["kind"] = "error_code"
        if x["kind"] != "blank_vs_zero" and VOLATILE_RE.search(str(x["formula"])):
            x["kind"] = "volatile"
        if (x["sheet"], x["cell"]) in in_loops and x["kind"] not in SOFT_KINDS:
            x["kind"] = "circular_source"
    return rows


def summary(rows, compared):
    kinds = Counter(x["kind"] for x in rows)
    return {"compared": compared, "mismatches": sum(v for k, v in kinds.items() if k not in SOFT_KINDS),
            "kinds": dict(kinds)}


def date_like(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool) and float(v).is_integer() and 20000 <= v <= 80000


def choose_edits(formulas, values, n=3):
    """Numeric input constants referenced most often by formulas, spread over sheets, each ×1.1. Switches and
    flags (small integers), year headers and date serials are left out."""
    counts = {}
    for (sheet, _), f in formulas.items():
        for qs, us, bang, col, row in REF_RE.findall(str(f)):
            tgt = (qs.replace("''", "'") or us) if bang else sheet
            counts[(tgt, f"{col}{row}")] = counts.get((tgt, f"{col}{row}"), 0) + 1
    cands = []
    for key, c in counts.items():
        v = values.get(key)
        if key in formulas or isinstance(v, bool) or not isinstance(v, (int, float)) or date_like(v):
            continue
        if float(v).is_integer() and (abs(v) <= 10 or 1900 <= v <= 2100):
            continue
        cands.append((c, key, v))
    cands.sort(key=lambda t: (-t[0], t[1]))
    edits, used = [], set()
    n_sheets = len({k[1][0] for k in cands})
    for c, key, v in cands:
        if key[0] in used and len(used) < n_sheets:
            continue
        edits.append({"sheet": key[0], "cell": key[1], "old": v, "new": round(v * EDIT_FACTOR, 10), "refs": c})
        used.add(key[0])
        if len(edits) == n:
            break
    for c, key, v in cands:
        if len(edits) == n:
            break
        if not any((e["sheet"], e["cell"]) == key for e in edits):
            edits.append({"sheet": key[0], "cell": key[1], "old": v, "new": round(v * EDIT_FACTOR, 10), "refs": c})
    return edits
