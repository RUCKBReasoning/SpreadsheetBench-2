"""Check the cells that call library functions against Excel's cached values.

Apps Script occasionally fails a custom-function call ("Internal error executing the
custom function"). Inside IFERROR that failure silently becomes the fallback value, and
Sheets caches it: writing the same formula text back reuses the cached result. So after
attaching, compare each library cell with the value Excel cached in the xlsx, clear and
re-enter the ones that differ, and report what still differs.

Cells that call a VOLATILE library function aren't compared value for value: their right
answer changes between Excel's save and the Sheet's recalculation (WEBSERVICE reads a live
URL). Only a failed call is retried there: an error where Excel had a value.
"""

import time

import openpyxl

from .formula import function_names
from .google import read_sheets, retry, sheet_range, write_formulas

SETTLE_SECONDS = 10
VOLATILE = {"WEBSERVICE", "XL_WEBSERVICE"}


def excel_cached(path, keys):
    """{(sheet, A1): Excel's cached value} for the given cells.

    One pass over each sheet: in read-only mode ws[a1] re-parses the sheet XML from the top on
    every call, which took over 20 minutes for the loop cells of 08_01_Seafood (134k formulas)."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = {}
    try:
        want = {}
        for t, a1 in keys:
            want.setdefault(t, set()).add(a1.replace("$", "").upper())
        for title, cells in want.items():
            if title not in wb.sheetnames:
                continue
            for row in wb[title].iter_rows():
                for c in row:
                    a1 = getattr(c, "coordinate", None)
                    if a1 in cells:
                        out[(title, a1)] = c.value
            for a1 in cells:  # cells beyond the stored rows (empty), as ws[a1] gave them
                out.setdefault((title, a1), None)
    finally:
        wb.close()
    return {(t, a1): out.get((t, a1.replace("$", "").upper())) for t, a1 in keys}


def is_error(v):
    return isinstance(v, str) and v.startswith("#")


# Loose on purpose: this catches failed calls (0 instead of 88), not last-digit
# differences. Excel's own BESSEL functions are only accurate to about 1e-8.
def matches(got, want, tol=1e-6):
    if want is None:
        return got in ("", None, 0)
    if is_error(want):
        return is_error(got)
    if isinstance(want, bool) or isinstance(got, bool):
        return got == want
    if isinstance(want, (int, float)) and isinstance(got, (int, float)):
        return abs(got - want) <= tol * max(1, abs(want))
    return str(got) == str(want)


def settle(sheets, sid, path, cells, rounds=3):
    """Re-enter library cells that disagree with Excel until they agree or rounds run out.

    cells: {(sheet, A1): formula}. Returns {"checked", "retried", "still_different", "volatile"}.
    """
    volatile = {k for k, f in cells.items() if VOLATILE & set(function_names(f))}
    want = excel_cached(path, list(cells))
    keys = [k for k in cells if k in want]

    def ok(k, v):
        if k in volatile:  # only a failed call counts: an error where Excel had a value
            return not (is_error(v) and not is_error(want[k]))
        return matches(v, want[k])

    retried, bad = 0, []
    only = {t for t, _ in keys}  # not the hidden helper/data sheets native mode adds
    for i in range(rounds + 1):
        time.sleep(SETTLE_SECONDS)
        got = read_sheets(sheets, sid, only=only)
        while any(isinstance(got.get(k), str) and got[k].lower().startswith("loading") for k in keys):
            time.sleep(SETTLE_SECONDS)
            got = read_sheets(sheets, sid, only=only)
        bad = [k for k in keys if not ok(k, got.get(k, ""))]
        if not bad or i == rounds:
            break
        # Clear first: re-writing identical formula text would reuse the cached failure.
        ranges = [sheet_range(t, a1) for t, a1 in bad]
        retry(lambda: sheets.spreadsheets().values().batchClear(spreadsheetId=sid, body={"ranges": ranges}).execute())
        write_formulas(sheets, sid, {k: cells[k] for k in bad})
        retried += len(bad)
    return {"checked": len(keys), "retried": retried, "volatile": len(volatile),
            "still_different": [{"cell": f"{t}!{a1}", "excel": want[(t, a1)], "sheets": got.get((t, a1), ""),
                                 "formula": cells[(t, a1)]} for t, a1 in bad]}
