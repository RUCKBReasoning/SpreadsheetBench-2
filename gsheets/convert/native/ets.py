"""Native rules: FORECAST.ETS, .CONFINT, .SEASONALITY, .STAT (see convert/native/__init__.py).

Behaviour matched: library/functions/FORECAST_ETS*.js over library/_helpers/ets_engine.js (the
engine fitted to desktop Excel; library/tests/ets_findings.md). Each call becomes one live LET
(ets_formula.py) that runs the engine in the Sheet: prepare, season detection, the 8-alpha
ladder in one vectorised REDUCE pass, forecast / CONFINT / STAT. On its own that equals the
Apps Script library.

Calibration (ets_calib.py) makes it reproduce Excel at conversion: per call, a row of the hidden
XL_ETS block holds the season length and constants that reproduce Excel's cached results (found
by scoring candidates with a Python port of the engine, ets_engine.py), keyed to a fingerprint
of the series. While the data are the converted ones the formula runs the model with those
constants (exact for trend-only fits, where only the constants were unknown); once they change
it runs the library's own choice, as the Apps Script version does. A call no candidate
reproduces (seasonal fits: Excel's seasonal starting states are unknown) keeps Excel's value
while its data and arguments are unchanged (cached mode, with a cell note).
"""

from . import NativeRule
from . import ets_formula as F
from .util import arg, err, lit_int, lit_num

NOTE = ("{fn}: shows Excel's value while its data and arguments are unchanged (Excel's {what} isn't "
        "reproduced here); after an edit it recalculates with the library's model.")


def _season(text):
    """("omitted"|"literal"|"expr", value) for a seasonality argument."""
    if text is None:
        return ("omitted", None)
    v = lit_num(text)
    return ("literal", float(v)) if v is not None else ("expr", text)


def _calibration(ctx, fn):
    """The call's calibration record (ets_calib.CallRec), or None (no workbook, unresolved args)."""
    if ctx is None or ctx.cell is None or ctx.path is None:
        return None
    book = ctx.cache.get("ets_book")
    if book is None:
        from .ets_calib import Book
        try:
            book = Book(ctx.path, ctx.names)
        except Exception:  # an unreadable workbook only costs the calibration
            book = False
        ctx.cache["ets_book"] = book
    if not book:
        return None
    rec = book.rec(ctx.cell, fn, ctx.cache)
    if rec is None or rec.prep is None:
        return None
    return rec


def _row(ctx, fn, season_expr):
    """Write the call's XL_ETS row; returns (its id, the range target's shape in cached mode);
    the id is None without calibration (the plain port)."""
    rec = _calibration(ctx, fn)
    if rec is None:
        return None, None
    if fn == "FORECAST.ETS.SEASONALITY" and rec.mode != F.MODE_CACHED:
        return None, None  # the live detection already gives Excel's answer
    rows = ctx.rows.setdefault(F.TABLE, {})
    key = (rec.sheet, rec.a1, fn, id(rec))
    row_id = rows[key][0] if key in rows else len(rows) + 1
    rows[key] = rec.row(row_id, season_expr)
    ctx.need(F.TABLE)
    if rec.mode == F.MODE_CACHED:
        what = "seasonality detection" if fn == "FORECAST.ETS.SEASONALITY" else (
            "seasonal fit" if rec.L else "fit")
        ctx.notes[(rec.sheet, rec.a1)] = NOTE.format(fn=fn, what=what)
    return row_id, (rec.shape if rec.mode == F.MODE_CACHED and fn != "FORECAST.ETS.SEASONALITY" else None)


def forecast_ets(args, ctx):
    T, V, X = arg(args, 0), arg(args, 1), arg(args, 2)
    if not (T and V and X):
        return None
    season = _season(arg(args, 3))
    C, A = arg(args, 4, "1"), arg(args, 5, "1")
    row, shape = _row(ctx, "FORECAST.ETS", season[0] == "expr")
    return F.forecast(T, V, X, season, C, A, row, shape)


def forecast_ets_confint(args, ctx):
    T, V, X = arg(args, 0), arg(args, 1), arg(args, 2)
    if not (T and V and X):
        return None
    level = arg(args, 3, "0.95")
    season = _season(arg(args, 4))
    C, A = arg(args, 5, "1"), arg(args, 6, "1")
    row, shape = _row(ctx, "FORECAST.ETS.CONFINT", season[0] == "expr")
    return F.confint(T, V, X, level, season, C, A, row, shape)


def forecast_ets_seasonality(args, ctx):
    V, X = arg(args, 0), arg(args, 1)
    if not (V and X):
        return None
    C, A = arg(args, 2, "1"), arg(args, 3, "1")
    return F.seasonality(V, X, C, A, _row(ctx, "FORECAST.ETS.SEASONALITY", False)[0])


def forecast_ets_stat(args, ctx):
    V, X, K = arg(args, 0), arg(args, 1), arg(args, 2)
    if not (V and X and K):
        return None
    season = _season(arg(args, 3))
    C, A = arg(args, 4, "1"), arg(args, 5, "1")
    k = lit_num(K)
    if k is not None:
        k = int(k) if k >= 0 else -int(-k)  # TRUNC
        if not 1 <= k <= 8:
            return err("#NUM!")
    else:
        k = K
    row = None if k == 8 else _row(ctx, "FORECAST.ETS.STAT", season[0] == "expr")[0]
    if k == 8:
        _calibration(ctx, "FORECAST.ETS.STAT")  # keep the per-cell call count in step
    return F.stat(V, X, k, season, C, A, row)


_TARGET = ("ARRAYFORMULA, LET, LAMBDA, MAP, REDUCE, TOCOL, SEQUENCE, FILTER, SORT, UNIQUE, CHOOSEROWS, "
           "CHOOSECOLS, HSTACK, VSTACK, XLOOKUP, COUNTIF, SUMPRODUCT, SUMSQ, ROUND, LOG10, MOD, INDEX")
RULES = {
    "FORECAST.ETS": NativeRule(
        _TARGET, forecast_ets,
        "live port of the library's ETS engine (prepare, detection, 8-alpha ladder in one REDUCE); "
        "constants calibrated to Excel's cached results in hidden XL_ETS rows while the data are "
        "unchanged; Excel's value kept for calls no candidate reproduces (seasonal fits)", cell=True),
    "FORECAST.ETS.CONFINT": NativeRule(
        _TARGET + ", NORM.S.INV, NORM.S.DIST", forecast_ets_confint,
        "as FORECAST.ETS, radius z*sqrt(SSE/n)*sqrt(1+sum (alpha+beta j)^2) in closed form; z = "
        "NORM.S.INV refined by one Newton step on NORM.S.DIST", cell=True),
    "FORECAST.ETS.SEASONALITY": NativeRule(
        _TARGET, forecast_ets_seasonality,
        "live detection (first autocorrelation peak above 0.35); Excel's value kept while the data "
        "are unchanged where the detection differs from it", cell=True),
    "FORECAST.ETS.STAT": NativeRule(
        _TARGET, forecast_ets_stat,
        "as FORECAST.ETS; STAT 4-7 over the engine's holdout window, 8 = the step", cell=True),
}
