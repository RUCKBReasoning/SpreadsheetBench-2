"""Converter side of the native FORECAST.ETS rules: calibration against Excel's cached values.

Reads every FORECAST.ETS* call in the workbook (openpyxl: the formulas, and with data_only
Excel's cached values), resolves its arguments to the values Excel saw, and groups the calls
that fit the same series (same values, timeline, seasonality, completion, aggregation).

Per group the Python port of the engine (ets_engine.py) scores candidate fits (season length
and constants) against the cached results of the group's calls:

  season    the requested length; when it is detected, also Excel's own answer (a
            FORECAST.ETS.SEASONALITY cell over the same data), the port's detection and 0
  constants the port's ladder choice first, then the constants a cached STAT 1/2/3 cell of the
            group reports, then the constant sets Excel was seen to use over
            library/tests/ets_corpus.json (alpha, beta and gamma are coarse there)

The group's candidate is the one reproducing the most calls (ties: the earlier); a call it
doesn't reproduce takes the first candidate that does. A call none reproduces (most seasonal
fits: Excel's seasonal starting states are unknown) is kept in cached mode: the formula shows
Excel's value while the data and the call's own arguments are unchanged.

Each call gets one XL_ETS row (ets_formula.py for the layout): its id, the fingerprint of the
prepared series with tolerances, the seasonality snapshot, the season length and constants,
the mode, and for cached mode Excel's value with the call's target / level / statistic.
"""

import math
import re
from datetime import date, datetime, time, timedelta

from . import ets_engine as E
from . import ets_formula as F
from ..formula import Call, parse, render

FNS = {
    "FORECAST.ETS": ("target", "values", "timeline", "season", "completion", "aggregation"),
    "FORECAST.ETS.CONFINT": ("target", "values", "timeline", "level", "season", "completion", "aggregation"),
    "FORECAST.ETS.SEASONALITY": ("values", "timeline", "completion", "aggregation"),
    "FORECAST.ETS.STAT": ("values", "timeline", "kind", "season", "completion", "aggregation"),
}
MATCH_TOL = 1e-10  # relative: a candidate reproduces a cached value
FP_TOL = 1e-10

# Constants Excel was seen to use (ets_corpus.json, ets_cases.json STAT 1-3), most common first.
SEEN_TREND = [(0.002, 0.001), (0.9, 0.001), (0.25, 0.001), (0.126, 0.001), (0.1, 0.001), (0.5, 0.001),
              (0.1, 0.099), (0.998, 0.001), (0.75, 0.001), (0.998, 0.099), (5 / 6, 0.001), (0.5, 0.25),
              (2 / 3, 0.001), (0.998, 0.249), (0.998, 0.749), (1 / 6, 1 / 12), (1 / 3, 0.001),
              (0.833333, 0.001), (0.666667, 0.001), (0.166667, 0.0833333), (0.333333, 0.001), (1, 0)]
SEEN_SEASONAL = [(0.126, 0.001, 0.001), (0.751, 0.001, 0.001), (0.002, 0.001, 0.125), (0.251, 0.001, 0.001),
                 (0.501, 0.001, 0.001), (0.002, 0.001, 0.75), (0.002, 0.001, 0.5), (0.251, 0.001, 0.25),
                 (0.5, 0.001, 0.499), (0.25, 0.001, 0.749), (0.9, 0.001, 0.099), (2 / 3, 0.5, 1 / 6),
                 (0.002, 0.001, 0.25), (0.75, 0.001, 0.249), (0.5, 0.499, 0.499), (0.251, 0.25, 0.001),
                 (0.126, 0.125, 0.001), (1 / 3, 1 / 6, 1 / 6), (0.998, 0.099, 0.001)]
ALPHAS = [0.002, 0.1, 0.126, 0.25, 0.251, 0.5, 0.501, 0.75, 0.751, 0.9, 0.998, 1 / 6, 1 / 3, 2 / 3, 5 / 6, 1]
BETAS = [0.001, 0.099, 0.125, 0.249, 0.25, 0.499, 0.5, 0.749, 1 / 12, 1 / 6, 0]

REF_RE = re.compile(r"^(?:(?P<sheet>'(?:[^']|'')+'|[^'!(),{}\"]+)!)?"
                    r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)?(?::\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+)?)?$", re.I)
OMITTED = ("omitted",)


def _serial(v):
    if isinstance(v, datetime):
        d = v - datetime(1899, 12, 30)
        return d.days + d.seconds / 86400 + d.microseconds / 86400e6
    if isinstance(v, date):
        return float((v - date(1899, 12, 30)).days)
    if isinstance(v, time):
        return (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400
    if isinstance(v, timedelta):
        return v.total_seconds() / 86400
    return v


def _col(s):
    n = 0
    for ch in s.upper():
        n = n * 26 + ord(ch) - 64
    return n


class Book:
    """The workbook's FORECAST.ETS* calls with their resolved arguments, grouped and calibrated."""

    def __init__(self, path, names=None):
        import openpyxl
        self.names = names or {}
        self.wf = openpyxl.load_workbook(path, data_only=False)
        self.wv = openpyxl.load_workbook(path, data_only=True)
        self.calls = {}  # (sheet, A1) → [CallRec] in rewrite (bottom-up) order
        for ws in self.wf.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    f = c.value
                    f = getattr(f, "text", f)
                    if isinstance(f, str) and f.startswith("=") and "FORECAST.ETS" in f.upper():
                        recs = self._calls_in(ws.title, c.coordinate, f)
                        if recs:
                            self.calls[(ws.title, c.coordinate)] = recs
        self._calibrate()

    # -- reading ---------------------------------------------------------------------------

    def _calls_in(self, sheet, a1, formula):
        try:
            nodes = parse(formula if formula.startswith("=") else "=" + formula)
        except ValueError:
            return []
        out = []

        def walk(ns):
            for n in ns:
                if isinstance(n, Call):
                    for a in n.args:
                        walk(a)
                    if n.name in FNS:
                        out.append(n)
        walk(nodes)
        bare = [n for n in nodes if not (isinstance(n, str) and n.strip() in ("", "="))]
        cached = self.wv[sheet][a1].value
        recs = []
        for call in out:
            single = len(bare) == 1 and bare[0] is call
            args = {k: _scalar_arg(k, self.resolve(render(call.args[i]) if i < len(call.args) else "", sheet))
                    for i, k in enumerate(FNS[call.name])}
            value = _serial(cached) if single else None
            t = args.get("target")
            if single and t and t != OMITTED and t[0] == "range" and len(t[1]) > 1:
                # a range target spills: Excel's results sit in the cells from the formula's on
                h, w = t[2]
                ws, cell = self.wv[sheet], self.wv[sheet][a1]
                value = [_serial(ws.cell(row=cell.row + i, column=cell.column + j).value)
                         for i in range(h) for j in range(w)]
            recs.append(CallRec(call.name, sheet, a1, args, value))
        return recs

    def resolve(self, text, sheet, depth=0):
        """An argument as Excel saw it: OMITTED, ("num", x), ("str", s), ("range", [values]) or None."""
        t = text.strip()
        if t == "":
            return OMITTED
        if t.upper() in ("TRUE", "FALSE"):
            return ("num", 1.0 if t.upper() == "TRUE" else 0.0)
        try:
            return ("num", float(t))
        except ValueError:
            pass
        if t.startswith('"') and t.endswith('"'):
            return ("str", t[1:-1].replace('""', '"'))
        if t.startswith("-") and len(t) > 1:
            r = self.resolve(t[1:], sheet, depth)
            return ("num", -r[1]) if r and r[0] == "num" else None
        if t.startswith("(") and t.endswith(")"):
            return self.resolve(t[1:-1], sheet, depth)
        m = REF_RE.match(t)
        if m and (m.group("r1") or m.group("c2")):
            sh = m.group("sheet")
            sh = sh[1:-1].replace("''", "'") if sh and sh.startswith("'") else (sh or sheet)
            if sh not in self.wv.sheetnames:
                return None
            ws = self.wv[sh]
            c1, r1 = _col(m.group("c1")), int(m.group("r1") or 1)
            c2 = _col(m.group("c2")) if m.group("c2") else c1
            r2 = int(m.group("r2")) if m.group("r2") else (r1 if m.group("r1") and not m.group("c2") else ws.max_row)
            if not m.group("r1"):  # whole columns A:B
                r1, r2 = 1, ws.max_row
            vals = [_serial(ws.cell(row=r, column=c).value) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
            return ("range", vals, (r2 - r1 + 1, c2 - c1 + 1))
        if depth < 5:
            for scope in (sheet, None):
                d = self.names.get((scope, t.upper()))
                if d is not None:
                    return self.resolve(d.lstrip("="), sheet, depth + 1)
        return None

    # -- calibration -----------------------------------------------------------------------

    def _calibrate(self):
        groups, seas = {}, {}
        for recs in self.calls.values():
            for r in recs:
                if r.data_key is None:
                    continue
                if r.fn == "FORECAST.ETS.SEASONALITY":
                    seas.setdefault(r.data_key, []).append(r)
                else:
                    groups.setdefault(r.fit_key, []).append(r)
        for key, recs in seas.items():
            for r in recs:
                r.prep = _prep(r)
                if r.prep is None:
                    continue
                r.port_value = E.detect(r.prep[2])
                if _number(r.cached) and r.cached != r.port_value:
                    r.mode = F.MODE_CACHED
        for key, recs in groups.items():
            excel_L = [r.cached for r in seas.get(recs[0].data_key, []) if _number(r.cached)]
            _calibrate_group(recs, excel_L)

    def rec(self, cell, fn, ctx_cache):
        """The CallRec for the next `fn` call translated in `cell` (calls come bottom-up)."""
        recs = [r for r in self.calls.get(cell, []) if r.fn == fn]
        if not recs:
            return None
        k = ctx_cache.get(("ets_seen", cell, fn), 0)
        ctx_cache[("ets_seen", cell, fn)] = k + 1
        return recs[k % len(recs)]


class CallRec:
    def __init__(self, fn, sheet, a1, args, cached):
        self.fn, self.sheet, self.a1, self.args, self.cached = fn, sheet, a1, args, cached
        self.prep = None
        self.L = None
        self.constants = None  # (alpha, beta, gamma) of the row
        self.mode = 0  # 0 port's choice / no check possible, 1 calibrated, 2 cached
        self.port_value = None
        v, x = args.get("values"), args.get("timeline")
        ok = all(args.get(k) is not None and (args.get(k) == OMITTED or args.get(k)[0] == "num")
                 for k in ("completion", "aggregation"))
        if v and x and v[0] == "range" and x[0] == "range" and ok:
            self.data_key = (tuple(v[1]), tuple(x[1]), _key(args.get("completion")), _key(args.get("aggregation")))
            s = args.get("season", OMITTED)
            self.fit_key = None if s is None or (s != OMITTED and s[0] != "num") else self.data_key + (_key(s),)
            if self.fn != "FORECAST.ETS.SEASONALITY" and self.fit_key is None:
                self.data_key = None
        else:
            self.data_key = self.fit_key = None

    @property
    def season(self):
        s = self.args.get("season", OMITTED)
        return None if s == OMITTED else s[1]

    def scalar(self, name, default=None):
        a = self.args.get(name, OMITTED)
        if a == OMITTED:
            return default
        if a is None:
            return None
        if a[0] == "num":
            return a[1]
        if a[0] == "range" and len(a[1]) == 1 and _number(a[1][0]):
            return float(a[1][0])
        return None

    def targets(self):
        """The targets of a range target (row by row), or None."""
        t = self.args.get("target")
        if t and t != OMITTED and t[0] == "range" and len(t[1]) > 1 and all(_number(v) for v in t[1]):
            return [float(v) for v in t[1]]
        return None

    @property
    def shape(self):
        return self.args["target"][2] if self.targets() else None

    def twin_key(self):
        ts = self.targets()
        return (self.fn, tuple(ts) if ts else self.scalar("target"), self.scalar("level", 0.95), self.scalar("kind"))

    def checkable(self):
        """Its own cached value can say whether a candidate fit reproduces Excel."""
        ts = self.targets()
        if ts is not None and self.fn != "FORECAST.ETS.STAT":
            ok = isinstance(self.cached, list) and len(self.cached) == len(ts) and all(_number(v) for v in self.cached)
            return ok and (self.fn != "FORECAST.ETS.CONFINT" or self.scalar("level", 0.95) is not None)
        if not _number(self.cached):
            return False
        if self.fn == "FORECAST.ETS.STAT":
            k = self.scalar("kind")
            return k is not None and 1 <= math.trunc(k) <= 7
        if self.scalar("target") is None:
            return False
        return self.fn != "FORECAST.ETS.CONFINT" or self.scalar("level", 0.95) is not None

    def value(self, fit):
        """This call's result under a fit (None on an error)."""
        try:
            ts = self.targets()
            if self.fn == "FORECAST.ETS":
                out = [fit.forecast(t) for t in ts or [self.scalar("target")]]
                return out if ts else out[0]
            if self.fn == "FORECAST.ETS.CONFINT":
                out = [fit.confint(t, self.scalar("level", 0.95)) for t in ts or [self.scalar("target")]]
                return out if ts else out[0]
            return fit.stat(math.trunc(self.scalar("kind")))
        except (E.EtsError, ValueError, ZeroDivisionError, OverflowError, TypeError):
            return None

    def row(self, row_id, season_expr):
        """The XL_ETS row (ets_formula.py layout)."""
        x0, step, y = self.prep
        n = len(y)
        sy = sum(y)
        siy = sum(i * v for i, v in enumerate(y))
        syy = sum(v * v for v in y)
        say = sum(abs(v) for v in y)
        out = [row_id, n, x0, step, sy, siy, syy,
               0.5, FP_TOL * (1 + abs(x0)), FP_TOL * abs(step), FP_TOL * (1 + say), FP_TOL * (1 + n * say), FP_TOL * (1 + syy)]
        if season_expr:
            s = self.args.get("season")
            out.append(-1 if s is None or s == OMITTED or (s[0] == "range" and s[1][0] in (None, "")) else (self.scalar("season") or 0))
        else:
            out.append("")
        if self.fn == "FORECAST.ETS.SEASONALITY":
            out += ["", "", "", "", self.mode, self.cached if self.mode == F.MODE_CACHED else "", "", ""]
            return out
        a, b, g = self.constants
        out += [self.L, a, b, g, self.mode]
        cached = self.mode == F.MODE_CACHED
        ts = self.targets()
        out.append(self.cached if cached and not ts else "")
        if self.fn == "FORECAST.ETS.STAT":
            out += [self.scalar("kind") if cached else "", ""]
        else:
            out += [self.scalar("target") if cached and not ts else "",
                    (self.scalar("level", 0.95) if cached else "") if self.fn == "FORECAST.ETS.CONFINT" else ""]
            if cached and ts:  # range target: its targets, then Excel's results, after the fixed columns
                out += ts + list(self.cached)
        return out


def _scalar_arg(name, a):
    """A one-cell reference for a scalar argument as the value it holds (blank = omitted)."""
    if name in ("values", "timeline") or a is None or a == OMITTED or a[0] != "range" or len(a[1]) != 1:
        return a
    v = a[1][0]
    if v is None or v == "":
        return OMITTED
    if isinstance(v, bool):
        return ("num", 1.0 if v else 0.0)
    return ("num", float(v)) if _number(v) else None


def _key(a):
    return None if a == OMITTED else a[1]


def _number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)


def _prep(r):
    try:
        return E.prepare(r.args["values"][1], r.args["timeline"][1], _key(r.args.get("completion", OMITTED)),
                         _key(r.args.get("aggregation", OMITTED)))
    except (E.EtsError, ValueError, TypeError, IndexError, ZeroDivisionError):
        return None


def _close(a, b):
    if isinstance(b, list):
        return isinstance(a, list) and len(a) == len(b) and all(_close(x, y) for x, y in zip(a, b))
    return a is not None and _number(a) and abs(a - b) <= MATCH_TOL * max(1, abs(b))


def _candidates(L, port, hints):
    """(alpha, beta, gamma) to try for season length L, in preference order."""
    out = [port] if port else []
    out += hints
    if L:
        out += SEEN_SEASONAL
    else:
        out += [(a, b, 0.0) for a, b in SEEN_TREND]
        out += [(a, b, 0.0) for a in ALPHAS for b in BETAS + [a - 0.001] if b <= a]
    seen, uniq = set(), []
    for c in out:
        c = (float(c[0]), float(c[1]), float(c[2]) if L else 0.0)
        if c not in seen:
            seen.add(c)
            uniq.append(c)
    return uniq


def _calibrate_group(recs, excel_L):
    prep = _prep(recs[0])
    for r in recs:
        r.prep = prep
    if prep is None:
        return
    y = prep[2]
    season = recs[0].season
    try:
        port_L = E.season_of(season, y)
    except E.EtsError:
        for r in recs:
            r.prep = None
        return
    Ls = [port_L]
    if season is None or season == 1:
        def cut(L):
            return 0 if L and len(y) < 3 * L else L
        Ls = [cut(int(L)) for L in excel_L] + [port_L, 0]
    Ls = list(dict.fromkeys(Ls))
    # constants a cached STAT 1/2/3 reports directly
    stat = {}
    for r in recs:
        if r.fn == "FORECAST.ETS.STAT" and _number(r.cached) and r.scalar("kind") in (1, 2, 3):
            stat[int(r.scalar("kind"))] = r.cached
    hints = []
    if 1 in stat:
        hints.append((stat[1], stat.get(2, E.BETA), stat.get(3, E.GAMMA0)))
    port = E.Fit(prep, port_L)
    port_c = (port.alpha, port.beta, port.gamma if port_L else 0.0)
    check = [r for r in recs if r.checkable()]
    tried = []  # (L, constants, fit, set of matched recs)
    best = None
    for L in Ls:
        if L and 3 * L > len(y):
            continue
        cands = _candidates(L, port_c if L == port_L else (E.ladder(y, L, E.init(y, L)), E.BETA, E.GAMMA0), hints)
        for c in cands:
            fit = port if (L == port_L and c == port_c) else E.Fit(prep, L, c)
            hit = {id(r) for r in check if _close(r.value(fit), r.cached)}
            # STAT 3 of a trend-only fit is the tiny gamma, whatever gamma the row holds
            tried.append((L, c, fit, hit))
            if best is None or len(hit) > len(best[3]):
                best = tried[-1]
            if check and len(hit) == len(check):
                break
        if check and len(best[3]) == len(check):
            break
    if best is None:
        best = (port_L, port_c, port, set())
    for r in recs:
        r.port_value = r.value(port) if r.fn != "FORECAST.ETS.SEASONALITY" else None
        if r in check and id(r) not in best[3]:
            alt = next((t for t in sorted(tried, key=lambda t: -len(t[3])) if id(r) in t[3]), None)
            if alt is not None:
                r.L, r.constants, r.mode = alt[0], alt[1], 1
            else:
                r.L, r.constants, r.mode = best[0], best[1], F.MODE_CACHED
        else:
            r.L, r.constants = best[0], best[1]
            r.mode = 1 if r in check else 0
    # A call inside a larger formula has no cached value of its own; the same call (same
    # function and arguments over the same data) alone in another cell gives Excel's value.
    twins = {r.twin_key(): r for r in check}
    for r in recs:
        t = twins.get(r.twin_key()) if r not in check else None
        if t is not None:
            r.L, r.constants, r.mode = t.L, t.constants, t.mode
            if t.mode == F.MODE_CACHED:
                r.cached = t.cached
