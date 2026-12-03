"""Python port of library/_helpers/ets_engine.js (ETS_CONFIG_ as shipped: ladder optimiser,
dummies seasonal start, first-peak detection), for the converter side of the native
FORECAST.ETS rules (convert/native/ets.py): it fits the port's own choice and scores the
calibration candidates against Excel's cached values.

Exactly the JS engine's arithmetic (checked against it over library/tests/ets_corpus.json by
convert/test_native_ets.py). Errors are raised as EtsError(code).
"""

import math
from statistics import NormalDist

LADDER = (0.002, 0.1, 0.126, 0.25, 0.5, 0.75, 0.9, 0.998)
BETA = 0.001
GAMMA0 = 0.1  # the start point's gamma: the ladder never moves it
TOL = 1e-12
THRESHOLD = 0.35
TINY_GAMMA = 2.220446049250313e-16  # STAT 3 without a season

SHORT_SLOPE = {
    4: [w / 28 for w in (-8, -3, 2, 9)],
    5: [w / 140 for w in (-26, -13, -5, 13, 31)],
    6: [w / 980 for w in (-90, -124, -53, 18, 89, 160)],
}


class EtsError(Exception):
    def __init__(self, code):
        super().__init__(code)
        self.code = code


def _blank(v):
    return v is None or v == ""


def _is_err(v):
    return isinstance(v, str) and v.startswith("#")


def _num(v):
    if _is_err(v):
        raise EtsError(v)
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if _blank(v):
        return 0.0
    try:
        return float(str(v).strip())
    except ValueError:
        raise EtsError("#VALUE!") from None


def _agg(code, v):
    if code == 1:
        s = 0.0
        for x in v:
            s += x
        return s / len(v)
    if code in (2, 3):
        return float(len(v))
    if code == 4:
        return max(v)
    if code == 5:
        s = sorted(v)
        m = len(s) >> 1
        return s[m] if len(s) % 2 else (s[m - 1] + s[m]) / 2
    if code == 6:
        return min(v)
    s = 0.0
    for x in v:
        s += x
    return s


def _precision12(d):
    """+d.toPrecision(12)"""
    return float(f"{d:.11e}")


def step_of(xs):
    counts = {}
    for i in range(1, len(xs)):
        d = _precision12(xs[i] - xs[i - 1])
        counts[d] = counts.get(d, 0) + 1
    best = None
    for d in sorted(counts):
        if best is None or counts[d] > counts[best]:
            best = d
    return best


def prepare(values, timeline, completion=None, aggregation=None):
    """Flat value/timeline lists (None or "" = blank) → (x0, step, y)."""
    ys, xs = list(values), list(timeline)
    if len(ys) != len(xs):
        raise EtsError("#N/A")
    while ys and _blank(ys[-1]) and _blank(xs[-1]):
        ys.pop()
        xs.pop()
    agg = 1 if _blank(aggregation) else math.trunc(_num(aggregation))
    if agg < 1 or agg > 7:
        raise EtsError("#NUM!")
    comp = 1 if _blank(completion) else math.trunc(_num(completion))
    if comp not in (0, 1):
        raise EtsError("#NUM!")
    pts = []
    for y, x in zip(ys, xs):
        if _is_err(y) or _is_err(x):
            raise EtsError(y if _is_err(y) else x)
        if _blank(x):
            raise EtsError("#VALUE!")
        if _blank(y):
            continue
        if not isinstance(y, (int, float)) or isinstance(y, bool):
            raise EtsError("#VALUE!")
        pts.append((float(x), float(y)))
    pts.sort(key=lambda p: p[0])
    gx, gy = [], []
    j = 0
    while j < len(pts):
        k, grp = j, []
        while k < len(pts) and pts[k][0] == pts[j][0]:
            grp.append(pts[k][1])
            k += 1
        gx.append(pts[j][0])
        gy.append(_agg(agg, grp))
        j = k
    if len(gx) < 2:
        raise EtsError("#NUM!")
    step = step_of(gx)
    n = _jsround((gx[-1] - gx[0]) / step) + 1
    y = [None] * n
    have = [False] * n
    for p in range(len(gx)):
        idx = _jsround((gx[p] - gx[0]) / step)
        y[idx] = gy[p]
        have[idx] = True
    for q in range(n):
        if have[q]:
            continue
        if not comp:
            y[q] = 0.0
            continue
        lft, rgt = q - 1, q + 1
        while not have[rgt]:
            rgt += 1
        y[q] = y[lft] + (y[rgt] - y[lft]) * (q - lft) / (rgt - lft)
    return gx[0], step, y


def _jsround(v):
    return math.floor(v + 0.5)


def slope(y):
    n = len(y)
    mx = (n - 1) / 2
    my = 0.0
    for v in y:
        my += v / n
    sxy = sxx = 0.0
    for j, v in enumerate(y):
        sxy += (j - mx) * (v - my)
        sxx += (j - mx) * (j - mx)
    return sxy / sxx if sxx else 0.0


def window(n):
    if n <= 10:
        return n
    w = 3 * n / 8
    f = math.floor(w)
    if w - f == 0.5:
        w = f + 1 if f % 2 else f
    else:
        w = _jsround(w)
    return min(w, max(10, _jsround(n / 5)))


def season_init(y, L):
    b = slope(y)
    acc, c = [0.0] * L, [0] * L
    for i, v in enumerate(y):
        acc[i % L] += v - b * i
        c[i % L] += 1
    s, tot = [], 0.0
    for k in range(L):
        s.append(acc[k] / c[k])
        tot += acc[k] / c[k]
    return [v - tot / L for v in s]


def init(y, L):
    if not L:
        w = SHORT_SLOPE.get(len(y))
        if w:
            b0 = 0.0
            for i, v in enumerate(y):
                b0 += v * w[i]
        else:
            b0 = slope(y)
        return {"l": y[0] - b0, "b": b0, "s": None}
    s = season_init(y, L)
    dt = [v - s[i % L] for i, v in enumerate(y)]
    b1 = slope(dt)
    return {"l": y[0] - b1 - s[0], "b": b1, "s": s}


def run(y, L, a, b, g, st):
    lvl, tr = st["l"], st["b"]
    s = list(st["s"]) if st["s"] else []
    n = len(y)
    f, e = [0.0] * n, [0.0] * n
    for i in range(n):
        si = s[i % L] if L else 0
        f[i] = lvl + tr + si
        e[i] = y[i] - f[i]
        lvl = lvl + tr + a * e[i]
        tr = tr + b * e[i]
        if L:
            s[i % L] = si + g * e[i]
    return {"l": lvl, "b": tr, "s": s, "f": f, "e": e, "n": n, "L": L}


def sse(r):
    t = 0.0
    for e in r["e"]:
        t += e * e
    return t


def ladder(y, L, st):
    best = None
    for a in LADDER:
        f = sse(run(y, L, a, BETA, GAMMA0, st))
        if best is None or f < best[1] - TOL:
            best = (a, f)
    return best[0]


def detect(y):
    n = len(y)
    b = slope(y)
    d = [v - b * i for i, v in enumerate(y)]
    m = 0.0
    for v in d:
        m += v
    m /= n
    den = 0.0
    for v in d:
        den += (v - m) * (v - m)
    if not den:
        return 0
    acf = [0.0, 1.0]
    for lag in range(2, n // 2 + 1):
        num = 0.0
        for t in range(lag, n):
            num += (d[t] - m) * (d[t - lag] - m)
        acf.append(num / den)
    for k in range(2, len(acf)):
        peak = acf[k] > acf[k - 1] and (k + 1 >= len(acf) or acf[k] >= acf[k + 1])
        if peak and acf[k] > THRESHOLD:
            return k
    return 0


def season_of(seasonality, y):
    """The season length a fit uses: requested (None/blank/1 = detect), dropped if n < 3L."""
    if _blank(seasonality) or _num(seasonality) == 1:
        L = detect(y)
    else:
        L = math.trunc(_num(seasonality))
        if L < 0:
            raise EtsError("#NUM!")
    if L and len(y) < 3 * L:
        L = 0
    return L


class Fit:
    """A fit at given constants (or the port's own: constants=None)."""

    def __init__(self, prep, L, constants=None):
        self.x0, self.step, self.y = prep
        self.L = L
        self.n = len(self.y)
        self.st = init(self.y, L)
        if constants is None:
            constants = (ladder(self.y, L, self.st), BETA, GAMMA0)
        self.alpha, self.beta, self.gamma = constants
        self.r = run(self.y, L, self.alpha, self.beta, self.gamma if L else 0, self.st)

    def h(self, x):
        return (x - self.x0) / self.step - (self.n - 1)

    def forecast(self, x):
        r, h = self.r, self.h(x)
        s = 0.0
        if self.L:
            k = _jsround(h)
            s = r["s"][((self.n - 1 + k) % self.L + self.L) % self.L]
        return r["l"] + h * r["b"] + s

    def confint(self, x, level=0.95):
        if not (0 < level < 1):
            raise EtsError("#NUM!")
        h = max(1, _jsround(self.h(x)))
        sigma = math.sqrt(sse(self.r) / self.n)
        v = 1.0
        for j in range(1, h):
            v += (self.alpha + self.beta * j) ** 2
        return NormalDist().inv_cdf((1 + level) / 2) * sigma * math.sqrt(v)

    def stat(self, k):
        if k == 1:
            return self.alpha
        if k == 2:
            return self.beta
        if k == 3:
            return self.gamma if self.L else TINY_GAMMA
        if k == 8:
            return self.step
        n, e, y, f = self.n, self.r["e"], self.y, self.r["f"]
        w = window(n)
        s0 = 0 if w == n else n - w
        cnt = n - s0
        mae = mse = smape = 0.0
        for i in range(s0, n):
            mae += abs(e[i]) / cnt
            mse += e[i] * e[i] / cnt
            den = abs(y[i]) + abs(f[i])
            smape += 2 * abs(e[i]) / den / cnt if den else 0
        if k == 6:
            return mae
        if k == 7:
            return math.sqrt(mse)
        if k == 5:
            return smape
        hi = s0 or n
        naive = 0.0
        for i in range(1, hi):
            naive += abs(y[i] - y[i - 1]) / (hi - 1)
        return mae / naive if naive else 0.0


def fit(values, timeline, seasonality=None, completion=None, aggregation=None, constants=None):
    prep = prepare(values, timeline, completion, aggregation)
    return Fit(prep, season_of(seasonality, prep[2]), constants)
