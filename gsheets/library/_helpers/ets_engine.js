// @requires: core
// @source: excel-fitted
//
// Excel's FORECAST.ETS family: one fit shared by FORECAST.ETS, .CONFINT, .SEASONALITY and
// .STAT (AAA exponential smoothing). Fitted against desktop Excel with
// library/tests/ets_corpus.json; see library/tests/ets_findings.md.
//
// Exact (given Excel's constants): the trend-only model, its CONFINT and STAT 4-7.
// Searched by library/tests/ets_search.js: how Excel picks alpha/beta/gamma, its seasonal
// starting states and its seasonality detection. ETS_CONFIG_ holds the best choices found;
// the search passes its own config to etsFit_ instead.

var ETS_CONFIG_ = {
  // optimiser
  // Best found so far (ets_search.js --target optimiser, 400 iterations, 2026-10-30): the best
  // alpha of a fixed ladder by one-step SSE, beta at 0.001. Holdout: alpha exact 41/72 series.
  objective: "sse",          // sse | sse_train | sse_holdout | mae | mse_train
  method: "ladder",          // ladder | nelder_mead | grid | coordinate | halving
  ladder: [0.002, 0.1, 0.126, 0.25, 0.5, 0.75, 0.9, 0.998],
  betaLadder: [0.001],
  nmDims: 2,                 // Nelder-Mead over (alpha, beta) or (alpha, beta, gamma) even without a season
  nmSimplex: "axis",         // axis | toward_lo (or explicit nmVertices)
  nmBudget: 0,               // max cost evaluations (0 = no limit beyond iterations)
  nmReturn: "best",          // best | centroid
  nmInfeasible: "clamp",     // clamp | penalty
  start: [0.5, 0.1, 0.1],    // alpha, beta, gamma starting point
  step0: 0.25,               // initial simplex / coordinate step
  lo: 0.001, hi: 0.999,      // bounds for each constant
  betaGap: 0.001,            // beta <= alpha - betaGap (0 = no constraint)
  iterations: 60,            // optimiser iterations
  tol: 1e-12,
  fallback: "none",          // none | naive_if_better: forecast with alpha 1, beta 0 when that scores better
  optInit: "same",           // starting states the optimiser scores with: same | first_diff | zero_slope | ends | train_ls
  // seasonal model
  seasonInit: "dummies",     // dummies | window_mean
  seasonWindowStart: 1,      // first index of the seasonal-estimate window
  seasonWindowPeriods: 2,    // periods in that window
  seasonUpdate: "state",     // state: s += gamma*e | component
  // detection
  detectThreshold: 0.35,
  detectRule: "first_peak",  // first_peak | max_peak
};

// Trend-only starting slope for n = 4..6: not the least-squares slope but these fixed weights on
// the values (fitted exactly, residual 1e-14, on 45 corpus series; the rule behind them is open).
var ETS_SHORT_SLOPE_ = {
  4: [-8, -3, 2, 9].map(function (w) { return w / 28; }),
  5: [-26, -13, -5, 13, 31].map(function (w) { return w / 140; }),
  6: [-90, -124, -53, 18, 89, 160].map(function (w) { return w / 980; }),
};

var ETS_AGG_ = {
  1: function (v) { return v.reduce(function (a, b) { return a + b; }, 0) / v.length; },
  2: function (v) { return v.length; },
  3: function (v) { return v.length; },
  4: function (v) { return Math.max.apply(null, v); },
  5: function (v) {
    var s = v.slice().sort(function (a, b) { return a - b; }), m = s.length >> 1;
    return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
  },
  6: function (v) { return Math.min.apply(null, v); },
  7: function (v) { return v.reduce(function (a, b) { return a + b; }, 0); },
};

/**
 * values/timeline (ranges) → {x0, step, y: values on the regular grid}.
 * Sorts, aggregates duplicate timestamps (1 AVERAGE ... 7 SUM; Excel rejects 0),
 * finds the step and fills gaps (completion 1: linear interpolation, 0: zeros).
 */
function etsPrepare_(values, timeline, completion, aggregation) {
  var ys = flat_([values]), xs = flat_([timeline]);
  if (ys.length !== xs.length) xlErr_("#N/A", "values and timeline differ in size");
  // trailing blanks are dropped; any other blank is an error
  while (ys.length && isBlank_(ys[ys.length - 1]) && isBlank_(xs[xs.length - 1])) { ys.pop(); xs.pop(); }
  var agg = omitted_(aggregation) ? 1 : int_(aggregation, "aggregation");
  if (!ETS_AGG_[agg]) xlErr_("#NUM!", "aggregation must be 1-7");
  var comp = omitted_(completion) ? 1 : int_(completion, "data_completion");
  if (comp !== 0 && comp !== 1) xlErr_("#NUM!", "data_completion must be 0 or 1");
  var pts = [];
  for (var i = 0; i < ys.length; i++) {
    if (isErr_(ys[i]) || isErr_(xs[i])) xlErr_(errCode_(isErr_(ys[i]) ? ys[i] : xs[i]));
    if (isBlank_(xs[i])) xlErr_("#VALUE!", "blank timeline");
    if (isBlank_(ys[i])) continue;
    pts.push([numOf_(xs[i]), num_(ys[i], "values")]);
  }
  pts.sort(function (a, b) { return a[0] - b[0]; });
  var gx = [], gy = [];
  for (var j = 0; j < pts.length;) {
    var k = j, grp = [];
    while (k < pts.length && pts[k][0] === pts[j][0]) grp.push(pts[k++][1]);
    gx.push(pts[j][0]);
    gy.push(ETS_AGG_[agg](grp));
    j = k;
  }
  if (gx.length < 2) xlErr_("#NUM!", "need at least 2 points");
  var step = etsStep_(gx);
  var n = Math.round((gx[gx.length - 1] - gx[0]) / step) + 1, y = new Array(n), have = new Array(n);
  for (var p = 0; p < gx.length; p++) {
    var idx = Math.round((gx[p] - gx[0]) / step);
    y[idx] = gy[p];
    have[idx] = true;
  }
  for (var q = 0; q < n; q++) {
    if (have[q]) continue;
    if (!comp) { y[q] = 0; continue; }
    var lft = q - 1, rgt = q + 1;
    while (!have[rgt]) rgt++;
    y[q] = y[lft] + (y[rgt] - y[lft]) * (q - lft) / (rgt - lft);
    have[q] = false;
  }
  return { x0: gx[0], step: step, y: y };
}

/** The timeline step: the most common gap between consecutive timestamps (smallest on ties). */
function etsStep_(xs) {
  var counts = {}, best = null;
  for (var i = 1; i < xs.length; i++) {
    var d = +(xs[i] - xs[i - 1]).toPrecision(12);
    counts[d] = (counts[d] || 0) + 1;
  }
  Object.keys(counts).map(Number).sort(function (a, b) { return a - b; }).forEach(function (d) {
    if (best === null || counts[d] > counts[best]) best = d;
  });
  return best;
}

/** Least-squares slope of y against its index. */
function etsSlope_(y) {
  var n = y.length, mx = (n - 1) / 2, my = 0, sxy = 0, sxx = 0;
  for (var i = 0; i < n; i++) my += y[i] / n;
  for (var j = 0; j < n; j++) { sxy += (j - mx) * (y[j] - my); sxx += (j - mx) * (j - mx); }
  return sxx ? sxy / sxx : 0;
}

/**
 * Excel's holdout window for the error statistics: the whole series up to n = 10, else
 * round-half-even(3n/8) capped at max(10, round(n/5)) (n = 60 gives 12; the cap is fitted on
 * n <= 60 only).
 */
function etsWindow_(n) {
  if (n <= 10) return n;
  var w = 3 * n / 8, f = Math.floor(w);
  w = w - f === 0.5 ? (f % 2 ? f + 1 : f) : Math.round(w);
  return Math.min(w, Math.max(10, Math.round(n / 5)));
}

/**
 * Run the smoothing at given constants. L = 0 is the trend-only model:
 *   f = l + b (+ s), e = y - f, l += b + alpha e, b += beta e (, s += gamma e)
 * with b0 = least-squares slope, l0 = y0 - b0 (the first forecast equals y0).
 */
function etsRun_(y, L, a, b, g, init) {
  var n = y.length, lvl = init.l, tr = init.b, s = init.s ? init.s.slice() : [], f = new Array(n), e = new Array(n);
  for (var i = 0; i < n; i++) {
    var si = L ? s[i % L] : 0;
    f[i] = lvl + tr + si;
    e[i] = y[i] - f[i];
    lvl = lvl + tr + a * e[i];
    tr = tr + b * e[i];
    if (L) s[i % L] = si + g * e[i];
  }
  return { l: lvl, b: tr, s: s, f: f, e: e, n: n, L: L };
}

/** Starting states. Trend-only: exact. Seasonal: per config (searched). */
function etsInit_(y, L, cfg) {
  if (!L) {
    var w = ETS_SHORT_SLOPE_[y.length], b0 = w ? y.reduce(function (a, v, i) { return a + v * w[i]; }, 0) : etsSlope_(y);
    return { l: y[0] - b0, b: b0 };
  }
  var s = etsSeasonInit_(y, L, cfg), dt = y.map(function (v, i) { return v - s[i % L]; });
  var b1 = etsSlope_(dt);
  return { l: y[0] - b1 - s[0], b: b1, s: s };
}

function etsSeasonInit_(y, L, cfg) {
  var s = [], i, k;
  if (cfg.seasonInit === "window_mean") {
    var st = Math.min(cfg.seasonWindowStart, Math.max(0, y.length - L)), m = Math.min(cfg.seasonWindowPeriods * L, y.length - st);
    var sum = new Array(L).fill(0), cnt = new Array(L).fill(0), mean = 0;
    for (i = st; i < st + m; i++) mean += y[i] / m;
    for (i = st; i < st + m; i++) { sum[i % L] += y[i] - mean; cnt[i % L]++; }
    for (k = 0; k < L; k++) s.push(cnt[k] ? sum[k] / cnt[k] : 0);
    return s;
  }
  // dummies: least squares of y on index + season dummies (sum of seasonals 0)
  var b = etsSlope_(y), resid = y.map(function (v, j) { return v - b * j; });
  var acc = new Array(L).fill(0), c = new Array(L).fill(0), tot = 0;
  for (i = 0; i < y.length; i++) { acc[i % L] += resid[i]; c[i % L]++; }
  for (k = 0; k < L; k++) { s.push(acc[k] / c[k]); tot += acc[k] / c[k]; }
  return s.map(function (v) { return v - tot / L; });
}

/** Starting states the optimiser scores candidates with (searched; "same" = the model's own). */
function etsOptInit_(y, L, init, cfg) {
  if (L || !cfg.optInit || cfg.optInit === "same") return init;
  var n = y.length, b;
  if (cfg.optInit === "first_diff") b = y[1] - y[0];
  else if (cfg.optInit === "zero_slope") b = 0;
  else if (cfg.optInit === "ends") b = (y[n - 1] - y[0]) / (n - 1);
  else if (cfg.optInit === "train_ls") { var w = etsWindow_(n); b = etsSlope_(y.slice(0, w === n ? n : n - w)); }
  else return init;
  return { l: y[0] - b, b: b };
}

/** Objective the optimiser minimises, over the run's one-step errors. */
function etsObjective_(run, cfg) {
  var e = run.e, n = e.length, w = etsWindow_(n), lo = 0, hi = n, sq = false;
  switch (cfg.objective) {
    case "sse_train": hi = n - (w === n ? 0 : w); sq = true; break;
    case "sse_holdout": lo = w === n ? 0 : n - w; sq = true; break;
    case "mae": sq = false; break;
    default: sq = true;
  }
  var t = 0;
  for (var i = lo; i < hi; i++) t += sq ? e[i] * e[i] : Math.abs(e[i]);
  return t;
}

/** Choose alpha, beta (, gamma) per cfg.method within the bounds and beta <= alpha - betaGap. */
function etsOptimise_(y, L, init, cfg) {
  var dims = L ? 3 : Math.max(2, cfg.nmDims || 2), lo = cfg.lo, hi = cfg.hi;
  function clamp(p) {
    var q = p.slice();
    for (var d = 0; d < dims; d++) q[d] = Math.min(hi, Math.max(lo, q[d]));
    if (cfg.betaGap) q[1] = Math.min(q[1], q[0] - cfg.betaGap), q[1] = Math.max(q[1], lo);
    if (q[0] < q[1] + cfg.betaGap) q[0] = q[1] + cfg.betaGap;
    return q;
  }
  function cost(p) {
    var q = clamp(p);
    return etsObjective_(etsRun_(y, L, q[0], q[1], L ? q[2] : 0, init), cfg);
  }
  var x0 = clamp(cfg.start.slice(0, dims)), best;
  if (cfg.method === "ladder") {
    // the joint best over a fixed ladder of values (beta below alpha - betaGap)
    var lad = cfg.ladder || [0.002, 0.1, 0.126, 0.25, 0.5, 0.75, 0.9, 0.998], lb = cfg.betaLadder || [0.001].concat(lad);
    best = null;
    lad.forEach(function (a) {
      lb.forEach(function (bb) {
        if (bb > a - cfg.betaGap + 1e-12) return;
        var pl = [a, bb, x0[2]], fl = cost(pl);
        if (!best || fl < best.f - cfg.tol) best = { p: pl, f: fl };
      });
    });
    return best.p;
  }
  if (cfg.method === "grid") {
    best = { p: x0, f: cost(x0) };
    var g = Math.max(0.01, Math.abs(cfg.step0)), vals = [];
    for (var v = lo; v <= hi + 1e-12; v += g) vals.push(+v.toFixed(6));
    vals.forEach(function (a) {
      vals.forEach(function (b) {
        var p = clamp([a, b, x0[2]]), f = cost(p);
        if (f < best.f - cfg.tol) best = { p: p, f: f };
      });
    });
    return best.p;
  }
  if (cfg.method === "halving") {
    // one constant at a time: try x +/- step, keep the best, halve the step; cfg.iterations rounds
    var hp = x0.slice(), hf = cost(hp), hs = cfg.step0;
    for (var hr = 0; hr < cfg.iterations; hr++) {
      for (var hd = 0; hd < dims; hd++) {
        var bestq = hp, bestf = hf;
        [-hs, hs].forEach(function (dd) {
          var q = hp.slice(); q[hd] += dd; q = clamp(q);
          var fq = cost(q);
          if (fq < bestf - cfg.tol) { bestq = q; bestf = fq; }
        });
        hp = bestq; hf = bestf;
      }
      hs /= 2;
    }
    return clamp(hp);
  }
  if (cfg.method === "coordinate") {
    var p = x0.slice(), fp = cost(p), st = cfg.step0;
    for (var it = 0; it < cfg.iterations && st > 1e-4; it++) {
      var moved = false;
      for (var d = 0; d < dims; d++) {
        [st, -st].forEach(function (dd) {
          var q = p.slice(); q[d] += dd; q = clamp(q);
          var fq = cost(q);
          if (fq < fp - cfg.tol) { p = q; fp = fq; moved = true; }
        });
      }
      if (!moved) st /= 2;
    }
    return clamp(p);
  }
  // Nelder-Mead. Starting simplex: x0 plus x0 + step0 on each axis ("axis"), or x0 plus x0 with each
  // coordinate set to lo ("toward_lo"), or explicit vertices (cfg.nmVertices). It stops after
  // cfg.iterations steps or cfg.nmBudget cost evaluations, and returns the best vertex or the centroid.
  var evals = 0, budget = cfg.nmBudget || Infinity;
  var penal = cfg.nmInfeasible === "penalty";
  function feasible(p) {
    for (var d = 0; d < dims; d++) if (p[d] < lo || p[d] > hi) return false;
    return !cfg.betaGap || p[1] <= p[0] - cfg.betaGap + 1e-12;
  }
  function nmCost(p) {
    evals++;
    return penal && !feasible(p) ? Infinity : cost(p);
  }
  function put(p) { return penal ? p.slice() : clamp(p); }
  var simplex;
  if (cfg.nmVertices) simplex = cfg.nmVertices.map(function (v) { return put(v.slice(0, dims)); });
  else if (cfg.nmSimplex === "toward_lo") {
    simplex = [x0];
    for (var k0 = 0; k0 < dims; k0++) { var e0 = x0.slice(); e0[k0] = lo; simplex.push(put(e0)); }
  } else {
    simplex = [x0];
    for (var k = 0; k < dims; k++) { var e = x0.slice(); e[k] += cfg.step0; simplex.push(put(e)); }
  }
  var fs = simplex.map(nmCost);
  for (var iter = 0; iter < cfg.iterations && evals < budget; iter++) {
    var order = fs.map(function (f, i) { return i; }).sort(function (a, b) { return fs[a] - fs[b]; });
    simplex = order.map(function (i) { return simplex[i]; });
    fs = order.map(function (i) { return fs[i]; });
    if (fs[dims] - fs[0] <= cfg.tol) break;
    var c = new Array(dims).fill(0);
    for (var i2 = 0; i2 < dims; i2++) for (var d2 = 0; d2 < dims; d2++) c[d2] += simplex[i2][d2] / dims;
    var worst = simplex[dims];
    var xr = put(c.map(function (ci, d3) { return ci + (ci - worst[d3]); })), fr = nmCost(xr);
    if (fr < fs[0]) {
      var xe = put(c.map(function (ci, d3) { return ci + 2 * (ci - worst[d3]); })), fe = nmCost(xe);
      if (fe < fr) { simplex[dims] = xe; fs[dims] = fe; } else { simplex[dims] = xr; fs[dims] = fr; }
    } else if (fr < fs[dims - 1]) {
      simplex[dims] = xr; fs[dims] = fr;
    } else {
      var xc = put(c.map(function (ci, d3) { return ci + 0.5 * (worst[d3] - ci); })), fc = nmCost(xc);
      if (fc < fs[dims]) { simplex[dims] = xc; fs[dims] = fc; } else {
        for (var j = 1; j <= dims; j++) {
          simplex[j] = put(simplex[j].map(function (v2, d4) { return simplex[0][d4] + 0.5 * (v2 - simplex[0][d4]); }));
          fs[j] = nmCost(simplex[j]);
        }
      }
    }
  }
  if (cfg.nmReturn === "centroid") {
    var cen = new Array(dims).fill(0);
    simplex.forEach(function (v) { for (var d5 = 0; d5 < dims; d5++) cen[d5] += v[d5] / simplex.length; });
    return clamp(cen);
  }
  var bi = fs.indexOf(Math.min.apply(null, fs));
  return clamp(simplex[bi]);
}

/** Seasonality Excel would detect: 0 for none. Autocorrelation of the detrended series. */
function etsDetect_(y, cfg) {
  var n = y.length, b = etsSlope_(y), d = y.map(function (v, i) { return v - b * i; });
  var m = d.reduce(function (a, v) { return a + v; }, 0) / n, den = 0, best = 0, bestR = -Infinity;
  for (var i = 0; i < n; i++) den += (d[i] - m) * (d[i] - m);
  if (!den) return 0;
  var acf = [0, 1];
  for (var lag = 2; lag <= Math.floor(n / 2); lag++) {
    var num = 0;
    for (var t = lag; t < n; t++) num += (d[t] - m) * (d[t - lag] - m);
    acf[lag] = num / den;
  }
  for (var k = 2; k < acf.length; k++) {
    var peak = acf[k] > acf[k - 1] && (k + 1 >= acf.length || acf[k] >= acf[k + 1]);
    if (cfg.detectRule === "first_peak") {
      if (peak && acf[k] > cfg.detectThreshold) return k;
    } else if (peak && acf[k] > bestR) { bestR = acf[k]; best = k; }
  }
  return cfg.detectRule === "first_peak" ? 0 : (bestR > cfg.detectThreshold ? best : 0);
}

/** The fit all four functions share. seasonality: undefined/1 = detect, 0 = none, L = given. */
function etsFit_(values, timeline, seasonality, completion, aggregation, cfg) {
  cfg = cfg || ETS_CONFIG_;
  var prep = etsPrepare_(values, timeline, completion, aggregation), y = prep.y, n = y.length;
  var L;
  if (omitted_(seasonality) || num_(seasonality) === 1) L = etsDetect_(y, cfg);
  else {
    L = int_(seasonality, "seasonality");
    if (L < 0) xlErr_("#NUM!", "seasonality must be 0 or more");
  }
  if (L && n < 3 * L) L = 0;  // too short for a season: Excel fits without one
  var init = etsInit_(y, L, cfg), p = cfg.constants || etsOptimise_(y, L, etsOptInit_(y, L, init, cfg), cfg);
  var run = etsRun_(y, L, p[0], p[1], L ? p[2] : 0, init), fRun = run;
  if (cfg.fallback === "naive_if_better") {
    // Excel sometimes forecasts with alpha 1, beta 0 while STAT reports the fitted constants
    var naive = etsRun_(y, L, 1, 0, L ? p[2] : 0, init);
    if (etsObjective_(naive, cfg) < etsObjective_(run, cfg)) fRun = naive;
  }
  return { prep: prep, L: L, alpha: p[0], beta: p[1], gamma: L ? p[2] : 2.220446049250313e-16, run: run, fRun: fRun };
}

/** Forecast at timeline value x: l + h b + s, h in steps after the last point (any real h). */
function etsForecast_(fit, x) {
  var r = fit.fRun || fit.run, h = (x - fit.prep.x0) / fit.prep.step - (r.n - 1);
  var s = 0;
  if (fit.L) {
    var k = Math.round(h);
    s = r.s[((r.n - 1 + k) % fit.L + fit.L) % fit.L];
  }
  return r.l + h * r.b + s;
}

/** CONFINT radius: z sigma sqrt(1 + sum_{j<h} (alpha + beta j)^2), sigma = sqrt(SSE / n). */
function etsConfint_(fit, x, level) {
  var r = fit.run, h = Math.max(1, Math.round((x - fit.prep.x0) / fit.prep.step - (r.n - 1)));
  var sse = r.e.reduce(function (a, e) { return a + e * e; }, 0), sigma = Math.sqrt(sse / r.n), v = 1;
  for (var j = 1; j < h; j++) v += Math.pow(fit.alpha + fit.beta * j, 2);
  return etsNormInv_((1 + level) / 2) * sigma * Math.sqrt(v);
}

/** STAT 1-8 from the fit. 4-7 use Excel's holdout window (etsWindow_). */
function etsStat_(fit, k) {
  var r = fit.run, n = r.n, w = etsWindow_(n), s0 = w === n ? 0 : n - w, i;
  if (k === 1) return fit.alpha;
  if (k === 2) return fit.beta;
  if (k === 3) return fit.gamma;
  if (k === 8) return fit.prep.step;
  var mae = 0, mse = 0, smape = 0, cnt = n - s0;
  for (i = s0; i < n; i++) {
    var e = r.e[i];
    mae += Math.abs(e) / cnt;
    mse += e * e / cnt;
    var den = Math.abs(fit.prep.y[i]) + Math.abs(r.f[i]);
    smape += den ? 2 * Math.abs(e) / den / cnt : 0;
  }
  if (k === 6) return mae;
  if (k === 7) return Math.sqrt(mse);
  if (k === 5) return smape;
  var hi = s0 || n, naive = 0;
  for (i = 1; i < hi; i++) naive += Math.abs(fit.prep.y[i] - fit.prep.y[i - 1]) / (hi - 1);
  return naive ? mae / naive : 0;
}

/** Inverse standard normal CDF: Acklam's start, then Halley steps on an exact CDF. */
function etsNormInv_(p) {
  var a = [-39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716, 2.506628277459239];
  var b = [-54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572];
  var c = [-0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  var d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416];
  if (!(p > 0 && p < 1)) xlErr_("#NUM!", "confidence level must be between 0 and 1");
  var q, r, x;
  if (p < 0.02425) {
    q = Math.sqrt(-2 * Math.log(p));
    x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
  } else if (p > 1 - 0.02425) {
    q = Math.sqrt(-2 * Math.log(1 - p));
    x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
  } else {
    q = p - 0.5; r = q * q;
    x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1);
  }
  for (var it = 0; it < 3; it++) {
    var e = etsPhi_(x) - p, u = e * Math.sqrt(2 * Math.PI) * Math.exp(x * x / 2);
    x = x - u / (1 + x * u / 2);
  }
  return x;
}

/** Standard normal CDF to double precision: erf series near 0, erfc continued fraction in the tails. */
function etsPhi_(x) {
  var z = x / Math.SQRT2;
  if (Math.abs(z) < 3) return 0.5 * (1 + etsErf_(z));
  return z > 0 ? 1 - 0.5 * etsErfc_(z) : 0.5 * etsErfc_(-z);
}

function etsErf_(z) {  // 2/sqrt(pi) e^{-z^2} sum z^{2n+1} 2^n / (1*3*...*(2n+1)): all terms positive
  var t = z, sum = z;
  for (var n = 1; n < 200 && Math.abs(t) > 1e-17 * Math.abs(sum); n++) {
    t *= 2 * z * z / (2 * n + 1);
    sum += t;
  }
  return 2 / Math.sqrt(Math.PI) * Math.exp(-z * z) * sum;
}

function etsErfc_(z) {  // z >= 3: e^{-z^2}/sqrt(pi) / (z + (1/2)/(z + 1/(z + (3/2)/(z + ...)))), Lentz
  var tiny = 1e-300, f = z, C = z, D = 0;
  for (var k = 1; k < 300; k++) {
    var ak = k / 2;
    D = z + ak * D; D = Math.abs(D) < tiny ? tiny : D; D = 1 / D;
    C = z + ak / C; C = Math.abs(C) < tiny ? tiny : C;
    var delta = C * D;
    f *= delta;
    if (Math.abs(delta - 1) < 1e-16) break;
  }
  return Math.exp(-z * z) / Math.sqrt(Math.PI) / f;
}
