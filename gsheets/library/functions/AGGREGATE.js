// @requires: core
// @source: microsoft-docs

/**
 * Excel AGGREGATE(function_num, options, ref1, [ref2, ...]) or
 * AGGREGATE(function_num, options, array, k) for function_num 14-19.
 *
 * Options 2, 3, 6 and 7 skip error values. Custom functions see values rather than
 * cells, so the "ignore hidden rows" and "ignore nested SUBTOTAL/AGGREGATE" parts of
 * options 0, 1, 3, 5 and 7 cannot be honoured; those rows are included.
 *
 * @param {number} function_num 1-19 (1 AVERAGE ... 19 QUARTILE.EXC)
 * @param {number} options 0-7
 * @param {any} ref1 values to aggregate
 * @return The aggregate
 * @customfunction
 */
function AGGREGATE(function_num, options, ref1) {
  var fn = int_(function_num, "function_num");
  var opt = omitted_(options) ? 0 : int_(options, "options");
  if (fn < 1 || fn > 19 || opt < 0 || opt > 7) xlErr_("#VALUE!", "function_num or options out of range");
  var skipErrors = opt === 2 || opt === 3 || opt === 6 || opt === 7;
  var rest = Array.prototype.slice.call(arguments, 2);
  if (!rest.length) xlErr_("#VALUE!", "no values");

  var k;
  if (fn >= 14) {
    if (rest.length < 2) xlErr_("#VALUE!", "function_num " + fn + " needs k");
    k = num_(rest[1], "k");
    rest = [rest[0]];
  }

  var values = flat_(rest);
  if (fn === 3) {
    return values.filter(function (v) { return !isBlank_(v) && !(skipErrors && isErr_(v)); }).length;
  }
  var nums = [];
  for (var i = 0; i < values.length; i++) {
    var v = values[i];
    if (isErr_(v)) {
      if (skipErrors) continue;
      xlErr_(errCode_(v));
    }
    if (typeof v === "number") nums.push(v);
    else if (v instanceof Date) nums.push(serial_(v));
  }
  return AGG_FNS_[fn](nums, k);
}

function aggSum_(a) { return a.reduce(function (s, x) { return s + x; }, 0); }

function aggMean_(a) {
  if (!a.length) xlErr_("#DIV/0!");
  return aggSum_(a) / a.length;
}

function aggVar_(a, sample) {
  if (a.length < (sample ? 2 : 1)) xlErr_("#DIV/0!");
  var m = aggMean_(a);
  var ss = a.reduce(function (s, x) { return s + (x - m) * (x - m); }, 0);
  return ss / (a.length - (sample ? 1 : 0));
}

function aggSorted_(a) { return a.slice().sort(function (x, y) { return x - y; }); }

function aggPercentileInc_(a, p) {
  if (!a.length || p < 0 || p > 1) xlErr_("#NUM!");
  var s = aggSorted_(a), h = (s.length - 1) * p, lo = Math.floor(h);
  return lo + 1 < s.length ? s[lo] + (h - lo) * (s[lo + 1] - s[lo]) : s[lo];
}

function aggPercentileExc_(a, p) {
  var n = a.length;
  if (!n || p <= 0 || p >= 1) xlErr_("#NUM!");
  var h = (n + 1) * p;
  if (h < 1 || h > n) xlErr_("#NUM!");
  var s = aggSorted_(a), lo = Math.floor(h);
  return lo < n ? s[lo - 1] + (h - lo) * (s[lo] - s[lo - 1]) : s[lo - 1];
}

function aggQuart_(q, exc) {
  var qi = Math.trunc(q);
  if (exc ? qi < 1 || qi > 3 : qi < 0 || qi > 4) xlErr_("#NUM!");
  return qi;
}

var AGG_FNS_ = {
  1: aggMean_,
  2: function (a) { return a.length; },
  4: function (a) { return a.length ? Math.max.apply(null, a) : 0; },
  5: function (a) { return a.length ? Math.min.apply(null, a) : 0; },
  6: function (a) { return a.length ? a.reduce(function (p, x) { return p * x; }, 1) : 0; },
  7: function (a) { return Math.sqrt(aggVar_(a, true)); },
  8: function (a) { return Math.sqrt(aggVar_(a, false)); },
  9: aggSum_,
  10: function (a) { return aggVar_(a, true); },
  11: function (a) { return aggVar_(a, false); },
  12: function (a) {
    if (!a.length) xlErr_("#NUM!");
    var s = aggSorted_(a), m = s.length >> 1;
    return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
  },
  13: function (a) {
    // Excel returns the most frequent value that occurs first.
    var counts = {}, best = null, bestN = 1, i;
    for (i = 0; i < a.length; i++) counts[a[i]] = (counts[a[i]] || 0) + 1;
    for (i = 0; i < a.length; i++) if (counts[a[i]] > bestN) { best = a[i]; bestN = counts[a[i]]; }
    if (best === null) xlErr_("#N/A");
    return best;
  },
  14: function (a, k) {
    k = Math.ceil(k);
    if (k < 1 || k > a.length) xlErr_("#NUM!");
    return aggSorted_(a)[a.length - k];
  },
  15: function (a, k) {
    k = Math.ceil(k);
    if (k < 1 || k > a.length) xlErr_("#NUM!");
    return aggSorted_(a)[k - 1];
  },
  16: aggPercentileInc_,
  17: function (a, q) { return aggPercentileInc_(a, aggQuart_(q, false) / 4); },
  18: aggPercentileExc_,
  19: function (a, q) { return aggPercentileExc_(a, aggQuart_(q, true) / 4); },
};
