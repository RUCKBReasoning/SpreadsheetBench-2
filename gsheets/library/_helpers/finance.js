// @requires: core

// Dates and day counts for the finance functions. Dates are Excel serial numbers
// (1900 system); a date cell reaching a custom function as a JS Date goes through num_.
// Serials before 1 March 1900 (Excel's fictitious 29 Feb 1900) aren't supported.

var DAY_MS_ = 86400000;
var EPOCH_ = Date.UTC(1899, 11, 30);

/** Date argument → whole serial; Excel ignores the time of day. */
function dateArg_(v, what) {
  var n = Math.floor(num_(v, what));
  if (n < 0) xlErr_("#NUM!", what + " is not a valid date");
  return n;
}

function ymd_(serial) {
  var d = new Date(EPOCH_ + serial * DAY_MS_);
  return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()];
}

/** Serial for y/m/d; months and days out of range roll over as DATE() does. */
function serialOf_(y, m, d) {
  return Math.round((Date.UTC(y, m - 1, d) - EPOCH_) / DAY_MS_);
}

function isLeap_(y) {
  return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
}

function daysInMonth_(y, m) {
  return new Date(Date.UTC(y, m, 0)).getUTCDate();
}

function isEndOfMonth_(serial) {
  var p = ymd_(serial);
  return p[2] === daysInMonth_(p[0], p[1]);
}

/** Shift a date by whole months; eom keeps it on the last day of the month. */
function addMonths_(serial, months, eom) {
  var p = ymd_(serial);
  var t = p[0] * 12 + (p[1] - 1) + months;
  var y = Math.floor(t / 12), m = t - y * 12 + 1;
  var dim = daysInMonth_(y, m);
  return serialOf_(y, m, eom ? dim : Math.min(p[2], dim));
}

/** Excel's US (NASD) 30/360 day count, as YEARFRAC and the coupon functions use it. */
function days360Us_(a, b) {
  var p = ymd_(a), q = ymd_(b);
  var d1 = p[2], d2 = q[2];
  var feb1 = p[1] === 2 && d1 === daysInMonth_(p[0], 2);
  var feb2 = q[1] === 2 && d2 === daysInMonth_(q[0], 2);
  if (d1 === 31 && d2 === 31) { d1 = 30; d2 = 30; }
  else if (d1 === 31) d1 = 30;
  else if (d1 === 30 && d2 === 31) d2 = 30;
  else if (feb1 && feb2) { d1 = 30; d2 = 30; }
  else if (feb1) d1 = 30;
  return (q[0] - p[0]) * 360 + (q[1] - p[1]) * 30 + (d2 - d1);
}

/** European 30/360. */
function days360Eu_(a, b) {
  var p = ymd_(a), q = ymd_(b);
  return (q[0] - p[0]) * 360 + (q[1] - p[1]) * 30 + (Math.min(q[2], 30) - Math.min(p[2], 30));
}

/** Days from a to b under a day-count basis (0 US 30/360, 1-3 actual, 4 European 30/360). */
function dayCount_(a, b, basis) {
  if (basis === 0) return days360Us_(a, b);
  if (basis === 4) return days360Eu_(a, b);
  return b - a;
}

/** Normal length in days of the coupon period [start, end). */
function periodDays_(start, end, basis, freq) {
  if (basis === 1) return end - start;
  if (basis === 3) return 365 / freq;
  return 360 / freq;
}

/** Excel YEARFRAC between two serials. */
function yearFrac_(a, b, basis) {
  if (a > b) { var t = a; a = b; b = t; }
  if (basis === 0) return days360Us_(a, b) / 360;
  if (basis === 4) return days360Eu_(a, b) / 360;
  if (basis === 2) return (b - a) / 360;
  if (basis === 3) return (b - a) / 365;
  var p = ymd_(a), q = ymd_(b);
  var withinYear = p[0] === q[0] ||
    (q[0] === p[0] + 1 && (p[1] > q[1] || (p[1] === q[1] && p[2] >= q[2])));
  var len;
  if (withinYear) {
    // Excel's rule (as reverse-engineered by D. A. Wheeler): 366 when a 29 February
    // falls inside the span, or the span ends on one.
    var mar1a = serialOf_(p[0], 3, 1), mar1b = serialOf_(q[0], 3, 1);
    var feb29 = (p[0] === q[0] && isLeap_(p[0])) ||
      (isLeap_(p[0]) && a < mar1a) ||
      (isLeap_(q[0]) && b >= mar1b && mar1b > a) ||
      (q[1] === 2 && q[2] === 29);
    len = feb29 ? 366 : 365;
  } else {
    len = (serialOf_(q[0] + 1, 1, 1) - serialOf_(p[0], 1, 1)) / (q[0] - p[0] + 1);
  }
  return (b - a) / len;
}

/** Common checks for frequency and basis; returns [freq, basis]. */
function freqBasis_(frequency, basis) {
  var f = int_(frequency, "frequency");
  var b = omitted_(basis) ? 0 : int_(basis, "basis");
  if (f !== 1 && f !== 2 && f !== 4) xlErr_("#NUM!", "frequency must be 1, 2 or 4");
  if (b < 0 || b > 4) xlErr_("#NUM!", "basis must be 0-4");
  return [f, b];
}

/** Solve f(x) = 0 near guess: Newton's method, falling back to bisection on [lo, hi]. */
function solve_(f, guess, lo, hi) {
  var x = guess;
  for (var i = 0; i < 100; i++) {
    var y = f(x), h = Math.max(1e-7, Math.abs(x) * 1e-7);
    var d = (f(x + h) - y) / h;
    if (!isFinite(y) || !isFinite(d) || d === 0) break;
    var nx = x - y / d;
    if (Math.abs(nx - x) < 1e-12) return nx;
    x = nx;
  }
  var flo = f(lo), fhi = f(hi);
  if (!(flo * fhi <= 0)) xlErr_("#NUM!", "no solution");
  for (var j = 0; j < 200; j++) {
    var mid = (lo + hi) / 2, fm = f(mid);
    if (Math.abs(hi - lo) < 1e-14 || fm === 0) return mid;
    if (fm * flo < 0) { hi = mid; } else { lo = mid; flo = fm; }
  }
  return (lo + hi) / 2;
}
