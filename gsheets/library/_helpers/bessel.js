// @requires: core

// Integer-order Bessel functions for BESSELI/J/K/Y.
//   J: Miller's backward recurrence, normalised by J0 + 2(J2 + J4 + ...) = 1.
//   Y: Neumann series over those J values (no cancellation), then forward recurrence.
//   I: the power series, whose terms are all positive.
//   K: K_n(x) = integral from 0 to inf of exp(-x cosh t) cosh(n t) dt, by the trapezoid
//      rule, which converges exponentially for this smooth, fast-decaying integrand.

var EULER_GAMMA_ = 0.5772156649015329;

/** [J_0(x), ..., J_m(x)] for x > 0, with m large enough for the Neumann series. */
function besselJAll_(x, n) {
  var m = 2 * Math.ceil((Math.max(n, x) + 30 + Math.sqrt(40 * Math.max(n, x))) / 2);
  var j = new Array(m + 2);
  j[m + 1] = 0;
  j[m] = 1e-300;
  for (var k = m; k >= 1; k--) {
    j[k - 1] = (2 * k / x) * j[k] - j[k + 1];
    if (Math.abs(j[k - 1]) > 1e250) {
      for (var s = k - 1; s <= m + 1; s++) j[s] *= 1e-250;
    }
  }
  var norm = j[0];
  for (var e = 2; e <= m; e += 2) norm += 2 * j[e];
  for (var t = 0; t <= m + 1; t++) j[t] /= norm;
  return j;
}

function besselJ_(x, n) {
  if (x === 0) return n === 0 ? 1 : 0;
  var sign = x < 0 && n % 2 === 1 ? -1 : 1;
  return sign * besselJAll_(Math.abs(x), n)[n];
}

function besselY_(x, n) {
  var j = besselJAll_(x, n), L = Math.log(x / 2) + EULER_GAMMA_;
  // Y0 = (2/pi)[(ln(x/2)+g) J0 - 2 sum (-1)^k J_2k / k]; Y1 = -Y0', with J_m' = (J_m-1 - J_m+1)/2.
  var s0 = 0, s1 = 0;
  for (var k = 1; 2 * k + 1 < j.length; k++) {
    var sg = k % 2 ? -1 : 1;
    s0 += sg * j[2 * k] / k;
    s1 += sg * (j[2 * k - 1] - j[2 * k + 1]) / 2 / k;
  }
  var y0 = (2 / Math.PI) * (L * j[0] - 2 * s0);
  var y1 = -(2 / Math.PI) * (j[0] / x - L * j[1] - 2 * s1);
  if (n === 0) return y0;
  for (var i = 1; i < n; i++) {
    var y2 = (2 * i / x) * y1 - y0;
    y0 = y1;
    y1 = y2;
  }
  return y1;
}

function besselI_(x, n) {
  var h = x / 2, term = 1;
  for (var i = 1; i <= n; i++) term *= h / i;
  var sum = term, q = h * h;
  for (var k = 1; k < 10000; k++) {
    term *= q / (k * (k + n));
    sum += term;
    if (Math.abs(term) < Math.abs(sum) * 1e-17) break;
  }
  return sum;
}

function besselK_(x, n) {
  var h = 0.02, sum = 0.5 * Math.exp(-x);
  for (var t = h; t < 60; t += h) {
    var v = Math.exp(-x * Math.cosh(t) + n * t) * (1 + Math.exp(-2 * n * t)) / 2;
    sum += v;
    if (v < sum * 1e-18) break;
  }
  return sum * h;
}

/** Shared argument handling: x numeric, n truncated and >= 0. */
function besselArgs_(x, n) {
  var xv = num_(x, "x"), nv = int_(n, "n");
  if (nv < 0) xlErr_("#NUM!", "n < 0");
  return [xv, nv];
}
