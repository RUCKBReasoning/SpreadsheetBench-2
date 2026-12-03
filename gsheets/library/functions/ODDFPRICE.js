// @requires: core, finance
// @source: ecma-376:18.17.7.241, excel-fitted

/**
 * Excel ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis]):
 * price per 100 face value of a security with an odd (short or long) first period
 * (ECMA-376 Part 1 §18.17.7.241).
 *
 * Matches Excel exactly for short first periods and, when the first coupon is not a
 * month-end date, for long first periods under bases 0, 1 and 4. Known differences, for
 * a long first period only:
 * - With a month-end first coupon, Excel's own results jump by one coupon period
 *   depending on the settlement date; this follows the specification.
 * - Under bases 2 and 3, settling several quasi-periods into the odd period differs
 *   from Excel by up to about 0.1% of the price.
 *
 * @param {number} settlement
 * @param {number} maturity
 * @param {number} issue
 * @param {number} first_coupon
 * @param {number} rate
 * @param {number} yld
 * @param {number} redemption
 * @param {number} frequency 1, 2 or 4
 * @param {number} basis 0-4
 * @return The price
 * @customfunction
 */
function ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, basis) {
  var a = oddfArgs_(settlement, maturity, issue, first_coupon, rate, redemption, frequency, basis);
  var y = num_(yld, "yld");
  if (y < 0) xlErr_("#NUM!", "yld < 0");
  return oddfPrice_(a, y);
}

function oddfArgs_(settlement, maturity, issue, first_coupon, rate, redemption, frequency, basis) {
  var fb = freqBasis_(frequency, basis);
  var a = {
    settle: dateArg_(settlement, "settlement"), mat: dateArg_(maturity, "maturity"),
    issue: dateArg_(issue, "issue"), first: dateArg_(first_coupon, "first_coupon"),
    rate: num_(rate, "rate"), red: num_(redemption, "redemption"), freq: fb[0], basis: fb[1],
  };
  if (!(a.mat > a.first && a.first > a.settle && a.settle > a.issue)) {
    xlErr_("#NUM!", "needs maturity > first_coupon > settlement > issue");
  }
  if (a.rate < 0) xlErr_("#NUM!", "rate < 0");
  if (a.red <= 0) xlErr_("#NUM!", "redemption <= 0");
  return a;
}

function oddfPrice_(a, yld) {
  var months = 12 / a.freq, eom = isEndOfMonth_(a.first);
  var r = 100 * a.rate / a.freq, Y = 1 + yld / a.freq;
  var dc = function (x, z) { return dayCount_(x, z, a.basis); };
  // Regular coupons after the first one, up to and including maturity.
  var n = 0;
  while (addMonths_(a.first, (n + 1) * months, eom) <= a.mat) n++;
  if (addMonths_(a.first, n * months, eom) < a.mat) n++;

  var pcd = addMonths_(a.first, -months, eom), p, k;
  if (a.issue >= pcd) {
    // Odd short first coupon.
    var E = periodDays_(pcd, a.first, a.basis, a.freq);
    var A = dc(a.issue, a.settle), DSC = dc(a.settle, a.first), DFC = dc(a.issue, a.first);
    var N = n + 1;
    p = a.red / Math.pow(Y, N - 1 + DSC / E) + r * DFC / E / Math.pow(Y, DSC / E) - r * A / E;
    for (k = 2; k <= N; k++) p += r / Math.pow(Y, k - 1 + DSC / E);
    return p;
  }

  // Odd long first coupon: quasi-coupon periods counted back from the first coupon.
  var q = [a.first];
  while (q[q.length - 1] > a.issue) q.push(addMonths_(a.first, -q.length * months, eom));
  // A full quasi-coupon period counts as exactly one period, as in Excel; under
  // actual/360 and actual/365 that differs from its days / normal length.
  var nc = q.length - 1, sumDC = 0, sumA = 0;
  for (var i = nc; i >= 1; i--) {
    var start = q[i], end = q[i - 1], from = Math.max(a.issue, start);
    var NL = periodDays_(start, end, a.basis, a.freq);
    var whole = from === start ? 1 : dc(from, end) / NL;
    sumDC += whole;
    if (a.settle >= end) sumA += whole;
    else if (a.settle > from) sumA += dc(from, a.settle) / NL;
  }
  // The quasi period holding settlement, and whole quasi periods after it.
  var j = 1;
  while (q[j] > a.settle) j++;
  var Nq = j - 1, E2 = periodDays_(q[j], q[j - 1], a.basis, a.freq);
  var DSC2 = dc(a.settle, q[j - 1]);
  p = a.red / Math.pow(Y, n + Nq + DSC2 / E2) + r * sumDC / Math.pow(Y, Nq + DSC2 / E2) - r * sumA;
  for (k = 1; k <= n; k++) p += r / Math.pow(Y, k + Nq + DSC2 / E2);
  return p;
}
