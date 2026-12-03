// @requires: core, finance
// @source: ecma-376:18.17.7.243, excel-fitted

/**
 * Excel ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis]):
 * price per 100 face value of a security with an odd (short or long) last period
 * (ECMA-376 Part 1 §18.17.7.243).
 *
 * @param {number} settlement
 * @param {number} maturity
 * @param {number} last_interest
 * @param {number} rate
 * @param {number} yld
 * @param {number} redemption
 * @param {number} frequency 1, 2 or 4
 * @param {number} basis 0-4
 * @return The price
 * @customfunction
 */
function ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption, frequency, basis) {
  var a = oddlArgs_(settlement, maturity, last_interest, rate, redemption, frequency, basis);
  var y = num_(yld, "yld");
  if (y < 0) xlErr_("#NUM!", "yld < 0");
  var s = oddlSums_(a), r = 100 * a.rate / a.freq;
  return (a.red + r * s.dc) / (1 + y / a.freq * s.dsc) - r * s.a;
}

function oddlArgs_(settlement, maturity, last_interest, rate, redemption, frequency, basis) {
  var fb = freqBasis_(frequency, basis);
  var a = {
    settle: dateArg_(settlement, "settlement"), mat: dateArg_(maturity, "maturity"),
    last: dateArg_(last_interest, "last_interest"),
    rate: num_(rate, "rate"), red: num_(redemption, "redemption"), freq: fb[0], basis: fb[1],
  };
  if (!(a.mat > a.settle && a.settle > a.last)) xlErr_("#NUM!", "needs maturity > settlement > last_interest");
  if (a.rate < 0) xlErr_("#NUM!", "rate < 0");
  if (a.red <= 0) xlErr_("#NUM!", "redemption <= 0");
  return a;
}

/** Σ DC/NL, Σ A/NL and Σ DSC/NL over the quasi-coupon periods from last_interest to maturity. */
function oddlSums_(a) {
  var months = 12 / a.freq, eom = isEndOfMonth_(a.last);
  var s = { dc: 0, a: 0, dsc: 0 };
  var start = a.last;
  for (var i = 1; start < a.mat; i++) {
    var end = addMonths_(a.last, i * months, eom), stop = Math.min(end, a.mat);
    // Excel uses the quasi-period's actual length for every actual-day basis (1, 2 and 3).
    var NL = a.basis === 0 || a.basis === 4 ? 360 / a.freq : end - start;
    s.dc += dayCount_(start, stop, a.basis) / NL;
    if (a.settle > start) s.a += dayCount_(start, Math.min(a.settle, stop), a.basis) / NL;
    if (a.settle < stop) s.dsc += dayCount_(Math.max(a.settle, start), stop, a.basis) / NL;
    start = end;
  }
  return s;
}
