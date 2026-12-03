// @requires: core, finance, ODDLPRICE
// @source: ecma-376:18.17.7.244, excel-fitted

/**
 * Excel ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis]):
 * yield of a security with an odd last period (ECMA-376 Part 1 §18.17.7.244, closed form).
 *
 * @param {number} settlement
 * @param {number} maturity
 * @param {number} last_interest
 * @param {number} rate
 * @param {number} pr price per 100 face value
 * @param {number} redemption
 * @param {number} frequency 1, 2 or 4
 * @param {number} basis 0-4
 * @return The annual yield
 * @customfunction
 */
function ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption, frequency, basis) {
  var a = oddlArgs_(settlement, maturity, last_interest, rate, redemption, frequency, basis);
  var price = num_(pr, "pr");
  if (price <= 0) xlErr_("#NUM!", "pr <= 0");
  var s = oddlSums_(a), r = 100 * a.rate / a.freq;
  var paid = price + r * s.a;
  return ((a.red + r * s.dc) - paid) / paid * a.freq / s.dsc;
}
