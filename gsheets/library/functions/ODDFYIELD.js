// @requires: core, finance, ODDFPRICE
// @source: ecma-376:18.17.7.242, excel-fitted

/**
 * Excel ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis]):
 * yield of a security with an odd first period, found by solving ODDFPRICE for yld.
 *
 * @param {number} settlement
 * @param {number} maturity
 * @param {number} issue
 * @param {number} first_coupon
 * @param {number} rate
 * @param {number} pr price per 100 face value
 * @param {number} redemption
 * @param {number} frequency 1, 2 or 4
 * @param {number} basis 0-4
 * @return The annual yield
 * @customfunction
 */
function ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, basis) {
  var a = oddfArgs_(settlement, maturity, issue, first_coupon, rate, redemption, frequency, basis);
  var price = num_(pr, "pr");
  if (price <= 0) xlErr_("#NUM!", "pr <= 0");
  return solve_(function (y) { return oddfPrice_(a, y) - price; }, a.rate, -a.freq * 0.999, 100);
}
