// @requires: core, finance
// @source: ecma-376:18.17.7.7, excel-fitted

/**
 * Excel AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, [basis]):
 * French declining-balance depreciation for one accounting period.
 *
 * As Excel computes it (fitted against desktop Excel, 2026-10-29):
 * - The rate is scaled by a coefficient from the life L = 1/rate: 1.5 for L <= 4,
 *   2 for L <= 6, 2.5 above. L <= 2 is #NUM!.
 * - Period 0 is prorated by YEARFRAC(date_purchased, first_period, basis).
 * - The schedule has ceil(L) periods. The last two each take half of the value left
 *   before them. Later periods are 0.
 * - A period whose opening book value is below salvage is 0.
 * - Period 0 is booked rounded; later values are carried unrounded and only the
 *   returned amount is rounded to a whole number.
 *
 * @param {number} cost
 * @param {number} date_purchased
 * @param {number} first_period end date of the first period
 * @param {number} salvage
 * @param {number} period
 * @param {number} rate
 * @param {number} basis 0, 1, 3 or 4
 * @return The depreciation for the period
 * @customfunction
 */
function AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, basis) {
  var c = num_(cost, "cost"), salv = num_(salvage, "salvage"), r = num_(rate, "rate");
  var d0 = dateArg_(date_purchased, "date_purchased"), d1 = dateArg_(first_period, "first_period");
  var per = Math.floor(num_(period, "period")), b = omitted_(basis) ? 0 : int_(basis, "basis");
  if (b < 0 || b > 4 || b === 2) xlErr_("#NUM!", "basis must be 0, 1, 3 or 4");
  if (c < 0 || salv < 0 || salv > c || per < 0 || r <= 0 || d0 > d1) xlErr_("#NUM!", "argument out of range");
  var life = 1 / r;
  if (life <= 2) xlErr_("#NUM!", "life (1/rate) must be over 2 years");
  r *= life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5;
  var periods = Math.ceil(life);
  if (per >= periods) return 0;

  var book = c, dep = 0;
  for (var n = 0; n <= per; n++) {
    var opening = book;
    if (n === 0) dep = roundWhole_(yearFrac_(d0, d1, b) * r * book);  // Excel books period 0 rounded
    else if (n < periods - 2) dep = r * book;
    else if (n === periods - 2) dep = book / 2;
    // n === periods - 1 repeats the half taken in the period before it
    book -= dep;
    if (n === per) return opening < salv ? 0 : roundWhole_(dep);
  }
  return 0;
}

/** Round half away from zero after normalising to 15 significant digits, as Excel's ROUND. */
function roundWhole_(x) {
  return Math.sign(x) * Math.round(Number(Math.abs(x).toPrecision(15)));
}
