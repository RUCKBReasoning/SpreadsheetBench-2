// @requires: core
// @source: microsoft-docs

/**
 * Excel EUROCONVERT(number, source, target, [full_precision], [triangulation_precision])
 * from the Euro Currency Tools add-in: converts between the euro and the former national
 * currencies at the fixed rates. Without full_precision the result is rounded to the
 * target currency's calculation precision. Between two national currencies the euro
 * amount is rounded to triangulation_precision significant digits (>= 3) when given.
 *
 * @param {number} number
 * @param {string} source ISO code, e.g. "DEM"
 * @param {string} target ISO code, e.g. "EUR"
 * @param {boolean} full_precision
 * @param {number} triangulation_precision
 * @return The converted amount
 * @customfunction
 */
function EUROCONVERT(number, source, target, full_precision, triangulation_precision) {
  var src = EURO_RATES_[text_(source).toUpperCase()], dst = EURO_RATES_[text_(target).toUpperCase()];
  if (!src || !dst) xlErr_("#VALUE!", "unknown currency code");
  var full = omitted_(full_precision) ? false : bool_(full_precision, "full_precision");
  var tri = omitted_(triangulation_precision) ? null : int_(triangulation_precision, "triangulation_precision");
  if (tri !== null && tri < 3) xlErr_("#VALUE!", "triangulation_precision must be >= 3");
  return lift_(number, function (v) {
    var eur = num_(v, "number") / src[0];
    if (tri !== null && src[0] !== 1 && dst[0] !== 1) eur = roundSig_(eur, tri);
    var out = eur * dst[0];
    return full ? out : roundTo_(out, dst[1]);
  });
}

// Units per euro and calculation precision (decimals), as the add-in lists them.
var EURO_RATES_ = {
  EUR: [1, 2], BEF: [40.3399, 0], LUF: [40.3399, 0], DEM: [1.95583, 2], ESP: [166.386, 0],
  FRF: [6.55957, 2], IEP: [0.787564, 2], ITL: [1936.27, 0], NLG: [2.20371, 2], ATS: [13.7603, 2],
  PTE: [200.482, 1], FIM: [5.94573, 2], GRD: [340.75, 0], SIT: [239.64, 2],
};

/** Round half away from zero to d decimals; 15 significant digits first, as Excel's ROUND. */
function roundTo_(x, d) {
  var f = Math.pow(10, d);
  return Math.sign(x) * Math.round(Number((Math.abs(x) * f).toPrecision(15))) / f;
}

function roundSig_(x, sig) {
  if (x === 0) return 0;
  return roundTo_(x, sig - 1 - Math.floor(Math.log10(Math.abs(x))));
}
