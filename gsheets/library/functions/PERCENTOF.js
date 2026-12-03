// @requires: core
// @source: microsoft-docs

/**
 * Excel PERCENTOF(data_subset, data_all): SUM(data_subset) / SUM(data_all), counting
 * only numbers.
 *
 * @param {any} data_subset
 * @param {any} data_all
 * @return The fraction
 * @customfunction
 */
function PERCENTOF(data_subset, data_all) {
  var all = percentSum_(data_all);
  if (all === 0) xlErr_("#DIV/0!");
  return percentSum_(data_subset) / all;
}

function percentSum_(v) {
  return flat_([v]).reduce(function (s, x) {
    if (isErr_(x)) xlErr_(errCode_(x));
    return typeof x === "number" ? s + x : x instanceof Date ? s + serial_(x) : s;
  }, 0);
}
