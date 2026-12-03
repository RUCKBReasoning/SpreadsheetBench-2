// @requires: core, arrays
// @source: microsoft-docs

/**
 * Excel TAKE(array, rows, [columns]): the first rows/columns, or the last ones when
 * negative.
 *
 * @param {any} array
 * @param {number} rows
 * @param {number} columns
 * @return The selected rows and columns
 * @customfunction
 */
function TAKE(array, rows, columns) {
  var g = grid_(array);
  if (omitted_(rows) && omitted_(columns)) xlErr_("#VALUE!", "TAKE needs rows or columns");
  var rs = omitted_(rows) ? [0, g.length] : takeSpan_(g.length, int_(rows, "rows"));
  var cs = omitted_(columns) ? [0, g[0].length] : takeSpan_(g[0].length, int_(columns, "columns"));
  return slice2_(g, rs, cs);
}

function takeSpan_(n, k) {
  if (k === 0) xlErr_("#CALC!", "empty array");
  return k > 0 ? [0, Math.min(k, n)] : [Math.max(n + k, 0), n];
}
