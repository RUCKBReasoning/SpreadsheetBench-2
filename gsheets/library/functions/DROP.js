// @requires: core, arrays
// @source: microsoft-docs

/**
 * Excel DROP(array, rows, [columns]): everything except the first rows/columns, or
 * except the last ones when negative.
 *
 * @param {any} array
 * @param {number} rows
 * @param {number} columns
 * @return The remaining rows and columns
 * @customfunction
 */
function DROP(array, rows, columns) {
  var g = grid_(array);
  if (omitted_(rows) && omitted_(columns)) xlErr_("#VALUE!", "DROP needs rows or columns");
  var rs = omitted_(rows) ? [0, g.length] : dropSpan_(g.length, int_(rows, "rows"));
  var cs = omitted_(columns) ? [0, g[0].length] : dropSpan_(g[0].length, int_(columns, "columns"));
  return slice2_(g, rs, cs);
}

function dropSpan_(n, k) {
  return k >= 0 ? [Math.min(k, n), n] : [0, Math.max(n + k, 0)];
}
