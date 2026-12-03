// @requires: core, arrays
// @source: microsoft-docs

/**
 * Excel EXPAND(array, rows, [columns], [pad_with]). Without pad_with, Excel pads with
 * #N/A; a custom function cannot place a native error inside an array, so the pad is
 * the text "#N/A".
 *
 * @param {any} array
 * @param {number} rows
 * @param {number} columns
 * @param {any} pad_with
 * @return The array padded to rows x columns
 * @customfunction
 */
function EXPAND(array, rows, columns, pad_with) {
  var g = spill_(grid_(array));
  var nr = omitted_(rows) ? g.length : int_(rows, "rows");
  var nc = omitted_(columns) ? g[0].length : int_(columns, "columns");
  if (nr < g.length || nc < g[0].length) xlErr_("#VALUE!", "rows/columns smaller than the array");
  var pad = pad_with === undefined ? "#N/A" : pad_with;
  var out = [];
  for (var r = 0; r < nr; r++) {
    var row = [];
    for (var c = 0; c < nc; c++) row.push(r < g.length && c < g[r].length ? g[r][c] : pad);
    out.push(row);
  }
  return out;
}
