// @requires: core, arrays
// @source: microsoft-docs, excel-fitted

/**
 * Excel TRIMRANGE(range, [trim_rows], [trim_cols]): drops blank rows and columns from
 * the edges. 0 none, 1 leading, 2 trailing, 3 both (default). The converter also maps
 * Excel's trim references (A1:.B9, A1.:B9, A1.:.B9) onto this function.
 *
 * @param {any} range
 * @param {number} trim_rows
 * @param {number} trim_cols
 * @return The trimmed range
 * @customfunction
 */
function TRIMRANGE(range, trim_rows, trim_cols) {
  var g = grid_(range);
  var tr = omitted_(trim_rows) ? 3 : int_(trim_rows, "trim_rows");
  var tc = omitted_(trim_cols) ? 3 : int_(trim_cols, "trim_cols");
  if (tr < 0 || tr > 3 || tc < 0 || tc > 3) xlErr_("#VALUE!", "trim mode must be 0-3");
  var rowFull = g.map(function (row) { return row.some(function (v) { return !isBlank_(v); }); });
  var colFull = g[0].map(function (_, c) { return g.some(function (row) { return !isBlank_(row[c]); }); });
  if (!rowFull.some(Boolean)) xlErr_("#REF!", "range is empty");
  var rs = trimSpan_(rowFull, tr), cs = trimSpan_(colFull, tc);
  return slice2_(g, rs, cs);
}

/** [start, end) after trimming blank (false) entries per mode. */
function trimSpan_(full, mode) {
  var s = 0, e = full.length;
  if (mode & 1) while (s < e && !full[s]) s++;
  if (mode & 2) while (e > s && !full[e - 1]) e--;
  return [s, e];
}
