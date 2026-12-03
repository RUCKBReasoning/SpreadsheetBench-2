// @requires: core, format
// @source: microsoft-docs, excel-fitted

/**
 * Excel ARRAYTOTEXT(array, [format]): 0 (concise) joins the values with ", ";
 * 1 (strict) writes an array constant such as {1,"a";TRUE,2}.
 *
 * @param {any} array
 * @param {number} format 0 concise, 1 strict
 * @return The array as text
 * @customfunction
 */
function ARRAYTOTEXT(array, format) {
  var strict = textFormat_(format), g = grid_(array);
  if (!strict) return flat_([g]).map(function (v) { return valueText_(v, false); }).join(", ");
  return "{" + g.map(function (row) {
    return row.map(function (v) { return valueText_(v, true); }).join(",");
  }).join(";") + "}";
}
