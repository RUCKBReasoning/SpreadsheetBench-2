// @requires: core, format
// @source: microsoft-docs, excel-fitted

/**
 * Excel VALUETOTEXT(value, [format]): the value as text; 1 (strict) quotes text values.
 * An array input gives an array of results.
 *
 * @param {any} value
 * @param {number} format 0 concise, 1 strict
 * @return The value as text
 * @customfunction
 */
function VALUETOTEXT(value, format) {
  var strict = textFormat_(format);
  return lift_(value, function (v) { return valueText_(v, strict); });
}
