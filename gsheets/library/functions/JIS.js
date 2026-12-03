// @requires: core, widen
// @source: ecma-376:18.17.7.187, unicode

/**
 * Excel JIS(text): half-width (single-byte) letters and katakana to full-width
 * (ECMA-376 Part 1 §18.17.7.187). Sheets has no locale switch, so this always converts,
 * as Japanese-locale Excel does.
 *
 * @param {any} text
 * @return The full-width text
 * @customfunction
 */
function JIS(text) {
  return lift_(text, function (v) { return widen_(text_(v)); });
}
