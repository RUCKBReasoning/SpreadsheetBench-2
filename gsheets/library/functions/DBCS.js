// @requires: core, widen
// @source: microsoft-docs, unicode

/**
 * Excel DBCS(text): half-width (single-byte) characters to full-width (double-byte).
 * Excel converts only in a double-byte (Chinese, Japanese, Korean) locale and returns the
 * text unchanged elsewhere; this always converts, as a double-byte locale does.
 *
 * @param {any} text
 * @return The full-width text
 * @customfunction
 */
function DBCS(text) {
  return lift_(text, function (v) { return widen_(text_(v)); });
}
