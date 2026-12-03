// @requires: core, text
// @source: microsoft-docs

/**
 * Excel TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with]).
 * Ragged rows are padded with pad_with, or the text "#N/A" (see EXPAND).
 *
 * @param {any} text
 * @param {any} col_delimiter text or array of texts
 * @param {any} row_delimiter text or array of texts
 * @param {boolean} ignore_empty
 * @param {number} match_mode 1 = case-insensitive
 * @param {any} pad_with
 * @return The split text as an array
 * @customfunction
 */
function TEXTSPLIT(text, col_delimiter, row_delimiter, ignore_empty, match_mode, pad_with) {
  var s = text_(text);
  var cd = omitted_(col_delimiter) ? [] : delims_(col_delimiter);
  var rd = omitted_(row_delimiter) ? [] : delims_(row_delimiter);
  if (!cd.length && !rd.length) xlErr_("#VALUE!", "TEXTSPLIT needs a delimiter");
  var skip = omitted_(ignore_empty) ? false : bool_(ignore_empty, "ignore_empty");
  var ci = !omitted_(match_mode) && int_(match_mode, "match_mode") === 1;
  var pad = pad_with === undefined ? "#N/A" : pad_with;
  var keep = function (x) { return !skip || x !== ""; };

  var rows = (rd.length ? splitMulti_(s, rd, ci) : [s]).filter(keep).map(function (r) {
    return (cd.length ? splitMulti_(r, cd, ci) : [r]).filter(keep);
  }).filter(function (r) { return r.length; });
  if (!rows.length) xlErr_("#CALC!", "empty result");
  var width = Math.max.apply(null, rows.map(function (r) { return r.length; }));
  return rows.map(function (r) {
    while (r.length < width) r.push(pad);
    return r;
  });
}
