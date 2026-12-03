// @requires: core, text, TEXTBEFORE
// @source: microsoft-docs

/**
 * Excel TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]).
 *
 * @param {any} text
 * @param {any} delimiter text or array of texts
 * @param {number} instance_num negative counts from the end
 * @param {number} match_mode 1 = case-insensitive
 * @param {number} match_end 1 = treat the end of text as a delimiter
 * @param {any} if_not_found
 * @return Text after the delimiter
 * @customfunction
 */
function TEXTAFTER(text, delimiter, instance_num, match_mode, match_end, if_not_found) {
  return textAround_(text, delimiter, instance_num, match_mode, match_end, if_not_found, false);
}
