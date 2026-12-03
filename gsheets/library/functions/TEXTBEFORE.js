// @requires: core, text
// @source: microsoft-docs

/**
 * Excel TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]).
 *
 * @param {any} text
 * @param {any} delimiter text or array of texts
 * @param {number} instance_num negative counts from the end
 * @param {number} match_mode 1 = case-insensitive
 * @param {number} match_end 1 = treat the end of text as a delimiter
 * @param {any} if_not_found
 * @return Text before the delimiter
 * @customfunction
 */
function TEXTBEFORE(text, delimiter, instance_num, match_mode, match_end, if_not_found) {
  return textAround_(text, delimiter, instance_num, match_mode, match_end, if_not_found, true);
}

function textAround_(text, delimiter, instance_num, match_mode, match_end, if_not_found, before) {
  var n = omitted_(instance_num) ? 1 : int_(instance_num, "instance_num");
  var mode = omitted_(match_mode) ? 0 : int_(match_mode, "match_mode");
  var end = omitted_(match_end) ? false : bool_(match_end, "match_end");
  return lift_(text, function (t) {
    var s = text_(t);
    if (n === 0 || Math.abs(n) > Math.max(s.length, 1)) xlErr_("#VALUE!", "instance_num out of range");
    var hit = nthDelim_(s, delimiter, n, mode, end);
    if (!hit) {
      if (if_not_found !== undefined) return if_not_found;
      xlErr_("#N/A", "delimiter not found");
    }
    return before ? s.slice(0, hit[0]) : s.slice(hit[0] + hit[1]);
  });
}
