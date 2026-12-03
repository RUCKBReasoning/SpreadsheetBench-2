// @requires: core
// @source: microsoft-docs

/**
 * Excel NUMBERVALUE(text, [decimal_separator], [group_separator]): converts text to a
 * number independent of locale. Spaces are ignored and each trailing % divides by 100.
 *
 * @param {any} text
 * @param {string} decimal_separator defaults to "."
 * @param {string} group_separator defaults to ","
 * @return The number
 * @customfunction
 */
function NUMBERVALUE(text, decimal_separator, group_separator) {
  var dec = omitted_(decimal_separator) ? "." : text_(decimal_separator)[0];
  var grp = omitted_(group_separator) ? "," : text_(group_separator)[0];
  if (dec === grp) xlErr_("#VALUE!", "separators must differ");
  return lift_(text, function (t) {
    if (typeof t === "number") return t;
    var s = text_(t).replace(/\s+/g, "");
    if (s === "") return 0;
    var pct = 0;
    while (s.charAt(s.length - 1) === "%") { pct++; s = s.slice(0, -1); }
    var d = s.indexOf(dec);
    if (d >= 0 && (s.indexOf(dec, d + 1) >= 0 || s.indexOf(grp, d) >= 0)) xlErr_("#VALUE!", "bad separators");
    s = s.split(grp).join("");
    if (d >= 0) s = s.replace(dec, ".");
    if (!/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(s)) xlErr_("#VALUE!", "not a number");
    return Number(s) / Math.pow(100, pct);
  });
}
