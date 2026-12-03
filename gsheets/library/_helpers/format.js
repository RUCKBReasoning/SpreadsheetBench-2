// @requires: core

/**
 * A number as VALUETOTEXT writes it: 15 significant digits, in full when that takes at
 * most 20 characters (sign aside), otherwise in scientific notation such as 1E+20.
 */
function numberText_(n) {
  if (n === 0) return "0";
  var m = /^(-?)(\d)(?:\.(\d+))?e([+-]\d+)$/.exec(Number(n.toPrecision(15)).toExponential(14));
  var sign = m[1], digits = (m[2] + (m[3] || "")).replace(/0+$/, ""), exp = parseInt(m[4], 10);
  var fixed;
  if (exp < 0) fixed = "0." + "0".repeat(-exp - 1) + digits;
  else if (digits.length <= exp + 1) fixed = digits + "0".repeat(exp + 1 - digits.length);
  else fixed = digits.slice(0, exp + 1) + "." + digits.slice(exp + 1);
  if (fixed.length <= 20) return sign + fixed;
  var mant = digits.length > 1 ? digits[0] + "." + digits.slice(1) : digits;
  return sign + mant + "E" + (exp < 0 ? "-" : "+") + (Math.abs(exp) < 10 ? "0" : "") + Math.abs(exp);
}

/** One value as ARRAYTOTEXT/VALUETOTEXT show it; strict quotes text. */
function valueText_(v, strict) {
  if (isErr_(v)) return errCode_(v);
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (v instanceof Date) return numberText_(serial_(v));
  if (typeof v === "number") return numberText_(v);
  if (isBlank_(v)) return "";
  return strict ? '"' + String(v).replace(/"/g, '""') + '"' : String(v);
}

/** The format argument: 0 concise (default) or 1 strict. */
function textFormat_(format) {
  var f = omitted_(format) ? 0 : int_(format, "format");
  if (f !== 0 && f !== 1) xlErr_("#VALUE!", "format must be 0 or 1");
  return f === 1;
}
