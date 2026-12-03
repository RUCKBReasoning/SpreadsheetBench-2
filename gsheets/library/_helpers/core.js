// Shared helpers for the Excel-compatibility custom functions.
//
// Apps Script exposes every top-level function as a custom function unless its name
// ends with "_", so everything here is suffixed. Custom functions receive values, not
// references: a range arrives as a 2D array, a single cell as a scalar, blanks as "",
// and date cells as JS Date objects.

var XL_ERRORS_ = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
  "#GETTING_DATA", "#SPILL!", "#CALC!", "#ERROR!"];

/** True for an Excel error value, however it reached us (error text or an Error). */
function isErr_(v) {
  if (v instanceof Error) return true;
  return typeof v === "string" && XL_ERRORS_.indexOf(v.toUpperCase()) >= 0;
}

/** Excel error code carried by an error value. */
function errCode_(v) {
  return v instanceof Error ? String(v.message).split(" ")[0] : String(v).toUpperCase();
}

/**
 * Raise an Excel error. Sheets has no way for a custom function to return a native
 * #N/A, so it shows #ERROR! with the Excel code first in the message; IFERROR still
 * catches it.
 */
function xlErr_(code, detail) {
  throw new Error(detail ? code + " " + detail : code);
}

function isBlank_(v) {
  return v === "" || v === null || v === undefined;
}

/** An omitted or empty optional argument. */
function omitted_(v) {
  return v === undefined || v === null || v === "";
}

/** Sheets date (a JS Date in the script's timezone) → Excel serial number. */
function serial_(d) {
  return (d.getTime() - d.getTimezoneOffset() * 60000) / 86400000 + 25569;
}

/** Any argument → 2D array. */
function grid_(v) {
  if (Array.isArray(v)) return Array.isArray(v[0]) ? v : [v];
  return [[v]];
}

/** All values of all arguments, row by row. */
function flat_(args) {
  var out = [];
  for (var i = 0; i < args.length; i++) {
    var g = grid_(args[i]);
    for (var r = 0; r < g.length; r++) for (var c = 0; c < g[r].length; c++) out.push(g[r][c]);
  }
  return out;
}

/** Coerce a scalar argument the way Excel does for a direct (non-range) number argument. */
function num_(v, what) {
  if (Array.isArray(v)) v = grid_(v)[0][0];
  if (isErr_(v)) xlErr_(errCode_(v));
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (v instanceof Date) return serial_(v);
  if (isBlank_(v)) return 0;
  var n = Number(String(v).trim());
  if (String(v).trim() === "" || isNaN(n)) xlErr_("#VALUE!", (what || "argument") + " is not a number");
  return n;
}

function int_(v, what) {
  return Math.trunc(num_(v, what));
}

function bool_(v, what) {
  if (Array.isArray(v)) v = grid_(v)[0][0];
  if (typeof v === "boolean") return v;
  if (typeof v === "string" && /^(TRUE|FALSE)$/i.test(v)) return v.toUpperCase() === "TRUE";
  return num_(v, what) !== 0;
}

/** Scalar argument → text, as Excel would show it. */
function text_(v) {
  if (Array.isArray(v)) v = grid_(v)[0][0];
  if (isErr_(v)) xlErr_(errCode_(v));
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (v instanceof Date) return String(serial_(v));
  return isBlank_(v) ? "" : String(v);
}

/** Apply fn to every cell of a possibly-2D argument, returning a scalar or a 2D array. */
function lift_(v, fn) {
  if (!Array.isArray(v)) return fn(v);
  var g = grid_(v);
  if (g.length === 1 && g[0].length === 1) return fn(g[0][0]);
  return g.map(function (row) {
    return row.map(function (x) {
      try { return fn(x); } catch (e) { return errCode_(e); }
    });
  });
}

/** Excel sort order for values: numbers < text (case-insensitive) < logicals; blanks last. */
function cmp_(a, b) {
  var ra = rank_(a), rb = rank_(b);
  if (ra !== rb) return ra - rb;
  if (ra === 0) return numOf_(a) - numOf_(b);
  if (ra === 1) {
    var x = String(a).toLowerCase(), y = String(b).toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  if (ra === 2) return (a ? 1 : 0) - (b ? 1 : 0);
  return 0;
}

function rank_(v) {
  if (isBlank_(v)) return 4;
  if (isErr_(v)) return 3;
  if (typeof v === "number" || v instanceof Date) return 0;
  if (typeof v === "boolean") return 2;
  return 1;
}

function numOf_(v) {
  return v instanceof Date ? serial_(v) : v;
}
