// @requires: core

/** Delimiter argument (text or array of texts) → list of non-empty delimiters. */
function delims_(d) {
  return flat_([d]).map(text_).filter(function (s) { return s !== ""; });
}

/** Earliest delimiter match at or after `from`: [start, length], or null. Longest wins on a tie. */
function findFwd_(s, ds, from) {
  var best = null;
  for (var i = 0; i < ds.length; i++) {
    var p = s.indexOf(ds[i], from);
    if (p >= 0 && (!best || p < best[0] || (p === best[0] && ds[i].length > best[1]))) best = [p, ds[i].length];
  }
  return best;
}

/** Latest delimiter match ending at or before `to`: [start, length], or null. */
function findBack_(s, ds, to) {
  var best = null;
  for (var i = 0; i < ds.length; i++) {
    if (ds[i].length > to) continue;
    var p = s.lastIndexOf(ds[i], to - ds[i].length);
    if (p >= 0 && (!best || p > best[0] || (p === best[0] && ds[i].length > best[1]))) best = [p, ds[i].length];
  }
  return best;
}

/**
 * Position of the n-th delimiter for TEXTBEFORE/TEXTAFTER (negative n counts from the
 * end): [start, length], or null when not found. An empty delimiter matches the start
 * (or the end, searching backwards).
 */
function nthDelim_(text, delimiter, n, matchMode, matchEnd) {
  var ci = matchMode === 1;
  var s = ci ? text.toLowerCase() : text;
  var raw = flat_([delimiter]).map(text_);
  var ds = raw.filter(function (x) { return x !== ""; }).map(function (x) { return ci ? x.toLowerCase() : x; });
  if (!ds.length) return n > 0 ? [0, 0] : [s.length, 0];
  var hit = null, k;
  if (n > 0) {
    for (k = 0, hit = [0, 0]; k < n; k++) {
      var next = findFwd_(s, ds, k ? hit[0] + hit[1] : 0);
      if (!next) return matchEnd && k === n - 1 ? [s.length, 0] : null;
      hit = next;
    }
  } else {
    for (k = 0, hit = [s.length, 0]; k < -n; k++) {
      var prev = findBack_(s, ds, hit[0]);
      if (!prev) return matchEnd && k === -n - 1 ? [0, 0] : null;
      hit = prev;
    }
  }
  return hit;
}

/** Split s on any of ds (longest match first); case-insensitive when ci. */
function splitMulti_(s, ds, ci) {
  var hay = ci ? s.toLowerCase() : s;
  var keys = ds.map(function (d) { return ci ? d.toLowerCase() : d; });
  var out = [], from = 0, hit;
  while ((hit = findFwd_(hay, keys, from))) {
    out.push(s.slice(from, hit[0]));
    from = hit[0] + hit[1];
  }
  out.push(s.slice(from));
  return out;
}
