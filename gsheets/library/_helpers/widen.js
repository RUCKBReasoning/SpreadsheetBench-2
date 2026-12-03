// @requires: core

// Half-width → full-width conversion for JIS and DBCS: ASCII ! to ~ → U+FF01-FF5E,
// space → U+3000, half-width katakana (U+FF61-FF9F) → full-width, merging a following
// voiced (ﾞ) or semi-voiced (ﾟ) mark into the kana where one exists.

var HALF_KANA_ = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜";

function widen_(s) {
  var out = "";
  for (var i = 0; i < s.length; i++) {
    var c = s.charCodeAt(i);
    if (c === 0x20) { out += "　"; continue; }
    if (c >= 0x21 && c <= 0x7e) { out += String.fromCharCode(c + 0xfee0); continue; }
    if (c >= 0xff61 && c <= 0xff9f) {
      var k = HALF_KANA_.charCodeAt(c - 0xff61), next = s.charCodeAt(i + 1);
      if (next === 0xff9e && voiceable_(k)) { out += String.fromCharCode(k === 0x30a6 ? 0x30f4 : k + 1); i++; continue; }
      if (next === 0xff9f && k >= 0x30cf && k <= 0x30db && (k - 0x30cf) % 3 === 0) { out += String.fromCharCode(k + 2); i++; continue; }
      out += String.fromCharCode(k);
      continue;
    }
    out += s[i];
  }
  return out;
}

/** Kana that take the voiced mark: カ-ト (every other code point), ハ-ホ, and ウ → ヴ. */
function voiceable_(k) {
  if (k === 0x30a6) return true;
  if (k >= 0x30ab && k <= 0x30c8) return k === 0x30c4 || k === 0x30c6 || k === 0x30c8 || (k <= 0x30c1 && (k - 0x30ab) % 2 === 0);
  return k >= 0x30cf && k <= 0x30db && (k - 0x30cf) % 3 === 0;
}
