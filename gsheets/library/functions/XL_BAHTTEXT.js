// @requires: core
// @excel: BAHTTEXT
// @source: ecma-376:18.17.7.22, excel-fitted

/**
 * Excel BAHTTEXT(number): the amount in Thai words with บาท (baht) and สตางค์ (satang),
 * or บาทถ้วน for a whole amount. Satang are rounded to two decimals.
 *
 * Sheets has its own BAHTTEXT, which always wins over a custom function of that name. It
 * differs from Excel for a final 1 after hundreds or millions: it writes หนึ่ง where Excel
 * writes เอ็ด (101 → หนึ่งร้อยเอ็ด). So this is XL_BAHTTEXT, and the converter rewrites
 * BAHTTEXT calls to it.
 *
 * @param {number} number
 * @return Thai text
 * @customfunction
 */
function XL_BAHTTEXT(number) {
  return lift_(number, function (v) {
    var n = num_(v, "number");
    var neg = n < 0, cents = Math.round(Math.abs(n) * 100);
    var baht = Math.floor(cents / 100), satang = cents % 100;
    var out = neg ? "ลบ" : "";
    if (baht > 0 || satang === 0) out += thaiNumber_(baht) + "บาท";
    return out + (satang === 0 ? "ถ้วน" : thaiNumber_(satang) + "สตางค์");
  });
}

var THAI_DIGITS_ = ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];
var THAI_PLACES_ = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

/** Whole number in Thai words; groups of six digits are joined with ล้าน (million). */
function thaiNumber_(n) {
  if (n === 0) return THAI_DIGITS_[0];
  var groups = [];
  while (n > 0) { groups.unshift(n % 1000000); n = Math.floor(n / 1000000); }
  var out = "";
  for (var g = 0; g < groups.length; g++) {
    if (g > 0) out += "ล้าน";
    out += thaiGroup_(groups[g], g > 0 || out !== "");
  }
  return out;
}

/** Up to six digits. A final 1 after higher digits is เอ็ด; 2 tens is ยี่สิบ; 1 ten is สิบ. */
function thaiGroup_(n, hasHigher) {
  var s = String(n), out = "";
  for (var i = 0; i < s.length; i++) {
    var d = +s[i], place = s.length - 1 - i;
    if (d === 0) continue;
    if (place === 0 && d === 1 && (s.length > 1 || hasHigher)) out += "เอ็ด";
    else if (place === 1 && d === 1) out += "สิบ";
    else if (place === 1 && d === 2) out += "ยี่สิบ";
    else out += THAI_DIGITS_[d] + THAI_PLACES_[place];
  }
  return out;
}
