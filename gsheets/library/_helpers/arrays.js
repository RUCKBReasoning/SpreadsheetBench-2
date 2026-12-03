// @requires: core

/** Rows [r0, r1) and columns [c0, c1) of a 2D array; empty result is Excel's #CALC!. */
function slice2_(g, rs, cs) {
  if (rs[1] <= rs[0] || cs[1] <= cs[0]) xlErr_("#CALC!", "empty array");
  return spill_(g.slice(rs[0], rs[1]).map(function (row) { return row.slice(cs[0], cs[1]); }));
}

/** Excel spills a referenced blank cell as 0; do the same for values passed through. */
function spill_(g) {
  return g.map(function (row) {
    return row.map(function (v) { return isBlank_(v) ? 0 : v; });
  });
}
