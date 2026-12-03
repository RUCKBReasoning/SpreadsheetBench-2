// @requires: core, arrays
// @source: microsoft-docs

/**
 * Excel SORTBY(array, by_array1, [sort_order1], [by_array2, sort_order2], ...).
 * by_arrays that are columns sort rows; by_arrays that are rows sort columns. The sort
 * is stable, numbers < text < logicals, and blanks go last in either order.
 *
 * @param {any} array
 * @param {any} by_array1
 * @param {number} sort_order1 1 ascending, -1 descending
 * @return The sorted array
 * @customfunction
 */
function SORTBY(array, by_array1, sort_order1) {
  var g = grid_(array);
  var keys = [];
  for (var a = 1; a < arguments.length; a += 2) {
    var by = grid_(arguments[a]);
    var order = omitted_(arguments[a + 1]) ? 1 : int_(arguments[a + 1], "sort_order");
    if (order !== 1 && order !== -1) xlErr_("#VALUE!", "sort_order must be 1 or -1");
    keys.push({ by: by, order: order });
  }
  if (!keys.length) xlErr_("#VALUE!", "SORTBY needs by_array1");

  var byRows = keys[0].by[0].length === 1 && !(keys[0].by.length === 1 && g.length === 1);
  for (var k = 0; k < keys.length; k++) {
    var b = keys[k].by;
    var ok = byRows ? b[0].length === 1 && b.length === g.length : b.length === 1 && b[0].length === g[0].length;
    if (!ok) xlErr_("#VALUE!", "by_array size does not match array");
    keys[k].vals = byRows ? b.map(function (r) { return r[0]; }) : b[0];
  }

  var n = byRows ? g.length : g[0].length;
  var idx = [];
  for (var i = 0; i < n; i++) idx.push(i);
  idx.sort(function (x, y) {
    for (var k = 0; k < keys.length; k++) {
      var vx = keys[k].vals[x], vy = keys[k].vals[y];
      var bx = isBlank_(vx), bY = isBlank_(vy);
      if (bx || bY) { if (bx !== bY) return bx ? 1 : -1; continue; }
      var c = cmp_(vx, vy) * keys[k].order;
      if (c) return c;
    }
    return x - y;
  });
  if (byRows) return spill_(idx.map(function (i) { return g[i]; }));
  return spill_(g.map(function (row) { return idx.map(function (i) { return row[i]; }); }));
}
