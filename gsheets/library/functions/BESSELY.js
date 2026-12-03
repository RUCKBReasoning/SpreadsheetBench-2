// @requires: core, bessel
// @source: ecma-376:18.17.7.26

/**
 * Excel BESSELY(x, n): the Bessel function Y_n(x) (Weber); x must be > 0, for integer order n >= 0 (n is truncated).
 *
 * @param {number} x
 * @param {number} n order
 * @return The Bessel function value
 * @customfunction
 */
function BESSELY(x, n) {
  var a = besselArgs_(x, n);
  if (a[0] <= 0) xlErr_("#NUM!", "x <= 0");
  return besselY_(a[0], a[1]);
}
