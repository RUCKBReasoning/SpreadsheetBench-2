// @requires: core, bessel
// @source: ecma-376:18.17.7.24

/**
 * Excel BESSELJ(x, n): the Bessel function J_n(x), for integer order n >= 0 (n is truncated).
 * Accurate to double precision; Excel's own BESSELJ can differ by about 3e-7 relative.
 *
 * @param {number} x
 * @param {number} n order
 * @return The Bessel function value
 * @customfunction
 */
function BESSELJ(x, n) {
  var a = besselArgs_(x, n);
  return besselJ_(a[0], a[1]);
}
