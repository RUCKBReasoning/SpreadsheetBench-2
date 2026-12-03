// @requires: core, bessel
// @source: ecma-376:18.17.7.23

/**
 * Excel BESSELI(x, n): the modified Bessel function I_n(x), for integer order n >= 0 (n is truncated).
 *
 * @param {number} x
 * @param {number} n order
 * @return The Bessel function value
 * @customfunction
 */
function BESSELI(x, n) {
  var a = besselArgs_(x, n);
  return besselI_(a[0], a[1]);
}
