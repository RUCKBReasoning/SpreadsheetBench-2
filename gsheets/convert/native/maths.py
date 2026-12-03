"""Native rules: AGGREGATE, PERCENTOF and the Bessel functions (see convert/native/__init__.py).

Behaviour matched: library/functions/AGGREGATE.js, PERCENTOF.js, BESSEL*.js (and
library/_helpers/bessel.js), which follow Excel; library/tests/expected.json holds Excel's values.
"""

from . import NativeRule
from .util import arg, err, lit_int

# function_num → (Sheets function, takes k)
AGG_FNS = {
    1: ("AVERAGE", False), 2: ("COUNT", False), 3: ("COUNTA", False), 4: ("MAX", False), 5: ("MIN", False),
    6: ("PRODUCT", False), 7: ("STDEV.S", False), 8: ("STDEV.P", False), 9: ("SUM", False), 10: ("VAR.S", False),
    11: ("VAR.P", False), 12: ("MEDIAN", False), 13: ("MODE.SNGL", False), 14: ("LARGE", True), 15: ("SMALL", True),
    16: ("PERCENTILE.INC", True), 17: ("QUARTILE.INC", True), 18: ("PERCENTILE.EXC", True), 19: ("QUARTILE.EXC", True),
}
SKIP_ERRORS = {2, 3, 6, 7}
HIDDEN_ROWS = {1, 5}  # without errors to skip: SUBTOTAL(10x) skips hidden rows as Excel does


def _noerr(r):
    return f'IFERROR({r},"")'


def _agg_one(fn, opt, refs, k):
    """AGGREGATE with a literal function number and option."""
    name, takes_k = AGG_FNS[fn]
    skip = opt in SKIP_ERRORS
    if takes_k:
        if k is None:
            return err("#VALUE!")
        vals = _noerr(refs[0]) if skip else refs[0]
        return f"ARRAYFORMULA({name}({vals},{k}))"
    if fn <= 11 and opt in HIDDEN_ROWS:
        return f"SUBTOTAL({100 + fn},{','.join(refs)})"
    if fn == 3:  # COUNTA: non-blank values; errors count unless skipped
        if not skip:
            return f"COUNTA({','.join(refs)})"
        return "+".join(f"SUMPRODUCT(NOT(ISBLANK({r}))*NOT(ISERROR({r})))" for r in refs)
    if skip:
        return f"ARRAYFORMULA({name}({','.join(_noerr(r) for r in refs)}))"
    return f"{name}({','.join(refs)})"


def aggregate(args, ctx):
    if len(args) < 3:
        return None
    fn, opt = lit_int(arg(args, 0)), lit_int(arg(args, 1, "0"))
    refs = [a.strip() for a in args[2:]]
    if fn is not None and opt is not None:
        if not (1 <= fn <= 19 and 0 <= opt <= 7):
            return err("#VALUE!")
        k = None
        if AGG_FNS[fn][1]:
            if len(refs) < 2:
                return err("#VALUE!")
            refs, k = refs[:1], refs[1]
        return _agg_one(fn, opt, refs, k)
    # Function number or option computed at runtime: every form, picked by CHOOSE.
    f, o = arg(args, 0), arg(args, 1, "0")
    k = refs[1] if len(refs) >= 2 else None
    plain = [_agg_one(n, 4, refs if not AGG_FNS[n][1] else refs[:1], k) for n in range(1, 20)]
    skipped = [_agg_one(n, 6, refs if not AGG_FNS[n][1] else refs[:1], k) for n in range(1, 20)]
    hidden = [_agg_one(n, 5, refs if not AGG_FNS[n][1] else refs[:1], k) for n in range(1, 20)]
    body = (f"IF(OR(xl_f<1,xl_f>19,xl_o<0,xl_o>7),{err('#VALUE!')},"
            f"IF(OR(xl_o=2,xl_o=3,xl_o=6,xl_o=7),CHOOSE(xl_f,{','.join(skipped)}),"
            f"IF(OR(xl_o=1,xl_o=5),CHOOSE(xl_f,{','.join(hidden)}),CHOOSE(xl_f,{','.join(plain)}))))")
    return f"LET(xl_f,INT({f}),xl_o,INT({o}),{body})"


# --- PERCENTOF and the Bessel functions -------------------------------------------------------

import re  # noqa: E402

from .util import lit_num, lit_str  # noqa: E402

REF_RE = re.compile(r"^(?:(?:'[^']+'|[\w.]+)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$|^[A-Za-z_][\w.]*$")


def _sum_arg(a):
    """percentSum_'s operand: a literal text or logical passed directly is ignored (only numbers count)."""
    t = a.strip()
    if lit_str(t) is not None or t.upper() in ("TRUE", "FALSE"):
        return "0"
    return t


def percentof(args, ctx):
    if len(args) != 2:
        return None
    sub, tot = _sum_arg(args[0]), _sum_arg(args[1])
    out = f"SUM({sub})/SUM({tot})"
    plain = all(REF_RE.match(a) or lit_num(a) is not None for a in (sub, tot))
    return out if plain else f"ARRAYFORMULA({out})"


def _x(a):
    """besselArgs_ x: num_ (TRUE → 1, blank → 0, text → #VALUE!)."""
    n = lit_num(a)
    return repr(float(n)) if n is not None and n != int(n) else str(int(n)) if n is not None else f"({a})*1"


def _order(args):
    """besselArgs_ n: truncated; a literal is folded."""
    a = arg(args, 1, "0")
    n = lit_num(a)
    return str(int(n)) if n is not None else f"TRUNC({a})"


# besselJAll_'s backward recurrence, as a REDUCE over k = m..1 with state
# (j[k+1], j[k], norm so far, extra...) rescaled by 1e-250 whenever |j[k-1]| > 1e250.
def _miller(x, extra_init, extra_next):
    return (f"REDUCE(HSTACK(0,1E-300,2E-300{extra_init}),SEQUENCE(xl_mm,1,xl_mm,-1),LAMBDA(xl_c,xl_k,"
            f"LET(xl_p,INDEX(xl_c,1,1),xl_q,INDEX(xl_c,1,2),xl_j,2*xl_k/{x}*xl_q-xl_p,xl_i,xl_k-1,"
            f"xl_w,HSTACK(xl_q,xl_j,INDEX(xl_c,1,3)+IF(xl_i=0,xl_j,IF(ISEVEN(xl_i),2*xl_j,0)){extra_next}),"
            "IF(ABS(xl_j)>1E250,xl_w*1E-250,xl_w))))")


MILLER_M = "xl_mx,MAX(xl_n,{x}),xl_mm,2*ROUNDUP((xl_mx+30+SQRT(40*xl_mx))/2,0)"


def besselj(args, ctx):
    if not args or len(args) > 2:
        return None
    st = _miller("xl_xa", ",0", ",IF(xl_i=xl_n,xl_j,INDEX(xl_c,1,4))")
    return (f"LET(xl_x,{_x(arg(args, 0, '0'))},xl_n,{_order(args)},xl_xa,ABS(xl_x),IF(xl_n<0,{err('#NUM!')},"
            f"IF(xl_xa=0,IF(xl_n=0,1,0),LET({MILLER_M.format(x='xl_xa')},xl_st,{st},"
            "IF(AND(xl_x<0,ISODD(xl_n)),-1,1)*INDEX(xl_st,1,4)/INDEX(xl_st,1,3)))))")


def bessely(args, ctx):
    if not args or len(args) > 2:
        return None
    # Neumann sums accumulated in the backward pass (both linear in j, so they rescale with it):
    # s0 += (-1)^k j[2k]/k at i = 2k; s1 += (-1)^k (j[2k-1] - j[2k+1])/2/k at i = 2k-1 (j[i+2] is xl_p).
    st = _miller("xl_x", ",IF(ISODD(xl_mm/2),-1,1)*1E-300/(xl_mm/2),0",
                 ",INDEX(xl_c,1,4)+IF(AND(xl_i>0,ISEVEN(xl_i)),IF(ISODD(xl_i/2),-1,1)*xl_j/(xl_i/2),0),"
                 "INDEX(xl_c,1,5)+IF(ISODD(xl_i),IF(ISODD((xl_i+1)/2),-1,1)*(xl_j-xl_p)/2/((xl_i+1)/2),0)")
    fwd = ("INDEX(REDUCE(HSTACK(xl_ya,xl_yb),SEQUENCE(MAX(xl_n-1,1)),LAMBDA(xl_c,xl_i,IF(xl_i>=xl_n,xl_c,"
           "HSTACK(INDEX(xl_c,1,2),2*xl_i/xl_x*INDEX(xl_c,1,2)-INDEX(xl_c,1,1))))),1,2)")
    return (f"LET(xl_x,{_x(arg(args, 0, '0'))},xl_n,{_order(args)},IF(OR(xl_n<0,xl_x<=0),{err('#NUM!')},"
            f"LET({MILLER_M.format(x='xl_x')},xl_st,{st},xl_nm,INDEX(xl_st,1,3),"
            "xl_ja,INDEX(xl_st,1,2)/xl_nm,xl_jb,INDEX(xl_st,1,1)/xl_nm,xl_sa,INDEX(xl_st,1,4)/xl_nm,xl_sb,INDEX(xl_st,1,5)/xl_nm,"
            "xl_lg,LN(xl_x/2)+0.5772156649015329,xl_ya,(2/PI())*(xl_lg*xl_ja-2*xl_sa),"
            f"xl_yb,-(2/PI())*(xl_ja/xl_x-xl_lg*xl_jb-2*xl_sb),IF(xl_n=0,xl_ya,{fwd}))))")


def besseli(args, ctx):
    if not args or len(args) > 2:
        return None
    # besselI_: term = (x/2)^n/n! by the port's running product, then term *= q/(k(k+n)); the terms the
    # port's 1e-17 stop leaves out (INT(|x|)+50 always reaches it) don't change the sum.
    return (f"LET(xl_x,{_x(arg(args, 0, '0'))},xl_n,{_order(args)},xl_h,xl_x/2,xl_q,xl_h*xl_h,IF(xl_n<0,{err('#NUM!')},"
            "LET(xl_t,REDUCE(1,SEQUENCE(MAX(xl_n,1)),LAMBDA(xl_a,xl_i,IF(xl_i>xl_n,xl_a,xl_a*(xl_h/xl_i)))),"
            "INDEX(REDUCE(HSTACK(xl_t,xl_t),SEQUENCE(INT(ABS(xl_x))+50),LAMBDA(xl_a,xl_k,"
            "LET(xl_v,INDEX(xl_a,1,1)*(xl_q/(xl_k*(xl_k+xl_n))),HSTACK(xl_v,INDEX(xl_a,1,2)+xl_v)))),1,2))))")


def besselk(args, ctx):
    if not args or len(args) > 2:
        return None
    # besselK_: trapezoid rule, h = 0.02, t < 60; the terms after the port's 1e-18 stop are negligible.
    return (f"ARRAYFORMULA(LET(xl_x,{_x(arg(args, 0, '0'))},xl_n,{_order(args)},IF(OR(xl_n<0,xl_x<=0),{err('#NUM!')},"
            "LET(xl_t,SEQUENCE(2999,1,0.02,0.02),"
            "(0.5*EXP(-xl_x)+SUM(EXP(-xl_x*COSH(xl_t)+xl_n*xl_t)*(1+EXP(-2*xl_n*xl_t))/2))*0.02))))")


RULES = {
    "AGGREGATE": NativeRule("AVERAGE..QUARTILE.EXC, IFERROR, SUBTOTAL", aggregate,
                            "AGGREGATE(fn,opt,ref) → the function over IFERROR(ref,\"\") when errors are skipped; "
                            "SUBTOTAL(100+fn) for hidden-row options 1/5; CHOOSE over all forms when fn/opt are computed"),
    "PERCENTOF": NativeRule("SUM", percentof, "SUM(data_subset)/SUM(data_all); text and logicals passed directly count 0"),
    "BESSELJ": NativeRule("REDUCE, HSTACK, SEQUENCE", besselj,
                          "the port's Miller backward recurrence as REDUCE with a (j[k+1], j[k], norm, J_n) state"),
    "BESSELY": NativeRule("REDUCE, HSTACK, SEQUENCE, LN, PI", bessely,
                          "Miller pass accumulating the norm and both Neumann sums, then the forward recurrence"),
    "BESSELI": NativeRule("REDUCE, HSTACK, SEQUENCE", besseli, "the port's power series, term by term in REDUCE"),
    "BESSELK": NativeRule("SUM, SEQUENCE, EXP, COSH", besselk, "the port's trapezoid sum over SEQUENCE"),
}
