"""Native rules: finance (see convert/native/__init__.py).

AMORDEGRC, EUROCONVERT and the odd-period bonds ODDFPRICE/ODDFYIELD/ODDLPRICE/ODDLYIELD.
Behaviour matched: library/functions/<NAME>.js and library/_helpers/finance.js (the Apps Script
ports, Excel-fitted; their documented ODDF* differences from Excel are kept), so every formula
does the port's arithmetic: the same day counts (the fitted US 30/360, European 30/360, actual),
the same quasi-coupon dates (EDATE, or EOMONTH when the anchor date is a month end, as addMonths_),
the same Newton-then-bisection solver for ODDFYIELD (solve_), the same 15-digit ROUND for
AMORDEGRC/EUROCONVERT. Plan and alternatives: kb/seed/native.yaml.

Literal frequency/basis arguments are checked here and pick one day count; computed ones get
the runtime checks and every day count. Quasi-period sums are vectorised (SEQUENCE + SUM)
instead of the port's loops: same terms, summation order differs (last-digit differences).
"""

import math

from . import NativeRule
from .data import block
from .util import arg, err, lit_num, lit_str

NUM = err("#NUM!")


def fmt(x):
    """A Python number as a formula literal."""
    if x == int(x) and abs(x) < 1e15:
        return str(int(x))
    return repr(float(x))


def num(a):
    """A numeric argument: the literal itself, or the expression coerced as num_ does
    (TRUE → 1, blank → 0, numeric text → number, other text → #VALUE!)."""
    n = lit_num(a)
    if n is not None:
        return fmt(n)
    return f"({a})*1"


def date(a):
    """A date argument as dateArg_: whole serial (time of day dropped)."""
    n = lit_num(a)
    if n is not None:
        return fmt(math.floor(n))
    return f"INT({a})"


def trunc(a, default="0"):
    """An integer argument as int_ (truncated): a Python int for a literal, else TRUNC(...)."""
    a = default if a is None else a
    n = lit_num(a)
    if n is not None:
        return int(n)  # int() truncates toward zero, as Math.trunc
    return f"TRUNC({a})"


# Day counts as LAMBDA(xl_da,xl_dz, ...), elementwise (no AND/OR/MIN) so they take quasi-date arrays.
US_DAYS = ("LAMBDA(xl_da,xl_dz,LET(xl_pd,DAY(xl_da),xl_qd,DAY(xl_dz),"
           "xl_fa,(MONTH(xl_da)=2)*(DAY(xl_da+1)=1),xl_fz,(MONTH(xl_dz)=2)*(DAY(xl_dz+1)=1),"
           "(YEAR(xl_dz)-YEAR(xl_da))*360+(MONTH(xl_dz)-MONTH(xl_da))*30"
           "+IF((xl_qd=31)*(xl_pd>=30)+xl_fa*xl_fz,30,xl_qd)-IF((xl_pd=31)+xl_fa,30,xl_pd)))")
EU_DAYS = ("LAMBDA(xl_da,xl_dz,(YEAR(xl_dz)-YEAR(xl_da))*360+(MONTH(xl_dz)-MONTH(xl_da))*30"
           "+IF(DAY(xl_dz)>30,30,DAY(xl_dz))-IF(DAY(xl_da)>30,30,DAY(xl_da)))")
ACT_DAYS = "LAMBDA(xl_da,xl_dz,xl_dz-xl_da)"


def day_count(bs):
    """dayCount_ for basis bs (an int, or the name of a computed basis)."""
    if isinstance(bs, int):
        return US_DAYS if bs == 0 else EU_DAYS if bs == 4 else ACT_DAYS
    us, eu = US_DAYS[len("LAMBDA(xl_da,xl_dz,"):-1], EU_DAYS[len("LAMBDA(xl_da,xl_dz,"):-1]
    return f"LAMBDA(xl_da,xl_dz,IF({bs}=0,{us},IF({bs}=4,{eu},xl_dz-xl_da)))"


def period_days(bs, fq):
    """periodDays_: the normal length of the coupon period [da, dz)."""
    if isinstance(bs, int):
        body = "xl_dz-xl_da" if bs == 1 else f"365/{fq}" if bs == 3 else f"360/{fq}"
    else:
        body = f"IF({bs}=1,xl_dz-xl_da,IF({bs}=3,365/{fq},360/{fq}))"
    return f"LAMBDA(xl_da,xl_dz,{body})"


def quasi_date(anchor):
    """addMonths_(anchor, k*months, isEndOfMonth_(anchor)) as LAMBDA(xl_k) (xl_k may be an array)."""
    return f"LAMBDA(xl_k,IF(xl_ef,EOMONTH({anchor},xl_k*xl_mo),EDATE({anchor},xl_k*xl_mo)))"


def freq_basis(args, i_freq, i_basis):
    """(frequency, basis, LET pairs, runtime #NUM! checks) as freqBasis_; None when a literal is invalid."""
    fq, bs = trunc(arg(args, i_freq)), trunc(arg(args, i_basis, "0"))
    pairs, checks = [], []
    if isinstance(fq, int):
        if fq not in (1, 2, 4):
            return None
    else:
        pairs += ["xl_fq", fq]
        fq = "xl_fq"
        checks.append("(xl_fq<>1)*(xl_fq<>2)*(xl_fq<>4)")
    if isinstance(bs, int):
        if not 0 <= bs <= 4:
            return None
    else:
        pairs += ["xl_bs", bs]
        bs = "xl_bs"
        checks += ["xl_bs<0", "xl_bs>4"]
    return fq, bs, pairs, checks


# ---------------------------------------------------------------------------------------------
# ODDFPRICE / ODDFYIELD (oddfArgs_, oddfPrice_)

def _oddf_core(args, last_check):
    """LET pairs and checks shared by ODDFPRICE and ODDFYIELD: the price is PRICE_OF(yield) for both the
    short and the long odd first period. None for too few arguments, #NUM! for an invalid literal frequency/basis."""
    if len(args) < 8:
        return None
    fb = freq_basis(args, 7, 8)
    if fb is None:
        return NUM
    fq, bs, fbpairs, checks = fb
    head = ["xl_sd", date(args[0]), "xl_md", date(args[1]), "xl_is", date(args[2]), "xl_fc", date(args[3]),
            "xl_rt", num(args[4]), last_check[0], num(args[5]), "xl_rd", num(args[6])] + fbpairs
    checks = checks + ["xl_is<0", "NOT((xl_md>xl_fc)*(xl_fc>xl_sd)*(xl_sd>xl_is))", "xl_rt<0", "xl_rd<=0", last_check[1]]
    body = [
        "xl_mo", fmt(12 / fq) if isinstance(fq, int) else f"12/{fq}", "xl_ef", "DAY(xl_fc+1)=1",
        "xl_qq", quasi_date("xl_fc"), "xl_dc", day_count(bs), "xl_pl", period_days(bs, fq),
        "xl_cp", f"100*xl_rt/{fq}",
        # regular coupons after the first, up to and including maturity
        "xl_nn", "SUM(--(xl_qq(SEQUENCE(INT((xl_md-xl_fc)/(28*xl_mo))+2))<=xl_md))",
        "xl_nr", "xl_nn+(xl_qq(xl_nn)<xl_md)",
        "xl_pc", "xl_qq(-1)", "xl_sh", "xl_is>=xl_pc", "xl_ee", "xl_pl(xl_pc,xl_fc)",
        # long first period: quasi periods counted back from the first coupon
        "xl_nc", "1+SUM(--(xl_qq(-SEQUENCE(INT((xl_fc-xl_is)/(28*xl_mo))+2))>xl_is))",
        "xl_ii", "SEQUENCE(xl_nc)", "xl_qs", "xl_qq(-xl_ii)", "xl_qe", "xl_qq(1-xl_ii)",
        "xl_fr", "IF(xl_qs>xl_is,xl_qs,xl_is)", "xl_nl", "xl_pl(xl_qs,xl_qe)",
        "xl_wh", "IF(xl_fr=xl_qs,1,xl_dc(xl_fr,xl_qe)/xl_nl)",
        "xl_jq", "1+SUM(--(xl_qs>xl_sd))", "xl_qa", "xl_qq(-xl_jq)", "xl_qb", "xl_qq(1-xl_jq)",
        "xl_of", "IF(xl_sh,xl_dc(xl_sd,xl_fc)/xl_ee,xl_jq-1+xl_dc(xl_sd,xl_qb)/xl_pl(xl_qa,xl_qb))",
        "xl_ca", "IF(xl_sh,xl_cp*xl_dc(xl_is,xl_fc)/xl_ee,xl_cp*SUM(xl_wh))",
        "xl_cb", "IF(xl_sh,xl_cp*xl_dc(xl_is,xl_sd)/xl_ee,"
                 "xl_cp*SUM(IF(xl_sd>=xl_qe,xl_wh,IF(xl_sd>xl_fr,xl_dc(xl_fr,xl_sd)/xl_nl,0))))",
    ]
    return head, checks, body, fq


# oddfPrice_ with xl_ex = n + offset and xl_ks = offset + 1..n. xl_dv(a, t) is the port's a / Y^t with JS
# semantics: Y^t overflowing is Infinity there (term 0) but an error in Sheets, so it is mapped to 0 when
# Y > 0; Y^t = 0 (a / 0 = Infinity) and Y <= 0 with a fractional t (NaN) stay errors, which the solver
# treats as the port treats non-finite values.
PRICE_OF = ("LET(xl_yy,1+{y}/{fq},xl_dv,LAMBDA(xl_av,xl_tv,LET(xl_w,xl_yy^xl_tv,"
            "IF(ISERROR(xl_w),IF(xl_yy>0,0,xl_w),xl_av/xl_w))),"
            "xl_dv(xl_rd,xl_ex)+xl_dv(xl_ca,xl_of)-xl_cb+SUM(xl_dv(xl_cp,xl_ks)))")


def _wrap(head, checks, body, result):
    return (f"ARRAYFORMULA(LET({','.join(head)},IF(OR({','.join(checks)}),{NUM},"
            f"LET({','.join(body)},{result}))))")


def oddfprice(args, ctx):
    core = _oddf_core(args, ("xl_yl", "xl_yl<0"))
    if core is None or isinstance(core, str):
        return core
    head, checks, body, fq = core
    body += ["xl_ks", "SEQUENCE(xl_nr)+xl_of", "xl_ex", "xl_nr+xl_of"]
    return _wrap(head, checks, body, PRICE_OF.format(y="xl_yl", fq=fq))


def oddfyield(args, ctx):
    core = _oddf_core(args, ("xl_pr", "xl_pr<=0"))
    if core is None or isinstance(core, str):
        return core
    head, checks, body, fq = core
    lo = "xl_lo"
    body += [
        "xl_ks", "SEQUENCE(xl_nr)+xl_of", "xl_ex", "xl_nr+xl_of",
        "xl_fx", f"LAMBDA(xl_y,{PRICE_OF.format(y='xl_y', fq=fq)}-xl_pr)",
        # solve_: Newton from the coupon rate (forward-difference slope), state (x, 0 running / 1 converged / 2 broke)
        "xl_nw", "REDUCE(HSTACK(xl_rt,0),SEQUENCE(100),LAMBDA(xl_a,xl_i,IF(INDEX(xl_a,1,2)<>0,xl_a,"
                 "LET(xl_x,INDEX(xl_a,1,1),xl_f,xl_fx(xl_x),xl_h,MAX(1E-7,ABS(xl_x)*1E-7),"
                 "xl_d,(xl_fx(xl_x+xl_h)-xl_f)/xl_h,IF(IFERROR(xl_d=0,TRUE),HSTACK(xl_x,2),"
                 "LET(xl_z,xl_x-xl_f/xl_d,HSTACK(xl_z,IF(ABS(xl_z-xl_x)<1E-12,1,0))))))))",
        # then bisection on [-0.999*freq, 100]; state (lo, hi, f(lo), done, result). There 1+y/freq >= 0.001,
        # every term is positive and an error can only be an overflow: the port's +Infinity, kept as 1E308,
        # with products compared by sign when they overflow too.
        "xl_lo", f"-{fq}*0.999", "xl_fl", f"IFERROR(xl_fx({lo}),1E308)", "xl_fh", "xl_fx(100)",
    ]
    bis = ("REDUCE(HSTACK(xl_lo,100,xl_fl,0,0),SEQUENCE(200),LAMBDA(xl_a,xl_i,IF(INDEX(xl_a,1,4),xl_a,"
           "LET(xl_l,INDEX(xl_a,1,1),xl_u,INDEX(xl_a,1,2),xl_g,INDEX(xl_a,1,3),xl_m,(xl_l+xl_u)/2,"
           "xl_v,IFERROR(xl_fx(xl_m),1E308),IF(OR(ABS(xl_u-xl_l)<1E-14,xl_v=0),HSTACK(xl_l,xl_u,xl_g,1,xl_m),"
           "IF(IFERROR(xl_v*xl_g<0,SIGN(xl_v)*SIGN(xl_g)<0),HSTACK(xl_l,xl_m,xl_g,0,0),HSTACK(xl_m,xl_u,xl_v,0,0)))))))")
    result = (f"IF(INDEX(xl_nw,1,2)=1,INDEX(xl_nw,1,1),IF(NOT(IFERROR(IFERROR(xl_fl*xl_fh<=0,SIGN(xl_fl)*SIGN(xl_fh)<=0),FALSE)),{NUM},"
              f"LET(xl_bi,{bis},IF(INDEX(xl_bi,1,4),INDEX(xl_bi,1,5),(INDEX(xl_bi,1,1)+INDEX(xl_bi,1,2))/2))))")
    return _wrap(head, checks, body, result)


# ---------------------------------------------------------------------------------------------
# ODDLPRICE / ODDLYIELD (oddlArgs_, oddlSums_)

def _oddl_core(args, last_check):
    if len(args) < 7:
        return None
    fb = freq_basis(args, 6, 7)
    if fb is None:
        return NUM
    fq, bs, fbpairs, checks = fb
    head = ["xl_sd", date(args[0]), "xl_md", date(args[1]), "xl_ls", date(args[2]),
            "xl_rt", num(args[3]), last_check[0], num(args[4]), "xl_rd", num(args[5])] + fbpairs
    checks = checks + ["xl_ls<0", "NOT((xl_md>xl_sd)*(xl_sd>xl_ls))", "xl_rt<0", "xl_rd<=0", last_check[1]]
    if isinstance(bs, int):
        nl = f"360/{fq}" if bs in (0, 4) else "xl_qe-xl_qs"
    else:
        nl = f"IF((xl_bs=0)+(xl_bs=4),360/{fq},xl_qe-xl_qs)"
    body = [
        "xl_mo", fmt(12 / fq) if isinstance(fq, int) else f"12/{fq}", "xl_ef", "DAY(xl_ls+1)=1", "xl_qq", quasi_date("xl_ls"), "xl_dc", day_count(bs),
        "xl_ii", "SEQUENCE(INT((xl_md-xl_ls)/(28*xl_mo))+2)", "xl_qs", "xl_qq(xl_ii-1)", "xl_qe", "xl_qq(xl_ii)",
        "xl_ok", "xl_qs<xl_md", "xl_sp", "IF(xl_qe<xl_md,xl_qe,xl_md)", "xl_nl", nl,
        "xl_sc", "SUM(IF(xl_ok,xl_dc(xl_qs,xl_sp)/xl_nl,0))",
        "xl_sa", "SUM(IF(xl_ok*(xl_sd>xl_qs),xl_dc(xl_qs,IF(xl_sd<xl_sp,xl_sd,xl_sp))/xl_nl,0))",
        "xl_ss", "SUM(IF(xl_ok*(xl_sd<xl_sp),xl_dc(IF(xl_sd>xl_qs,xl_sd,xl_qs),xl_sp)/xl_nl,0))",
        "xl_cp", f"100*xl_rt/{fq}",
    ]
    return head, checks, body, fq


def oddlprice(args, ctx):
    core = _oddl_core(args, ("xl_yl", "xl_yl<0"))
    if core is None or isinstance(core, str):
        return core
    head, checks, body, fq = core
    return _wrap(head, checks, body, f"(xl_rd+xl_cp*xl_sc)/(1+xl_yl/{fq}*xl_ss)-xl_cp*xl_sa")


def oddlyield(args, ctx):
    core = _oddl_core(args, ("xl_pr", "xl_pr<=0"))
    if core is None or isinstance(core, str):
        return core
    head, checks, body, fq = core
    body += ["xl_py", "xl_pr+xl_cp*xl_sa"]
    return _wrap(head, checks, body, f"((xl_rd+xl_cp*xl_sc)-xl_py)/xl_py*{fq}/xl_ss")


# ---------------------------------------------------------------------------------------------
# AMORDEGRC

# roundWhole_: half away from zero after normalising to 15 significant digits.
ROUND_WHOLE = "LAMBDA(xl_v,IF(xl_v=0,0,SIGN(xl_v)*ROUND(ROUND(ABS(xl_v),14-INT(LOG10(ABS(xl_v)))),0)))"


def _leap(y):
    return f"((MOD({y},4)=0)*(MOD({y},100)<>0)+(MOD({y},400)=0))"


# yearFrac_ basis 1 (actual/actual, D. A. Wheeler's rule) for xl_da <= xl_dz, scalar.
YEARFRAC_ACT = (
    "LAMBDA(xl_da,xl_dz,LET(xl_ya,YEAR(xl_da),xl_ma,MONTH(xl_da),xl_pd,DAY(xl_da),"
    "xl_yz,YEAR(xl_dz),xl_mz,MONTH(xl_dz),xl_qd,DAY(xl_dz),"
    "xl_wy,(xl_ya=xl_yz)+(xl_yz=xl_ya+1)*((xl_ma>xl_mz)+(xl_ma=xl_mz)*(xl_pd>=xl_qd)),"
    "xl_ra,DATE(xl_ya,3,1),xl_rz,DATE(xl_yz,3,1),"
    f"xl_fb,(xl_ya=xl_yz)*{_leap('xl_ya')}+{_leap('xl_ya')}*(xl_da<xl_ra)"
    f"+{_leap('xl_yz')}*(xl_dz>=xl_rz)*(xl_rz>xl_da)+(xl_mz=2)*(xl_qd=29),"
    "(xl_dz-xl_da)/IF(xl_wy,IF(xl_fb,366,365),(DATE(xl_yz+1,1,1)-DATE(xl_ya,1,1))/(xl_yz-xl_ya+1))))")


def _year_frac(bs):
    """yearFrac_(xl_pu, xl_fi, basis) for xl_pu <= xl_fi."""
    us, eu = f"{US_DAYS}(xl_pu,xl_fi)/360", f"{EU_DAYS}(xl_pu,xl_fi)/360"
    act, a365 = f"{YEARFRAC_ACT}(xl_pu,xl_fi)", "(xl_fi-xl_pu)/365"
    if isinstance(bs, int):
        return {0: us, 1: act, 3: a365, 4: eu}[bs]
    return f"CHOOSE({bs}+1,{us},{act},0,{a365},{eu})"


def amordegrc(args, ctx):
    if len(args) < 6:
        return None
    bs = trunc(arg(args, 6, "0"))
    pairs = ["xl_c", num(args[0]), "xl_pu", date(args[1]), "xl_fi", date(args[2]), "xl_s", num(args[3]),
             "xl_p", f"INT({num(args[4])})" if lit_num(args[4]) is None else fmt(int(lit_num(args[4]) // 1)),
             "xl_r", num(args[5])]
    checks = []
    if isinstance(bs, int):
        if bs not in (0, 1, 3, 4):
            return NUM
    else:
        pairs += ["xl_b", bs]
        bs = "xl_b"
        checks += ["xl_b<0", "xl_b>4", "xl_b=2"]
    checks += ["xl_pu<0", "xl_fi<0", "xl_c<0", "xl_s<0", "xl_s>xl_c", "xl_p<0", "xl_r<=0", "xl_pu>xl_fi"]
    # schedule: period 0 booked rounded; then rate*book until the last two periods, each half the book left
    step = ("REDUCE(HSTACK(xl_c-xl_z,xl_z,xl_c),SEQUENCE(MAX(xl_p,1)),LAMBDA(xl_a,xl_n,IF(xl_n>xl_p,xl_a,"
            "LET(xl_bk,INDEX(xl_a,1,1),xl_dp,IF(xl_n<xl_np-2,xl_k*xl_bk,IF(xl_n=xl_np-2,xl_bk/2,INDEX(xl_a,1,2))),"
            "HSTACK(xl_bk-xl_dp,xl_dp,xl_bk)))))")
    return (f"LET({','.join(pairs)},IF(OR({','.join(checks)}),{NUM},LET(xl_l,1/xl_r,IF(xl_l<=2,{NUM},"
            f"LET(xl_k,xl_r*IF(xl_l<=4,1.5,IF(xl_l<=6,2,2.5)),xl_np,ROUNDUP(xl_l,0),IF(xl_p>=xl_np,0,"
            f"LET(xl_rw,{ROUND_WHOLE},xl_z,xl_rw({_year_frac(bs)}*xl_k*xl_c),xl_st,{step},"
            f"IF(INDEX(xl_st,1,3)<xl_s,0,xl_rw(INDEX(xl_st,1,2))))))))))")


# ---------------------------------------------------------------------------------------------
# EUROCONVERT

# Units per euro and calculation precision (decimals): EURO_RATES_ in library/functions/EUROCONVERT.js.
EURO_RATES = [
    ("EUR", 1, 2), ("BEF", 40.3399, 0), ("LUF", 40.3399, 0), ("DEM", 1.95583, 2), ("ESP", 166.386, 0),
    ("FRF", 6.55957, 2), ("IEP", 0.787564, 2), ("ITL", 1936.27, 0), ("NLG", 2.20371, 2), ("ATS", 13.7603, 2),
    ("PTE", 200.482, 1), ("FIM", 5.94573, 2), ("GRD", 340.75, 0), ("SIT", 239.64, 2),
]


@block("XL_EURO")
def euro_block(ctx):
    return [list(r) for r in EURO_RATES]


def _round_to(x, d):
    """roundTo_(x, d): half away from zero to d decimals, 15 significant digits first (elementwise)."""
    return (f"LET(xl_x,{x},xl_f,10^({d}),xl_v,ABS(xl_x)*xl_f,"
            f"IF(xl_v=0,0,SIGN(xl_x)*ROUND(ROUND(xl_v,14-INT(LOG10(xl_v))),0)/xl_f))")


def euroconvert(args, ctx):
    if len(args) < 3:
        return None
    codes, rates, decs = "INDEX(XL_EURO,0,1)", "INDEX(XL_EURO,0,2)", "INDEX(XL_EURO,0,3)"

    def code(a):
        s = lit_str(a)
        if s is not None:
            hit = [r for r in EURO_RATES if r[0] == s.upper()]
            return hit[0] if hit else False
        return None

    src, dst = code(args[0 + 1]), code(args[2])
    if src is False or dst is False:
        return err("#VALUE!")
    pairs, checks = ["xl_nm", f"({args[0]})*1" if lit_num(args[0]) is None else fmt(lit_num(args[0]))], []
    if src is None or dst is None:
        ctx.need("XL_EURO")
    if src is None:
        pairs += ["xl_rs", f"XLOOKUP(({args[1]})&\"\",{codes},{rates},0)"]
        checks.append("xl_rs=0")
        rs = "xl_rs"
    else:
        rs = fmt(src[1])
    if dst is None:
        pairs += ["xl_rt", f"XLOOKUP(({args[2]})&\"\",{codes},{rates},0)",
                  "xl_dp", f"XLOOKUP(({args[2]})&\"\",{codes},{decs},0)"]
        checks.append("xl_rt=0")
        rt, dp = "xl_rt", "xl_dp"
    else:
        rt, dp = fmt(dst[1]), fmt(dst[2])
    full, tri = arg(args, 3), arg(args, 4)
    fl = lit_num(full) if full is not None else 0
    if full is not None and fl is None:
        pairs += ["xl_fp", full]
    tl = trunc(tri) if tri is not None else None
    eur = f"xl_nm/{rs}"
    if tri is not None:
        if isinstance(tl, int):
            if tl < 3:
                return err("#VALUE!")
            tp = str(tl)
        else:
            pairs += ["xl_tp", tl]
            checks.append("xl_tp<3")
            tp = "xl_tp"
        sig = f"IF(xl_eu=0,0,{_round_to('xl_eu', f'{tp}-1-INT(LOG10(ABS(xl_eu)))')})"
        if src is not None and dst is not None:
            eur = eur if (src[1] == 1 or dst[1] == 1) else f"LET(xl_eu,{eur},{sig})"
        else:
            eur = f"LET(xl_eu,{eur},IF(({rs}<>1)*({rt}<>1),{sig},xl_eu))"
    out = f"{eur}*{rt}"
    if full is None or fl == 0:
        res = _round_to(out, dp)
    elif fl is not None:
        res = out
    else:
        res = f"LET(xl_ov,{out},IF(xl_fp,xl_ov,{_round_to('xl_ov', dp)}))"
    body = f"IF(OR({','.join(checks)}),{err('#VALUE!')},{res})" if checks else res
    return f"ARRAYFORMULA(LET({','.join(pairs)},{body}))"


RULES = {
    "ODDFPRICE": NativeRule("LET, LAMBDA, EDATE, EOMONTH, SEQUENCE, SUM", oddfprice,
                            "quasi-coupon dates by EDATE/EOMONTH, the port's day counts as LAMBDAs, quasi-period "
                            "sums over SEQUENCE; short and long first periods share one price expression"),
    "ODDFYIELD": NativeRule("LET, LAMBDA, EDATE, EOMONTH, SEQUENCE, SUM, REDUCE", oddfyield,
                            "ODDFPRICE's y-independent parts once, then the port's Newton (100 steps) and "
                            "bisection (200 steps) as REDUCE"),
    "ODDLPRICE": NativeRule("LET, LAMBDA, EDATE, EOMONTH, SEQUENCE, SUM", oddlprice,
                            "the three quasi-period sums (DC, A, DSC over NL) over SEQUENCE, then the port's price"),
    "ODDLYIELD": NativeRule("LET, LAMBDA, EDATE, EOMONTH, SEQUENCE, SUM", oddlyield,
                            "ODDLPRICE's quasi-period sums and the closed-form yield"),
    "AMORDEGRC": NativeRule("LET, LAMBDA, REDUCE, ROUND, DATE", amordegrc,
                            "the port's schedule as REDUCE over periods; YEARFRAC rules and 15-digit ROUND inlined"),
    "EUROCONVERT": NativeRule("XLOOKUP, ROUND, LOG10", euroconvert,
                              "rates from the hidden XL_EURO block (codes folded when literal); ROUND with the "
                              "15-digit normalisation; elementwise over a range of numbers"),
}
