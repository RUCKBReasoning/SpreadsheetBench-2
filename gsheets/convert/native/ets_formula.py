"""Sheets formulas for the native FORECAST.ETS family (see convert/native/ets.py).

One LET per call, a live port of library/_helpers/ets_engine.js:

  prepare   drop trailing blank pairs, sort, aggregate duplicate timestamps (1-7), step = most
            common gap (12 significant digits, smallest on ties), fill gaps (completion 1
            interpolates, 0 puts zeros), with the engine's input errors
  season    the calibrated length while the data are unchanged; otherwise the requested one,
            or detection (first autocorrelation peak above 0.35); none if n < 3L
  start     dummies seasonal start; trend-only slope with the fixed n = 4..6 weights
  run       one REDUCE over the series that carries every candidate side by side (the 8-value
            alpha ladder of the engine, or the one calibrated constant set), so the ladder costs
            one pass, not eight
  pick      the calibrated constants, or the ladder's best by one-step SSE (ties keep the
            earlier alpha unless better by 1e-12, as the engine)
  result    forecast l + h b + s, CONFINT z sigma sqrt(1 + sum (alpha + beta j)^2) with z
            refined by one Newton step (Sheets' NORM.S.INV is only good to ~1e-9), STAT 1-8
            over the engine's holdout window, SEASONALITY = detection

The calibration (ets_calib.py) is read from the hidden data sheet: a row of XL_ETS per call,
looked up by its id. The row's fingerprint of the prepared series says whether the data are
the ones it was calibrated on; if not (or the row is missing) the formula is the plain port,
equal to the Apps Script library. In cached mode (a call no candidate reproduces, e.g. a
seasonal fit) the row's value is returned while the data and the call's other arguments are
unchanged.
"""

import math

LADDER_ROW = "{0.002,0.1,0.126,0.25,0.5,0.75,0.9,0.998}"
TINY = "2.220446049250313E-16"
TABLE = "XL_ETS"

# XL_ETS row layout (1-based columns), written by ets_calib.row()
C_ID, C_FP, C_TOL, C_SEASON, C_L, C_ALPHA, C_BETA, C_GAMMA, C_MODE, C_CACHED, C_ARG1, C_ARG2 = \
    1, 2, 8, 14, 15, 16, 17, 18, 19, 20, 21, 22
WIDTH = 22
MODE_CACHED = 2


def _cols(start, n):
    return ",".join(str(start + i) for i in range(n))


def prepare(V, X, C, A, body):
    """The prepare block around body (which sees xl_yv, xl_ix, xl_nn, xl_xz, xl_st, xl_sl, xl_b0)."""
    return (
        f"LET(xl_vy,TOCOL({V}),xl_vx,TOCOL({X}),"
        f"IF(ROWS(xl_vy)<>ROWS(xl_vx),NA(),"
        f"LET(xl_ag,TRUNC({A}),xl_cp,TRUNC({C}),"
        f"IF(OR(xl_ag<1,xl_ag>7,AND(xl_cp<>0,xl_cp<>1)),SQRT(-1),"
        f"LET(xl_rw,SEQUENCE(ROWS(xl_vy)),xl_lr,MAX(xl_rw*(((xl_vy<>\"\")+(xl_vx<>\"\"))>0)),"
        f"IF(SUM((xl_rw<=xl_lr)*(xl_vx=\"\"))>0,VALUE(\"x\"),"
        f"IF(SUM((xl_rw<=xl_lr)*(xl_vy<>\"\"))=0,SQRT(-1),"
        f"LET(xl_p,SORT(FILTER(HSTACK(xl_vx,xl_vy),xl_rw<=xl_lr,xl_vy<>\"\")),xl_kx,INDEX(xl_p,0,1),"
        f"xl_ky,INDEX(xl_p,0,2),xl_ux,UNIQUE(xl_kx),xl_mp,ROWS(xl_ux),"
        f"IF(xl_mp<2,SQRT(-1),"
        f"LET(xl_gy,IF(xl_mp=ROWS(xl_kx),xl_ky,MAP(xl_ux,LAMBDA(xl_u,LET(xl_gg,FILTER(xl_ky,xl_kx=xl_u),"
        f"CHOOSE(xl_ag,AVERAGE(xl_gg),ROWS(xl_gg),ROWS(xl_gg),MAX(xl_gg),MEDIAN(xl_gg),MIN(xl_gg),SUM(xl_gg)))))),"
        f"xl_dd,CHOOSEROWS(xl_ux,SEQUENCE(xl_mp-1,1,2))-CHOOSEROWS(xl_ux,SEQUENCE(xl_mp-1)),"
        f"xl_dv,ROUND(xl_dd,11-INT(LOG10(xl_dd))),"
        f"xl_st,IF(MIN(xl_dv)=MAX(xl_dv),MIN(xl_dv),LET(xl_cn,COUNTIF(xl_dv,xl_dv),MIN(FILTER(xl_dv,xl_cn=MAX(xl_cn))))),"
        f"xl_xz,INDEX(xl_ux,1),xl_nn,ROUND((INDEX(xl_ux,xl_mp)-xl_xz)/xl_st)+1,"
        f"xl_yv,IF(xl_nn=xl_mp,xl_gy,LET(xl_iz,ROUND((xl_ux-xl_xz)/xl_st),xl_q,SEQUENCE(xl_nn,1,0),"
        f"xl_hv,XLOOKUP(xl_q,xl_iz,xl_gy,\"~\",0,-1),IF(ISNUMBER(xl_hv),xl_hv,IF(xl_cp=0,0,"
        f"LET(xl_lk,XLOOKUP(xl_q,xl_iz,xl_iz,,-1),xl_rk,XLOOKUP(xl_q,xl_iz,xl_iz,,1),xl_ly,XLOOKUP(xl_lk,xl_iz,xl_gy,,0,-1),"
        f"xl_ly+(XLOOKUP(xl_rk,xl_iz,xl_gy,,0,-1)-xl_ly)*(xl_q-xl_lk)/(xl_rk-xl_lk)))))),"
        f"xl_ix,SEQUENCE(xl_nn,1,0),"
        f"xl_sl,LAMBDA(xl_v,LET(xl_sk,SEQUENCE(ROWS(xl_v),1,0)-(ROWS(xl_v)-1)/2,xl_ss,SUMSQ(xl_sk),"
        f"IF(xl_ss=0,0,SUMPRODUCT(xl_sk,xl_v-AVERAGE(xl_v))/xl_ss))),"
        f"xl_b0,xl_sl(xl_yv),"
        f"{body}))))))))))"
    )


# Detection (etsDetect_): autocorrelation of the series less its least-squares line, lags 2..n/2,
# the first local peak above 0.35, else 0.
DETECT = (
    "LET(xl_d,xl_yv-xl_b0*xl_ix,xl_dm,AVERAGE(xl_d),xl_dn,SUMSQ(xl_d-xl_dm),xl_nl,INT(xl_nn/2),"
    "IF(OR(xl_dn=0,xl_nl<2),0,LET(xl_ks,SEQUENCE(xl_nl-1,1,2),"
    "xl_ac,MAP(xl_ks,LAMBDA(xl_lg,SUMPRODUCT(CHOOSEROWS(xl_d,SEQUENCE(xl_nn-xl_lg,1,xl_lg+1))-xl_dm,"
    "CHOOSEROWS(xl_d,SEQUENCE(xl_nn-xl_lg))-xl_dm)/xl_dn)),"
    "xl_pp,MAP(xl_ks,LAMBDA(xl_kq,LET(xl_av,INDEX(xl_ac,xl_kq-1),"
    "AND(xl_av>IF(xl_kq=2,1,INDEX(xl_ac,MAX(1,xl_kq-2))),IF(xl_kq=xl_nl,TRUE,xl_av>=INDEX(xl_ac,MIN(xl_kq,xl_nl-1))),xl_av>0.35)))),"
    "IFERROR(MIN(FILTER(xl_ks,xl_pp)),0))))"
)


def guard(row_id, season_expr=None):
    """xl_r (the call's XL_ETS row) and xl_ok (the data are the calibrated ones)."""
    if row_id is None:
        return "xl_ok,FALSE,"
    fp = "HSTACK(xl_nn,xl_xz,xl_st,SUM(xl_yv),SUMPRODUCT(xl_ix,xl_yv),SUMSQ(xl_yv))"
    cond = f"AND(ABS({fp}-CHOOSECOLS(xl_r,{_cols(C_FP, 6)}))<=CHOOSECOLS(xl_r,{_cols(C_TOL, 6)}))"
    if season_expr is not None:
        cond = f"AND({cond},IF(\"\"&({season_expr})=\"\",-1,{season_expr})=INDEX(xl_r,1,{C_SEASON}))"
    return (f"xl_r,XLOOKUP({row_id},INDEX({TABLE},0,1),{TABLE}),"
            f"xl_ok,IFERROR({cond},FALSE),")


def live_season(season):
    """The live season length: season is ("omitted"|"literal"|"expr", value or text)."""
    kind, v = season
    if kind == "omitted" or (kind == "literal" and v == 1):
        return f"LET(xl_q2,{DETECT},IF(xl_nn<3*xl_q2,0,xl_q2))"
    if kind == "literal":
        L = math.trunc(v)
        if L < 0:
            return "SQRT(-1)"
        return "0" if L == 0 else f"IF(xl_nn<{3 * L},0,{L})"
    return (f"LET(xl_sq,{v},xl_sr,IF(OR(\"\"&xl_sq=\"\",xl_sq=1),{DETECT},TRUNC(xl_sq)),"
            f"IF(xl_sr<0,SQRT(-1),IF(xl_nn<3*xl_sr,0,xl_sr)))")


def model(season, row_id, stats, out):
    """Season, start, run and pick; out sees xl_fc (the chosen state column: level, trend, SSE,
    [window |e|, e^2, SMAPE terms,] seasonals), xl_ka, xl_kb, xl_kg, xl_sn, xl_ns, xl_nr (rows before
    the seasonals), xl_s0/xl_cnt (window start and size, stats only)."""
    R = 6 if stats else 3
    win = ""
    if stats:
        win = ("xl_w,IF(xl_nn<=10,xl_nn,MIN(LET(xl_w8,3*xl_nn/8,xl_wf,INT(xl_w8),"
               "IF(xl_w8-xl_wf=0.5,xl_wf+MOD(xl_wf,2),ROUND(xl_w8))),MAX(10,ROUND(xl_nn/5)))),"
               "xl_s0,IF(xl_w=xl_nn,0,xl_nn-xl_w),xl_cnt,xl_nn-xl_s0,")
    sn = f"IF(xl_ok,INDEX(xl_r,1,{C_L}),{live_season(season)})" if row_id is not None else live_season(season)
    z = "0*xl_a"
    init = f"VSTACK(xl_lz+{z},xl_bz+{z},{z}," + (f"{z},{z},{z}," if stats else "") + f"xl_si+{z})"
    step_stats = ""
    if stats:
        step_stats = ("CHOOSEROWS(xl_c,4)+xl_iw*ABS(xl_e),CHOOSEROWS(xl_c,5)+xl_iw*xl_e*xl_e,"
                      "CHOOSEROWS(xl_c,6)+xl_iw*IF(ABS(xl_y)+ABS(xl_f),2*ABS(xl_e)/(ABS(xl_y)+ABS(xl_f)),0),")
    step = (
        f"LAMBDA(xl_c,xl_i,LET(xl_j,MOD(xl_i,xl_ns)+1,xl_l,CHOOSEROWS(xl_c,1),xl_t,CHOOSEROWS(xl_c,2),"
        f"xl_y,INDEX(xl_yv,xl_i+1),xl_f,xl_l+xl_t+CHOOSEROWS(xl_c,{R}+xl_j),xl_e,xl_y-xl_f,"
        + ("xl_iw,xl_i>=xl_s0," if stats else "") +
        f"VSTACK(xl_l+xl_t+xl_a*xl_e,xl_t+xl_b*xl_e,CHOOSEROWS(xl_c,3)+xl_e*xl_e,{step_stats}"
        f"CHOOSEROWS(xl_c,SEQUENCE(xl_ns,1,{R + 1}))+(SEQUENCE(xl_ns)=xl_j)*xl_g*xl_e)))"
    )
    if row_id is not None:
        consts = (f"xl_a,IF(xl_ok,INDEX(xl_r,1,{C_ALPHA}),{LADDER_ROW}),"
                  f"xl_b,IF(xl_ok,INDEX(xl_r,1,{C_BETA}),0.001),"
                  f"xl_g,IF(xl_sn,IF(xl_ok,INDEX(xl_r,1,{C_GAMMA}),0.1),0),")
        pick = ("xl_pk,IF(xl_ok,1,INDEX(REDUCE({1,9E+307},SEQUENCE(8),LAMBDA(xl_bc,xl_bm,"
                "IF(INDEX(xl_qs,1,xl_bm)<INDEX(xl_bc,1,2)-1E-12,HSTACK(xl_bm,INDEX(xl_qs,1,xl_bm)),xl_bc))),1,1)),")
    else:
        consts = f"xl_a,{LADDER_ROW},xl_b,0.001,xl_g,IF(xl_sn,0.1,0),"
        pick = ("xl_pk,INDEX(REDUCE({1,9E+307},SEQUENCE(8),LAMBDA(xl_bc,xl_bm,"
                "IF(INDEX(xl_qs,1,xl_bm)<INDEX(xl_bc,1,2)-1E-12,HSTACK(xl_bm,INDEX(xl_qs,1,xl_bm)),xl_bc))),1,1),")
    return (
        f"LET(xl_sn,{sn},xl_ns,MAX(xl_sn,1),"
        f"xl_md,MOD(xl_ix,xl_ns),xl_rs,xl_yv-xl_b0*xl_ix,"
        f"xl_sp,MAP(SEQUENCE(xl_ns,1,0),LAMBDA(xl_kc,AVERAGE(FILTER(xl_rs,xl_md=xl_kc)))),xl_si,xl_sp-AVERAGE(xl_sp),"
        f"xl_bz,IF(xl_sn,xl_sl(xl_yv-CHOOSEROWS(xl_si,xl_md+1)),IF(xl_nn=4,SUMPRODUCT(xl_yv,{{-8;-3;2;9}})/28,"
        f"IF(xl_nn=5,SUMPRODUCT(xl_yv,{{-26;-13;-5;13;31}})/140,"
        f"IF(xl_nn=6,SUMPRODUCT(xl_yv,{{-90;-124;-53;18;89;160}})/980,xl_b0)))),"
        f"xl_lz,INDEX(xl_yv,1)-xl_bz-INDEX(xl_si,1),"
        f"{consts}{win}"
        f"xl_fr,REDUCE({init},xl_ix,{step}),"
        f"xl_qs,CHOOSEROWS(xl_fr,3),{pick}"
        f"xl_fc,CHOOSECOLS(xl_fr,xl_pk),xl_ka,INDEX(xl_a,1,xl_pk),xl_kb,xl_b,xl_kg,IF(xl_sn,xl_g,{TINY}),xl_nr,{R},"
        f"{out})"
    )


def cached(row_id, checks, live, shape=None):
    """Excel's value while the data and the call's other arguments are those of the conversion.
    shape (rows, columns): a range target, whose targets and results follow the fixed columns."""
    if row_id is None:
        return live
    conds = [f"INDEX(xl_r,1,{C_MODE})={MODE_CACHED}"]
    value = f"INDEX(xl_r,1,{C_CACHED})"
    if shape:
        k = shape[0] * shape[1]
        ts = f"TOCOL(CHOOSECOLS(xl_r,{_cols(WIDTH + 1, k)}))"
        conds.append(f"AND(ABS(TOCOL({checks[0][1]})-{ts})<=1E-9*(1+ABS({ts})))")
        checks = checks[1:]
        value = f"WRAPROWS(CHOOSECOLS(xl_r,{_cols(WIDTH + 1 + k, k)}),{shape[1]})"
    for col, expr in checks:
        conds.append(f"ABS(({expr})-INDEX(xl_r,1,{col}))<=1E-9*(1+ABS(INDEX(xl_r,1,{col})))")
    return f"IF(IFERROR(AND(xl_ok,{','.join(conds)}),FALSE),{value},{live})"


FORECAST_OUT = ("MAP({T},LAMBDA(xl_tt,LET(xl_h,(xl_tt-xl_xz)/xl_st-(xl_nn-1),"
                "INDEX(xl_fc,1)+xl_h*INDEX(xl_fc,2)+IF(xl_sn,INDEX(xl_fc,xl_nr+1+MOD(xl_nn-1+INT(xl_h+0.5),xl_ns)),0))))")


def forecast(T, V, X, season, C, A, row_id, shape=None):
    body = guard(row_id, season[1] if season[0] == "expr" else None)
    out = cached(row_id, [(C_ARG1, T)], FORECAST_OUT.format(T=T), shape)
    return "ARRAYFORMULA(" + prepare(V, X, C, A, body + model(season, row_id, False, out)) + ")"


def confint(T, V, X, level, season, C, A, row_id, shape=None):
    body = guard(row_id, season[1] if season[0] == "expr" else None)
    live = ("MAP({T},LAMBDA(xl_tt,LET(xl_hm,MAX(1,INT((xl_tt-xl_xz)/xl_st-(xl_nn-1)+0.5))-1,"
            "xl_z*SQRT(INDEX(xl_fc,3)/xl_nn)*SQRT(1+xl_hm*xl_ka^2+xl_ka*xl_kb*xl_hm*(xl_hm+1)+xl_kb^2*xl_hm*(xl_hm+1)*(2*xl_hm+1)/6))))").format(T=T)
    out = cached(row_id, [(C_ARG1, T), (C_ARG2, "xl_lv")], live, shape)
    inner = prepare(V, X, C, A, body + model(season, row_id, False, out))
    return ("ARRAYFORMULA(LET(xl_lv," + level + ",IF(NOT(AND(xl_lv>0,xl_lv<1)),SQRT(-1),"
            "LET(xl_p0,(1+xl_lv)/2,xl_z0,NORM.S.INV(xl_p0),"
            "xl_z,xl_z0-(NORM.S.DIST(xl_z0,TRUE)-xl_p0)/NORM.S.DIST(xl_z0,FALSE)," + inner + "))))")


STATS = {
    1: "xl_ka", 2: "xl_kb", 3: "xl_kg", 8: "xl_st",
    4: ("LET(xl_hi,IF(xl_s0,xl_s0,xl_nn),xl_nv,IF(xl_hi<2,0,SUMPRODUCT(ABS(CHOOSEROWS(xl_yv,SEQUENCE(xl_hi-1,1,2))"
        "-CHOOSEROWS(xl_yv,SEQUENCE(xl_hi-1))))/(xl_hi-1)),IF(xl_nv,INDEX(xl_fc,4)/xl_cnt/xl_nv,0))"),
    5: "INDEX(xl_fc,6)/xl_cnt", 6: "INDEX(xl_fc,4)/xl_cnt", 7: "SQRT(INDEX(xl_fc,5)/xl_cnt)",
}


def stat(V, X, k, season, C, A, row_id):
    """k: an int 1..8 (literal) or an expression text."""
    if k == 8:  # the step: prepare only
        return "ARRAYFORMULA(" + prepare(V, X, C, A, "xl_st") + ")"
    body = guard(row_id, season[1] if season[0] == "expr" else None)
    if isinstance(k, int):
        live, checks, pre = STATS[k], [], None
    else:
        live = "CHOOSE(xl_kk," + ",".join(STATS[i] for i in range(1, 9)) + ")"
        checks, pre = [(C_ARG1, "xl_kk")], k
    out = cached(row_id, checks, live)
    inner = prepare(V, X, C, A, body + model(season, row_id, True, out))
    if pre is None:
        return "ARRAYFORMULA(" + inner + ")"
    return f"ARRAYFORMULA(LET(xl_kk,TRUNC({pre}),IF(OR(xl_kk<1,xl_kk>8),SQRT(-1),{inner})))"


def seasonality(V, X, C, A, row_id):
    if row_id is None:
        return "ARRAYFORMULA(" + prepare(V, X, C, A, DETECT) + ")"
    body = guard(row_id) + f"IF(xl_ok,INDEX(xl_r,1,{C_CACHED}),{DETECT})"
    return "ARRAYFORMULA(" + prepare(V, X, C, A, "LET(" + body + ")") + ")"
