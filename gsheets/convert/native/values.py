"""Native rules: NUMBERVALUE, VALUETOTEXT, ARRAYTOTEXT (see convert/native/__init__.py).

Behaviour matched: library/functions/{NUMBERVALUE,VALUETOTEXT,ARRAYTOTEXT}.js and
library/_helpers/format.js (numberText_, valueText_), which follow Excel; library/tests/expected.json
holds Excel's values.

Literal arguments are folded at convert time with Python ports of the library code (number_text,
numbervalue_py). Computed ones become one MAP per call: the value's 15 significant digits
(the library's toPrecision(15)) read from TEXT(|v|,"0.00000000000000E+00"), and
NUMBERVALUE's number from digit strings, so neither depends on the spreadsheet's locale.
"""

import math
import re
from decimal import ROUND_HALF_UP, Decimal

from . import NativeRule
from .util import ERROR_LITERAL_RE, arg, err, lit_num, lit_str, q

# ---------------------------------------------------------------- value → text (format.js)


def number_text(n):
    """format.js numberText_: 15 significant digits, in full up to 20 characters (sign aside), else 1E+20 style."""
    if n == 0:
        return "0"
    d = Decimal(abs(n))
    e = d.adjusted()
    m = d.scaleb(-e).quantize(Decimal("1.00000000000000"), ROUND_HALF_UP)  # JS toPrecision: ties away from zero
    if m >= 10:
        m, e = m / 10, e + 1
    digits = str(m).replace(".", "").rstrip("0") or "0"
    if e < 0:
        fixed = "0." + "0" * (-e - 1) + digits
    elif len(digits) <= e + 1:
        fixed = digits + "0" * (e + 1 - len(digits))
    else:
        fixed = digits[:e + 1] + "." + digits[e + 1:]
    sign = "-" if n < 0 else ""
    if len(fixed) <= 20:
        return sign + fixed
    mant = digits[0] + "." + digits[1:] if len(digits) > 1 else digits
    return f"{sign}{mant}E{'-' if e < 0 else '+'}{abs(e):02d}"


def literal_value(s):
    """('bool'|'num'|'str'|'err', value) for a literal argument, else None."""
    if s is None:
        return None
    t = s.strip()
    if t.upper() in ("TRUE", "FALSE"):
        return "bool", t.upper() == "TRUE"
    if ERROR_LITERAL_RE.fullmatch(t):
        return "err", t.upper()
    x = lit_str(t)
    if x is not None:
        return "str", x
    n = lit_num(t)
    if n is not None:
        return "num", n
    return None


def value_text(kind, v, strict):
    """format.js valueText_ for a literal."""
    if kind == "err":
        return v
    if kind == "bool":
        return "TRUE" if v else "FALSE"
    if kind == "num":
        return number_text(v)
    return '"' + v.replace('"', '""') + '"' if strict else v


ERROR_TEXTS = '"#NULL!","#DIV/0!","#VALUE!","#REF!","#NAME?","#NUM!","#N/A","#ERROR!"'  # by ERROR.TYPE


def _number_text_formula(x):
    """number_text in Sheets for a number x (a LAMBDA/LET name)."""
    # TEXT's scientific format rounds to 15 significant digits as toPrecision(15) does (checked
    # live); ROUND/INT can't stand in, they drift by one at 10^14 in Sheets. Only the digits and
    # the exponent are read, so the locale's decimal separator doesn't matter.
    return (f'IF({x}=0,"0",LET(xl_e,TEXT(ABS({x}),"0.00000000000000E+00"),'
            f'xl_d,REGEXREPLACE(LEFT(xl_e,1)&MID(xl_e,3,14),"0+$",""),'
            f'xl_x,VALUE(SUBSTITUTE(MID(xl_e,18,9),"+","")),xl_n,LEN(xl_d),'
            f'xl_y,IF(xl_x<0,"0."&REPT("0",-xl_x-1)&xl_d,IF(xl_n<=xl_x+1,xl_d&REPT("0",xl_x+1-xl_n),'
            f'LEFT(xl_d,xl_x+1)&"."&MID(xl_d,xl_x+2,15))),'
            f'IF({x}<0,"-","")&IF(LEN(xl_y)<=20,xl_y,LEFT(xl_d,1)&IF(xl_n>1,"."&MID(xl_d,2,14),"")'
            f'&"E"&IF(xl_x<0,"-","+")&TEXT(ABS(xl_x),"00"))))')


def value_text_formula(x, strict):
    """valueText_ in Sheets for one value x; strict is True/False or a formula condition."""
    if strict is True:
        text = f'""""&SUBSTITUTE({x},"""","""""")&""""'
    elif strict is False:
        text = f'{x}&""'
    else:
        text = f'IF({strict},""""&SUBSTITUTE({x},"""","""""")&"""",{x}&"")'
    return (f"IF(ISERROR({x}),CHOOSE(ERROR.TYPE({x}),{ERROR_TEXTS}),IF(ISLOGICAL({x}),IF({x},\"TRUE\",\"FALSE\"),"
            f"IF(ISNUMBER({x}),{_number_text_formula(x)},IF(ISBLANK({x}),\"\",{text}))))")


def _format(args, i):
    """The format argument: 0/1 (literal), its text (computed), or None for a bad literal."""
    f = arg(args, i)
    if f is None:
        return 0
    n = lit_num(f)
    if n is None:
        return f
    n = math.trunc(n)
    return n if n in (0, 1) else None


def _with_format(fmt, body):
    """body(strict) for a literal format; a runtime check and condition for a computed one."""
    if isinstance(fmt, int):
        return body(fmt == 1)
    return f"LET(xl_f,TRUNC({fmt}),IF(AND(xl_f<>0,xl_f<>1),{err('#VALUE!')},{body('xl_f=1')}))"


def valuetotext(args, ctx):
    v = arg(args, 0)
    if v is None or len(args) > 2:
        return None
    fmt = _format(args, 1)
    if fmt is None:
        return err("#VALUE!")
    lit = literal_value(v)
    if lit is not None and isinstance(fmt, int):
        return q(value_text(*lit, fmt == 1))
    return _with_format(fmt, lambda strict: f"MAP({v},LAMBDA(xl_v,{value_text_formula('xl_v', strict)}))")


def arraytotext(args, ctx):
    a = arg(args, 0)
    if a is None or len(args) > 2:
        return None
    fmt = _format(args, 1)
    if fmt is None:
        return err("#VALUE!")
    lit = literal_value(a)
    if lit is not None and isinstance(fmt, int):
        t = value_text(*lit, fmt == 1)
        return q("{" + t + "}" if fmt == 1 else t)

    def body(strict):
        texts = f"MAP({a},LAMBDA(xl_v,{value_text_formula('xl_v', strict)}))"
        concise = 'TEXTJOIN(", ",FALSE,xl_t)'
        full = '"{"&TEXTJOIN(";",FALSE,BYROW(xl_t,LAMBDA(xl_w,TEXTJOIN(",",FALSE,xl_w))))&"}"'
        pick = full if strict is True else concise if strict is False else f"IF({strict},{full},{concise})"
        return f"LET(xl_t,{texts},{pick})"
    return _with_format(fmt, body)


# ---------------------------------------------------------------- NUMBERVALUE

JS_SPACE = "\t\n\v\f\r    -     　﻿"  # JS \s
JS_SPACE_RE = re.compile(f"[{JS_SPACE}]+")
NUMBER_RE = re.compile(r"^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$", re.I)
# The same class in RE2 (Sheets has no \p{Z} inside a class).
SHEETS_SPACE = r"[\t-\r \x{A0}\x{1680}\x{2000}-\x{200A}\x{2028}\x{2029}\x{202F}\x{205F}\x{3000}\x{FEFF}]+"


def numbervalue_py(t, dec=".", grp=","):
    """NUMBERVALUE.js for one literal value: a float, or an error code."""
    if isinstance(t, bool):
        t = "TRUE" if t else "FALSE"
    elif isinstance(t, (int, float)):
        return float(t)
    s = JS_SPACE_RE.sub("", t)
    if s == "":
        return 0.0
    pct = len(s) - len(s.rstrip("%"))
    s = s.rstrip("%")
    d = s.find(dec)
    if d >= 0 and (s.find(dec, d + 1) >= 0 or s.find(grp, d) >= 0):
        return "#VALUE!"
    s = s.replace(grp, "")
    if d >= 0:
        s = s.replace(dec, ".", 1)
    if not NUMBER_RE.match(s):
        return "#VALUE!"
    return float(s) / 100 ** pct


def number_literal(x):
    if x == int(x) and abs(x) < 1e15:
        s = str(int(x))
    else:
        s = repr(x).upper().replace("E+0", "E+").replace("E-0", "E-")
    return f"({s})" if x < 0 else s


def _sep(s, default):
    """A separator argument → (literal first character or None, formula expression)."""
    if s is None:
        return default, q(default)
    lit = literal_value(s)
    if lit is not None and lit[0] == "str":
        c = lit[1][:1] or default  # "" is omitted (omitted_)
        return c, q(c)
    if lit is not None and lit[0] == "num":
        c = number_text(lit[1])[:1]  # text_ of a number
        return c, q(c)
    first = f"LEFT({s}&\"\",1)"
    return None, f'IF({first}="",{q(default)},{first})'


def numbervalue(args, ctx):
    t = arg(args, 0)
    if t is None or len(args) > 3:
        return None
    dc, de = _sep(arg(args, 1), ".")
    gc, ge = _sep(arg(args, 2), ",")
    if dc is not None and gc is not None:
        if dc == gc:
            return err("#VALUE!")
        lit = literal_value(t)
        if lit is not None and lit[0] != "err":
            r = numbervalue_py(lit[1], dc, gc)
            return err(r) if isinstance(r, str) else number_literal(r)
        d, g = de, ge
        pre = ""
    else:
        d, g = "xl_dp", "xl_gp"
        pre = f"xl_dp,{de},xl_gp,{ge},"
    one = (f'IF(ISNUMBER(xl_x),xl_x,LET(xl_s,REGEXREPLACE(xl_x&"","{SHEETS_SPACE}",""),'
           f'xl_t,REGEXREPLACE(xl_s,"%+$",""),xl_i,IFERROR(FIND({d},xl_t),0),'
           f'xl_u,SUBSTITUTE(SUBSTITUTE(xl_t,{g},""),{d},"."),'
           f'IF(xl_s="",0,IF(OR(AND(xl_i>0,OR(ISNUMBER(FIND({d},xl_t,xl_i+1)),ISNUMBER(FIND({g},xl_t,xl_i)))),'
           f'NOT(REGEXMATCH(xl_u,"^[+-]?(\\d+\\.?\\d*|\\.\\d+)([eE][+-]?\\d+)?$"))),{err("#VALUE!")},'
           f'LET(xl_g,REGEXEXTRACT(xl_u,"^([+-]?)(\\d*)\\.?(\\d*)(?:[eE]([+-]?\\d+))?$"),xl_f,INDEX(xl_g,1,3),'
           f'xl_q,IFERROR(VALUE(SUBSTITUTE(INDEX(xl_g,1,4),"+","")),0)-LEN(xl_f),'
           f'xl_n,VALUE("0"&INDEX(xl_g,1,2)&xl_f),'
           f'IF(INDEX(xl_g,1,1)="-",-1,1)*IF(xl_q<0,xl_n/10^(-xl_q),xl_n*10^xl_q)/100^(LEN(xl_s)-LEN(xl_t)))))))')
    body = f"MAP({t},LAMBDA(xl_x,{one}))"
    if pre:
        return f"LET({pre}IF(EXACT(xl_dp,xl_gp),{err('#VALUE!')},{body}))"
    return body


RULES = {
    "NUMBERVALUE": NativeRule("MAP, REGEXREPLACE, REGEXMATCH, REGEXEXTRACT, FIND, SUBSTITUTE, VALUE", numbervalue,
                              "NUMBERVALUE(t,d,g) → folded for literals; else MAP: strip JS whitespace and trailing %, "
                              "check separator order and the library's number pattern, build the number from digit "
                              "strings (locale-free)"),
    "VALUETOTEXT": NativeRule("MAP, TEXT, REGEXREPLACE, ERROR.TYPE, SUBSTITUTE", valuetotext,
                              "VALUETOTEXT(v,f) → folded for literals; else MAP of the library's value text: "
                              "15 digits from TEXT(v,\"0.00000000000000E+00\"), full form up to 20 characters"),
    "ARRAYTOTEXT": NativeRule("MAP, TEXTJOIN, BYROW", arraytotext,
                              "ARRAYTOTEXT(a,f) → TEXTJOIN of VALUETOTEXT's per-value text: \", \" (concise) or "
                              "{..,..;..} (strict, BYROW)"),
}
