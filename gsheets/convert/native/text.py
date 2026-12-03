"""Native rules: text (see convert/native/__init__.py).

TEXTBEFORE, TEXTAFTER, TEXTSPLIT, DBCS, JIS, BAHTTEXT and PHONETIC, matching the library
(library/functions/TEXTBEFORE.js, TEXTAFTER.js, TEXTSPLIT.js, DBCS.js, JIS.js, XL_BAHTTEXT.js,
PHONETIC.js and library/_helpers/text.js, widen.js); library/tests/expected.json holds Excel's values.

- TEXTBEFORE/TEXTAFTER find the n-th delimiter step by step as nthDelim_ does: one RE2 search per
  step (earliest match, longest delimiter on a tie: the alternation is sorted longest first;
  backwards: the latest match ending before the previous one), positions kept as start*1e5+length.
- TEXTSPLIT turns row and column delimiters into private-use marker characters with REGEXREPLACE
  (leftmost, longest first, like splitMulti_), splits on them with SPLIT over a "~"-prefixed copy
  (so "001" stays text) and pads ragged rows with pad_with or #N/A.
- DBCS/JIS apply the XL_KANA table (text_kana.py) with SUBSTITUTE, pairs with ﾞ/ﾟ first.
- BAHTTEXT spells the amount digit by digit with Excel's Thai words (เอ็ด for a final 1).
- PHONETIC looks its cell's text up in XL_PHONETIC, the workbook's furigana (text_phonetic.py).
"""

import re

from . import NativeRule
from .data import block
from .text_kana import kana_rows
from .text_phonetic import readings
from .util import arg, err, lit_num, lit_str, q

B = 100000  # a match is start*B+length: cells hold at most 50,000 characters
MAXLEN = 50000
COL_MARK, ROW_MARK = 0xE000, 0xE001  # private-use characters standing for the delimiters
RE_SPECIAL = set("\\.+*?()|[]{}^$")
TEXT_PREFIX = "'"  # data blocks are written USER_ENTERED: a leading ' keeps "=", "1", "+" as text


# --- argument helpers -------------------------------------------------------------------------

TOKEN_RE = re.compile(r'\s*("(?:[^"]|"")*"|[^,;{}"]+)\s*([,;}])')


def lit_list(s):
    """The texts of a literal delimiter argument ("x" or {"a","b";...}), or None for an expression."""
    if s is None:
        return None
    t = s.strip()
    one = lit_str(t)
    if one is not None:
        return [one]
    if not (t.startswith("{") and t.endswith("}")):
        return None
    out, pos = [], 1
    while pos < len(t):
        m = TOKEN_RE.match(t, pos)
        if not m:
            return None
        tok = m.group(1).strip()
        v = lit_str(tok)
        if v is None:
            n = lit_num(tok)
            if n is None or tok.upper() in ("TRUE", "FALSE"):
                v = tok.upper() if tok.upper() in ("TRUE", "FALSE") else None
            else:
                v = str(int(n)) if n == int(n) else repr(n)
            if v is None:
                return None
        out.append(v)
        pos = m.end()
        if m.group(2) == "}":
            break
    return out if pos == len(t) else None


def re_escape(s):
    return "".join("\\" + c if c in RE_SPECIAL else c for c in s)


def alt_literal(ds, lower=False):
    """RE2 alternation of the non-empty delimiters, longest first ('' when there are none)."""
    ds = [d.lower() if lower else d for d in ds if d != ""]
    ds = sorted(dict.fromkeys(ds), key=len, reverse=True)
    return "|".join(re_escape(d) for d in ds)


def alt_runtime(d, lower):
    """The same alternation built in the Sheet from a computed delimiter (cell, range, array)."""
    x = "LOWER(xl_x)" if lower is True else "IF(xl_ci,LOWER(xl_x),xl_x)" if lower else "xl_x"
    return (f'LET(xl_d,ARRAYFORMULA(TOCOL(({d})&"")),TEXTJOIN("|",TRUE,MAP(SORT(xl_d,LEN(xl_d),FALSE),'
            f'LAMBDA(xl_x,IF(xl_x="","","\\Q"&SUBSTITUTE({x},"\\E","\\E\\\\E\\Q")&"\\E")))))')


def lit_bool(s):
    """True/False for a literal logical-ish argument (TRUE, 0, 2.5, "TRUE"), None for an expression."""
    n = lit_num(s)
    if n is not None:
        return n != 0
    v = lit_str(s) if s is not None else None
    if v is not None and v.upper() in ("TRUE", "FALSE"):
        return v.upper() == "TRUE"
    return None


def lit_trunc(s):
    n = lit_num(s)
    return None if n is None else int(n)  # int() truncates toward zero, as Math.trunc


def lifted(text, body):
    """body(xl_v) for a literal text, else MAP over the argument (a range gives one result per cell)."""
    if lit_str(text) is not None or lit_num(text) is not None:
        return body(text)
    return f"MAP({text},LAMBDA(xl_v,{body('xl_v')}))"


# --- TEXTBEFORE / TEXTAFTER -------------------------------------------------------------------

def _found(last, me, fallback):
    """A step's not-found value: `fallback` when match_end applies (the last step only), else -1."""
    if me is False:
        return "-1"
    cond = last if me is True else ("xl_me" if last == "TRUE" else f"AND(xl_me,{last})")
    return fallback if cond == "TRUE" else f"IF({cond},{fallback},-1)"


def _fwd(acc, last, me, pat):
    """nthDelim_ forward step: the earliest match after hit `acc` ("0": from the start)."""
    found = _found(last, me, f"LEN(xl_s)*{B}")
    if acc == "0":
        return (f"IF(REGEXMATCH(xl_s,{pat}),LET(xl_m,REGEXEXTRACT(xl_s,{pat}),"
                f"LEN(INDEX(xl_m,1,1))*{B}+LEN(INDEX(xl_m,1,2))),{found})")
    return (f"LET(xl_f,INT({acc}/{B})+MOD({acc},{B}),xl_r,MID(xl_s,xl_f+1,{MAXLEN}),"
            f"IF(REGEXMATCH(xl_r,{pat}),LET(xl_m,REGEXEXTRACT(xl_r,{pat}),"
            f"(xl_f+LEN(INDEX(xl_m,1,1)))*{B}+LEN(INDEX(xl_m,1,2))),{found}))")


def _bwd(acc, last, me, pat):
    """nthDelim_ backward step: the latest match ending at or before the start of hit `acc`."""
    left = "xl_s" if acc == "END" else f"LEFT(xl_s,INT({acc}/{B}))"
    return (f"LET(xl_l,{left},IF(REGEXMATCH(xl_l,{pat}),LET(xl_m,REGEXEXTRACT(xl_l,{pat}),"
            f"LEN(INDEX(xl_m,1,1))*{B}+LEN(INDEX(xl_m,1,2))),{_found(last, me, '0')}))")


def _hit(n, me, pf, pb):
    """Encoded n-th match (start*B+length), or -1; n is a literal int or the name xl_n."""
    if isinstance(n, int):
        if n == 1:
            return _fwd("0", "TRUE", me, pf)
        if n == -1:
            return _bwd("END", "TRUE", me, pb)
        if n > 0:
            return (f"REDUCE(0,SEQUENCE({n}),LAMBDA(xl_c,xl_k,IF(xl_c<0,xl_c,"
                    f"{_fwd('xl_c', f'xl_k={n}', me, pf)})))")
        return (f"REDUCE(LEN(xl_s)*{B},SEQUENCE({-n}),LAMBDA(xl_c,xl_k,IF(xl_c<0,xl_c,"
                f"{_bwd('xl_c', f'xl_k={-n}', me, pb)})))")
    fwd = f"REDUCE(0,SEQUENCE(xl_n),LAMBDA(xl_c,xl_k,IF(xl_c<0,xl_c,{_fwd('xl_c', 'xl_k=xl_n', me, pf)})))"
    bwd = (f"REDUCE(LEN(xl_s)*{B},SEQUENCE(-xl_n),LAMBDA(xl_c,xl_k,IF(xl_c<0,xl_c,"
           f"{_bwd('xl_c', 'xl_k=-xl_n', me, pb)})))")
    return f"IF(xl_n>0,{fwd},{bwd})"


def text_around(args, before):
    if len(args) < 2 or len(args) > 6:
        return None
    text = arg(args, 0, '""')
    n_arg, mm_arg, me_arg = arg(args, 2, "1"), arg(args, 3, "0"), arg(args, 4, "0")
    nf = arg(args, 5) or err("#N/A")
    n = lit_trunc(n_arg)
    if n == 0:
        return lifted(text, lambda v: f'IF(ISERROR({v}),{v},{err("#VALUE!")})')
    mm = lit_trunc(mm_arg)
    ci = (mm == 1) if mm is not None else "xl_ci"
    me = lit_bool(me_arg)
    me = me if me is not None else "xl_me"
    pre = []  # LET bindings shared by every text
    if n is None:
        pre += ["xl_n", f"TRUNC({n_arg})"]
    if ci == "xl_ci":
        pre += ["xl_ci", f"TRUNC({mm_arg})=1"]
    if me == "xl_me":  # IF, not <>0: in Sheets FALSE<>0 is TRUE
        pre += ["xl_me", f"IF({me_arg},TRUE,FALSE)"]
    ds = lit_list(arg(args, 1, '""'))
    if ds is not None:
        if ci is True or ci is False:
            alt = alt_literal(ds, ci)
            alt_e = q(alt) if alt else None
        else:
            a0, a1 = alt_literal(ds), alt_literal(ds, True)
            alt = a0 or a1
            alt_e = f"IF(xl_ci,{q(a1)},{q(a0)})" if alt else None
        if not alt:
            alt_e = None
    else:
        pre += ["xl_a", alt_runtime(arg(args, 1), ci)]
        alt_e = "xl_a"
    if alt_e is None:  # no non-empty delimiter: it matches at the start (end when n < 0)
        hit = "0" if (isinstance(n, int) and n > 0) else f"LEN(xl_s)*{B}" if isinstance(n, int) else \
            f"IF(xl_n>0,0,LEN(xl_s)*{B})"
    else:
        if alt_e.startswith('"'):
            pf, pb = q("^(?s)(.*?)(" + alt + ")"), q("^(?s)(.*)(" + alt + ")")
        else:
            pf, pb = f'"^(?s)(.*?)("&{alt_e}&")"', f'"^(?s)(.*)("&{alt_e}&")"'
            pre += ["xl_pf", pf, "xl_pb", pb]
            pf, pb = "xl_pf", "xl_pb"
        hit = _hit(n if n is not None else "xl_n", me, pf, pb)
        if alt_e == "xl_a":
            empty = "0" if (isinstance(n, int) and n > 0) else f"LEN(xl_s)*{B}" if isinstance(n, int) else \
                f"IF(xl_n>0,0,LEN(xl_s)*{B})"
            hit = f'IF(xl_a="",{empty},{hit})'
    s = "LOWER(xl_t)" if ci is True else "IF(xl_ci,LOWER(xl_t),xl_t)" if ci == "xl_ci" else "xl_t"
    out = f"LEFT(xl_t,INT(xl_h/{B}))" if before else f"MID(xl_t,INT(xl_h/{B})+MOD(xl_h,{B})+1,{MAXLEN})"
    result = f"IF(xl_h<0,{nf},{out})"
    if n is None:
        check = "OR(xl_n=0,ABS(xl_n)>MAX(LEN(xl_t),1))"
    elif abs(n) > 1:
        check = f"{abs(n)}>MAX(LEN(xl_t),1)"
    else:
        check = None

    def body(v):
        core = f"LET(xl_h,{hit},{result})"
        if check:
            core = f"IF({check},{err('#VALUE!')},{core})"
        return f'LET(xl_t,{v}&"",xl_s,{s},{core})'

    core = lifted(text, body)
    return f"LET({','.join(pre)},{core})" if pre else core


def textbefore(args, ctx):
    return text_around(args, True)


def textafter(args, ctx):
    return text_around(args, False)


# --- TEXTSPLIT --------------------------------------------------------------------------------

def _delims(a):
    """(RE2 alternation expression or None, is literal) for a TEXTSPLIT delimiter argument."""
    if a is None:
        return None, True
    ds = lit_list(a)
    if ds is not None:
        alt = alt_literal(ds)
        return (q(alt) if alt else None), True
    return alt_runtime(a, False), False


def textsplit(args, ctx):
    if len(args) < 2 or len(args) > 6:
        return None
    text = arg(args, 0, '""')
    ie, mm = arg(args, 3, "FALSE"), arg(args, 4, "0")
    pad = arg(args, 5) or err("#N/A")
    ie_l, mm_l = lit_bool(ie), lit_trunc(mm)
    pre = []
    if mm_l is None:
        pre += ["xl_fl", f'IF(TRUNC({mm})=1,"(?i)","")']
        fl = 'xl_fl&'
    else:
        fl = '"(?i)"&' if mm_l == 1 else ""
    ca, ca_lit = _delims(arg(args, 1))
    ra, ra_lit = _delims(arg(args, 2))
    if ca is None and ra is None:
        return err("#VALUE!")
    if not ca_lit:
        pre += ["xl_ca", ca]
        ca = "xl_ca"
    if not ra_lit:
        pre += ["xl_ra", ra]
        ra = "xl_ra"
    cm, rm = f"UNICHAR({COL_MARK})", f"UNICHAR({ROW_MARK})"
    t = "xl_t"
    steps = [f'xl_t,{text if lit_str(text) is not None else f"INDEX({text},1,1)"}&""']

    def replace(src, alt, mark, lit):
        if lit and mm_l is not None:
            pat = q(("(?i)" if mm_l == 1 else "") + "(?:" + lit_str(alt) + ")")
        else:
            pat = f'{fl}"(?:"&{alt}&")"'
        r = f"REGEXREPLACE({src},{pat},{mark})"
        return r if lit else f'IF({alt}="",{src},{r})'

    if ra is not None:
        steps.append(f"xl_u,{replace(t, ra, rm, ra_lit)}")
        t = "xl_u"
    if ca is not None:
        steps.append(f"xl_w,{replace(t, ca, cm, ca_lit)}")
        t = "xl_w"
    if ie_l is not False:  # drop empty pieces: collapse runs of column marks, strip them at row ends
        c, r = "\\x{%X}" % COL_MARK, "\\x{%X}" % ROW_MARK
        squeezed = (f'REGEXREPLACE(REGEXREPLACE({t},"{c}+",{cm}),'
                    f'"(^|{r}){c}|{c}($|{r})","$1$2")')
        if ie_l is None:
            pre += ["xl_ie", f"IF({ie},TRUE,FALSE)"]
            squeezed = f"IF(xl_ie,{squeezed},{t})"
        steps.append(f"xl_z,{squeezed}")
        t = "xl_z"
    if ra is not None:
        rows = f'ARRAYFORMULA(MID(TOCOL(SPLIT("~"&SUBSTITUTE({t},{rm},{rm}&"~"),{rm},FALSE,FALSE)),2,{MAXLEN}))'
        if ie_l is not False:
            keep = 'xl_yy<>""' if ie_l else 'NOT(xl_ie)+(xl_yy<>"")'
            rows = f"LET(xl_yy,{rows},FILTER(xl_yy,{keep}))"
        steps.append(f"xl_y,{rows}")
        t = "xl_y"
    elif ie_l is not False:
        keep = f'{t}=""' if ie_l else f'AND(xl_ie,{t}="")'
        steps.append(f"xl_y,IF({keep},{err('#N/A')},{t})")
        t = "xl_y"
    grid = f'ARRAYFORMULA(SPLIT("~"&SUBSTITUTE({t},{cm},{cm}&"~"),{cm},FALSE,FALSE))'
    steps.append(f"xl_g,{grid}")
    body = f'ARRAYFORMULA(IF(xl_g="",{pad},MID(xl_g,2,{MAXLEN})))'
    out = f"LET({','.join(steps)},{body})"
    if not (ca_lit and ra_lit):  # a computed delimiter may be empty: both empty is #VALUE!
        none = [f'{a}=""' for a, lit in ((ca, ca_lit), (ra, ra_lit)) if a is not None and not lit]
        if len(none) == sum(a is not None for a in (ca, ra)):
            out = f"IF(AND({','.join(none)}),{err('#VALUE!')},{out})"
    return f"LET({','.join(pre)},{out})" if pre else out


# --- DBCS / JIS -------------------------------------------------------------------------------

@block("XL_KANA")
def kana_block(ctx):
    return [[TEXT_PREFIX + a, TEXT_PREFIX + b] for a, b in kana_rows()]


def widen(args, ctx):
    if len(args) != 1:
        return None
    kana = ctx.need("XL_KANA")
    return lifted(arg(args, 0, '""'), lambda v: (
        f'REDUCE({v}&"",SEQUENCE(ROWS({kana})),LAMBDA(xl_a,xl_i,'
        f'SUBSTITUTE(xl_a,INDEX({kana},xl_i,1),INDEX({kana},xl_i,2))))'))


# --- BAHTTEXT ---------------------------------------------------------------------------------

THAI_DIGITS = ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"]
THAI_PLACES = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"]


def thai_words():
    """LAMBDA(xl_v): thaiNumber_ (library XL_BAHTTEXT.js) digit by digit. A final 1 of a six-digit
    group is เอ็ด unless it is the number's only leading digit; ล้าน follows every group but the last."""
    digits = ",".join(q(d) for d in THAI_DIGITS[1:])
    places = ",".join(q(p) for p in THAI_PLACES)
    return ('LAMBDA(xl_v,IF(xl_v=0,"ศูนย์",LET(xl_d,TEXT(xl_v,"0"),xl_l,LEN(xl_d),'
            'JOIN("",MAP(SEQUENCE(xl_l),LAMBDA(xl_p,LET(xl_i,VALUE(MID(xl_d,xl_p,1)),xl_e,xl_l-xl_p,xl_q,MOD(xl_e,6),'
            'IF(xl_i=0,"",IF(AND(xl_q=0,xl_i=1,xl_p>1),"เอ็ด",IF(AND(xl_q=1,xl_i=1),"สิบ",IF(AND(xl_q=1,xl_i=2),"ยี่สิบ",'
            f'CHOOSE(xl_i,{digits})&CHOOSE(xl_q+1,{places})))))&IF(AND(xl_q=0,xl_e>0),"ล้าน",""))))))))')


def bahttext(args, ctx):
    if len(args) != 1:
        return None

    # Satang as Math.round(|x|*100), but ROUND only for a fractional amount: Sheets rounds to 15
    # significant digits, so ROUND(1E14,0) is 1E14+1 (and MOD(1E14+100,100) is not 0), checked live.
    def body(v):
        return (f"LET(xl_x,({v})*1,xl_y,ABS(xl_x)*100,xl_c,IF(xl_y=INT(xl_y),xl_y,ROUND(xl_y,0)),xl_b,INT(xl_c/100),xl_g,xl_c-100*xl_b,"
                'IF(xl_x<0,"ลบ","")&IF(OR(xl_b>0,xl_g=0),xl_w(xl_b)&"บาท","")&IF(xl_g=0,"ถ้วน",xl_w(xl_g)&"สตางค์"))')
    return f"LET(xl_w,{thai_words()},{lifted(arg(args, 0, '0'), body)})"


# --- PHONETIC ---------------------------------------------------------------------------------

def phonetic(args, ctx):
    if len(args) != 1:
        return None
    table = readings(ctx)
    if not table:
        return err("#N/A")  # no furigana anywhere in the workbook: Excel's #N/A for every cell
    rows = ctx.rows.setdefault("XL_PHONETIC", {})
    for text, reading in table.items():
        rows[text] = [TEXT_PREFIX + text, TEXT_PREFIX + reading]
    ph = ctx.need("XL_PHONETIC")
    return (f'INDEX({ph},MATCH(TRUE,ARRAYFORMULA(EXACT(INDEX({ph},0,1),INDEX({args[0].strip()},1,1)&"")),0),2)')


RULES = {
    "TEXTBEFORE": NativeRule("LET, REDUCE, REGEXMATCH, REGEXEXTRACT, LEFT", textbefore,
                             "nthDelim_ step by step: one RE2 search per instance (alternation longest first), "
                             "positions as start*1e5+length; NA() or if_not_found when not found"),
    "TEXTAFTER": NativeRule("LET, REDUCE, REGEXMATCH, REGEXEXTRACT, MID", textafter,
                            "as TEXTBEFORE, returning the text after the match"),
    "TEXTSPLIT": NativeRule("REGEXREPLACE, SPLIT, SUBSTITUTE, MID, FILTER", textsplit,
                            "delimiters → private-use marks by REGEXREPLACE, SPLIT of a '~'-prefixed copy (pieces stay "
                            "text), ragged rows padded with pad_with or NA()"),
    "DBCS": NativeRule("REDUCE, SUBSTITUTE (XL_KANA)", widen, "widen_ as SUBSTITUTE over the XL_KANA table"),
    "JIS": NativeRule("REDUCE, SUBSTITUTE (XL_KANA)", widen, "widen_ as SUBSTITUTE over the XL_KANA table"),
    "BAHTTEXT": NativeRule("LET, LAMBDA, MAP, CHOOSE, TEXT", bahttext,
                           "Thai words digit by digit as XL_BAHTTEXT (เอ็ด for a final 1; Sheets' BAHTTEXT writes หนึ่ง)"),
    "PHONETIC": NativeRule("INDEX, MATCH, EXACT (XL_PHONETIC)", phonetic,
                           "the cell's text looked up in the workbook's furigana (sharedStrings <rPh>, Excel's cached "
                           "PHONETIC values); NA() for text without a reading"),
}
