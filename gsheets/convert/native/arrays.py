"""Native rules: TAKE, DROP, EXPAND, SORTBY, TRIMRANGE and the trim references (see convert/native/__init__.py).

Behaviour matched: library/functions/{TAKE,DROP,EXPAND,SORTBY,TRIMRANGE}.js and
library/_helpers/arrays.js (slice2_, spill_), which follow Excel; library/tests/expected.json
holds Excel's values.

Shared conventions:
- Every result is a value array with blank cells spilled as 0, as Excel shows a referenced blank
  inside a spilled result (and the library's spill_ does): IF(ISBLANK(v),0,v) over the result.
- Counts and modes are truncated (TRUNC, the library's int_). A literal argument is folded at
  convert time; a computed one is checked at run time.
- An empty result is Excel's #CALC!, which Sheets doesn't have: NA() stands in (as the FILTER rule).
- A range's blank test is ISBLANK: a formula returning "" counts as data (the library, which only
  sees values, takes it for blank).
"""

import math
import re

from . import NativeRule
from .util import arg, err, lit_num

# A bounded A1 reference (optionally sheet-qualified): its shape is known at convert time.
REF_RE = re.compile(r"^(?:(?:'(?:[^']|'')+'|[\w.]+)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$", re.I)


def _col(s):
    n = 0
    for ch in s.upper():
        n = n * 26 + ord(ch) - 64
    return n


def _const_shape(t):
    """(rows, columns) of an array constant {1,2;3,4}, else None."""
    if not (t.startswith("{") and t.endswith("}")):
        return None
    body = re.sub(r'"(?:[^"]|"")*"', '""', t[1:-1])
    if any(ch in body for ch in "{}()"):
        return None
    rows = body.split(";")
    widths = {len(r.split(",")) for r in rows}
    return (len(rows), widths.pop()) if len(widths) == 1 else None


def shape(text):
    """(rows, columns) of a bounded A1 reference or an array constant argument, else None."""
    t = (text or "").strip()
    m = REF_RE.match(t)
    if not m:
        return _const_shape(t)
    c0, r0 = _col(m.group(1)), int(m.group(2))
    c1, r1 = (_col(m.group(3)), int(m.group(4))) if m.group(3) else (c0, r0)
    return abs(r1 - r0) + 1, abs(c1 - c0) + 1


def count(s):
    """A literal count truncated as int_ does (TRUE → 1), or None for an expression."""
    n = lit_num(s)
    return None if n is None else math.trunc(n)


def zero_fill(body, *pairs):
    """ARRAYFORMULA(LET(pairs..., xl_v, body, IF(ISBLANK(xl_v),0,xl_v))): blanks spilled as 0."""
    parts = "".join(f"{n},{v}," for n, v in pairs)
    return f"ARRAYFORMULA(LET({parts}xl_v,{body},IF(ISBLANK(xl_v),0,xl_v)))"


AXES = {"rows": ("CHOOSEROWS", "ROWS", "r"), "cols": ("CHOOSECOLS", "COLUMNS", "c")}


# ---------------------------------------------------------------- TAKE / DROP

def _take_axis(x, k, axis):
    """x's first k (last -k) rows/columns (x: xl_a, or xl_a already cut along the other axis)."""
    pick, size, s = AXES[axis]
    n = count(k)
    if n is not None:
        if n > 0:
            return f"{pick}({x},SEQUENCE(MIN({n},{size}(xl_a))))"
        return f"{pick}({x},SEQUENCE(MIN({-n},{size}(xl_a)),1,-MIN({-n},{size}(xl_a))))"  # negative indexes count from the end
    return (f"LET(xl_k{s},TRUNC({k}),xl_h{s},MIN(ABS(xl_k{s}),{size}(xl_a)),"
            f"IF(xl_k{s}=0,NA(),{pick}({x},SEQUENCE(xl_h{s},1,IF(xl_k{s}>0,1,-xl_h{s})))))")


def _drop_axis(x, k, axis):
    """x without its first k (last -k) rows/columns; NA() when nothing is left."""
    pick, size, s = AXES[axis]
    n = count(k)
    if n is not None:
        if n == 0:
            return x
        h = f"{size}(xl_a)-{abs(n)}"
        start = f",1,{n + 1}" if n > 0 else ""
        return f"IF({h}<1,NA(),{pick}({x},SEQUENCE({h}{start})))"
    return (f"LET(xl_k{s},TRUNC({k}),xl_h{s},{size}(xl_a)-MIN(ABS(xl_k{s}),{size}(xl_a)),"
            f"IF(xl_h{s}=0,NA(),{pick}({x},SEQUENCE(xl_h{s},1,IF(xl_k{s}>0,xl_k{s}+1,1)))))")


def _slice(args, axis_fn, zero_count_error):
    a, r, c = arg(args, 0), arg(args, 1), arg(args, 2)
    if a is None or len(args) > 3:
        return None
    if r is None and c is None:
        return err("#VALUE!")
    if zero_count_error and 0 in (count(r) if r else None, count(c) if c else None):
        return "NA()"
    body = "xl_a"
    if r is not None:
        body = axis_fn(body, r, "rows")
    if c is not None:
        body = axis_fn(body, c, "cols")
    return zero_fill(body, ("xl_a", a))


def take(args, ctx):
    a, r, c = arg(args, 0), arg(args, 1), arg(args, 2)
    nr, nc = (count(r) if r else None), (count(c) if c else None)
    # Positive literal counts: ARRAY_CONSTRAIN clamps by itself.
    if a and len(args) <= 3 and (r or c) and all(n is not None and n > 0 for n, s in ((nr, r), (nc, c)) if s):
        return zero_fill(f"ARRAY_CONSTRAIN(xl_a,{nr if r else 'ROWS(xl_a)'},{nc if c else 'COLUMNS(xl_a)'})", ("xl_a", a))
    return _slice(args, _take_axis, True)


def drop(args, ctx):
    return _slice(args, _drop_axis, False)


# ---------------------------------------------------------------- EXPAND

def expand(args, ctx):
    a = arg(args, 0)
    if a is None or len(args) > 4:
        return None
    rows, cols, pad = arg(args, 1), arg(args, 2), arg(args, 3)
    nr = "ROWS(xl_a)" if rows is None else (str(count(rows)) if count(rows) is not None else f"TRUNC({rows})")
    nc = "COLUMNS(xl_a)" if cols is None else (str(count(cols)) if count(cols) is not None else f"TRUNC({cols})")
    pairs = [("xl_s", a), ("xl_a", "IF(ISBLANK(xl_s),0,xl_s)"), ("xl_r", nr), ("xl_c", nc)]
    if pad is not None:
        pairs.append(("xl_p", pad))
    fill = "xl_p" if pad is not None else "NA()"
    parts = "".join(f"{n},{v}," for n, v in pairs)
    return (f"ARRAYFORMULA(LET({parts}IF(OR(xl_r<ROWS(xl_a),xl_c<COLUMNS(xl_a)),{err('#VALUE!')},"
            f"MAKEARRAY(xl_r,xl_c,LAMBDA(xl_i,xl_j,IF(AND(xl_i<=ROWS(xl_a),xl_j<=COLUMNS(xl_a)),"
            f"INDEX(xl_a,xl_i,xl_j),{fill}))))))")


# ---------------------------------------------------------------- TRIMRANGE and A1:.B9

def _trim_axis(x, mode, axis):
    """Rows/columns of x between the first/last non-blank one, per mode (0-3, literal or a LET name)."""
    pick, size, s = AXES[axis]
    pos = f"xl_{s}"  # matrix: the row/column number where x isn't blank, else ""
    if isinstance(mode, int):
        if mode == 0:
            return x
        lo = f"MIN({pos})" if mode & 1 else "1"
        hi = f"MAX({pos})" if mode & 2 else f"{size}(xl_a)"
    else:
        lo = f"IF(ISODD({mode}),MIN({pos}),1)"
        hi = f"IF({mode}>=2,MAX({pos}),{size}(xl_a))"
    if lo == "1":
        return f"{pick}({x},SEQUENCE({hi}))"
    return f"LET(xl_l{s},{lo},{pick}({x},SEQUENCE({hi}-xl_l{s}+1,1,xl_l{s})))"


def _trim(rng, tr, tc):
    """tr/tc: literal modes (int) or argument texts."""
    pairs = [("xl_a", rng), ("xl_m", "NOT(ISBLANK(xl_a))")]
    check = None
    if not isinstance(tr, int) or not isinstance(tc, int):
        pairs += [("xl_tr", tr if isinstance(tr, int) else f"TRUNC({tr})"),
                  ("xl_tc", tc if isinstance(tc, int) else f"TRUNC({tc})")]
        tr, tc = "xl_tr", "xl_tc"
        check = "OR(xl_tr<0,xl_tr>3,xl_tc<0,xl_tc>3)"
    if tr != 0:
        pairs.append(("xl_r", 'IF(xl_m,SEQUENCE(ROWS(xl_a)),"")'))
    if tc != 0:
        pairs.append(("xl_c", 'IF(xl_m,SEQUENCE(1,COLUMNS(xl_a)),"")'))
    body = _trim_axis(_trim_axis("xl_a", tr, "rows"), tc, "cols")
    body = f"IF(NOT(OR(xl_m)),{err('#REF!')},{body})"
    if check:
        body = f"IF({check},{err('#VALUE!')},{body})"
    return zero_fill(body, *pairs)


def _mode(s, default=3):
    if s is None:
        return default
    n = count(s)
    return s if n is None else n


def trimrange(args, ctx):
    rng = arg(args, 0)
    if rng is None or len(args) > 3:
        return None
    tr, tc = _mode(arg(args, 1)), _mode(arg(args, 2))
    if any(isinstance(m, int) and not 0 <= m <= 3 for m in (tr, tc)):
        return err("#VALUE!")
    return _trim(rng, tr, tc)


def trim_ref(mode):
    def fn(args, ctx):
        return _trim(args[0].strip(), mode, mode) if len(args) == 1 and args[0].strip() else None
    return fn


# ---------------------------------------------------------------- SORTBY

def _rank(x, blank):
    """Type rank in Excel's order: numbers < text < logicals < errors; blanks get `blank` (last either way)."""
    return f"IF(ISBLANK({x}),{blank},IF(ISNUMBER({x}),0,IF(ISTEXT({x}),1,IF(ISLOGICAL({x}),2,3))))"


def _sortval(x):
    """The value within a rank: text case-folded (Sheets' collation then orders it), errors tied."""
    return f"IF(ISTEXT({x}),LOWER({x}),IF(ISERROR({x}),0,{x}))"


def sortby(args, ctx):
    a = arg(args, 0)
    if a is None or len(args) < 2 or any(not s.strip() for s in args[1::2]):
        return None if a is None else err("#VALUE!")
    bys = []
    for i, b in enumerate(args[1::2]):
        o = arg(args, 2 + 2 * i, "1")
        n = count(o)
        if n is not None and n not in (1, -1):
            return err("#VALUE!")
        bys.append((b.strip(), o, n))

    # Orientation, from the first by_array: a column sorts rows, a row sorts columns (library byRows).
    sa, s1 = shape(a), shape(bys[0][0])
    if s1 is not None and (s1[1] == 1 and s1[0] > 1 or s1[1] > 1):
        by_rows = s1[1] == 1
    elif s1 is not None and sa is not None:
        by_rows = not (s1 == (1, 1) and sa[0] == 1)
    else:
        by_rows = None  # decided at run time

    def form(by_rows, a, bys):
        """The SORT for one orientation (by columns: everything transposed, then back)."""
        t = (lambda x: x) if by_rows else (lambda x: f"TRANSPOSE({x})")
        p = [("xl_a", t(a))]
        ks, cs = [], []
        for j, (b, o, n) in enumerate(bys, 1):
            bn = f"xl_b{j}"
            p.append((bn, t(b)))
            sb = shape(b)
            if sa is not None and sb is not None:  # sizes known: checked now
                want = (sa[0], 1) if by_rows else (1, sa[1])
                if sb != want:
                    return err("#VALUE!")
            else:
                cs.append(f"ROWS({bn})<>ROWS(xl_a)")
                cs.append(f"COLUMNS({bn})<>1")
            if n is None:
                on = f"xl_o{j}"
                p.append((on, f"TRUNC({o})"))
                cs.append(f"ABS({on})<>1")
                asc, blank = f"{on}=1", f"IF({on}=1,4,-1)"
            else:
                asc, blank = ("TRUE", 4) if n == 1 else ("FALSE", -1)
            ks.append(f"{_rank(bn, blank)},{asc},{_sortval(bn)},{asc}")
        s = f"SORT(xl_a,{','.join(ks)},SEQUENCE(ROWS(xl_a)),TRUE)"
        if not by_rows:
            s = f"TRANSPOSE({s})"
        if cs:
            s = f"IF(OR({','.join(cs)}),{err('#VALUE!')},{s})"
        parts = "".join(f"{nm},{v}," for nm, v in p)
        return f"LET({parts}{s})"

    if by_rows is not None:
        body = form(by_rows, a, bys)
        if body == err("#VALUE!"):
            return body
    else:  # both forms, over the array and first by_array bound once
        named = [("xl_f", bys[0][1], bys[0][2])] + bys[1:]
        body = (f"LET(xl_g,{a},xl_f,{bys[0][0]},IF(AND(COLUMNS(xl_f)=1,NOT(AND(ROWS(xl_f)=1,ROWS(xl_g)=1))),"
                f"{form(True, 'xl_g', named)},{form(False, 'xl_g', named)}))")
    return f"ARRAYFORMULA(LET(xl_v,{body},IF(ISBLANK(xl_v),0,xl_v)))"


RULES = {
    "TAKE": NativeRule("ARRAY_CONSTRAIN, CHOOSEROWS, CHOOSECOLS, SEQUENCE", take,
                       "TAKE(a,r,c) → ARRAY_CONSTRAIN for positive literal counts, else CHOOSEROWS/CHOOSECOLS over "
                       "a clamped SEQUENCE (negative indexes for the last rows); blanks as 0; count 0 → NA() for #CALC!"),
    "DROP": NativeRule("CHOOSEROWS, CHOOSECOLS, SEQUENCE", drop,
                       "DROP(a,r,c) → CHOOSEROWS/CHOOSECOLS over the remaining positions; blanks as 0; "
                       "nothing left → NA() for #CALC!"),
    "EXPAND": NativeRule("MAKEARRAY, INDEX", expand,
                         "EXPAND(a,r,c,pad) → MAKEARRAY copying a and padding (a real #N/A by default); "
                         "smaller than a → #VALUE!"),
    "SORTBY": NativeRule("SORT, TRANSPOSE, SEQUENCE", sortby,
                         "SORTBY(a,b1,o1,...) → SORT(a, type rank, LOWER(value) per key, SEQUENCE) — Excel's "
                         "numbers < text < logicals < errors, blanks last, stable; row by_arrays via TRANSPOSE; "
                         "text in Sheets' collation"),
    "TRIMRANGE": NativeRule("MIN, MAX, CHOOSEROWS, CHOOSECOLS, SEQUENCE", trimrange,
                            "TRIMRANGE(r,tr,tc) → first/last non-blank row and column by MIN/MAX over "
                            "IF(NOT(ISBLANK(r)),SEQUENCE(...)), then CHOOSEROWS/CHOOSECOLS; blanks as 0; "
                            "all blank → #REF!"),
    "_TRO_TRAILING": NativeRule("MAX, CHOOSEROWS, CHOOSECOLS", trim_ref(2), "A1:.B9 → TRIMRANGE(A1:B9,2,2) natively"),
    "_TRO_LEADING": NativeRule("MIN, CHOOSEROWS, CHOOSECOLS", trim_ref(1), "A1.:B9 → TRIMRANGE(A1:B9,1,1) natively"),
    "_TRO_ALL": NativeRule("MIN, MAX, CHOOSEROWS, CHOOSECOLS", trim_ref(3), "A1.:.B9 → TRIMRANGE(A1:B9,3,3) natively"),
}
