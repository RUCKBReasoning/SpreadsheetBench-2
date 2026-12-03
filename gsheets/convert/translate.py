"""Rewrite Excel built-ins whose Sheets namesake is missing or behaves differently.

A custom function can't override a built-in (Sheets always runs its own), so these
calls are rewritten into native Sheets formulas instead. A rule returns the replacement
text; SAME when this form of the call already means the same in Sheets; or None when it
can't translate the call safely, in which case it is left as it is and listed in the report.
"""

import re
from dataclasses import dataclass
from typing import Callable

from . import cell as cell_
from . import richdata
from .areas import areas
from .formula import parse, render, rewrite, strip_worksheet_prefix
from .groupby import Unsupported, build
from .lambdas import fold_isomitted


SAME = object()


@dataclass(frozen=True)
class Rule:
    target: str  # the Sheets function(s) it maps onto, for the KB
    fn: Callable[..., str | None]
    note: str
    requires: tuple[str, ...] = ()  # library functions the rewrite calls; no library, no rewrite
    context: bool = False  # fn also takes names= (defined names), scope= (the formula's sheet), book= (scan.book_info)


def _arg(args, i, default=None):
    """Argument i stripped of whitespace, or default when absent/empty."""
    if i < len(args) and args[i].strip():
        return args[i].strip()
    return default


def _lit_bool(s):
    """True/False for a literal boolean-ish argument, None for an expression."""
    u = s.strip().upper()
    if u in ("TRUE", "1"):
        return True
    if u in ("FALSE", "0"):
        return False
    return None


def concat(args):
    # TEXTJOIN with an empty delimiter and ignore_empty FALSE is exactly Excel's CONCAT,
    # ranges included; Sheets' CONCAT takes just two scalars.
    return f'TEXTJOIN("",FALSE,{",".join(args)})'


def filter_(args):
    # Excel's third argument is if_empty; in Sheets it would be another condition.
    if len(args) < 3:
        return SAME  # only an empty result differs: #CALC! in Excel, #N/A in Sheets
    if_empty = _arg(args, 2)
    base = f"FILTER({args[0]},{args[1]})"
    return f"IFNA({base},{if_empty})" if if_empty else base


def sort(args):
    a = args[0]
    index = _arg(args, 1, "1")
    order = _arg(args, 2, "1")
    by_col = _lit_bool(_arg(args, 3, "FALSE"))
    if "{" in index or by_col is None:  # multi-key index arrays and computed by_col have no Sheets form
        return None
    asc = {"1": "TRUE", "+1": "TRUE", "-1": "FALSE"}.get(order.replace(" ", ""), f"({order})=1")
    if by_col:
        return f"TRANSPOSE(SORT(TRANSPOSE({a}),{index},{asc}))"
    return f"SORT({a},{index},{asc})"


def randarray(args):
    if len(args) <= 2:
        return SAME  # rows/columns only
    r, c = _arg(args, 0, "1"), _arg(args, 1, "1")
    lo, hi = _arg(args, 2, "0"), _arg(args, 3, "1")
    base = f"RANDARRAY({r},{c})"
    real = f"({lo})+(({hi})-({lo}))*{base}"
    whole = f"INT(({lo})+(({hi})-({lo})+1)*{base})"
    w = _arg(args, 4, "FALSE")
    flag = _lit_bool(w)
    if flag is None:
        return f"IF({w},{whole},{real})"
    return whole if flag else real


def regextest(args):
    text, pattern = args[0], args[1]
    case = _arg(args, 2, "0")
    flag = _lit_bool(case)
    plain = f"REGEXMATCH(({text})&\"\",{pattern})"
    insensitive = f"REGEXMATCH(({text})&\"\",\"(?i)\"&({pattern}))"
    if flag is None:
        return f"IF({case},{insensitive},{plain})"
    return insensitive if flag else plain


PLAIN_REF_RE = re.compile(r"^(?:'(?:[^']|'')+'!|[\w.]+!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$")


def lookup(args):
    # Excel evaluates LOOKUP's vectors as arrays; Sheets doesn't, so the "last match" idiom
    # LOOKUP(2,1/(P15:P4016<>""),Q15:Q4016) picks the wrong row (scripts/fix_probe.py P2).
    if len(args) >= 2 and not all(PLAIN_REF_RE.match(a.strip()) for a in args[1:]):
        return f"ARRAYFORMULA(LOOKUP({','.join(args)}))"
    return SAME


def rename(target):
    return lambda args: f"{target}({','.join(args)})"


def trim_ref(mode):
    # Excel stores the trim-reference operators A1:.B9 / A1.:B9 / A1.:.B9 as these calls.
    return lambda args: f"TRIMRANGE({args[0]},{mode},{mode})" if len(args) == 1 else None


def areas_(args, names=None, scope=None, book=None):
    # The area count is fixed by the formula text (convert/areas.py).
    return areas(args[0], names, scope) if len(args) == 1 else None


def grouping(kind):
    # One native LET/MAP formula per call (convert/groupby.py).
    def fn(args, names=None, scope=None, book=None):
        try:
            return build(kind, args, names, scope)
        except (Unsupported, ValueError):
            return None
    return fn


def isomitted(args):
    # Folded before the per-call rules run (convert/lambdas.py fold_isomitted, called by
    # translate()); a call that reaches here couldn't be folded and is already counted.
    return SAME


def fieldvalue(args, names=None, scope=None, book=None):
    # Each field frozen at the value the xlsx holds (convert/richdata.py).
    return richdata.fieldvalue(args, scope, book)


def cell(args, names=None, scope=None, book=None):
    # Per info_type: unchanged, rebuilt live, or Excel's answer from the xlsx (convert/cell.py).
    out = cell_.cell(args, names, scope, book)
    return SAME if out == cell_.SAME else out


RULES = {
    "CONCAT": Rule("TEXTJOIN", concat, 'CONCAT(a,...) → TEXTJOIN("",FALSE,a,...)'),
    "FILTER": Rule("FILTER", filter_, "FILTER(a,inc,e) → IFNA(FILTER(a,inc),e)"),
    "SORT": Rule("SORT", sort, "SORT(a,i,±1,by_col) → SORT(a,i,TRUE|FALSE), TRANSPOSE-wrapped for by_col"),
    "RANDARRAY": Rule("RANDARRAY", randarray, "min/max/whole_number → arithmetic on RANDARRAY(r,c)"),
    "REGEXTEST": Rule("REGEXMATCH", regextest, 'REGEXTEST(t,p,1) → REGEXMATCH(t&"","(?i)"&p)'),
    "LOOKUP": Rule("LOOKUP, ARRAYFORMULA", lookup, "LOOKUP(2,1/(r<>\"\"),v) → ARRAYFORMULA(LOOKUP(...)); "
                   "plain range arguments unchanged"),
    "ECMA.CEILING": Rule("CEILING.MATH", rename("CEILING.MATH"), "ECMA.CEILING → CEILING.MATH"),
    "USDOLLAR": Rule("DOLLAR", rename("DOLLAR"), "USDOLLAR → DOLLAR (uses the spreadsheet's currency)"),
    "TRANSLATE": Rule("GOOGLETRANSLATE", rename("GOOGLETRANSLATE"), "TRANSLATE → GOOGLETRANSLATE"),
    "_TRO_TRAILING": Rule("TRIMRANGE", trim_ref(2), "A1:.B9 → TRIMRANGE(A1:B9,2,2)", ("TRIMRANGE",)),
    "_TRO_LEADING": Rule("TRIMRANGE", trim_ref(1), "A1.:B9 → TRIMRANGE(A1:B9,1,1)", ("TRIMRANGE",)),
    "_TRO_ALL": Rule("TRIMRANGE", trim_ref(3), "A1.:.B9 → TRIMRANGE(A1:B9,3,3)", ("TRIMRANGE",)),
    "AREAS": Rule("CHOOSE, ROWS", areas_, "AREAS((A1,B2:C3)) → 2; CHOOSE/IF over unions stay live; "
                  "INDEX/OFFSET/INDIRECT → SIGN(ROWS(...))", context=True),
    "GROUPBY": Rule("LET, MAP, MAKEARRAY, SORT, UNIQUE, FILTER", grouping("GROUPBY"),
                    "GROUPBY(...) → one ARRAYFORMULA(LET(...)) with Excel's grouping, totals and sort order; "
                    "named functions and LAMBDA", context=True),
    "PIVOTBY": Rule("LET, MAP, MAKEARRAY, SORT, UNIQUE, FILTER", grouping("PIVOTBY"),
                    "PIVOTBY(...) → one ARRAYFORMULA(LET(...)) with Excel's layout, totals, sort order "
                    "and relative_to; named functions and LAMBDA", context=True),
    "ISOMITTED": Rule("LAMBDA", isomitted, "ISOMITTED(p) → TRUE/FALSE from each call's arguments; defined-name "
                      "and LET-bound LAMBDAs inlined at the call, [optional] parameters passed as empty arguments"),
    "FIELDVALUE": Rule("SWITCH, NA", fieldvalue, 'FIELDVALUE(A1,"Price") → the field\'s value stored in the xlsx '
                       "(a snapshot: no refresh); a computed field name → SWITCH over the entity's fields; "
                       "#FIELD! → NA()", context=True),
    "_FV": Rule("SWITCH, NA", fieldvalue, 'A1.Price (stored as _FV(A1,"Price")) → as FIELDVALUE', context=True),
    "CELL": Rule("CELL, ADDRESS", cell, 'CELL("filename"/other-sheet "address"/"prefix") rebuilt live from '
                 'CELL("sheet",ref); "format"/"parentheses"/"protect"/"color"/"width" from the xlsx', context=True),
}
UNWRAP_MARK = "ARRAYFORMULA(LET(gb_"  # how a translated GROUPBY/PIVOTBY starts

# Built-ins that exist in Sheets but differ, with no rule yet. Reported, not rewritten.
KNOWN_DIFFS = {}


BARE_REF_RE = re.compile(r"^=\+?(?P<ref>(?:(?P<sheet>'(?:[^']|'')+'|[^'!=+()\s]+)!)?\$?(?P<col>[A-Z]{1,3})\$?(?P<row>\d+))$")


def blank_ref(formula, scope, filled, sheets):
    """=H11 on an empty cell is 0 in Excel and blank in Sheets, which AVERAGE and COUNT then
    skip (01_03_Education: #DIV/0!). For a formula that is just a reference to a cell empty in
    the xlsx: IF(ISBLANK(H11),0,H11), which gives Excel's answer for an empty cell, a formula
    returning blank, "", text and numbers alike (scripts/fix_probe.py P3). filled is
    scan.filled_cells, sheets the workbook's sheet titles. Returns the new formula or None."""
    m = BARE_REF_RE.match(formula.strip())
    if not m:
        return None
    s = m.group("sheet")
    sheet = (s[1:-1].replace("''", "'") if s.startswith("'") else s) if s else scope
    if sheet not in sheets or (sheet, f"{m.group('col')}{m.group('row')}") in filled:
        return None
    ref = m.group("ref")
    return f"=IF(ISBLANK({ref}),0,{ref})"


def sumproduct_text(formula, scope, text):
    """SUMPRODUCT counts text in a range argument as 0 in Excel, while Sheets reads numeric
    text ('2,275') as a number (16_06_re_direct_cap RentRoll!F13: 853.6 vs 2519.8). Each plain
    range argument over a cell that holds text in the xlsx becomes IF(ISNUMBER(r),r,0).
    Array arguments ((A1:A5="x")*B1:B5) are left: Excel's arithmetic coerces numeric text
    there too. text is scan.text_cells. Returns the new formula or None."""
    from .cycles import _a1_rc, _area

    by_sheet = {}
    for s, a1 in text:
        by_sheet.setdefault(s, []).append(_a1_rc(a1))

    def covers_text(ref):
        a = _area(ref.replace("$", ""), scope)
        return bool(a) and any(a[1] <= r <= a[3] and a[2] <= c <= a[4] for r, c in by_sheet.get(a[0], ()))

    hits = []

    def fn(call):
        if call.name != "SUMPRODUCT":
            return None
        args = [render(a) for a in call.args]
        new = [f"IF(ISNUMBER({a.strip()}),{a.strip()},0)" if PLAIN_REF_RE.match(a.strip()) and covers_text(a.strip())
               else a for a in args]
        if new == args:
            return None
        hits.append(call)
        return f"SUMPRODUCT({','.join(new)})"

    if "SUMPRODUCT" not in formula.upper():
        return None
    try:
        nodes = parse(formula)
    except ValueError:
        return None
    new = "=" + render(rewrite(nodes, fn))
    return new if hits else None


_NATIVE = {}


def _native_tables():
    """(native rules, wrappers) for --library native, loaded once (convert/native/)."""
    if not _NATIVE:
        from .native import native_rules, native_wrappers
        _NATIVE.update(rules=native_rules(), wrappers=native_wrappers())
    return _NATIVE["rules"], _NATIVE["wrappers"]


def translate(formula, renames=None, library=frozenset(), names=None, scope=None, book=None, native=None):
    """Translate one formula ('=...').

    renames maps Excel function names to library names that differ (a dotted Excel name
    can't be an Apps Script function). library holds the Excel names of the bundled
    library functions; a rule whose rewrite calls one that isn't bundled is skipped.
    names are the workbook's defined names ({(sheet or None, NAME): definition}) and scope
    the formula's sheet, for rules that need them (AREAS of a name); book is scan.book_info
    for CELL (the original path and file name, and the xlsx for formatting answers).
    Returns (new formula, {name: n translated}, {name: n left as is}); the formula comes
    back unchanged if it can't be parsed.

    native is a convert.native.NativeContext for --library native: the library's functions
    then go through native rules (no Apps Script), and built-ins Sheets runs differently get
    wrappers. Without it nothing changes from the other modes.
    """
    renames = renames or {}
    done, skipped = {}, {}
    native_rules, wrappers = _native_tables() if native is not None else ({}, {})
    if native is not None:
        native.scope = scope

    spilled = set()  # native rewrites of a call the import wrapped in ARRAY_CONSTRAIN

    def apply(name, rule, args):
        new = rule.fn(args, native)
        if new is SAME:
            return None
        bucket = skipped if new is None else done
        bucket[name] = bucket.get(name, 0) + 1
        if new is not None:
            spilled.add(new)
        return new

    def fn(call):
        name = call.name
        if name == "ARRAY_CONSTRAIN" and call.args:
            # Google's import fixes a spilled result at Excel's cached size; a translated
            # GROUPBY/PIVOTBY has to grow and shrink with its data, as in Excel.
            inner = render(call.args[0]).strip()
            if inner.startswith("ARRAYFORMULA(" + UNWRAP_MARK) and inner.endswith(")"):
                return inner[len("ARRAYFORMULA("):-1]
            # Native mode: a rewritten spilling call (TAKE, TEXTSPLIT, SORTBY, ...) sizes itself too.
            if inner.startswith("ARRAYFORMULA(") and inner[len("ARRAYFORMULA("):-1] in spilled:
                return inner
            return None
        if name in renames:
            done[name] = done.get(name, 0) + 1
            return f"{renames[name]}({','.join(render(a) for a in call.args)})"
        if name in native_rules:
            return apply(name, native_rules[name], [render(a) for a in call.args])
        rule = RULES.get(name)
        if rule is None and name in wrappers:
            return apply(name, wrappers[name], [render(a) for a in call.args])
        if rule is None:
            if name in KNOWN_DIFFS:
                skipped[name] = skipped.get(name, 0) + 1
            return None
        if not set(rule.requires) <= set(library):
            skipped[name] = skipped.get(name, 0) + 1
            return None
        args = [render(a) for a in call.args]
        new = rule.fn(args, names=names, scope=scope, book=book) if rule.context else rule.fn(args)
        if new is SAME:
            return None
        bucket = skipped if new is None else done
        bucket[name] = bucket.get(name, 0) + 1
        return new

    try:
        nodes = parse(formula)
    except ValueError:
        return formula, {}, {}
    nodes, folded, left = fold_isomitted(nodes, names, scope)
    if folded:
        done["ISOMITTED"] = folded
    if left:
        skipped["ISOMITTED"] = left
    new = "=" + render(rewrite(nodes, fn))
    out = new if done else formula
    stripped = strip_worksheet_prefix(out)  # _xlws.FILTER is #NAME? in Sheets (convert/formula.py)
    if stripped != out:
        done["_xlws."] = done.get("_xlws.", 0) + 1
    return stripped, done, skipped
