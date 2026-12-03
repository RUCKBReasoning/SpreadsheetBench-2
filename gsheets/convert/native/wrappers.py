"""Native wrappers (see convert/native/__init__.py): built-ins Sheets has but runs differently.

Each was measured in a live Sheet (scripts/wrapper_probe.py → scripts/probe_out/wrapper_probe.json)
and in the dataset runs (convert_out/dataset_full mismatches); Excel's values for the cases are
in library/tests/wrappers_expected.json (wrappers_oracle.py, desktop Excel).

- CHOOSE with an error literal argument (a deleted reference saved as #REF!): Sheets returns
  #REF! even when another option is chosen. The literal becomes an expression that produces
  the same error (INDIRECT("") for #REF!), which Sheets only evaluates when it is chosen.
- CHOOSE with an index out of range: #VALUE! in Excel, #NUM! in Sheets.
- CHOOSE with an array of indexes (SUM(CHOOSE({1,2},B2,B3))): Excel evaluates it as an array,
  Sheets only inside ARRAYFORMULA (it returned 10 instead of 30).
- IF with an omitted value argument (=IF(c,K27,)): Excel returns 0, Sheets blank.
- BETA.INV/BETAINV: probability 1 (or TRUE) is #NUM! in Excel, 1 in Sheets; empty A and B
  arguments mean 0 and 1 in Excel, 0 and 0 (#NUM!) in Sheets.

Checked and left alone: ROUND matches Excel at .5 ties (1.005, 2.675, 0.285, negatives);
INDEX out of range gives #NUM! where Excel gives #REF!, but INDEX is often used as a reference
(A1:INDEX(...)), which a guard would break, for an error-code difference only.
"""

import re

from . import SAME, NativeRule
from .util import arg, err, lit_num

ERROR_ARG_RE = re.compile(r"^(?:(?:'(?:[^']|'')+'|[^'!]+)!)?#(REF!|N/A|NUM!|VALUE!|DIV/0!|NAME\?|NULL!)$", re.I)
PLAIN_RE = re.compile(r"^(?:\$?[A-Z]{1,3}\$?\d+|(?:'(?:[^']|'')+'|[\w.]+)!\$?[A-Z]{1,3}\$?\d+|[\w.]+|[+-]?\d+(?:\.\d+)?)$")


def _error_arg(a):
    m = ERROR_ARG_RE.match(a.strip())
    return err("#" + m.group(1).upper()) if m else None


def choose(args, ctx):
    if len(args) < 2:
        return None
    opts = [_error_arg(a) or a for a in args[1:]]
    fixed = opts != args[1:]
    idx = args[0].strip()
    n = len(opts)
    lit = lit_num(idx)
    if lit is not None:  # a literal index: Sheets agrees unless it is out of range
        if int(lit) < 1 or int(lit) > n:
            return err("#VALUE!")
        return f"CHOOSE({idx},{','.join(opts)})" if fixed else SAME
    if idx.startswith("{"):  # an array of indexes (CHOOSE({1,2},a,b)): Excel evaluates it as an array, Sheets
        return f"ARRAYFORMULA(CHOOSE({idx},{','.join(opts)}))"  # only inside ARRAYFORMULA (SUM(...) gave 10, not 30)
    call = f"CHOOSE({{i}},{','.join(opts)})"
    guard = "IF((TRUNC({i})<1)+(TRUNC({i})>" + str(n) + ")," + err("#VALUE!") + "," + call + ")"
    if PLAIN_RE.match(idx):
        return guard.replace("{i}", idx)
    return f"LET(xl_ci,{idx}," + guard.replace("{i}", "xl_ci") + ")"


def if_(args, ctx):
    # IF(c,x,) and IF(c,,y): the omitted value is 0 in Excel, blank in Sheets.
    if len(args) == 3 and (not args[1].strip() or not args[2].strip()):
        return f"IF({args[0]},{arg(args, 1, '0')},{arg(args, 2, '0')})"
    if len(args) == 2 and not args[1].strip():
        return f"IF({args[0]},0)"
    return SAME


def beta_inv(name):
    def fn(args, ctx):
        if len(args) < 3:
            return SAME
        a = arg(args, 3, "0")
        b = arg(args, 4, "1")
        rest = f"{args[1]},{args[2]},{a},{b}"
        p = args[0].strip()
        lit = lit_num(p)
        if lit is not None:
            return err("#NUM!") if lit >= 1 else f"{name}({p},{rest})"
        # p evaluated once; TRUE and text numbers coerce as in Excel ("x" stays #VALUE!)
        return f"LET(xl_bp,{p},IF(IFERROR(xl_bp*1,0)>=1,{err('#NUM!')},{name}(xl_bp,{rest})))"
    return fn


RULES = {
    "CHOOSE": NativeRule("CHOOSE, IF, TRUNC, INDIRECT", choose,
                         'error-literal options → expressions producing the error (#REF! → INDIRECT("")); '
                         "an index out of range → #VALUE! (Sheets gives #NUM!)"),
    "IF": NativeRule("IF", if_, "an omitted value argument → 0, as in Excel (Sheets gives blank)"),
    "BETA.INV": NativeRule("BETA.INV", beta_inv("BETA.INV"), "probability ≥ 1 → #NUM!; empty A/B → 0/1"),
    "BETAINV": NativeRule("BETAINV", beta_inv("BETAINV"), "probability ≥ 1 → #NUM!; empty A/B → 0/1"),
}
