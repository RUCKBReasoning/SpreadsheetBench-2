"""Small helpers for the native rule builders."""

import re

NUM_RE = re.compile(r"^[+-]?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$", re.I)
STRING_RE = re.compile(r'^"(?:[^"]|"")*"$')

# Expressions that produce an Excel error in Sheets without an error literal (a literal
# #REF! inside a formula is a parse error in Sheets). Checked live: native_parity.py.
ERRORS = {
    "#DIV/0!": "(1/0)",
    "#N/A": "NA()",
    "#NUM!": "SQRT(-1)",
    "#VALUE!": 'VALUE("x")',
    "#REF!": 'INDIRECT("")',
    "#NAME?": "XL_NO_SUCH_FUNCTION()",
    "#NULL!": "ERROR.TYPE(1)/0",
}
ERROR_LITERAL_RE = re.compile(r"#(?:DIV/0!|N/A|NUM!|VALUE!|REF!|NAME\?|NULL!|SPILL!|CALC!|FIELD!|GETTING_DATA|BUSY!|BLOCKED!|CONNECT!|UNKNOWN!)", re.I)


def arg(args, i, default=None):
    """Argument i stripped, or default when absent or empty (an omitted argument)."""
    if i < len(args) and args[i].strip():
        return args[i].strip()
    return default


def lit_num(s):
    """The number a literal argument holds (1, -2.5, TRUE→1), or None for an expression."""
    if s is None:
        return None
    t = s.strip()
    if t.upper() == "TRUE":
        return 1
    if t.upper() == "FALSE":
        return 0
    if t.startswith("(") and t.endswith(")"):
        return lit_num(t[1:-1])
    if NUM_RE.match(t):
        return float(t)
    return None


def lit_int(s):
    n = lit_num(s)
    return int(n) if n is not None and n == int(n) else None


def lit_str(s):
    """The text of a string literal argument, or None."""
    if s is None or not STRING_RE.match(s.strip()):
        return None
    return s.strip()[1:-1].replace('""', '"')


def q(text):
    """A Sheets string literal."""
    return '"' + str(text).replace('"', '""') + '"'


def err(code):
    """An expression giving Excel error `code` in Sheets."""
    return ERRORS[code]
