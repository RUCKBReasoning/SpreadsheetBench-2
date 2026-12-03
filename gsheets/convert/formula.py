"""Formulas as a light call tree: enough to find function names and rewrite calls.

Built on openpyxl's tokenizer. A parsed formula is a list of nodes, where a node is
either raw text (operands, operators, whitespace, parens, array constants) or a Call
whose arguments are themselves node lists. render() gives back the exact source text.
"""

import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token, TokenizerError

# Storage prefixes in xlsx: _xlfn. future function, _xlws. worksheet-only, _xll. add-in,
# _xludf. user-defined. They can stack (_xlfn._xlws.FILTER).
PREFIX = re.compile(r"^(?:_xlfn\.|_xlws\.|_xll\.|_xludf\.)+", re.I)
NAME_RE = re.compile(r"((?:_xl\w+\.)*[A-Za-z_][\w.]*)\s*\(")  # fallback when the tokenizer gives up
# Google's import drops _xlfn. but keeps _xlws.: _xlfn._xlws.FILTER arrives as _xlws.FILTER, which
# Sheets doesn't know (#NAME?). Checked on 07_02_RealEstate 'Cashflow (Monthly)'!D94, 2026-11-09.
WORKSHEET_PREFIX = re.compile(r"^(?:_xlfn\.)?_xlws\.", re.I)


class Call:
    __slots__ = ("raw", "args")

    def __init__(self, raw):
        self.raw = raw  # name as written, prefixes included
        self.args = [[]]

    @property
    def name(self):
        return base_name(self.raw)

    def render(self):
        return f"{self.raw}({','.join(render(a) for a in self.args)})"


def base_name(raw):
    return PREFIX.sub("", raw).upper()


def parse(formula):
    """'=...' → node list. Raises ValueError if the formula can't be tokenized."""
    try:
        items = Tokenizer(formula).items
    except TokenizerError as e:
        raise ValueError(str(e)) from e
    root = []
    stack = [("root", root)]  # (kind, Call or node list); kind is root | call | paren | array

    def out():
        for kind, obj in reversed(stack):
            if kind in ("root", "call"):
                return obj.args[-1] if kind == "call" else obj
        return root

    for t in items:
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            call = Call(t.value[:-1])
            out().append(call)
            stack.append(("call", call))
        elif t.type == Token.FUNC and t.subtype == Token.CLOSE:
            if stack[-1][0] != "call":
                raise ValueError(f"unbalanced ')' in {formula!r}")
            stack.pop()
        elif t.type == Token.SEP and t.subtype == Token.ARG and stack[-1][0] == "call":
            stack[-1][1].args.append([])
        else:
            if t.type in (Token.PAREN, Token.ARRAY):
                if t.subtype == Token.OPEN:
                    stack.append(("paren" if t.type == Token.PAREN else "array", None))
                elif stack[-1][0] in ("paren", "array"):
                    stack.pop()
            out().append(t.value)
    if len(stack) != 1:
        raise ValueError(f"unbalanced formula {formula!r}")
    return root


def render(nodes):
    return "".join(n if isinstance(n, str) else n.render() for n in nodes)


def calls(nodes):
    """Every Call in the tree, outermost first."""
    for n in nodes:
        if isinstance(n, Call):
            yield n
            for a in n.args:
                yield from calls(a)


def function_names(formula):
    """Function names used in a formula, prefixes stripped, upper-cased (with repeats)."""
    try:
        return [c.name for c in calls(parse(formula))]
    except ValueError:
        # Tokenizer gave up (e.g. a spill reference A1#): fall back to a regex over the
        # text with string literals and quoted sheet names removed.
        bare = re.sub(r'"(?:[^"]|"")*"|\'(?:[^\']|\'\')*\'', "", formula)
        return [base_name(m) for m in NAME_RE.findall(bare)]


def strip_worksheet_prefix(formula):
    """'=…_xlws.FILTER(…)…' → the same formula with FILTER(…): the _xlws. storage prefix (and an
    _xlfn. in front of it) removed from function names only, never from strings or LET names.
    A formula the tokenizer can't read comes back unchanged."""
    if "_xlws." not in formula.lower():
        return formula
    try:
        nodes = parse(formula)
    except ValueError:
        return formula
    hit = False
    for c in calls(nodes):
        raw = WORKSHEET_PREFIX.sub("", c.raw)
        if raw != c.raw:
            c.raw, hit = raw, True
    return "=" + render(nodes) if hit else formula


def rewrite(nodes, fn):
    """Bottom-up rewrite. fn(call) returns replacement text, or None to keep the call."""
    out = []
    for n in nodes:
        if isinstance(n, Call):
            n.args = [rewrite(a, fn) for a in n.args]
            new = fn(n)
            out.append(n if new is None else new)
        else:
            out.append(n)
    return out
