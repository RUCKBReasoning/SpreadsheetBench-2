"""Excel AREAS(reference) as a native Sheets expression.

Sheets has no multi-area references, so a union such as (A1:B2,C3) isn't even valid
syntax there, and a custom function would only ever see values. But the number of areas
is fixed by the formula text: a union counts its parts, any single reference is one area.
So AREAS(...) becomes a constant, kept live where the reference is chosen at run time
(CHOOSE/IF over unions) or computed (INDEX, OFFSET, INDIRECT: one area, or their error).
Checked against desktop Excel in library/tests/groupby_oracle.py ("a_" cases).
"""

import re

from .formula import Call, parse, render

SHEET = r"(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)"
REF_RE = re.compile(rf"^(?:{SHEET}!)?(?:\$?[A-Z]{{1,3}}\$?\d+(?::\$?[A-Z]{{1,3}}\$?\d+)?|\$?[A-Z]{{1,3}}:\$?[A-Z]{{1,3}}|\$?\d+:\$?\d+)$", re.I)
REF_3D_RE = re.compile(rf"^{SHEET}:{SHEET}!", re.I)
CELL_RE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)", re.I)
NAME_RE = re.compile(r"^[A-Za-z_\\][\w.]*$")
ERROR_RE = re.compile(r"^#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A)$", re.I)
BRANCHING = {"CHOOSE", "IF", "IFS", "SWITCH", "IFERROR", "IFNA"}


class Untranslatable(Exception):
    pass


def _strip(nodes):
    """Drop leading/trailing whitespace text nodes."""
    nodes = list(nodes)
    while nodes and isinstance(nodes[0], str) and not nodes[0].strip():
        nodes.pop(0)
    while nodes and isinstance(nodes[-1], str) and not nodes[-1].strip():
        nodes.pop()
    return nodes


def _split(nodes, sep):
    """Split a flat node list at top-level text nodes equal to sep (parens tracked)."""
    parts, cur, depth = [], [], 0
    for n in nodes:
        if isinstance(n, str):
            if n == "(":
                depth += 1
            elif n == ")":
                depth -= 1
            elif depth == 0 and (n == sep if sep != " " else (n.strip() == "" and n != "")):
                parts.append(cur)
                cur = []
                continue
        cur.append(n)
    parts.append(cur)
    return [_strip(p) for p in parts]


def _rect(ref):
    """(sheet, r0, c0, r1, c1) for a plain A1 cell or range, else None."""
    sheet, _, a1 = ref.rpartition("!")
    cells = CELL_RE.findall(a1)
    if not cells or ":" in a1 and len(cells) != 2:
        return None
    from .google import col_to_num
    (ca, ra), (cb, rb) = cells[0], cells[-1]
    r0, r1 = sorted((int(ra), int(rb)))
    c0, c1 = sorted((col_to_num(ca.upper()), col_to_num(cb.upper())))
    return sheet.strip("'").upper(), r0, c0, r1, c1


def _sum(parts):
    if all(isinstance(p, int) for p in parts):
        return sum(parts)
    if any(isinstance(p, str) and p.startswith("#") for p in parts):
        return next(p for p in parts if isinstance(p, str) and p.startswith("#"))
    return "(" + "+".join(str(p) for p in parts) + ")"


def count(nodes, names, scope, depth=0):
    """Area count for a reference expression: an int, an error literal, or a Sheets expression."""
    if depth > 20:
        raise Untranslatable("defined names nest too deep")
    nodes = _strip(nodes)
    if not nodes:
        raise Untranslatable("empty reference")
    # (a,b,...) union, possibly nested; a defined name stores its union without the parens
    if nodes[0] == "(" and nodes[-1] == ")" and _closes_at_end(nodes):
        nodes = nodes[1:-1]
        return _sum([count(p, names, scope, depth) for p in _split(nodes, ",")])
    if len(_split(nodes, ",")) > 1:
        return _sum([count(p, names, scope, depth) for p in _split(nodes, ",")])
    # intersection a b
    if len(_split(nodes, " ")) > 1:
        return _intersection(_split(nodes, " "), names, scope, depth)
    if len(nodes) == 1 and isinstance(nodes[0], Call):
        return _call(nodes[0], names, scope, depth)
    text = render(nodes).strip()
    if ERROR_RE.match(text):
        return text.upper()
    if REF_3D_RE.match(text):
        return "#VALUE!"  # Excel: AREAS of a 3D reference is #VALUE!
    if REF_RE.match(text):
        return 1
    if NAME_RE.match(text):
        key = text.upper()
        definition = names.get((scope, key), names.get((None, key)))
        if definition is None:
            raise Untranslatable(f"unknown name {text}")
        return count(parse("=" + definition), names, scope, depth + 1)
    raise Untranslatable(f"not a reference: {text}")


def _closes_at_end(nodes):
    """True when the '(' at nodes[0] is closed by nodes[-1] (not '(a),(b)')."""
    depth = 0
    for i, n in enumerate(nodes):
        if n == "(":
            depth += 1
        elif n == ")":
            depth -= 1
            if depth == 0 and i != len(nodes) - 1:
                return False
    return True


def _intersection(parts, names, scope, depth):
    rects = [_rect(render(p).strip()) if all(isinstance(n, str) for n in p) else None for p in parts]
    if any(r is None for r in rects):
        raise Untranslatable("intersection of computed references")
    sheet, r0, c0, r1, c1 = rects[0]
    for s, a, b, c, d in rects[1:]:
        if s != sheet:
            raise Untranslatable("intersection across sheets")
        r0, c0, r1, c1 = max(r0, a), max(c0, b), min(r1, c), min(c1, d)
    return 1 if r0 <= r1 and c0 <= c1 else "#NULL!"


def _call(call, names, scope, depth):
    args = [_strip(a) for a in call.args]
    sub = lambda a: str(count(a, names, scope, depth))  # noqa: E731
    name = call.name
    if name == "CHOOSE":
        return f"CHOOSE({render(args[0])},{','.join(sub(a) for a in args[1:])})"
    if name == "IF":
        arms = [sub(a) if a else "FALSE" for a in args[1:3]]
        return f"IF({render(args[0])},{','.join(arms)})"
    if name == "IFS":
        return "IFS(" + ",".join(render(a) if i % 2 == 0 else sub(a) for i, a in enumerate(args)) + ")"
    if name == "SWITCH":
        rest = args[1:]
        out = [render(a) if i % 2 == 0 and i + 1 < len(rest) else sub(a) for i, a in enumerate(rest)]
        return f"SWITCH({render(args[0])},{','.join(out)})"
    if name in ("IFERROR", "IFNA"):
        return f"{name}({sub(args[0])},{sub(args[1])})"
    if name == "INDEX" and _has_union(args[0]):
        # INDEX((a,b,...),,,k) picks one area; the union itself can't be written in Sheets
        n = count(args[0], names, scope, depth)
        k = render(args[3]).strip() if len(args) > 3 and args[3] else "1"
        if not isinstance(n, int) or not k.isdigit():
            raise Untranslatable("INDEX over a union with a computed area_num")
        return 1 if 1 <= int(k) <= n else "#REF!"
    if any(_has_union(a) for a in args):
        raise Untranslatable(f"{name} over a union")
    # INDEX, OFFSET, INDIRECT, XLOOKUP, ...: a single area, or the call's own error
    return f"SIGN(ROWS({call.render()}))"


def _has_union(nodes):
    """True when a parenthesised union (a,b) appears in nodes, at any depth."""
    for n in nodes:
        if isinstance(n, Call):
            if any(_has_union(a) for a in n.args):
                return True
    depth = 0
    for n in nodes:
        if n == "(":
            depth += 1
        elif n == ")":
            depth -= 1
        elif n == "," and depth > 0:
            return True
    return False


def areas(arg_text, names=None, scope=None):
    """AREAS(arg_text) as Sheets formula text, or None when it can't be worked out."""
    try:
        n = count(parse("=" + arg_text), names or {}, scope)
    except (Untranslatable, ValueError):
        return None
    return str(n)
