"""Fold ISOMITTED: whether a LAMBDA argument was omitted is fixed by the text of each call.

Sheets' LAMBDA has no optional parameters and no ISOMITTED, so every ISOMITTED(p) becomes
TRUE or FALSE where the LAMBDA is called. Excel's behaviour (desktop Excel,
scripts/lambda_probe.py, 2026-10-30):
- f(1,) omits the second argument. ISOMITTED is TRUE, and the parameter's value acts like
  a blank cell: 0 in arithmetic, "" in text, ISBLANK TRUE.
- A bracketed parameter, LAMBDA(x,[y],...), is stored as _xlop.y and may be left out
  entirely: f(1). Leaving out a parameter that isn't bracketed is #VALUE!.
- A blank cell or "" passed as the argument is not omitted.
- MAP, REDUCE, SCAN, BYROW, BYCOL and MAKEARRAY always pass every argument (FALSE).
- ISOMITTED outside any LAMBDA is FALSE.

Google's import (lambda_probe.py) keeps LAMBDA formulas, wrapped in
ARRAY_CONSTRAIN(ARRAYFORMULA(...)). It drops _xlfn. but keeps parameter names as stored:
_xlpm.x, and _xlop.y for [y] although the body says _xlpm.y. Defined-name LAMBDAs become
Sheets named functions, which still call ISOMITTED (#NAME?). Sheets passes an empty
argument, f(1,), as a blank, like Excel. So a rewrite keeps every name as written, turns
_xlop. into _xlpm. so the parameter matches its uses, and strips only the _xlfn./_xlws.
storage prefixes of an inlined definition.

Covered: immediately invoked LAMBDAs, LAMBDAs bound by LET and called by that name, and
defined-name LAMBDAs, which are inlined at each call because folding needs that call's
arguments. A LET-bound LAMBDA's own definition is folded as if a helper called it (all
FALSE), since its named calls are inlined. Left as they are, and reported: a recursive
defined name, a LAMBDA called with the wrong number of arguments, and a LAMBDA passed
anywhere other than a helper.
"""

import re

from .formula import Call, parse, render

HELPERS = {"MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY"}
PARAM_RE = re.compile(r"^(_xlop\.|_xlpm\.)?([A-Za-z_\\][\w.]*)$", re.I)
LOCAL_PREFIX = re.compile(r"\b_xl(?:pm|op)\.", re.I)
STORAGE_PREFIX = re.compile(r"\b_xl(?:fn|ws)\.", re.I)
OPTIONAL_PARAM = re.compile(r"^\s*_xlop\.", re.I)
# What an omitted argument is passed as in Sheets: an empty argument, f(1,), which Sheets
# treats as a blank. The candidates are checked in scripts/lambda_probe.py (TRIES).
OMITTED = ""


class _Skip(Exception):
    pass


def _strip(nodes):
    nodes = list(nodes)
    while nodes and isinstance(nodes[0], str) and not nodes[0].strip():
        nodes.pop(0)
    while nodes and isinstance(nodes[-1], str) and not nodes[-1].strip():
        nodes.pop()
    return nodes


def _local(text):
    """A parameter or LET name, upper-cased without _xlpm./_xlop."""
    return LOCAL_PREFIX.sub("", text.strip()).upper()


def _lambda(nodes):
    """The LAMBDA Call a node list consists of, or None."""
    nodes = _strip(nodes)
    if len(nodes) == 1 and isinstance(nodes[0], Call) and nodes[0].name == "LAMBDA":
        return nodes[0]
    return None


def _params(lam):
    """[(NAME, optional)] for a LAMBDA call; raises _Skip on anything else."""
    out = []
    for a in lam.args[:-1]:
        m = PARAM_RE.match(render(a).strip())
        if not m:
            raise _Skip(f"parameter {render(a)!r}")
        out.append((m.group(2).upper(), (m.group(1) or "").lower() == "_xlop."))
    return out


def _isomitted(nodes):
    """Every ISOMITTED call in a node list."""
    for n in nodes:
        if isinstance(n, Call):
            if n.name == "ISOMITTED":
                yield n
            for a in n.args:
                yield from _isomitted(a)


def _uses(lam):
    return lam is not None and any(True for _ in _isomitted(lam.args[-1]))


def _copy(call, args):
    new = Call(call.raw)
    new.args = args
    return new


def _bound(call):
    """Names a LAMBDA or LET call binds, which shadow outer parameters inside it."""
    if call.name == "LAMBDA":
        return {_local(render(a)) for a in call.args[:-1]}
    if call.name == "LET":
        return {_local(render(a)) for a in call.args[:-1:2]}
    return set()


def _fold(nodes, omitted):
    """Replace ISOMITTED(p) for p in omitted ({NAME: bool}), respecting shadowing."""
    out = []
    for n in nodes:
        if not isinstance(n, Call):
            out.append(n)
        elif n.name == "ISOMITTED" and len(n.args) == 1 and _local(render(n.args[0])) in omitted:
            out.append("TRUE" if omitted[_local(render(n.args[0]))] else "FALSE")
        else:
            inner = {k: v for k, v in omitted.items() if k not in _bound(n)}
            out.append(_copy(n, [_fold(a, inner) for a in n.args]))
    return out


def _param_texts(lam):
    """The parameters as written, with _xlop.y as _xlpm.y (the name the body uses)."""
    return [OPTIONAL_PARAM.sub("_xlpm.", render(a).strip()) for a in lam.args[:-1]]


def _all_supplied(lam):
    """lam with every ISOMITTED of its own parameters FALSE, as a helper function calls it."""
    body = _fold(lam.args[-1], {p: False for p, _ in _params(lam)})
    return _copy(lam, [[p] for p in _param_texts(lam)] + [body])


def _split_args(tokens):
    """Node lists between the parentheses of an invocation, split at top-level commas."""
    args, cur, depth = [], [], 0
    for t in tokens:
        if t in ("(", "{"):
            depth += 1
        elif t in (")", "}"):
            depth -= 1
        if depth == 0 and t == ",":
            args.append(cur)
            cur = []
        else:
            cur.append(t)
    args.append(cur)
    return [] if len(args) == 1 and not _strip(args[0]) else args


def _invoke(lam, args):
    """Text of LAMBDA lam called with args (node lists; empty = omitted), ISOMITTED folded."""
    params = _params(lam)
    if len(args) > len(params):
        raise _Skip("more arguments than parameters")  # #VALUE! in Excel
    if any(not optional for _, optional in params[len(args):]):
        raise _Skip("a required parameter left out")  # #VALUE! in Excel
    supplied = [bool(_strip(a)) for a in args] + [False] * (len(params) - len(args))
    body = _fold(lam.args[-1], {name: not s for (name, _), s in zip(params, supplied)})
    passed = [render(_strip(a)) if s else OMITTED for a, s in zip(args + [[]] * len(params), supplied)]
    text = f"LAMBDA({','.join(_param_texts(lam) + [render(body)])})({','.join(passed)})"
    return STORAGE_PREFIX.sub("", text)


class Folder:
    def __init__(self, names=None, scope=None):
        self.names = names or {}
        self.scope = scope
        self.done = 0
        self.skipped = 0  # defined-name calls that couldn't be inlined (their ISOMITTED isn't in the formula)
        self.inlining = set()

    def defined_lambda(self, name):
        """The LAMBDA Call a defined name stands for (sheet scope first), or None."""
        for key in ((self.scope, name), (None, name)):
            if key in self.names:
                try:
                    return _lambda(parse("=" + self.names[key]))
                except ValueError:
                    return None
        return None

    def nodes(self, nodes, lets, in_lambda):
        """Rewrite a node list. lets: {NAME: LAMBDA Call} bound by enclosing LETs."""
        out, i = [], 0
        while i < len(nodes):
            n = nodes[i]
            if isinstance(n, Call) and n.name == "LAMBDA" and nodes[i + 1:i + 2] == ["("]:
                # LAMBDA(...)(args): an immediate invocation; its arguments follow as raw tokens
                depth, j = 0, i + 1
                for j in range(i + 1, len(nodes)):
                    depth += nodes[j] in ("(", "{")
                    depth -= nodes[j] in (")", "}")
                    if depth == 0:
                        break
                lam = self.call(n, lets, in_lambda)
                if depth == 0 and _uses(lam):
                    args = [self.nodes(a, lets, in_lambda) for a in _split_args(nodes[i + 2:j])]
                    try:
                        out.append(_invoke(lam, args))
                        self.done += 1
                        i = j + 1
                        continue
                    except _Skip:
                        pass
                out.append(lam)
            elif isinstance(n, Call):
                out.append(self.call(n, lets, in_lambda))
            else:
                out.append(n)
            i += 1
        return out

    def call(self, n, lets, in_lambda):
        name = n.name
        if name == "ISOMITTED" and not in_lambda:
            self.done += 1
            return "FALSE"
        if name == "LAMBDA":
            inner = {k: v for k, v in lets.items() if k not in _bound(n)}
            return _copy(n, [self.nodes(a, inner, True) for a in n.args])
        if name == "LET":
            args, scope = [], dict(lets)
            for k, a in enumerate(n.args):
                new = self.nodes(a, scope, in_lambda)
                if k % 2 == 1 and k < len(n.args) - 1:  # a bound value
                    key = _local(render(n.args[k - 1]))
                    lam = _lambda(new)
                    scope.pop(key, None)
                    if _uses(lam):
                        try:
                            new = [_all_supplied(lam)]
                            scope[key] = lam
                            self.done += 1
                        except _Skip:
                            pass
                args.append(new)
            return _copy(n, args)
        args = [self.nodes(a, lets, in_lambda) for a in n.args]
        if name in HELPERS:
            for k, a in enumerate(args):
                lam = _lambda(a)
                if _uses(lam):
                    try:
                        args[k] = [_all_supplied(lam)]
                        self.done += 1
                    except _Skip:
                        pass
            return _copy(n, args)
        local = _local(n.raw)
        if local in lets:  # a LET-bound LAMBDA called by name
            try:
                text = _invoke(lets[local], args)
            except _Skip:
                return _copy(n, args)
            self.done += 1
            return text
        if not LOCAL_PREFIX.search(n.raw) and name not in self.inlining:
            lam = self.defined_lambda(name)
            if _uses(lam):
                self.inlining.add(name)
                before = self.done
                try:
                    # The definition can call other defined LAMBDAs: fold those too.
                    lam = _lambda(self.nodes([lam], {}, False))
                    if name in self.inlining_hits(lam):
                        raise _Skip("recursive")
                    self.done += 1
                    return _invoke(lam, args)
                except _Skip:
                    self.done = before
                    self.skipped += 1
                finally:
                    self.inlining.discard(name)
        return _copy(n, args)

    @staticmethod
    def inlining_hits(lam):
        """Function names a LAMBDA still calls."""
        def walk(nodes):
            for x in nodes:
                if isinstance(x, Call):
                    yield x.name
                    for a in x.args:
                        yield from walk(a)
        return {name for a in lam.args for name in walk(a)}


def fold_isomitted(nodes, names=None, scope=None):
    """(new nodes, folded, left) for a parsed formula. left counts the ISOMITTED calls and
    defined-name calls that couldn't be folded; they stay as they are."""
    f = Folder(names, scope)
    new = f.nodes(nodes, {}, False)
    return new, f.done, sum(1 for _ in _isomitted(new)) + f.skipped
