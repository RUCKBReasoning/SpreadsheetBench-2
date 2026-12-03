"""Excel GROUPBY and PIVOTBY as one native Google Sheets formula.

Sheets has neither function, but it has LET, MAP, MAKEARRAY, SORT, UNIQUE and FILTER, so
each call is rewritten into an ARRAYFORMULA(LET(...)) that Sheets computes live. One
generator serves both: GROUPBY is a PIVOTBY without column fields.

How Excel lays the result out, fitted against desktop Excel (library/tests/groupby_oracle.py)
and checked in Sheets (groupby_live.py):
- Keys group case-insensitively and show their first spelling; they sort numbers < text
  < logicals, blank keys last in either direction (shown as 0).
- total_depth 1 adds a "Total" row, 2 also subtotals per parent ("Grand Total" then);
  negative puts them above. A depth beyond the number of fields is #VALUE!.
- sort_order sorts level by level: a field index orders that level, a value index orders
  every level by its group's aggregate (PIVOTBY: the row or column total). Arrays may only
  name fields.
- field_headers 0-3; omitted, the first row is a header when the first value is text and
  the rest are not, all-text is no header, and a mix is #VALUE!.
- filter_array dropping every row is #VALUE!; a PIVOTBY cell with no rows is empty.
- PIVOTBY with several values columns and one function leaves the Total column empty.
Named functions (SUM, ...) and LAMBDAs are supported; anything else is left as it is.
"""

import re

from .formula import Call, parse, render

AGG = {
    "SUM": "SUM({x})", "AVERAGE": "AVERAGE({x})", "MEDIAN": "MEDIAN({x})", "MAX": "MAX({x})",
    "MIN": "MIN({x})", "PRODUCT": "PRODUCT({x})", "COUNT": "COUNT({x})", "COUNTA": "COUNTA({x})",
    "STDEV.S": "STDEV.S({x})", "STDEV.P": "STDEV.P({x})", "VAR.S": "VAR.S({x})", "VAR.P": "VAR.P({x})",
    "STDEV": "STDEV({x})", "STDEVP": "STDEVP({x})", "VAR": "VAR({x})", "VARP": "VARP({x})",
    "MODE.SNGL": "MODE.SNGL({x})", "MODE": "MODE({x})",
    "CONCAT": 'TEXTJOIN("",FALSE,{x})', "ARRAYTOTEXT": 'TEXTJOIN(", ",FALSE,{x})',
    "PERCENTOF": "SUM({x})/SUM({a})",
}
PREFIX_RE = re.compile(r"\b_xl(?:fn|eta|pm|ws)\.", re.I)
SHEET = r"(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)"
RANGE_RE = re.compile(rf"^(?:{SHEET}!)?\$?([A-Z]{{1,3}})\$?\d+:\$?([A-Z]{{1,3}})\$?\d+$", re.I)
COLS_RE = re.compile(rf"^(?:{SHEET}!)?\$?([A-Z]{{1,3}}):\$?([A-Z]{{1,3}})$", re.I)
CELL_RE = re.compile(rf"^(?:{SHEET}!)?\$?[A-Z]{{1,3}}\$?\d+$", re.I)
ERR = "#VALUE!"


class Unsupported(Exception):
    pass


# ---------------------------------------------------------------- arguments

def _nodes(text):
    nodes = parse("=" + text)
    while nodes and isinstance(nodes[0], str) and not nodes[0].strip():
        nodes.pop(0)
    while nodes and isinstance(nodes[-1], str) and not nodes[-1].strip():
        nodes.pop()
    return nodes


def _col(s):
    n = 0
    for ch in s.upper():
        n = n * 26 + ord(ch) - 64
    return n


def ncols(text, names, scope):
    """Column count of a reference argument, worked out from its text."""
    t = text.strip()
    for rx in (RANGE_RE, COLS_RE):
        m = rx.match(t)
        if m:
            return abs(_col(m.group(2)) - _col(m.group(1))) + 1
    if CELL_RE.match(t):
        return 1
    key = t.upper()
    definition = names.get((scope, key), names.get((None, key)))
    if definition is not None and definition != text:
        return ncols(definition, names, scope)
    raise Unsupported(f"can't tell how many columns {text!r} has")


def _ints(text, default):
    """A literal int or {a,b} array argument; default when omitted."""
    t = (text or "").strip()
    if not t:
        return default
    if re.fullmatch(r"[+-]?\d+", t):
        return int(t)
    m = re.fullmatch(r"\{\s*([+-]?\d+(?:\s*[,;]\s*[+-]?\d+)*)\s*\}", t)
    if m:
        return [int(x) for x in re.split(r"\s*[,;]\s*", m.group(1))]
    raise Unsupported(f"option {text!r} isn't a literal")


def _one_function(nodes):
    """(label, template) for a named function or a LAMBDA."""
    if len(nodes) == 1 and isinstance(nodes[0], str):
        name = PREFIX_RE.sub("", nodes[0].strip()).upper()
        if name in AGG:
            return name, AGG[name]
    if len(nodes) == 1 and isinstance(nodes[0], Call) and nodes[0].name == "LAMBDA":
        params = len(nodes[0].args) - 1
        text = PREFIX_RE.sub("", nodes[0].render())
        if params == 1:
            return None, f"{text}({{x}})"
        if params == 2:
            return None, f"{text}({{x}},{{a}})"
    raise Unsupported(f"function argument {render(nodes)!r}")


def functions(text):
    """([(label, template)], orientation) for the function argument; 'h'/'v' for HSTACK/VSTACK."""
    nodes = _nodes(text)
    if len(nodes) == 1 and isinstance(nodes[0], Call) and nodes[0].name in ("HSTACK", "VSTACK"):
        fns = [_one_function(_nodes(render(a))) for a in nodes[0].args]
        if any(label is None for label, _ in fns):
            raise Unsupported("a LAMBDA inside HSTACK/VSTACK")  # Excel's header label for it is unknown
        return fns, "h" if nodes[0].name == "HSTACK" else "v"
    return [_one_function(nodes)], None


# ---------------------------------------------------------------- formula text

def _tok(x):
    """Grouping id of a key: case-folded text, kept apart from numbers and logicals."""
    return (f'IF(ISNUMBER({x}),"n"&{x},IF(ISLOGICAL({x}),"b"&{x},'
            f'IF(ISTEXT({x}),"t"&LOWER({x}),IF({x}="","e","x"&{x}))))')


def _rank(x, asc):
    return f"IF(ISNUMBER({x}),0,IF(ISTEXT({x}),1,IF(ISLOGICAL({x}),2,{3 if asc else -1})))"


def _sortval(x):
    return f"IF(ISTEXT({x}),LOWER({x}),{x})"


def _disp(x):
    return f"IF(ISBLANK({x}),0,{x})"


def _lit(s):
    return '"' + s.replace('"', '""') + '"'


class _Let:
    def __init__(self):
        self.items = []

    def __call__(self, name, expr):
        self.items.append((name, expr))
        return name

    def render(self, body):
        return "ARRAYFORMULA(LET(" + "".join(f"{n},{e}," for n, e in self.items) + body + "))"


class _Axis:
    """Rows (or PIVOTBY columns): ids per level, then the output items in order."""

    def __init__(self, let, p, data, n, depth, table):
        self.p, self.n, self.depth, self.table = p, n, depth, table
        self.k = [let(f"gb_{p}k{i}", data if n == 1 else f"CHOOSECOLS({data},{i})") for i in range(1, n + 1)]
        self.ids = [None]
        for i in range(1, n + 1):
            tok = _tok(self.k[i - 1])
            self.ids.append(let(f"gb_{p}i{i}", tok if i == 1 else f"{self.ids[i - 1]}&CHAR(1)&{tok}"))
        self.ids[0] = let(f"gb_{p}i0", f'MAP({self.ids[1]},LAMBDA(z,""))')
        self.levels = [n] if table else sorted(set(range(1, abs(depth))) | {n})
        self.label = "Grand Total" if abs(depth) >= 2 else "Total"

    def items(self, let, sort_keys):
        """Output items in order as three arrays: group id, first data row, level (0 = total).
        LET names are case-insensitive in Sheets, hence the distinct words."""
        p, us, ps, ls = self.p, [], [], []
        for L in self.levels:
            u = let(f"gb_{p}grp{L}", f"UNIQUE({self.ids[L]})")
            us.append(u)
            ps.append(let(f"gb_{p}first{L}", f"MAP({u},LAMBDA(u,XMATCH(u,{self.ids[L]})))"))
            ls.append(let(f"gb_{p}lvl{L}", f"MAP({u},LAMBDA(u,{L}))"))
        stack = lambda xs: xs[0] if len(xs) == 1 else f"VSTACK({','.join(xs)})"  # noqa: E731
        U0, P0, L0 = (let(f"gb_{p}all_{x}", stack(v)) for x, v in (("id", us), ("row", ps), ("lvl", ls)))
        keys = sort_keys(self, P0, L0)
        order = let(f"gb_{p}order", f"SORT(SEQUENCE(ROWS({P0}))," + ",".join(f"{k},{a}" for k, a in keys) + ")")
        U1, P1, L1 = (let(f"gb_{p}sorted_{x}", f"CHOOSEROWS({v},{order})")
                      for x, v in (("id", U0), ("row", P0), ("lvl", L0)))
        if self.depth == 0:
            self.U, self.P, self.L = U1, P1, L1
            return
        top = self.depth < 0
        cat = lambda v, t: f"VSTACK({t},{v})" if top else f"VSTACK({v},{t})"  # noqa: E731
        self.U = let(f"gb_{p}item_id", cat(U1, '""'))
        self.P = let(f"gb_{p}item_row", cat(P1, "1"))
        self.L = let(f"gb_{p}item_lvl", cat(L1, "0"))

    def key(self, data, p, j):
        """Key j of the item whose first data row is p, spelled as its level-j group first appears."""
        ids = f"CHOOSE({j},{','.join(self.ids[1:])})"
        return _disp(f"INDEX({data},XMATCH(INDEX({ids},{p}),{ids}),{j})")

    def level_ids(self, level):
        return f"CHOOSE({level}+1,{','.join(self.ids)})"


def _sort_plan(spec, n, nvalues):
    """Excel sort_order → ({level: asc}, (value index, asc) or None); None plan = #VALUE!."""
    spec = [] if spec is None else spec if isinstance(spec, list) else [spec]
    if any(s == 0 or abs(s) > n + nvalues for s in spec):
        return None
    if len(spec) > 1 and any(abs(s) > n for s in spec):
        return None
    fields = {abs(s): s > 0 for s in spec if abs(s) <= n}
    value = next(((abs(s) - n - 1, s > 0) for s in spec if abs(s) > n), None)
    return spec, fields, value


def build(kind, args, names=None, scope=None):
    """GROUPBY/PIVOTBY call arguments (rendered text) → native Sheets formula text, or raise Unsupported."""
    names = names or {}
    a = lambda i: args[i].strip() if i < len(args) and args[i].strip() else None  # noqa: E731
    pivot = kind == "PIVOTBY"
    if pivot:
        rf, cf, vf, fn = a(0), a(1), a(2), a(3)
        hdr, rdepth, rsort, cdepth, csort, filt, relto = (a(4), a(5), a(6), a(7), a(8), a(9), a(10))
        rel = None
    else:
        rf, vf, fn = a(0), a(1), a(2)
        hdr, rdepth, rsort, filt, rel = a(3), a(4), a(5), a(6), a(7)
        cf = cdepth = csort = relto = None
    if not (rf and vf and fn and (cf or not pivot)):
        raise Unsupported("missing required argument")

    fns, orient = functions(fn)
    nf = ncols(rf, names, scope)
    nc = ncols(cf, names, scope) if pivot else 0
    m = ncols(vf, names, scope)
    k = len(fns)
    headers = _ints(hdr, None)
    rdepth, cdepth = _ints(rdepth, 1), _ints(cdepth, 1)
    rel, relto = _ints(rel, 0), _ints(relto, 0)
    if any(isinstance(x, list) for x in (headers, rdepth, cdepth, rel, relto)):
        raise Unsupported("array where Excel takes a single option")
    if headers not in (None, 0, 1, 2, 3) or abs(rdepth) > nf or (pivot and abs(cdepth) > nc) \
            or (rel == 1 and abs(rdepth) >= 2) or rel not in (0, 1) or relto not in (0, 1, 2, 3, 4):
        return ERR

    # (value column, function) per output column; VSTACK puts the functions on rows instead
    if orient == "v":
        if m > 1:
            raise Unsupported("VSTACK of functions over several values columns")
        combos = [(1, None)]
    elif k == 1:
        combos = [(c, 0) for c in range(1, m + 1)]
    elif m == 1:
        combos = [(1, f) for f in range(k)]
    elif m == k:
        combos = [(c, c - 1) for c in range(1, m + 1)]
    else:
        raise Unsupported(f"{k} functions over {m} values columns")
    T, kv = len(combos), k if orient == "v" else 1

    rplan = _sort_plan(_ints(rsort, None), nf, T)
    cplan = _sort_plan(_ints(csort, None), nc, T) if pivot else ([], {}, None)
    if rplan is None or cplan is None:
        return ERR

    let = _Let()
    rf0, vf0 = let("gb_rf0", rf), let("gb_vf0", vf)
    cf0 = let("gb_cf0", cf) if pivot else None
    ff0 = let("gb_ff0", filt) if filt else None

    # header row: dropped when field_headers says so, or detected from the values
    if headers is None:
        let("gb_rest", f"CHOOSEROWS({vf0},SEQUENCE(ROWS({vf0})-1,1,2))")
        drop = let("gb_d", f'IF(ISTEXT(INDEX({vf0},1,1)),IF(SUM(--ISTEXT(gb_rest))=0,1,'
                           f'IF(SUM(--ISNUMBER(gb_rest))+SUM(--ISLOGICAL(gb_rest))=0,0,{ERR})),0)')
    else:
        drop = "1" if headers in (1, 3) else None
    body = lambda x: f"CHOOSEROWS({x},SEQUENCE(ROWS({x})-{drop},1,1+{drop}))" if drop else x  # noqa: E731
    r1, v1 = body(rf0), body(vf0)
    c1 = body(cf0) if pivot else None
    if filt:
        inc = let("gb_inc", f"IF({body(ff0)},TRUE,FALSE)")
        let("gb_n", f"SUM(--{inc})")
        R, V = let("gb_r", f"FILTER({r1},{inc})"), let("gb_v", f"FILTER({v1},{inc})")
        C = let("gb_c", f"FILTER({c1},{inc})") if pivot else None
    else:
        R, V = let("gb_r", r1), let("gb_v", v1)
        C = let("gb_c", c1) if pivot else None

    rows = _Axis(let, "r", R, nf, rdepth, rel == 1)
    cols = _Axis(let, "c", C, nc, cdepth, False) if pivot else None

    def agg(t, x, den):
        """Function of output column t applied to x (den: PERCENTOF's denominator values)."""
        f = combos[t][1]
        return fns[f or 0][1].replace("{x}", x).replace("{a}", den)

    def col_of(t):
        return f"CHOOSECOLS({V},{combos[t][0]})"

    def sort_keys(axis, plan, P0, L0):
        """Sort columns for an axis's items: [(array, asc)], Excel's level-by-level order."""
        spec, fields, value = plan

        def per_item(level, expr):  # expr uses p (first data row); 0 for items above this level
            return f"MAP({P0},{L0},LAMBDA(p,l,IF(l>={level},{expr},0)))"

        keys = []
        for i in range(1, axis.n + 1):
            if not axis.table and abs(axis.depth) >= 2 and i > 1:
                keys.append((f"MAP({L0},LAMBDA(l,IF(l>={i},0,{1 if axis.depth > 0 else -1})))", "TRUE"))
            if value is not None and not axis.table:
                t, asc = value
                own = f"FILTER({col_of(t)},{axis.ids[i]}=INDEX({axis.ids[i]},p))"
                keys.append((per_item(i, agg(t, own, col_of(t))), "TRUE" if asc else "FALSE"))
            asc = True if value is not None else fields.get(i, True)
            x = f"INDEX({axis.k[i - 1]},p)"
            keys.append((per_item(i, _rank(x, asc)), "TRUE" if asc else "FALSE"))
            keys.append((per_item(i, _sortval(x)), "TRUE" if asc else "FALSE"))
        if axis.table:  # flat: the listed keys first, then the rest ascending
            flat = []
            for s in spec:
                asc = s > 0
                if abs(s) > axis.n:
                    t = abs(s) - axis.n - 1
                    own = f"FILTER({col_of(t)},{axis.ids[axis.n]}=INDEX({axis.ids[axis.n]},p))"
                    flat.append((per_item(axis.n, agg(t, own, col_of(t))), "TRUE" if asc else "FALSE"))
                else:
                    x = f"INDEX({axis.k[abs(s) - 1]},p)"
                    flat += [(per_item(1, _rank(x, asc)), "TRUE" if asc else "FALSE"),
                             (per_item(1, _sortval(x)), "TRUE" if asc else "FALSE")]
            keys = flat + keys
        return keys

    for axis, plan in ((rows, rplan), (cols, cplan)):
        if axis is not None:
            axis.items(let, lambda ax, P0, L0, plan=plan: sort_keys(ax, plan, P0, L0))

    # ---- cells
    nR = f"ROWS({rows.P})*{kv}" if kv > 1 else f"ROWS({rows.P})"
    nC = f"ROWS({cols.P})*{T}" if pivot else str(T)
    q = [f"q_r,INT((i-1)/{kv})+1", f"q_rl,INDEX({rows.L},q_r)", f"q_mr,{rows.level_ids('q_rl')}=INDEX({rows.U},q_r)"]
    if kv > 1:
        q.append(f"q_f,MOD(i-1,{kv})+1")
    q.append(f"q_t,MOD(j-1,{T})+1")
    conds = "q_mr"
    if pivot:
        q += [f"q_c,INT((j-1)/{T})+1", f"q_cl,INDEX({cols.L},q_c)", f"q_mc,{cols.level_ids('q_cl')}=INDEX({cols.U},q_c)"]
        conds = "q_mr,q_mc"

    def den(t):
        col = col_of(t)
        if not pivot:
            return col
        if relto == 0:
            return f"FILTER({col},q_mc)"
        if relto == 1:
            return f"FILTER({col},q_mr)"
        if relto == 2:
            return col
        if relto == 3:
            lvl = "MAX(q_cl-1,0)"
            return f"FILTER({col},q_mr,{cols.level_ids(lvl)}=INDEX({cols.level_ids(lvl)},INDEX({cols.P},q_c)))"
        lvl = "MAX(q_rl-1,0)"
        return f"FILTER({col},q_mc,{rows.level_ids(lvl)}=INDEX({rows.level_ids(lvl)},INDEX({rows.P},q_r)))"

    def value_of(t, f=None):
        c, f0 = combos[t]
        tmpl = fns[f if f is not None else (f0 or 0)][1]
        return tmpl.replace("{x}", f"FILTER({col_of(t)},{conds})").replace("{a}", den(t))

    def chain(var, exprs):
        out = exprs[-1]
        for idx in range(len(exprs) - 1, 0, -1):
            out = f"IF({var}={idx},{exprs[idx - 1]},{out})"
        return out

    if kv > 1:
        val = chain("q_f", [value_of(0, f) for f in range(k)])
    else:
        val = chain("q_t", [value_of(t) for t in range(T)])
    if pivot:
        val = f'IF(SUM(--({"q_mr"})*({"q_mc"}))=0,"",{val})'
        if orient is None and m > 1:  # Excel leaves the Total column empty here
            val = f'IF(q_cl=0,"",{val})'
    cells = let("gb_cells", f"MAKEARRAY({nR},{nC},LAMBDA(i,j,LET({','.join(q)},{val})))")

    # ---- row keys (+ the function label column for VSTACK)
    width = nf + (1 if kv > 1 else 0)
    labels = [label for label, _ in fns]
    fnlabel = f"CHOOSE(MOD(i-1,{kv})+1,{','.join(_lit(x) for x in labels)})" if kv > 1 else '""'
    rowkeys = let("gb_keys", f"MAKEARRAY({nR},{width},LAMBDA(i,j,LET(q_r,INT((i-1)/{kv})+1,"
                             f"q_l,INDEX({rows.L},q_r),q_p,INDEX({rows.P},q_r),"
                             f"IF(j>{nf},{fnlabel},IF(q_l=0,IF(j=1,{_lit(rows.label)},\"\"),"
                             f"IF(j<=q_l,{rows.key(R, 'q_p', 'j')},\"\"))))))")
    blank = lambda h: f'MAKEARRAY({h},{width},LAMBDA(i,j,""))'  # noqa: E731

    def name_of(src, j):
        return f"INDEX({src},1,{j})"

    header_rows = []
    if pivot:
        if headers in (2, 3):
            cname = (lambda j: name_of(cf0, j)) if headers == 3 else (lambda j: _lit(f"Column Field {j}"))
            header_rows.append(f"HSTACK({blank(1)},MAKEARRAY(1,{nC},LAMBDA(i,j,IF(j<={nc},"
                               f"CHOOSE(j,{','.join(cname(j) for j in range(1, nc + 1))}),\"\"))))")
        ckeys = (f"MAKEARRAY({nc},{nC},LAMBDA(i,j,LET(q_c,INT((j-1)/{T})+1,q_l,INDEX({cols.L},q_c),"
                 f"q_p,INDEX({cols.P},q_c),IF(q_l=0,IF(i=1,{_lit(cols.label)},\"\"),"
                 f"IF(i<=q_l,{cols.key(C, 'q_p', 'i')},\"\")))))")
        header_rows.append(f"HSTACK({blank(nc)},{ckeys})")
    if orient == "h" and k > 1:
        fnrow = f"MAKEARRAY(1,{nC},LAMBDA(i,j,CHOOSE(MOD(j-1,{T})+1,{','.join(_lit(labels[f]) for _, f in combos)})))"
        header_rows.append(f"HSTACK({blank(1)},{fnrow})")
    if headers in (2, 3):
        rname = (lambda j: name_of(rf0, j)) if headers == 3 else (lambda j: _lit(f"Row Field {j}"))
        vname = (lambda c: name_of(vf0, c)) if headers == 3 else (lambda c: _lit(f"Value {c}"))
        keyhdr = [rname(j) for j in range(1, nf + 1)] + (['""'] if kv > 1 else [])
        vals = f"MAKEARRAY(1,{nC},LAMBDA(i,j,CHOOSE(MOD(j-1,{T})+1,{','.join(vname(c) for c, _ in combos)})))"
        header_rows.append(f"HSTACK({','.join(keyhdr)},{vals})")
    out = f"HSTACK({rowkeys},{cells})"
    if header_rows:
        out = f"VSTACK({','.join(header_rows)},{out})"
    if filt:
        out = f"IF(gb_n=0,{ERR},{out})"
    if headers is None:  # a text header over mixed values: the whole result is the error
        out = f"IF(ISERROR(gb_d),{ERR},{out})"
    return let.render(out)
