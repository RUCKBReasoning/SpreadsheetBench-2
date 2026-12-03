"""Which failed cells are root causes, and which only inherit a wrong value from another cell.

Optional (evaluation.py --root-failures): it reads both workbooks again and walks formula references, so normal
grading does not pay for it, and it runs after the scores are final, so it cannot change one.

A cell is wrong when its recalculated value differs from the golden's by more than PRECEDENT_TOLERANCE, graded or not:
several precedents each inside the grader's 1% can still push a sum outside it. Starting from the failed cells, a cell
whose formula equals the golden's is followed to its wrong precedents; a cell whose own formula or constant
differs is a root, because it is wrong by itself. So is a cell with the golden's formula and no wrong precedent (the
engine computed it differently). Wrong cells that depend on each other in a loop form one root (``cycle_cells``).

References are read from the formula text: INDIRECT and OFFSET targets are not followed, so a cell using them can be
reported as a root although something else caused it.
"""
import html
import re
import zipfile
from collections import defaultdict

from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

MESSAGE_LIMIT = 20  # roots spelled out in error_message; the root_failures list holds them all
PRECEDENT_TOLERANCE = 1e-6  # relative; a converged circular model keeps moving by less

_BOX = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$")
_COLUMNS = re.compile(r"^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$")
_ROWS = re.compile(r"^\$?(\d+):\$?(\d+)$")
_DEFINED_NAME = re.compile(r'<definedName\b[^>]*\bname="([^"]+)"[^>]*>(.*?)</definedName>', re.S)
_MAX = 1 << 30


def _key(sheet):
    return sheet.strip().strip("'").strip().lower()


def _xy(name):
    col, row = coordinate_from_string(name)
    return column_index_from_string(col), row


def _formula(value):
    """The formula text of a cell value, or None for a constant. Array formulas are read by their text."""
    text = getattr(value, "text", None)
    if text is not None:
        value = str(text) if str(text).startswith("=") else f"={text}"
    return value if isinstance(value, str) and value.startswith("=") else None


def _normalize(formula):
    return formula.replace(" ", "").replace("=+", "=", 1).upper()


def _references(formula, sheet, names, seen=()):
    """Yield (sheet key, min col, min row, max col, max row) for every reference in ``formula``."""
    try:
        tokens = Tokenizer(formula).items
    except Exception:
        return
    for token in tokens:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        target, ref = sheet, token.value
        if "!" in ref:
            target, ref = ref.rsplit("!", 1)
            if target.lstrip("'").startswith("["):  # another workbook
                continue
            target = _key(target.replace("''", "'"))
        if m := _BOX.match(ref):
            c1, r1 = column_index_from_string(m[1].upper()), int(m[2])
            c2, r2 = (column_index_from_string(m[3].upper()), int(m[4])) if m[3] else (c1, r1)
            yield target, min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)
        elif m := _COLUMNS.match(ref):
            yield target, column_index_from_string(m[1].upper()), 1, column_index_from_string(m[2].upper()), _MAX
        elif m := _ROWS.match(ref):
            yield target, 1, int(m[1]), _MAX, int(m[2])
        elif ref.lower() in names and ref.lower() not in seen:
            yield from _references(f"={names[ref.lower()]}", sheet, names, (*seen, ref.lower()))


def _components(graph):
    """Tarjan's strongly connected components, iteratively: a component comes after every component it points to."""
    index, low, on_stack, stack, out = {}, {}, set(), [], []
    for start in graph:
        if start in index:
            continue
        work = [(start, iter(graph[start]))]
        index[start] = low[start] = len(index)
        stack.append(start)
        on_stack.add(start)
        while work:
            node, edges = work[-1]
            for nxt in edges:
                if nxt not in index:
                    index[nxt] = low[nxt] = len(index)
                    stack.append(nxt)
                    on_stack.add(nxt)
                    work.append((nxt, iter(graph[nxt])))
                    break
                if nxt in on_stack:
                    low[node] = min(low[node], index[nxt])
            else:
                work.pop()
                if work:
                    low[work[-1][0]] = min(low[work[-1][0]], low[node])
                if low[node] == index[node]:
                    component = []
                    while True:
                        member = stack.pop()
                        on_stack.discard(member)
                        component.append(member)
                        if member == node:
                            break
                    out.append(component)
    return out


def find_roots(answer_values, output_values, answer_formulas, output_formulas, failures, compare, names=None, titles=None):
    """``*_values`` / ``*_formulas``: {sheet key: {cell: value}}. ``failures``: [{"cell": "Sheet!A1", "criterion": ...}].

    Returns the root failures, most failed cells explained first."""
    names, titles = names or {}, titles or {}
    failed = {}
    for failure in failures:
        sheet, cell = failure["cell"].rsplit("!", 1)
        failed[(_key(sheet), cell)] = failure.get("criterion")
        titles.setdefault(_key(sheet), sheet)

    wrong = {}

    def wrong_cells(sheet):
        if sheet not in wrong:
            a, b = answer_values.get(sheet, {}), output_values.get(sheet, {})
            wrong[sheet] = {_xy(c): c for c in a.keys() | b.keys()
                            if not compare(a.get(c), b.get(c), tolerance=PRECEDENT_TOLERANCE)}
        return wrong[sheet]

    def own_defect(node):
        """What makes this cell wrong by itself, or None when its formula is the golden's."""
        sheet, cell = node
        fa = answer_formulas.get(sheet, {}).get(cell)
        fo = output_formulas.get(sheet, {}).get(cell)
        ta, to = _formula(fa), _formula(fo)
        if ta is None and to is None:
            if _xy(cell) in wrong_cells(sheet):
                return "value_differs"
            return failed.get(node) or "value_differs"  # same value: failed on another rule (e.g. font colour)
        if ta is None or to is None or _normalize(ta) != _normalize(to):
            return "formula_differs"
        return None if _xy(cell) in wrong_cells(sheet) else (failed.get(node) or "formula_differs")

    def precedents(node):
        sheet, cell = node
        found = set()
        for target, c1, r1, c2, r2 in _references(_formula(output_formulas[sheet][cell]), sheet, names):
            for (col, row), name in wrong_cells(target).items():
                if c1 <= col <= c2 and r1 <= row <= r2 and (target, name) != node:
                    found.add((target, name))
        return found

    graph, defect, todo = {}, {}, list(failed)
    while todo:
        node = todo.pop()
        if node in graph:
            continue
        defect[node] = own_defect(node)
        graph[node] = sorted(precedents(node)) if defect[node] is None else []
        todo.extend(graph[node])

    components = _components(graph)
    owner = {node: i for i, component in enumerate(components) for node in component}
    source_of, reached, roots = {}, {}, []
    for i, component in enumerate(components):
        upstream = {owner[n] for node in component for n in graph[node]} - {i}
        if upstream:
            reached[i] = 0
            for j in upstream:
                reached[i] |= reached[j]
            continue
        reached[i] = 1 << len(roots)
        source_of[len(roots)] = i
        roots.append(component)

    explains = defaultdict(int)
    for node in failed:
        mask, bit = reached[owner[node]], 0
        while mask:
            if mask & 1:
                explains[bit] += 1
            mask >>= 1
            bit += 1

    out = []
    for bit, component in enumerate(roots):
        component = sorted(component, key=lambda n: (n[0], _xy(n[1])[1], _xy(n[1])[0]))
        sheet, cell = component[0]
        label = lambda n: f"{titles.get(n[0], n[0])}!{n[1]}"  # noqa: E731
        root = {
            "cell": label(component[0]),
            "kind": defect[component[0]] or ("circular" if len(component) > 1 else "computed_differently"),
            "explains": explains[bit],
            "answer": _plain(answer_values.get(sheet, {}).get(cell)),
            "output": _plain(output_values.get(sheet, {}).get(cell)),
            "formula_answer": _plain(answer_formulas.get(sheet, {}).get(cell)),
            "formula_output": _plain(output_formulas.get(sheet, {}).get(cell)),
        }
        if len(component) > 1:
            root["cycle_cells"] = [label(n) for n in component]
        out.append(root)
    out.sort(key=lambda r: -r["explains"])
    return out


def _plain(value):
    return value if value is None or isinstance(value, (bool, int, float, str)) else str(getattr(value, "text", value))


def _values(book):
    return {_key(name): book[name]._values for name in book.sheetnames}


def _defined_names(path):
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
    except (OSError, KeyError, zipfile.BadZipFile):
        return {}
    return {name.lower(): html.unescape(text) for name, text in _DEFINED_NAME.findall(xml)}


def root_failures(gt_file, proc_file, failures, compare, book):
    """find_roots on two workbooks; ``book`` reads one as evaluation.py's _ValuesBook does."""
    answer_formulas, output_formulas = book(gt_file), book(proc_file)
    titles = {_key(name): name.strip() for name in answer_formulas.sheetnames}
    return find_roots(_values(book(gt_file, data_only=True)), _values(book(proc_file, data_only=True)),
                      _values(answer_formulas), _values(output_formulas), failures, compare,
                      _defined_names(proc_file), titles)


def summary(roots, failed_count):
    """One line for error_message: every root up to MESSAGE_LIMIT."""
    parts = [f"{r['cell']} ({r['kind'].replace('_', ' ')}, explains {r['explains']}): "
             f"answer={r['answer']}, output={r['output']}" for r in roots[:MESSAGE_LIMIT]]
    more = f"; and {len(roots) - MESSAGE_LIMIT} more in root_failures" if len(roots) > MESSAGE_LIMIT else ""
    return f"{len(roots)} root failure(s) behind {failed_count} failed cell(s): " + "; ".join(parts) + more
