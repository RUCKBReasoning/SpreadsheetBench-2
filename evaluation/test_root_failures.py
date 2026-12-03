"""Run: python evaluation/test_root_failures.py"""
from root_failures import find_roots


def compare(a, b, tolerance=0.01):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= tolerance * max(abs(a), abs(b), 1e-12)
    return a == b


def roots(answer, output, failed, names=None, criterion=None):
    """answer/output: {cell or 'sheet!cell': (value, formula)}; plain sheet is 's'."""
    def split(cells, i):
        out = {}
        for ref, cell in cells.items():
            sheet, name = ref.rsplit("!", 1) if "!" in ref else ("s", ref)
            if cell[i] is not None:
                out.setdefault(sheet, {})[name] = cell[i]
        return out
    failures = [{"cell": f if "!" in f else f"s!{f}", "criterion": criterion} for f in failed]
    return find_roots(split(answer, 0), split(output, 0), split(answer, 1), split(output, 1), failures, compare, names)


# A wrong constant and the two cells downstream of it: one root, explaining all three.
gold = {"A1": (1, 1), "B1": (2, "=A1*2"), "C1": (3, "=B1+1")}
got = {"A1": (5, 5), "B1": (10, "=A1*2"), "C1": (11, "=B1+1")}
r = roots(gold, got, ["A1", "B1", "C1"])
assert [(x["cell"], x["kind"], x["explains"]) for x in r] == [("s!A1", "value_differs", 3)]
# The root can be an ungraded cell: only C1 failed, and the walk still reaches A1.
r = roots(gold, got, ["C1"])
assert [(x["cell"], x["explains"]) for x in r] == [("s!A1", 1)]
# A changed formula is a root even with a wrong precedent; what follows it inherits.
got2 = {"A1": (5, 5), "B1": (6, "=A1+1"), "C1": (7, "=B1+1")}
r = roots(gold, got2, ["B1", "C1"])
assert [(x["cell"], x["kind"], x["explains"]) for x in r] == [("s!B1", "formula_differs", 2)]
# Two independent roots behind one cell, most explained first.
gold3 = {"A1": (1, 1), "B1": (1, 1), "C1": (2, "=A1+B1"), "D1": (4, "=A1*4")}
got3 = {"A1": (2, 2), "B1": (3, 3), "C1": (5, "=A1+B1"), "D1": (8, "=A1*4")}
r = roots(gold3, got3, ["C1", "D1"])
assert [(x["cell"], x["explains"]) for x in r] == [("s!A1", 2), ("s!B1", 1)]
# Same formula, right precedents: the engine computed it differently.
r = roots({"A1": (1, 1), "B1": (2, "=A1*2")}, {"A1": (1, 1), "B1": (3, "=A1*2")}, ["B1"])
assert r[0]["cell"] == "s!B1" and r[0]["kind"] == "computed_differently"
# A self-reference is not its own precedent.
r = roots({"K3": (0, "=K4-$K$3"), "K4": (5, 5)}, {"K3": ("#N/A", "=K4-$K$3"), "K4": (5, 5)}, ["K3"])
assert r[0]["cell"] == "s!K3" and r[0]["kind"] == "computed_differently"
# A precedent inside the grader's 1% still explains a sum outside it.
r = roots({"A1": (100, 100), "B1": (-99, -99), "C1": (1, "=A1+B1")}, {"A1": (100.5, 100.5), "B1": (-99, -99), "C1": (1.5, "=A1+B1")}, ["C1"])
assert [(x["cell"], x["kind"]) for x in r] == [("s!A1", "value_differs")]
# A loop of wrong cells is one root.
r = roots({"A1": (1, "=B1+1"), "B1": (1, "=A1+1"), "C1": (1, "=A1")},
          {"A1": (2, "=B1+1"), "B1": (2, "=A1+1"), "C1": (2, "=A1")}, ["C1"])
assert len(r) == 1 and r[0]["kind"] == "circular" and r[0]["cycle_cells"] == ["s!A1", "s!B1"] and r[0]["explains"] == 1
# Another sheet (quoted), a range, a whole column and a defined name are all followed.
for formula, names in (("=SUM('my sheet'!A1:A3)", None), ("=SUM('my sheet'!A:A)", None), ("=Rate*2", {"rate": "'my sheet'!$A$2"})):
    r = roots({"my sheet!A2": (1, 1), "D1": (2, formula)}, {"my sheet!A2": (9, 9), "D1": (18, formula)}, ["D1"], names)
    assert [x["cell"] for x in r] == ["my sheet!A2"], formula
# Same value, failed on another rule: reported under that rule.
r = roots({"A1": (1, 1)}, {"A1": (1, 1)}, ["A1"], criterion="font_color")
assert r[0]["kind"] == "font_color"
print("ok")
