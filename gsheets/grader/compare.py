"""Grade a Google Sheet against the golden Sheet: the SpreadsheetBench 2 rules, on Sheets API JSON.

Works on the JSON `spreadsheets.get(includeGridData=True)` returns (sheets[].properties.title,
sheets[].data[].{startRow,startColumn,rowData[].values[]}), so it needs no Google access itself;
gsheets/grader/sheets_io.py fetches that JSON. The rules are the benchmark's (evaluation/evaluation.py
has the xlsx version), as the Sheets score applies them (see Running Code in the root README):

- The graded cells are the task's answer_position ranges. Each cell is a regression cell if the input
  already equals the golden there, else a modification cell.
- Values match with a 1% relative tolerance (1e-6 absolute when one side is 0); two numbers below 1e-6 in
  magnitude are equal (the residue a calculation leaves where the result is zero); numeric text counts as a
  number; "", empty and 0 are equal; booleans equal only booleans; text is compared trimmed; finance
  "not meaningful" placeholders (N/A, NM, -, #DIV/0!, #N/A, ...) all match each other.
- If either side shows a spreadsheet error, the formulas are compared instead (no $, any case).
- The Debugging mode comes from the task's excel_bug field, else from the input file name, as in
  evaluation/evaluation.py ("color coding", "hardcode", "relative vs", any case).
- "Inconsistent Color Coding" also compares the font colour. "Embedded Hardcodes":
  the cells are classified by formula; a regression cell is graded by value; a modification cell passes when its
  value matches the golden, the input's formula was changed, a golden formula with cell references is answered by
  one with references, and none of the input's numeric literals that the golden dropped is still there.
  "Relative vs. Absolute References": a cell whose input formula differs from the golden's only in its $ anchors
  keeps its value, so it would be a regression cell; it is a modification cell instead, and passes when the output's
  formula has the golden's $ anchors (case and a leading =+ ignored).
- Regression >= 0.998 counts as 1.0. A task passes when regression and modification are both 1.0.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from typing import Any

TOLERANCE = 0.01
NEAR_ZERO = 1e-6  # two numbers below this in magnitude are equal, as in evaluation/evaluation.py
ZERO_TOLERANCE = 1e-6  # the absolute difference allowed when one side is exactly 0, as in evaluation/evaluation.py
EMBEDDED_BY_VALUE = True  # Embedded Hardcodes graded as evaluation/evaluation.py does (False: formulas only)
ANCHORS = True  # Relative vs. Absolute References graded on $ anchors, as evaluation/evaluation.py (False: values only)
REGRESSION_PROMOTION = 0.998
MAX_FAILURES = 200

PLACEHOLDERS = {"#DIV/0!", "#N/A", "#N/A!", "N/A", "NA", "N.A.", "N/M", "NM", "N.M.", "NOT MEANINGFUL",
                "NOT APPLICABLE", "NOT AVAILABLE", "—", "–", "-", "--", "---"}
ERROR_TEXTS = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NULL!", "#N/A", "#N/A!", "#NUM!", "#ERROR!"}
# Sheets API ErrorValue.type -> what the cell shows.
ERROR_TYPES = {"ERROR": "#ERROR!", "NULL_VALUE": "#NULL!", "DIVIDE_BY_ZERO": "#DIV/0!", "VALUE": "#VALUE!",
               "REF": "#REF!", "NAME": "#NAME?", "NUM": "#NUM!", "N_A": "#N/A", "LOADING": "#ERROR!"}
# Sheets API ThemeColorType -> RGB, with the default Office theme's colours.
THEME_RGB = {"TEXT": "000000", "BACKGROUND": "FFFFFF", "ACCENT1": "4472C4", "ACCENT2": "ED7D31",
             "ACCENT3": "A5A5A5", "ACCENT4": "FFC000", "ACCENT5": "5B9BD5", "ACCENT6": "70AD47"}

Cell = dict[str, Any] | None
Spreadsheet = dict[str, Any]


# ---------------------------------------------------------------- reading cells out of the API JSON

def find_sheet(book: Spreadsheet | None, name: str) -> dict | None:
    """The sheet titled `name`; failing an exact match, ignoring case, quotes and surrounding spaces."""
    if not book:
        return None
    sheets = book.get("sheets", [])
    for sheet in sheets:
        if sheet.get("properties", {}).get("title") == name:
            return sheet
    want = _loose(name)
    for sheet in sheets:
        if _loose(sheet.get("properties", {}).get("title", "")) == want:
            return sheet
    return None


def _loose(title: str) -> str:
    return title.strip().strip("'").strip('"').strip().lower()


def first_sheet_title(book: Spreadsheet) -> str:
    sheets = sorted(book.get("sheets", []), key=lambda s: s.get("properties", {}).get("index", 0))
    return sheets[0]["properties"]["title"] if sheets else ""


def cell_at(book: Spreadsheet | None, sheet_name: str, row: int, col: int) -> Cell:
    """CellData at 0-based (row, col), across the sparse GridData blocks; None where nothing is stored."""
    sheet = find_sheet(book, sheet_name)
    if not sheet:
        return None
    for grid in sheet.get("data", []):
        r0, c0 = grid.get("startRow", 0), grid.get("startColumn", 0)
        rows = grid.get("rowData", [])
        if r0 <= row < r0 + len(rows):
            values = rows[row - r0].get("values", [])
            if c0 <= col < c0 + len(values):
                return values[col - c0]
    return None


def shown_value(cell: Cell) -> Any:
    """The cell's computed value: number, text or boolean; an error as the text it shows; None when empty."""
    if not cell:
        return None
    ev = cell.get("effectiveValue")
    if ev is not None:
        if "numberValue" in ev:
            return ev["numberValue"]
        if "stringValue" in ev:
            return ev["stringValue"]
        if "boolValue" in ev:
            return ev["boolValue"]
        if "errorValue" in ev:
            return cell.get("formattedValue") or ERROR_TYPES.get(ev["errorValue"].get("type"), "#ERROR!")
    return cell.get("formattedValue") or None


def entered_value(cell: Cell) -> Any:
    """What was typed into the cell: its formula ("=...") or constant; the computed value if nothing was."""
    if not cell:
        return None
    uev = cell.get("userEnteredValue")
    if uev is not None:
        for key in ("formulaValue", "stringValue", "numberValue", "boolValue"):
            if key in uev:
                return uev[key]
    return shown_value(cell)


def shows_error(cell: Cell) -> bool:
    if not cell:
        return False
    if "errorValue" in (cell.get("effectiveValue") or {}):
        return True
    value = shown_value(cell)
    if isinstance(value, str) and value.strip().upper() in ERROR_TEXTS:
        return True
    shown = cell.get("formattedValue")
    return bool(shown) and shown.strip().upper() in ERROR_TEXTS


def font_rgb(cell: Cell) -> str:
    """Font colour as RRGGBB: the entered format first, then the effective one; black when none is set."""
    if not cell:
        return "000000"
    for fmt_key in ("userEnteredFormat", "effectiveFormat"):
        text_format = (cell.get(fmt_key) or {}).get("textFormat") or {}
        style = text_format.get("foregroundColorStyle")
        if style is not None:
            if "rgbColor" in style:
                return _hex(style["rgbColor"])
            if style.get("themeColor") in THEME_RGB:
                return THEME_RGB[style["themeColor"]]
        if "foregroundColor" in text_format:
            return _hex(text_format["foregroundColor"])
    return "000000"


def _hex(color: dict) -> str:
    return "".join(f"{min(255, max(0, int(round(color.get(c, 0.0) * 255)))):02X}" for c in ("red", "green", "blue"))


# ---------------------------------------------------------------- comparing values

def _is_number(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _placeholder(v: Any) -> bool:
    return isinstance(v, str) and v.strip().upper() in PLACEHOLDERS


def _close(a: float, b: float) -> bool:
    if a == b:
        return True
    # Both effectively zero: float arithmetic and iterative calculation leave residues such as 1.4e-14 and -1.4e-14
    # where the result is zero, and those are far apart in relative terms.
    if abs(a) < NEAR_ZERO and abs(b) < NEAR_ZERO:
        return True
    if a == 0 or b == 0:
        return abs(a - b) <= ZERO_TOLERANCE
    return abs(a - b) / max(abs(a), abs(b)) <= TOLERANCE


def _normal(v: Any) -> Any:
    """Numbers rounded to 2 places, numeric text as a number, text trimmed ("" when blank)."""
    if v is None or isinstance(v, bool):
        return v
    if _is_number(v):
        return round(float(v), 2)
    if isinstance(v, str):
        text = v.strip()
        if not text:
            return ""
        try:
            return round(float(text), 2)
        except ValueError:
            return text
    return v


def normal_formula(f: str) -> str:
    return re.sub(r"^=\s*\+?\s*", "=", f.replace("$", "").strip().upper())


def values_match(a: Any, b: Any) -> bool:
    if _placeholder(a) and _placeholder(b):
        return True
    if isinstance(a, bool) or isinstance(b, bool):
        return type(a) is type(b) and a == b
    if _is_number(a) and _is_number(b):
        return _close(a, b)
    a, b = _normal(a), _normal(b)
    blank = ("", None)
    if a in blank and b in blank:
        return True
    if (a in blank and _is_number(b) and b == 0) or (b in blank and _is_number(a) and a == 0):
        return True
    if isinstance(a, bool) or isinstance(b, bool):
        return type(a) is type(b) and a == b
    if isinstance(a, str) and isinstance(b, str) and a.startswith("=") and b.startswith("="):
        return normal_formula(a) == normal_formula(b)
    if _is_number(a) and _is_number(b):
        return _close(a, b)
    if type(a) is not type(b):
        return False
    return a == b


def formulas_match(c1: Cell, c2: Cell) -> bool:
    f1, f2 = entered_value(c1), entered_value(c2)
    if isinstance(f1, str) and isinstance(f2, str) and f1.startswith("=") and f2.startswith("="):
        return normal_formula(f1) == normal_formula(f2)
    if f1 in (None, "") and f2 in (None, ""):
        return True
    return values_match(f1, f2)


def cells_match(c1: Cell, c2: Cell, font_color: bool = False, formula: bool = False) -> bool:
    if c1 is None and c2 is None:
        return True
    if c1 is None or c2 is None:
        return values_match(shown_value(c1 if c1 is not None else c2), None)
    if formula:
        return formulas_match(c1, c2)
    if not values_match(shown_value(c1), shown_value(c2)):
        return False
    return not font_color or font_rgb(c1) == font_rgb(c2)


def graded_match(c1: Cell, c2: Cell, font_color: bool, formula: bool) -> bool:
    """cells_match, except that an error on either side compares the formulas (outside formula mode)."""
    if not formula and (shows_error(c1) or shows_error(c2)):
        return formulas_match(c1, c2)
    return cells_match(c1, c2, font_color, formula)


# ---------------------------------------------------------------- Embedded Hardcodes (evaluation/evaluation.py's rule)

def _formula_of(cell: Cell) -> str | None:
    value = entered_value(cell)
    return value if isinstance(value, str) and value.startswith("=") else None


def _tokens(formula: str):
    """openpyxl's formula tokens, or None when the formula does not tokenize."""
    from openpyxl.formula import Tokenizer
    from openpyxl.formula.tokenizer import TokenizerError
    try:
        return Tokenizer(formula).items
    except (TokenizerError, ValueError, IndexError):
        return None


def _is_cell_ref(ref: str) -> bool:
    """A1, A1:B5, A:C or 3:7 (with or without $), as opposed to a defined name."""
    ends = ref.replace("$", "").split(":")
    if not 1 <= len(ends) <= 2 or not all(ends):
        return False
    kinds = set()
    for end in ends:
        letters = len(end) - len(end.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"))
        col, row = end[:letters], end[letters:]
        if col and row.isdigit() and len(col) <= 3:
            kinds.add("cell")
        elif col and not row and len(col) <= 3 and len(ends) == 2:
            kinds.add("cols")
        elif not col and row.isdigit() and len(ends) == 2:
            kinds.add("rows")
        else:
            return False
    return len(kinds) == 1


def has_cell_reference(formula: str) -> bool:
    """The formula reads at least one cell of this workbook (evaluation/root_failures.py's references)."""
    for token in _tokens(formula) or []:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        ref = token.value
        if "!" in ref:
            target, ref = ref.rsplit("!", 1)
            if target.lstrip("'").startswith("["):  # another workbook
                continue
        if _is_cell_ref(ref):
            return True
    return False


def numeric_literals(formula: str):
    """Counter of the formula's numeric operands, 20% and 0.2 alike; None when it does not tokenize."""
    from collections import Counter
    from decimal import Decimal
    tokens = _tokens(formula)
    if tokens is None:
        return None
    literals = Counter()
    for index, token in enumerate(tokens):
        if token.type != "OPERAND" or token.subtype != "NUMBER":
            continue
        number = Decimal(token.value)
        for suffix in tokens[index + 1:]:
            if suffix.type != "OPERATOR-POSTFIX" or suffix.value != "%":
                break
            number /= 100
        literals[number] += 1
    return literals


def embedded_failure(original: Cell, golden: Cell, output: Cell) -> str | None:
    """None when a seeded Embedded Hardcodes cell is fixed, else the criterion it fails ("value" or "formula")."""
    expected, actual = _formula_of(golden), _formula_of(output)
    if expected is None and actual is None:
        return None if formulas_match(golden, output) else "formula"
    if not values_match(shown_value(golden), shown_value(output)):
        return "value"
    if expected is None:
        return None  # a formula can supply the value of a golden constant
    if actual is None:
        return "formula"
    before = _formula_of(original)
    if before and formulas_match(original, output):
        return "formula"
    if formulas_match(golden, output):
        return None  # the value matched and the input formula changed
    if has_cell_reference(expected) and not has_cell_reference(actual):
        return "formula"
    if before:
        prior, wanted, submitted = numeric_literals(before), numeric_literals(expected), numeric_literals(actual)
        if prior is None or wanted is None or submitted is None:
            return "formula"
        if any(submitted[number] > wanted[number] for number in prior - wanted):
            return "formula"
    return None


# ---------------------------------------------------------------- ranges

_CELL = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


def split_answer_position(answer_position: str) -> list[str]:
    """Split on commas outside quotes: "'ACC,Dil'!B2:K52,Sheet2!A1" -> two ranges."""
    parts, current, quoted = [], "", False
    for ch in answer_position.strip().strip('"'):
        if ch == "'":
            quoted = not quoted
        if ch == "," and not quoted:
            if current.strip():
                parts.append(current.strip())
            current = ""
        else:
            current += ch
    if current.strip():
        parts.append(current.strip())
    return parts


def split_range(part: str) -> tuple[str | None, str]:
    """("Sheet name" or None for the first sheet, "A1:B5")."""
    if "!" in part:
        sheet, rng = part.rsplit("!", 1)
        return sheet.strip().strip("'").strip(), rng.strip().strip("'").strip()
    return None, part.strip()


def col_index(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def col_letters(index: int) -> str:
    out, n = "", index + 1
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def parse_cell(a1: str) -> tuple[int, int]:
    """0-based (row, col) of "B5" / "$B$5"."""
    m = _CELL.match(a1.strip())
    if not m:
        raise ValueError(f"not a cell reference: {a1!r}")
    return int(m.group(2)) - 1, col_index(m.group(1))


def cells_in(rng: str) -> list[str]:
    """A1 names of every cell in "A1:B5" (row by row). Whole-row/column ranges are not supported."""
    ends = rng.replace("$", "").split(":")
    (r1, c1), (r2, c2) = parse_cell(ends[0]), parse_cell(ends[-1])
    return [f"{col_letters(c)}{r + 1}"
            for r in range(min(r1, r2), max(r1, r2) + 1) for c in range(min(c1, c2), max(c1, c2) + 1)]


def graded_ranges(answer_position: str, golden: Spreadsheet) -> list[tuple[str, str]]:
    """[(sheet title, "A1:B5")], unqualified ranges on the golden's first sheet."""
    out = []
    for part in split_answer_position(answer_position):
        sheet, rng = split_range(part)
        out.append((sheet if sheet is not None else first_sheet_title(golden), rng))
    return out


# ---------------------------------------------------------------- grading one task

def comparison_mode(category: str, spreadsheet_path: str, input_title: str = "",
                    excel_bug: str | None = None) -> tuple[bool, bool, bool]:
    """(font colour, formula, anchors) for a Debugging task, as evaluation/evaluation.py's comparison_mode: the
    task's excel_bug field when it has one; else the input file name (the dataset has no excel_bug), whose spelling
    varies ('Embedded Hardcode(s)', 'Relative vs Absolute References' / '... DIfference'); the input Sheet's title
    when the task has no file name."""
    if "debug" not in (category or "").lower():
        return False, False, False
    if excel_bug:
        return (excel_bug == "Inconsistent Color Coding", excel_bug == "Embedded Hardcodes",
                excel_bug == "Relative vs. Absolute References")
    name = os.path.basename(spreadsheet_path or input_title or "").lower().replace("_", " ")
    return "color coding" in name, "hardcode" in name, "relative vs" in name


# ---------------------------------------------------------------- $ anchors (evaluation/evaluation.py's rule)

def _anchored(formula: str) -> str:
    """A formula as compared WITH its $ anchors: case and the legacy =+ prefix ignored."""
    f = formula.upper()
    return "=" + f[2:] if f.startswith("=+") else f


def differs_in_anchors_only(c1: Cell, c2: Cell) -> bool:
    """Both cells hold formulas that are the same once $ is ignored, but anchored differently."""
    f1, f2 = _formula_of(c1), _formula_of(c2)
    return f1 is not None and f2 is not None and formulas_match(c1, c2) and _anchored(f1) != _anchored(f2)


def same_anchors(c1: Cell, c2: Cell) -> bool:
    """The output's formula carries the golden's $ anchors."""
    f1, f2 = entered_value(c1), entered_value(c2)
    return isinstance(f1, str) and isinstance(f2, str) and _anchored(f1) == _anchored(f2)


@dataclass
class Result:
    regression_correct: int = 0
    regression_total: int = 0
    modification_correct: int = 0
    modification_total: int = 0
    font_color: bool = False
    formula: bool = False
    anchors: bool = False
    failures: list[dict] = field(default_factory=list)
    messages: list[str] = field(default_factory=list)
    known_differences: list[dict] = field(default_factory=list)
    known_outside: int = 0

    @property
    def regression_accuracy(self) -> float:
        ratio = round(self.regression_correct / self.regression_total, 4) if self.regression_total else 1.0
        return 1.0 if ratio >= REGRESSION_PROMOTION else ratio

    @property
    def modification_accuracy(self) -> float:
        return round(self.modification_correct / self.modification_total, 4) if self.modification_total else 1.0

    @property
    def passed(self) -> bool:
        # Embedded Hardcodes: every seeded cell must be fixed (4-place rounding could call 9999 of 10000 "1.0").
        exact = not (self.formula and EMBEDDED_BY_VALUE) or self.modification_correct == self.modification_total
        return self.regression_accuracy == 1.0 and self.modification_accuracy == 1.0 and exact

    def as_dict(self) -> dict:
        return {"score": 1.0 if self.passed else 0.0, "verdict": "PASS" if self.passed else "FAIL",
                "regression_accuracy": self.regression_accuracy,
                "modification_accuracy": self.modification_accuracy,
                "regression": [self.regression_correct, self.regression_total],
                "modification": [self.modification_correct, self.modification_total],
                "with_font_color": self.font_color, "with_formula": self.formula, "with_anchors": self.anchors,
                "no_modification_cells": self.modification_total == 0,
                "messages": self.messages, "failures": self.failures[:MAX_FAILURES],
                **({"known_differences": {"graded": self.known_differences,
                                          "outside_graded_ranges": self.known_outside}}
                   if self.known_differences or self.known_outside else {})}


def _known_index(known: list[dict] | None) -> dict[tuple[str, str], list[dict]]:
    index: dict[tuple[str, str], list[dict]] = {}
    for kd in known or []:
        sheet, cell = split_range(kd["cell"])
        index.setdefault((_loose(sheet or ""), cell.replace("$", "").upper()), []).append(kd)
    return index


def grade(input_book: Spreadsheet | None, golden: Spreadsheet, output: Spreadsheet, answer_position: str,
          category: str = "", spreadsheet_path: str = "", known: list[dict] | None = None,
          excel_bug: str | None = None) -> Result:
    """Grade one task. `known`: accepted Excel-vs-Sheets differences of its input/golden Sheets (the manifest's
    known_differences); they change no score, and the ones in the graded ranges are reported with how Sheets
    classified them and whether the output matched."""
    input_title = ((input_book or {}).get("properties") or {}).get("title", "")
    font_color, formula, anchors = comparison_mode(category, spreadsheet_path, input_title, excel_bug)
    anchors = anchors and ANCHORS
    res = Result(font_color=font_color, formula=formula, anchors=anchors)
    known_index = _known_index(known)
    seen_known: set[tuple[str, str]] = set()
    for sheet, rng in graded_ranges(answer_position, golden):
        if find_sheet(golden, sheet) is None:
            res.messages.append(f"golden has no sheet {sheet!r}: range {rng} skipped")
            continue
        regression, modification = [], []
        for name in cells_in(rng):
            row, col = parse_cell(name)
            before, answer = cell_at(input_book, sheet, row, col), cell_at(golden, sheet, row, col)
            same = input_book is not None and graded_match(before, answer, font_color, formula)
            (regression if same else modification).append((name, row, col))
        # "Relative vs. Absolute References": a cell whose input formula differs from the golden's only in its $
        # anchors keeps its value, so it was classified unchanged. It is a modification cell, graded on its anchors.
        anchored = set()
        if anchors and input_book is not None:
            moved = [(name, row, col) for name, row, col in regression
                     if differs_in_anchors_only(cell_at(input_book, sheet, row, col), cell_at(golden, sheet, row, col))]
            anchored = {c[0] for c in moved}
            regression = [c for c in regression if c[0] not in anchored]
            modification = modification + moved
        if find_sheet(output, sheet) is None:
            res.regression_total += len(regression)
            res.modification_total += len(modification)
            res.messages.append(f"output has no sheet {sheet!r}")
            continue
        embedded = formula and EMBEDDED_BY_VALUE
        for kind, cells in (("regression", regression), ("modification", modification)):
            for name, row, col in cells:
                answer, got = cell_at(golden, sheet, row, col), cell_at(output, sheet, row, col)
                criterion = None
                if name in anchored:  # a seeded anchor defect: fixed when the output carries the golden's $ anchors
                    criterion = "anchors"
                    ok = same_anchors(answer, got)
                elif embedded and kind == "modification":
                    criterion = embedded_failure(cell_at(input_book, sheet, row, col), answer, got)
                    ok = criterion is None
                elif embedded:  # an Embedded Hardcodes regression cell: by value, as evaluation/evaluation.py
                    ok = graded_match(answer, got, font_color, False)
                else:
                    ok = graded_match(answer, got, font_color, formula)
                if kind == "regression":
                    res.regression_total += 1
                    res.regression_correct += ok
                else:
                    res.modification_total += 1
                    res.modification_correct += ok
                kds = known_index.get((_loose(sheet), name))
                if kds:
                    seen_known.add((_loose(sheet), name))
                    reasons = sorted({k["reason"] for k in kds if k.get("reason")})
                    res.known_differences.append({
                        "cell": f"{sheet}!{name}", "kind": kind, "output_matches": bool(ok),
                        "roles": sorted({k["role"] for k in kds}),
                        **({"reasons": reasons} if reasons else {}),
                        # each engine's value, where the record has it
                        **{key: {k["role"]: k[key] for k in kds if key in k} for key in ("excel", "sheets")
                           if any(key in k for k in kds)}})
                if not ok:
                    res.failures.append({"cell": f"{sheet}!{name}", "kind": kind,
                                         "answer": shown_value(answer), "output": shown_value(got),
                                         "answer_formula": entered_value(answer), "output_formula": entered_value(got),
                                         **({"criterion": criterion} if criterion else {}),
                                         **({"known_difference": True} if kds else {})})
    res.known_outside = len(set(known_index) - seen_known)
    return res
