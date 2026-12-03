"""Native-only conversion (--library native): no Apps Script at all.

Every function the Apps Script library provides (library/functions/*.js) gets a native rule
here instead: a rewrite into Sheets formulas, sometimes reading a hidden data sheet the
converter writes (convert/native/data.py: character and word tables, rates, per-workbook
readings and calibrations). Data Tables are rebuilt natively (convert/native/datatables.py).
Built-ins Sheets runs differently from Excel get wrappers (convert/native/wrappers.py), and
functions that need an external service are frozen at Excel's cached value
(convert/native/frozen.py).

Only --library native uses this package; the other modes translate exactly as before.
The plan per function, with the approaches considered, is in the KB (kb/seed/native.yaml,
`pnpm web` → Native); parity with the Apps Script library is checked by
library/tests/native_parity.py.
"""

from dataclasses import dataclass, field
from typing import Any, Callable

# A rule returns the replacement text, SAME when the call already means the same in Sheets,
# or None when it can't translate the call safely (left as is and reported).
from ..translate import SAME  # noqa: F401  (re-exported for the rule modules)


@dataclass(frozen=True)
class NativeRule:
    target: str  # the Sheets functions it uses, for the KB
    fn: Callable[..., Any]  # fn(args: list[str], ctx: NativeContext) -> str | SAME | None
    note: str
    cell: bool = False  # needs the formula's own cell (ctx.cell): translated per cell, not memoised by text


@dataclass
class NativeContext:
    """What native rules can see, and what they ask the converter to do besides rewriting.

    names/book/path describe the workbook (scan.defined_names, scan.book_info, the xlsx);
    scope and cell are the formula's sheet and (sheet, A1) while a cell is translated.
    Rules record the data blocks they read (data.py) in `data`, per-workbook rows in `rows`,
    and cell notes in `notes`.
    """
    names: dict = field(default_factory=dict)
    book: dict | None = None
    path: Any = None
    scope: str | None = None
    cell: tuple | None = None
    data: set = field(default_factory=set)
    rows: dict = field(default_factory=dict)  # data block name → {key: row}
    notes: dict = field(default_factory=dict)  # (sheet, A1) → note text
    cache: dict = field(default_factory=dict)  # memo for rules that read the xlsx (cached values, readings)

    def need(self, block):
        """Mark a data block as used; returns its named range."""
        self.data.add(block)
        return block


def native_rules():
    """{Excel name: NativeRule} for every library function and trim-reference operator."""
    from . import arrays, ets, finance, maths, text, values
    out = {}
    for m in (maths, arrays, values, text, finance, ets):
        out.update(m.RULES)
    return out


def native_wrappers():
    """{Excel built-in: NativeRule} that make Sheets' namesake behave like Excel."""
    import importlib
    w = importlib.import_module(__name__ + ".wrappers")
    return dict(w.RULES)
