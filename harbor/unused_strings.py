"""Empty the shared strings of an xlsx that no cell uses.

    python harbor/unused_strings.py FILE.xlsx ...      # in place; prints the count per file

Text that is no longer in any cell can stay in xl/sharedStrings.xml, where an agent can read it. In the agent inputs
that happens when datatables.reattach puts a data table's definition back on a cell holding a text result: the result
moves into the cell (t="str") and its shared string is left without a user. The unused entries are emptied, not
removed, so no cell's string index changes.
"""

import re
import sys
import zipfile

SST = "xl/sharedStrings.xml"
_SI = re.compile(rb"<si\s*/>|<si>.*?</si>", re.S)
_USE = re.compile(rb'<c\b[^>]*\bt="s"[^>]*>(?:\s*<f\b[^>]*?(?:/>|>.*?</f>))?\s*<v>(\d+)</v>', re.S)


def unused(path) -> list[int]:
    """Indexes of non-empty shared strings that no worksheet cell refers to."""
    with zipfile.ZipFile(path) as z:
        if SST not in z.namelist():
            return []
        items = _SI.findall(z.read(SST))
        used = {int(m) for n in z.namelist() if n.startswith("xl/worksheets/") and n.endswith(".xml")
                for m in _USE.findall(z.read(n))}
    return [i for i, si in enumerate(items) if i not in used and re.search(rb"<t[^>]*>[^<]", si)]


def blank_unused(path) -> int:
    """Empty them in place; returns how many."""
    drop = set(unused(path))
    if not drop:
        return 0
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    n = -1

    def si(m):
        nonlocal n
        n += 1
        return b"<si><t/></si>" if n in drop else m.group(0)

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            z.writestr(info, _SI.sub(si, data) if info.filename == SST else data)
    return len(drop)


if __name__ == "__main__":
    for p in sys.argv[1:]:
        print(blank_unused(p), p)
