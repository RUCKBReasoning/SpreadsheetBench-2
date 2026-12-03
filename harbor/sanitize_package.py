"""Remove three records of a workbook's editing history that Excel keeps in the package and no person sees.

Used by harbor/sanitize_input.py (its sanitize() runs clean() last, its check() includes check() here); not a
command of its own.

1. xl/calcChain.xml, the order in which Excel last calculated the formulas: a formula edited after the model was
   built sits out of sheet order. The part, its relationship and its content type are removed; Excel rebuilds the
   chain when it opens the file.
2. xl/sharedStrings.xml is filled in the order strings were typed, so a label typed last is at the end. The table is
   rewritten in the order the strings first appear in the cells (sheets in workbook order, cells in file order), as
   LibreOffice writes it, with identical entries merged and unused ones dropped; the cells' indexes follow.
3. Revision identifiers: the xr:uid (xr2:uid, xr3:uid, ...) attributes Excel puts on sheets, tables and other
   elements for co-authoring, and the workbook's <xr:revisionPtr>.

verify() proves nothing else changed: every sheet is compared with its shared-string indexes replaced by the strings
themselves and the identifiers removed, and every other part byte for byte.
"""

from __future__ import annotations

import hashlib
import os
import re
import zipfile
from pathlib import Path

CALC = "xl/calcChain.xml"
SST = "xl/sharedStrings.xml"
UID = re.compile(r'\s(?:xr\d*|x\d+ac)?:?uid="\{?[0-9A-Fa-f-]{36}\}?"')  # xr:uid, xr2:uid, xr3:uid, ...
UID_ANY = re.compile(r'\sxr\d*:uid="[^"]*"')
REVISION_PTR = re.compile(r"<xr:revisionPtr\b[^>]*/>")
SI = re.compile(r"<si\s*/>|<si\b[^>]*>.*?</si>", re.S)
STRING_CELL = re.compile(r'(<c\b(?=[^>]*\st="s")[^>]*>)(.*?)(</c>)', re.S)
V = re.compile(r"<v>(\d+)</v>")
SHEET = re.compile(r'<sheet\b[^>]*?r:id="([^"]+)"')
REL = re.compile(r"<Relationship\b[^>]*/>")


def _sheets(files: dict[str, bytes]) -> list[str]:
    """The worksheet parts in workbook order."""
    rels = {}
    for r in REL.findall(files["xl/_rels/workbook.xml.rels"].decode("utf-8")):
        target = re.search(r'Target="([^"]+)"', r).group(1)
        rels[re.search(r'\bId="([^"]+)"', r).group(1)] = target.lstrip("/") if target.startswith("/") else "xl/" + target
    parts = [rels[i] for i in SHEET.findall(files["xl/workbook.xml"].decode("utf-8"))]
    return [p for p in parts if "/worksheets/" in p]


def _strip_uids(xml: str) -> str:
    return REVISION_PTR.sub("", UID_ANY.sub("", xml))


def clean_files(files: dict[str, bytes]) -> dict:
    """Apply the three changes to a package held as {part: bytes}; returns what was done."""
    info = {"calc_chain": False, "strings": None, "uids": 0}
    if CALC in files:
        del files[CALC]
        rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
        files["xl/_rels/workbook.xml.rels"] = REL.sub(lambda m: "" if "calcChain" in m.group(0) else m.group(0), rels).encode("utf-8")
        types = files["[Content_Types].xml"].decode("utf-8")
        files["[Content_Types].xml"] = re.sub(r'<Override\b[^>]*PartName="/xl/calcChain\.xml"[^>]*/>', "", types).encode("utf-8")
        info["calc_chain"] = True
    sheets = _sheets(files)
    if SST in files:
        sst = files[SST].decode("utf-8")
        old = SI.findall(sst)
        new: list[str] = []
        index: dict[str, int] = {}
        refs = 0

        def remap(m: re.Match) -> str:
            nonlocal refs
            def one(v: re.Match) -> str:
                nonlocal refs
                entry = old[int(v.group(1))]
                if entry not in index:
                    index[entry] = len(new)
                    new.append(entry)
                refs += 1
                return f"<v>{index[entry]}</v>"
            return m.group(1) + V.sub(one, m.group(2), count=1) + m.group(3)

        for part in sheets:
            files[part] = STRING_CELL.sub(remap, files[part].decode("utf-8")).encode("utf-8")
        head = re.match(r"(.*?<sst\b[^>]*>)", sst, re.S)
        if head is None:  # <sst .../> with no entries
            head_text, tail = sst, ""
        else:
            head_text = re.sub(r'\s(?:count|uniqueCount)="\d+"', "", head.group(1))
            head_text = head_text[:-1] + f' count="{refs}" uniqueCount="{len(new)}">'
            tail = "</sst>"
        if head is not None:
            files[SST] = (head_text + "".join(new) + tail).encode("utf-8")
        info["strings"] = [len(old), len(new)]
    for name in list(files):
        if name.endswith((".xml", ".rels")) and b":uid=" in files[name] or name == "xl/workbook.xml":
            text = files[name].decode("utf-8")
            stripped = _strip_uids(text)
            if stripped != text:
                info["uids"] += len(UID_ANY.findall(text)) + len(REVISION_PTR.findall(text))
                files[name] = stripped.encode("utf-8")
    return info


def clean(path, out=None) -> dict:
    path = Path(path)
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        files = {i.filename: z.read(i.filename) for i in infos}
    info = clean_files(files)
    target = Path(out) if out else path
    tmp = target.with_name(target.name + ".package")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for i in infos:
            if i.filename in files:
                z.writestr(i, files[i.filename])
    os.replace(tmp, target)
    return info


def check_files(files: dict[str, bytes]) -> list[str]:
    out = []
    if CALC in files:
        out.append("package: calculation chain (xl/calcChain.xml)")
    if b"calcChain" in files.get("xl/_rels/workbook.xml.rels", b"") or b"calcChain" in files.get("[Content_Types].xml", b""):
        out.append("package: a reference to a calculation chain")
    for name, data in files.items():
        if name.endswith((".xml", ".rels")) and (UID_ANY.search(data.decode("utf-8", "replace")) or b"<xr:revisionPtr" in data):
            out.append(f"{name}: revision identifiers")
            break
    if SST in files:
        entries = SI.findall(files[SST].decode("utf-8"))
        if len(set(entries)) != len(entries):
            out.append("shared strings: duplicate entries")
        seen, last, ordered = set(), -1, True
        for part in _sheets(files):
            for m in STRING_CELL.finditer(files[part].decode("utf-8")):
                v = V.search(m.group(2))
                if v is None:
                    continue
                i = int(v.group(1))
                if i not in seen:
                    seen.add(i)
                    ordered = ordered and i == last + 1
                    last = i
        if not ordered:
            out.append("shared strings: not in the order the cells first use them")
        if len(seen) != len(entries):
            out.append("shared strings: unused entries")
    return out


def _resolved_sheet(xml: str, entries: list[str]) -> str:
    def one(m: re.Match) -> str:
        return m.group(1) + V.sub(lambda v: "<v>" + hashlib.sha256(entries[int(v.group(1))].encode()).hexdigest() + "</v>",
                                  m.group(2), count=1) + m.group(3)
    return _strip_uids(STRING_CELL.sub(one, xml))


def verify(before, after) -> list[str]:
    """Differences between a workbook and its cleaned copy other than the three intended ones."""
    def read(p):
        with zipfile.ZipFile(p) as z:
            return {n: z.read(n) for n in z.namelist()}
    b, a = read(before), read(after)
    out = []
    if set(b) - {CALC} != set(a):
        out.append("package members differ beyond the calculation chain")
    eb = SI.findall(b[SST].decode("utf-8")) if SST in b else []
    ea = SI.findall(a[SST].decode("utf-8")) if SST in a else []
    sheets = set(_sheets(b))
    drop_calc = lambda t: re.sub(r"<(?:Relationship|Override)\b[^>]*calcChain[^>]*/>", "", t)  # noqa: E731
    for name in a:
        if name == SST or name not in b:
            continue
        if name in sheets:
            if _resolved_sheet(b[name].decode("utf-8"), eb) != _resolved_sheet(a[name].decode("utf-8"), ea):
                out.append(f"{name}: a cell changed")
        elif name in ("xl/_rels/workbook.xml.rels", "[Content_Types].xml"):
            if drop_calc(b[name].decode("utf-8")) != a[name].decode("utf-8"):
                out.append(f"{name}: changed beyond the calculation chain's entry")
        elif a[name] != b[name] and _strip_uids(b[name].decode("utf-8", "replace")) != a[name].decode("utf-8", "replace"):
            out.append(f"{name}: changed")
    if SST in b:
        strip_table = lambda t: re.sub(r'\s(?:count|uniqueCount)="\d+"', "", SI.sub("", t))  # noqa: E731
        if strip_table(b[SST].decode("utf-8")) != strip_table(a[SST].decode("utf-8")):
            out.append("shared strings: changed outside the entries")
        if not set(ea) <= set(eb):
            out.append("shared strings: an entry that was not there before")
    return out
