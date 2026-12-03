"""Repair xlsx parts whose XML is malformed, so openpyxl, Excel and the converter can read them.

Some dataset files declare a namespace prefix on one element and use it on a sibling:
docProps/core.xml written by "Aptura" declares xmlns:dc on <dc:language> only, then uses
<dc:creator>. No XML parser accepts that; Excel refuses to open the whole file. The fix
declares every prefix a part uses on its root element. Parts that already parse are left
byte for byte as they are.
"""

import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

# Usual URIs of prefixes a broken part may use without declaring them anywhere.
KNOWN = {
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "dcmitype": "http://purl.org/dc/dcmitype/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
}
ROOT_TAG = re.compile(r"<(?![?!])[\w.:-]+")


def fix_part(data):
    """data with every namespace prefix it uses declared on its root element."""
    text = data.decode("utf-8")
    declared = dict(re.findall(r'xmlns:([\w.-]+)="([^"]*)"', text))
    used = set(re.findall(r"</?([\w.-]+):[\w.-]", text)) | set(re.findall(r"\s([\w.-]+):[\w.-]+=", text))
    used -= {"xmlns", "xml"}
    m = ROOT_TAG.search(text)
    root_end = text.index(">", m.end())
    on_root = set(re.findall(r'xmlns:([\w.-]+)=', text[m.start():root_end]))
    add = "".join(f' xmlns:{p}="{declared.get(p) or KNOWN[p]}"' for p in sorted(used - on_root)
                  if p in declared or p in KNOWN)
    return (text[:m.end()] + add + text[m.end():]).encode("utf-8")


def repaired(path, work):
    """(path to read, [repaired part names]). The original when every XML part parses; else a
    fixed copy under work/repaired/, with the same file name (CELL("filename") reads it)."""
    path = Path(path)
    fixes = {}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not n.endswith((".xml", ".rels")):
                continue
            data = z.read(n)
            try:
                ET.fromstring(data)
            except ET.ParseError:
                fixed = fix_part(data)
                ET.fromstring(fixed)  # still broken: let the caller report it
                fixes[n] = fixed
        if not fixes:
            return path, []
        out = Path(work) / "repaired" / path.name
        out.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
            for it in z.infolist():
                zo.writestr(it, fixes.get(it.filename, z.read(it.filename)))
    return out, sorted(fixes)
