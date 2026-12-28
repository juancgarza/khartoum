"""Check calendar and override claims in the original, pinned XLSX files.

Read the two workbook settings and the operator-selected formula slot. Do
not write formula text, cell contents, addresses or file names to the log.
"""
import hashlib
import io
import json
from pathlib import Path
import posixpath
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile


def formula_present(doc, workbook, address):
    sheet, cell = address.rsplit("!", 1)
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    tab, = (s for s in workbook.findall("{*}sheets/{*}sheet")
            if s.get("name").lower() == sheet.lower())
    relation = next(v for k, v in tab.items() if k.endswith("}id"))
    link, = (v for v in ET.fromstring(doc.read("xl/_rels/workbook.xml.rels"))
             if v.get("Id") == relation and v.get("TargetMode") != "External")
    path = posixpath.normpath(posixpath.join("xl", link.get("Target"))).lstrip("/")
    present = None
    with doc.open(path) as stream:
        for _, row in ET.iterparse(stream, events=("end",)):
            if not row.tag.endswith("}row"):
                continue
            for c in row.findall("{*}c"):
                if c.get("r", "").upper() != cell.upper():
                    continue
                if present is not None:
                    raise ValueError("duplicate slot")
                present = c.find("{*}f") is not None
            row.clear()
    return bool(present)


def check(root, request):
    replacement = request.get("replacement")
    for side in ("a", "b"):
        digest = request[side]
        if len(digest) != 64 or not all(c in "0123456789abcdef" for c in digest):
            return False
        data = (root / (digest + ".bin")).read_bytes()
        if hashlib.sha256(data).hexdigest() != digest:
            return False
        with ZipFile(io.BytesIO(data)) as doc:
            workbook = ET.fromstring(doc.read("xl/workbook.xml"))
            settings = workbook.find("{*}workbookPr")
            raw = settings.get("date1904", "0").lower() if settings is not None else "0"
            if "dateSystem" in request:
                if raw not in ("true", "false", "1", "0"):
                    return False
                system = "1904" if raw in ("true", "1") else "1900"
                if request["dateSystem"] != system:
                    return False
            if replacement:
                required = replacement == ("added" if side == "b" else "removed")
                if formula_present(doc, workbook, request["address"]) != required:
                    return False
    return True


if __name__ == "__main__":
    try:
        ok = check(Path(sys.argv[1]), json.load(sys.stdin))
    except Exception:
        ok = False
    sys.exit(0 if ok else 1)
