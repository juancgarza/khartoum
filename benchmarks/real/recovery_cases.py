"""Select one shared arithmetic input per pinned workbook without running Khartoum.

Only a copy of the operator's in-memory bytes receives the synthetic zero.
The calculator never selects the input or the checkpoints. Do not include
these private coordinates or the unaltered value in a published receipt.
"""
from collections import defaultdict
import hashlib
import io
import json
import math
import posixpath
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

from corpus import ROOT, address


CELL = re.compile(r"\$?[A-Z]{1,3}\$?[1-9]\d{0,6}")
TOKEN = re.compile(r"\s+|[+*/^().%-]|\$?[A-Z]{1,3}\$?[1-9]\d{0,6}|\d+(?:\.\d*)?(?:E[+-]?\d+)?")
FORMULA = re.compile(rb"<(?:\w+:)?f(?:\s|>)")


def load(key):
    if not re.fullmatch("[a-f0-9]{64}", key):
        raise ValueError("Expected a content hash")
    src = (ROOT / "files" / (key+".bin")).read_bytes()
    if hashlib.sha256(src).hexdigest() != key:
        raise ValueError("Pinned workbook changed")
    return src


def sheets(doc):
    workbook = ET.fromstring(doc.read("xl/workbook.xml"))
    links = {r.get("Id"): posixpath.normpath(posixpath.join("xl", r.get("Target"))).lstrip("/")
             for r in ET.fromstring(doc.read("xl/_rels/workbook.xml.rels")) if r.get("TargetMode") != "External"}
    for i, tab in enumerate(workbook.findall("{*}sheets/{*}sheet")):
        relation = next(v for k, v in tab.items() if k.endswith("}id"))
        path = links[relation]
        if "worksheets/" in path and tab.get("state", "visible") == "visible":
            yield i, path


def refs(source):
    # A lexical subset. Reject names, strings, calls, ranges, arrays,
    # structured and cross-sheet references rather than trying to bind them.
    txt = source.upper()
    tokens = TOKEN.findall(txt)
    if "".join(tokens) != txt or re.search(r"[A-Z0-9]\s*\(", txt):
        return set()
    return {v.replace("$", "") for v in tokens if CELL.fullmatch(v)}


def select_input(raw):
    if not FORMULA.search(raw):
        return None
    sheet = ET.fromstring(raw)
    if sheet.find("{*}sheetProtection") is not None:
        return None
    axes = [(int(col.get("min")), int(col.get("max"))) for col in sheet.iterfind("{*}cols/{*}col")
            if col.get("hidden", "0") in {"1", "true"}]
    numbers, formulas = {}, defaultdict(set)
    for row in sheet.iterfind("{*}sheetData/{*}row"):
        if row.get("hidden", "0") in {"1", "true"}:
            continue
        for c in row.iterfind("{*}c"):
            if c.get("t", "n") != "n" or not c.get("r"):
                continue
            try:
                x = float(c.findtext("{*}v"))
            except (ValueError, TypeError):
                continue
            if not x or not math.isfinite(x):
                continue
            where = c.get("r").upper()
            k = address(where)
            if any(lo <= (k % 16384)+1 <= hi for lo, hi in axes):
                continue
            f = c.find("{*}f")
            if f is None:
                if math.isfinite(x*1.5) and len({0, x/2, x, 1.5*x}) == 4:
                    numbers[where] = k
            elif f.text and f.get("t", "normal") in ("normal", "shared"):
                for ref in refs(f.text):
                    formulas[ref].add(k)
    for ref in sorted(numbers.keys() & formulas.keys(), key=numbers.get):
        targets = sorted(formulas[ref])
        if len(targets) >= 2:
            return numbers[ref], targets[:2]
    return None


def choose(data):
    with ZipFile(io.BytesIO(data)) as doc:
        for tab, path in sheets(doc):
            request = select_input(doc.read(path))
            if request:
                return dict(tab=tab, cell=request[0], outputs=request[1])
    return None


def zero(raw, position):
    # Change just one <v> text node. Leave the opening tag, prefixes, all
    # formulas, saved results, names, styles and dependencies byte-identical.
    cell = re.compile(rb'<(?:\w+:)?c\b[^>]*?\br=["\']([A-Z]+[0-9]+)["\'][^>]*>'
                      rb'\s*<(?:\w+:)?v(?:\s[^>]*)?>([^<]+)</(?:\w+:)?v>\s*</(?:\w+:)?c>')
    match, = (m for m in cell.finditer(raw) if address(m[1].decode("ascii")) == position)
    value = float(match[2])
    if not math.isfinite(value) or not value:
        raise ValueError("Expected a nonzero ordinary input")
    return raw[:match.start(2)]+b"0"+raw[match.end(2):], value


def altered(data, tab, cell):
    output = io.BytesIO()
    with ZipFile(io.BytesIO(data)) as doc, ZipFile(output, "w", compression=ZIP_DEFLATED) as trial:
        path, = (p for index, p in sheets(doc) if index == tab)
        if len(doc.namelist()) != len(set(doc.namelist())):
            raise ValueError("Duplicate member")
        for name in doc.namelist():
            raw = doc.read(name)
            if name == path:
                raw, original = zero(raw, cell)
            trial.writestr(name, raw)
    return output.getvalue(), original


def main():
    if sys.argv[1] == "--select":
        raw = (ROOT / "index.json").read_bytes()
        if hashlib.sha256(raw).hexdigest() != sys.argv[2]:
            raise ValueError("Corpus index changed")
        selection = []
        for row in json.loads(raw)["files"]:
            if row["macro"] or not row["references"] or not row["hashMatch"]:
                continue
            case = choose(load(row["key"]))
            if case:
                selection.append(dict(key=row["key"], **case))
        print(json.dumps(selection, separators=(",", ":")))
    elif sys.argv[1] == "--trial":
        q = json.load(sys.stdin)
        copy, original = altered(load(q["key"]), q["tab"], q["cell"])
        sys.stdout.buffer.write(str(original).encode("ascii")+b"\n"+copy)
    else:
        raise ValueError("Expected --select or --trial")


if __name__ == "__main__":
    main()
