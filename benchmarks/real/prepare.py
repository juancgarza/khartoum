"""Pin and read SpreadsheetBench Verified without running supplied code.

The private working directory contains source workbooks, expanded cells and
expected values. Only identifiers, counts and our measurements are published.
"""
import collections
import hashlib
import io
import json
import math
from pathlib import Path
import posixpath
import re
import shutil
import sys
import tarfile
import urllib.request
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries

URL = ("https://huggingface.co/datasets/KAKA22/SpreadsheetBench/resolve/"
       "ab0b742b0fc95b946f212d80ac7771b5531272e4/spreadsheetbench_verified_400.tar.gz")
SHA = "10ef893dd29cb13ab97143ea787e68cdc9574a13873ab9a54e50b31dc03fc949"
WORK = Path(__file__).resolve().parent.parent / ".out" / "verified"
BAD_FUNCTION = re.compile(
    r"(?i)\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|WEBSERVICE|FILTERXML|RTD|HYPERLINK|DDE|CALL|REGISTER\.ID|STOCKHISTORY)\s*\(")
REF = re.compile(r"\$?([A-Z]{1,3})\$?([0-9]{1,7})(?::\$?([A-Z]{1,3})\$?([0-9]{1,7}))?$", re.I)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def write(name, obj):
    (WORK/name).write_text(json.dumps(obj, separators=(",", ":"), allow_nan=False))


def cached_value(typ, node):
    if node is None:
        return None
    text = node.text or ""
    if typ == "str":
        return text
    if not text:
        return None
    if typ == "b":
        return text.lower() in ("true", "1")
    if typ == "e":
        return {"error": text}
    if typ == "n":
        v = float(text)
        return v if math.isfinite(v) else None
    return None


def edit(tabs):
    """Change one decimal input by one unit. No engine result informs this choice.

    For each formula, count an explicitly referenced numeric input once. A
    rectangular reference contributes its first numeric precedent in row order.
    Prefer the input cited by most formulas. Resolve ties by sheet, row, column.
    """
    aliases = {tab["name"].casefold(): i for i, tab in enumerate(tabs)}
    numbers = [{(y, x): value for y, x, kind, value in tab["cells"] if kind == "n"}
               for tab in tabs]
    ordered = [sorted(m) for m in numbers]
    counts = collections.Counter()
    cache = {}
    for index, tab in enumerate(tabs):
        for _, _, kind, v in tab["cells"]:
            if kind != "f":
                continue
            try:
                refs = [t.value for t in Tokenizer(v).items if t.subtype == "RANGE"]
            except Exception:
                continue
            seen = set()
            for token in refs:
                sheet, marker, area = token.rpartition("!")
                i = aliases.get(sheet.strip("'").replace("''", "'").casefold()) if marker else index
                if i is None or not REF.fullmatch(area):
                    continue
                area = area.replace("$", "").upper()
                if (i, area) not in cache:
                    x1, y1, x2, y2 = range_boundaries(area)
                    if x1 == x2 and y1 == y2:
                        pt = (y1, x1) if (y1, x1) in numbers[i] else None
                    else:
                        pt = next(((r,c) for r,c in ordered[i] if x1<=c<=x2 and y1<=r<=y2), None)
                    cache[i, area] = (i, *pt) if pt else None
                prev = cache[i, area]
                if prev is not None:
                    seen.add(prev)
            counts.update(seen)
    if not counts:
        return None
    s, y, x = min(counts, key=lambda idx: (-counts[idx], idx))
    n = numbers[s][y,x]
    if n + 1 == n:
        return None
    return [s, y, x, n, n+1]


def read_text(node):
    return "".join(t.text or "" for t in node.iter() if t.tag.rsplit("}", 1)[-1] == "t")


def extract(key, raw):
    meta = dict(id=key, sha256=sha(raw), bytes=len(raw))
    z = ZipFile(io.BytesIO(raw))
    names = z.namelist()
    assert sum(part.file_size for part in z.infolist()) < 96*1024*1024
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    paths = {r.get("Id"): posixpath.normpath(posixpath.join("xl",r.get("Target"))).lstrip("/") for r in rels}
    strings = ([read_text(si) for si in ET.fromstring(z.read("xl/sharedStrings.xml"))]
               if "xl/sharedStrings.xml" in names else [])
    flags = set()
    if any(n.startswith(("xl/externalLinks/", "xl/connections", "xl/vba", "xl/macrosheets/")) for n in names):
        flags.add("external")
    props = wb.find("{*}workbookPr")
    if props is not None and props.get("date1904") in ("1", "true"):
        flags.add("date1904")
    if any(not n.get("name", "").startswith("_xlnm.") for n in wb.findall("{*}definedNames/{*}definedName")):
        flags.add("definedName")
    tabs = []
    expected = []
    num_filled = 0
    features = collections.Counter()
    for idx, sheet in enumerate(wb.findall("{*}sheets/{*}sheet")):
        rid = next(value for name, value in sheet.items() if name.endswith("}id"))
        tree = ET.fromstring(z.read(paths[rid]))
        tab = {"name": sheet.get("name"), "cells": [], "width": 1, "height": 1}
        tabs.append(tab)
        anchors = {}
        for c in tree.iterfind("{*}sheetData/{*}row/{*}c"):
            addr = c.get("r")
            form = c.find("{*}f")
            val = c.find("{*}v")
            typ = c.get("t", "n")
            if form is not None:
                fmode = form.get("t", "normal")
                value = form.text
                if fmode == "shared":
                    group = form.get("si")
                    if value:
                        anchors[group] = ("="+value, addr)
                    else:
                        try:
                            template, start = anchors[group]
                            value = Translator(template, origin=start).translate_formula(addr)[1:]
                        except Exception:
                            flags.add("unresolvableShared")
                elif fmode != "normal":
                    flags.add("arrayOrDataTable")
                value = value or ""
                if not value:
                    flags.add("unresolvableShared")
                if BAD_FUNCTION.search(value) or "|" in value:
                    flags.add("volatileOrLinked")
                if "[" in value:
                    flags.add("structuredOrLinked")
                if ";" in value or "{" in value:
                    flags.add("arrayConstant")
                features.update(fn.upper() for fn in re.findall(r"(?i)\b([a-z_][a-z_0-9.]*)\s*\(",value))
                value = "=" + value
                kind = "f"
            elif typ == "inlineStr":
                value = read_text(c)
                kind = "s"
            elif val is None or val.text is None:
                continue
            elif typ in ("s","str"):
                value = strings[int(val.text)] if typ == "s" else val.text
                kind = "s"
            elif typ == "n":
                value = float(val.text)
                kind = "n"
            elif typ == "b":
                kind = "b"
                value = val.text.lower() in ("1","true")
            else:
                flags.add("specialLiteral")
                continue
            if value == "" and kind == "s":
                continue
            y,x = coordinate_to_tuple(addr)
            if kind == "f":
                goal = cached_value(typ, val)
                if goal is None:
                    flags.add("missingCache")
                expected.append([idx, y, x, goal])
            tab["cells"].append([y,x,kind,value])
            num_filled += 1
            tab["width"] = max(tab["width"],x)
            tab["height"] = max(tab["height"],y)
    if sum(t["width"]*t["height"] for t in tabs)>250000:
        flags.add("sparseFootprint")
    if not expected:
        flags.add("noFormulas")
    order = ("noFormulas", "external", "volatileOrLinked", "structuredOrLinked", "arrayOrDataTable",
             "arrayConstant", "unresolvableShared", "missingCache", "date1904", "specialLiteral",
             "definedName", "sparseFootprint")
    reason = next((flag for flag in order if flag in flags), None)
    meta.update(sheets=len(tabs), cells=num_filled, formulas=len(expected), excluded=reason,
                cached=sum(e[3] is not None for e in expected))
    if not reason:
        # Formula vocabulary only. Omit non-standard tokens and cell data from public receipts.
        change = edit(tabs)
        write("cells/"+key+".json", dict(id=key, tabs=tabs, expected=expected, edit=change))
        meta["numericEdit"] = bool(change)
        meta["operators"] = sorted(features)
    return meta


def main():
    for name in ["xlsx", "cells", "validation"]:
        (WORK/name).mkdir(exist_ok=True, parents=True)
    archive = Path(sys.argv[1]) if len(sys.argv)>1 else WORK/"verified.tar.gz"
    if not archive.exists():
        with urllib.request.urlopen(URL,timeout=120) as f, archive.open("wb") as out:
            shutil.copyfileobj(f,out)
    if sha(archive.read_bytes()) != SHA:
        raise ValueError("Unexpected SpreadsheetBench archive")
    records = {}
    labels = None
    with tarfile.open(archive, "r|gz") as f:
        for member in f:
            if not member.isfile():
                continue
            if member.name == "spreadsheetbench_verified_400/dataset.json":
                labels = json.load(f.extractfile(member))
                continue
            # The folder matches dataset.json. Five files have no numeric prefix,
            # and 42930 contains 1_43930_golden.xlsx in the pinned release.
            match = re.fullmatch(r"spreadsheetbench_verified_400/spreadsheet/([\w-]+)/(?:1_[\w-]+_)?golden\.xlsx", member.name)
            if not match:
                continue
            key = match[1]
            assert key not in records
            raw = f.extractfile(member).read()
            (WORK/"xlsx"/(key+".xlsx")).write_bytes(raw)
            records[key] = extract(key,raw)
            records[key]["file"] = member.name.split("/")[-1]
    assert len(records) == len(labels) == 400
    assert set(records)=={str(r["id"]) for r in labels}
    ordered = sorted(records.values(),key=lambda r:r["sha256"])
    write("manifest.json", dict(source=URL, sha256=SHA, items=ordered))
    print(len(ordered), "golden files,",sum(r["formulas"] for r in ordered),"formulas")
    print(collections.Counter(m["excluded"] or "eligible" for m in ordered))
    print("Eligible cells",sum(r["formulas"] for r in ordered if not r["excluded"]))

if __name__ == "__main__":
    main()
