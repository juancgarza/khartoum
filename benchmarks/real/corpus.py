"""Materialize the pinned SpreadsheetBench archive in the ignored working tree.

This is a workbook fidelity exercise. It never submits or solves forum tasks.
Use content digests as file names, read only Office XML, and keep source cells
and per-cell references private. No workbook paths are extracted from the tar.
"""
from collections import Counter
import hashlib
import io
import json
import math
import os
from pathlib import Path
import posixpath
import re
import sys
import tarfile
import urllib.request
from xml.etree import ElementTree as ET
from zipfile import ZipFile

SOURCE = "49b73a94775fb489063f60ca1865e3a650079a79"
LIST = "e4198c6e2629e4924260eb925408f7d5109a927a"
BASE = "https://raw.githubusercontent.com/"
ROOT = Path(os.getenv("KH_CORPUS", Path(__file__).resolve().parents[1]/".out"/"corpus"))
PINS = {
    "sb.tar.gz": ("9cf7228b54f1edcdd4b372eb736774adf29cb4f804c9920229bac6c154833399",
                  f"RUCKBReasoning/SpreadsheetBench/{SOURCE}/data/spreadsheetbench_912_v0.1.tar.gz"),
    "manifest.jsonl": ("eabcfd528c3f587608b1c487c3e3f761df385465c2ee9ca344933456674466d5",
                       f"witanlabs/xlsx-corpus-bench/{LIST}/results-sb/manifest.jsonl"),
    "excel-truth-skips.jsonl": ("3364db690ee63db1dc7902e1cdc122622dcc75768a80f82cceeab1e098ed9aa5",
                                f"witanlabs/xlsx-corpus-bench/{LIST}/results-sb/excel-truth-skips.jsonl"),
}
VOLATILE = re.compile(r"(?i)\b(?:NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY)\s*\(")
ADDRESS = re.compile(r"([A-Z]{1,3})([1-9]\d*)$")
ESCAPED = re.compile(r"_x([0-9A-Fa-f]{4})_")


def digest(data):
    return hashlib.sha256(data).hexdigest()


def write(path, data):
    encoded = json.dumps(data, ensure_ascii=True, separators=(",", ":"), allow_nan=False).encode("ascii")
    path.write_bytes(encoded)
    return digest(encoded)


def source(name):
    expected, resource = PINS[name]
    path = ROOT/name
    if not path.exists():
        with urllib.request.urlopen(BASE + resource, timeout=240) as res:
            data = res.read(100_000_001)
        if digest(data) != expected:
            raise ValueError(f"Download digest mismatch for {name}")
        path.write_bytes(data)
    if digest(path.read_bytes()) != expected:
        raise ValueError(f"Local digest mismatch for {name}")
    return path


def address(value):
    match = ADDRESS.fullmatch(value)
    if not match:
        raise ValueError("Invalid worksheet address")
    x = 0
    for letter in match[1]:
        x = x*26+ord(letter)-64
    return (int(match[2])-1)*16384+x-1


def scalar(cell, namespace):
    value = cell.find(namespace+"v")
    if value is None:
        return None
    text = value.text or ""
    kind = cell.get("t", "n")
    if kind == "str":
        return [2, ESCAPED.sub(lambda m: chr(int(m[1], 16)), text)]
    if not text:
        return None
    if kind == "b":
        return [4, "TRUE" if text.lower() in ("true", "1") else "FALSE"]
    if kind == "e":
        return [16, text]
    if kind == "n":
        try:
            if math.isfinite(float(text)):
                return [1, text]
        except ValueError:
            pass
    return None


def external_inventory(z):
    # An externalBook part may be unused or empty. Inspect only the presence
    # of data and the explicit stale flags. Do not follow any relationships.
    links = saved = errors = 0
    for path in z.namelist():
        if not re.fullmatch(r"xl/externalLinks/externalLink\d+\.xml", path):
            continue
        book = ET.fromstring(z.read(path)).find("{*}externalBook")
        if book is None:
            continue
        links += 1
        for sheet in book.findall("{*}sheetDataSet/{*}sheetData"):
            errors += int(sheet.get("refreshError", "0").lower() in ("true", "1"))
            saved += len(sheet.findall("{*}row/{*}cell/{*}v"))
    return {"externalBooks": links, "externalValues": saved, "refreshErrors": errors}


def references(data):
    names, cells = [], []
    omitted = volatile = rows = 0
    with ZipFile(io.BytesIO(data)) as z:
        external = external_inventory(z)
        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        targets = {v.get("Id"): posixpath.normpath(posixpath.join("xl", v.get("Target"))).lstrip("/")
                   for v in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")) if v.get("TargetMode") != "External"}
        for tab in workbook.findall("{*}sheets/{*}sheet"):
            sid = next(v for k, v in tab.items() if k.endswith("}id"))
            path = targets[sid]
            i = len(names)
            names.append(tab.get("name"))
            with z.open(path) as stream:
                namespace = None
                shared = set()
                for _, row in ET.iterparse(stream, events=("end",)):
                    if not row.tag.endswith("}row"):
                        continue
                    if not namespace:
                        namespace = row.tag[:-3]
                    for c in row.findall(namespace+"c"):
                        rows += 1
                        f = c.find(namespace+"f")
                        if f is None:
                            continue
                        group = f.get("si") if f.get("t") == "shared" else None
                        if group in shared or VOLATILE.search(re.sub(r'"(?:[^"]|"")*"', "", f.text or "")):
                            if group is not None:
                                shared.add(group)
                            volatile += 1
                            continue
                        v = scalar(c, namespace)
                        if not v:
                            omitted += 1
                            continue
                        cells.append([i, address(c.get("r")), *v])
                    row.clear()
    return {"names": names, "cells": cells}, {"tabs": len(names), "stored": rows, "references": len(cells),
                                              "missing": omitted, "volatile": volatile, **external}


def rich_spills(z):
    """Independently follow vm → valueMetadata → XLRICHVALUE → _error.
    Work only on the pinned archive. Inspect record keys by name. The
    positions of errorType, offsets and subType differ between producers.
    """
    parts = {path.lower(): path for path in z.namelist()}
    if "xl/richdata/rdrichvalue.xml" not in parts:
        return set()
    meta = ET.fromstring(z.read(parts["xl/metadata.xml"]))
    values = ET.fromstring(z.read(parts["xl/richdata/rdrichvalue.xml"]))
    schema = ET.fromstring(z.read(parts["xl/richdata/rdrichvaluestructure.xml"]))
    errors = set()
    for i, row in enumerate(values.findall("{*}rv")):
        structure = schema[int(row.get("s"))]
        if structure.get("t") != "_error":
            continue
        fields = {k.get("n"): v.text for k, v in zip(structure.findall("{*}k"), row.findall("{*}v"))}
        if fields.get("errorType") == "8":
            errors.add(i)
    types = meta.findall("{*}metadataTypes/{*}metadataType")
    rich = {str(i) for i, t in enumerate(types, 1) if t.get("name") == "XLRICHVALUE"}
    blocks = meta.findall('{*}futureMetadata[@name="XLRICHVALUE"]/{*}bk')
    refs = {str(i) for i, b in enumerate(blocks)
            if any(int(r.get("i")) in errors for r in b.findall("{*}extLst/{*}ext/{*}rvb"))}
    ids = {str(i) for i, b in enumerate(meta.findall("{*}valueMetadata/{*}bk"), 1)
           if any(r.get("t") in rich and r.get("v") in refs for r in b.findall("{*}rc"))}
    book = ET.fromstring(z.read("xl/workbook.xml"))
    targets = {r.get("Id"): posixpath.normpath(posixpath.join("xl", r.get("Target"))).lstrip("/")
               for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")) if r.get("TargetMode") != "External"}
    result = set()
    for tab, sheet in enumerate(book.findall("{*}sheets/{*}sheet")):
        sid = next(v for k, v in sheet.items() if k.endswith("}id"))
        for cell in ET.fromstring(z.read(targets[sid])).findall(".//{*}c[@vm]"):
            if cell.get("vm") in ids and cell.get("t") == "e" and cell.find("{*}f") is not None:
                result.add((tab, address(cell.get("r"))))
    return result


def spill_records():
    # A second view of the same original answers. Never replace the raw
    # XML reference file or give an answer to the formula evaluator.
    index = (ROOT/"index.json").read_bytes()
    if digest(index) != "2ba1727b56446feb258012fbca2a88d55e14fa3a0fd4d3157b7ea6afefbad439":
        raise ValueError("Unexpected corpus index")
    by_book = {}
    for row in json.loads(index)["files"]:
        key = row["key"]
        data = (ROOT/"files"/(key+".bin")).read_bytes()
        if digest(data) != key:
            raise ValueError("Unexpected corpus file")
        with ZipFile(io.BytesIO(data)) as z:
            spills = rich_spills(z)
        if not spills:
            continue
        raw = (ROOT/"files"/(key+".json")).read_bytes()
        if digest(raw) != row["answers"]:
            raise ValueError("Unexpected reference file")
        fallback = {(tab, k) for tab, k, t, text in json.loads(raw)["cells"] if t == 16 and text == "#VALUE!"}
        if spills & fallback:
            by_book[key] = sorted(f"{t}:{k}" for t, k in spills & fallback)
    return by_book


def main():
    ROOT.mkdir(exist_ok=True, parents=True)
    work = ROOT/"files"
    work.mkdir(exist_ok=True)
    manifest = {row["sha256"]: row for row in map(json.loads, source("manifest.jsonl").read_text().splitlines())}
    skipped = {row["sha256"] for row in map(json.loads, source("excel-truth-skips.jsonl").read_text().splitlines())}
    assert len(manifest) == 5455 and len(skipped) == 29 and skipped.issubset(manifest)
    listed = {v["path"]: k for k, v in manifest.items()}
    records, seen = {}, set()
    with tarfile.open(source("sb.tar.gz"), mode="r|gz") as tar:
        for m in tar:
            if not m.isfile() or not m.name.lower().endswith((".xlsx", ".xlsm")):
                continue
            if m.size > 4*1024*1024:
                raise ValueError("Archive member outside the pinned size bounds")
            data = tar.extractfile(m).read()
            key = digest(data)
            if key in records:
                continue
            # Three variants of task 54590 differ byte-for-byte in the two
            # pinned sources. Keep the original archive bytes and label them
            # separately. Only count an exact digest as an upstream match.
            match = key in manifest
            identity = key if match else listed[m.name]
            entry = manifest[identity]
            assert entry["ext"] in (".xlsx", ".xlsm") and identity not in seen
            assert (match and entry["size"] == len(data)) or (not match and "/54590/" in m.name)
            seen.add(identity)
            (work/(key+".bin")).write_bytes(data)
            record = dict(key=key, macro=entry["ext"] == ".xlsm", hashMatch=match,
                          upstream=match and identity not in skipped)
            try:
                ref, counts = references(data)
            except Exception as error:
                # Never print or export a workbook-derived error message.
                print("Reference error", key[:12], type(error).__name__, flush=True)
                record["referenceError"] = type(error).__name__
            else:
                record["answers"] = write(work/(key+".json"), ref)
                record.update(counts)
            records[key] = record
            if len(records) % 500 == 0:
                print("Inspected", len(records), flush=True)
    assert seen == manifest.keys() and len(records) == 5455
    assert sum(r["hashMatch"] for r in records.values()) == 5452
    index = dict(source=SOURCE, list=LIST, pins={k: v[0] for k, v in PINS.items()},
                 files=[records[key] for key in sorted(records)])
    print("Index hash", write(ROOT/"index.json", index))
    print("With external workbooks", sum(bool(r.get("externalBooks")) for r in records.values()),
          "with saved inputs", sum(bool(r.get("externalValues")) for r in records.values()))
    print("Unique files", len(records))
    print("Totals", {k: sum(r.get(k, 0) for r in records.values())
                     for k in ("macro", "hashMatch", "upstream", "tabs", "stored", "references", "missing", "volatile",
                               "externalBooks", "externalValues", "refreshErrors")})
    print("Diagnostics", Counter(d["referenceError"] for d in records.values() if "referenceError" in d))


if __name__ == "__main__":
    if sys.argv[1:] == ["--spill-records"]:
        print(json.dumps(spill_records()))
    else:
        main()
