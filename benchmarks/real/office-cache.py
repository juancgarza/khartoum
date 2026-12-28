"""Read saved formula outcomes independently, only from pinned test files.

The web importer uses SheetJS for the non-XML formats. For comparison, read
BIFF8 results through xlrd and BIFF12/OOXML/ODF results directly. Never open a
workbook in an office application. Nothing in a file is evaluated here.
"""
import io
import json
import posixpath
import struct
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

import xlrd


def integer(data, index):
    return struct.unpack_from("<I", data, index)[0]


def legacy(path):
    # xlrd includes a cell per result in an array formula. Locate Formula
    # records explicitly, including shared formulas, to exclude plain values.
    result = []
    with xlrd.open_workbook(path, on_demand=True, logfile=io.StringIO()) as wb:
        for n, start in enumerate(wb._sh_abs_posn):
            sheet = wb.sheet_by_index(n)
            while start + 4 <= len(wb.mem):
                record, size = struct.unpack_from("<HH", wb.mem, start)
                start += 4
                if record == 10:
                    break
                if record in (6, 0x206, 0x406):
                    y, x = struct.unpack_from("<HH", wb.mem, start)
                    kind, value = sheet.cell_type(y, x), sheet.cell_value(y, x)
                    if kind == 4:
                        value = bool(value)
                    if kind == 5:
                        value = xlrd.error_text_from_code[value]
                    result.append([n, x, y, {1: 2, 2: 1, 3: 1, 4: 4, 5: 16}[kind], value])
                start += size
    return result


def records(data):
    """[MS-XLSB] 2.1.4 record type and record size."""
    i = 0

    def field(limit):
        nonlocal i
        value = 0
        for shift in range(0, 7 * limit, 7):
            part = data[i]
            i += 1
            value |= (part & 127) << shift
            if part < 128:
                return value
        raise ValueError("Unexpected XLSB header")

    while i < len(data):
        kind, length = field(2), field(4)
        if i + length > len(data):
            raise ValueError("Incomplete XLSB record")
        yield kind, data[i:i + length]
        i += length


def binary(workbook, links):
    sheets = []
    for kind, data in records(workbook.read("xl/workbook.bin")):
        if kind == 156:
            # An older three-sheet POI fixture has an extra reserved DWORD.
            offset = 8 if integer(data, 4) else 12
            length = integer(data, offset) * 2
            rid = data[offset + 4:offset + 4 + length].decode("utf-16le")
            sheets.append(links[rid])
    result = []
    for n, name in enumerate(sheets):
        if "/worksheets/" not in name:
            continue
        row = None
        for kind, data in records(workbook.read(name)):
            if kind == 0:
                row = integer(data, 0)
            elif kind in (8, 9, 10, 11):
                if kind == 8:
                    value = data[12:12 + 2 * integer(data, 8)].decode("utf-16le")
                elif kind == 9:
                    value = struct.unpack_from("<d", data, 8)[0]
                elif kind == 10:
                    value = bool(data[8])
                else:
                    value = xlrd.error_text_from_code[data[8]]
                result.append([n, integer(data, 0), row, (2, 1, 4, 16)[kind - 8], value])
    return result


def attr(node, name, default=""):
    return next((v for k, v in node.attrib.items() if k.split("}")[-1] == name), default)


def opendocument(workbook):
    rows = []
    root = ET.fromstring(workbook.read("content.xml"))
    for i, tab in enumerate(root.findall(".//{*}spreadsheet/{*}table")):
        y = 0
        for row in tab.iterfind(".//{*}table-row"):
            x = 0
            for c in row:
                if attr(c, "formula"):
                    kind = attr(c, "value-type")
                    if kind == "float":
                        value = float(attr(c, "value"))
                    elif kind == "boolean":
                        value = attr(c, "boolean-value") == "true"
                    elif kind == "string":
                        value = attr(c, "string-value")
                    else:
                        raise ValueError("Unknown ODF cache type")
                    rows.append([i, x, y, {"float": 1, "boolean": 4, "string": 2}[kind], value])
                x += int(attr(c, "number-columns-repeated", "1"))
            y += int(attr(row, "number-rows-repeated", "1"))
    return rows


def excel(workbook, links):
    root = ET.fromstring(workbook.read("xl/workbook.xml"))
    result = []
    for n, sheet in enumerate(root.findall("{*}sheets/{*}sheet")):
        if "/worksheets/" not in links[attr(sheet, "id")]:
            continue
        tab = ET.fromstring(workbook.read(links[attr(sheet, "id")]))
        for c in tab.iterfind(".//{*}c"):
            if c.find("{*}f") is None or c.find("{*}v") is None:
                continue
            x = 0
            key = attr(c, "r")
            for letter in key.rstrip("0123456789"):
                x = 26 * x + ord(letter) - 64
            y = int(key.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
            v = c.findtext("{*}v")
            t = attr(c, "t", "n")
            value = float(v) if t == "n" else (v == "1" if t == "b" else v)
            result.append([n, x - 1, y - 1, {"str": 2, "n": 1, "b": 4, "e": 16}[t], value])
    return result


def saved(path):
    if path.suffix == ".xls":
        return legacy(path)
    with ZipFile(path) as workbook:
        if path.suffix == ".ods":
            return opendocument(workbook)
        is_binary = path.suffix == ".xlsb"
        rels = "xl/_rels/workbook." + ("bin" if is_binary else "xml") + ".rels"
        links = {r.get("Id"): posixpath.normpath(posixpath.join("xl", r.get("Target"))).lstrip("/")
                 for r in ET.fromstring(workbook.read(rels)) if r.get("TargetMode") != "External"}
        return (binary if is_binary else excel)(workbook, links)


if __name__ == "__main__":
    json.dump([saved(Path(f)) for f in sys.argv[1:]], sys.stdout, allow_nan=False)
