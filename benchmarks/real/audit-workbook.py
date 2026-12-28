"""Recalculate the generated timing or compatibility workbook in Calc."""
import argparse
from pathlib import Path
import json
import math
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from calc import application, PropertyValue
import uno


def cached_results(path):
    with ZipFile(path) as f:
        wb = ET.fromstring(f.read("xl/workbook.xml"))
        for i,tab in enumerate(wb.findall("{*}sheets/{*}sheet"),1):
            xml = ET.fromstring(f.read("xl/worksheets/sheet"+str(i)+".xml"))
            cells = {}
            for c in xml.findall("{*}sheetData/{*}row/{*}c"):
                if c.find("{*}f") is None:
                    continue
                tag = c.get("r")
                assert re.fullmatch("[A-Z][1-9][0-9]*",tag)
                value = c.findtext("{*}v")
                assert value is not None and c.get("t", "n") in ("str", "n"), tag
                cells[int(tag[1:])-1,ord(tag[0])-65] = value if c.get("t") == "str" else float(value)
            yield tab.get("name"),cells


def same(n,goal,where):
    if isinstance(goal, str) and goal == n:
        return
    if isinstance(goal, str) or not isinstance(n,(float,int)) or not math.isclose(n,goal,rel_tol=1e-9,abs_tol=1e-9):
        raise ValueError(f"Calculation mismatch at {where} ({n!r}, expected {goal!r})")


def check_groups(doc):
    overview = doc.Sheets.getByName("Overview")
    ledger = doc.Sheets.getByName("Files").getCellRangeByName("A2:M401").getDataArray()
    groups = sorted({row[1] for row in ledger})
    assert len(groups) == 10
    for group in [*groups, "All files"]:
        selection = [row for row in ledger if group == "All files" or row[1] == group]
        overview.getCellRangeByName("B2").setString(group)
        doc.calculateAll()
        totals = [sum(row[i] for row in selection) for i in range(3, 13)]
        sheets, _, formulas, live, saved, matched, _, _, stable, control = totals
        expected = [
            len(selection), sheets, sum(row[4] > 0 for row in selection),
            live, saved, matched, saved - matched, formulas - saved,
            matched / saved if saved else "n/a", stable, control,
        ]
        actual = overview.getCellRangeByName("B4:B14").getDataArray()
        for i, (row, goal) in enumerate(zip(actual, expected, strict=True), 4):
            same(row[0], goal, f"{group} B{i}")
    print("All 11 groups matched the rows in the Files table.", flush=True)


def check_lookup(doc):
    sheet = doc.Sheets.getByName("Lookup")
    cursor = sheet.createCursor()
    cursor.gotoEndOfUsedArea(False)
    rows = sheet.getCellRangeByPosition(0, 7, 8, cursor.RangeAddress.EndRow).getDataArray()
    grid = {row[0]: row for row in rows if row[1] and row[1] != "Group"}
    for query in ["  sum  ", "BESSELI", "RAND", "JOIN", "ADD", "TRUE", "FALSE",
                  "FORECAST.ETS.SEASONALITY", "NoName", "*", "XLOOKUP"]:
        sheet.getCellRangeByName("B2").setString(query)
        doc.calculateAll()
        (actual,) = sheet.getCellRangeByName("A5:I5").getDataArray()
        expected = ["No entry", *(["—"] * 8)] if query in ("NoName", "*") else grid[query.strip().upper()]
        summary = ("Unknown name. Try SUM." if expected[0] == "No entry" else
                   "No GRID cases" if not expected[2] else "All cases skipped" if not expected[4] else
                   f"{int(expected[5])} of {int(expected[4])} scored cases matched")
        same(sheet.getCellRangeByName("A3").String, summary, f"Lookup {query} A3")
        for col, (value, goal) in enumerate(zip(actual, expected, strict=True)):
            same(value, goal, f"Lookup {query} {chr(65 + col)}5")
    print("Function lookups matched, including untested names and literal wildcards.", flush=True)


def check_recovery(doc):
    sheet = doc.Sheets.getByName("Recovery")
    grid = sheet.getCellRangeByName("A5:H7").getDataArray()
    assert [r[0] for r in grid] == ["All copies", "Matching originals", "Other originals"]
    for group, copies, first, restored, wrong, _, _, checks in grid:
        sheet.getCellRangeByName("B2").setString(group)
        doc.calculateAll()
        expected = [group, copies, first, restored, wrong, copies - restored - wrong,
                    restored / copies if copies else 0, checks]
        (actual,) = sheet.getCellRangeByName("A9:H9").getDataArray()
        for col, (value, goal) in enumerate(zip(actual, expected, strict=True)):
            same(value, goal, f"Recovery {group} {chr(65 + col)}9")
    print("All three recovery groups matched their counts and calculated rates.", flush=True)


def run(compatibility=False):
    file = (ROOT.parent/"release/Khartoum-Compatibility.xlsx" if compatibility
            else ROOT/"Khartoum-Benchmarks.xlsx")
    expected = dict(cached_results(file))
    with application() as (desktop,version):
        hidden = PropertyValue()
        hidden.Name,hidden.Value = "Hidden",True
        doc = desktop.loadComponentFromURL(file.as_uri(),"_blank",0,(hidden,))
        if not doc:
            raise RuntimeError("Calc did not open the generated report")
        try:
            doc.lockControllers()
            doc.calculateAll()
            count = 0
            flag = uno.getConstantByName("com.sun.star.sheet.CellFlags.FORMULA")
            for tab,cells in expected.items():
                sheet = doc.Sheets.getByName(tab)
                if not cells:
                    continue
                end_r = max(k[0] for k in cells)
                end_c = max(k[1] for k in cells)
                block = sheet.getCellRangeByPosition(0,0,end_c,end_r)
                # Calc renders array formulas as {=...}. Query cell types so we
                # accept those formulas and reject text that merely starts with =.
                formulas = {
                    (row, col)
                    for area in block.queryContentCells(flag).getRangeAddresses()
                    for row in range(area.StartRow, area.EndRow + 1)
                    for col in range(area.StartColumn, area.EndColumn + 1)
                }
                values = block.getDataArray()
                for (r,c),n in cells.items():
                    where = f"{tab}!{chr(65+c)}{r+1}"
                    assert (r,c) in formulas, where
                    same(values[r][c],n,where)
                    count += 1
            print(version,"recalculated",count,"formulas, all matched the export",flush=True)
            if compatibility:
                check_groups(doc)
                check_recovery(doc)
                check_lookup(doc)
                return
            tests = json.loads((ROOT/"results/engines.json").read_text())["engines"]
            control = doc.Sheets.getByName("Controls")
            for n in [1000,10000]:
                control.getCellRangeByName("C1").setValue(n)
                doc.calculateAll()
                data = control.getCellRangeByName("A1:G11").getDataArray()
                for engine,e in enumerate(["khartoum","calc","hyperformula"]):
                    for offset,kind in [(3,"numeric"),(8,"conditional")]:
                        summary = tests[e]["summary"][kind+"-"+str(n)]
                        for j,key in enumerate(["median","p95"]):
                            for col,op in enumerate(["load","edit","fanout"]):
                                same(data[offset+engine][1+j*3+col],summary[op][key],(e,kind,n,key,op))
                print("Control selector",n,"passed",flush=True)
        finally:
            doc.setModified(False)
            doc.close(True)


if __name__ == "__main__":
    if not __debug__:
        raise RuntimeError("Run with assertions enabled")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--compatibility", action="store_true",
                        help="Check release/Khartoum-Compatibility.xlsx and change both group selectors.")
    run(parser.parse_args().compatibility)
