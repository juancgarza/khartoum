"""Force a fresh Calc evaluation of the exported benchmark workbook only."""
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


def cached_numbers(path):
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
                cells[int(tag[1:])-1,ord(tag[0])-65] = float(c.findtext("{*}v"))
            yield tab.get("name"),cells


def same(n,goal,where):
    if not isinstance(n,(float,int)) or not math.isclose(n,goal,rel_tol=1e-9,abs_tol=1e-9):
        raise ValueError(f"Calculation mismatch at {where} ({n!r}, expected {goal!r})")


def run():
    file = ROOT/"Khartoum-Benchmarks.xlsx"
    tests = json.loads((ROOT/"results/engines.json").read_text())["engines"]
    expected = dict(cached_numbers(file))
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
            for tab,cells in expected.items():
                sheet = doc.Sheets.getByName(tab)
                if not cells:
                    continue
                end_r = max(k[0] for k in cells)
                end_c = max(k[1] for k in cells)
                block = sheet.getCellRangeByPosition(0,0,end_c,end_r)
                formulas = block.getFormulaArray()
                values = block.getDataArray()
                for (r,c),n in cells.items():
                    where = f"{tab}!{chr(65+c)}{r+1}"
                    assert formulas[r][c].startswith("="), where
                    same(values[r][c],n,where)
                    count += 1
            print(version,"recalculated",count,"formulas, all matched the export",flush=True)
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
    run()
