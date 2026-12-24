"""Apply normalized, scalar, offline cells to a private headless Calc process."""
from pathlib import Path
from datetime import datetime, timezone
import json
import math
import re
import sys
import time
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from calc import application, PropertyValue
from com.sun.star.lang import Locale
from com.sun.star.util.NumberFormat import LOGICAL

WORK = Path(__file__).resolve().parents[1]/".out"/"verified"


def read(name):
    return json.loads((WORK/(name+".json")).read_text())


def equal(a,b):
    if type(a) in (int,float) and type(b) in (int,float):
        return math.isfinite(a) and abs(a-b)<=1e-9*max(1,abs(a),abs(b))
    return a == b and type(a) is type(b)


def verify(values, goals):
    if len(values) != len(goals) or not all(equal(a,b) for a,b in zip(values,goals)):
        raise ValueError("A timed result differed from its preflight")


def token(m):
    word = m.group(0)
    if word == "!":
        return "."
    if word == ",":
        return ";"
    if word.startswith("_"):
        return ""
    return word


def convert(kind,value):
    if kind == "s":
        return "'"+value
    if kind == "n":
        return str(value)
    if kind == "b":
        return "TRUE" if value else "FALSE"
    # XCellRangeFormula uses English function names, '.' between sheet and
    # cell, and ';' between arguments. Don't rewrite punctuation in a string.
    return re.sub(r'''"(?:[^"]|"")*"|'(?:[^']|'')*'|,(?=.)|!(?=[A-Za-z_$])|(?:_xlfn\.|_xlws\.|_xlpm\.)+''',
                  token,value,flags=re.I)


def matrices(spec):
    out = []
    for tab in spec["tabs"]:
        a = [[""]*tab["width"] for _ in range(tab["height"])]
        for row,col,kind,val in tab["cells"]:
            a[row-1][col-1] = convert(kind,val)
        out.append(tuple(tuple(r) for r in a))
    return out


def run_one(desktop,spec,arrays,plan):
    hidden = PropertyValue()
    hidden.Name,hidden.Value = "Hidden",True
    doc = desktop.loadComponentFromURL("private:factory/scalc","_blank",0,(hidden,))
    try:
        doc.lockControllers()
        doc.enableAutomaticCalculation(False)
        # Use distinct temporary names so a sheet called Sheet1 can also be
        # second or third in our fixtures.
        doc.Sheets.getByIndex(0).setName("kh_empty_1")
        for i in range(1,len(arrays)):
            doc.Sheets.insertNewByName("kh_empty_"+str(i+1),i)
        blocks = []
        sheets = []
        for i,tab in enumerate(spec["tabs"]):
            sh = doc.Sheets.getByIndex(i)
            sh.setName(tab["name"])
            sheets.append(sh)
            blocks.append(sh.getCellRangeByPosition(0,0,tab["width"]-1,tab["height"]-1))
        def cell(i,r,c):
            return sheets[i].getCellByPosition(c-1,r-1)
        logical_inputs = [cell(t,r,c) for t,tab in enumerate(spec["tabs"])
                          for r,c,k,_ in tab["cells"] if k == "b"]
        if logical_inputs:
            boolean = doc.NumberFormats.getStandardFormat(LOGICAL,Locale("en","US",""))
        def normalized(value,i,r,c,goal):
            if value is None:
                obj = cell(i,r,c)
                if obj.getError():
                    return {"error":obj.getString()}
                return obj.getString()
            if isinstance(goal,bool) and value in (0,1):
                # UNO returns logical values as doubles in getDataArray.
                text = cell(i,r,c).getString().upper()
                if text in ("TRUE","FALSE"):
                    return text=="TRUE"
            return value
        def snapshot(check_inputs=False):
            values = [b.getDataArray() for b in blocks]
            result = [normalized(values[t][r-1][c-1],t,r,c,v) for t,r,c,v in spec["expected"]]
            valid = True
            if check_inputs:
                formulae = [b.getFormulaArray() for b in blocks]
                for t,tab in enumerate(spec["tabs"]):
                    for r,c,k,v in tab["cells"]:
                        if k=="f":
                            if not formulae[t][r-1][c-1].startswith("="):
                                valid = False
                        elif not equal(normalized(values[t][r-1][c-1],t,r,c,v),v):
                            valid = False
            return result,valid

        goals = [v[3] for v in spec["expected"]]
        where = plan["witness"] if plan else -1
        dest = cell(*spec["expected"][where][:3])
        edit = spec["edit"]
        changed = cell(*edit[:3]) if edit else None
        start = time.perf_counter_ns()
        # Calc represents logical constants as 1/0 with a logical format.
        for obj in logical_inputs:
            obj.NumberFormat = boolean
        for b,values in zip(blocks,arrays):
            b.setFormulaArray(values)
        doc.enableAutomaticCalculation(True)
        doc.calculate()
        dest.getString()
        load = (time.perf_counter_ns()-start)/1e6
        before,live = snapshot(True)
        if plan:
            if not live:
                raise ValueError("Input fidelity")
            verify(before,goals)
        if edit is None or (plan and "after" not in plan):
            return {"load":load} if plan else {"before":before,"live":live}
        start = time.perf_counter_ns()
        changed.setValue(edit[4])
        doc.calculate()
        dest.getString()
        elapsed = (time.perf_counter_ns()-start)/1e6
        after,_ = snapshot()
        changed.setValue(edit[3])
        doc.calculate()
        reset,_ = snapshot()
        if plan:
            verify(after,plan["after"])
            verify(reset,goals)
            return {"load":load,"edit":elapsed}
        return dict(before=before,after=after,reset=reset,live=live)
    finally:
        doc.close(True)


def main():
    timed = "--time" in sys.argv
    plan = read("plan") if timed else None
    cases = {}
    started = datetime.now(timezone.utc).isoformat()
    source = read("manifest")
    with application() as (desktop,version):
        if timed and (plan["versions"]["calc"] != version or plan["sha256"] != source["sha256"]):
            raise ValueError("Screen this version of the engine and dataset first")
        for meta in source["items"]:
            key = meta["id"]
            if meta["excluded"] or (timed and key not in plan["cases"]):
                continue
            spec = read("cells/"+key)
            arrays = matrices(spec)
            try:
                target = plan["cases"][key] if timed else None
                result = run_one(desktop,spec,arrays,target)
                if timed:
                    rows = [run_one(desktop,spec,arrays,target) for _ in range(plan["repeats"])]
                    cases[key] = {m:[trial[m] for trial in rows] for m in result}
                else:
                    cases[key] = result
            except Exception as error:
                if timed:
                    raise
                cases[key] = {"failed":type(error).__name__}
            if len(cases)%20==0:
                print(len(cases),"workbooks",flush=True)
    out = "timed-calc" if timed else "validation/calc"
    record = dict(version=version,timestamp=started,sha256=source["sha256"],cases=cases)
    (WORK/(out+".json")).write_text(json.dumps(record, allow_nan=False))
    print(version,len(cases),"measured" if timed else "screened")


if __name__ == "__main__":
    main()
