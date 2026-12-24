"""Benchmark a warm LibreOffice Calc process through a private local UNO pipe."""
import json
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from contextlib import contextmanager

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.connection import NoConnectException


@contextmanager
def application():
    executable = os.environ.get("SOFFICE") or shutil.which("soffice") or shutil.which("libreoffice")
    if not executable:
        raise RuntimeError("LibreOffice Calc and its Python UNO bindings are required")
    with tempfile.TemporaryDirectory(prefix="khartoum-calc-") as profile:
        address = "pipe,name=kh_" + uuid.uuid4().hex + ";urp;"
        command = [executable, "-env:UserInstallation=" + pathlib.Path(profile).as_uri(),
                   "--headless", "--nologo", "--norestore", "--nodefault", "--nofirststartwizard"]
        # pyuno can change the inherited native bootstrap path on import.
        # Keep the user's installation settings for the separate Calc process.
        env = os.environ.copy()
        version = subprocess.check_output(command + ["--version"], env=env, text=True).strip()
        proc = subprocess.Popen(command + ["--accept=" + address + "StarOffice.ComponentContext"],
                                stdout=subprocess.DEVNULL, env=env)
        desktop = None
        try:
            local = uno.getComponentContext()
            resolver = local.ServiceManager.createInstanceWithContext(
                "com.sun.star.bridge.UnoUrlResolver", local)
            for _ in range(200):
                try:
                    context = resolver.resolve("uno:" + address + "StarOffice.ComponentContext")
                    break
                except NoConnectException:
                    if proc.poll() is not None:
                        raise RuntimeError(f"Calc exited during startup ({proc.returncode})")
                    time.sleep(.05)
            else:
                raise RuntimeError("Calc did not open its local UNO pipe")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context)
            yield desktop, version
        finally:
            if desktop is not None:
                desktop.terminate()
            try:
                proc.wait(timeout=5)
            except subprocess.TimeoutExpired:
                proc.terminate()
                proc.wait(timeout=5)


def run_model(desktop, spec, repeats, edits):
    n = spec["rows"]
    rows = spec["data"]
    inputs_data = tuple((float(a), b if isinstance(b, str) else float(b)) for a, b, *_ in rows)
    # UNO's invariant English grammar still uses semicolons between arguments.
    formulas = tuple((row[2].replace(",", ";"),) for row in rows)
    down = uno.Enum("com.sun.star.sheet.FillDirection", "TO_BOTTOM")
    out = dict(load=[], edit=[], fanout=[])
    hidden = PropertyValue()
    hidden.Name, hidden.Value = "Hidden", True
    for iteration in range(-1, repeats):
        # A blank, headless document replaces an already-running application's
        # blank workbook. No file parsing, startup, rendering or persistence.
        doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, (hidden,))
        try:
            doc.lockControllers()
            sheet = doc.Sheets.getByIndex(0)
            inputs = sheet.getCellRangeByPosition(0, 0, 1, n - 1)
            derived = sheet.getCellRangeByPosition(2, 0, 2, n - 1)
            first = sheet.getCellByPosition(2, 0)
            total = sheet.getCellByPosition(3, 0)
            input_cell = sheet.getCellByPosition(0, 0)
            rate = sheet.getCellByPosition(4, 0)
            doc.enableAutomaticCalculation(False)
            start = time.perf_counter_ns()
            # Calc's native bulk fill handles the repeated relative formulas.
            # Sending each row via setFormulaArray is quadratic on some builds.
            inputs.setDataArray(inputs_data)
            rate.setValue(rows[0][4])
            first.setFormula(formulas[0][0])
            if n > 1:
                derived.fillAuto(down, 1)
            total.setFormula(rows[0][3])
            doc.enableAutomaticCalculation(True)
            result = total.getValue()
            load = (time.perf_counter_ns() - start) / 1e6
            assert total.getError() == 0 and result == spec["expected"], (result, total.getString())
            assert derived.getFormulaArray() == formulas, "Calc filled different formulas"
            assert sheet.getCellByPosition(2, n-1).getValue() == spec["last"]
            if iteration >= 0:
                out["load"].append(load)
            for label, cell in [("edit", input_cell), ("fanout", rate)]:
                times = []
                original = rows[0][0 if label == "edit" else 4]
                for j in range(edits):
                    new = original + 1 + j % 5
                    start = time.perf_counter_ns()
                    cell.setValue(new)
                    result = total.getValue()
                    elapsed = (time.perf_counter_ns() - start) / 1e6
                    expected = spec["expected"] + (new-original)*(2 if label == "edit" else spec["slope"])
                    assert result == expected, (label, j, result, expected)
                    times.append(elapsed)
                cell.setValue(original)
                assert total.getValue() == spec["expected"]
                if iteration >= 0:
                    out[label].extend(times)
        finally:
            doc.close(True)
    return out


if __name__ == "__main__":
    if not __debug__:
        raise RuntimeError("Benchmark validation requires Python assertions")
    request = json.load(sys.stdin)
    with application() as (desktop, version):
        result = {"version": version, "samples": {}}
        for workload in request["workloads"]:
            timings = run_model(desktop, workload, request["repeats"], request["edits"])
            result["samples"][workload["id"]] = timings
        print(json.dumps(result))
