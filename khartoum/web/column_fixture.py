"""Check table part metadata and compare the cached cells with an independent recalculation."""
from io import BytesIO
from math import isclose
import os
from pathlib import Path
from subprocess import run
import sys
from tempfile import TemporaryDirectory

from openpyxl import load_workbook


def verify(source, name):
    orders = name == "MatineeColumn"
    tab, index = ("Orders", 7) if orders else ("Sales", 3)
    sheet = load_workbook(BytesIO(source))[tab]
    table = next(iter(sheet.tables.values()))
    column = table.tableColumns[-1]
    assert table.ref == ("A1:G23" if orders else "A1:C4")
    assert column.name == ("House net" if orders else "Net #1")
    assert column.totalsRowFunction == (None if orders else "sum")
    assert "#This Row" in column.calculatedColumnFormula.text
    expected = load_workbook(BytesIO(source), data_only=True)[tab]
    rows = range(2, 24 if orders else 5)
    for row in rows:
        cell = sheet.cell(row, index)
        assert cell.data_type == "f" and table.name + "[" in cell.value
    values = [expected.cell(row, index).value for row in rows]
    if orders:
        assert isclose(sum(values), 1886.4)
    else:
        assert values == [30, 10, 40]
    if os.environ.get("KH_CALC"):
        with TemporaryDirectory(prefix="kh-column-") as path:
            output = Path(path) / "recalculated"
            output.mkdir()
            original = Path(path) / (name + ".xlsx")
            original.write_bytes(source)
            run([os.environ["KH_CALC"], "--convert-to", "xlsx", "--outdir", output, original],
                check=True, capture_output=True, timeout=30)
            other = load_workbook(output / original.name, data_only=True)[tab]
            for row, value in zip(rows, values):
                actual = other.cell(row, index).value
                assert isinstance(actual, (float, int)) and isclose(actual, value, rel_tol=1e-12, abs_tol=1e-12), row


verify(sys.stdin.buffer.read(), sys.argv[1])
