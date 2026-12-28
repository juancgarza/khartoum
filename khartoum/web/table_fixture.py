"""Validate the production writer and supply an independent table fixture."""
import sys
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo
from openpyxl.worksheet.filters import AutoFilter


def check(path):
    workbook = load_workbook(path)
    sheet = workbook["Order book"]
    orders = sheet.tables["Orders"]
    assert orders.ref == "A2:E6"
    assert orders.totalsRowCount == 1
    assert orders.autoFilter.ref == "A2:E5"
    assert orders.autoFilter.filterColumn[0].filters.filter == ["East"]
    assert orders.tableColumns[4].totalsRowFunction == "sum"
    formula = "[[#This Row],[Units]]*[[#This Row],[Unit price]]"
    assert orders.tableColumns[4].calculatedColumnFormula.text == formula
    assert sheet["E4"].value == "=Orders[[#This Row],[Units]]*Orders[[#This Row],[Unit price]]"
    assert sheet["E6"].value == "=SUBTOTAL(109,Orders[Total])"
    assert workbook["Report"]["A1"].value == "=SUM(Orders[Total])"
    assert workbook["Report"]["D1"].value == "=_xlfn.AGGREGATE(9,0,Orders[Total])"
    cached = load_workbook(path, data_only=True)
    assert cached["Order book"]["E6"].value == 66
    assert cached["Report"]["A1"].value == 149


def write(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales ledger"
    columns = ["Units", "Unit price", "Amount"]
    formula = "Orders[[#This Row],[Units]]*Orders[[#This Row],[Unit price]]"
    sheet.append([None] * 6 + ["=SUM(Orders[Amount])"])
    sheet.append([])
    sheet.append([None] + columns)
    sheet.append([None, 2, 5, "=" + formula])
    sheet.append([None, 3, 6, "=" + formula])
    sheet.append([None, "Total", None, "=SUBTOTAL(109,Orders[Amount])"])
    table = Table(displayName="Orders", ref="B3:D6", totalsRowCount=1)
    table.autoFilter = AutoFilter(ref="B3:D5")
    table.tableColumns = [TableColumn(id=i, name=name) for i, name in enumerate(columns, 1)]
    table.tableColumns[0].totalsRowLabel = "Total"
    table.tableColumns[2].totalsRowFunction = "sum"
    table.tableColumns[2].calculatedColumnFormula = TableFormula(attr_text=formula)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)
    workbook.save(path)


if __name__ == "__main__":
    {"check": check, "write": write}[sys.argv[1]](sys.argv[2])
