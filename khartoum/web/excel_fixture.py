"""Create and verify a non-Khartoum workbook for Excel interchange tests."""
from datetime import date, datetime
from pathlib import Path
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName


def make(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Quarter's data"
    lookup = wb.create_sheet("Lookup")
    lookup.append(["ID", "Rate"])
    lookup.append(["A", .20])
    lookup.append(["B", .05])
    lookup.sheet_state = "hidden"
    ws.append(["ID", "Label", "Qty", "Unit cost", "Total", "Sold", "Status"])
    ws.append(["000782", "Bridle", 2, 45.50, "=C2*D2", date(2026, 6, 20), "Open"])
    ws.append(["007533", "Boots", 7, 32.85, "=C3*D3", date(2026, 6, 22), "Done"])
    ws["A4"] = "+123"
    ws["B4"] = "=1+2"
    ws["B4"].data_type = "s"
    ws["C4"] = "TRUE"
    ws["D4"] = "'red"
    ws["E4"] = "=SUM(E2:E3)"
    ws["F4"] = "=E4*Lookup!$B$2"
    ws["G4"] = "Hold"
    ws["A5"] = "Line 1\nLine 2"
    ws["A5"].alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
    ws["B5"] = "résumé, 馬 🐎"
    ws["C5"] = True
    ws["D5"] = .125
    ws["D5"].number_format = "0.0%"
    ws["E5"] = "=SUM(Revenue)"
    ws["F5"] = "Notes"
    ws["F5"].comment = Comment("Talk to Sam & Jo <today>", "Jamie")
    ws["G5"] = "Invoice"
    ws["G5"].hyperlink = "https://example.org/invoices?id=23&v=2"
    ws.merge_cells("A7:D8")
    ws["A7"] = "End of report"
    ws["A7"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A7"].font = Font(name="Georgia", size=16, color="FF13684D", bold=True, strike=True)
    ws["A7"].fill = PatternFill("solid", fgColor="FFCEF0DD")
    ws["C2"].border = Border(bottom=Side(style="thin", color="FF2A6272"))
    ws["C2"].font = Font(name="Arial", size=15, italic=True, underline="single")
    ws["D2"].number_format = ws["E2"].number_format = '"$"#,##0.00'
    ws["G20"].fill = PatternFill("solid", fgColor="FF118877")
    ws["CZ12000"] = "=E4"
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["J"].hidden = True
    ws.row_dimensions[5].height = 40
    ws.row_dimensions[6].hidden = True
    ws.freeze_panes = "B2"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "FF19866E"
    ws.auto_filter.ref = "A1:G4"
    dv = DataValidation(type="list", formula1='"Open,Done,Hold"', allow_blank=True)
    dv.add("G2:G4")
    ws.add_data_validation(dv)
    num = DataValidation(type="whole", operator="between", formula1="0", formula2="100", allow_blank=True)
    num.add("C2:C3")
    ws.add_data_validation(num)
    ws.conditional_formatting.add("E2:E4", CellIsRule(operator="greaterThan", formula=["100"], fill=PatternFill("solid", fgColor="FF92CB94")))
    ws.conditional_formatting.add("C2:C3", ColorScaleRule(start_type="min", start_color="FFEBC79B", end_type="max", end_color="FF38995C"))
    wb.defined_names.add(DefinedName("Revenue", attr_text="'Quarter''s data'!$E$2:$E$3"))
    wb.save(path)


def verify(path):
    wb = load_workbook(path)
    assert wb.sheetnames == ["Quarter's data", "Lookup"]
    ws = wb.worksheets[0]
    assert [ws[a].value for a in ("A2", "A3", "A4", "B4", "C4", "D4")] == ["000782", "007533", "+123", "=1+2", "TRUE", "'red"]
    assert ws["B4"].data_type == "s"
    assert ws["C5"].value is True
    assert ws["B5"].value == "résumé, 馬 🐎"
    assert ws["F2"].value.date() == date(2026,6,20)
    assert ws["E2"].value == "=C2*D2"
    assert ws["E5"].value == "=SUM(Revenue)"
    assert ws["CZ12000"].value == "=E4"
    assert "Revenue" in wb.defined_names
    assert "A7:D8" in ws.merged_cells
    assert ws["A7"].font.name == "Georgia" and ws["A7"].font.sz == 16 and ws["A7"].font.strike
    assert ws["A5"].alignment.wrap_text and ws["A5"].alignment.vertical == "top"
    assert ws["C2"].font.italic and ws["C2"].font.underline
    assert ws["C2"].border.bottom.style == "thin"
    assert ws["D5"].number_format == "0.0%"
    assert ws["G20"].fill.fgColor.rgb[-6:].upper() == "118877"
    assert ws["G5"].hyperlink.target == "https://example.org/invoices?id=23&v=2"
    assert ws["F5"].comment.text == "Talk to Sam & Jo <today>"
    assert wb["Lookup"].sheet_state == "hidden"
    assert ws.freeze_panes == "B2" and ws.sheet_view.showGridLines is False
    assert ws.column_dimensions["J"].hidden and ws.row_dimensions[6].hidden
    assert abs(ws.column_dimensions["B"].width - 25) < 0.5
    assert abs(ws.row_dimensions[5].height - 40) < 1
    assert ws.auto_filter.ref == "A1:G4"
    assert len(ws.data_validations.dataValidation) == 2
    assert len(ws.conditional_formatting) == 2
    cached = load_workbook(path, data_only=True).worksheets[0]
    assert cached["E2"].value == 91
    assert abs(cached["CZ12000"].value - 320.95) < 1e-8
    print("Independent openpyxl round trip passed")


if __name__ == "__main__":
    task, path = sys.argv[1:]
    (make if task == "make" else verify)(Path(path))
