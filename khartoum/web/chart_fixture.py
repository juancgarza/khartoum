"""Validate DrawingML links and produce independently authored chart files."""
from pathlib import Path
import sys
from openpyxl import load_workbook, Workbook
from openpyxl.chart import Reference, LineChart, BarChart, PieChart
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker

path = Path(sys.argv[2])
if sys.argv[1] == "verify":
    workbook = load_workbook(path)
    ws = workbook.active
    charts = ws._charts
    assert [c.__class__.__name__ for c in charts] == [
        "BarChart", "BarChart", "LineChart", "AreaChart", "BarChart",
        "ScatterChart", "PieChart", "DoughnutChart"
    ]
    assert charts[1].barDir == "bar"
    assert charts[4].grouping == "stacked"
    for i, chart in enumerate(charts):
        assert len(chart.series) == (1 if i >= 6 else 2)
        assert chart.anchor._from.col == i % 2 * 4
        assert chart.anchor._from.row == 6 + (i // 2) * 15
        assert chart.title.tx.rich.p[0].r[0].t == f"Sales & quotas <{i}>"
        for j, series in enumerate(chart.series):
            col = "BC"[j]
            expected = f"'Barn''s costs'!${col}$2:${col}$5"
            values = series.yVal if i == 5 else series.val
            assert values.numRef.f == expected
            assert values.numRef.numCache.ptCount == 4
            source = series.xVal.numRef if i == 5 else series.cat.strRef
            assert source.f == "'Barn''s costs'!$A$2:$A$5"
            assert series.tx.strRef.f == f"'Barn''s costs'!${col}$1"
    print("openpyxl verified all eight native Excel charts and referenced ranges")
elif sys.argv[1] == "make":
    wb = Workbook()
    ws = wb.active
    ws.title = "Independent chart"
    for row in [["Name", "Q1", "Q2"], ["Hay", 20, 30], ["Feed", 65, 42], ["Shoes", 10, 16]]:
        ws.append(row)
    for i, cls in enumerate([LineChart, BarChart, PieChart]):
        chart = cls()
        chart.title = "Totals " + str(i)
        values = Reference(ws, min_col=2, max_col=2 if i == 2 else 3, min_row=1, max_row=4)
        chart.add_data(values, titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=4))
        if i == 0:
            chart.anchor = TwoCellAnchor(_from=AnchorMarker(col=1,row=5), to=AnchorMarker(col=7,row=16))
            ws.add_chart(chart)
        else:
            ws.add_chart(chart, "B" + str(6+13*i))
    wb.save(path)
