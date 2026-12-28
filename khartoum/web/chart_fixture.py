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
        assert len(chart.series) == (1 if i == 6 else 2)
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
elif sys.argv[1] == "types":
    from openpyxl.chart import AreaChart, RadarChart, BubbleChart, Series
    w = load_workbook(path)
    combo = w["Lab"]._charts[0]._charts
    assert [type(c).__name__ for c in combo] == ["BarChart", "LineChart"]
    assert [len(c.series) for c in combo] == [2, 2]
    assert combo[1].y_axis.axId == 202 and combo[1].y_axis.axPos == "r"
    charts = w["Types"]._charts
    assert len(charts) == 12
    assert charts[0].barDir == "bar" and charts[0].grouping == "stacked"
    assert charts[1].grouping == charts[4].grouping == charts[6].grouping == "percentStacked"
    assert charts[7].radarStyle == "marker" and charts[8].radarStyle == "filled"
    assert charts[9].series[0].bubbleSize.numRef.f == "'Types'!$C$2:$C$5"
    assert [len(c.series) for c in charts[-2:]] == [4, 3]
    print("openpyxl verified the combo axes, grouping modes, bubble sizes and HLC/OHLC")
    w = Workbook()
    s = w.active
    s.title = "Data"
    for row in [["X","Y","Size"], [1, 20, 1], [2, 40, 4], [3, 33, 6], [4, 21, 8]]:
        s.append(row)
    def cells(col, start=2):
        return Reference(s, min_col=col, min_row=start, max_row=5)
    first = BarChart()
    first.add_data(cells(2, 1), titles_from_data=True)
    first.set_categories(cells(1))
    second = LineChart()
    second.y_axis.axId = 300
    second.y_axis.axPos = "r"
    second.y_axis.crosses = "max"
    second.add_data(cells(3, 1), titles_from_data=True)
    second.set_categories(cells(1))
    first += second
    s.add_chart(first,"A7")
    area = AreaChart(grouping="percentStacked")
    radar = RadarChart(radarStyle="filled")
    for chart in [area,radar]:
        chart.add_data(Reference(s,min_col=2,max_col=3,min_row=1,max_row=5),titles_from_data=True)
        chart.set_categories(cells(1))
    bubbles = BubbleChart()
    bubbles.series.append(Series(cells(2),xvalues=cells(1),zvalues=cells(3)))
    s.add_chart(area,"J7")
    s.add_chart(bubbles,"A23")
    s.add_chart(radar,"J23")
    w.save(path)
