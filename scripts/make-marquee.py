#!/usr/bin/env python3
"""Regenerate the synthetic saved-sources exercise with openpyxl 3.1.5.

No original data files are needed. The signed settlement, formula answers,
and both external input caches are independent parts of an XLSX package.
"""
import datetime as dt
import io
import json
from pathlib import Path
import re
from xml.etree import ElementTree as ET
import zipfile

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

OUT = Path(__file__).resolve().parents[1] / "khartoum" / "examples"
SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
ET.register_namespace("r", REL)
ET.register_namespace("dc", "http://purl.org/dc/elements/1.1/")
CURRENCY = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
INK, WINE, RED, IVORY = "20181B", "451822", "9A213C", "FFF8EA"


def xml(node, ns=SS):
    ET.register_namespace("", ns)
    return ET.tostring(node, encoding="utf-8", xml_declaration=True)


def linked(book, parts, index, label, values):
    rels = ET.fromstring(parts["xl/_rels/workbook.xml.rels"])
    tag = f"rIdSource{index}"
    ET.SubElement(rels, "Relationship", Id=tag, Type=REL+"/externalLink",
                  Target=f"externalLinks/externalLink{index}.xml")
    parts["xl/_rels/workbook.xml.rels"] = xml(rels, PKG)
    ET.SubElement(book, "externalReference", {"{"+REL+"}id": tag})
    doc = ET.Element("externalLink", xmlns=SS)
    source = ET.SubElement(doc, "externalBook", {"{"+REL+"}id": "rId1"})
    ET.SubElement(ET.SubElement(source, "sheetNames"), "sheetName", val=label)
    block = ET.SubElement(ET.SubElement(source, "sheetDataSet"), "sheetData", sheetId="0")
    for y, cells in enumerate(values, 2):
        row = ET.SubElement(block, "row", r=str(y))
        for x, value in enumerate(cells):
            kind = "str" if isinstance(value, str) else "n"
            c = ET.SubElement(row, "cell", r=chr(65+x)+str(y), t=kind)
            ET.SubElement(c, "v").text = str(value)
    key = f"externalLink{index}.xml"
    parts["xl/externalLinks/"+key] = xml(doc)
    types = ET.fromstring(parts["[Content_Types].xml"])
    ET.SubElement(types, "Override", PartName="/xl/externalLinks/"+key,
                  ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml")
    parts["[Content_Types].xml"] = xml(types, CT)
    rels = ET.Element("Relationships", xmlns=PKG)
    ET.SubElement(rels, "Relationship", Id="rId1", Type=REL+"/externalLinkPath",
                  Target="Marquee-"+label+".xlsx", TargetMode="External")
    parts[f"xl/externalLinks/_rels/{key}.rels"] = xml(rels, PKG)


def create():
    wb = Workbook()
    s = wb.active
    s.title = "Settlement"
    s.sheet_view.showGridLines = False
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.sheet_properties.tabColor = RED
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToWidth = s.page_setup.fitToHeight = 1
    s.print_area = "A1:H18"
    wb.properties.creator = "Khartoum"
    wb.properties.created = dt.datetime(2026, 1, 1)
    wb.calculation.fullCalcOnLoad = False
    cached = {}

    def cell(address, value, *, fill="FFFDF8", color=INK, size=11, bold=False, align="left", fmt=None, answer=None):
        if ":" in address:
            s.merge_cells(address)
            address = address.split(":")[0]
        dst = s[address]
        dst.value = value
        dst.font = Font(name="Calibri", bold=bold, size=size, color="FF"+color)
        dst.fill = PatternFill("solid", fgColor="FF"+fill)
        dst.alignment = Alignment(horizontal=align, vertical="center", indent=int(align != "center"))
        if fmt:
            dst.number_format = fmt
        if answer is not None:
            cached[address] = answer

    for col, width in zip("ABCDEFGH", [14, 17, 13, 13, 16, 14, 16, 20]):
        s.column_dimensions[col].width = width
    for i, height in enumerate([24, 41, 11, 21, 36, 13, 23, 21, 30, 30, 30, 30, 9, 10, 31, 13, 24, 25], 1):
        s.row_dimensions[i].height = height
    cell("A1:H1", "MARQUEE     /     RIALTO CINEMA                                          SATURDAY   •   CLOSE  014",
         fill=WINE, color=IVORY, size=10, bold=True)
    cell("A2:H2", "Box office settlement", color=IVORY, fill=WINE, size=22, bold=True)
    for left, right, title, fx, result in [
        ("A", "B", "TICKET SALES", "=SUM(E9:E12)", 3440),
        ("C", "D", "DISTRIBUTOR", "=SUM(F9:F12)", 516),
        ("E", "F", "HOUSE NET", "=A5-C5", 2924),
        ("G", "H", "SIGNED PAYOUT", '=IFERROR(IF(ABS(E5-G15)<0.005,"MATCH","CHECK"),"LINKS MISSING")', "MATCH")
    ]:
        dark = left == "E"
        bg = RED if dark else "F3E9DA"
        fg = IVORY if dark else WINE
        cell(f"{left}4:{right}4", title, fill=bg, color=fg, size=9, bold=True)
        cell(f"{left}5:{right}5", fx, answer=result, fill=bg, color=fg, size=15 if left == "G" else 18,
             bold=True, fmt=None if left == "G" else CURRENCY)
    cell("A7:H7", "ADMISSIONS      /      FOUR SCREENINGS", color=IVORY, fill=INK, size=10, bold=True)
    for col, heading in zip("ABCDEFGH", ["Start", "Screen", "Admitted", "Ticket", "Gross", "Fee", "House", "Status"]):
        cell(col+"8", heading, fill="EAD7D7", color=WINE, bold=True, size=10, align="left" if col in "AB" else "right")
    counts, rates = [], []
    for j, (time, screen, web, door, ticket) in enumerate([
            ("11:30", "Auditorium 1", 31, 11, 16), ("14:15", "Gallery", 21, 16, 24),
            ("17:45", "Auditorium 1", 42, 22, 18), ("21:00", "Gallery", 25, 3, 26)]):
        row = j+9
        counts.append([time, web, door])
        rates.append([screen, ticket])
        sold = web+door
        gross = sold*ticket
        fee = gross*15/100
        bg = "FFFDF8" if j % 2 == 0 else "F8F2EA"
        cell(f"A{row}", time, fill=bg)
        cell(f"B{row}", screen, fill=bg)
        for col, fx, result in [
            ("C", f"=SUM('[1]Counts'!B{j+2}:C{j+2})", sold),
            ("D", f"='[2]Rates'!B{j+2}", ticket),
            ("E", f"=C{row}*D{row}", gross),
            ("F", f"=ROUND(E{row}*$D$15,2)", fee),
            ("G", f"=E{row}-F{row}", gross-fee),
            ("H", f'=IFERROR(IF(G{row}>0,"CLEARED","CHECK"),"OFFLINE")', "CLEARED")]:
            cell(f"{col}{row}", fx, answer=result, fill=bg, align="right",
                 color=RED if col in "CD" else INK, bold=col == "G", fmt=CURRENCY if col in "DEFG" else None)
    cell("A15:C15", "Distribution rate", fill="F3E9DA", bold=True)
    cell("D15", "='[2]Rates'!$B$6", answer=0.15, fill="F3E9DA", color=RED, fmt="0%", align="right", bold=True)
    cell("E15:F15", "Signed payout", fill=WINE, color=IVORY, bold=True)
    cell("G15:H15", 2924, fmt=CURRENCY, fill=WINE, color=IVORY, size=14, align="right", bold=True)
    cell("A17:H17", "SOURCE NOTES", color=RED, size=10, bold=True)
    cell("A18:H18", "Admitted combines online and door sales. Check the house net against the signed payout before closing.", size=11)
    rates.append(["Distribution", 0.15])
    with io.BytesIO() as buffer:
        wb.save(buffer)
        with zipfile.ZipFile(buffer) as z:
            parts = {name: z.read(name) for name in z.namelist()}
    parts["docProps/core.xml"] = re.sub(b"<dcterms:modified[^>]*>[^<]+",
        lambda m: m.group().split(b">")[0]+b">2026-01-01T00:00:00Z", parts["docProps/core.xml"])
    # Use the font sequence accepted by the Open XML SDK validator.
    styles = ET.fromstring(parts["xl/styles.xml"])
    tags = ["b", "i", "strike", "sz", "color", "name", "family", "charset", "scheme"]
    for font in styles.findall("{*}fonts/{*}font"):
        font[:] = sorted(font, key=lambda el: tags.index(el.tag.split("}")[-1]))
    parts["xl/styles.xml"] = xml(styles)
    book = ET.fromstring(parts["xl/workbook.xml"])
    refs = ET.Element("externalReferences")
    book.insert(list(book).index(book.find("{*}sheets"))+1, refs)
    linked(refs, parts, 1, "Counts", counts)
    linked(refs, parts, 2, "Rates", rates)
    parts["xl/workbook.xml"] = xml(book)
    grid = ET.fromstring(parts["xl/worksheets/sheet1.xml"])
    for c in grid.findall(".//{*}c"):
        if c.get("r") not in cached:
            continue
        answer = cached[c.get("r")]
        c.find("{*}v").text = str(answer)
        c.set("t", "str" if isinstance(answer, str) else "n")
    parts["xl/worksheets/sheet1.xml"] = xml(grid)
    with zipfile.ZipFile(OUT/"Marquee.xlsx", "w") as z:
        for path, data in sorted(parts.items()):
            part = zipfile.ZipInfo(path)
            part.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(part, data)
    job = {"format":"khartoum.recipe/v1","steps":[
        {"tool":"check_links"},
        {"tool":"check_cells","args":{"checks":[
            {"address":"Settlement!A5","expected":3440},
            {"address":"Settlement!C5","expected":516},
            {"address":"Settlement!E5","expected":2924},
            {"address":"Settlement!G5","expected":"MATCH"},
            {"address":"Settlement!D15","expected":0.15}]}},
        {"tool":"check_excel","args":{"requireMatch":True}}]}
    (OUT/"Marquee.khrecipe.json").write_text(json.dumps(job, indent=2)+"\n", encoding="utf-8")


if __name__ == "__main__":
    create()
