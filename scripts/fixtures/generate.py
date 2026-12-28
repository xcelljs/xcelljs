"""Generates the synthetic xlsx fixtures in fixtures/xlsx.

Requires: openpyxl, xlsxwriter (pip install openpyxl xlsxwriter).

    python3 scripts/fixtures/generate.py

Outputs are committed, so this only needs to run when fixtures change:

    python3 scripts/fixtures/generate.py xlsxwriter-values synthetic-cells
Real-world files saved by Excel, LibreOffice, Google Sheets or Numbers go in
fixtures/xlsx as well and are described in fixtures/manifest.json by hand.
"""

import datetime
import re
import io
import struct
import zipfile
import zlib
from pathlib import Path

import openpyxl
import xlsxwriter
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT = Path(__file__).resolve().parents[2] / "fixtures" / "xlsx"
FIXED_DATE = datetime.datetime(2026, 1, 1)


def tiny_png() -> bytes:
    """A valid 2x2 red PNG, built by hand so no image library is needed."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    raw = b"".join(b"\x00" + b"\xff\x00\x00" * 2 for _ in range(2))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", 2, 2, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def openpyxl_basic() -> None:
    wb = openpyxl.Workbook()
    wb.properties.created = FIXED_DATE
    wb.properties.modified = FIXED_DATE
    ws = wb.active
    ws.title = "Data"
    ws.append(["이름", "수량", "단가", "합계", "날짜"])
    for i in range(1, 21):
        ws.append([f"품목 {i}", i, i * 1.5, f"=B{i + 1}*C{i + 1}", datetime.date(2026, 1, i)])
    ws["A1"].font = Font(bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws["B2"].border = Border(bottom=Side(style="thin"))
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["E2"].number_format = "yyyy-mm-dd"
    ws.merge_cells("G1:H2")
    ws["G1"] = "merged"
    ws["A2"].comment = Comment("메모", "xcelljs")
    ws.freeze_panes = "A2"
    wb.create_sheet("Empty")
    wb.defined_names["Total"] = openpyxl.workbook.defined_name.DefinedName("Total", attr_text="Data!$D$2:$D$21")
    wb.save(OUT / "openpyxl-basic.xlsx")


def xlsxwriter_features() -> None:
    wb = xlsxwriter.Workbook(OUT / "xlsxwriter-features.xlsx")
    wb.set_properties({"created": FIXED_DATE})
    ws = wb.add_worksheet("Report")
    bold = wb.add_format({"bold": True, "bg_color": "#DDEBF7"})
    ws.write_row(0, 0, ["Region", "Q1", "Q2", "Q3"], bold)
    rows = [["North", 10, 20, 30], ["South", 15, 25, 35], ["East", 5, 10, 15]]
    for r, row in enumerate(rows, start=1):
        ws.write_row(r, 0, row)
    ws.add_table(5, 0, 8, 3, {"name": "Sales", "columns": [{"header": h} for h in ["Region", "Q1", "Q2", "Q3"]]})
    chart = wb.add_chart({"type": "column"})
    chart.add_series({"categories": "=Report!$A$2:$A$4", "values": "=Report!$B$2:$B$4", "name": "Q1"})
    ws.insert_chart("F2", chart)
    ws.insert_image("F20", "red.png", {"image_data": io.BytesIO(tiny_png())})
    ws.write_comment("A1", "Header comment")
    ws.data_validation("B2:B4", {"validate": "integer", "criteria": "between", "minimum": 0, "maximum": 100})
    ws.conditional_format("B2:D4", {"type": "3_color_scale"})
    ws.write_url("A12", "https://github.com/exceljs/exceljs", string="ExcelJS")
    ws.write_formula("B5", "=SUM(B2:B4)", None, 30)
    ws.autofilter("A1:D4")
    ws.set_column("A:A", 18)
    ws.set_landscape()
    ws.set_header("&CReport")
    ws.protect()
    wb.add_worksheet("Notes").write("A1", "second sheet")
    wb.close()


def xlsxwriter_constant_memory() -> None:
    wb = xlsxwriter.Workbook(OUT / "xlsxwriter-constant-memory.xlsx", {"constant_memory": True})
    wb.set_properties({"created": FIXED_DATE})
    ws = wb.add_worksheet()
    for r in range(2000):
        ws.write_row(r, 0, [r, f"row {r}", r * 0.5, r % 2 == 0])
    wb.close()


def synthetic_preservation() -> None:
    """A macro-enabled package carrying parts xcelljs does not model.

    The VBA project is fake bytes, so Excel may refuse to run (or even open)
    it; this fixture tests package-level preservation, not Excel rendering.
    """
    base = io.BytesIO()
    wb = xlsxwriter.Workbook(base, {"in_memory": True})
    wb.set_properties({"created": FIXED_DATE})
    wb.add_worksheet().write("A1", "=1+1")
    wb.close()

    src = zipfile.ZipFile(io.BytesIO(base.getvalue()))
    parts = {name: src.read(name) for name in src.namelist()}

    ct = parts["[Content_Types].xml"].decode()
    ct = ct.replace(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    )
    extra_types = (
        '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
        '<Override PartName="/xl/calcChain.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>'
        '<Override PartName="/customXml/itemProps1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>'
        '<Override PartName="/docProps/custom.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
    )
    parts["[Content_Types].xml"] = ct.replace("</Types>", extra_types + "</Types>").encode()

    rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    wb_rels = parts["xl/_rels/workbook.xml.rels"].decode()
    wb_rels = wb_rels.replace(
        "</Relationships>",
        f'<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
        f'<Relationship Id="rIdCalc" Type="{rel}/calcChain" Target="calcChain.xml"/>'
        f'<Relationship Id="rIdCustomXml" Type="{rel}/customXml" Target="../customXml/item1.xml"/>'
        "</Relationships>",
    )
    parts["xl/_rels/workbook.xml.rels"] = wb_rels.encode()
    root_rels = parts["_rels/.rels"].decode().replace(
        "</Relationships>",
        f'<Relationship Id="rIdCustom" Type="{rel}/custom-properties" Target="docProps/custom.xml"/>'
        "</Relationships>",
    )
    parts["_rels/.rels"] = root_rels.encode()

    parts["xl/vbaProject.bin"] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(range(256)) * 4
    parts["xl/calcChain.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A1" i="1"/></calcChain>'
    )
    parts["customXml/item1.xml"] = b'<?xml version="1.0"?><data xmlns="urn:example">custom &amp; preserved</data>'
    parts["customXml/itemProps1.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
        b'<ds:datastoreItem ds:itemID="{00000000-0000-0000-0000-000000000001}" '
        b'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>'
    )
    parts["customXml/_rels/item1.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" '
        b'Target="itemProps1.xml"/></Relationships>'
    )
    parts["docProps/custom.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
        b'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        b'<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Project">'
        b"<vt:lpwstr>xcelljs</vt:lpwstr></property></Properties>"
    )
    parts["xl/media/이미지.png"] = tiny_png()

    order = ["[Content_Types].xml"] + [n for n in parts if n != "[Content_Types].xml"]
    with zipfile.ZipFile(OUT / "synthetic-preservation.xlsm", "w", zipfile.ZIP_DEFLATED) as out:
        out.writestr(zipfile.ZipInfo("customXml/", date_time=(1980, 1, 1, 0, 0, 0)), b"")
        for name in order:
            info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_STORED if name.endswith(".png") else zipfile.ZIP_DEFLATED
            out.writestr(info, parts[name])


def xlsxwriter_values() -> None:
    """Every cell value type XlsxWriter can write, for the value oracle (dump_values.py)."""
    wb = xlsxwriter.Workbook(OUT / "xlsxwriter-values.xlsx")
    wb.set_properties({"created": FIXED_DATE})
    ws = wb.add_worksheet("Values")
    bold = wb.add_format({"bold": True})
    red = wb.add_format({"color": "#C00000", "italic": True})
    date = wb.add_format({"num_format": "yyyy-mm-dd"})
    datetime_fmt = wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss.000"})
    time_fmt = wb.add_format({"num_format": "hh:mm"})
    korean_date = wb.add_format({"num_format": 'yyyy"년" m"월" d"일"'})
    literal = wb.add_format({"num_format": '0.00 "days"'})
    ws.write_string("A1", "plain")
    ws.write_string("A2", "  leading and trailing  ")
    ws.write_string("A3", "line one\nline two")
    ws.write_string("A4", "_x0041_ literal escape")
    ws.write_string("A5", "control \x01 char")
    ws.write_string("A6", "한글 😀 text")
    ws.write_rich_string("A7", "normal ", bold, "bold", " and ", red, "red italic")
    ws.write_number("B1", 42)
    ws.write_number("B2", -0.1)
    ws.write_number("B3", 1.2345678901234567e-300)
    ws.write_number("B4", 9.87654321e21)
    ws.write_number("B5", 3.5, literal)
    ws.write_boolean("C1", True)
    ws.write_boolean("C2", False)
    ws.write_formula("D1", "=NA()", None, "#N/A")
    ws.write_formula("D2", "=1/0", None, "#DIV/0!")
    ws.write_formula("D3", '="text"&"result"', None, "textresult")
    ws.write_formula("D4", "=TRUE()", None, True)
    ws.write_formula("D5", "=SUM(B1:B2)", None, 41.9)
    ws.write_array_formula("D6:D7", "{=B1:B2*2}", None, 84)
    ws.write_datetime("E1", datetime.datetime(2024, 2, 29), date)
    ws.write_datetime("E2", datetime.datetime(2024, 3, 5, 14, 30, 15, 250000), datetime_fmt)
    ws.write_datetime("E3", datetime.datetime(1900, 1, 1), date)
    ws.write_datetime("E4", datetime.datetime(1900, 2, 28), date)
    ws.write_datetime("E5", datetime.datetime(1900, 3, 1), date)
    ws.write_number("E6", 0.75, time_fmt)
    ws.write_datetime("E7", datetime.datetime(2026, 11, 5), korean_date)
    ws.write_number("E8", 45000, wb.add_format({"num_format": 14}))
    ws.write_blank("F1", None, bold)
    wb.close()

    wb = xlsxwriter.Workbook(OUT / "xlsxwriter-date1904.xlsx", {"date_1904": True})
    wb.set_properties({"created": FIXED_DATE})
    ws = wb.add_worksheet()
    date = wb.add_format({"num_format": "yyyy-mm-dd hh:mm"})
    ws.write_datetime("A1", datetime.datetime(1904, 1, 1), date)
    ws.write_datetime("A2", datetime.datetime(2024, 2, 29, 12, 0), date)
    ws.write_number("A3", 100, date)
    wb.close()


SYNTHETIC_SHEET = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><x:dimension ref="A1:D6"/><x:sheetViews><x:sheetView workbookViewId="0"/></x:sheetViews><x:sheetFormatPr defaultRowHeight="15"/><x:cols><x:col min="1" max="1" width="20" customWidth="1"/></x:cols><x:sheetData><x:row r="1" spans="1:4"><x:c r="A1" t="inlineStr"><x:is><x:t>inline</x:t></x:is></x:c><x:c r="B1"><x:v>1</x:v></x:c><x:c r="C1"><x:f t="shared" ref="C1:C3" si="0">B1*10</x:f><x:v>10</x:v></x:c><x:c r="D1" t="str"><x:f>"a"&amp;"b"</x:f><x:v>ab</x:v></x:c></x:row><x:row r="2"><x:c r="A2" t="inlineStr"><x:is><x:r><x:rPr><x:b/><x:sz val="11"/><x:rFont val="Calibri"/></x:rPr><x:t>rich</x:t></x:r><x:r><x:t xml:space="preserve"> inline</x:t></x:r></x:is></x:c><x:c r="B2"><x:v>2</x:v></x:c><x:c r="C2"><x:f t="shared" si="0"/><x:v>20</x:v></x:c></x:row><x:row><x:c t="inlineStr"><x:is><x:t>no refs</x:t></x:is></x:c><x:c><x:v>3</x:v></x:c><x:c r="C3"><x:f t="shared" si="0"/><x:v>30</x:v></x:c></x:row><x:row r="5" ht="30" customHeight="1"><x:c r="A5" t="e"><x:v>#REF!</x:v></x:c><x:c r="B5" t="b"><x:v>1</x:v></x:c></x:row><x:row r="6"><x:c r="B6" s="0"/><x:c r="D6"><x:v>1E-3</x:v></x:c></x:row></x:sheetData><x:mergeCells count="1"><x:mergeCell ref="A5:A6"/></x:mergeCells><x:pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><x:extLst><x:ext uri="{00000000-0000-0000-0000-000000000000}"><keep xmlns="urn:xcelljs:test">unknown extension</keep></x:ext></x:extLst></x:worksheet>"""


def synthetic_cells() -> None:
    """A sheet written the way the .NET OpenXML SDK does (x: prefix), with
    shared formulas, inline strings, rows and cells without r attributes."""
    base = io.BytesIO()
    wb = xlsxwriter.Workbook(base, {"in_memory": True})
    wb.set_properties({"created": FIXED_DATE})
    wb.add_worksheet("Cells").write("A1", "placeholder")
    wb.close()
    src = zipfile.ZipFile(io.BytesIO(base.getvalue()))
    with zipfile.ZipFile(OUT / "synthetic-cells.xlsx", "w", zipfile.ZIP_DEFLATED) as out:
        for name in src.namelist():
            data = SYNTHETIC_SHEET.encode() if name == "xl/worksheets/sheet1.xml" else src.read(name)
            if name == "xl/sharedStrings.xml":
                continue
            if name == "[Content_Types].xml":
                data = data.replace(
                    b'<Override PartName="/xl/sharedStrings.xml" '
                    b'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
                    b"",
                )
            if name == "xl/_rels/workbook.xml.rels":
                data = re.sub(rb'<Relationship Id="[^"]+" Type="[^"]+/sharedStrings" Target="[^"]+"/>', b"", data)
            out.writestr(zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)


RANGES_SHEET = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:F3"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="2" width="20" bestFit="1"/></cols><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a1</t></is></c><c r="B1" t="inlineStr"><is><t>b1</t></is></c><c r="C1" t="inlineStr"><is><t>c1</t></is></c><c r="D1" t="inlineStr"><is><t>d1</t></is></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>A2<!-- kept -->+1</f><v>2</v></c><c r="C2" t="inlineStr"><is><t>c2</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>a3</t></is></c><c r="F3" t="inlineStr"><is><t>f3</t></is></c></row></sheetData><hyperlinks><hyperlink ref="A1:C1" r:id="rId1"/><hyperlink ref="F1:F3" r:id="rId1"/></hyperlinks><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>"""


def synthetic_ranges() -> None:
    """A sheet carrying what only a file can carry.

    Hyperlinks over ranges, one along a row and one down a column (Excel
    writes one when a link is applied to several cells at once; neither
    xlsxwriter nor openpyxl can), an XML
    comment inside <f>, and a column width with no customWidth beside
    bestFit. Each is something a reader must keep and a writer must not
    invent.
    """
    base = io.BytesIO()
    wb = xlsxwriter.Workbook(base, {"in_memory": True})
    wb.set_properties({"created": FIXED_DATE})
    wb.add_worksheet("Ranges").write_url("A1", "https://example.com", string="go")
    wb.close()
    src = zipfile.ZipFile(io.BytesIO(base.getvalue()))
    with zipfile.ZipFile(OUT / "synthetic-ranges.xlsx", "w", zipfile.ZIP_DEFLATED) as out:
        for name in src.namelist():
            if name == "xl/sharedStrings.xml":
                continue
            data = RANGES_SHEET.encode() if name == "xl/worksheets/sheet1.xml" else src.read(name)
            if name == "[Content_Types].xml":
                data = data.replace(
                    b'<Override PartName="/xl/sharedStrings.xml" '
                    b'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
                    b"",
                )
            if name == "xl/_rels/workbook.xml.rels":
                data = re.sub(rb'<Relationship Id="[^"]+" Type="[^"]+/sharedStrings" Target="[^"]+"/>', b"", data)
            out.writestr(zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)


GENERATORS = {
    "openpyxl-basic": openpyxl_basic,
    "xlsxwriter-features": xlsxwriter_features,
    "xlsxwriter-constant-memory": xlsxwriter_constant_memory,
    "synthetic-preservation": synthetic_preservation,
    "xlsxwriter-values": xlsxwriter_values,
    "synthetic-cells": synthetic_cells,
    "synthetic-ranges": synthetic_ranges,
}

if __name__ == "__main__":
    import sys

    OUT.mkdir(parents=True, exist_ok=True)
    # Pass generator names to regenerate only those (outputs are committed).
    for name in sys.argv[1:] or GENERATORS:
        GENERATORS[name]()
    print("fixtures written to", OUT)
