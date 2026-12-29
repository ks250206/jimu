"""Run from this directory with Shiki on PATH. Uses a fresh output directory."""
import io
import sys
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from zipfile import ZipFile

import docx
import openpyxl
import pptx
import xlsxwriter
from PIL import Image, ImageDraw
from pptx.opc.constants import RELATIONSHIP_TYPE as RT


def fixture():
    image = Image.new("RGB", (800, 400), "#f2f6fa")
    draw = ImageDraw.Draw(image)
    for i, (value, label) in enumerate([(2.5, "A"), (4, "B")]):
        y = 60 + i * 155
        draw.rectangle((100, y, 100 + value * 145, y + 100), fill="#00776f")
        draw.text((42, y + 25), label, fill="#19465a", font_size=40)
        draw.text((115 + value * 145, y + 25), str(value), fill="#19465a", font_size=40)
    image.save("chart.png")
    image.resize((32, 16)).save("photo.jpg")
    with open("photo.jpg", "ab") as photo:
        photo.write(bytes(4))
    with xlsxwriter.Workbook("input.xlsx") as book:
        sheet = book.add_worksheet("集計")
        sheet.set_column("A:C", 18)
        sheet.write_row("A1", ["試料", "平均値"])
        sheet.write_row("A2", ["A", 2])
        sheet.write("B2", 2, book.add_format({"num_format": "0.00"}))
        sheet.write_row("A3", ["B", 4])
        sheet.write_formula("C2", "=B2+B3", None, 6)
        extra = book.add_worksheet("図")
        extra.insert_image("A1", "chart.png")
    # Exercise the file reader beyond the 512 KiB in-memory decode limit.
    with ZipFile("input.xlsx", "a") as package:
        package.writestr("customXml/item1.xml", b"<extra>" + b" " * 540000 + b"</extra>")

    # Split tags at uncommon but valid whitespace and inside quoted attributes.
    row = "<row\nr='1' custom='a/>b'><c r='A1'><v>42</v></c></row >"
    for filename, body in [
        ("spaces.xlsx", row),
        ("duplicate.xlsx", row * 2),
        ("oversize.xlsx", row.replace("42", "1" * 262145)),
    ]:
        with ZipFile("input.xlsx") as source, ZipFile(filename, "w") as dest:
            for name in source.namelist():
                data = source.read(name)
                if name == "xl/worksheets/sheet1.xml":
                    data = f"<worksheet><sheetData >{body}</sheetData ></worksheet>".encode()
                dest.writestr(name, data)


    # The default template of python-docx has style sheets above 256 KiB.
    letter = docx.Document()
    letter.add_heading("{{name}}", 1)
    letter.add_table(1, 1).cell(0, 0).text = "{{name}}"
    letter.save("letter.docx")

    # Excel adds a calculation chain when it saves a workbook with formulas.
    book = openpyxl.Workbook()
    book.active.title = "集計"
    book.active.append([2, "=A1*2"])
    book.save("plain.xlsx")
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain"
    with ZipFile("plain.xlsx") as source, ZipFile("chain.xlsx", "w") as dest:
        for name in source.namelist():
            data = source.read(name).decode()
            if name == "[Content_Types].xml":
                data = data.replace("</Types>", f'<Override PartName="/xl/calcChain.xml" ContentType="{kind}"/></Types>')
            if name == "xl/_rels/workbook.xml.rels":
                data = data.replace("</Relationships>", f'<Relationship Id="rChain" Type="{rel}" Target="calcChain.xml"/></Relationships>')
            dest.writestr(name, data)
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        dest.writestr("xl/calcChain.xml", f'<calcChain xmlns="{main}"><c r="B1" i="1"/></calcChain>')


    # Templates with one row, one paragraph and one slide per record.
    with xlsxwriter.Workbook("invoice.xlsx") as book:
        sheet = book.add_worksheet("明細")
        total = book.add_worksheet("要約")
        money = book.add_format({"num_format": "#,##0", "border": 1})
        sheet.merge_range("A1:D1", "{{title}}")
        sheet.write_row("A2", ["品目", "単価", "数量", "金額"])
        sheet.set_row(2, 24)
        sheet.write_row("A3", ["{{item}} 様", "{{price}}", "{{count}}"], money)
        sheet.write_formula("D3", "=B3*C3", money)
        sheet.write("A4", "合計")
        sheet.write_formula("D4", "=SUM(D3:D3)", money)
        sheet.conditional_format("D3:D3", {"type": "data_bar"})
        sheet.print_area("A1:D4")
        total.write_formula("A1", "=明細!D4")
        chart = book.add_chart({"type": "column"})
        chart.add_series({"categories": "=明細!$A$3:$A$3", "values": "=明細!$D$3:$D$3"})
        sheet.insert_chart("F3", chart)
    items = docx.Document()
    items.add_paragraph("{{item}}: {{count}}", style="List Bullet")
    table = items.add_table(2, 2)
    for cell, text in zip(table._cells, ["品目", "数量", "{{item}}", "{{count}}"]):
        cell.text = text
    items.save("items.docx")
    deck = pptx.Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "{{item}}"
    slide.shapes.add_picture("chart.png", 0, 2000000)
    slide.notes_slide.notes_text_frame.text = "{{count}} 個"
    deck.slides.add_slide(deck.slide_layouts[5]).shapes.title.text = "終"
    deck.save("items.pptx")


def verify_templates():
    names, counts = ["りんご", "みかん", "柿"], ["3", "10", "2"]
    book = openpyxl.load_workbook("invoice_filled.xlsx")
    sheet = book["明細"]
    assert sheet["A1"].value == "請求書"
    prices = [120, 80, 200]
    for i, row in enumerate(sheet["A3:D5"]):
        n = i + 3
        assert [c.value for c in row] == [names[i] + " 様", prices[i], int(counts[i]), f"=B{n}*C{n}"]
        assert row[3].number_format == "#,##0" and sheet.row_dimensions[n].height == 24
    assert sheet["D6"].value == "=SUM(D3:D5)" and book["要約"]["A1"].value == "=明細!D6"
    assert sheet.print_area == "'明細'!$A$1:$D$6"
    assert [str(rule.sqref) for rule in sheet.conditional_formatting] == ["D3:D5"]
    old, new = sorted(sheet._charts, key=lambda chart: chart.anchor._from.row)
    assert old.series[0].val.numRef.f == "明細!$D$3:$D$5" and new.series[0].val.numRef.f == "'明細'!$B$3:$B$5"
    items = docx.Document("items_filled.docx")
    pairs = [list(pair) for pair in zip(names, counts)]
    assert [[c.text for c in row.cells] for row in items.tables[0].rows] == [["品目", "数量"], *pairs]
    assert [p.text for p in items.paragraphs] == [f"{a}: {b}" for a, b in pairs]
    assert {p.style.name for p in items.paragraphs} == {"List Bullet"}
    deck = pptx.Presentation("items_filled.pptx")
    assert [s.shapes.title.text for s in deck.slides] == [*names, "終"]
    copies = list(deck.slides)[:3]
    assert [s.notes_slide.notes_text_frame.text for s in copies] == [f"{n} 個" for n in counts]
    assert all(s.notes_slide.part.part_related_by(RT.SLIDE) is s.part for s in copies)
    assert {s.shapes[1].image.blob for s in copies} == {Path("chart.png").read_bytes()}


def verify_layouts():
    book = openpyxl.load_workbook("sheets.xlsx")
    assert book.sheetnames == ["月別", "備考"] and book["備考"]["A1"].value == "a < b"
    sheet = book["月別"]
    assert sheet.max_row == 13 and sheet.freeze_panes == "A2"
    assert [c.value for c in sheet[13]] == ["12月", 13000, "=B13/2"] and sheet["B13"].number_format == "#,##0"
    assert [len(chart.series) for chart in sheet._charts] == [2, 2]
    doc = docx.Document("layout.docx")
    layout = doc.paragraphs[0].paragraph_format
    assert layout.alignment == 2 and layout.line_spacing == 1.5
    assert (layout.space_before.pt, layout.space_after.pt) == (6, 12)
    table = doc.tables[0]
    assert [c.width.twips for c in table.columns] == [3000, 1200, 1200]
    assert table.cell(0, 0)._tc is table.cell(1, 0)._tc and table.cell(0, 1)._tc is table.cell(0, 2)._tc
    slide = pptx.Presentation("charts.pptx").slides[0]
    assert slide.shapes.title.text == "売上の推移"
    assert slide.notes_slide.notes_text_frame.text == "要点\n補足"
    chart = next(s for s in slide.shapes if s.has_chart).chart
    assert [(s.name, list(s.values)) for s in chart.plots[0].series] == [("東", [3, 5]), ("西", [2, 2.5])]
    data = openpyxl.load_workbook(io.BytesIO(chart.part.chart_workbook.xlsx_part.blob)).active
    assert list(data.values) == [(None, "東", "西"), ("1月", 3, 2), ("2月", 5, 2.5)]


def verify():
    verify_templates()
    verify_layouts()
    letter = docx.Document("filled.docx")
    assert letter.paragraphs[0].text == letter.tables[0].cell(0, 0).text == "試料 A"
    assert letter.paragraphs[0].style.name == "Heading 1"
    with ZipFile("letter.docx") as before, ZipFile("filled.docx") as after:
        assert before.read("word/styles.xml") == after.read("word/styles.xml")
    with ZipFile("unchained.xlsx") as archive:
        assert not any(b"calcChain" in name.encode() + archive.read(name) for name in archive.namelist())
    sheet = openpyxl.load_workbook("unchained.xlsx").active
    assert [cell.value for cell in sheet[1]] == [5, "=A1*2"]
    photo = Path("photo.jpg").read_bytes()
    assert pptx.Presentation("photo.pptx").slides[0].shapes[0].image.blob == photo
    with ZipFile("photo.docx") as archive:
        assert archive.read("word/media/image2.jpg") == photo
    assert openpyxl.load_workbook("stream.xlsx").active["B12"].value == "α>β"
    expected = [["試料", "平均値"], ["A", "2.5"], ["B", "4"]]
    with ZipFile("input.xlsx") as before, ZipFile("updated.xlsx") as after:
        assert set(before.namelist()) == set(after.namelist())
        for name in before.namelist():
            if name not in ("xl/worksheets/sheet1.xml", "xl/workbook.xml"):
                assert before.read(name) == after.read(name), name
    book = openpyxl.load_workbook("updated.xlsx")
    sheet = book["集計"]
    assert sheet["C2"].value == "=B2+B3" and book.calculation.fullCalcOnLoad
    saved = openpyxl.load_workbook("updated.xlsx", data_only=True)["集計"]
    assert saved["C2"].value is None and saved["B2"].value == 2.5
    assert sheet["B2"].number_format == "0.00"
    assert [[str(c.value) for c in row] for row in sheet["A1:B3"]] == expected
    report = docx.Document("report.docx")
    assert report.paragraphs[0].style.name == "Heading 1"
    assert report.paragraphs[1].text == " 測定結果 \n単位は V です。"
    assert [[c.text for c in r.cells] for r in report.tables[0].rows] == expected
    deck = pptx.Presentation("slides.pptx")
    assert len(deck.slides) == 2
    title, table = deck.slides[0].shapes
    assert title.text == report.paragraphs[0].text == "試料別の平均値"
    assert [[c.text for c in row.cells] for row in table.table.rows] == expected
    pic = deck.slides[1].shapes[0]
    assert [pic.left, pic.top, pic.width, pic.height] == [v * 36000 for v in (30, 25, 270, 135)]
    assert pic.image.blob == Path("chart.png").read_bytes()
    styled = openpyxl.load_workbook("styled.xlsx")
    assert styled.sheetnames == ["分析", "別紙"]
    assert styled["別紙"]["B3"].value == "追加"
    grid = styled.active
    assert grid["A1"].value == "分析 & 結果" and grid["A1"].font.bold
    assert grid["A1"].fill.fgColor.rgb == "FF19465A"
    assert grid["A2"].value.strftime("%Y-%m-%d") == "2026-02-28"
    assert grid["A3"].value == "=B2*100" and grid["B2"].number_format == "0.0%"
    assert grid.freeze_panes == "A2" and grid.auto_filter.ref == "A2:B3"
    assert "A1:B1" in grid.merged_cells and grid.row_dimensions[1].height == 24
    numeric, choices = grid.data_validations.dataValidation
    assert numeric.type == "decimal" and str(numeric.sqref) == "B2:B20"
    assert (float(numeric.formula1), float(numeric.formula2)) == (0, 1)
    assert choices.type == "list" and choices.formula1 == '"合格,再確認"'
    scale = grid.conditional_formatting["B2:B20"][0].colorScale
    assert [c.rgb for c in scale.color] == ["FFF9BD66", "FF00776F"]
    doc = docx.Document("styled.docx")
    assert doc.sections[0].header.paragraphs[0].text == "分析 & 結果"
    assert len(doc.inline_shapes) == 1 and len(doc.paragraphs) == 5
    assert doc.paragraphs[1]._p.pPr.numPr is not None
    custom = pptx.Presentation("styled.pptx")
    assert custom.slide_width == 9144000
    caption = custom.slides[0].shapes[1]
    assert caption.text == "分析 & 結果" and caption.text_frame.paragraphs[0].runs[0].font.bold
    for slide in deck.slides:
        assert slide.slide_layout.slide_master


if __name__ == "__main__":
    root = Path(__file__).resolve().parent
    with tempfile.TemporaryDirectory(dir=root) as tmp:
        os.chdir(tmp)
        shutil.copy(root / "policy.json", ".")
        fixture()
        command = ["shiki", "run", str(root), "--policy", "policy.json", *sys.argv[1:]]
        subprocess.run(command, check=True)
        verify()
        print("XLSX, PPTX and DOCX verified")
