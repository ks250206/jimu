"""Run from this directory with Shiki on PATH. Uses a fresh output directory."""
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


def verify():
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
