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


def verify():
    expected = [["試料", "平均値"], ["A", "2.5"], ["B", "4"]]
    with ZipFile("input.xlsx") as before, ZipFile("updated.xlsx") as after:
        assert set(before.namelist()) == set(after.namelist())
        for name in before.namelist():
            if name not in ("xl/worksheets/sheet1.xml", "xl/workbook.xml"):
                assert before.read(name) == after.read(name), name
    book = openpyxl.load_workbook("updated.xlsx")
    sheet = book["集計"]
    assert sheet["C2"].value == "=B2+B3" and book.calculation.fullCalcOnLoad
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
