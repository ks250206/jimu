"""Exercise the adapter independently of Office installations."""
from pathlib import Path
import sys
from zipfile import ZipFile
from docx import Document
from pptx import Presentation
from pptx.util import Mm
from openpyxl import Workbook, load_workbook
from PIL import Image

root = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(root / "tools"))
from office import calculate, edit

work = root / "target" / "editor"
work.mkdir(exist_ok=True, parents=True)
pic, newpic = work / "red.png", work / "green.png"
for path, color in [(pic, "red"), (newpic, "green")]:
    Image.new("RGB", (3, 3), color).save(path)

book = Workbook()
sheet = book.active
sheet.title = "Data"
sheet.append(["type", "number", "double"])
sheet.append(["{{key}}", "{{n}}", "=B2*2"])
book.save(work / "input.xlsx")
records = [{"key": "aa", "n": 1}, {"key": "bb", "n": 2}, {"key": "aa", "n": 3}]
target = work / "edited.xlsx"
ops = [
    dict(op="repeat", index=2, records=records),
    dict(op="columns", index=1, delta=1), dict(op="columns", index=1, delta=-1),
    dict(op="rows", index=1, delta=1), dict(op="rows", index=1, delta=-1),
    dict(op="name", name="Values", range="B2:B4"),
    dict(op="copy", name="Copy"), dict(op="rename", sheet="Copy", name="New"),
    dict(op="add", name="Extra"), dict(op="delete", sheet="Extra"),
    dict(op="chart", range="A1:B4", at="E1", title="Plot", kind="line"),
    dict(op="chart", range="A1:B4", at="E1", title="Plot", kind="bar", replace=0),
    dict(op="pivot", range="A1:B4", name="Report"),
    dict(op="calculate", cell="C4"),
]
assert edit(work / "input.xlsx", target, ops, True)[-1] == 6
book = load_workbook(target)
assert book.sheetnames == ["Data", "New", "Report"]
assert book["Data"]["C3"].value == "=B3*2"
assert len(book["Data"]._charts) == 1 and "Values" in book.defined_names
assert book["Report"]["B2"].value == 4 and len(book["Report"]._pivots) == 1
assert calculate(book["Data"], "=SUM(B2:B4)+AVERAGE(C2:C4)") == 10
assert calculate(book["Data"], "=(1+2)*3") == 9
before = target.read_bytes()
try:
    edit(target, target, [dict(op="bad")], True)
    raise AssertionError("accepted invalid edit")
except ValueError:
    assert before == target.read_bytes()
print("xlsx OK")

deck = Presentation()
slide = deck.slides.add_slide(deck.slide_layouts[6])
rect = [Mm(x) for x in (1, 2, 30, 20)]
title = slide.shapes.add_textbox(*rect)
title.name = "title"
title.text = "{{key}}"
slide.shapes.add_picture(str(pic), Mm(5), Mm(4)).name = "image"
slide.shapes.add_table(1, 1, *rect).name = "table"
deck.save(work / "input.pptx")
target = work / "edited.pptx"
ops = [
    dict(op="image", name="image", path=str(newpic)),
    dict(op="table", name="table", rows=[["Cell"]]),
    dict(op="notes", value="Note"), dict(op="notes"),
    dict(op="repeat", records=records), dict(op="text", name="title", value="Summary"),
    dict(op="chart", categories=["A", "B"], series={"X": [1, 2]}, kind="line", name="Plot", rect=[1, 1, 40, 40]),
    dict(op="chart_data", categories=["A", "B"], series={"X": [5, 6]}, name="Plot"),
    dict(op="transition", kind="fade"), dict(op="appear", name="title"),
    dict(op="add", layout=6),
]
assert edit(work / "input.pptx", target, [dict(slide=0, **op) for op in ops], True)[3] == "Note"
deck = Presentation(target)
assert len(deck.slides) == 5 and deck.slides[2].shapes[0].text == "bb"
assert deck.slides[0].shapes[3].has_chart
assert list(deck.slides[0].shapes[3].chart.series[0].values) == [5, 6]
assert deck.slides[1].shapes[1].image.blob == newpic.read_bytes()
assert deck.slides[1].shapes[2].table.cell(0, 0).text == "Cell"
assert b"<p:timing>" in ZipFile(target).read("ppt/slides/slide1.xml")
print("pptx OK")

doc = Document()
doc.add_paragraph("Title")
doc.add_paragraph("remove")
p = doc.add_paragraph("Hello {{k")
p.add_run("ey}}")
doc.add_table(2, 1).cell(1, 0).text = "{{n}}"
doc.add_picture(str(pic))
doc.save(work / "input.docx")
target = work / "edited.docx"
ops = [
    dict(op="style", name="Big", font="Arial", size=16),
    dict(op="paragraph", paragraph=0, value="Updated", style="Big"),
    dict(op="cell", table=0, row=0, column=0, value="Header"),
    dict(op="repeat", table=0, row=1, records=records),
    dict(op="image", index=0, path=str(newpic)),
    dict(op="if", paragraph=1, condition=False),
    dict(op="repeat", paragraph=1, records=records),
    dict(op="comment", paragraph=0, author="tester", value="Comment"),
    dict(op="insert", paragraph=0, author="tester", value="!"),
    dict(op="toc"), dict(op="heading", name="item", value="Data", number="1."),
    dict(op="ref", name="item"), dict(op="heading", name="next", value="Next"), dict(op="section", columns=2),
]
edit(work / "input.docx", target, ops, True)
doc = Document(target)
assert doc.paragraphs[0].style.name == "Big" and doc.paragraphs[2].text == "Hello bb"
assert doc.tables[0].cell(3, 0).text == "3" and len(doc.comments) == 1
assert len(doc.sections) == 2
body = ZipFile(target).read("word/document.xml")
assert all(mark in body for mark in (b"TOC", b"REF item", b"SEQ JimuHeading", b"w:ins ", b'w:num="2"'))
print("docx OK")
