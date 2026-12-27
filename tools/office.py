"""Optional file editor. Run with python -I office.py source.ext destination.ext.

stdin is a JSON list of operations. All indices are zero based except Excel
addresses and row/column numbers. The destination is published after validation.
"""
from copy import copy, deepcopy
import json
import math
import os
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile
from zipfile import ZipFile

TOKEN = re.compile(r"\{\{([^{}]+)\}\}")


def render(text, values):
    if not isinstance(text, str):
        return text
    match = TOKEN.fullmatch(text)
    if match:
        return values[match[1]]
    return TOKEN.sub(lambda m: str(values[m[1]]), text)


def literal(cell, value):
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def calculate(ws, formula, ancestors=()):
    """Small arithmetic grammar over local numeric cells, with cycle detection."""
    from openpyxl.formula import Tokenizer
    from openpyxl.utils import range_boundaries
    tokens = iter(t for t in Tokenizer(formula).items if t.type != "WHITE-SPACE")
    current = next(tokens, None)

    def pop():
        nonlocal current
        token, current = current, next(tokens, None)
        if token is None:
            raise ValueError("incomplete formula")
        return token

    def values(ref):
        left, top, right, bottom = range_boundaries(ref)
        if not all((left, top, right, bottom)) or (right-left+1)*(bottom-top+1) > 1000000:
            raise ValueError("expected a bounded range")
        for row in ws.iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=right):
            for cell in row:
                if cell.coordinate in ancestors:
                    raise ValueError("circular reference")
                if cell.data_type == "f":
                    yield calculate(ws, cell.value, ancestors + (cell.coordinate,))
                elif type(cell.value) in (float, int):
                    yield cell.value
                elif cell.data_type == "e":
                    raise ValueError(cell.coordinate)

    def expression(precedence=0):
        token = pop()
        if token.subtype == "NUMBER":
            result = float(token.value)
        elif token.subtype == "RANGE" and ":" not in token.value:
            result = next(values(token.value), 0)
        elif token.type == "OPERATOR-PREFIX":
            result = expression(3) * (-1 if token.value == "-" else 1)
        elif token.value == "(":
            result = expression()
            if pop().value != ")":
                raise ValueError("missing closing parenthesis")
        elif token.type == "FUNC" and token.subtype == "OPEN":
            args = []
            while True:
                if current and current.subtype == "RANGE" and ":" in current.value:
                    args.extend(values(pop().value))
                else:
                    args.append(expression())
                sep = pop().value
                if sep == ")":
                    break
                if sep != ",":
                    raise ValueError("invalid arguments")
            result = {"SUM": sum, "MIN": min, "MAX": max, "COUNT": len,
                      "AVERAGE": lambda a: sum(a)/len(a)}[token.value[:-1].upper()](args)
        else:
            raise ValueError("unsupported formula token " + token.value)
        while current and current.type == "OPERATOR-INFIX":
            level = {"+": 1, "-": 1, "*": 2, "/": 2}[current.value]
            if level <= precedence:
                break
            op = pop().value
            other = expression(level)
            if op == "+":
                result += other
            elif op == "-":
                result -= other
            elif op == "*":
                result *= other
            else:
                result /= other
        return result

    result = expression()
    if current or not math.isfinite(result):
        raise ValueError("unsupported or non-finite formula")
    return result


def pivot(book, ws, op):
    """One categorical row field and one SUM measure with a real OOXML cache."""
    from openpyxl.pivot import table as t, cache as c, record as r
    rows = [[cell.value for cell in row] for row in ws[op["range"]]]
    if len(rows) < 2 or len(rows[0]) != 2 or not all(isinstance(v, str) and v for v in rows[0]):
        raise ValueError("pivot needs two column headers and data")
    key, measure = rows[0]
    totals, records, indices = {}, [], {}
    for label, value in rows[1:]:
        if not isinstance(label, str) or type(value) not in (int, float):
            raise ValueError("expected string and number")
        index = indices.setdefault(label, len(indices))
        totals[label] = totals.get(label, 0) + value
        records.append(r.Record(_fields=[r.Index(v=index), r.Number(v=value)]))
    target = book.create_sheet(op["name"])
    caption = "Sum of " + measure
    target.append([key, caption])
    for name, value in totals.items():
        target.append([None, value])
        literal(target.cell(target.max_row, 1), name)
    target.append(["Grand Total", sum(totals.values())])
    src = c.WorksheetSource(sheet=ws.title, ref=op["range"])
    fields = [c.CacheField(name=key, sharedItems=c.SharedItems(_fields=[c.Text(v=k) for k in totals])),
              c.CacheField(name=measure, sharedItems=c.SharedItems(containsNumber=True, containsString=False))]
    cache = c.CacheDefinition(cacheSource=c.CacheSource(type="worksheet", worksheetSource=src),
                              cacheFields=fields, recordCount=len(records), saveData=True)
    cache.records = r.RecordList(r=records)
    items = [t.FieldItem(x=i) for i in range(len(totals))] + [t.FieldItem(t="default")]
    row_items = [t.RowColItem(x=[t.Index(v=i)]) for i in range(len(totals))]
    next_id = 1 + max((p.cacheId for sh in book for p in sh._pivots), default=0)
    table = t.TableDefinition(name=f"JimuPivot{next_id}", cacheId=next_id, dataCaption="Values",
        location=t.Location(ref=target.dimensions, firstHeaderRow=1, firstDataRow=1, firstDataCol=1),
        pivotFields=[t.PivotField(axis="axisRow", items=items), t.PivotField(dataField=True)],
        rowFields=[t.RowColField(x=0)], rowItems=row_items + [t.RowColItem(t="grand", x=[t.Index(v=0)])],
        colItems=[t.RowColItem(t="data", x=[t.Index(v=0)])],
        dataFields=[t.DataField(name=caption, fld=1, subtotal="sum")])
    table.cache = cache
    target.add_pivot(table)


def shift(ws, row_axis, index, delta):
    """Move local A1 formula references with an insertion or deletion."""
    from openpyxl.formula import Tokenizer
    from openpyxl.utils import column_index_from_string, get_column_letter
    limit = 1048576 if row_axis else 16384
    extent = ws.max_row if row_axis else ws.max_column
    if index < 1 or index > limit or not delta or abs(delta) > limit:
        raise ValueError("invalid edit")
    if delta > 0 and max(index - 1, extent) + delta > limit:
        raise ValueError("edit exceeds worksheet bounds")
    if delta < 0 and index - delta - 1 > limit:
        raise ValueError("invalid deletion")
    if ws.merged_cells.ranges:
        raise ValueError("unmerge cells before shifting worksheet data")

    def adjust(ref):
        m = re.fullmatch(r"(\$?)([A-Z]+)(\$?)([1-9][0-9]*)", ref)
        if not m:
            raise ValueError("unsupported reference " + ref)
        col_abs, col, row_abs, row = m.groups()
        n = int(row) if row_axis else column_index_from_string(col)
        if n < index:
            return ref
        if n + delta < index or n + delta > limit:
            raise ValueError("deleted or out-of-bounds reference " + ref)
        if row_axis:
            row = str(n + delta)
        else:
            col = get_column_letter(n + delta)
        return col_abs + col + row_abs + row

    for sheet in ws.parent:
        for cell in list(sheet._cells.values()):
            if cell.data_type != "f":
                continue
            position = cell.row if row_axis else cell.column
            if sheet == ws and delta < 0 and index <= position < index - delta:
                continue
            tokens = Tokenizer(cell.value).items
            for token in tokens:
                if token.subtype == "RANGE":
                    prefix, sep, address = token.value.rpartition("!")
                    if (not sep and sheet == ws) or (sep and prefix.strip("'").replace("''", "'").casefold() == ws.title.casefold()):
                        token.value = prefix + sep + ":".join(adjust(v) for v in address.split(":"))
            cell.value = "=" + "".join(t.value for t in tokens)
    move = (ws.insert_rows if delta > 0 else ws.delete_rows) if row_axis else (ws.insert_cols if delta > 0 else ws.delete_cols)
    move(index, abs(delta))


def excel(book, op):
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.utils import quote_sheetname, absolute_coordinate
    from openpyxl.formula.translate import Translator
    action = op["op"]
    ws = book[op["sheet"]] if "sheet" in op else book.active
    if action in ("add", "copy", "rename", "pivot"):
        others = [sh.title.casefold() for sh in book if action != "rename" or sh != ws]
        if not op["name"] or len(op["name"]) > 31 or op["name"].casefold() in others:
            raise ValueError("invalid or duplicate sheet name")
    if action == "add":
        book.create_sheet(op["name"])
    elif action == "copy":
        book.copy_worksheet(ws).title = op["name"]
    elif action == "rename":
        ws.title = op["name"]
    elif action == "delete":
        if len(book.worksheets) == 1:
            raise ValueError("cannot delete the last worksheet")
        book.remove(ws)
    elif action == "name":
        area = quote_sheetname(ws.title) + "!" + absolute_coordinate(op["range"])
        book.defined_names.add(DefinedName(op["name"], attr_text=area))
    elif action == "unname":
        del book.defined_names[op["name"]]
    elif action == "set":
        literal(ws[op["cell"]], op["value"])
    elif action in ("rows", "columns"):
        shift(ws, action == "rows", op["index"], op["delta"])
    elif action == "repeat":
        start, records = op["index"], op["records"]
        if len(records) != 1:
            shift(ws, True, start + (1 if records else 0), len(records)-1)
        if records:
            template = [copy(cell) for cell in ws[start]]
            for offset, record in enumerate(records):
                for source in template:
                    cell = ws.cell(start + offset, source.column)
                    cell._style = copy(source._style)
                    if source.data_type == "f":
                        cell.value = Translator(source.value, origin=source.coordinate).translate_formula(cell.coordinate)
                    else:
                        literal(cell, render(source.value, record))
    elif action == "chart":
        chart = {"bar": BarChart, "line": LineChart}[op["kind"]]()
        data = Reference(ws, range_string=quote_sheetname(ws.title) + "!" + op["range"])
        chart.add_data(Reference(ws, min_col=data.min_col+1, min_row=data.min_row,
                                 max_col=data.max_col, max_row=data.max_row), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=data.min_col, min_row=data.min_row+1, max_row=data.max_row))
        chart.title = op.get("title")
        if "replace" in op:
            del ws._charts[op["replace"]]
        ws.add_chart(chart, op["at"])
    elif action == "pivot":
        pivot(book, ws, op)
    elif action == "calculate":
        return calculate(ws, ws[op["cell"]].value)
    else:
        raise ValueError(action)


def replace_text(paragraph, text):
    runs = paragraph.runs
    if runs:
        runs[0].text = text
        for run in runs[1:]:
            run.text = ""
    else:
        paragraph.add_run().text = text


def fill_paragraph(paragraph, values):
    # Locate tokens before substitution so replacement text is never re-parsed.
    runs = paragraph.runs
    text = "".join(run.text for run in runs)
    spans = []
    start = 0
    for run in runs:
        spans.append((start, start + len(run.text), run))
        start += len(run.text)
    for token in reversed(list(TOKEN.finditer(text))):
        for start, end, run in spans:
            if start < token.end() and end > token.start():
                value = str(values[token[1]]) if start <= token.start() else ""
                run.text = run.text[:max(0, token.start()-start)] + value + run.text[token.end()-start:]


def clone_slide(deck, slide, values):
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.oxml.ns import qn
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    if any(s.has_chart or s.shape_type == MSO_SHAPE_TYPE.GROUP for s in slide.shapes):
        raise ValueError("repeating charts or grouped shapes is unsupported")
    target = deck.slides.add_slide(slide.slide_layout)
    tree = target.shapes._spTree
    for shape in list(target.shapes):
        tree.remove(shape.element)
    for source in slide.shapes:
        element = deepcopy(source.element)
        for node in element.iter():
            for attr in ("r:embed", "r:id", "r:link"):
                key = qn(attr)
                if key in node.attrib:
                    rel = slide.part.rels[node.get(key)]
                    if rel.reltype not in (RT.IMAGE, RT.HYPERLINK):
                        raise ValueError("unsupported template relationship")
                    dest = rel.target_ref if rel.is_external else rel.target_part
                    node.set(key, target.part.relate_to(dest, rel.reltype, rel.is_external))
        tree.insert_element_before(element, "p:extLst")
    for shape in target.shapes:
        frames = []
        if shape.has_text_frame:
            frames.append(shape.text_frame)
        if shape.has_table:
            frames.extend(cell.text_frame for cell in shape.table.iter_cells())
        for frame in frames:
            for paragraph in frame.paragraphs:
                fill_paragraph(paragraph, values)
    if slide.has_notes_slide:
        target.notes_slide.notes_text_frame.text = render(slide.notes_slide.notes_text_frame.text, values)


def slides(deck, op):
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import qn, nsdecls
    from pptx.util import Mm
    action = op["op"]
    if action == "add":
        master = deck.slide_masters[op.get("master", 0)]
        layout = master.slide_layouts[op["layout"]]
        deck.slides.add_slide(layout)
        return
    slide = deck.slides[op["slide"]]
    if action == "repeat":
        for record in op["records"]:
            clone_slide(deck, slide, record)
        return
    if action == "notes":
        frame = slide.notes_slide.notes_text_frame
        if "value" in op:
            frame.text = op["value"]
        return frame.text
    if action in ("chart", "chart_data"):
        data = CategoryChartData()
        data.categories = op["categories"]
        for name, numbers in op["series"].items():
            if len(numbers) != len(data.categories):
                raise ValueError("chart series length mismatch")
            data.add_series(name, numbers)
        if action == "chart_data":
            matches = [s for s in slide.shapes if s.name == op["name"] and s.has_chart]
            if len(matches) != 1:
                raise ValueError("chart name missing or ambiguous")
            matches[0].chart.replace_data(data)
            return
        kind = {"line": XL_CHART_TYPE.LINE, "bar": XL_CHART_TYPE.COLUMN_CLUSTERED}[op["kind"]]
        shape = slide.shapes.add_chart(kind, *(Mm(x) for x in op["rect"]), data)
        shape.name = op["name"]
        return
    if action == "transition":
        kind = {"fade": "fade", "wipe": "wipe", "cut": "cut"}[op["kind"]]
        root = slide.element
        old = root.find(qn("p:transition"))
        if old is not None:
            root.remove(old)
        root.insert_element_before(parse_xml(f'<p:transition {nsdecls("p")}><p:{kind}/></p:transition>'), "p:timing", "p:extLst")
        return
    matches = [s for s in slide.shapes if s.name == op["name"]]
    if len(matches) != 1:
        raise ValueError("shape name missing or ambiguous")
    shape = matches[0]
    if action == "text":
        replace_text(shape.text_frame.paragraphs[op.get("paragraph", 0)], op["value"])
    elif action == "table":
        for y, row in enumerate(op["rows"]):
            for x, value in enumerate(row):
                shape.table.cell(y, x).text = str(value)
    elif action == "image":
        _, rid = slide.part.get_or_add_image_part(op["path"])
        shape.element.xpath(".//a:blip")[0].set(qn("r:embed"), rid)
    elif action == "appear":
        if slide.element.find(qn("p:timing")) is not None:
            raise ValueError("slide already has timing")
        timing = parse_xml(f"""<p:timing {nsdecls('p')}><p:tnLst><p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
          <p:par><p:cTn id="2" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="afterEffect">
          <p:stCondLst><p:cond delay="500"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr>
          <p:cTn id="3" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{shape.shape_id}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>
          <p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>
          </p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>""")
        slide.element.insert_element_before(timing, "p:extLst")
    else:
        raise ValueError(action)


def word(doc, op):
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    from docx.table import _Row
    from docx.text.paragraph import Paragraph

    def node(tag, **attrs):
        element = OxmlElement("w:" + tag)
        for attr, value in attrs.items():
            element.set(qn("w:" + attr), str(value))
        return element

    action = op["op"]
    if action == "cell":
        doc.tables[op["table"]].cell(op["row"], op["column"]).text = str(op["value"])
    elif action == "image":
        pic = doc.inline_shapes[op["index"]]
        rid, _ = doc.part.get_or_add_image(op["path"])
        pic._inline.xpath(".//a:blip")[0].set(qn("r:embed"), rid)
    elif action == "style":
        style = doc.styles.add_style(op["name"], WD_STYLE_TYPE.PARAGRAPH)
        style.font.name = op["font"]
        style.font.size = Pt(op["size"])
        style.font.bold = op.get("bold", False)
    elif action == "section":
        section = doc.add_section()
        columns = section._sectPr.find(qn("w:cols"))
        if columns is None:
            columns = node("cols")
            section._sectPr.append(columns)
        if not 1 <= op["columns"] <= 45:
            raise ValueError("invalid column count")
        columns.set(qn("w:num"), str(op["columns"]))
    elif action == "repeat" and "table" in op:
        table = doc.tables[op["table"]]
        base = table.rows[op["row"]]._tr
        for values in op["records"]:
            tr = deepcopy(base)
            base.addprevious(tr)
            for cell in _Row(tr, table).cells:
                for p in cell.paragraphs:
                    fill_paragraph(p, values)
        base.getparent().remove(base)
    elif action in ("toc", "ref"):
        code = 'TOC \\o "1-3" \\h \\z \\u' if action == "toc" else "REF " + op["name"] + " \\h"
        p = doc.add_paragraph()
        p._p.append(node("fldSimple", instr=code, dirty="true"))
    elif action == "heading":
        name = op["name"]
        if not re.fullmatch("[A-Za-z][A-Za-z0-9_]{0,39}", name):
            raise ValueError("invalid bookmark")
        marks = doc.element.xpath("//w:bookmarkStart")
        if any(m.get(qn("w:name")) == name for m in marks):
            raise ValueError("duplicate bookmark")
        i = 1 + max((int(m.get(qn("w:id"))) for m in marks), default=0)
        p = doc.add_heading("", level=op.get("level", 1))
        p._p.append(node("bookmarkStart", id=i, name=name))
        if "number" in op:
            p.add_run(str(op["number"]) + " ")
        else:
            # SEQ updates automatically when the author refreshes fields.
            p._p.append(node("fldSimple", instr="SEQ JimuHeading", dirty="true"))
            p.add_run(" ")
        p.add_run(op["value"])
        p._p.append(node("bookmarkEnd", id=i))
    else:
        p = doc.paragraphs[op["paragraph"]]
        if action == "paragraph":
            if "value" in op:
                replace_text(p, op["value"])
            if "style" in op:
                p.style = op["style"]
        elif action == "if":
            if not op["condition"]:
                p._p.getparent().remove(p._p)
        elif action == "repeat":
            for record in op["records"]:
                el = deepcopy(p._p)
                p._p.addprevious(el)
                fill_paragraph(Paragraph(el, p._parent), record)
            p._p.getparent().remove(p._p)
        elif action == "comment":
            doc.add_comment(p.runs, text=op["value"], author=op["author"])
        elif action == "insert":
            ids = doc.element.xpath("//w:ins/@w:id | //w:del/@w:id")
            change = node("ins", id=1 + max(map(int, ids), default=0), author=op["author"])
            run = p.add_run(op["value"])
            change.append(run._r)
            p._p.append(change)
        else:
            raise ValueError(action)


def edit(source, target, operations, overwrite=False):
    source, target = Path(source), Path(target)
    if not isinstance(operations, list) or not all(isinstance(op, dict) for op in operations):
        raise ValueError("expected a list of operations")
    if source.suffix.lower() != target.suffix.lower():
        raise ValueError("output extension must match input")
    if not overwrite and target.exists():
        raise FileExistsError(target)
    with ZipFile(source) as package:
        if sum(part.file_size for part in package.infolist()) > 256 * 1024**2:
            raise ValueError("package exceeds 256 MiB")
        if any(name.lower().endswith("vbaproject.bin") or name.startswith("_xmlsignatures/") for name in package.namelist()):
            raise ValueError("unsupported macros or signatures")
    if source.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook as load
        handler = excel
    elif source.suffix.lower() == ".pptx":
        from pptx import Presentation as load
        handler = slides
    elif source.suffix.lower() == ".docx":
        from docx import Document as load
        handler = word
    else:
        raise ValueError("expected xlsx, pptx or docx")
    document = load(source)
    results = []
    for i, operation in enumerate(operations):
        try:
            results.append(handler(document, operation))
        except Exception as exc:
            raise ValueError(f"operation {i} ({operation.get('op')}): {exc}") from exc
    with NamedTemporaryFile(dir=target.parent, suffix=target.suffix, delete=False) as file:
        tmp = Path(file.name)
    try:
        document.save(tmp)
        load(tmp)
        if overwrite:
            os.replace(tmp, target)
        else:
            os.link(tmp, target)
    finally:
        tmp.unlink(missing_ok=True)
    return results


if __name__ == "__main__":
    try:
        print(json.dumps(edit(sys.argv[1], sys.argv[2], json.load(sys.stdin), sys.argv[3:] == ["--replace"])))
    except Exception as exc:
        sys.exit(str(exc))
