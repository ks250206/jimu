# 公開 API

`python tools/quality.py --update` で生成します。変更時は差分と互換性を確認してください。

## jimu.editor

~~~shiki
pub async fn edit(python: String, helper: String, source: String, target: String, operations: String) -> Result[String, String] effects { Async, Process }
pub async fn write_plan(path: String, operations: String) -> Result[Unit, String] effects { Async, FileSystem }
~~~

## jimu.emaku

~~~shiki
pub enum Shape { Styled(Rect, String, TextStyle), Drawing(Rect, String, String), Text(Rect, String), Picture(Rect, Array[Int]), Table(Rect, Array[Array[String]]), Plot(Rect, Chart) }
pub fn add_chart(s: Slide, r: Rect, c: Chart) -> Slide
pub fn add_picture(s: Slide, r: Rect, png: Array[Int]) -> Slide
pub fn add_shape(s: Slide, r: Rect, kind: String, color: String) -> Slide
pub fn add_slide(p: Presentation, s: Slide) -> Presentation
pub fn add_styled(s: Slide, r: Rect, body: String, style: TextStyle) -> Slide
pub fn add_table(s: Slide, r: Rect, rows: Array[Array[String]]) -> Slide
pub fn add_text(s: Slide, r: Rect, t: String) -> Slide
pub fn arrange(p: Presentation, order: Array[Int]) -> Result[Presentation, String]
pub fn build(p: Presentation) -> Result[ox.Package, String]
pub fn build_sized(p: Presentation, width: Int, height: Int) -> Result[ox.Package, String]
pub fn mm(x: Int, y: Int, w: Int, h: Int) -> Rect
pub fn presentation() -> Presentation
pub fn repeat_slide(p: ox.Package, index: Int, records: Array[Array[(String, String)]]) -> Result[ox.Package, String]
pub fn slide() -> Slide
pub fn slide_notes(p: ox.Package) -> Result[Array[String], String]
pub fn slide_text(p: ox.Package) -> Result[Array[Array[String]], String]
pub fn with_notes(s: Slide, notes: String) -> Slide
pub fn with_title(s: Slide, title: String) -> Slide
pub struct Chart { pub kind: zu.Kind = zu.Column, pub title: String = "", pub x_title: String = "", pub y_title: String = "", pub categories: Array[String], pub series: Array[(String, Array[F64])], }
pub struct Presentation { pub slides: Array[Slide] = [] }
pub struct Rect { pub x: Int, pub y: Int, pub w: Int, pub h: Int }
pub struct Slide { pub shapes: Array[Shape] = [], pub title: String = "", pub notes: String = "" }
pub struct TextStyle { pub points: Int = 20, pub font: String = "Yu Gothic", pub color: String = "19465A", pub bold: Bool = false, pub italic: Bool = false, pub bullet: Bool = false, pub align: String = "l", }
~~~

## jimu.lib

~~~shiki
pub fn context[T](operation: String, result: Result[T, String]) -> Result[T, Failure]
pub fn version() -> String
pub struct Failure { pub library: String, pub operation: String, pub detail: String }
~~~

## jimu.masu

~~~shiki
pub async fn fold_rows[T](path: String, name: String, initial: T, step: fn(T, Int, Map[String, Cell]) -> Result[T, String]) -> Result[T, String] effects { Async, FileSystem }
pub async fn write_rows(path: String, name: String, count: Int, generate: fn(Int) -> Array[Value]) -> Result[Unit, String] effects { Async, FileSystem }
pub async fn write_sheets(path: String, sheets: Array[SheetRows], styles: Array[Style]) -> Result[Unit, String] effects { Async, FileSystem }
pub enum Edit { InsertRow, DeleteRow, InsertColumn, DeleteColumn }
pub enum Typed { Scalar(Value), DateTime(String, F64), ClockValue(F64), Percent(F64) }
pub enum Validation { Choices(Array[String]), Between(F64, F64) }
pub enum Value { Blank, Text(String), Number(F64), Boolean(Bool), ErrorCode(String) }
pub fn add_chart(p: ox.Package, name: String, c: Chart) -> Result[ox.Package, String]
pub fn address(row: Int, col: Int) -> Result[String, String]
pub fn build(grids: Array[Grid], styles: Array[Style]) -> Result[ox.Package, String]
pub fn date_value(iso: String) -> Result[Value, String]
pub fn display(v: Value) -> String
pub fn edit_grid(g: Grid, op: Edit, index: Int) -> Result[Grid, String]
pub fn put_cell(p: ox.Package, name: String, at: String, value: Value) -> Result[ox.Package, String]
pub fn put_formula(p: ox.Package, name: String, at: String, formula: String) -> Result[ox.Package, String]
pub fn read_range(s: Sheet, start: String, end: String) -> Result[Array[Array[Cell]], String]
pub fn read_records(p: ox.Package, name: String, start: String, end: String) -> Result[Records, String]
pub fn repeat_row(p: ox.Package, name: String, index: Int, records: Array[Array[(String, Value)]]) -> Result[ox.Package, String]
pub fn set_cell(p: ox.Package, name: String, refname: String, value: Value) -> Result[ox.Package, String]
pub fn sheet(p: ox.Package, name: String) -> Result[Sheet, String]
pub fn sheet_names(p: ox.Package) -> Result[Array[String], String]
pub fn table(s: Sheet, start: String, end: String) -> Result[Array[Array[String]], String]
pub fn time_value(h: Int, m: Int, s: Int) -> Result[Value, String]
pub fn workbook(name: String, rows: Array[Array[Value]]) -> Result[ox.Package, String]
pub fn write_records(name: String, records: Records) -> Result[ox.Package, String]
pub struct Cell { pub value: Value, pub formula: Option[String] = None }
pub struct Chart { pub area: String, pub at: String, pub kind: zu.Kind = zu.Column, pub title: String = "", pub x_title: String = "", pub y_title: String = "", pub width: Int = 130, pub height: Int = 80, }
pub struct ColorScale { pub area: String, pub low: String, pub high: String }
pub struct Field { pub value: Value = Blank, pub formula: String = "", pub style: Int = 0, }
pub struct Grid { pub name: String, pub rows: Array[Array[Field]], pub widths: Array[F64] = [], pub heights: Array[F64] = [], pub merges: Array[String] = [], pub validations: Array[(String, Validation)] = [], pub scales: Array[ColorScale] = [], pub filter: String = "", pub freeze_rows: Int = 0, pub freeze_cols: Int = 0, pub charts: Array[Chart] = [], }
pub struct Records { pub columns: Array[String], pub rows: Array[Map[String, Typed]] }
pub struct Sheet { pub path: String, pub cells: Map[String, Cell] }
pub struct SheetRows { pub grid: Grid, pub count: Int, pub row: fn(Int) -> Array[Field] }
pub struct Style { pub font: String = "Calibri", pub size: Int = 11, pub bold: Bool = false, pub italic: Bool = false, pub color: String = "000000", pub fill: String = "", pub border: Bool = false, pub align: String = "general", pub wrap: Bool = false, pub format: String = "", }
~~~

## jimu.ooxml

~~~shiki
pub async fn open(path: String) -> Result[Package, String] effects { Async, FileSystem }
pub async fn save(p: Package, path: String) -> Result[Unit, String] effects { Async, FileSystem }
pub fn create(main: String, entries: Array[zip.Entry], types: Array[(String, String)]) -> Result[Package, String]
pub fn decode(data: Array[Int]) -> Result[Package, String]
pub fn element(p: Package, name: String) -> Result[xml.Element, String]
pub fn encode(p: Package) -> Result[Array[Int], String]
pub fn get(p: Package, name: String) -> Result[zip.Entry, String]
pub fn image_extension(data: Array[Int]) -> Result[String, String]
pub fn inspect(entries: Array[zip.Entry]) -> Result[Package, String]
pub fn loses_markup(raw: String) -> Bool
pub fn mime(s: String) -> String
pub fn office() -> String
pub fn part(path: String, body: String) -> Result[zip.Entry, String]
pub fn recalc(wb: xml.Element) -> xml.Element
pub fn rel(id: String, kind: String, target: String) -> String
pub fn rels(path: String, body: String) -> Result[zip.Entry, String]
pub fn render(p: Package, values: Array[(String, String)]) -> Result[Package, String]
pub fn resolve(source: String, target: String) -> Result[String, String]
pub fn rgb(s: String) -> Bool
pub fn target(p: Package, source: String, id: String, kind: String) -> Result[String, String]
pub fn text_nodes(el: xml.Element, tag: String) -> Array[String]
pub struct Link { pub source: String, pub id: String, pub kind: String, pub target: String }
pub struct Package { pub entries: Array[zip.Entry], pub types: Map[String, String], pub links: Array[Link], pub main: String, /* private fields */ }
~~~

## jimu.shorui

~~~shiki
pub enum Block { BreakPage, Hyperlink(String, String), Picture(Array[Int], Int, Int), Items(Array[String], Bool), Para(Paragraph), Table(Array[Array[String]]), LaidOut(Array[Array[String]], TableLayout) }
pub fn append(d: Document, p: Paragraph) -> Document
pub fn append_block(d: Document, block: Block) -> Document
pub fn append_heading(d: Document, s: String, level: Int) -> Document
pub fn append_layout(d: Document, rows: Array[Array[String]], layout: TableLayout) -> Document
pub fn append_table(d: Document, rows: Array[Array[String]]) -> Document
pub fn append_text(d: Document, s: String) -> Document
pub fn build(d: Document) -> Result[ox.Package, String]
pub fn build_page(d: Document, page: Page) -> Result[ox.Package, String]
pub fn document() -> Document
pub fn paragraphs(p: ox.Package) -> Result[Array[String], String]
pub fn repeat_paragraph(p: ox.Package, index: Int, records: Array[Array[(String, String)]]) -> Result[ox.Package, String]
pub fn repeat_row(p: ox.Package, table: Int, row: Int, records: Array[Array[(String, String)]]) -> Result[ox.Package, String]
pub fn tables(p: ox.Package) -> Result[Array[Array[Array[String]]], String]
pub struct Document { pub blocks: Array[Block] = [] }
pub struct Merge { pub row: Int, pub col: Int, pub rows: Int = 1, pub cols: Int = 1 }
pub struct Page { pub width: Int = 11906, pub height: Int = 16838, pub margin: Int = 1440, pub header: String = "", pub footer: String = "", pub page_numbers: Bool = false, }
pub struct Paragraph { pub runs: Array[Run], pub level: Int = 0, pub align: String = "", pub before: Int = 0, pub after: Int = 0, pub line: Int = 0, }
pub struct Run { pub text: String, pub bold: Bool = false, pub italic: Bool = false }
pub struct TableLayout { pub widths: Array[Int] = [], pub aligns: Array[String] = [], pub merges: Array[Merge] = [], pub header: Bool = true, }
~~~

## jimu.zu

~~~shiki
pub enum Kind { Column, Bar, Line, Pie, Scatter }
~~~
