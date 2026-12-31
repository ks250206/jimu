---
title: API リファレンス
description: Jimu（事務）の全公開モジュール（jimu.lib・ooxml・masu・emaku・shorui・zu・editor）の型・列挙型・関数シグネチャ一覧。
---

`jimu`（v0.2.0 系）の公開 API 一覧です。リポジトリ内の `API.md`（`python tools/quality.py --update` で生成・検証）および `src/*.shiki` の実装と照合しています。

> `jimu.formula`（`src/formula.shiki`）は `pub(pkg)` のみで構成されるパッケージ内部モジュールです。外部からは `jimu.masu` の `repeat_row` 経由で利用されます。

## `jimu`（`jimu.lib`）

ライブラリ情報と、既存の `Result[T, String]` に操作名の文脈を付与するための補助型・関数です。

```shiki
pub struct Failure { pub library: String, pub operation: String, pub detail: String }

pub fn version() -> String
pub fn context[T](operation: String, result: Result[T, String]) -> Result[T, Failure]
```

| 識別子 | 説明 |
|---|---|
| `Failure` | `library`（`"jimu"`）・`operation`・`detail` を保持する構造化エラー |
| `version()` | ライブラリのバージョン文字列（`"0.2.0"`）を返す |
| `context(operation, result)` | `Err(detail)` を `Err(Failure { library: "jimu", operation, detail })` へ変換する |

## `jimu.ooxml`

XLSX・PPTX・DOCX に共通する OOXML パッケージ（ZIP と XML 部品・リレーションシップ）の読み書き、検査、テンプレート差し込みを行います。

### 型

```shiki
pub struct Link { pub source: String, pub id: String, pub kind: String, pub target: String }

pub struct Package {
  pub entries: Array[zip.Entry],
  pub types: Map[String, String],
  pub links: Array[Link],
  pub main: String,
  /* private fields */
}
```

### ファイル・バイト配列入出力とテンプレート差し込み

```shiki
pub async fn open(path: String) -> Result[Package, String] effects { Async, FileSystem }
pub async fn save(p: Package, path: String) -> Result[Unit, String] effects { Async, FileSystem }

pub fn decode(data: Array[Int]) -> Result[Package, String]
pub fn encode(p: Package) -> Result[Array[Int], String]
pub fn render(p: Package, values: Array[(String, String)]) -> Result[Package, String]
```

| 関数 | 説明 |
|---|---|
| `open(path)` | OOXML ファイルを部品単位で展開・検査して開く（各部品 2 MiB、合計 16 MiB、4096 部品まで） |
| `save(p, path)` | `Package` を新規ファイルへ保存する（既存パスでは失敗） |
| `decode(data)` | ZIP バイト配列を展開・検査して `Package` を作る（合計 512 KiB、4096 部品まで） |
| `encode(p)` | `Package` を ZIP バイト配列へ変換する |
| `render(p, values)` | 3 形式共通で `{{key}}` プレースホルダーを置換する（分割 Run・改行・Excel 再計算要求に対応） |

### パッケージ構築・部品アクセス・ユーティリティ

```shiki
pub fn create(main: String, entries: Array[zip.Entry], types: Array[(String, String)]) -> Result[Package, String]
pub fn inspect(entries: Array[zip.Entry]) -> Result[Package, String]
pub fn get(p: Package, name: String) -> Result[zip.Entry, String]
pub fn element(p: Package, name: String) -> Result[xml.Element, String]
pub fn target(p: Package, source: String, id: String, kind: String) -> Result[String, String]
pub fn resolve(source: String, target: String) -> Result[String, String]
pub fn part(path: String, body: String) -> Result[zip.Entry, String]
pub fn rel(id: String, kind: String, target: String) -> String
pub fn rels(path: String, body: String) -> Result[zip.Entry, String]
pub fn office() -> String
pub fn mime(s: String) -> String
pub fn rgb(s: String) -> Bool
pub fn image_extension(data: Array[Int]) -> Result[String, String]
pub fn text_nodes(el: xml.Element, tag: String) -> Array[String]
pub fn recalc(wb: xml.Element) -> xml.Element
pub fn loses_markup(raw: String) -> Bool
```

| 関数 | 説明 |
|---|---|
| `create(main, entries, types)` | `_rels/.rels` と `[Content_Types].xml` を補って `Package` を構築し検査する |
| `inspect(entries)` | 重複部品・パス外遷移・Content Types・リレーション整合性・マクロ／署名を検査して `Package` を返す |
| `get(p, name)` | 大文字・小文字を区別せず部品名から `zip.Entry` を取得する |
| `element(p, name)` | 指定部品を UTF-8 XML として解析し `xml.Element` を返す（256 KiB 上限） |
| `target(p, source, id, kind)` | 参照元 `source`・ID `id`・種別 `kind` からリレーション先の正規化パスを取得する |
| `resolve(source, target)` | `source` 基準で相対・絶対ターゲットパスを正規化する（パッケージ外や `\` はエラー） |
| `part(path, body)` | XML 文字列の容量（256 KiB）と不正制御文字を検査し `zip.Entry` を生成する |
| `rel(id, kind, target)` | `<Relationship .../>` 要素文字列を生成する |
| `rels(path, body)` | `<Relationships ...>` 部品の `zip.Entry` を生成する |
| `office()` | OOXML リレーションシップ基底 URI を返す |
| `mime(s)` | `application/vnd.openxmlformats-officedocument.<s>+xml` 形式の MIME 型を返す |
| `rgb(s)` | 6 桁 16 進 RGB 文字列か判定する |
| `image_extension(data)` | PNG（コンテナ＋CRC）または JPEG（マーカー＋フレーム＋スキャン）を検証し `".png"` / `".jpg"` を返す |
| `text_nodes(el, tag)` | 指定タグ名の要素からテキスト内容を再帰的に収集する |
| `recalc(wb)` | `workbook.xml` に再計算属性付き `<calcPr>` を設定した要素を返す |
| `loses_markup(raw)` | 再シリアライズ時に失われる XML コメントや処理命令が含まれるか判定する |

## `jimu.masu`

Excel（`.xlsx`）の読み書き、セル・数式更新、書式・グラフ付きブック構築、型付きレコード、行繰り返し、ストリーム入出力を提供します。

### 列挙型・構造体

```shiki
pub enum Value { Blank, Text(String), Number(F64), Boolean(Bool), ErrorCode(String) }
pub enum Validation { Choices(Array[String]), Between(F64, F64) }
pub enum Edit { InsertRow, DeleteRow, InsertColumn, DeleteColumn }
pub enum Typed { Scalar(Value), DateTime(String, F64), ClockValue(F64), Percent(F64) }

pub struct Cell { pub value: Value, pub formula: Option[String] = None }
pub struct Sheet { pub path: String, pub cells: Map[String, Cell] }
pub struct ColorScale { pub area: String, pub low: String, pub high: String }

pub struct Style {
  pub font: String = "Calibri",
  pub size: Int = 11,
  pub bold: Bool = false,
  pub italic: Bool = false,
  pub color: String = "000000",
  pub fill: String = "",
  pub border: Bool = false,
  pub align: String = "general",
  pub wrap: Bool = false,
  pub format: String = "",
}

pub struct Field {
  pub value: Value = Blank,
  pub formula: String = "",
  pub style: Int = 0,
}

pub struct Chart {
  pub area: String,
  pub at: String,
  pub kind: zu.Kind = zu.Column,
  pub title: String = "",
  pub x_title: String = "",
  pub y_title: String = "",
  pub width: Int = 130,
  pub height: Int = 80,
}

pub struct Grid {
  pub name: String,
  pub rows: Array[Array[Field]],
  pub widths: Array[F64] = [],
  pub heights: Array[F64] = [],
  pub merges: Array[String] = [],
  pub validations: Array[(String, Validation)] = [],
  pub scales: Array[ColorScale] = [],
  pub filter: String = "",
  pub freeze_rows: Int = 0,
  pub freeze_cols: Int = 0,
  pub charts: Array[Chart] = [],
}

pub struct SheetRows { pub grid: Grid, pub count: Int, pub row: fn(Int) -> Array[Field] }
pub struct Records { pub columns: Array[String], pub rows: Array[Map[String, Typed]] }
```

### 読み取り・変換・新規構築

```shiki
pub fn address(row: Int, col: Int) -> Result[String, String]
pub fn display(v: Value) -> String
pub fn date_value(iso: String) -> Result[Value, String]
pub fn time_value(h: Int, m: Int, s: Int) -> Result[Value, String]

pub fn sheet_names(p: ox.Package) -> Result[Array[String], String]
pub fn sheet(p: ox.Package, name: String) -> Result[Sheet, String]
pub fn read_range(s: Sheet, start: String, end: String) -> Result[Array[Array[Cell]], String]
pub fn table(s: Sheet, start: String, end: String) -> Result[Array[Array[String]], String]

pub fn workbook(name: String, rows: Array[Array[Value]]) -> Result[ox.Package, String]
pub fn build(grids: Array[Grid], styles: Array[Style]) -> Result[ox.Package, String]
```

| 関数 | 説明 |
|---|---|
| `address(row, col)` | 1 始まりの行・列番号を A1 形式（`A1`〜`XFD1048576`）に変換する |
| `display(v)` | `Value` を素の文字列へ変換する（表示書式は適用しない） |
| `date_value(iso)` | ISO 日付（`"YYYY-MM-DD"`、1900 年以降）を 1900 年方式シリアル値の `Number` に変換する |
| `time_value(h, m, s)` | 時刻を 1 日に対する割合の `Number` に変換する |
| `sheet_names(p)` | ブック内のシート名を表示順で返す |
| `sheet(p, name)` | 指定シートの全セルを読み込む |
| `read_range(s, start, end)` | 両端を含む矩形範囲を `Array[Array[Cell]]` で返す |
| `table(s, start, end)` | 両端を含む矩形範囲を表示文字列の 2 次元配列で返す |
| `workbook(name, rows)` | 値のみの単一シートブックを作成する |
| `build(grids, styles)` | 複数シート・書式・入力規則・カラースケール・グラフ付きブックを作成する |

### 更新・行列編集・グラフ・行繰り返し・型付きテーブル

```shiki
pub fn set_cell(p: ox.Package, name: String, refname: String, value: Value) -> Result[ox.Package, String]
pub fn put_cell(p: ox.Package, name: String, at: String, value: Value) -> Result[ox.Package, String]
pub fn put_formula(p: ox.Package, name: String, at: String, formula: String) -> Result[ox.Package, String]
pub fn edit_grid(g: Grid, op: Edit, index: Int) -> Result[Grid, String]
pub fn add_chart(p: ox.Package, name: String, c: Chart) -> Result[ox.Package, String]
pub fn repeat_row(p: ox.Package, name: String, index: Int, records: Array[Array[(String, Value)]]) -> Result[ox.Package, String]
pub fn read_records(p: ox.Package, name: String, start: String, end: String) -> Result[Records, String]
pub fn write_records(name: String, records: Records) -> Result[ox.Package, String]
```

| 関数 | 説明 |
|---|---|
| `set_cell(p, name, refname, value)` | 既存セルを値で置換する（未存在セルはエラー）。計算チェーンと数式キャッシュを除去し再計算を要求 |
| `put_cell(p, name, at, value)` | 既存または未作成の番地に値を書き込む |
| `put_formula(p, name, at, formula)` | 既存または未作成の番地に数式を書き込む（先頭 `=` は省略可） |
| `edit_grid(g, op, index)` | 出力前 `Grid` に対して 1 始まり位置で行・列の挿入／削除を行い、同一シート内参照と各種範囲を調整する |
| `add_chart(p, name, c)` | 既存ブックの指定シートにグラフを追加する |
| `repeat_row(p, name, index, records)` | 1 始まりの雛形行を件数分に展開し、`{{key}}` 置換とシート内外の参照追従を行う |
| `read_records(p, name, start, end)` | 先頭行を見出しとして表示書式を判定し、`Records`（型付き行辞書）を読む |
| `write_records(name, records)` | `Records` から日付・時刻・割合書式付きの単一シートブックを作る |

### ストリーム入出力（大容量シート）

```shiki
pub async fn write_rows(path: String, name: String, count: Int, generate: fn(Int) -> Array[Value]) -> Result[Unit, String] effects { Async, FileSystem }
pub async fn write_sheets(path: String, sheets: Array[SheetRows], styles: Array[Style]) -> Result[Unit, String] effects { Async, FileSystem }
pub async fn fold_rows[T](path: String, name: String, initial: T, step: fn(T, Int, Map[String, Cell]) -> Result[T, String]) -> Result[T, String] effects { Async, FileSystem }
```

| 関数 | 説明 |
|---|---|
| `write_rows(path, name, count, generate)` | 1 始まりの行番号から生成した行を単一シートの ZIP へ逐次書き出す |
| `write_sheets(path, sheets, styles)` | 書式・見出し・グラフ付きの複数シートを行単位で逐次書き出す |
| `fold_rows(path, name, initial, step)` | 指定シートを逐次展開しながら実在する各行を畳み込む |

## `jimu.emaku`

PowerPoint（`.pptx`）の作成、図表・グラフ配置、テキスト・ノート抽出、スライド繰り返しを提供します。

### 列挙型・構造体

```shiki
pub enum Shape {
  Styled(Rect, String, TextStyle),
  Drawing(Rect, String, String),
  Text(Rect, String),
  Picture(Rect, Array[Int]),
  Table(Rect, Array[Array[String]]),
  Plot(Rect, Chart),
}

pub struct Rect { pub x: Int, pub y: Int, pub w: Int, pub h: Int }

pub struct TextStyle {
  pub points: Int = 20,
  pub font: String = "Yu Gothic",
  pub color: String = "19465A",
  pub bold: Bool = false,
  pub italic: Bool = false,
  pub bullet: Bool = false,
  pub align: String = "l",
}

pub struct Chart {
  pub kind: zu.Kind = zu.Column,
  pub title: String = "",
  pub x_title: String = "",
  pub y_title: String = "",
  pub categories: Array[String],
  pub series: Array[(String, Array[F64])],
}

pub struct Slide { pub shapes: Array[Shape] = [], pub title: String = "", pub notes: String = "" }
pub struct Presentation { pub slides: Array[Slide] = [] }
```

### 関数

```shiki
pub fn mm(x: Int, y: Int, w: Int, h: Int) -> Rect
pub fn presentation() -> Presentation
pub fn slide() -> Slide
pub fn add_slide(p: Presentation, s: Slide) -> Presentation
pub fn with_title(s: Slide, title: String) -> Slide
pub fn with_notes(s: Slide, notes: String) -> Slide
pub fn add_text(s: Slide, r: Rect, t: String) -> Slide
pub fn add_styled(s: Slide, r: Rect, body: String, style: TextStyle) -> Slide
pub fn add_shape(s: Slide, r: Rect, kind: String, color: String) -> Slide
pub fn add_picture(s: Slide, r: Rect, png: Array[Int]) -> Slide
pub fn add_table(s: Slide, r: Rect, rows: Array[Array[String]]) -> Slide
pub fn add_chart(s: Slide, r: Rect, c: Chart) -> Slide
pub fn arrange(p: Presentation, order: Array[Int]) -> Result[Presentation, String]
pub fn build(p: Presentation) -> Result[ox.Package, String]
pub fn build_sized(p: Presentation, width: Int, height: Int) -> Result[ox.Package, String]
pub fn slide_text(p: ox.Package) -> Result[Array[Array[String]], String]
pub fn slide_notes(p: ox.Package) -> Result[Array[String], String]
pub fn repeat_slide(p: ox.Package, index: Int, records: Array[Array[(String, String)]]) -> Result[ox.Package, String]
```

| 関数 | 説明 |
|---|---|
| `mm(x, y, w, h)` | 整数 mm を EMU（`× 36,000`）の `Rect` へ変換する |
| `presentation()` / `slide()` | 空の `Presentation` / `Slide` を作成する |
| `add_slide(p, s)` | プレゼンテーション末尾にスライドを追加する |
| `with_title(s, title)` | レイアウトのタイトル枠に題名を設定する |
| `with_notes(s, notes)` | 発表者ノートを設定する |
| `add_text(s, r, t)` | 既定書式（28 pt・`#19465A`）のテキストボックスを追加する |
| `add_styled(s, r, body, style)` | `TextStyle` 指定でテキストボックスを追加する |
| `add_shape(s, r, kind, color)` | 基本図形（`rect`, `roundRect`, `ellipse`, `triangle`, `rightArrow`, `leftArrow`, `line`）を追加する |
| `add_picture(s, r, png)` | PNG または JPEG バイト配列を画像として配置する |
| `add_table(s, r, rows)` | 編集可能な表を配置する |
| `add_chart(s, r, c)` | 埋め込み Excel データ付きの編集可能なグラフを配置する |
| `arrange(p, order)` | 0 始まりの添字配列に従ってスライドを複製・並べ替え・削除する |
| `build(p)` | 標準 16:9（`12,192,000 × 6,858,000 EMU`）で `.pptx` パッケージを生成する |
| `build_sized(p, width, height)` | 任意サイズ（1〜56 インチ、EMU 単位）で `.pptx` パッケージを生成する |
| `slide_text(p)` | 既存資料から表示順・段落順のテキスト配列を抽出する |
| `slide_notes(p)` | 既存資料から表示順の発表者ノート文字列配列を抽出する |
| `repeat_slide(p, index, records)` | 0 始まりの既存スライドを件数分に複製し、本文とノートの変数を差し込む |

## `jimu.shorui`

Word（`.docx`）の文書作成、表レイアウト・ページ設定、段落・表の読み取り、行・段落の繰り返しを提供します。

### 列挙型・構造体

```shiki
pub enum Block {
  BreakPage,
  Hyperlink(String, String),
  Picture(Array[Int], Int, Int),
  Items(Array[String], Bool),
  Para(Paragraph),
  Table(Array[Array[String]]),
  LaidOut(Array[Array[String]], TableLayout),
}

pub struct Run { pub text: String, pub bold: Bool = false, pub italic: Bool = false }

pub struct Paragraph {
  pub runs: Array[Run],
  pub level: Int = 0,
  pub align: String = "",
  pub before: Int = 0,
  pub after: Int = 0,
  pub line: Int = 0,
}

pub struct Merge { pub row: Int, pub col: Int, pub rows: Int = 1, pub cols: Int = 1 }

pub struct TableLayout {
  pub widths: Array[Int] = [],
  pub aligns: Array[String] = [],
  pub merges: Array[Merge] = [],
  pub header: Bool = true,
}

pub struct Page {
  pub width: Int = 11906,
  pub height: Int = 16838,
  pub margin: Int = 1440,
  pub header: String = "",
  pub footer: String = "",
  pub page_numbers: Bool = false,
}

pub struct Document { pub blocks: Array[Block] = [] }
```

### 関数

```shiki
pub fn document() -> Document
pub fn append(d: Document, p: Paragraph) -> Document
pub fn append_heading(d: Document, s: String, level: Int) -> Document
pub fn append_text(d: Document, s: String) -> Document
pub fn append_table(d: Document, rows: Array[Array[String]]) -> Document
pub fn append_layout(d: Document, rows: Array[Array[String]], layout: TableLayout) -> Document
pub fn append_block(d: Document, block: Block) -> Document
pub fn build(d: Document) -> Result[ox.Package, String]
pub fn build_page(d: Document, page: Page) -> Result[ox.Package, String]
pub fn paragraphs(p: ox.Package) -> Result[Array[String], String]
pub fn tables(p: ox.Package) -> Result[Array[Array[Array[String]]], String]
pub fn repeat_row(p: ox.Package, table: Int, row: Int, records: Array[Array[(String, String)]]) -> Result[ox.Package, String]
pub fn repeat_paragraph(p: ox.Package, index: Int, records: Array[Array[(String, String)]]) -> Result[ox.Package, String]
```

| 関数 | 説明 |
|---|---|
| `document()` | 空の `Document` を作成する |
| `append(d, p)` | `Paragraph` を末尾に追加する |
| `append_heading(d, s, level)` | 見出しレベル `1..9` の段落を追加する |
| `append_text(d, s)` | 通常の本文段落を追加する |
| `append_table(d, rows)` | 既定レイアウトの表を追加する |
| `append_layout(d, rows, layout)` | 列幅・配置・結合・見出し行を指定した表を追加する |
| `append_block(d, block)` | 任意の `Block`（改ページ・リスト・リンク・画像など）を追加する |
| `build(d)` | 既定の A4 用紙設定で `.docx` パッケージを生成する |
| `build_page(d, page)` | 用紙サイズ・余白（twip）・ヘッダー・フッター・ページ番号を指定して生成する |
| `paragraphs(p)` | 本文直下の全段落テキストを配列で取得する |
| `tables(p)` | 本文直下の全表を 3 次元配列（表・行・列）で取得する |
| `repeat_row(p, table, row, records)` | 0 始まりの表・行番号を件数分に展開して変数を差し込む（0 件で行削除） |
| `repeat_paragraph(p, index, records)` | 0 始まりの段落番号を件数分に展開して変数を差し込む（0 件で段落削除） |

## `jimu.zu`

Excel（`masu`）と PowerPoint（`emaku`）で共有するグラフ種別を定義します。

```shiki
pub enum Kind { Column, Bar, Line, Pie, Scatter }
```

## `jimu.editor`

オプションの Python アダプター（`tools/office.py`）を呼び出す、または指示ファイルを書き出すためのモジュールです。

```shiki
pub async fn edit(python: String, helper: String, source: String, target: String, operations: String) -> Result[String, String] effects { Async, Process }
pub async fn write_plan(path: String, operations: String) -> Result[Unit, String] effects { Async, FileSystem }
```

| 関数 | 説明 |
|---|---|
| `edit(python, helper, source, target, operations)` | `operations` を JSON 検証し、`python -I <helper> <source> <target>` を起動して標準出力（結果 JSON）を返す |
| `write_plan(path, operations)` | `operations` を JSON 検証し、`path` へ UTF-8 テキストとして保存する |
