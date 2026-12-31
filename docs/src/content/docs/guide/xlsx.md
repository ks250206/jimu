---
title: Excel（masu・formula）
description: jimu.masu による XLSX の読み取り、セル・数式更新、書式・入力規則・グラフ付きブック作成、型付きテーブル、行繰り返し時の数式追従、大容量ストリーム入出力を解説します。
---

`jimu.masu`（枡）は Excel ブック（`.xlsx`）を扱うモジュールです。単純な表の読み書きから、書式・入力規則・条件付き書式・グラフの生成、型付きレコード変換、既存テンプレートの行繰り返し、大容量シートの逐次入出力まで対応しています。

## ブックの読み取りとセル値

`masu.sheet_names` で表示順のシート名一覧を取得し、`masu.sheet` で指定シートを読み込みます。範囲取得には `masu.read_range`（`Cell` の 2 次元配列）または `masu.table`（表示文字列の 2 次元配列）を使います。

```shiki
import jimu.ooxml as ox
import jimu.masu as x

async fn inspect_book(path: String) -> Result[Array[Array[String]], String] effects { Async, FileSystem } {
  let book = (await ox.open(path))?
  let names = x.sheet_names(book)?
  let s = x.sheet(book, names[0])?
  x.table(s, "A1", "C10")
}
```

- 番地は大文字の A1 形式（`A1` 〜 `XFD1048576`）を指定します。`read_range`・`table` は**両端のセルを含みます**（上限は 1,048,576 セル）。
- 1 始まりの行・列番号から A1 番地を得るには `masu.address(row, col)` を使います（例：`x.address(1048576, 16384)` → `Ok("XFD1048576")`）。
- `Cell` は `value: Value` と `formula: Option[String]` を持ちます。`Value` は `Blank`、`Text(String)`、`Number(F64)`、`Boolean(Bool)`、`ErrorCode(String)` の 5 種類です。
- 数式セルでは `formula` に数式本文、`value` にファイルに保存されていたキャッシュ値が入ります（`masu` 自身は数式を計算しません）。ISO 日付セル（`t="d"`）は `Text` として返ります。表示書式（通貨・日付書式など）は `display` には適用されません。

## 既存ブックのセル更新と数式書き込み

既存ブックのセルを書き換える関数は 3 つあります。

| 関数 | 既存セル | 未作成の番地 | 用途 |
|---|---|---|---|
| `set_cell(pkg, sheet, ref, value)` | 更新 | エラー | 既存セルのみを確実に値で置換したいとき |
| `put_cell(pkg, sheet, at, value)` | 更新 | 行・セルを挿入 | 空セルを含めて任意の番地に値を書きたいとき |
| `put_formula(pkg, sheet, at, formula)` | 更新 | 行・セルを挿入 | 任意の番地に数式を書きたいとき（先頭の `=` は省略可） |

```shiki
let source = (await ox.open("input.xlsx"))?
let edited = x.set_cell(source, "集計", "B2", x.Number(2.5))?
let added = x.put_cell(edited, "集計", "C2", x.Text("確認済"))?
let with_f = x.put_formula(added, "集計", "D2", "=B2*100")?
(await ox.save(with_f, "updated.xlsx"))?
```

### 更新時の保護ルールと再計算の扱い

- **結合セルの保護**：結合範囲内のセルに書き込む場合は**左上の番地のみ**許可されます。左上以外のセルへの書き込みはエラーになります。
- **未対応構造の保護**：置換対象セルに共有数式・リッチテキスト・`extLst` など安全に置換できない子要素や属性がある場合はエラーで拒否し、壊れた保存を防ぎます。未変更の他シートや画像などの部品はバイト列のまま保持します。
- **計算チェーンとキャッシュ値の除去**：セルや数式を更新すると、`xl/calcChain.xml`（計算チェーン）および全シートの数式セルに保存されていた古い計算結果（`<v>`）を取り除き、ブックに再計算フラグ（`fullCalcOnLoad="1"`, `forceFullCalc="1"`, `calcMode="auto"`）を設定します。そのため、変更後の数式セルをすぐ `masu.sheet` で読み戻すと `value` は `Blank` になります。Excel や LibreOffice で開いて保存し直すと最新の計算結果が反映されます。

## 新規ブックの作成と書式・入力規則・条件付き書式・グラフ

簡易な 1 シートブックは `masu.workbook(name, rows)` で作れます。複数シート、書式、列幅・行高、結合、ウィンドウ固定、オートフィルター、入力規則、2 色カラースケール、グラフを使う場合は `masu.build(grids, styles)` を使用します。

```shiki
import jimu.masu as x
import jimu.zu

fn create_analysis() -> Result[ox.Package, String] {
  let styles = [
    x.Style { bold: true, color: "FFFFFF", fill: "19465A", align: "center", border: true, .. },
    x.Style { format: "yyyy-mm-dd", .. },
    x.Style { format: "0.0%", .. },
  ]
  let grid = x.Grid {
    name: "分析",
    rows: [
      [x.Field { value: x.Text("測定一覧"), style: 1, .. }],
      [
        x.Field { value: x.date_value("2026-02-28")?, style: 2, .. },
        x.Field { value: x.Number(0.25), style: 3, .. },
      ],
      [x.Field { formula: "=B2*100", .. }],
    ],
    widths: [20.0, 14.0],
    heights: [24.0],
    merges: ["A1:B1"],
    freeze_rows: 1,
    filter: "A2:B3",
    validations: [
      ("B2:B20", x.Between(0.0, 1.0)),
      ("C2:C20", x.Choices(["合格", "再確認"])),
    ],
    scales: [x.ColorScale { area: "B2:B20", low: "F9BD66", high: "00776F" }],
    ..
  }
  x.build([grid, x.Grid { name: "別紙", rows: [], .. }], styles)
}
```

### 各設定のポイント

- **書式番号（`Field.style`）**：`0` はブック既定の書式です。`styles` 配列に渡した書式は **1 始まり**（`1`, `2`, ...）で参照します。`Style.color`・`Style.fill` は 6 桁の RGB 16 進数（例 `"19465A"`）を指定します。
- **日付と時刻のシリアル値**：`masu.date_value("2026-02-28")` は Excel の 1900 年方式シリアル値（1900-02-29 の仮想うるう日を含む）、`masu.time_value(h, m, s)` は 1 日に対する割合（例 `12:00:00` → `0.5`）を `Value.Number` として返します。
- **列幅・行高・結合・フィルター**：`widths` は Excel の列幅単位（`0 < w <= 255`）、`heights` はポイント単位（`0 < h <= 409`）。`merges` や `filter` は `A1:B2` 形式です。結合範囲の左上以外のセルに値や数式があるとエラーになります。
- **入力規則（`Validation`）**：`Choices` はカンマ・二重引用符・改行を含まない非空文字列の配列で、カンマ区切りを含めて UTF-16 で 255 コード単位以下、`Between(lo, hi)` は `lo <= hi` の有限数を受け取ります。いずれも空欄を許可します。
- **条件付き書式（`ColorScale`）**：`area` 内の最小値（`low`）から最大値（`high`）までを 2 色（6 桁 RGB）で塗り分けます。
- **グラフ（`Chart` と `add_chart`）**：`Grid.charts` に渡すか、既存ブックへ `masu.add_chart(book, sheet_name, chart)` で追加します。`area` の 1 行目が系列名、1 列目が項目（散布図 `zu.Scatter` では X 値）、残りがデータ値です。`at` は左上の配置セル、`width`・`height` は mm 単位（10〜1000、既定 `130 × 80`）です。

```shiki
import jimu.masu as x
import jimu.zu

let chart = x.Chart {
  area: "A1:C13",
  at: "E2",
  kind: zu.Line,
  title: "売上",
  y_title: "万円",
  ..
}
let charted = x.add_chart(book, "月別", chart)?
```

## 型付きの Excel テーブル（`read_records` / `write_records`）

先頭行を見出しとして列名をキーに読み書きしたい場合は、`masu.read_records` と `masu.write_records` を使います。空の見出しや重複する見出しはエラーになります。

```shiki
import jimu.masu as x

fn records_roundtrip() -> Result[x.Records, String] {
  let empty: Map[String, x.Typed] = Map.new()
  let row = empty
    .insert("day", x.DateTime("2024-02-29", 0.5))
    .insert("rate", x.Percent(0.25))
    .insert("at", x.ClockValue(0.5))
    .insert("flag", x.Scalar(x.Boolean(true)))
  let book = x.write_records("test", x.Records {
    columns: ["flag", "day", "at", "rate"],
    rows: [row],
  })?
  x.read_records(book, "test", "A1", "D2")
}
```

`Typed` はセルの表示書式（組み込み番号書式および単純なカスタム表示形式）を判定して次の 4 種類に分類します。

| 列挙子 | 意味 |
|---|---|
| `Scalar(Value)` | 通常のセル値（文字列・数値・真偽値・空白・エラー、複雑なロケール指定や引用符付きの書式） |
| `DateTime(String, F64)` | ISO 日付（`"YYYY-MM-DD"`）と 1 日に対する時刻の割合（`0.0 <= f < 1.0`）。1900 年 / 1904 年基準日の両方に対応し、実在しない `1900-02-29` はエラー |
| `ClockValue(F64)` | 時刻の数値（1 日に対する割合） |
| `Percent(F64)` | 割合の元の数値（例：`25%` → `0.25`） |

`write_records` は `DateTime` に `"yyyy-mm-dd hh:mm:ss"`、`ClockValue` に `"hh:mm:ss"`、`Percent` に `"0.00%"` の表示書式を自動で設定します。

## 行列編集（`edit_grid`）と行繰り返し（`repeat_row`）・数式参照の追従

Jimu には、出力前の `Grid` に対する行・列編集（`edit_grid`）と、既存 `.xlsx` パッケージの雛形行を展開する `repeat_row` があります。後者の複雑な参照追従は内部モジュール `formula`（`src/formula.shiki`）が担います。

### 出力前の行列編集（`edit_grid`）

`masu.edit_grid(grid, op, index)` は、1 始まりの位置で `InsertRow` / `DeleteRow` / `InsertColumn` / `DeleteColumn` を適用します。

```shiki
let g = x.Grid {
  name: "結果",
  rows: [
    [x.Field { value: x.Text("項目"), .. }],
    [x.Field { value: x.Number(2.0), .. }],
    [x.Field { formula: "=SUM(A2:$B$2)", .. }],
  ],
  ..
}
let inserted = x.edit_grid(g, x.InsertRow, 2)?
// inserted.rows[3][0].formula == "=SUM(A3:$B$3)"
```

- 同一シート内の大文字 A1 参照、絶対参照（`$A$1`）、範囲、列全体（`A:A`）・行全体（`$1:5`）を調整します。
- `merges`・`validations`・`scales`・`filter`・`charts`（`area` と `at`）・`widths`・`heights`・`freeze_rows`・`freeze_cols` も合わせて移動します。
- 削除した行・列を参照する数式、他シート参照（`!`）、文字列リテラル、小文字参照など曖昧になり得る数式は安全のためエラーにします。

### 既存ブックの行繰り返し（`repeat_row`）と `formula` による参照書き換え

既存テンプレートの雛形行（1 始まり）に `{{key}}` を書いておき、`masu.repeat_row(pkg, sheet_name, row_index, records)` で件数分に展開します。セル全体が単一の `{{key}}` であれば、`Number` や `Boolean` などの型をそのまま保ちます。

```shiki
let rows = [
  [("item", x.Text("りんご")), ("price", x.Number(120.0)), ("count", x.Number(3.0))],
  [("item", x.Text("みかん")), ("price", x.Number(80.0)), ("count", x.Number(10.0))],
]
let book = x.repeat_row((await ox.open("invoice.xlsx"))?, "明細", 3, rows)?
let filled = ox.render(book, [("title", "請求書")])?
(await ox.save(filled, "invoice_filled.xlsx"))?
```

`repeat_row` は内部モジュール `formula` を使って、行数の増減に伴うシート内外の参照を自動更新します。

- **複製されるもの**：書式、行の高さ、1 行内の横結合。共有数式（`t="shared"`）は各行へ個別に展開してから書き換えます。
- **自動追従する参照**：
  - 雛形行自身の数式（相対参照を各複製行に合わせてシフトし、`SUM(B$3:B$3)` のように雛形行で終わる範囲を拡張）
  - 雛形行より下の行の数式と合計範囲（例：`SUM(B3:B3)` → `SUM(B3:B5)`）
  - 他シートの数式（`'売 上'!B4` のように引用符付きシート名にも対応）、名前付き範囲・印刷範囲（`definedName`）
  - 改ページ位置（`rowBreaks`）、条件付き書式、入力規則、オートフィルター、Excel テーブル（`table`）、図やグラフの配置位置（雛形行より下の描画を下方移動）、グラフの参照範囲（古い `numCache` / `strCache` は除去）、ピボットキャッシュの参照範囲（`refreshOnLoad="1"` を付与）
- **0 件（空配列）の場合**：雛形行の変数と値を消し、書式だけの空行を 1 行残します。また展開後にどのセルからも参照されなくなった共有文字列のプレースホルダーは空白化されるため、続けて `ox.render` を呼んでも未展開エラーになりません。
- **エラーになる条件**：雛形行をまたぐ複数行結合、雛形行以下に配置されたコメント（`comments` / `threadedComment`）、同一シート上にピボットテーブルがある場合、雛形行の配列数式・データテーブル、複数シートにまたがる 3D 参照（`Sheet1:Sheet3!A1`）、展開後のシート XML が 256 KiB を超える場合。

## 大容量シートのストリーム入出力

通常の `ooxml.open` や `masu.build` はシート XML を 256 KiB までメモリに読み込みます。数万行を超えるシートを扱う場合は、行単位で ZIP へ直接読み書きするストリーム API を使用します。

### 書き出し：`write_rows` と `write_sheets`

- `await masu.write_rows(path, sheet_name, count, generate)`：単一シートを 1 始まりの行番号から生成し、ZIP へ順次書き出します。
- `await masu.write_sheets(path, sheets, styles)`：書式付きの複数シートを順次書き出します。`SheetRows` の `grid` に見出し行（`grid.rows`）・列幅・固定行・結合・グラフなどを設定し、続きの `count` 行を `row(row_number)` で返します。

```shiki
import jimu.masu as x
import jimu.zu

async fn export_large() -> Result[Unit, String] effects { Async, FileSystem } {
  let field = fn(value: x.Value) { x.Field { value, .. } }
  let head = [field(x.Text("月")), field(x.Text("東")), field(x.Text("西"))]
  let chart = x.Chart { area: "A1:C13", at: "E2", title: "売上", y_title: "万円", .. }
  let months = x.SheetRows {
    grid: x.Grid {
      name: "月別",
      rows: [head],
      widths: [10.0],
      freeze_rows: 1,
      charts: [chart, x.Chart { kind: zu.Line, at: "E20", ..chart }],
      ..
    },
    count: 12,
    row: fn(i: Int) {
      [
        field(x.Text((i - 1).to_string() + "月")),
        x.Field { value: x.Number(i.to_f64() * 1000.0), style: 1, .. },
        x.Field { formula: "B" + i.to_string() + "/2", style: 1, .. },
      ]
    },
  }
  await x.write_sheets("sheets.xlsx", [months], [x.Style { format: "#,##0", .. }])
}
```

### 読み取り：`fold_rows`

`await masu.fold_rows(path, sheet_name, initial, step)` は、指定したシートだけを逐次展開しながら、実在する各行の行番号とセル辞書（`Map[String, Cell]`）を `step` へ渡して畳み込みます。

```shiki
let total = await x.fold_rows("stream.xlsx", "記録", 0.0, fn(acc: F64, i: Int, cells: Map[String, x.Cell]) -> Result[F64, String] {
  let cell = cells.get("A" + i.to_string()).ok_or("missing number")?
  match cell.value {
    x.Number(v) => Ok(acc + v),
    _ => Err("unexpected cell"),
  }
})?
```

- **上限**：1 行（XML タグ込み）・共有文字列・ブック定義・各リレーションはそれぞれ 256 KiB、メタデータ合計 8 MiB、単一 ZIP 部品 256 MiB、アーカイブ合計 512 MiB です。
- **前提条件**：明示的な行番号（`r="..."`）とセル番地を持つ通常の UTF-8 XML が対象です。XML コメント、CDATA、名前空間接頭辞付きの `<row>` タグは対象外です。
- 既存の出力先ファイルがある場合は `write_rows` / `write_sheets` ともにエラーになります。
