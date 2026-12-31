---
title: PowerPoint（emaku・zu）
description: jimu.emaku と jimu.zu による PPTX スライドの作成、テキスト・図形・表・画像・編集可能なグラフの配置、タイトル枠・発表者ノート、スライドの複製と差し込みを解説します。
---

`jimu.emaku`（絵幕）は PowerPoint 資料（`.pptx`）を作成・読み取り・テンプレート展開するモジュールです。グラフの種別指定には Excel と共通の `jimu.zu` を使います。

## プレゼンテーションの作成と座標系

`emaku.presentation()` と `emaku.slide()` からスライドを組み立て、`emaku.add_slide` で追加して `emaku.build`（標準 16:9）または `emaku.build_sized` で `ooxml.Package` に変換します。

- 座標とサイズは `Rect { x, y, w, h }` で整数 EMU（English Metric Unit）を保持します。
- `emaku.mm(x, y, w, h)` は整数ミリメートルを EMU（`1 mm = 36,000 EMU`）に変換します。
- `build` の標準サイズは 16:9（幅 `12,192,000 EMU` = `338.67 mm`、高さ `6,858,000 EMU` = `190.5 mm`）です。
- `build_sized(pres, width, height)` では幅・高さそれぞれ 1〜56 インチ（`914,400` 〜 `51,206,400 EMU`）の範囲で任意のスライドサイズを指定できます（例：4:3 なら `9144000, 6858000`）。
- 1 枚もスライドがないプレゼンテーション、またはスライド外にはみ出す矩形はエラーになります。

```shiki
import jimu.emaku as p
import jimu.ooxml as ox
import std.fs

async fn build_deck(rows: Array[Array[String]]) -> Result[ox.Package, String] effects { Async, FileSystem } {
  let first = p.with_title(p.slide(), "試料別の平均値")
  let first = p.add_table(first, p.mm(22, 50, 290, 84), rows)

  let png = (await fs.read_bytes("chart.png"))?
  let second = p.add_picture(p.slide(), p.mm(30, 25, 270, 135), png)
  let second = p.with_notes(second, "要点\n補足説明をここに記述します。")

  let deck = p.add_slide(p.add_slide(p.presentation(), first), second)
  p.build(deck)
}
```

## スライドに配置できる要素

スライド内の要素は追加した順（奥から手前の描画順）に保存されます。文字量に応じた自動レイアウトは行いません。

### タイトル枠と発表者ノート

- `emaku.with_title(slide, title)`：スライドレイアウトのタイトルプレースホルダー（`Title Only` レイアウト）に題名を入れます。PowerPoint のアウトライン表示やスライド一覧に題名が表示されます。タイトルを指定しないスライドは `Blank` レイアウトを使用します。
- `emaku.with_notes(slide, notes)`：発表者ノートを設定します。改行（`\n`）は段落として保存されます。

### テキスト・書式付きテキスト・図形

- `emaku.add_text(slide, rect, text)`：28 pt（`#19465A`）のテキストボックスを配置します。
- `emaku.add_styled(slide, rect, body, style)`：`TextStyle` でフォント・サイズ・色・太字・斜体・箇条書き・配置を指定します。
  - `points`：1〜400（既定 `20`）
  - `font`：書体名（既定 `"Yu Gothic"`）
  - `color`：6 桁 RGB（既定 `"19465A"`）
  - `bold` / `italic` / `bullet`：真偽値（既定 `false`）
  - `align`：`"l"`（左）・`"ctr"`（中央）・`"r"`（右）・`"just"`（両端揃え）（既定 `"l"`）
- `emaku.add_shape(slide, rect, kind, color)`：塗りつぶし色（6 桁 RGB）付きの図形を配置します。
  - 対応する `kind`：`"rect"`、`"roundRect"`、`"ellipse"`、`"triangle"`、`"rightArrow"`、`"leftArrow"`、`"line"`
  - `"line"` のみ幅または高さのいずれか一方に `0` を指定できます（水平線・垂直線）。

```shiki
let base = p.add_shape(p.slide(), p.mm(10, 10, 220, 40), "roundRect", "19465A")
let caption = p.add_styled(
  base,
  p.mm(18, 17, 200, 26),
  "第 1 四半期レポート",
  p.TextStyle { points: 28, color: "FFFFFF", bold: true, align: "ctr", .. },
)
```

### 表と画像

- `emaku.add_table(slide, rect, rows)`：編集可能な表を配置します。先頭行が見出し配色（濃紺背景・白文字）、データ行が交互の縞模様で描画されます。空配列や行ごとに列数が異なる配列はエラーになります。
- `emaku.add_picture(slide, rect, bytes)`：PNG または JPEG のバイト配列（`Array[Int]`）を埋め込みます。画像は指定した `Rect` に合わせて伸縮します。PNG はコンテナ構造と CRC、JPEG はマーカー・フレーム・スキャン構造を `ooxml.image_extension` で検査します（ピクセルのデコード検証は行いません）。

## 編集可能なグラフ（`emaku.add_chart`・`jimu.zu`）

`emaku.add_chart(slide, rect, chart)` を使うと、PowerPoint 側でデータを編集できるグラフを配置できます。内部的にはグラフ XML（`ppt/charts/chart*.xml`）に加えて、シート名 `Data` の Excel ブック（`ppt/embeddings/chart*.xlsx`）を自動生成して埋め込みます。

```shiki
import jimu.emaku as p
import jimu.zu

let data = p.Chart {
  kind: zu.Column,
  title: "売上",
  x_title: "月",
  y_title: "万円",
  categories: ["1月", "2月", "3月"],
  series: [
    ("東", [3.0, 5.0, 4.5]),
    ("西", [2.0, 2.5, 3.2]),
  ],
  ..
}
let slide = p.add_chart(p.with_title(p.slide(), "売上の推移"), p.mm(20, 45, 280, 130), data)
```

`jimu.zu.Kind` で指定できるグラフ種別は Excel（`masu`）と共通です。

| `zu.Kind` | グラフ種別 | 注意事項 |
|---|---|---|
| `zu.Column` | 縦棒グラフ（既定） | 系列数 1 以上 |
| `zu.Bar` | 横棒グラフ | 系列数 1 以上 |
| `zu.Line` | 折れ線グラフ | マーカー付き、系列数 1 以上 |
| `zu.Pie` | 円グラフ | 系列は **1 件のみ**、`x_title` / `y_title` は空文字列必須 |
| `zu.Scatter` | 散布図 | `categories` は数値として解釈できる文字列（`F64`）のみ指定可能 |

いずれの種類も `categories` が空、各系列の要素数が `categories.len()` と不一致、または非有限値（`NaN`・`Infinity`）を含む場合はエラーになります。

## スライドの並べ替え・複製・削除（`emaku.arrange`）

`build` する前の `Presentation` に対し、0 始まりのスライド番号配列を渡して複製・順序変更・削除を行えます。

```shiki
// 0 枚目のスライドを 2 枚に複製する
let doubled = p.arrange(deck, [0, 0])?
// 順序を入れ替えて 1 枚目を除外する
let reordered = p.arrange(deck, [2, 0])?
```

## 既存資料のテキスト抽出とスライド繰り返し

### テキスト・ノートの抽出

- `emaku.slide_text(pkg)`：既存 `.pptx` の全スライドから、表示順・段落順の文字列配列（`Array[Array[String]]`）を抽出します。`<a:br/>` は `\n` として結合されます。
- `emaku.slide_notes(pkg)`：表示順に発表者ノートの本文（`Array[String]`）を返します。ノートがないスライドは空文字列 `""` になります。

### テンプレート差し込みと `repeat_slide`

全スライド共通の置換には `ooxml.render(pkg, bindings)` を使います。特定の 1 枚の雛形スライドをレコード件数分に複製し、各スライドの本文と発表者ノートにそれぞれ異なる変数を差し込む場合は `emaku.repeat_slide(pkg, index, records)` を使います。

```shiki
import jimu.ooxml as ox
import jimu.emaku as p

async fn expand_slides() -> Result[Unit, String] effects { Async, FileSystem } {
  let deck = (await ox.open("items.pptx"))?
  let records = [
    [("item", "りんご"), ("count", "3")],
    [("item", "みかん"), ("count", "10")],
    [("item", "柿"), ("count", "2")],
  ]
  let filled = p.repeat_slide(deck, 0, records)?
  (await ox.save(filled, "items_filled.pptx"))?
  Ok(())
}
```

- `index` は表示順の **0 始まり**です。元のスライド位置に `records.len()` 枚の複製が展開されます（セクション定義 `p14:sldIdLst` がある場合はそちらの ID リストも更新します）。
- 画像（`image`）やレイアウト（`slideLayout`）は複製間で共有されます。発表者ノート（`notesSlide`）がある場合はスライドごとに複製して変数を差し込みます。
- **制約**：`records` が空配列（0 件）の場合、または対象スライドにグラフ・SmartArt・動画など（`notesSlide` / `slideLayout` / `image` / `slide` 以外のリレーション）が含まれている場合はエラーになります。
