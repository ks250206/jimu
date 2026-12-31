---
title: Word（shorui）
description: jimu.shorui による DOCX 報告書の作成、見出し・段落・Run 書式、リスト・ハイパーリンク・画像・改ページ、結合セル付きの表レイアウト、ページ設定、既存文書の読み取りと繰り返し展開を解説します。
---

`jimu.shorui`（書類）は Word 文書（`.docx`）を生成・読み取り・テンプレート展開するモジュールです。見出し・段落・表・画像・ページ設定を組み合わせた報告書を Shiki コードから直接出力できます。

## 基本の文書作成

`shorui.document()` で空の `Document` を作り、`append_heading`・`append_text`・`append_table` などでブロックを追加し、`shorui.build` または `shorui.build_page` で `ooxml.Package` に変換します。

```shiki
import jimu.shorui as w
import jimu.ooxml as ox

async fn make_report(rows: Array[Array[String]]) -> Result[Unit, String] effects { Async, FileSystem } {
  let doc = w.append_heading(w.document(), "測定結果", 1)
  let doc = w.append_text(doc, " 測定条件の概要 \n単位は V です。")
  let doc = w.append_table(doc, rows)
  (await ox.save(w.build(doc)?, "report.docx"))?
  Ok(())
}
```

- 文字列の先頭・末尾の空白は `xml:space="preserve"` で保持されます。
- 文字列内の改行（`\n`・`\r\n`・`\r`）は段落内改行（`<w:br/>`）として出力されます。
- 見出しレベル（`level`）は `1` 〜 `9` を指定します（`0` は通常段落）。`Heading1` 〜 `Heading9` のスタイルとアウトラインレベル、`keepNext`（次の段落と離れない設定）が自動で付きます。

## 段落書式と Run（太字・斜体・配置・間隔）

1 つの段落の中に通常文字と太字・斜体を混在させたり、段落の揃え・前後間隔・行間を指定したりする場合は、`shorui.Paragraph` と `shorui.Run` を使って `shorui.append` で追加します。

```shiki
let para = w.Paragraph {
  runs: [
    w.Run { text: "結果：", .. },
    w.Run { text: "合格", bold: true, .. },
    w.Run { text: "（追試不要）", italic: true, .. },
  ],
  align: "right",
  before: 120,
  after: 240,
  line: 150,
  ..
}
let doc = w.append(w.document(), para)
```

| フィールド | 単位・指定値 | 既定値 |
|---|---|---|
| `runs` | `Array[Run]`（`Run { text, bold = false, italic = false }`） | 必須 |
| `level` | `0`（本文）または `1..9`（見出し） | `0` |
| `align` | `""`（既定）・`"left"`・`"center"`・`"right"`・`"justify"` | `""` |
| `before` / `after` | 段落前後の間隔（twip 単位、0〜31,680。`20 twip = 1 pt`） | `0` |
| `line` | 行間（1 行を 100 とした %、0〜1,000。例：`150` は 1.5 行） | `0` |

## ブロック要素（改ページ・リスト・リンク・画像）

段落や表以外の要素は `shorui.append_block(doc, block)` で `Block` 列挙子を追加します。

| `Block` | 役割 | 補足・制約 |
|---|---|---|
| `BreakPage` | 明示的な改ページ | 自動改ページは閲覧ソフト側に委ねます |
| `Items(items, ordered)` | 箇条書き（`false`）または番号付きリスト（`true`） | 空配列は無視。リストごとに独立した番号定義（`word/numbering.xml`）を生成 |
| `Hyperlink(label, url)` | 外部ハイパーリンク | `https://`・`http://`・`mailto:` のみ許可 |
| `Picture(bytes, width_emu, height_emu)` | インライン画像（PNG / JPEG） | 幅・高さは EMU 単位（`1 twip = 635 EMU`、`1 mm = 36,000 EMU`）。本文領域に収まる正の値のみ許可 |
| `Para(Paragraph)` | `append` と同等 | — |
| `Table(rows)` | `append_table` と同等 | — |
| `LaidOut(rows, TableLayout)` | `append_layout` と同等 | — |

```shiki
let png = (await fs.read_bytes("chart.png"))?
let doc = w.append_heading(w.document(), "付録", 1)
let doc = w.append_block(doc, w.Items(["試料 A の測定", "試料 B の測定"], true))
let doc = w.append_block(doc, w.Hyperlink("Shiki 公式サイト", "https://github.com/ks250206/shiki-lang"))
let doc = w.append_block(doc, w.Picture(png, 3600000, 1800000))
let doc = w.append_block(doc, w.BreakPage)
```

## 表とレイアウト指定（`append_layout`・`TableLayout`）

均等幅のシンプルな表は `shorui.append_table(doc, rows)` で追加できます。列幅・列ごとの配置・セル結合・見出し行の繰り返しを制御したい場合は、`TableLayout` と `Merge` を指定して `shorui.append_layout(doc, rows, layout)` を使います。

```shiki
let layout = w.TableLayout {
  widths: [3000, 1200, 1200],
  aligns: ["left", "right", "right"],
  merges: [
    w.Merge { row: 0, col: 1, cols: 2, .. }, // 横結合（1 行目・2〜3 列目）
    w.Merge { row: 0, col: 0, rows: 2, .. }, // 縦結合（1〜2 行目・1 列目）
  ],
  header: true,
}
let rows = [
  ["品目", "数量", ""],
  ["", "予定", "実績"],
  ["甲", "10", "12"],
]
let doc = w.append_layout(w.document(), rows, layout)
```

- `widths`：列ごとの幅を twip で指定します。合計が本文幅（`page.width - 2 * page.margin`）を超えるとエラーになります。空配列なら本文幅を列数で等分します。
- `aligns`：列ごとの配置（`""` / `"left"` / `"center"` / `"right"` / `"justify"`）を列数分指定します。
- `merges`：`Merge { row, col, rows = 1, cols = 1 }` で 0 始まりの左上位置と結合サイズを指定します。**結合で隠れるセル（左上以外のセル）は必ず空文字列 `""` にしてください**（文字があるとエラーになります）。結合同士の重なりもエラーになります。
- `header`：`true`（既定）のとき 1 行目に淡色の網掛けと太字を適用し、2 行以上ある表では `<w:tblHeader/>` によりページをまたいでも見出し行が自動反復されます。

## ページ設定・ヘッダー・フッター（`build_page`）

`shorui.build_page(doc, page)` で用紙サイズ・余白・ヘッダー・フッター・ページ番号を設定できます。寸法はすべて **twip 単位**（`1 inch = 1440 twip`、`1 pt = 20 twip`）です。

```shiki
let page = w.Page {
  width: 11906,       // A4 幅（既定）
  height: 16838,      // A4 高さ（既定）。width > height で横向き（landscape）
  margin: 1440,       // 上下左右の余白 1 inch（既定）
  header: "月次報告書",
  footer: "Page ",
  page_numbers: true, // フッター末尾に PAGE フィールドを追加
}
let pkg = w.build_page(doc, page)?
```

`width`・`height` は 1〜31,680 twip、`margin` は幅・高さの半分未満である必要があります。

## 既存文書の読み取りとテンプレート展開

### 段落・表の読み取り

- `shorui.paragraphs(pkg)`：本文（`w:body`）直下の全段落テキストを `Array[String]` で返します。
- `shorui.tables(pkg)`：本文直下のすべての表を、表・行・列の 3 次元配列 `Array[Array[Array[String]]]` で返します。
  - 縦横結合（`w:vMerge` / `w:gridSpan`）や行前後の空白列（`w:gridBefore` / `w:gridAfter`）を展開し、結合されたセルの文字列は左上のみに入れて残りは `""` になります。
  - セル内の複数段落や `<w:br/>` は `\n` で結合されます。入れ子の表は対象外です。

### 繰り返し展開（`repeat_row`・`repeat_paragraph`）

既存の `.docx` テンプレートに対し、単一のプレースホルダー差し込みは `ooxml.render` を使います。表の 1 行や特定の 1 段落をレコード件数分に増やしながら変数を差し込む場合は、`shorui.repeat_row` と `shorui.repeat_paragraph` を使います。

```shiki
import jimu.ooxml as ox
import jimu.shorui as w

async fn expand_word() -> Result[Unit, String] effects { Async, FileSystem } {
  let letter = (await ox.open("items.docx"))?
  let records = [
    [("item", "りんご"), ("count", "3")],
    [("item", "みかん"), ("count", "10")],
  ]
  // 0 番目の表の 1 番目の行を展開し、続けて 0 番目の段落を展開
  let step1 = w.repeat_row(letter, 0, 1, records)?
  let step2 = w.repeat_paragraph(step1, 0, records)?
  (await ox.save(step2, "items_filled.docx"))?
  Ok(())
}
```

- `table`・`row`・`index` はすべて本文直下における **0 始まり**の番号です（`repeat_paragraph` の番号は `paragraphs(pkg)` の配列添字と一致します）。
- **0 件（空配列）の場合**：対象の行または段落を取り除きます。ただし、表に 1 行しか存在しない状態で 0 件を指定するとエラーになります。
- **固有 ID の保護**：2 件目以降の複製では、文書内で一意である必要があるブックマーク（`w:bookmarkStart` / `w:bookmarkEnd`）、コメント範囲・参照、および段落 ID 属性（`w14:paraId` / `w14:textId`）を自動で除外します。
- セクション区切り（`w:pPr/w:sectPr`）を持つ段落は `repeat_paragraph` の対象にできません（エラーになります）。
