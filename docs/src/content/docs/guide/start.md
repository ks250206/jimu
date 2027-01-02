---
title: 導入と基本構成
description: Jimu（事務）のインストール、shiki.toml の依存設定、モジュール構成、ooxml によるファイル入出力とテンプレート差し込みの基本を解説します。
---

Jimu（事務）は、Shiki Edition 2026 で Excel（XLSX）・PowerPoint（PPTX）・Word（DOCX）を読み書きするための Office 文書ライブラリです。Shiki 0.15.2（Linux Interpreter / Native）で動作を確認しています。

## プロジェクトへの追加

利用側の Shiki プロジェクトで `shiki add` を使うか、`shiki.toml` の `[dependencies]` に直接追記します。

```sh
shiki add jimu --path ../jimu
```

`shiki.toml` の記述例は次のとおりです。

```toml
[package]
name = "report"
version = "0.1.0"
edition = "2026"

[dependencies]
jimu = { path = "../jimu" }
```

Jimu 本体のテストは、リポジトリ直下で `shiki test` を実行して確認できます。

## モジュール構成

各形式のモジュールは独立してインポートできます。共通の ZIP / XML パッケージ操作は `jimu.ooxml` が担います。

| モジュール | 和名・役割 | 主な用途 |
|---|---|---|
| `jimu.masu` | 枡（XLSX） | 表の読取、セル・数式更新、書式・グラフ付きブック作成、型付きテーブル、行繰り返し、大容量ストリーム入出力 |
| `jimu.emaku` | 絵幕（PPTX） | スライド作成、書式付きテキスト・図形・表・画像・グラフ配置、タイトル・ノート、テキスト抽出、スライド繰り返し |
| `jimu.shorui` | 書類（DOCX） | 見出し・段落・Run 書式・リスト・リンク・画像・改ページ・結合表、ページ設定、段落・表読取、行・段落繰り返し |
| `jimu.zu` | 図（共通グラフ） | Excel と PowerPoint で共有するグラフ種別 `Kind`（`Column`, `Bar`, `Line`, `Pie`, `Scatter`） |
| `jimu.ooxml` | 共通 OOXML 層 | `Package` の開閉・エンコード・関係検証、3 形式共通のテンプレート差し込み（`render`）、画像コンテナ検査 |
| `jimu.editor` | 編集アダプター | 外部 Python ヘルパー（`tools/office.py`）を呼び出す `edit` と指示ファイル出力 `write_plan` |
| `jimu` (`jimu.lib`) | ルート・補助 | バージョン取得 `version()`、構造化エラー `Failure` と `context()` |

> **内部モジュール `jimu.formula` について**  
> 数式参照の書き換えや共有数式の展開を行う `src/formula.shiki` はパッケージ内部専用（`pub(pkg)`）として実装されており、`jimu.masu` の `repeat_row` などが内部的に利用します。

## 最小サンプル

集計データから XLSX を作成し、範囲を読み取って Word 報告書と PowerPoint スライドへ出力する最小例です。

```shiki
import jimu.masu as x
import jimu.emaku as p
import jimu.shorui as w
import jimu.ooxml as ox

async fn main() -> Result[Unit, String] effects { Async, FileSystem } {
  let book = x.workbook("集計", [
    [x.Text("試料"), x.Text("平均値")],
    [x.Text("A"), x.Number(2.5)],
    [x.Text("B"), x.Number(3.1)],
  ])?
  (await ox.save(book, "summary.xlsx"))?

  let rows = x.table(x.sheet(book, "集計")?, "A1", "B3")?

  let doc = w.append_heading(w.document(), "測定結果", 1)
  let doc = w.append_text(doc, "集計表から抽出した結果です。")
  (await ox.save(w.build(w.append_table(doc, rows))?, "report.docx"))?

  let slide = p.add_text(p.slide(), p.mm(22, 15, 290, 22), "測定結果")
  let slide = p.add_table(slide, p.mm(22, 50, 290, 84), rows)
  (await ox.save(p.build(p.add_slide(p.presentation(), slide))?, "slides.pptx"))?
  Ok(())
}
```

ファイル入出力を含むプログラムを `shiki run` で実行する際は、読み取りと新規作成を許可するポリシーファイルを用意します。

```json
{"files":{"root":".","allow":["read","create"]}}
```

```sh
shiki run --policy policy.json
```

## `jimu.ooxml` による入出力とテンプレート差し込み

### ファイルとバイト配列の開閉

`jimu.ooxml` には、ファイルシステムを直接扱う非同期 API と、メモリ上のバイト配列（`Array[Int]`）を扱う同期 API の 2 系統があります。

- `await ox.open(path)` / `await ox.save(pkg, path)`：ZIP 部品をストリームで読み書きします。`save` は**既存の出力パスでは必ず失敗**し、意図しない上書きを防ぎます。
- `ox.decode(bytes)` / `ox.encode(pkg)`：バイト配列から `Package` を展開・生成します。テストやメモリ内受け渡しに向いています。

読み込み時には `ox.inspect` により以下を自動検証します。

- ZIP 内の重複部品名や `..` によるパッケージ外参照の拒否
- `[Content_Types].xml` と各 `.rels` の整合性、参照切れ（dangling target）や型不一致の検出
- 暗号化（`encryptedPackage`）、VBA マクロ（`vbaProject`・`macroEnabled`・`macrosheet`）、デジタル署名（`_xmlsignatures/`・`digital-signature`）の拒否

### 容量上限と対応範囲

| 経路・対象 | 上限 | 補足 |
|---|---|---|
| `ox.decode` | 合計 512 KiB / 4096 部品 | メモリ内 ZIP 展開の上限 |
| `await ox.open` | 各部品 2 MiB / 合計 16 MiB / 4096 部品 | 画像など操作しない部品も各 2 MiB までそのまま保持 |
| XML 解析・書き出し（`ox.element` / `ox.part`） | 各 XML 256 KiB | `std.xml` に合わせた上限。操作しない巨大部品（例：`word/styles.xml`）は解析しない限り開いたまま保持可能 |
| 大容量シート（`masu.write_rows` / `write_sheets` / `fold_rows`） | 1 行・共有文字列・メタデータ各 256 KiB、単一 ZIP 部品 256 MiB、合計 512 MiB | 大きなワークシートは `fold_rows` で逐次読み取り |

標準的な Transitional OOXML の名前空間と接頭辞を想定しています。外部リンク（`TargetMode="External"`）は取得しません。また、書き込み中断時に新規ファイルが一部残る場合があります。

### 3 形式共通のテンプレート差し込み（`ooxml.render`）

既存の `.xlsx`・`.pptx`・`.docx` を `ox.open` で開き、`ox.render` に `(変数名, 値)` の配列を渡すと、文書内の `{{name}}` を一括置換します。

```shiki
import jimu.ooxml as ox

async fn fill_template() -> Result[Unit, String] effects { Async, FileSystem } {
  let source = (await ox.open("template.docx"))?
  let result = ox.render(source, [
    ("name", "試料 A"),
    ("value", "2.5 V"),
  ])?
  (await ox.save(result, "result.docx"))?
  Ok(())
}
```

`ooxml.render` の主な仕様は次のとおりです。

- **対象部品**：Word の本文・テンプレート・ヘッダー・フッター、PowerPoint のスライド・ノート、Excel のワークシート（直接文字列）および共有文字列（`sharedStrings`）。属性値や Excel 数式内は展開しません。
- **書式分割された変数への対応**：Office エディタが `{{na` と `me}}` のように複数 Run に分割して保存したプレースホルダーも連結して検出し、開始位置の書式を引き継いで置換します。
- **改行の保持**：Word では `<w:br/>`、PowerPoint では `<a:br/>` として改行を保存します（`\r\n`・`\r` は `\n` に正規化されます）。
- **厳格な検査**：未指定のキー、`{{{` / `}}}` のような曖昧な区切り、閉じ忘れ、重複キー・空キーはエラーになります。複数段落や複数セルをまたぐ変数には対応しません。
- **Excel 変更時の後処理**：変更した Excel 文字列からは位置情報が無効になるふりがな（`<rPh>`）を削除し、計算チェーン（`calcChain.xml`）と全シートの数式キャッシュ値を除去したうえで、開いた際の再計算（`fullCalcOnLoad="1"`・`forceFullCalc="1"`）を要求します。

## エラーに文脈を付ける（`jimu.context`）

Jimu の公開関数は `?` で連鎖しやすい `Result[T, String]` を返します。呼び出し境界で操作名を構造化したい場合は、`jimu.context` で `Failure { library, operation, detail }` に変換できます。

```shiki
import jimu as lib
import jimu.ooxml as ox

async fn load_book(path: String) -> Result[ox.Package, lib.Failure] effects { Async, FileSystem } {
  lib.context("load_book", await ox.open(path))
}
```

エラー発生時には `Failure { library: "jimu", operation: "load_book", detail: "..." }` が返ります。
