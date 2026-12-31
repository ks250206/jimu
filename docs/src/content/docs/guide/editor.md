---
title: 既存ファイルの高度な編集（editor）
description: jimu.editor と Python ヘルパー tools/office.py を使った既存 XLSX・PPTX・DOCX の高度な編集（ピボット、アニメーション、目次、コメント、変更履歴など）と制約事項を解説します。
---

`jimu.editor` は、オプションの Python アダプター `tools/office.py` を通じて既存の Office 文書に高度な編集操作を適用するためのモジュールです。

> **Shiki 標準 API との使い分け**  
> 行・段落・スライドの繰り返し展開、`{{key}}` の差し込み、グラフの新規作成、セル・数式更新は、Python に依存しない通常の Shiki API（`masu`・`emaku`・`shorui`・`ooxml`）だけで完結します。`jimu.editor` は **ピボットテーブル作成、既存グラフのデータ更新、スライド遷移・アニメーション、画像差し替え、Word の目次・相互参照・コメント・変更履歴** など、標準 API の範囲を超える操作が必要な場合に使用してください。

## 前提環境と依存パッケージ

`tools/office.py` は以下の Python パッケージを使用します。

```sh
python -m pip install openpyxl==3.1.5 python-docx==1.2.0 python-pptx==1.0.2 Pillow==11.3.0
```

操作一覧を JSON 配列として標準入力から渡して直接実行することもできます。

```sh
python -I tools/office.py input.xlsx output.xlsx < operations.json
```

既存出力パスは既定で拒否されます。上書きしたい場合のみ CLI に `--replace` を明示指定してください。戻り値として操作ごとの結果をまとめた JSON 配列が標準出力に返ります。

## Shiki からの利用方法

実行ターゲット（Interpreter / Native）に応じて 2 つの関数を使い分けます。

### 1. Interpreter で直接呼び出す（`editor.edit`）

`jimu.editor.edit(python, helper, source, target, operations)` は `operations` が妥当な JSON であることを検査したうえで、`python -I <helper> <source> <target>` を起動し、`operations` を標準入力へ渡します。

```shiki
import jimu.editor
import std.cli

async fn main() -> Result[Unit, String] effects { Async, Process, Console } {
  let args = (await cli.args())?
  let python = args.get(0).ok_or("expected Python executable")?
  let helper = args.get(1).ok_or("expected office.py path")?
  let source = args.get(2).ok_or("expected source")?
  let target = args.get(3).ok_or("expected destination")?
  let ops = "[{\"op\":\"add\",\"name\":\"Results\"}]"
  let result = (await editor.edit(python, helper, source, target, ops))?
  println(result)
  Ok(())
}
```

ポリシーファイルでは、実際に起動する引数配列（`-I` を含む）と標準入力の受け渡しを明示的に許可する必要があります。

```json
{
  "spawns": [
    {
      "argv": ["/usr/bin/python3", "-I", "/path/to/jimu/tools/office.py", "book.xlsx", "new.xlsx"],
      "stdin": true
    }
  ],
  "timeout_ms": 30000
}
```

### 2. Native で指示ファイルを出力する（`editor.write_plan`）

Native ターゲットでは、`jimu.editor.write_plan(path, operations)` で検証済みの JSON 指示ファイルを書き出し、外部から `tools/office.py` へ渡します。

```shiki
import jimu.editor

async fn main() -> Result[Unit, String] effects { Async, FileSystem } {
  await editor.write_plan("plan.json", "[{\"op\":\"add\",\"name\":\"Results\"}]")
}
```

```sh
shiki run --target native --policy policy.json
python -I tools/office.py book.xlsx new.xlsx < plan.json
```

## 操作一覧（`operations.json`）

編集指示は JSON 配列で記述し、先頭から順に適用されます。

### Excel（`.xlsx`）

`sheet` を省略するとアクティブシートが対象になります。行・列番号は **1 始まり**です。

```json
[
  {"op": "repeat", "index": 2, "records": [{"item": "A", "count": 4}, {"item": "B", "count": 8}]},
  {"op": "chart", "range": "A1:B3", "kind": "bar", "at": "D1", "title": "数量"},
  {"op": "pivot", "range": "A1:B3", "name": "集計"}
]
```

| `op` | 指定内容 |
|---|---|
| `add` / `copy` / `rename` / `delete` | シート操作。新しい名前を `name` で指定（`delete` は `sheet` のみ） |
| `set` | `cell` と `value` を設定（文字列は数式へ自動変換しません） |
| `rows` / `columns` | `index` の手前に `delta` 件挿入。負数なら `index` から削除 |
| `repeat` | `index` の 1 行を `records` の件数分展開し、書式と相対参照を複製 |
| `name` / `unname` | ブック単位の名前付き範囲（`name` と登録時の `range`） |
| `chart` | `kind` は `"bar"` または `"line"`。`range` の 1 列目がカテゴリ・1 行目が系列名。`at` に配置セル、既存置換は 0 始まりの `replace` |
| `pivot` | 先頭行を見出しとする文字列＋数値の 2 列 `range` から、新規シート `name` に合計ピボットを作成 |
| `calculate` | `cell` の数式を評価して結果を返す（同一シートの数値セル、四則演算、括弧、`SUM`・`MIN`・`MAX`・`COUNT`・`AVERAGE` 対応。キャッシュは書き換えません） |

### PowerPoint（`.pptx`）

`slide`・`master`・`layout`・`paragraph` は **0 始まり**です。図形はスライド内で一意な `name` で指定します。

| `op` | 指定内容 |
|---|---|
| `text` / `table` / `image` | `name` の図形に対して `value`（任意の `paragraph`）・`rows`（2 次元配列）・画像 `path` を更新 |
| `repeat` | 元スライドを残し、`records` の数だけ末尾に複製（テキスト・表・ノートの変数を置換） |
| `chart` | `kind`（`"bar"` / `"line"`）、`name`、`categories`、`series`（系列名→数値配列の辞書）、mm 単位の `rect`（`[左, 上, 幅, 高さ]`） |
| `chart_data` | `name` で指定した既存グラフの `categories` と `series` を更新 |
| `add` | `master` と `layout` を指定して既存レイアウトからスライド追加 |
| `notes` | `value` 指定でノート書き込み、省略で読み取り |
| `transition` | スライド切り替え効果（`kind`: `"fade"` / `"wipe"` / `"cut"`） |
| `appear` | `name` の図形に 0.5 秒後の出現効果を追加 |

### Word（`.docx`）

段落・表・行・列・画像の番号はすべて **0 始まり**です。途中の操作で段落が増減すると、後続の操作で指定する段落番号も変化します。

| `op` | 指定内容 |
|---|---|
| `paragraph` / `cell` | 段落（`paragraph` と `value` または `style`）や表セル（`table`, `row`, `column`, `value`）の更新 |
| `if` / `repeat` | `condition` が偽なら段落を削除（`if`）、または `records` 件数分を繰り返し展開（`repeat` は段落または `table` + `row`） |
| `image` | インライン画像の `index` と置換画像 `path` |
| `style` | `name`、`font`、`size`、任意の `bold` で段落スタイルを定義 |
| `toc` / `heading` / `ref` | 目次、番号 `number`（省略時は連番フィールド `SEQ JimuHeading`）・ブックマーク `name`・任意の `level` 付き見出し `value`、ブックマーク参照を末尾に追加 |
| `section` | 新しいセクションの段組み数 `columns` |
| `comment` / `insert` | `paragraph` に `author` と `value` を指定してコメントまたは変更履歴の挿入（`w:ins`）を追加 |

## 制約事項と注意点

- **セキュリティ境界**：Python プロセスは Shiki のファイルポリシーの外側で実行されます。ファイル参照先と画像パスは Python プロセスの作業ディレクトリ基準で解決されるため、**信頼できる入力ファイルと編集指示のみ**に使用してください。
- **保存方式と上限**：同じディレクトリの一時ファイルへ書き出してから配置します。既定の新規作成はハードリンクに対応したファイルシステムが必要です。展開後の合計サイズは 256 MiB までで、メモリに読み込みます。マクロと署名は非対応です。
- **再構築時の書式落ち**：`openpyxl` / `python-docx` / `python-pptx` がファイルを再構築する際、各ライブラリが未対応の拡張要素や細かな書式が落ちる場合があります。必ず原本を残し、生成結果を確認してください。
- **Excel の行列編集の制約**：
  - 結合セルを含むシートでは `rows` / `columns` を拒否します。
  - 数式調整は通常の A1 参照が対象で、削除対象を参照する数式や解決できない数式はエラーになります。
  - 名前付き範囲・グラフ参照・入力規則は行列編集に自動追従しません。シートコピーはセル中心（図形・グラフは非複製）、シート名変更・削除時の他シート参照も自動調整されません。構造変更を先に済ませてから参照・グラフを作成してください。
- **PowerPoint の制約**：`repeat` はグラフ・グループ図形・アニメーションの複製に非対応です。`appear` は既存のタイミング設定（`<p:timing>`）を持つスライドを拒否します。
- **Word の制約**：`toc`（目次）と `ref`（相互参照）は Word 側でフィールドを更新して表示を確定させてください。変更履歴は文字の挿入（`insert`）のみ対応します。
