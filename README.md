# jimu（事務）

Office document tools for Shiki — XLSX, PPTX and DOCX.

一つの集計結果から、表計算ファイル、発表資料、報告書を作るためのライブラリです。

| モジュール | 形式 | 最初の用途 |
|---|---|---|
| `jimu.masu`（枡） | XLSX | 表の読取とセル更新 |
| `jimu.emaku`（絵幕） | PPTX | スライドの作成と図の配置 |
| `jimu.shorui`（書類） | DOCX | 見出し・本文・表の生成 |
| `jimu.ooxml` | 共通 | 部品と参照関係の管理 |

## 使い方

[Shiki 0.10.0（28ed34b）](https://github.com/ks250206/shiki-lang/tree/28ed34bf66755b93d4086dff5d32be8eec4098b1) の Linux Interpreter で確認しています。CLI を PATH に置き、このリポジトリで `shiki test` を実行してください。利用側のプロジェクトからは `shiki add jimu --path ../jimu` で追加できます。

```shiki
import jimu.masu as x
import jimu.emaku as p
import jimu.shorui as w
import jimu.ooxml as ox

fn report() -> Result[ox.Package,String] {
  let book = x.workbook("集計", [[x.Text("試料"), x.Text("平均値")], [x.Text("A"), x.Number(2.5)]])?
  let rows = x.table(x.sheet(book,"集計")?, "A1", "B2")?
  let doc = w.append_heading(w.document(), "測定結果", 1)
  w.build(w.append_table(doc, rows))
}
```

[サンプル](examples/report/src/main.shiki)では2シートのブックを開き、B2 を更新し、集計表を編集可能なスライドと文書に配置します。次のテストは入力を一時ディレクトリに作り、生成物を別の実装で読み戻します。Python は相互運用テスト用です。Linux で Interpreter と Native の両方を確認しました。

```sh
cd examples/report
python -m pip install xlsxwriter openpyxl python-docx python-pptx 'Pillow>=10.1'
python interop.py
python interop.py --target native
```

## 対応範囲

- `ooxml.decode / encode` はバイト配列用です。decode の展開上限は合計512 KiBです。`await ooxml.open(path)` は ZIP を部品ごとに読み、各2 MiB、合計16 MiB、4096部品に制限します。展開後の部品と解析する XML はメモリに載ります。
- `await ooxml.save(package,path)` は既存パスで失敗します。サンプルのポリシーは読込と新規作成を許可します。書込中断時は新規ファイルが一部残る場合があります。外部リンクは取得しません。暗号化、マクロ、署名付き文書は対象外です。標準的な Transitional OOXML の名前空間と接頭辞を想定しています。
- `masu.read_range` の両端を含みます。番地は大文字の A1 形式です。Cell の value は空白・文字列・数値・真偽値・エラーを区別し、数式セルではキャッシュ値を返します。formula は数式本文です。計算は閲覧側に任せます。日付と通貨の表示書式は適用しません。
- `masu.set_cell` は既存セルを値で置き換え、再計算を要求します。共有数式、リッチテキストなど置換時に保持できない構造や計算チェーンがある場合は拒否します。未変更部品は展開後のバイト列を保持します。
- `emaku` は 16:9 の新規資料にテキスト、表、PNG を指定順で追加します。Rect は EMU 単位で、mm 関数は整数ミリを受け取ります。写真は指定枠に合わせて伸縮します。PNG はコンテナと CRC を検査します。文字量に応じた自動レイアウトは行いません。
- `shorui` は新規文書の見出し、段落、太字・斜体の Run、表に対応します。改ページは閲覧側に委ねます。

[設計書](DESIGN.md) · [テスト](tests/core.shiki)
