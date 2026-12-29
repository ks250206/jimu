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

[Shiki 0.14.0](https://github.com/ks250206/shiki-lang/releases/tag/v0.14.0) の Linux Interpreter で確認しています。CLI を PATH に置き、このリポジトリで `shiki test` を実行してください。利用側のプロジェクトからは `shiki add jimu --path ../jimu` で追加できます。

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

- `ooxml.decode / encode` はバイト配列用です。decode の展開上限は合計512 KiBです。`await ooxml.open(path)` は ZIP を部品ごとに読み、各2 MiB、合計16 MiB、4096部品に制限します。解析と書き出しができる XML は std.xml に合わせて各256 KiBが上限です。画像や、書式定義など操作で使わない部品は、各2 MiBまでそのまま保持します。展開後の部品と解析する XML はメモリに載ります。
- `await ooxml.save(package,path)` は既存パスで失敗します。サンプルのポリシーは読込と新規作成を許可します。書込中断時は新規ファイルが一部残る場合があります。外部リンクは取得しません。暗号化、マクロ、署名付き文書は対象外です。標準的な Transitional OOXML の名前空間と接頭辞を想定しています。
- `masu.read_range` の両端を含みます。番地は大文字の A1 形式です。Cell の value は空白・文字列・数値・真偽値・エラーを区別し、数式セルではキャッシュ値を返します。formula は数式本文です。計算は閲覧側に任せます。日付と通貨の表示書式は適用しません。ISO 日付セル（t="d"）は Text として返します。
- `masu.set_cell` は既存セルを値で置き換え、再計算を要求します。共有数式、リッチテキストなど置換時に保持できない構造がある場合は拒否します。計算チェーンと、全シートの数式の保存済みの計算結果は取り除き、閲覧側の再計算で作り直します。それ以外の未変更部品は展開後のバイト列を保持します。書き換えた後の数式セルの値は、Excel などで開いて保存し直すまで Blank です。
- `emaku` は 16:9 の新規資料にテキスト、表、PNG を指定順で追加します。Rect は EMU 単位で、mm 関数は整数ミリを受け取ります。写真は指定枠に合わせて伸縮します。Word と PowerPoint は PNG のコンテナと CRC、JPEG のマーカー・フレーム・スキャンの構造を検査します。ピクセルのデコード検証は行いません。文字量に応じた自動レイアウトは行いません。
- `shorui` は新規文書の見出し、段落、太字・斜体の Run、表に対応します。明示的な改ページには BreakPage を指定します。

[設計書](DESIGN.md) · [テスト](tests/core.shiki)

## 0.2 のテンプレート

既存ファイルを ooxml.open で開き、ooxml.render に変数名と文字列の組を渡します。書式で分割されたプレースホルダーにも対応します。置換後の文字列は開始位置の書式を引き継ぎます。

~~~shiki
let source = (await ox.open("template.docx"))?
let result = ox.render(source, [("name", "試料 A"), ("value", "2.5 V")])?
(await ox.save(result, "result.docx"))?
~~~

変数は文書側に {{name}} のように書きます。Word の段落・ヘッダー・フッター、PowerPoint の段落・ノート、Excel の直接文字列・共有文字列が対象です。属性や数式には展開しません。未指定の変数はエラーです。複数の段落やセルをまたぐ変数には対応しません。置換で元の位置情報が無効になるため、変更した Excel 文字列ではふりがなを取り除きます。Excel ファイルを変更した場合は計算チェーンと保存済みの計算結果を取り除き、開いたときの再計算を要求します。Word と PowerPoint では差し込み値の改行を明示的な改行要素として保存します。

## Excel

- sheet_names は表示順にシート名を返します。put_cell と put_formula は既存のセルと未作成の番地の両方に書き込めます。数式は先頭の等号を省略できます。計算結果は Excel 側で更新してください。
- 新規作成には masu.build に Grid の配列と Style の配列を渡します。Field.style の0は既定、1からが登録した書式です。Style.format には yyyy-mm-dd、0.0%、通貨記号と桁区切りなど Excel の表示形式を指定できます。date_value は1900年方式、time_value は1日に対する割合を返します。
- Grid の widths は Excel の列幅、heights はポイント単位です。merges、filter は A1:B2 形式、freeze_rows と freeze_cols は先頭から固定する数です。
- 結合範囲に書く場合は左上の番地を指定してください。ほかの位置への直接書き込みはエラーになります。
- Grid.validations は範囲と入力規則の組の配列です。Choices はカンマ、二重引用符、改行を含まない項目を受け取り、区切りを含めて UTF-16 で255コード単位までです。Between は上下限を含む数値を許可します。どちらも空欄を許します。閲覧ソフトでの入力時に適用されます。
- Grid.scales に ColorScale を渡すと、最小値から最大値まで2色で塗り分けます。area は A1:B2 形式、low と high は6桁の RGB です。入力規則と色の適用範囲は行列編集に合わせて移動します。
- edit_grid は出力前の Grid に対し1始まりの位置で InsertRow、DeleteRow、InsertColumn、DeleteColumn を適用します。同じシート内の大文字 A1 参照、絶対参照、範囲の端点、列全体（A:A）や行全体（1:5）の参照を調整します。削除した参照先、他シート参照、文字列リテラルなどはエラーとして扱います。既存ファイルの行を増やす場合は repeat_row を使います。
- Grid.charts に Chart を渡すとグラフを作ります。area の1行目が系列名、1列目が項目（散布図では x の値）、残りが値です。kind は zu.Column、Bar、Line、Pie、Scatter、at は左上の番地、width と height は mm です。既存ブックには add_chart で追加します。

~~~shiki
import jimu.zu
let chart = x.Chart { area: "A1:C13", at: "E2", kind: zu.Line, title: "売上", y_title: "万円", .. }
let result = x.add_chart(book, "月別", chart)?
~~~

### 行の繰り返し

`masu.repeat_row(package, シート名, 行番号, records)` は、{{name}} を書いた雛形の1行を件数分に増やします。行番号は1始まりです。セル全体が1つの変数なら数値や日付の型を保ちます。

~~~shiki
let rows = [[("item", x.Text("りんご")), ("price", x.Number(120.0))], [("item", x.Text("みかん")), ("price", x.Number(80.0))]]
let filled = x.repeat_row(book, "明細", 3, rows)?
~~~

- 書式、行の高さ、1行内の結合を複製します。雛形行の数式は各行に合わせます。下の行、SUM(D3:D3) のような合計範囲、他シートの数式、名前付き範囲、印刷範囲、条件付き書式、入力規則、フィルター、Excel テーブル、図の位置、グラフの範囲も合わせて更新します。
- 0件なら雛形の変数と値を消し、書式だけの行を1行残します。残りの変数は続けて ooxml.render で差し込めます。
- 雛形行にかかる複数行の結合、雛形行以下のコメント、ピボットテーブルがあるシート、雛形行の配列数式はエラーです。複数シートにまたがる参照（Sheet1:Sheet3!A1）もエラーです。シートの XML は展開後も256 KiBまでです。

### 大きいシート

[行単位の例](examples/stream/src/main.shiki) は examples/stream で shiki run --target native --policy policy.json を実行できます。large.xlsx が存在しないディレクトリで実行してください。

- write_rows は1始まりの行番号から値の配列を生成し、単一シートを ZIP へ順次出力します。
- write_sheets は書式付きの複数シートを順次出力します。SheetRows の grid には見出し行と列幅・固定行・結合・グラフなどを指定し、count と row で続きの行を渡します。row はシート上の行番号を受け取り、Field の配列を返します。Field.style は渡した Style の番号です。
- fold_rows は実在する各行の番号と番地から Cell への辞書を渡します。指定シートだけを逐次展開し、共有文字列はメモリに載せます。明示的な行番号とセル番地を持つ通常の UTF-8 XML が対象です。コメント、CDATA、接頭辞付きの行タグは対象外です。
- 上限はタグを含む1行、共有文字列、ブック定義、各リレーションにつきそれぞれ256 KiB、単一 ZIP 部品256 MiB、合計512 MiBです。大きなシートを保存した後に読み戻す場合も fold_rows を使います。

## PowerPoint と Word

- emaku.build_sized はスライドの幅と高さを EMU で受け取ります。add_styled は書体・色・サイズ・箇条書きなど、add_shape は矩形・楕円・矢印・線などを指定できます。画像は PNG と JPEG を受け取ります。arrange は作成中の資料に対し0始まりのスライド番号の配列で複製、並べ替え、削除を行います。slide_text は既存資料から表示順にテキストを抽出します。
- emaku.with_title はレイアウトのタイトル枠に文字を入れます。アウトライン表示やスライド一覧に題名が出ます。with_notes は発表者ノートを付け、slide_notes は既存資料のノートを表示順に返します。
- emaku.add_chart は編集できるグラフを置きます。Chart には categories と、系列名と値の組の配列 series を渡します。データのブックを資料に埋め込みます。種類は Excel と同じです。
- emaku.repeat_slide は既存資料の1枚を件数分に複製し、本文とノートの変数を差し込みます。番号は0始まりです。画像は共有します。グラフ、SmartArt、動画などを含むスライドと0件はエラーです。
- shorui.Paragraph には align（left、center、right、justify）、前後の間隔 before と after（twip）、行間 line（%）を指定できます。
- shorui.append_layout は TableLayout で列幅 widths（twip）、列ごとの配置 aligns、セル結合 merges、見出し行の有無 header を指定した表を作ります。結合で隠れるセルは空文字列にしてください。見出し行はページごとに繰り返します。
- shorui.tables は本文直下の表を、表・行・列の順の文字列の配列で返します。結合したセルの文字は左上だけに入ります。入れ子の表は対象外です。
- shorui.repeat_row（表の番号、行の番号）と repeat_paragraph（paragraphs と同じ番号）は、既存文書の行や段落を件数分に増やして変数を差し込みます。番号は0始まりです。0件なら取り除きます。
- shorui.append_block で BreakPage、Items、Hyperlink、Picture を追加します。画像サイズは EMU、build_page の用紙と余白は twip（1/20ポイント）です。ヘッダー、フッター、ページ番号を指定できます。paragraphs は本文直下の段落テキストを取得します。
- [実行例](examples/report/src/main.shiki) と [相互運用テスト](examples/report/interop.py) に3形式の設定と検証手順があります。

## 型付きの Excel テーブル

`masu.read_records(package, "Sheet", "A1", "D10")` は先頭行の見出しをキーにして各行を読みます。空の見出しや重複はエラーです。`Records.columns` で列の順序を選び、`write_records` で新しいブックに書けます。[型付きテーブルの例](tests/records.shiki)

- Scalar は通常のセル値、DateTime は ISO 日付と1日に対する時刻の割合、ClockValue は時刻の数値、Percent は元の比率です。25% は 0.25 です。
- 組み込みの一般的な日付・時刻・割合と単純なカスタム表示形式を判定します。複雑なロケール指定や引用符付きの表示形式では元の数値を保持します。1900年と1904年の基準日に対応し、実在しない1900年2月29日はエラーになります。数式セルはキャッシュの値を使います。

## 既存ファイルの編集

[編集操作と制約](EDITOR.md) に、ピボット、アニメーション、画像の差し替え、Word の目次とコメントなど、Python のライブラリを使う操作をまとめました。行・段落・スライドの繰り返しとグラフの作成は上記の Shiki API だけでできます。追加の Python 依存はこのファイル編集機能だけで使います。通常の Shiki API は従来どおり単独で利用できます。

## API と互換性

[公開 API 一覧](API.md) と [変更履歴](CHANGELOG.md) を参照してください。既存の Result 戻り値を保ち、必要な箇所で `context("load", result)` を使うと、ライブラリ名、操作名、元のエラーを持つ Failure に変換できます。

`shiki test` でテストを実行します。`python tools/quality.py` は API 一覧と実装の一致を検査し、[性能測定用の例](examples/performance/src/main.shiki) を Interpreter で測定します。中央値が設定した上限を超えると失敗します。実行環境の差を考慮した粗い検査です。公開 API の変更時は互換性と移行方法を確認して変更履歴に記載し、`python tools/quality.py --update` で一覧を更新します。将来廃止する API は削除前に代替手段を案内します。
