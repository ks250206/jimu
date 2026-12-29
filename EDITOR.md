# ファイル編集アダプター

行・段落・スライドの繰り返しとグラフの作成は、Python を使わない `masu`、`shorui`、`emaku` の関数でもできます。[README](README.md) を参照してください。このアダプターは、ピボット、既存グラフの更新、アニメーション、Word の目次やコメントなどに使います。

信頼できるファイルと編集指示に対して、配列の先頭から順に操作します。ファイルの参照先と画像のパスは Python プロセスの作業ディレクトリを基準に解決します。Python は Shiki のファイルポリシーの外で実行されます。

~~~sh
python -m pip install openpyxl==3.1.5 python-docx==1.2.0 python-pptx==1.0.2 Pillow==11.3.0
python -I tools/office.py input.xlsx output.xlsx < operations.json
~~~

たとえば A1 に「品目」、B1 に「数量」、A2 に `{{item}}`、B2 に `{{count}}` があるブックには次の指示を使います。

~~~json
[
  {"op":"repeat","index":2,"records":[{"item":"A","count":4},{"item":"B","count":8}]},
  {"op":"chart","range":"A1:B3","kind":"bar","at":"D1","title":"数量"},
  {"op":"pivot","range":"A1:B3","name":"集計"}
]
~~~

出力は操作ごとの戻り値の JSON 配列です。保存は同じディレクトリの一時ファイルを開き直してから行います。既存出力は拒否し、CLI に明示的に `--replace` を付けた場合だけ置換します。標準の新規作成はハードリンクに対応したファイルシステムが必要です。展開後の合計は256 MiBまでで、メモリに読み込みます。マクロと署名は非対応です。各ライブラリが再構築する際に、対応外の拡張や書式が落ちる場合があります。原本を残し、出力を確認してください。

Shiki Interpreter では [editor.edit](examples/editor/src/main.shiki) に Python、スクリプト、入力、出力のパスと指示の JSON を渡します。ポリシーには実際の引数と標準入力を許可します。[起動・検証例](tests/bridge.py) を参照してください。Native では [editor.write_plan](examples/plan/src/main.shiki) で指示を保存し、上記コマンドに渡します。

## Excel

`sheet` を省略するとアクティブシートを使います。行・列は1始まりです。

| op | 指定内容 |
|---|---|
| add / copy / rename / delete | 新しい名前を name で指定。delete は sheet のみ |
| set | cell と value。文字列は数式に変換しません |
| rows / columns | index の手前に delta 件挿入。負なら index から削除 |
| repeat | index の1行を records の件数に合わせて展開。書式と相対参照を複製 |
| name / unname | ブック単位の name と登録時の range |
| chart | kind は bar または line。range の1列目がカテゴリ、1行目が系列名。at は配置セル。replace で既存グラフの0始まりの番号を指定可能 |
| pivot | range の先頭行は見出し。文字列と数値の2列を指定し、name の新規シートに合計を作成 |
| calculate | cell の数式を評価して返す。同じシートの数値セル、四則演算、括弧、SUM・MIN・MAX・COUNT・AVERAGE を使用可能。キャッシュは書き換えません |

行列編集で更新するのは通常の A1 形式のセル数式です。削除する参照先や対象範囲の解決ができない数式はエラーになります。結合セルがあるシートでは行列編集を拒否します。名前付き範囲、グラフの参照、入力規則などは自動で追従しません。シートのコピーはセル中心で、図形やグラフは複製されません。シート名変更・削除では他シートからの参照は自動調整されません。複雑な文書では先に構造を編集してから参照とグラフを作成してください。

## PowerPoint

slide、master、layout、paragraph は0始まりです。図形はスライド内で一意な name で指定します。

| op | 指定内容 |
|---|---|
| text / table / image | それぞれ value と任意の paragraph、rows の二次元配列、画像 path を指定 |
| repeat | 元スライドを残し、records の数だけ末尾に複製。テキスト、表、ノートの変数を置換。グラフ・グループ図形・アニメーションの複製は非対応 |
| chart | kind は bar または line。name、categories、系列名から数値配列への辞書 series、mm 単位の rect [左, 上, 幅, 高さ] |
| chart_data | name で指定した既存グラフの categories と series を更新 |
| add | master と layout で既存レイアウトを選択 |
| notes | value で書き込み、省略で読み取り |
| transition | kind に fade、wipe、cut を指定 |
| appear | name の図形に0.5秒後の出現効果を追加。既存のタイミング設定があるスライドは拒否 |

## Word

段落、表、行、列、画像の番号は0始まりです。処理の途中で段落が増減すると次の操作で使う番号も変わります。

| op | 指定内容 |
|---|---|
| paragraph / cell | paragraph と value または style。セルは table、row、column と value |
| if / repeat | paragraph を condition が偽なら削除、または records の件数分繰り返し。repeat は table と row でも可 |
| image | インライン画像の index と画像 path |
| style | name、font、size、任意の bold で段落スタイルを定義 |
| toc / heading / ref | 目次、指定番号 number 付き見出し value、ブックマーク name への参照を末尾に追加。見出しには name と任意の level を指定 |
| section | 新しいセクションの段数 columns |
| comment / insert | paragraph に author と value を指定してコメントまたは挿入履歴を追加 |

目次と相互参照は Word でフィールドを更新してください。見出し番号を省略すると連番フィールドを使用します。変更履歴は追加した文字の挿入に対応します。すべての操作の具体例は [3形式のテスト](tests/editor.py) にあります。
