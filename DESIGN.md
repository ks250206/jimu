# jimu（事務） 設計書

初版案 · 以下の型名と操作名は設計上の候補です。実装時に対象のShikiでコンパイルと動作を確認します。

## 最初に通すシナリオ

集計表の列「試料」「平均値」を masu で読み、同じ行列を emaku の発表用スライドと shorui の報告書に配置する。表の見出しと値は編集可能な状態を保つ。図は PNG を受け取る。各形式は単独でも使え、他の形式の実装に依存しない。

## 共通層と保存契約

- `ooxml.Package` は正規化した部品名、Content Type、バイト列、参照元ごとの Relationship 集合を持つ。文書本体はルートの関連から特定し、相対パスは参照元を基準に解決する。ID は参照元の中で一意にする。
- 読込時は ZIP の重複名、ルート外への遷移、展開量の超過を拒否する。外部リンクは取得しない。暗号化、署名、マクロを含む編集は初版で拒否する。
- 編集は変更対象の部品だけを再構築する。未変更部品は展開後のバイト列を維持する。変更部品内の未知の要素を保持できなければ保存前に失敗させる。保存先は新規ファイルを既定とし、参照切れと型の不整合を検査する。
- エラーには処理段階、部品名、セル番地や図形ID、原因を含める。失敗時に入力を上書きしない。

## 形式別の境界

| モジュール | モデルと操作案 | 初版で保証すること |
|---|---|---|
| masu | Workbook → Sheet → Cell、read_range / set_cell | 番地は A1 形式。空白、空文字、数値、真偽値、数式とキャッシュ値を区別。共有文字列と直接文字列を読む。数式は評価しない |
| emaku | Presentation → Slide → Shape、add_slide / add_text / add_picture / add_table | マスターとレイアウトを各スライドに関連付ける。座標は整数 EMU で保持し、mm 換算は境界で行う。描画順を保存する |
| shorui | Document → Block → Paragraph / Table、append_heading / append_table | 段落と文字列の書式を分ける。先頭末尾の空白、日本語、改行を保持する。自動改ページは閲覧側に委ねる |

## 実装順序と受け入れテスト

1. **共通層**　小さな検体で部品を往復する。同じ rId を別のスライドで使用でき、同じ参照元での重複や存在しない参照先は検出できる。
2. **masu**　2シートのブックで B2 だけを書き換える。他シートの XML、画像、数式本文とセル書式を照合する。値変更後の古い計算結果は保証せず、再計算を要求する。
3. **emaku**　タイトルと表を持つ1枚目、画像を持つ2枚目を生成する。再読込で順序と座標を検証し、PowerPoint または LibreOffice で修復警告と文字のはみ出しを確認する。
4. **shorui**　日本語の見出し、段落、2列の表を出力し、別の読取実装で行列と文字列を照合する。3形式を通した値の一致を回帰テストにする。

## 容量と移植性

標準の一括 ZIP 展開は合計512 KiBが上限。小さな検体とファイルストリームの経路を分け、後者はまず Linux / macOS の Native と Interpreter で検証する。ZIP を逐次展開しても巨大なシート XML の全体解析はメモリを消費する。部品ごとの上限を設け、行単位の解析を後続課題とする。ブラウザでの大容量処理は保留。

## Shikiとの接点

調査基準は [shiki-lang 28ed34b](https://github.com/ks250206/shiki-lang/tree/28ed34bf66755b93d4086dff5d32be8eec4098b1)。次の実装と仕様を参照し、対応ターゲットはテストを通した組み合わせだけを明記する。

- [archive](https://github.com/ks250206/shiki-lang/blob/28ed34bf66755b93d4086dff5d32be8eec4098b1/crates/shiki-syntax/std/archive.shiki)
- [xml](https://github.com/ks250206/shiki-lang/blob/28ed34bf66755b93d4086dff5d32be8eec4098b1/crates/shiki-syntax/std/xml.shiki)
- [data](https://github.com/ks250206/shiki-lang/blob/28ed34bf66755b93d4086dff5d32be8eec4098b1/crates/shiki-syntax/std/data.shiki)
- [specification/0382-streaming-compress-and-archive.md](https://github.com/ks250206/shiki-lang/blob/28ed34bf66755b93d4086dff5d32be8eec4098b1/specification/0382-streaming-compress-and-archive.md)
