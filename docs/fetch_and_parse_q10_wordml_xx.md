日本語版ドキュメント — fetch_and_parse_q10_wordml.py

これは何をするプログラム？

ITU-T SG17 の会合ページ（doclstww.aspx）が返す WordML（XML） の「全提出文書リスト」を取得し、特定 Question（例：Q10/17）に関連する行だけを抽出して整形出力します。

主な機能
	•	会合日（6桁、例：250408）から一覧URLを自動生成して WordMLをダウンロード
	•	各カテゴリ（Contributions / Collective Letters / Reports / Temporary Documents(GEN/PLEN/WP1..4)）から AI/Question に Q10/17 が含まれる行だけを抽出
	•	重複排除（URL/番号ベース、auto|url|number から選択）
	•	出力
	•	JSON（抽出アイテム配列、カテゴリ付き）
	•	DOCX（カテゴリごとに見出し＋表：Number / Source / Title / AI/Question。Numberは ハイパーリンク）
	•	寄書番号（Contributions）の一行リスト
	•	contributions_numbers.txt（数字のみのCSV一行）
	•	contributions_numbers.docx（数字のみを表示テキストにしたハイパーリンクをカンマ区切り一行で）

表の体裁
	•	列幅テンプレート DOCX（widths_template.docx）から幅を読み取り（tblGrid/gridCol と tcW の両方に対応）
	•	表全体に 固定幅 を設定（AutoFit無効、ページ幅からはみ出しにくい）
	•	見出し行は淡い緑（#E4EFDB）の塗り、ページまたぎ時はヘッダ繰り返し

依存パッケージ

pip3 install requests beautifulsoup4 python-docx json5 pyyaml

入出力の概要
	•	入力：会合日（6桁）とターゲットQuestion（例：Q10/17）
	•	出力：
	•	q10_all.json（抽出結果）
	•	q10_table.docx（カテゴリ別の表）
	•	contributions_numbers.txt（寄書番号の数字だけCSV）
	•	contributions_numbers.docx（数字だけの表示テキストにURLハイパーリンク、一行）

コンフィグ（自動読込＆CLI上書き）
	•	カレントに config.json があれば 自動で読み込み
	•	CLI で与えた引数は 設定ファイルの値を上書き
	•	ひな型作成：--init-config path.json（上書き許可は --force）

config.json の例

{
  "mtg_date": "251203",
  "target_q": "Q10/17",
  "out_json": "q10_all.json",
  "out_docx": "q10_table.docx",
  "save_raw": "downloaded.doc",
  "template_widths_docx": "widths_template.docx",
  "contrib_numbers_out": "contributions_numbers.txt",
  "contrib_numbers_docx": "contributions_numbers.docx",
  "dedupe_by": "auto",
  "title_share_max": 0.60,
  "min_col_width": 900,
  "title_bias": 1.25
}

使い方

1) 設定ファイルを用意（推奨）

python3 fetch_and_parse_q10_wordml.py --init-config config.json --force
# ↑ 生成された config.json を編集（mtg_date 等）
python3 fetch_and_parse_q10_wordml.py

2) 直接 CLI で指定（設定ファイルなし）

python3 fetch_and_parse_q10_wordml.py \
  --mtg-date 250408 \
  --target-q Q10/17 \
  --out-json q10_all.json \
  --out-docx q10_table.docx \
  --save-raw downloaded.doc \
  --dedupe-by auto \
  --widths-template-docx widths_template.docx \
  --contrib-numbers-out contributions_numbers.txt \
  --contrib-numbers-docx contributions_numbers.docx

widths_template.docx は 1×4の表を1つだけ入れ、1行目の列幅で4列の幅を指定（本文は空でOK）。
スクリプトはまず tblGrid/gridCol、無ければ各セル tcW を読み取りにいきます。

DOCX 出力仕様
	•	見出し：カテゴリ名（太字、Heading 1）
	•	表：4列（Number / Source / Title / AI/Question）
	•	Number：文書番号（先頭ゼロを適宜除去）、ハイパーリンク
	•	ヘッダ背景：E4EFDB
	•	ヘッダ繰り返し：ページをまたいでもヘッダ行を表示
	•	列幅：テンプレから取得。テンプレが無い／不正な場合はフォールバック計算

よくある質問・トラブルシュート
	•	LibreSSL 警告：urllib3 の警告（OpenSSL 1.1.1+推奨）が出る場合がありますが、通常は無視して問題ありません。
	•	列幅が効かない：widths_template.docx の 最初の表・1行目に幅が入っているか、列数が 4列 かを確認。テンプレを開いたまま実行して上書きに失敗していないかも確認。
	•	数字のみ寄書リスト：contributions_numbers.txt は数字だけ、contributions_numbers.docx は 数字だけの表示テキストに URLハイパーリンク を付けた一行出力。
