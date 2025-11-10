# fetch_and_parse_q10_wordml.py 解説書（最新版）

**発行日**: 2025-11-03

## スクリプト概要（要点）
本書は、ITU-T SG17 会合の公開文書一覧（WordprocessingML）から、所定の課題（例：Q10/17）に関係する行のみを抽出し、議題作成に使いやすい JSON／DOCX／番号リスト（TXT／DOCX）を自動生成する スクリプト fetch_and_parse_q10_wordml.py の解説書です。

## 主要機能（ハイライト）
- WordprocessingML（.doc）を直接解析し、ログイン不要で公開リストを取得
- AI/Question 列で対象課題（例：Q10/17）をフィルタ
- 重複排除（doc番号主体／タイトル近似の自動判定）
- 列幅テンプレート（widths_template.docx）を読み取り、表の幅を再現
- Contributions / TD(GEN) / TD(PLEN) / TD(WP1) の番号一括出力（TXT／ハイパーリンク付きDOCX）
- Temporary Documents (GEN) から “LS/i” を含む題名を検出し、別表として追加
- config.json による既定値の一括管理と CLI での上書き
- --init-config と --force で雛形設定ファイルを生成

## 概要説明
スクリプトは、指定会期（例：250408）から自動生成した URL
  https://www.itu.int/md/doclstww.aspx?l=en&mtg=T25-SG17-<会期6桁>&opt=2
へアクセスし、レスポンスの WordprocessingML を解析します。抽出対象は AI/Question 列に対象課題（既定：Q10/17）を含む行です。行データは JSON に保存され、Word 表（DOCX）には [Web（ハイパーリンク）, Source, Title, AI/Question] の順で出力します。列幅は widths_template.docx（1行4列の表）から読み取り、文書幅に収まるように再配置します。

## 設定ファイル（config.json）
```
config.json（自動読込）例：
{
  "mtg_date": "250408",
  "target_q": "Q10/17",
  "filter_mode": "lenient",
  "out_json": "q10_all.json",
  "out_docx": "q10_table.docx",
  "save_raw": "downloaded.doc",
  "widths_template_docx": "widths_template.docx",
  "dedupe_by": "auto",
  "title_share_max": 0.60,
  "min_col_width": 900,
  "title_bias": 1.25,
  "contrib_numbers_out": "contributions_numbers.txt",
  "contrib_numbers_docx": "contributions_numbers.docx",
  "td_gen_numbers_out": "td_gen_numbers.txt",
  "td_gen_numbers_docx": "td_gen_numbers.docx",
  "td_plen_numbers_out": "td_plen_numbers.txt",
  "td_plen_numbers_docx": "td_plen_numbers.docx",
  "td_wp1_numbers_out": "td_wp1_numbers.txt",
  "td_wp1_numbers_docx": "td_wp1_numbers.docx"
}
※ CLI の同名オプションは設定値を上書きします。
```

## 実行方法（CLI）
```
主な CLI：
  --mtg-date 250408           会期6桁（YYMMDD）
  --target-q 'Q10/17'         対象課題
  --init-config config.json    雛形configを書き出し
  --force                      既存ファイルを上書き
  --title-share-max 0.62       Title列の最大割合
  --min-col-width 900          列の最小幅（twips）
  --title-bias 1.25            Title列の比重
（他：dedupe、テンプレート幅、番号出力の各パス指定など）
```

## 出力ファイル
出力物：
  q10_all.json               抽出アイテム一覧（カテゴリ・番号・URL 等）
  q10_table.docx             表（Web/Source/Title/AI/Question）
  contributions_numbers.txt  C番号のカンマ区切り
  contributions_numbers.docx C番号のハイパーリンク付き1行
  td_gen_numbers.txt/.docx   TD(GEN)番号の同様出力
  td_plen_numbers.txt/.docx  TD(PLEN)番号の同様出力
  td_wp1_numbers.txt/.docx   TD(WP1)番号の同様出力
  q10_table.docx 末尾に “Incoming LS/i (GEN)” の別表を自動追加

## 注意事項
注意：
・当該URLは公開一覧であり、実体ファイルはTIES認証が必要です。
・ページ構造が変わると解析が失敗する可能性があります。
・LibreSSL/古いOpenSSL環境では urllib3 の警告が出る場合があります。
