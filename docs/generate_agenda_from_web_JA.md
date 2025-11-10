# generate_agenda_from_web.py

## 概要
`generate_agenda_from_web.py` は、**RIDIA Technology**（武智洋の個人事業屋号）によって開発された、ITU-T会合向けアジェンダ生成自動化ツールです。  
本ツールは **ITU-T SG17 メンバー**向けに設計されており、DOCXテンプレートと構造化されたJSONデータを基に、カテゴリ別文書一覧、ハイパーリンク、会期スケジュールなどを自動生成します。

本プログラムは **Apache License 2.0** の下で公開され、国際標準化活動における文書準備の効率化と透明性向上を目的としています。

---

## 主な特徴
- **プレースホルダの自動置換**
  - `{{MEETING_1ST}}`, `{{MEETING_LASTDAY}}`: 会期開始・終了日を自動挿入
  - `{{MEETING_SESSION_PLAN}}`: 開催期間内の平日を抽出し、各日に `S1～S4` のセッション枠を展開

- **カテゴリ別ドキュメント一覧と表の生成**
  - 対応カテゴリ: `CONTRIB`, `GEN`, `PLAN`, `WP1`, `REPORT`
  - 各カテゴリには以下を出力可能:
    - **番号のみのハイパーリンク一覧**
    - **4列テーブル**（`Number`, `Title`, `Source`, `AI/Question`）

- **書式設定**
  - すべての挿入文字は **Times New Roman** フォント
  - ハイパーリンクは **青色＋下線付き**

---

## 入力ファイル

### 1. テンプレート（Word形式）
DOCXファイル内に、以下のようなプレースホルダを記載します。
```
{{MEETING_1ST}}, {{MEETING_LASTDAY}}, {{MEETING_SESSION_PLAN}}
{{CONTRIBUTION_LIST_NoOnlyForm}}, {{DOC_TABLE_CONTRIB}}, など
```

### 2. items.json
ドキュメント情報を格納したJSON配列。
例:
```json
[
  {
    "category": "REPORT",
    "number": "123",
    "title": "Example Title",
    "source": "Japan / NEC",
    "ai_q": "Q10/17",
    "url": "https://example.com/doc/123"
  }
]
```

### 3. config.json（任意）
```json
{
  "MEETING_1ST": "20251203",
  "MEETING_LASTDAY": "20251211"
}
```

---

## 使用方法
```bash
python3 generate_agenda_from_web.py   --template agenda_template.docx   --out agenda_output.docx   --items items.json   --config config.json   --meeting-1st 20251203   --meeting-lastday 20251211
```

上記コマンドにより、プレースホルダがすべて置換され、整形済みのWord文書が出力されます。

---

## ライセンス
本ソフトウェアは **Apache License 2.0** の下で公開されています。  
© 2025 RIDIA Technology. All rights reserved.
