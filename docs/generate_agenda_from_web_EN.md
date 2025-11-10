# generate_agenda_from_web.py

## Overview
`generate_agenda_from_web.py` is a Python-based automation tool developed by **RIDIA Technology** for generating ITU-T meeting agenda documents from a DOCX template and structured JSON data.  
It is designed for the use of **ITU-T SG17 members**, enabling the automatic creation of categorized document lists, hyperlinks, and session schedules.

This tool is released under the **Apache License, Version 2.0**, and aims to support transparent and efficient document preparation in international standardization activities.

---

## Key Features
- **Placeholder Replacement**
  - `{{MEETING_1ST}}` and `{{MEETING_LASTDAY}}`: Replace with meeting start and end dates.
  - `{{MEETING_SESSION_PLAN}}`: Automatically expands to show weekdays between the start and end dates, with four daily session slots (S1–S4).

- **Category-Based Document Lists and Tables**
  - Supported categories: `CONTRIB`, `GEN`, `PLAN`, `WP1`, and `REPORT`.
  - Each category can display:
    - A **number-only hyperlink list**
    - A **4-column table** (`Number`, `Title`, `Source`, `AI/Question`).

- **Font and Formatting**
  - All inserted text uses **Times New Roman**.
  - Hyperlinks are displayed in **blue with underlines**.

---

## Input Files

### 1. Template (Word)
A `.docx` file containing the placeholders where content should be inserted, such as:
```
{{MEETING_1ST}}, {{MEETING_LASTDAY}}, {{MEETING_SESSION_PLAN}}
{{CONTRIBUTION_LIST_NoOnlyForm}}, {{DOC_TABLE_CONTRIB}}, etc.
```

### 2. items.json
A JSON array containing document metadata.
Example:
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

### 3. config.json (optional)
```json
{
  "MEETING_1ST": "20251203",
  "MEETING_LASTDAY": "20251211"
}
```

---

## Usage
```bash
python3 generate_agenda_from_web.py   --template agenda_template.docx   --out agenda_output.docx   --items items.json   --config config.json   --meeting-1st 20251203   --meeting-lastday 20251211
```

The script replaces placeholders with corresponding data and outputs a fully formatted `.docx` file.

---

## License
This software is released under the **Apache License 2.0**.  
© 2025 RIDIA Technology. All rights reserved.
