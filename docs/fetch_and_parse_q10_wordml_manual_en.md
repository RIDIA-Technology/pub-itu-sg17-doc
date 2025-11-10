# fetch_and_parse_q10_wordml.py — User Guide (Latest)

**Release date**: 2025-11-03

## Short Overview
This guide explains the script fetch_and_parse_q10_wordml.py, which downloads the ITU‑T SG17 public document list (WordprocessingML), extracts rows related to a target Question (e.g., Q10/17), and generates JSON/DOCX and number lists (TXT/DOCX) for agenda drafting.

## Key Features
- Parses WordprocessingML (.doc) directly; no login for the public list
- Filters by AI/Question (e.g., Q10/17)
- De-duplication by doc number and fuzzy title match (auto)
- Reproduces table column widths from widths_template.docx
- One-line number lists for Contributions / TD(GEN) / TD(PLEN) / TD(WP1) (TXT and URL-linked DOCX)
- Detects titles containing “LS/i” under Temporary Documents (GEN) and appends a dedicated table
- Centralized defaults via config.json with CLI override
- Generates a config template with --init-config (use --force to overwrite)

## Detailed Overview
The script constructs a URL like
  https://www.itu.int/md/doclstww.aspx?l=en&mtg=T25-SG17-<YYMMDD>&opt=2
for the specified meeting code (e.g., 250408), downloads the WordprocessingML response, and parses rows whose AI/Question column contains the target Question (default: Q10/17). The extracted items are saved as JSON and also rendered to a DOCX table with columns [Web (hyperlink), Source, Title, AI/Question]. Column widths are read from a widths_template.docx (single-row, 4-column table) and applied to fit the page width.

## Configuration (config.json)
```
Sample config.json (auto-loaded):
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
* CLI options with the same names override config values.
```

## Usage (CLI)
```
Key CLI options:
  --mtg-date 250408          6-digit meeting code (YYMMDD)
  --target-q 'Q10/17'        Target Question
  --init-config config.json  Write a template config
  --force                    Overwrite existing files
  --title-share-max 0.62     Max share for Title column
  --min-col-width 900        Minimum column width (twips)
  --title-bias 1.25          Weighting factor for Title
(Plus: dedupe, widths template, number‑list output paths, etc.)
```

## Outputs
Outputs:
  q10_all.json               All extracted items (category, number, URL, etc.)
  q10_table.docx             Table (Web/Source/Title/AI/Question)
  contributions_numbers.txt  Comma-separated C numbers
  contributions_numbers.docx One-line C numbers with hyperlinks
  td_gen_numbers.txt/.docx   Same for TD(GEN)
  td_plen_numbers.txt/.docx  Same for TD(PLEN)
  td_wp1_numbers.txt/.docx   Same for TD(WP1)
  Additional table appended: "Incoming LS/i (GEN)" at the end of q10_table.docx

## Notes
Notes:
• The URL is a public list; accessing actual documents requires TIES credentials.
• Parsing may break if the page structure changes.
• On systems with LibreSSL/older OpenSSL, urllib3 warnings may appear.
