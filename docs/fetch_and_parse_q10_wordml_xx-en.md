English Documentation — fetch_and_parse_q10_wordml.py

What does this script do?

It downloads the WordML (XML) “all-submitted-documents list” from ITU-T SG17 meeting pages (doclstww.aspx), filters rows by a target Question (e.g., Q10/17) across all categories, and produces clean outputs.

Key capabilities
	•	Build the list URL from a 6-digit meeting date (e.g., 250408) and download the WordML
	•	Parse categories (Contributions / Collective Letters / Reports / Temporary Documents (GEN/PLEN/WP1..4)) and keep rows whose AI/Question contains Q10/17
	•	De-duplicate rows (auto|url|number)
	•	Outputs
	•	JSON (array of filtered items, with category)
	•	DOCX (per-category tables: Number / Source / Title / AI/Question; Number is a hyperlink)
	•	Contribution numbers as one-line lists
	•	contributions_numbers.txt (digits only, CSV one-liner)
	•	contributions_numbers.docx (digits-only display text with hyperlinks, comma-separated, single line)

Table formatting
	•	Read column widths from a widths template DOCX (widths_template.docx), supporting both tblGrid/gridCol and tcW
	•	Force fixed table layout (AutoFit off) to reduce overflow
	•	Header shading in pale green (#E4EFDB), repeat header row across page breaks

Dependencies

pip3 install requests beautifulsoup4 python-docx json5 pyyaml

Inputs & Outputs
	•	Inputs: meeting date (6 digits) & target Question (e.g., Q10/17)
	•	Outputs:
	•	q10_all.json (filtered results)
	•	q10_table.docx (category-grouped tables)
	•	contributions_numbers.txt (digits-only CSV one line)
	•	contributions_numbers.docx (URL-linked DOCX, single line)

Config (auto-load & CLI override)
	•	If config.json exists in the current directory, it is auto-loaded
	•	CLI options override config values
	•	Create a template with --init-config path.json (use --force to overwrite)

Example config.json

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

Usage

1) Recommended: use a config file

python3 fetch_and_parse_q10_wordml.py --init-config config.json --force
# Edit config.json (mtg_date, etc.)
python3 fetch_and_parse_q10_wordml.py

2) CLI-only (no config file)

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

For widths_template.docx, insert a single 1×4 table and set widths on the first row; keep cells otherwise empty. The script first reads tblGrid/gridCol, then falls back to each cell’s tcW.

DOCX layout spec
	•	Heading: category name (bold, Heading 1)
	•	Table: 4 columns (Number / Source / Title / AI/Question)
	•	Number: label (trim leading zeros where applicable), hyperlinked
	•	Header shading: E4EFDB
	•	Header row repeat: visible on each page
	•	Column widths: taken from template; if missing/invalid, a computed fallback is used

Troubleshooting
	•	LibreSSL warning: You may see an urllib3 warning about OpenSSL >= 1.1.1. It’s typically safe to ignore.
	•	Widths not applied: Ensure your template’s first table / first row has 4 columns with explicit widths and the file isn’t locked while running the script.
	•	Contribution list: contributions_numbers.txt is digits only; contributions_numbers.docx is a single line of digits as link text with proper hyperlinks.
