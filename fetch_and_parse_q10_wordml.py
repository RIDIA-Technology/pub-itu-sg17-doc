# SPDX-License-Identifier: Apache-2.0
# Copyright (c) 2025 RIDIA Technology
# Licensed under the Apache License, Version 2.0 (the "License");
# You may not use this file except in compliance with the License.
# You may obtain a copy of the License at
#     http://www.apache.org/licenses/LICENSE-2.0
# Unless required by applicable law or agreed to in writing, software
# distributed under the License is distributed on an "AS IS" BASIS,
# WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
# See the License for the specific language governing permissions and
# limitations under the License.

#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
fetch_and_parse_q10_wordml.py (Complete Edition)
- Downloads ITU-T SG17 doc list (WordML) for given meeting date (6 digits, e.g., 250408)
- Filters entries by target Question (e.g., Q10/17)
- Outputs JSON and DOCX (category tables), with fixed column widths
- Reads column widths from a separate widths template DOCX (first table, first row)
  * Supports widths in tblGrid/gridCol and/or cell tcW
- De-duplicates rows by URL/number (configurable)
- Exports contribution numbers:
    - digits-only CSV one-liner (.txt)
    - URL-linked, comma-separated one-liner (.docx)
- Config file support (JSON/JSON5/YAML), CLI overrides take precedence
- --init-config to generate a config template (with --force to overwrite)
- AUTO: If --config omitted, auto-reads ./config.json when present
- FutureWarning-safe for lxml element truthiness
"""

import argparse
import json
import os
import re
import sys
import warnings
from collections import OrderedDict

import requests
from bs4 import BeautifulSoup, XMLParsedAsHTMLWarning

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# =========================
# Config helpers
# =========================

def load_config(path):
    """Robust config loader: JSON → JSON5 → YAML → JSON(strip comments)."""
    if not path:
        return {}
    try:
        with open(path, "rb") as f:
            raw = f.read()
        # Strip UTF-8 BOM if present
        if raw.startswith(b"\xef\xbb\xbf"):
            raw = raw[3:]
        text = raw.decode("utf-8", errors="replace")
        text_strip = text.strip()

        # Try strict JSON first
        try:
            return json.loads(text_strip)
        except Exception:
            pass

        # Try JSON5 if available (allows comments/trailing commas)
        try:
            import json5  # pip install json5
            return json5.loads(text)
        except Exception:
            pass

        # Try YAML if available
        try:
            import yaml  # pip install pyyaml
            y = yaml.safe_load(text)
            if isinstance(y, dict):
                return y
        except Exception:
            pass

        # Strip JS-style comments and retry JSON
        try:
            cleaned = re.sub(r"//.*?$|/\*.*?\*/", "", text, flags=re.S | re.M)
            return json.loads(cleaned)
        except Exception:
            pass

        print("[WARN] Failed to parse config (JSON/JSON5/YAML).", file=sys.stderr)
        return {}
    except Exception as e:
        print(f"[WARN] Failed to read config: {e}", file=sys.stderr)
        return {}

def default_config():
    return {
        "mtg_date": "250408",
        "target_q": "Q10/17",
        "out_json": "q10_all.json",
        "out_docx": "q10_table.docx",
        "save_raw": "downloaded.doc",
        "dedupe_by": "auto",                # auto | url | number
        "title_share_max": 0.60,            # Title列の最大シェア（0..1）
        "min_col_width": 900,               # twips（1/20 pt）
        "title_bias": 1.25,                 # Title列に与える重み (>1 で広め)
        "template_widths_docx": "widths_template.docx",
        "contrib_numbers_out": "contributions_numbers.txt",
        "contrib_numbers_docx": "contributions_numbers.docx"
    }

def write_config_template(path, force=False):
    if os.path.exists(path) and not force:
        print(f"[ERROR] Config file already exists: {path}. Use --force to overwrite.", file=sys.stderr)
        sys.exit(2)
    cfg = default_config()
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    print(f"[OK] Wrote config template: {path}")

def merge_cli_over_config(cfg, args_ns):
    """CLI優先でマージ。CLIがNone/空ならconfigの値を採用。"""
    def pick(cli_val, cfg_val, default=None):
        return cli_val if (cli_val not in (None, "")) else (cfg_val if cfg_val is not None else default)

    merged = {}
    merged["mtg_date"]             = pick(args_ns.mtg_date,             cfg.get("mtg_date"))
    merged["target_q"]             = pick(args_ns.target_q,             cfg.get("target_q", "Q10/17"))
    merged["out_json"]             = pick(args_ns.out_json,             cfg.get("out_json", "q10_all.json"))
    merged["out_docx"]             = pick(args_ns.out_docx,             cfg.get("out_docx", "q10_table.docx"))
    merged["save_raw"]             = pick(args_ns.save_raw,             cfg.get("save_raw"))
    merged["dedupe_by"]            = pick(args_ns.dedupe_by,            cfg.get("dedupe_by", "auto"))
    merged["title_share_max"]      = pick(args_ns.title_share_max,      cfg.get("title_share_max", 0.60))
    merged["min_col_width"]        = pick(args_ns.min_col_width,        cfg.get("min_col_width", 900))
    merged["title_bias"]           = pick(args_ns.title_bias,           cfg.get("title_bias", 1.25))
    merged["template_widths_docx"] = pick(
        args_ns.widths_template_docx if args_ns.widths_template_docx is not None else args_ns.template_widths_docx,
        cfg.get("template_widths_docx")
    )
    merged["contrib_numbers_out"]  = pick(args_ns.contrib_numbers_out,  cfg.get("contrib_numbers_out"))
    merged["contrib_numbers_docx"] = pick(args_ns.contrib_numbers_docx, cfg.get("contrib_numbers_docx"))
    return merged

# =========================
# Download & parse (WordML)
# =========================

def build_list_url(mtg_date):
    return f"https://www.itu.int/md/doclstww.aspx?l=en&mtg=T25-SG17-{mtg_date}&opt=2"

def download_raw(url, save_path=None):
    r = requests.get(url, timeout=60)
    r.raise_for_status()
    content = r.content
    if save_path:
        with open(save_path, "wb") as f:
            f.write(content)
        print(f"[INFO] saved raw: {save_path}")
    return content

def parse_wordml_from_bytes(content):
    warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)
    return BeautifulSoup(content, "html.parser")

def extract_tables(soup):
    return soup.find_all("w:tbl")

def text_or_empty(tag):
    return re.sub(r"\s+", " ", tag.get_text(strip=True)) if tag else ""

def extract_category_title(p_tag):
    if not p_tag:
        return None
    txt = text_or_empty(p_tag)
    return txt or None

def normalize_category(cat):
    if not cat:
        return "Unknown"
    return cat.strip()

def find_prev_heading(tbl):
    prev = tbl.find_previous("w:p")
    hop = 0
    while prev and hop < 3:
        txt = extract_category_title(prev)
        if txt and any(k in txt for k in ["Contributions", "Collective Letters", "Reports", "Temporary Documents"]):
            return txt
        prev = prev.find_previous("w:p")
        hop += 1
    return None

def parse_table(tbl):
    rows = tbl.find_all("w:tr")
    if not rows:
        return []
    header_cells = rows[0].find_all("w:t")
    headers = [text_or_empty(t) for t in header_cells]

    def find_col(cands):
        for i, t in enumerate(headers):
            for c in cands:
                if c.lower() == t.lower():
                    return i
        return None

    web_idx    = find_col(["Web","Number"])
    source_idx = find_col(["Source"])
    title_idx  = find_col(["Title"])
    aiq_idx    = find_col(["AI/Question", "AI / Question", "AI-/Question"])

    out = []
    for r in rows[1:]:
        tcs = r.find_all("w:tc")
        if not tcs:
            continue

        def cell_text(td):
            return text_or_empty(td)

        def first_link(td):
            h = td.find("w:hlink")
            if h and h.has_attr("w:dest"):
                return (h["w:dest"] or "").strip()
            return None

        web_txt, web_url = None, None
        if web_idx is not None and web_idx < len(tcs):
            web_txt = cell_text(tcs[web_idx])
            web_url = first_link(tcs[web_idx])

        src_txt = cell_text(tcs[source_idx]) if source_idx is not None and source_idx < len(tcs) else ""
        ttl_txt = cell_text(tcs[title_idx])  if title_idx  is not None and title_idx  < len(tcs) else ""
        aiq_txt = cell_text(tcs[aiq_idx])    if aiq_idx    is not None and aiq_idx    < len(tcs) else ""

        out.append({
            "number_label": web_txt or "",
            "number_url": (web_url or "").replace("\r","").replace("\n","").strip(),
            "source": src_txt,
            "title": ttl_txt,
            "ai_question": aiq_txt
        })
    return out

def contains_target_q(aiq_field, target_q):
    if not target_q:
        return True
    tokens = [t.strip() for t in re.split(r"[,\s]+", aiq_field or "") if t.strip()]
    return any(t == target_q for t in tokens)

def key_from_url(url):
    if not url:
        return ""
    m = re.search(r"[?&]parent=([^&]+)", url)
    return m.group(1) if m else url.strip()

def normalize_number_label(label):
    if not label:
        return ""
    s = re.sub(r"\s+", " ", label.strip())
    s = s.strip("[] ").upper()
    s = re.sub(r"\s+", " ", s)
    return s

def merge_aiq(values, target_q):
    seen = OrderedDict()
    for v in values:
        for t in [x.strip() for x in re.split(r",", v or "")]:
            if t:
                seen.setdefault(t, None)
    keys = list(seen.keys())
    if target_q in keys:
        keys.remove(target_q)
        keys.insert(0, target_q)
    return ", ".join(keys)

def dedupe_items(items, mode="auto", target_q="Q10/17"):
    by_key = {}
    order = []
    for it in items:
        if mode == "url":
            key = key_from_url(it.get("number_url"))
        elif mode == "number":
            key = normalize_number_label(it.get("number_label"))
        else:
            key = key_from_url(it.get("number_url")) or normalize_number_label(it.get("number_label"))
        if not key:
            key = f"_row_{len(order)}_{hash(json.dumps(it, sort_keys=True))}"

        if key not in by_key:
            by_key[key] = dict(it)
            by_key[key]["_aiq_list"] = [it.get("ai_question","")]
            order.append(key)
        else:
            by_key[key]["_aiq_list"].append(it.get("ai_question",""))
            if not by_key[key].get("title") and it.get("title"):
                by_key[key]["title"] = it["title"]
            if not by_key[key].get("source") and it.get("source"):
                by_key[key]["source"] = it["source"]
            if not by_key[key].get("number_url") and it.get("number_url"):
                by_key[key]["number_url"] = it["number_url"]
            if not by_key[key].get("number_label") and it.get("number_label"):
                by_key[key]["number_label"] = it["number_label"]

    deduped = []
    for k in order:
        row = by_key[k]
        row["ai_question"] = merge_aiq(row.pop("_aiq_list", []), target_q)
        deduped.append(row)
    return deduped

# =========================
# Widths template reader
# =========================

def read_col_widths_from_docx(path):
    doc = Document(path)
    if not doc.tables:
        raise ValueError("No table found in widths template DOCX.")
    tbl = doc.tables[0]

    # Prefer tblGrid/gridCol widths
    grid = tbl._tbl.tblGrid
    if grid is not None and getattr(grid, "gridCol_lst", None):
        widths = []
        for gc in grid.gridCol_lst:
            w = gc.get(qn('w:w'))
            if w:
                widths.append(int(w))
        if len(widths) == 4:
            return widths

    # Fallback: first row cell tcW
    widths = []
    for cell in tbl.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        tcW = tcPr.find(qn('w:tcW'))
        if tcW is not None and tcW.get(qn('w:w')):
            try:
                widths.append(int(tcW.get(qn('w:w'))))
            except Exception:
                widths.append(None)
        else:
            widths.append(None)

    if len(widths) != 4:
        raise ValueError("The widths template table must have 4 columns.")

    if any(w is None for w in widths):
        raise ValueError("Some columns in the widths template lack width values (tblGrid/tcW).")

    return widths

# =========================
# DOCX output helpers
# =========================

def _disable_autofit(tbl):
    """FutureWarning-safe: do not truth-test lxml elements directly."""
    tblPr = tbl._tbl.tblPr
    if tblPr is None:
        tblPr = tbl._tbl.get_or_add_tblPr()
    tblLayout = tblPr.find(qn('w:tblLayout'))
    if tblLayout is None:
        tblLayout = OxmlElement('w:tblLayout')
        tblPr.append(tblLayout)
    tblLayout.set(qn('w:type'), 'fixed')

def _set_table_total_width(tbl, total_twips):
    tblPr = tbl._tbl.tblPr
    if tblPr is None:
        tblPr = tbl._tbl.get_or_add_tblPr()
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:w'), str(int(total_twips)))
    tblW.set(qn('w:type'), 'dxa')

def set_col_widths(table, widths_twips):
    _disable_autofit(table)
    # Set each cell width
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn('w:tcW'))
            if tcW is None:
                tcW = OxmlElement('w:tcW')
                tcPr.append(tcW)
            tcW.set(qn('w:w'), str(int(widths_twips[i])))
            tcW.set(qn('w:type'), 'dxa')
    # Fix total table width
    _set_table_total_width(table, sum(widths_twips))

def add_heading(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    try:
        p.style = doc.styles["Heading 1"]
    except Exception:
        pass

def add_hyperlink(paragraph, url, text):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True
    )
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    color = OxmlElement('w:color'); color.set(qn('w:val'), "0000FF"); rPr.append(color)
    u = OxmlElement('w:u'); u.set(qn('w:val'), 'single'); rPr.append(u)
    run.append(rPr)
    t = OxmlElement('w:t'); t.text = text; run.append(t)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)

def add_table(doc, items, col_widths_twips):
    table = doc.add_table(rows=1, cols=4)
    set_col_widths(table, col_widths_twips)

    hdr = table.rows[0].cells
    hdr[0].text = "Number"
    hdr[1].text = "Source"
    hdr[2].text = "Title"
    hdr[3].text = "AI/Question"
    # Header fill color
    for cell in hdr:
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'E4EFDB')
        cell._tc.get_or_add_tcPr().append(shd)
    # Repeat header row across page breaks
    trPr = table._tbl.tr_lst[0].trPr
    if trPr is None:
        trPr = table._tbl.tr_lst[0].get_or_add_trPr()
    tblHeader = trPr.find(qn('w:tblHeader'))
    if tblHeader is None:
        tblHeader = OxmlElement('w:tblHeader')
        trPr.append(tblHeader)
    tblHeader.set(qn('w:val'), "true")

    def drop_zeros(s):
        # e.g., "TD 0007/1" → "TD 7/1", "C 0197" → "C 197"
        m = re.match(r"([A-Z]+)\s+0*([0-9]+)(.*)$", s)
        return f"{m.group(1)} {m.group(2)}{m.group(3)}" if m else s

    for it in items:
        row = table.add_row().cells
        num_label = (it.get("number_label","").strip() or "").replace("[","").replace("]","").strip()
        num_url   = it.get("number_url","").strip()
        disp = drop_zeros(num_label) if num_label else ""
        p = row[0].paragraphs[0]
        if num_url and disp:
            add_hyperlink(p, num_url, disp)
        else:
            p.add_run(disp)
        row[1].text = it.get("source","")
        row[2].text = it.get("title","")
        row[3].text = it.get("ai_question","")
    return table

# =========================
# Contribution numbers (digits only + URL-linked DOCX)
# =========================

def extract_contribution_numbers(items):
    """Return 'digits-only' CSV string for Contributions."""
    nums = set()
    for it in items:
        if "contribution" not in (it.get("category") or "").lower():
            continue
        label = (it.get("number_label") or "").upper()
        label = label.replace("["," ").replace("]"," ")
        m = re.search(r"\bC\s*[-]?\s*0*([0-9]+)\b", label)
        if not m:
            url = it.get("number_url") or ""
            m = re.search(r"[?&]parent=[^&]*-C-0*([0-9]+)\b", url, flags=re.I)
        if m:
            nums.add(int(m.group(1)))
    if not nums:
        return ""
    return ", ".join(str(n) for n in sorted(nums))

def write_contrib_numbers_docx(items, path):
    """Write one-line, comma-separated 'digits-only' numbers with hyperlinks."""
    doc = Document()
    p = doc.add_paragraph()

    numbers = []
    for it in items:
        if "contribution" not in (it.get("category") or "").lower():
            continue
        label = (it.get("number_label") or "")
        # Display text = digits only
        m = re.search(r"\bC\s*[-]?\s*0*([0-9]+)\b", label.upper())
        if not m:
            # fallback: extract from URL
            m = re.search(r"[?&]parent=[^&]*-C-0*([0-9]+)\b", (it.get("number_url") or ""), flags=re.I)
        if not m:
            continue
        num = m.group(1)
        numbers.append((num, it.get("number_url") or ""))

    numbers.sort(key=lambda x: int(x[0]))

    for idx, (num, url) in enumerate(numbers):
        if url:
            part = p.part
            r_id = part.relate_to(
                url,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                is_external=True
            )
            hyperlink = OxmlElement('w:hyperlink')
            hyperlink.set(qn('r:id'), r_id)

            run = OxmlElement('w:r')
            rPr = OxmlElement('w:rPr')
            color = OxmlElement('w:color'); color.set(qn('w:val'), "0000FF"); rPr.append(color)
            u = OxmlElement('w:u'); u.set(qn('w:val'), 'single'); rPr.append(u)
            run.append(rPr)
            t = OxmlElement('w:t'); t.text = num; run.append(t)
            hyperlink.append(run)
            p._p.append(hyperlink)
        else:
            p.add_run(num)

        if idx != len(numbers) - 1:
            p.add_run(", ")

    doc.save(path)

# =========================
# Main
# =========================

def main():
    ap = argparse.ArgumentParser(
        description="Fetch & parse ITU-T SG17 WordML → Qxx/yy JSON & DOCX (width template, dedupe, contrib numbers, init-config, auto config)"
    )
    # config generation / usage
    ap.add_argument("--init-config", help="Generate a config template to the given path and exit")
    ap.add_argument("--force", action="store_true", help="Overwrite when used with --init-config")
    ap.add_argument("--config", help="Config file path (YAML/JSON/JSON5)")
    # main params
    ap.add_argument("--mtg-date", help="6-digit meeting date, e.g., 250408")
    ap.add_argument("--target-q", help="Target Question, e.g., Q10/17", default=None)
    ap.add_argument("--out-json", help="Output JSON file")
    ap.add_argument("--out-docx", help="Output DOCX file")
    ap.add_argument("--save-raw", help="Save downloaded raw (optional)")
    ap.add_argument("--dedupe-by", choices=["auto","url","number"], help="Deduplication key")
    # widths template (separate file)
    ap.add_argument("--widths-template-docx", help="DOCX whose first table/first row widths are used")
    ap.add_argument("--template-widths-docx", help="Alias of --widths-template-docx")
    # fallback width tuning (used only when no template or it fails)
    ap.add_argument("--title-share-max", type=float, help="Max share of Title column (0..1)")
    ap.add_argument("--min-col-width", type=int, help="Min width of any column (twips)")
    ap.add_argument("--title-bias", type=float, help="Bias to give Title column (>1 wider)")
    # contrib numbers output
    ap.add_argument("--contrib-numbers-out", help="Output a CSV one-liner of contribution numbers (digits only)")
    ap.add_argument("--contrib-numbers-docx", help="Output a DOCX with one-line, URL-linked contribution numbers")

    args = ap.parse_args()

    # --init-config shortcut
    if args.init_config:
        write_config_template(args.init_config, force=args.force)
        return

    # AUTO: if --config omitted, read ./config.json when present
    cfg_path = args.config
    if not cfg_path and os.path.exists("config.json"):
        print("[INFO] Using default config.json in current directory")
        cfg_path = "config.json"

    cfg = load_config(cfg_path) if cfg_path else {}
    if cfg_path:
        print(f"[INFO] Loaded config from: {cfg_path}")
        print(f"[INFO] Config keys: {list(cfg.keys())}")

    # Merge with CLI (CLI > config)
    opt = merge_cli_over_config(cfg, args)

    # Validate mtg_date
    if not opt.get("mtg_date"):
        msg = "[ERROR] Please specify --mtg-date or set mtg_date in config."
        if cfg_path:
            msg += f" (checked: {cfg_path})"
        print(msg, file=sys.stderr)
        sys.exit(1)

    list_url = build_list_url(opt["mtg_date"])
    try:
        content = download_raw(list_url, save_path=opt.get("save_raw"))
    except Exception as e:
        print(f"[ERROR] Download failed: {e}", file=sys.stderr)
        sys.exit(1)

    soup = parse_wordml_from_bytes(content)
    tables = extract_tables(soup)

    items_all = []
    for tbl in tables:
        cat = normalize_category(find_prev_heading(tbl))
        rows = parse_table(tbl)
        for r in rows:
            r["category"] = cat
            items_all.append(r)

    target_q = opt["target_q"] or "Q10/17"
    filtered = [it for it in items_all if contains_target_q(it.get("ai_question",""), target_q)]
    print(f"[INFO] Parsed rows: {len(items_all)} / Target Q({target_q}) hits: {len(filtered)}")

    deduped = dedupe_items(filtered, mode=opt["dedupe_by"], target_q=target_q)
    print(f"[INFO] After dedupe: {len(deduped)}")

    # JSON output
    out_json = opt["out_json"]
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(deduped, f, ensure_ascii=False, indent=2)
    print(f"[OK] JSON: {out_json} (items={len(deduped)})")

    # Column widths: template or computed fallback
    template_widths = None
    if opt.get("template_widths_docx"):
        try:
            template_widths = read_col_widths_from_docx(opt["template_widths_docx"])
            print(f"[INFO] Using widths template: {template_widths}")
        except Exception as e:
            print(f"[WARN] Failed to read widths template: {e}. Will compute fallback widths.")
            template_widths = None

    if template_widths is None:
        # Compute fallback widths for A4 (~8.27in width), ~1in margins both sides
        page_width_twips = int(8.27 * 1440)
        left_margin_twips = int(1.0 * 1440)
        right_margin_twips = int(1.0 * 1440)

        def compute_widths_twips(page_w, left_m, right_m, min_col_width=900, title_share_max=0.60, title_bias=1.25):
            usable = page_w - left_m - right_m
            base = [1.0, 1.4, 3.0 * title_bias, 1.2]
            s = sum(base)
            raw = [x / s for x in base]
            if raw[2] > title_share_max:
                cut = raw[2] - title_share_max
                raw[2] = title_share_max
                for i in [0, 1, 3]:
                    raw[i] += cut / 3.0
            widths = [max(min_col_width, int(usable * r)) for r in raw]
            diff = usable - sum(widths)
            widths[2] += diff
            return widths

        template_widths = compute_widths_twips(
            page_width_twips, left_margin_twips, right_margin_twips,
            min_col_width=opt["min_col_width"],
            title_share_max=opt["title_share_max"],
            title_bias=opt["title_bias"]
        )
        print(f"[INFO] Using computed fallback widths: {template_widths}")

    # Build DOCX grouped by category
    doc = Document()
    prefer_order = [
        "Contributions", "Collective Letters", "Reports",
        "Temporary Documents (GEN)", "Temporary Documents (PLEN)",
        "Temporary Documents (WP1)", "Temporary Documents (WP2)",
        "Temporary Documents (WP3)", "Temporary Documents (WP4)"
    ]
    groups = {}
    for it in deduped:
        cat = it.get("category") or "Unknown"
        groups.setdefault(cat, []).append(it)

    for cat in prefer_order + [k for k in groups.keys() if k not in prefer_order]:
        if cat not in groups:
            continue
        add_heading(doc, cat)
        add_table(doc, groups[cat], template_widths)

    out_docx = opt["out_docx"]
    doc.save(out_docx)
    print(f"[OK] DOCX: {out_docx}")

    # Contribution numbers one-liners
    if opt.get("contrib_numbers_out"):
        line = extract_contribution_numbers(deduped)
        with open(opt["contrib_numbers_out"], "w", encoding="utf-8") as f:
            f.write(line + ("\n" if not line.endswith("\n") else ""))
        print(f"[OK] Contribution numbers (digits only): {opt['contrib_numbers_out']}")

    if opt.get("contrib_numbers_docx"):
        write_contrib_numbers_docx(deduped, opt["contrib_numbers_docx"])
        print(f"[OK] Contribution numbers DOCX: {opt['contrib_numbers_docx']}")

if __name__ == "__main__":
    main()

