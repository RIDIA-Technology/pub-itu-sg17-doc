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
generate_agenda_from_web-sav8.py

- ITU-T SG17 公式ページ (doclstww WordML) を fetch_and_parse_q10_wordml.py でフェッチ＆抽出
- Q10/17 関連 (target_q) を JSON に出力
- Word テンプレート (agenda_template.docx 等) の各種 {{PLACEHOLDER}} を置換
  * {{CONTRIBUTION_LIST_NoOnlyForm}}, {{GEN_LIST_NoOnlyForm}},
    {{PLAN_LIST_NoOnlyForm}}, {{WP1_LIST_NoOnlyForm}} : 数字だけのハイパーリンク1行
  * {{DOC_TABLE_CONTRIB}}, {{DOC_TABLE_TD_GEN}}, {{DOC_TABLE_TD_PLEN}}, {{DOC_TABLE_TD_WP1}} : 4列表(Number, Title, Source, AI/Question)
  * {{MEETING_1ST}}, {{MEETING_LASTDAY}} : YYYYMMDD → YYYY-MM-DD 書式で置換
  * {{MEETING_SESSION_PLAN}} : 平日ごとに1行を出し、その下に - S1:, - S2:, - S3:, - S4: を出力

- 全ての挿入テキストのフォントを Times New Roman に
- ハイパーリンクは青色＆下線

依存: python-docx
"""

import argparse
import json
import os
import re
import subprocess
import sys
from datetime import datetime, timedelta
from html import unescape
from typing import List, Dict, Any, Optional, Tuple

from docx import Document
from docx.oxml import OxmlElement, ns
from docx.oxml.ns import nsmap
from docx.oxml.shared import qn
from docx.shared import Pt, Inches
from docx.text.run import Run

# -------------------------------
# ユーティリティ：フォント & ハイパーリンク
# -------------------------------

TIMES_FONT = "Times New Roman"

def set_run_font(r: Run, underline: bool=False, blue: bool=False):
    """
    Run に Times New Roman を適用。必要な <w:rPr>/<w:rFonts>/<w:color>/<w:u> を安全に生成・設定。
    """
    # python-docx のランタイム属性
    r.font.name = TIMES_FONT
    r.font.size = Pt(11)
    r.font.underline = underline

    # oxml 側：<w:rPr> を確保
    rPr = r._element.get_or_add_rPr()

    # <w:rFonts> を確保して ascii/hAnsi を Times New Roman に
    rFonts = rPr.rFonts
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), TIMES_FONT)
    rFonts.set(qn("w:hAnsi"), TIMES_FONT)

    # 青＋下線の指定（ハイパーリンク風）を追加（必要時）
    if blue:
        # <w:color w:val="0000FF"/>
        color = rPr.color
        if color is None:
            color = OxmlElement("w:color")
            rPr.append(color)
        color.set(qn("w:val"), "0000FF")

        # 下線は python-docx 側でも設定するが、oxml 側にも明示しておくと確実
        u = rPr.u
        if u is None:
            u = OxmlElement("w:u")
            rPr.append(u)
        u.set(qn("w:val"), "single")
        
def _color_element(hex_rgb: str):
    el = OxmlElement("w:color")
    el.set(qn("w:val"), hex_rgb)
    return el

def add_hyperlink(paragraph, text: str, url: str):
    """
    paragraphにハイパーリンクrunを追加 (青＋下線＋Times New Roman)
    """
    # relationship
    part = paragraph.part
    r_id = part.relate_to(
        url,
        reltype="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )

    # <w:hyperlink r:id="rIdX"><w:r><w:rPr><w:rStyle .../></w:rPr><w:t>text</w:t></w:r></w:hyperlink>
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")

    # Underline
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    # Color blue
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0000FF")
    rPr.append(color)
    # Font (Times New Roman)
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), TIMES_FONT)
    rFonts.set(qn("w:hAnsi"), TIMES_FONT)
    rPr.append(rFonts)

    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    # ハイパーリンク要素の後に空 run を追加してフォントを固定（任意）
    tail_run = paragraph.add_run("")
    set_run_font(tail_run)

def para_clear_and_set_text(paragraph, text: str):
    # 段落をクリアしプレーンテキストをTimes New Roman で挿入
    paragraph.clear()
    if text:
        r = paragraph.add_run(text)
        set_run_font(r)

# -------------------------------
# JSON ローディング / 整形
# -------------------------------

def load_items(json_path: str) -> List[Dict[str, Any]]:
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    # 旧版/新版両対応：list or {"items":[...]}
    if isinstance(data, dict) and "items" in data:
        return data["items"]
    if isinstance(data, list):
        return data
    return []

def group_items(items: List[Dict[str, Any]]) -> Dict[str, List[Dict[str, Any]]]:
    """
    カテゴリを4種にまとめる:
      C (Contributions)
      TD-GEN (Temporary Documents (GEN))
      TD-PLEN (Temporary Documents (PLEN))
      TD-WP1 (Temporary Documents (WP1))
    """
    buckets = {"C": [], "TD-GEN": [], "TD-PLEN": [], "TD-WP1": []}
    for it in items:
        cat = it.get("category", "")
        if "Contributions" in cat:
            buckets["C"].append(it)
        elif "Temporary Documents (GEN)" in cat:
            buckets["TD-GEN"].append(it)
        elif "Temporary Documents (PLEN)" in cat:
            buckets["TD-PLEN"].append(it)
        elif "Temporary Documents (WP1)" in cat:
            buckets["TD-WP1"].append(it)
    return buckets

def number_and_url_from_item(it: Dict[str, Any]) -> Tuple[Optional[str], Optional[str]]:
    """
    fetch_and_parse_q10_wordml.py のJSONの number_label, number_url を標準化
    number_label例: "[ C 13 ]" / "[ TD 0064 / WP1 ]" など多様。数字抽出のみ行う。
    number_url 例: "http://...&amp;parent=T25-...\">"
    """
    lab = it.get("number_label") or ""
    url = it.get("number_url") or ""
    if url:
        url = unescape(url)
        # もし末尾に '">', '" >' のようなガラが残っていれば除去
        url = url.strip().rstrip('">').rstrip('"').rstrip(">")

    # 数字だけ
    m = re.search(r"(\d+)", lab)
    digits = m.group(1) if m else None
    return digits, (url if url else None)

def make_display_number(category_key: str, digits: str) -> str:
    """
    表の Number 列表示ルール:
      - Contributions: "C n"
      - TD-GEN: "TD n/Gen"
      - TD-PLEN: "TD n/PLEN"
      - TD-WP1: "TD n/1"
    """
    if category_key == "C":
        return f"C {digits}"
    elif category_key == "TD-GEN":
        return f"TD {digits}/Gen"
    elif category_key == "TD-PLEN":
        return f"TD {digits}/PLEN"
    elif category_key == "TD-WP1":
        return f"TD {digits}/1"
    return digits

# -------------------------------
# Word テーブル 幅適用
# -------------------------------

def read_widths_from_template(docx_path: str) -> Optional[List[int]]:
    """
    幅テンプレートDOCXの先頭表の列幅を抽出 (twips想定)。
    取得できなければ None
    """
    try:
        tdoc = Document(docx_path)
        if not tdoc.tables:
            return None
        tbl = tdoc.tables[0]
        # gridCol から読むのが堅い
        grid = getattr(tbl._tbl, "tblGrid", None)
        if grid is None:
            # セル幅から概算
            cols = len(tbl.rows[0].cells)
            # fall back: 均等
            return None
        col_widths = []
        for gc in grid.gridCol_lst:
            w = gc.get(qn("w:w"))
            col_widths.append(int(w) if w is not None else 2000)
        return col_widths if col_widths else None
    except Exception:
        return None

def ensure_tblW(tbl):
    """tblPr/tblW が無ければ作る"""
    tblPr = tbl.tblPr or tbl.get_or_add_tblPr()
    tblW = getattr(tblPr, "tblW", None)
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    return tblW

def disable_autofit(table):
    """固定レイアウト (autofit off)"""
    tbl = table._tbl
    tblPr = tbl.tblPr or tbl.get_or_add_tblPr()
    layout = getattr(tblPr, "tblLayout", None)
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")

def apply_col_widths(table, col_widths_twips: List[int]):
    disable_autofit(table)
    # gridCol をセット
    tbl = table._tbl
    grid = getattr(tbl, "tblGrid", None)
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        tbl.append(grid)
    # 既存gridColクリア
    for c in list(grid):
        grid.remove(c)
    for w in col_widths_twips:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w)))
        grid.append(gc)
    # tblW 調整
    total = sum(col_widths_twips)
    tblW = ensure_tblW(tbl)
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(total)))
    # 各セル w:tcW を設定
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            tc = cell._tc
            tcPr = tc.tcPr or tc.get_or_add_tcPr()
            tcW = getattr(tcPr, "tcW", None)
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:type"), "dxa")
            tcW.set(qn("w:w"), str(int(col_widths_twips[idx])))

# -------------------------------
# プレースホルダ処理
# -------------------------------

def replace_simple_placeholder_in_paragraphs(doc: Document, placeholder: str, value: str):
    """
    paragraph内の placeholder を文字列に置換（Times New Roman）。
    段落内に他テキストがあっても対応： 段落を再構築。
    """
    for p in doc.paragraphs:
        if placeholder in p.text:
            before, after = p.text.split(placeholder, 1)
            p.clear()
            if before:
                r = p.add_run(before); set_run_font(r)
            if value:
                r = p.add_run(value); set_run_font(r)
            if after:
                r = p.add_run(after); set_run_font(r)

def replace_placeholder_with_hyperlink_line(doc: Document, placeholder: str, pairs: List[Tuple[str, str]]) -> bool:
    """
    1行のハイパーリンク列挙（カンマ区切り）を placeholder と置き換える。
    pairs: [(表示テキスト, URL), ...]
    return: 置換できたか
    """
    done = False
    for p in doc.paragraphs:
        if placeholder in p.text:
            before, after = p.text.split(placeholder, 1)
            p.clear()
            if before:
                r = p.add_run(before); set_run_font(r)
            # 挿入部
            for i, (label, url) in enumerate(pairs):
                if i > 0:
                    comma = p.add_run(", ")
                    set_run_font(comma)
                if url:
                    add_hyperlink(p, label, url)
                else:
                    r = p.add_run(label)
                    set_run_font(r, underline=True, blue=True)
            if after:
                r = p.add_run(after); set_run_font(r)
            done = True
    return done

def replace_placeholder_with_multiline_block(doc: Document, placeholder: str, lines: List[str]):
    """
    placeholder を含む paragraph を:
      - その paragraph 内の placeholder を削除（前後は残す）
      - 直後に lines を新規段落として挿入（Times New Roman）
    """
    new_paras = []
    for idx, p in enumerate(list(doc.paragraphs)):
        if placeholder in p.text:
            before, after = p.text.split(placeholder, 1)
            p.clear()
            if before or after:
                r = p.add_run((before or "") + (after or ""))
                set_run_font(r)
            # 直後に行を追加
            insert_idx = p._p.getparent().index(p._p) + 1
            for ln in lines:
                np = p._p.addnext(OxmlElement("w:p"))
                # ここで python-docx の Paragraph としてアクセス
                new_paras.append(np)
                # 後で style適用
            # new paragraphs へテキスト反映
            # 追加された順に Paragraph オブジェクトへ
            cur = p._element
            # 追加の便利版：doc.paragraphs から再参照だとコスト高なので、下で全走査
    # 2段階目：テキスト埋めとフォント
    # paragraphs の順序が変わる可能性があるため、再度全段落を見て空段落を検出
    inserted = 0
    for p in doc.paragraphs:
        if p.text == "":
            # 空段落に順に lines を流し込む（挿入直後の空段落が該当）
            if inserted < len(lines):
                r = p.add_run(lines[inserted])
                set_run_font(r)
                inserted += 1
            # 全部入れたら終了
            if inserted >= len(lines):
                break

# -------------------------------
# 表の挿入（カテゴリ別）
# -------------------------------

def _insert_table_after_paragraph(doc: Document, p, rows: int, cols: int):
    """
    段落 p の直後に表を差し込む（実際は doc に一旦 add_table した後、
    その XML を p の直後に移動する）。
    """
    tbl = doc.add_table(rows=rows, cols=cols)
    # 末尾に作られたテーブルXMLを段落直後へ移動
    tbl_el = tbl._tbl
    body = tbl_el.getparent()
    body.remove(tbl_el)
    p._p.addnext(tbl_el)
    # python-docx の Table オブジェクトを再構築して返す
    from docx.table import _Cell, Table
    return Table(tbl_el, doc)


# def insert_category_table(doc: Document, placeholder: str, category_key: str, items: List[Dict[str, Any]],
#                           widths_template: Optional[str] = None):
#     """
#     placeholder 段落を新規テーブルに置換。
#     columns = 4: Number / Title / Source / AI/Question
#     Number はハイパーリンク。表ヘッダは Times New Roman。
#     """
#     target_p = None
#     for p in doc.paragraphs:
#         if placeholder in p.text:
#             target_p = p
#             break
#     if target_p is None:
#         return

#     # 新規テーブル（置換パターン：placeholderを消して、その直後に表を追加 → 事実上置換）
#     before, after = target_p.text.split(placeholder, 1)
#     target_p.clear()
#     if before or after:
#         r = target_p.add_run((before or "") + (after or ""))
#         set_run_font(r)

#     # 実テーブルを段落の直後に追加
#     table = doc.add_table(rows=1, cols=4)
#     # 表スタイル固定化のためautofit off & 幅設定
#     col_w = None
#     if widths_template and os.path.exists(widths_template):
#         col_w = read_widths_from_template(widths_template)
#     if col_w:
#         apply_col_widths(table, col_w)
#     else:
#         disable_autofit(table)

#     # ヘッダ
#     hdr = table.rows[0].cells
#     headers = ["Number", "Title", "Source", "AI/Question"]
#     for i, h in enumerate(headers):
#         para_clear_and_set_text(hdr[i].paragraphs[0], h)

#     # 本体
#     # rows をNumberの数字昇順で
#     rows_normed = []
#     for it in items:
#         digits, url = number_and_url_from_item(it)
#         if not digits:
#             continue
#         rows_normed.append( (int(digits), it, url) )
#     rows_normed.sort(key=lambda x: x[0])

#     for num, it, url in rows_normed:
#         r = table.add_row()
#         c = r.cells
#         # Number
#         disp = make_display_number(category_key, str(num))
#         p0 = c[0].paragraphs[0]
#         para_clear_and_set_text(p0, "")
#         if url:
#             add_hyperlink(p0, disp, url)
#         else:
#             run = p0.add_run(disp); set_run_font(run, underline=True, blue=True)
#         # Title
#         title = it.get("title") or ""
#         para_clear_and_set_text(c[1].paragraphs[0], title)
#         # Source
#         src = it.get("source") or ""
#         para_clear_and_set_text(c[2].paragraphs[0], src)
#         # AI/Question
#         aiq = it.get("ai_question") or ""
#         para_clear_and_set_text(c[3].paragraphs[0], aiq)
def insert_category_table(doc: Document, placeholder: str, category_key: str, items: List[Dict[str, Any]],
                          widths_template: Optional[str] = None):
    """
    文書中のすべての placeholder を対象に、
    その位置で段落テキスト中の placeholder を消し、
    段落の直後に 4 列の表（Number, Title, Source, AI/Question）を差し込む。
    Number はカテゴリに応じてリンク化（C n / TD n/Gen / TD n/PLEN / TD n/1）。
    """
    # プレースホルダーを含む段落を全件拾う（doc.paragraphs はテーブル内段落も含みます）
    target_paras = [p for p in doc.paragraphs if placeholder in p.text]
    if not target_paras:
        return

    # 表に入れる行を準備（数字昇順）
    rows_normed: List[Tuple[int, Dict[str, Any], Optional[str]]] = []
    for it in items:
        digits, url = number_and_url_from_item(it)
        if not digits:
            continue
        rows_normed.append((int(digits), it, url))
    rows_normed.sort(key=lambda x: x[0])

    # 列幅テンプレを読込（あれば適用）
    col_w = None
    if widths_template and os.path.exists(widths_template):
        col_w = read_widths_from_template(widths_template)

    headers = ["Number", "Title", "Source", "AI/Question"]

    for p in target_paras:
        # 段落テキストから placeholder を除去し、前後のテキストは残す
        before, after = p.text.split(placeholder, 1)
        p.clear()
        if before:
            r = p.add_run(before); set_run_font(r)
        if after:
            r = p.add_run(after); set_run_font(r)

        # 段落直後に表を挿入
        table = _insert_table_after_paragraph(doc, p, rows=1, cols=4)

        # 固定レイアウト＆幅
        if col_w:
            apply_col_widths(table, col_w)
        else:
            disable_autofit(table)

        # ヘッダ
        hdr = table.rows[0].cells
        for i, h in enumerate(headers):
            para_clear_and_set_text(hdr[i].paragraphs[0], h)

        # 本体
        for num, it, url in rows_normed:
            r = table.add_row()
            c = r.cells
            # Number
            disp = make_display_number(category_key, str(num))
            p0 = c[0].paragraphs[0]
            para_clear_and_set_text(p0, "")
            if url:
                add_hyperlink(p0, disp, url)
            else:
                run = p0.add_run(disp); set_run_font(run, underline=True, blue=True)
            # Title
            title = it.get("title") or ""
            para_clear_and_set_text(c[1].paragraphs[0], title)
            # Source
            src = it.get("source") or ""
            para_clear_and_set_text(c[2].paragraphs[0], src)
            # AI/Question
            aiq = it.get("ai_question") or ""
            para_clear_and_set_text(c[3].paragraphs[0], aiq)
            
# -------------------------------
# 数字のみの1行ハイパーリンク列 (カテゴリ別)
# -------------------------------

def insert_one_line_numbers(doc: Document, placeholder: str, items: List[Dict[str, Any]]):
    pairs: List[Tuple[str, str]] = []
    for it in items:
        digits, url = number_and_url_from_item(it)
        if not digits:
            continue
        pairs.append( (digits, url or "") )
    # digits昇順
    pairs.sort(key=lambda x: int(x[0]))
    replace_placeholder_with_hyperlink_line(doc, placeholder, pairs)

# -------------------------------
# 会期日付関連
# -------------------------------

def parse_yyyymmdd(s: str) -> datetime:
    return datetime.strptime(s, "%Y%m%d")

def fmt_yyyy_mm_dd(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%d")

def business_days_between(d1: datetime, d2: datetime) -> List[datetime]:
    days = []
    cur = d1
    while cur <= d2:
        if cur.weekday() < 5:  # 0-4: Mon-Fri
            days.append(cur)
        cur += timedelta(days=1)
    return days

def insert_meeting_dates(doc: Document, cfg: Dict[str, Any], args):
    # 1st/last を決定 (引数優先 → config → 無ければスキップ)
    m1 = args.meeting_1st or (cfg.get("MEETING_1ST") if isinstance(cfg, dict) else None)
    mL = args.meeting_lastday or (cfg.get("MEETING_LASTDAY") if isinstance(cfg, dict) else None)

    if m1:
        try:
            d1 = parse_yyyymmdd(m1)
            replace_simple_placeholder_in_paragraphs(doc, "{{MEETING_1ST}}", fmt_yyyy_mm_dd(d1))
        except Exception:
            pass
    if mL:
        try:
            d2 = parse_yyyymmdd(mL)
            replace_simple_placeholder_in_paragraphs(doc, "{{MEETING_LASTDAY}}", fmt_yyyy_mm_dd(d2))
        except Exception:
            pass

    # SESSION PLAN
    if m1 and mL:
        try:
            d1 = parse_yyyymmdd(m1); d2 = parse_yyyymmdd(mL)
            days = business_days_between(d1, d2)
            lines = []
            for dt in days:
                lines.append(fmt_yyyy_mm_dd(dt))
                lines.append("- S1:")
                lines.append("- S2:")
                lines.append("- S3:")
                lines.append("- S4:")
            # placeholder の段落の直後に複数行を挿入
            replace_placeholder_with_multiline_block(doc, "{{MEETING_SESSION_PLAN}}", lines)
        except Exception:
            pass

# -------------------------------
# fetch 実行
# -------------------------------

def run_fetcher(fetcher: str, mtg_date: str, target_q: str, out_json: str, out_docx_path: Optional[str]=None):
    cmd = [sys.executable if fetcher.endswith(".py") else fetcher]
    if fetcher.endswith(".py"):
        cmd.append(fetcher)
    # 必須引数
    cmd += ["--mtg-date", mtg_date, "--target-q", target_q, "--out-json", out_json]
    if out_docx_path:
        cmd += ["--out-docx", out_docx_path]
    print(f"[INFO] Running fetcher: {' '.join(cmd)}")
    subprocess.run(cmd, check=True)

# -------------------------------
# メイン
# -------------------------------

def main():
    ap = argparse.ArgumentParser(description="Generate Agenda from web (sav8)")
    ap.add_argument("--mtg-date", required=True, help="Meeting date code (e.g., 250408)")
    ap.add_argument("--target-q", required=True, help="Target Q (e.g., Q10/17)")
    ap.add_argument("--template", required=True, help="Template DOCX with placeholders")
    ap.add_argument("--out", required=True, help="Output DOCX path")
    ap.add_argument("--out-json", required=True, help="Output JSON path (from fetcher)")
    ap.add_argument("--fetcher", default="fetch_and_parse_q10_wordml.py", help="Fetcher script or binary")

    ap.add_argument("--widths-template", default="widths_template.docx", help="Column widths template DOCX")
    ap.add_argument("--meeting-1st", help="YYYYMMDD")
    ap.add_argument("--meeting-lastday", help="YYYYMMDD")
    ap.add_argument("--config", default="config.json", help="Config JSON (optional)")
    ap.add_argument("--insert-doc-table", action="store_true", help="Insert doc tables by category")

    args = ap.parse_args()

    # 設定ファイル（任意）
    cfg = {}
    if args.config and os.path.exists(args.config):
        try:
            with open(args.config, "r", encoding="utf-8") as f:
                cfg = json.load(f)
        except Exception:
            cfg = {}

    # fetcher 実行（out_docx はテンポラリにしない：fetcher 側で不要でもOK）
    tmp_docx = os.path.join(os.getcwd(), "q10_table.docx")
    run_fetcher(args.fetcher, args.mtg_date, args.target_q, args.out_json, out_docx_path=tmp_docx)

    # JSON 読み込み & バケット化
    items = load_items(args.out_json)
    buckets = group_items(items)

    # テンプレート読込
    doc = Document(args.template)

    # 1) 数字だけの1行 (ハイパーリンク) 置換
    insert_one_line_numbers(doc, "{{CONTRIBUTION_LIST_NoOnlyForm}}", buckets.get("C", []))
    insert_one_line_numbers(doc, "{{GEN_LIST_NoOnlyForm}}", buckets.get("TD-GEN", []))
    insert_one_line_numbers(doc, "{{PLAN_LIST_NoOnlyForm}}", buckets.get("TD-PLEN", []))
    insert_one_line_numbers(doc, "{{WP1_LIST_NoOnlyForm}}", buckets.get("TD-WP1", []))

    # 2) 会期日付 & セッションプラン
    insert_meeting_dates(doc, cfg, args)

    # 3) カテゴリ別テーブル
    if args.insert_doc_table:
        wt = args.widths_template if args.widths_template and os.path.exists(args.widths_template) else None
        insert_category_table(doc, "{{DOC_TABLE_CONTRIB}}", "C", buckets.get("C", []), widths_template=wt)
        insert_category_table(doc, "{{DOC_TABLE_TD_GEN}}", "TD-GEN", buckets.get("TD-GEN", []), widths_template=wt)
        insert_category_table(doc, "{{DOC_TABLE_TD_PLEN}}", "TD-PLEN", buckets.get("TD-PLEN", []), widths_template=wt)
        insert_category_table(doc, "{{DOC_TABLE_TD_WP1}}", "TD-WP1", buckets.get("TD-WP1", []), widths_template=wt)

    # 4) （任意）簡単なテキスト置換（テンプレ内にあれば）
    replace_simple_placeholder_in_paragraphs(doc, "{{TARGET_Q}}", args.target_q)
    replace_simple_placeholder_in_paragraphs(doc, "{{MTG_DATE}}", args.mtg_date)

    # 5) Times New Roman を（本スクリプトで新規に作成した run は全て設定済み）
    #    既存テンプレ側の run を強制変更したい場合は下をアンコメント：
    # for p in doc.paragraphs:
    #     for r in p.runs:
    #         set_run_font(r)

    doc.save(args.out)
    print(f"[OK] JSON: {args.out_json}")
    print(f"[OK] DOCX: {args.out}")

if __name__ == "__main__":
    main()
