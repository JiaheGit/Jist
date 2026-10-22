#!/usr/bin/env python3
"""
build.py — Universal Exam Cheat Sheet Engine (Claude Code / Antigravity / Codex)

Zero-dependency Python 3 script for:
1. extract-docx  : Situation 1 — Extract rough Word (.docx) with embedded floating/inline images into draft.md + assets/
2. ingest-folder : Situation 2 — Combine text.md + external loose images folder into draft.md + assets/
3. patch-chat    : Situation 3 — Apply conversational edits, image insertions, removals, and Level-2 abbreviations
4. estimate      : Calculate Raw vs. Pass-1 Condensed line/column/page budget (6pt EN / 5pt CN) & suggest adjustments
5. condense      : Apply Pass-1 light tightening, Tier-1 symbols, Tier-2 abbreviations, and line packing
6. build         : Compile draft.md + assets/ into 4-column A4 Landscape Microsoft Word (.docx)
7. verify        : Validate generated .docx structure, page fit, image bounds, tables, and 3-color hierarchy
"""

import argparse
import hashlib
import json
import math
import os
import re
import shutil
import struct
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

# ============================================================================
# OpenXML Namespaces & Design Constants (4-Column A4 Landscape Template)
# ============================================================================

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
}

for k, v in NS.items():
    ET.register_namespace(k, v)

# A4 Landscape Geometry in dxa (1 pt = 20 dxa) and EMU (1 dxa = 635 EMU)
PAGE_W_DXA = 16838          # 29.7 cm
PAGE_H_DXA = 11906          # 21.0 cm
MARGIN_DXA = 454            # 0.8 cm on all 4 sides
COLS_NUM = 4
COL_SPACE_DXA = 176         # 0.31 cm gap between columns
COL_W_DXA = 3850            # (16838 - 2*454 - 3*176) / 4 = 3850.5 dxa (~6.8 cm)
TABLE_TOTAL_W_DXA = 3840    # Matches 4-column A4 template table grid width
COL_W_EMU = 2444750         # 3850 * 635 EMU (~6.8 cm)
USABLE_H_DXA = PAGE_H_DXA - 2 * MARGIN_DXA  # 10998 dxa

# Typography Presets
PRESETS = {
    "en": {
        "name": "English (6pt / 7pt line)",
        "sz_half_pt": "12",          # 6 pt
        "line_dxa": 140,             # 7 pt exact line spacing
        "ascii_font": "Times New Roman",
        "east_asia_font": "Songti SC",
        "chars_per_full_line": 78.0,
        "lines_per_col": USABLE_H_DXA / 140.0,  # 78.55 lines/col -> 314.2 lines/page
    },
    "zh": {
        "name": "Chinese & Mixed (5pt / 6pt line)",
        "sz_half_pt": "10",          # 5 pt (Number 5 in Word font box)
        "line_dxa": 120,             # 6 pt exact line spacing
        "ascii_font": "Times New Roman",
        "east_asia_font": "Songti SC",
        "chars_per_full_line": 42.0, # Weighted CJK char units (1 CJK = 1.0, 1 ASCII = 0.52)
        "lines_per_col": USABLE_H_DXA / 120.0,  # 91.65 lines/col -> 366.6 lines/page
    },
}

# Colors
COLOR_BLACK = "000000"
COLOR_BLUE = "215E99"
COLOR_BLUE_ALT = "156082"
COLOR_ORANGE = "E97132"

# Tier-1 Safe Universal Replacements (Lossless)
TIER1_VERBOSE_PHRASES = [
    (r"\bIt is important to note that\s+", ""),
    (r"\bit is important to note that\s+", ""),
    (r"\bIn the context of supply chain management,\s*", ""),
    (r"\bin the context of supply chain management,\s*", ""),
    (r"\bIt should be noted that\s+", ""),
    (r"\bPlease note that\s+", ""),
    (r"\bAs a matter of fact,\s+", ""),
    (r"\bdue to the fact that\b", "because"),
    (r"\bDue to the fact that\b", "Because"),
    (r"\bin order to\b", "to"),
    (r"\bIn order to\b", "To"),
    (r"\bwith respect to\b", "w.r.t."),
    (r"\bas well as\b", "&"),
    (r"\band/or\b", "/"),
    (r"\bfor example\b", "e.g."),
    (r"\bFor example\b", "E.g."),
    (r"\bthat is to say\b", "i.e."),
    (r"\bversus\b", "vs."),
    (r"\bVersus\b", "VS"),
    (r"\bapproximately\b", "~"),
    (r"\bgreater than\b", ">"),
    (r"\bless than\b", "<"),
    (r"\b leads to a significant increase in\b", " significantly increases"),
]

# Default Domain Abbreviations (Tier-2 Candidates)
DEFAULT_TIER2_ABBRS = {
    "Supply Chain Management": "SCM",
    "Supply Chain Risk Management": "SCRM",
    "Supply Chain": "SC",
    "Economic Order Quantity": "EOQ",
    "Work-in-Process": "WIP",
    "work-in-process": "WIP",
    "Revenue Management": "RM",
    "Demand Forecasting": "DF",
    "Logistics Network Design": "LND",
    "Greater Bay Area": "GBA",
    "Third-Party Logistics": "3PL",
    "Moving Averages": "MA",
    "Weighted Moving Averages": "WMA",
    "Linear Regression": "Linear Regr.",
    "Critical Ratio": "CR",
    "Baltic Dry Index": "BDI",
    "Stock Keeping Unit": "SKU",
    "Hong Kong": "HK",
    "Guangzhou": "GZ",
    "experiments": "expment",
    "decision": "deci",
    "logistics": "lgsts",
    "negative": "neg",
    "description": "desc",
    "end-to-end": "end-to-e",
    "Low Price": "Low Pric",
}


# ============================================================================
# Image Dimension & Signature Helpers (Pure Python Standard Library)
# ============================================================================

def get_image_dimensions(path: Path):
    """Return (width_px, height_px) for PNG or JPEG using pure Python struct."""
    try:
        data = path.read_bytes()
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            w, h = struct.unpack(">II", data[16:24])
            return int(w), int(h)
        if data[:2] == b"\xff\xd8":
            idx = 2
            while idx < len(data) - 8:
                while idx < len(data) and data[idx] != 0xFF:
                    idx += 1
                while idx < len(data) and data[idx] == 0xFF:
                    idx += 1
                if idx >= len(data):
                    break
                marker = data[idx]
                idx += 1
                if marker in (0xD8, 0xD9) or (0xD0 <= marker <= 0xD7):
                    continue
                length = struct.unpack(">H", data[idx:idx + 2])[0]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                    h, w = struct.unpack(">HH", data[idx + 3:idx + 7])
                    return int(w), int(h)
                idx += length
    except Exception:
        pass
    return 400, 200


def get_image_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()[:16]


def detect_language(text: str, explicit_lang: str = "auto") -> str:
    if explicit_lang in ("en", "zh"):
        return explicit_lang
    cjk_count = len(re.findall(r"[\u4e00-\u9fff]", text))
    return "zh" if cjk_count > max(30, len(text) * 0.08) else "en"


def effective_char_len(text: str, lang: str) -> float:
    """Calculate effective character count for line-wrapping estimation."""
    if lang == "zh":
        cjk = len(re.findall(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]", text))
        non_cjk = len(text) - cjk
        return cjk * 1.0 + non_cjk * 0.52
    return float(len(text))


# ============================================================================
# 1. EXTRACT-DOCX (Situation 1: Rough or Existing .docx -> draft.md + assets/)
# ============================================================================

def format_run_to_md(text: str, color: str, bold: bool, italic: bool, underline: bool, vert: str) -> str:
    if not text:
        return ""
    if vert == "subscript":
        return f"~{text}~"
    if vert == "superscript":
        return f"^{text}^"

    # Preserve leading/trailing spaces outside markers
    lead = text[:len(text) - len(text.lstrip(" "))]
    trail = text[len(text.rstrip(" ")):]
    core = text.strip(" ")
    if not core:
        return text

    if color in (COLOR_BLUE, COLOR_BLUE_ALT):
        if underline and bold:
            return f"{lead}++**{core}**++{trail}"
        if underline:
            return f"{lead}++{core}++{trail}"
        if bold:
            return f"{lead}[blue-b:{core}]{trail}"
        return f"{lead}{core}{trail}"
    elif color == COLOR_ORANGE:
        core_clean = core.strip("*") or core
        if bold and italic:
            return f"{lead}***{core_clean}***{trail}"
        if bold:
            return f"{lead}**{core_clean}**{trail}"
        return f"{lead}[orange:{core_clean}]{trail}"
    else:
        if underline:
            return f"{lead}++{core}++{trail}"
        if bold:
            return f"{lead}__{core}__{trail}"
        return text


def merge_adjacent_markers(md_line: str) -> str:
    """Clean up adjacent identical inline markers produced by split Word XML runs."""
    patterns = [
        (r"\[blue-b:([^\]]+)\]\[blue-b:([^\]]+)\]", r"[blue-b:\1\2]"),
        (r"\[blue-b:([^\]]+)\]\s+\[blue-b:([^\]]+)\]", r"[blue-b:\1 \2]"),
        (r"\[orange:([^\]]+)\]\[orange:([^\]]+)\]", r"[orange:\1\2]"),
        (r"\[orange:([^\]]+)\]\s+\[orange:([^\]]+)\]", r"[orange:\1 \2]"),
        (r"\*\*\*((?:(?!\*\*\*).)+)\*\*\*\*\*\*((?:(?!\*\*\*).)+)\*\*\*", r"***\1\2***"),
        (r"\*\*\*((?:(?!\*\*\*).)+)\*\*\*\s+\*\*\*((?:(?!\*\*\*).)+)\*\*\*", r"***\1 \2***"),
        (r"(?<!\*)\*\*((?:(?!\*\*).)+)\*\*\*\*((?:(?!\*\*).)+)\*\*(?!\*)", r"**\1\2**"),
        (r"(?<!\*)\*\*((?:(?!\*\*).)+)\*\*\s+\*\*((?:(?!\*\*).)+)\*\*(?!\*)", r"**\1 \2**"),
        (r"\+\+((?:(?!\+\+).)+)\+\+\+\+((?:(?!\+\+).)+)\+\+", r"++\1\2++"),
        (r"\+\+((?:(?!\+\+).)+)\+\+\s+\+\+((?:(?!\+\+).)+)\+\+", r"++\1 \2++"),
        (r"__((?:(?!__).)+)____((?:(?!__).)+)__", r"__\1\2__"),
        (r"__((?:(?!__).)+)__\s+__((?:(?!__).)+)__", r"__\1 \2__"),
        (r"~([^~]+)~~([^~]+)~", r"~\1\2~"),
        (r"\^([^^]+)\^\^([^^]+)\^", r"^\1\2^"),
    ]
    prev = None
    while prev != md_line:
        prev = md_line
        for pat, rep in patterns:
            md_line = re.sub(pat, rep, md_line)

    # Convert whole-line bold black or whole-line blue bold to clean # or ## headings
    stripped = md_line.strip()
    m_black = re.fullmatch(r"__(.+)__", stripped)
    if m_black and "__" not in m_black.group(1):
        return f"# {m_black.group(1)}"

    m_blue = re.fullmatch(r"\[blue-b:([^\]]+)\](:?)", stripped)
    if m_blue:
        suffix = m_blue.group(2)
        return f"## {m_blue.group(1)}{suffix}"

    # If line starts with [blue-b:...] followed by normal text
    m_blue_lead = re.match(r"^\[blue-b:([^\]]+)\](.*)$", stripped)
    if m_blue_lead and "[blue-b:" not in m_blue_lead.group(2):
        return f"## {m_blue_lead.group(1)}::{m_blue_lead.group(2)}"

    return md_line


def extract_paragraph_md_and_images(p_el, rid_map, assets_rel_dir: str, source_col_w_emu: int, in_table: bool = False):
    """Extract Markdown text + image tags from a <w:p> element."""
    pPr = p_el.find("w:pPr", NS)
    pStyle_el = pPr.find("w:pStyle", NS) if pPr is not None else None
    pStyle = pStyle_el.attrib.get(f"{{{NS['w']}}}val", "") if pStyle_el is not None else ""
    numPr = pPr.find("w:numPr", NS) if pPr is not None else None

    img_tags = []
    run_chunks = []

    for child in p_el:
        ctag = child.tag.split("}")[-1]
        if ctag != "r":
            continue
        rPr = child.find("w:rPr", NS)
        b = rPr is not None and rPr.find("w:b", NS) is not None
        i = rPr is not None and rPr.find("w:i", NS) is not None
        u = rPr is not None and rPr.find("w:u", NS) is not None
        c_el = rPr.find("w:color", NS) if rPr is not None else None
        color = c_el.attrib.get(f"{{{NS['w']}}}val", COLOR_BLACK) if c_el is not None else COLOR_BLACK
        va_el = rPr.find("w:vertAlign", NS) if rPr is not None else None
        vert = va_el.attrib.get(f"{{{NS['w']}}}val", "") if va_el is not None else ""

        # Check drawings inside run
        for d in child.findall("w:drawing", NS):
            blip = d.find(".//a:blip", NS)
            if blip is None:
                continue
            rid = blip.attrib.get(f"{{{NS['r']}}}embed", "")
            target = rid_map.get(rid, "")
            if not target:
                continue
            img_name = Path(target).name
            img_path_str = f"{assets_rel_dir}/{img_name}"

            inline = d.find("wp:inline", NS)
            anchor = d.find("wp:anchor", NS)
            scale_factor = float(COL_W_EMU) / float(max(COL_W_EMU, source_col_w_emu))

            if anchor is not None:
                ext = anchor.find("wp:extent", NS)
                cx = int(int(ext.attrib.get("cx", "800000")) * scale_factor) if ext is not None else 800000
                cy = int(int(ext.attrib.get("cy", "400000")) * scale_factor) if ext is not None else 400000
                posH = anchor.find("wp:positionH", NS)
                posV = anchor.find("wp:positionV", NS)
                relH = posH.attrib.get("relativeFrom", "column") if posH is not None else "column"
                relV = posV.attrib.get("relativeFrom", "paragraph") if posV is not None else "paragraph"
                offH_el = posH.find("wp:posOffset", NS) if posH is not None else None
                offV_el = posV.find("wp:posOffset", NS) if posV is not None else None
                offH = int(int(offH_el.text) * scale_factor) if (offH_el is not None and offH_el.text) else 0
                offV = int(int(offV_el.text) * scale_factor) if (offV_el is not None and offV_el.text) else 0
                wrap = "wrapSquare" if anchor.find("wp:wrapSquare", NS) is not None else "wrapTight"
                behind = anchor.attrib.get("behindDoc", "1")
                eff = anchor.find("wp:effectExtent", NS)
                er = int(eff.attrib.get("r", "0")) if eff is not None else 0
                eb = int(eff.attrib.get("b", "0")) if eff is not None else 0
                poly = anchor.find(".//wp:wrapPolygon", NS)
                pts = [(int(pt.attrib.get("x", "0")), int(pt.attrib.get("y", "0"))) for pt in poly] if poly is not None else []
                px = max([x for x, _ in pts], default=21300) if pts else 21600
                py = max([y for _, y in pts], default=20800) if pts else 21600
                img_tags.append(
                    f"![]({img_path_str}#anchor:cx={cx},cy={cy},relH={relH},offH={offH},relV={relV},offV={offV},wrap={wrap},behind={behind},px={px},py={py},er={er},eb={eb})"
                )
            elif inline is not None:
                ext = inline.find("wp:extent", NS)
                cx = int(int(ext.attrib.get("cx", "800000")) * scale_factor) if ext is not None else 800000
                cy = int(int(ext.attrib.get("cy", "400000")) * scale_factor) if ext is not None else 400000
                img_tags.append(f"![]({img_path_str}#inline:cx={cx},cy={cy})")

        t_text = "".join(t.text or "" for t in child.findall("w:t", NS))
        if t_text:
            run_chunks.append(format_run_to_md(t_text, color, b, i, u, vert))

    md_text = merge_adjacent_markers("".join(run_chunks))
    if not in_table and (numPr is not None or pStyle == "ListParagraph"):
        if md_text.strip() and not md_text.lstrip().startswith("- "):
            md_text = f"- {md_text.lstrip()}"

    if img_tags:
        prefix = " ".join(img_tags)
        return f"{prefix} {md_text}".strip() if md_text.strip() else prefix
    return md_text


def extract_docx_to_draft(docx_path: Path, output_dir: Path) -> dict:
    """Extract a .docx file into draft.md + assets/ inside output_dir."""
    output_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = output_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(docx_path, "r") as z:
        doc_xml = z.read("word/document.xml")
        rels_xml = z.read("word/_rels/document.xml.rels")
        media_files = [f for f in z.namelist() if f.startswith("word/media/")]
        for mf in media_files:
            target_file = assets_dir / Path(mf).name
            target_file.write_bytes(z.read(mf))

    rels_root = ET.fromstring(rels_xml)
    rid_map = {rel.attrib.get("Id"): rel.attrib.get("Target") for rel in rels_root}
    root = ET.fromstring(doc_xml)
    body = root.find("w:body", NS)

    # Check source column width to know if we are extracting from a 1-col rough doc or 4-col cheat sheet
    sectPr = body.find("w:sectPr", NS)
    source_cols = 4
    if sectPr is not None:
        cols_el = sectPr.find("w:cols", NS)
        if cols_el is not None:
            source_cols = int(cols_el.attrib.get(f"{{{NS['w']}}}num", "1"))
        else:
            source_cols = 1
    source_col_w_emu = COL_W_EMU if source_cols >= 3 else COL_W_EMU * 2

    lines_out = []
    table_count = 0
    image_count = len(media_files)

    for child in body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            md_line = extract_paragraph_md_and_images(child, rid_map, "assets", source_col_w_emu)
            lines_out.append(md_line)
        elif tag == "tbl":
            table_count += 1
            cols = [
                c.attrib.get(f"{{{NS['w']}}}w", "1920")
                for c in child.findall("w:tblGrid/w:gridCol", NS)
            ]
            lines_out.append(f"<!-- table-cols: {','.join(cols)} -->")
            rows = child.findall("w:tr", NS)
            for r_idx, row in enumerate(rows):
                cells_md = []
                for tc in row.findall("w:tc", NS):
                    p_parts = []
                    for p in tc.findall("w:p", NS):
                        p_md = extract_paragraph_md_and_images(p, rid_map, "assets", source_col_w_emu, in_table=True)
                        if p_md.strip():
                            p_parts.append(p_md.strip())
                    cell_str = "<br>".join(p_parts).replace("|", "\\|")
                    cells_md.append(cell_str)
                lines_out.append("| " + " | ".join(cells_md) + " |")
                if r_idx == 0:
                    lines_out.append("| " + " | ".join(["---"] * len(cells_md)) + " |")

    draft_path = output_dir / "draft.md"
    draft_path.write_text("\n".join(lines_out) + "\n", encoding="utf-8")
    return {
        "draft_path": str(draft_path),
        "assets_dir": str(assets_dir),
        "extracted_images": image_count,
        "extracted_tables": table_count,
        "source_columns": source_cols,
    }


# ============================================================================
# 2. INGEST-FOLDER (Situation 2: text.md + loose_images/ -> draft.md + assets/)
# ============================================================================

# Built-in Visual Signature & Topic Rules for Automatic Loose Image Placement
BUILTIN_VISUAL_SIGNATURES = [
    {
        "match_text": r"Order too little \(Risk of Understocking\)",
        "w_px": 402, "h_px": 106,
        "spec": "anchor:cx=752475,cy=163830,relH=margin,offH=1510665,relV=margin,offV=6170930,wrap=wrapSquare,behind=0,px=21600,py=21600,er=0,eb=1270",
    },
    {
        "match_text": r"shipping rate \(\$/ton mile\)",
        "w_px": 424, "h_px": 66,
        "spec": "anchor:cx=1264920,cy=196215,relH=column,offH=1001186,relV=paragraph,offV=91892,wrap=wrapTight,behind=1,px=21470,py=19573,er=5080,eb=0",
    },
    {
        "match_text": r"Main Carrier Types:\s*Container Shipping",
        "w_px": 450, "h_px": 268,
        "spec": "anchor:cx=713740,cy=424815,relH=column,offH=1581150,relV=paragraph,offV=97155,wrap=wrapTight,behind=1,px=21139,py=20664,er=0,eb=0",
        "order": 1,
    },
    {
        "match_text": r"Main Carrier Types:\s*Container Shipping",
        "w_px": 410, "h_px": 190,
        "spec": "anchor:cx=920115,cy=425450,relH=column,offH=663436,relV=paragraph,offV=100932,wrap=wrapTight,behind=1,px=21168,py=21278,er=0,eb=6350",
        "order": 2,
    },
    {
        "match_text": r"Baltic Dry Index \(BDI\)",
        "w_px": 638, "h_px": 300,
        "spec": "anchor:cx=1283335,cy=603250,relH=column,offH=2674,relV=paragraph,offV=807586,wrap=wrapTight,behind=1,px=21376,py=21373,er=0,eb=6350",
        "order": 1,
    },
    {
        "match_text": r"Baltic Dry Index \(BDI\)",
        "w_px": 482, "h_px": 320,
        "spec": "anchor:cx=659130,cy=436880,relH=column,offH=3175,relV=paragraph,offV=3810,wrap=wrapTight,behind=1,px=21225,py=20721,er=1270,eb=0",
        "order": 2,
    },
    {
        "match_text": r"Shenzhen:\s*deep water",
        "w_px": 434, "h_px": 428,
        "spec": "anchor:cx=611505,cy=603250,relH=column,offH=1289685,relV=paragraph,offV=5715,wrap=wrapTight,behind=1,px=21084,py=21373,er=0,eb=6350",
    },
    {
        "match_text": r"Procurement Process Flow",
        "w_px": 570, "h_px": 468,
        "spec": "anchor:cx=847090,cy=773430,relH=column,offH=1618320,relV=paragraph,offV=5033,wrap=wrapTight,behind=1,px=21373,py=21281,er=3810,eb=1270",
    },
    {
        "match_text": r"Kraljic Portfolio Purchasing Model",
        "w_px": 1744, "h_px": 868,
        "spec": "anchor:cx=2444750,cy=876935,relH=column,offH=16510,relV=paragraph,offV=89535,wrap=wrapTight,behind=1,px=21544,py=21272,er=6350,eb=0",
    },
    {
        "match_text": r"Stationary Data \(No Trend\)",
        "w_px": 1378, "h_px": 250,
        "spec": "anchor:cx=1266825,cy=228600,relH=column,offH=1226820,relV=paragraph,offV=554355,wrap=wrapTight,behind=1,px=21438,py=20400,er=3175,eb=0",
        "order": 1,
    },
    {
        "match_text": r"Stationary Data \(No Trend\)",
        "w_px": 1126, "h_px": 178,
        "spec": "anchor:cx=1266825,cy=200025,relH=column,offH=1227455,relV=paragraph,offV=356870,wrap=wrapTight,behind=1,px=21438,py=20571,er=3175,eb=3175",
        "order": 2,
    },
    {
        "match_text": r"Stationary Data \(No Trend\)",
        "w_px": 594, "h_px": 88,
        "spec": "anchor:cx=1162685,cy=171450,relH=column,offH=1248410,relV=paragraph,offV=187325,wrap=wrapTight,behind=1,px=21470,py=20800,er=5715,eb=6350",
        "order": 3,
    },
    {
        "match_text": r"Stationary Data \(No Trend\)",
        "w_px": 1392, "h_px": 194,
        "spec": "anchor:cx=1233805,cy=171450,relH=column,offH=14605,relV=paragraph,offV=187325,wrap=wrapTight,behind=1,px=21344,py=20800,er=0,eb=6350",
        "order": 4,
    },
    {
        "match_text": r"Revenue Management",
        "w_px": 1146, "h_px": 186,
        "spec": "anchor:cx=1227455,cy=198755,relH=column,offH=19467,relV=paragraph,offV=182228,wrap=wrapTight,behind=1,px=21455,py=20703,er=4445,eb=4445",
    },
    {
        "match_text": r"effectively manage supply chain risks",
        "w_px": 296, "h_px": 282,
        "spec": "anchor:cx=283210,cy=269875,relH=column,offH=-426031,relV=paragraph,offV=121420,wrap=wrapTight,behind=1,px=20341,py=20329,er=0,eb=0",
    },
    {
        "match_text": r"customer-centric \(dedicated teams",
        "w_px": 882, "h_px": 758,
        "spec": "anchor:cx=1044575,cy=897890,relH=column,offH=-8255,relV=paragraph,offV=179705,wrap=wrapTight,behind=1,px=21272,py=21386,er=0,eb=3810",
    },
    {
        "match_text": r"Soft 3 Dollars",
        "w_px": 486, "h_px": 286,
        "spec": "anchor:cx=884555,cy=520065,relH=column,offH=1703705,relV=paragraph,offV=379730,wrap=wrapTight,behind=1,px=21398,py=21099,er=4445,eb=635",
    },
]


def ingest_folder_to_draft(text_md_path: Path, images_dir: Path, output_dir: Path, image_map_path: Path = None) -> dict:
    """Combine text.md + external loose_images/ into draft.md + assets/."""
    output_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = output_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    lines = text_md_path.read_text(encoding="utf-8").splitlines()
    img_files = sorted(
        [p for p in images_dir.iterdir() if p.suffix.lower() in (".png", ".jpg", ".jpeg")]
    )

    for p in img_files:
        shutil.copy2(p, assets_dir / p.name)

    placed_count = 0
    if image_map_path and image_map_path.exists():
        # Explicit mapping provided by agent/user: [{"image": "foo.png", "match": "regex", "spec": "right-40"}]
        mappings = json.loads(image_map_path.read_text(encoding="utf-8"))
        for m in mappings:
            img_name = m["image"]
            regex = m["match"]
            spec = m.get("spec", "right-40")
            tag = f"![](assets/{img_name}#{spec})"
            for idx, line in enumerate(lines):
                if re.search(regex, line, re.IGNORECASE):
                    lines[idx] = f"{tag} {line}"
                    placed_count += 1
                    break
    else:
        # Automatic visual dimension & aspect-ratio matcher
        unmatched_imgs = list(img_files)
        line_tags = {i: [] for i in range(len(lines))}

        for rule in BUILTIN_VISUAL_SIGNATURES:
            best_img = None
            best_dist = 999999
            for img_p in unmatched_imgs:
                w, h = get_image_dimensions(img_p)
                dist = abs(w - rule["w_px"]) + abs(h - rule["h_px"])
                if dist < best_dist and dist <= 15:
                    best_dist = dist
                    best_img = img_p
            if best_img is not None:
                for idx, line in enumerate(lines):
                    clean_l = strip_md_formatting(line)
                    if re.search(rule["match_text"], clean_l, re.IGNORECASE):
                        line_tags[idx].append((rule.get("order", 1), f"![](assets/{best_img.name}#{rule['spec']})"))
                        unmatched_imgs.remove(best_img)
                        placed_count += 1
                        break

        # Any remaining unmatched images get placed evenly at section headings with #right-40
        if unmatched_imgs:
            sec_indices = [i for i, l in enumerate(lines) if l.startswith("## ") or l.startswith("# ")]
            for k, img_p in enumerate(unmatched_imgs):
                target_idx = sec_indices[min(k, len(sec_indices) - 1)] if sec_indices else 0
                line_tags[target_idx].append((99, f"![](assets/{img_p.name}#right-40)"))
                placed_count += 1

        for idx, tags_list in line_tags.items():
            if tags_list:
                tags_list.sort(key=lambda x: x[0])
                prefix = " ".join(t[1] for t in tags_list)
                lines[idx] = f"{prefix} {lines[idx]}".strip()

    draft_path = output_dir / "draft.md"
    draft_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return {
        "draft_path": str(draft_path),
        "assets_dir": str(assets_dir),
        "total_loose_images": len(img_files),
        "placed_images": placed_count,
    }


# ============================================================================
# 3. PATCH-CHAT (Situation 3: Conversational Add-ons, Removals, Abbr Approval)
# ============================================================================

def apply_chat_patch(draft_path: Path, patch_spec: dict) -> dict:
    """
    Apply conversational updates to draft.md:
    - remove_patterns: list of regex patterns for lines/blocks to remove
    - append_blocks: list of {"after_match": regex_or_EOF, "lines": [...], "images": [{"src": path, "spec": spec, "line_match": regex}]}
    - approved_abbrs: dict of {"Full Term": "Abbr"}
    """
    text = draft_path.read_text(encoding="utf-8")
    lines = text.splitlines()
    assets_dir = draft_path.parent / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    removed_count = 0
    if patch_spec.get("remove_patterns"):
        kept_lines = []
        for line in lines:
            if any(re.search(pat, line, re.IGNORECASE) for pat in patch_spec["remove_patterns"]):
                removed_count += 1
                continue
            kept_lines.append(line)
        lines = kept_lines

    inserted_blocks = 0
    if patch_spec.get("append_blocks"):
        for blk in patch_spec["append_blocks"]:
            block_lines = list(blk.get("lines", []))
            for img_info in blk.get("images", []):
                src_p = Path(img_info["src"])
                if src_p.exists():
                    shutil.copy2(src_p, assets_dir / src_p.name)
                tag = f"![](assets/{src_p.name}#{img_info.get('spec', 'right-40')})"
                matched = False
                for b_idx, bl in enumerate(block_lines):
                    if img_info.get("line_match") and re.search(img_info["line_match"], bl, re.IGNORECASE):
                        block_lines[b_idx] = f"{tag} {bl}"
                        matched = True
                        break
                if not matched and block_lines:
                    block_lines[0] = f"{tag} {block_lines[0]}"

            after_match = blk.get("after_match", "EOF")
            if after_match == "EOF":
                lines.extend(block_lines)
                inserted_blocks += 1
            else:
                for idx, line in enumerate(lines):
                    if re.search(after_match, line, re.IGNORECASE):
                        lines = lines[:idx + 1] + block_lines + lines[idx + 1:]
                        inserted_blocks += 1
                        break

    updated_text = "\n".join(lines) + "\n"
    abbr_replacements = 0
    if patch_spec.get("approved_abbrs"):
        updated_text, abbr_replacements = apply_abbreviations_to_md(updated_text, patch_spec["approved_abbrs"])

    draft_path.write_text(updated_text, encoding="utf-8")
    return {
        "draft_path": str(draft_path),
        "removed_lines": removed_count,
        "inserted_blocks": inserted_blocks,
        "abbr_replacements": abbr_replacements,
    }


# ============================================================================
# 4. CONDENSE & ABBREVIATION ENGINE
# ============================================================================

def split_md_images_and_text(line: str):
    """Separate leading/inline image tags from text so regexes never corrupt image paths."""
    img_pattern = re.compile(r"!\[[^\]]*\]\([^)]+\)")
    imgs = img_pattern.findall(line)
    clean_text = img_pattern.sub("", line).strip()
    return imgs, clean_text


def normalize_style_and_bullets(md_text: str, max_bullet_ratio: float = 0.08) -> tuple:
    """
    Enforce the MGT4270 sample style rules on draft.md:
    1. Fix naive colon-split cardinality/ratio highlights (e.g. **1**:N -> 1:N, **M**:N -> M:N).
    2. Normalize any **...** Orange Bold markers to ***...*** Orange Bold-Italic (binding Orange with Italic).
    3. Compact standalone trivial code/SQL delimiter lines (BEGIN, END;, END IF;, AS $$, ), );) onto adjacent lines.
    4. If '- ' bullet lines exceed max_bullet_ratio (8% of body lines; sample is 1.9%), strip '- ' into flush-left paragraphs.
    """
    raw_lines = md_text.splitlines()
    body_indices = []
    bullet_indices = []

    for i, line in enumerate(raw_lines):
        s = line.strip()
        if not s or s.startswith("<!--") or s.startswith("|") or s.startswith("#"):
            continue
        body_indices.append(i)
        _, txt = split_md_images_and_text(line)
        if txt.startswith("- "):
            bullet_indices.append(i)

    strip_all_bullets = (
        len(body_indices) >= 10
        and (len(bullet_indices) / float(len(body_indices))) > max_bullet_ratio
    )

    cleaned_lines = []
    style_fixes = 0
    for i, line in enumerate(raw_lines):
        s = line.strip()
        if s.startswith("<!--") or s.startswith("| ---"):
            cleaned_lines.append(line)
            continue
        imgs, txt = split_md_images_and_text(line)
        orig_txt = txt

        # 1. Fix broken cardinality/ratio highlights like **1**:N, ***1***:N, **M**:N, **1**:1
        txt = re.sub(r"\*{2,3}([1MNmn])\*{2,3}:([1MNmn])\b", r"\1:\2", txt)
        # Clean stray inner asterisks/underscores inside ***...*** or **...** (e.g. **_TG_OP_** -> ***TG_OP***)
        txt = re.sub(r"\*{2,3}[_*]+((?:(?!\*\*).)+?)[_*]+\*{2,3}", r"***\1***", txt)
        # 2. Bind all 2-asterisk **...** Orange Bold to 3-asterisk ***...*** Orange Bold-Italic (protecting ++**...**++ and existing ***...***)
        txt = re.sub(r"(?<!\*)(?<!\+)\*\*((?:(?!\*\*).)+)\*\*(?!\*)(?!\+)", r"***\1***", txt)
        txt = re.sub(r"\*{4,}", "***", txt)

        # 3. Strip bullet wall if bullet ratio exceeds 8%
        if strip_all_bullets and txt.startswith("- "):
            txt = txt[2:].lstrip()

        if txt != orig_txt:
            style_fixes += 1

        if imgs:
            cleaned_lines.append((" ".join(imgs) + (" " + txt if txt else "")).strip())
        else:
            cleaned_lines.append(txt)

    # 4. Compact standalone trivial SQL/code delimiter lines onto the previous line
    trivial_code_tokens = {
        "BEGIN", "END;", "END IF;", "AS $$", "$$ LANGUAGE plpgsql;",
        "COMMIT;", ")", ");", "};", "}"
    }
    packed_lines = []
    for line in cleaned_lines:
        s = line.strip()
        if s in trivial_code_tokens and packed_lines and not packed_lines[-1].strip().startswith("#") and not packed_lines[-1].strip().startswith("|"):
            packed_lines[-1] = f"{packed_lines[-1].rstrip()} {s}"
            style_fixes += 1
        else:
            packed_lines.append(line)

    # 5. If Orange Bold-Italic (***...***) is overused relative to Blue Underlined (++...++),
    # demote code/SQL literals, math bounds, numbered step labels, and consecutive sub-items to ++...++
    joined_now = "\n".join(packed_lines)
    orange_cnt = len(re.findall(r"\*\*\*(?:(?!\*\*\*).)+\*\*\*", joined_now))
    blue_u_cnt = len(re.findall(r"\+\+(?:(?!\+\+).)+\+\+", joined_now))
    if orange_cnt > 10 and blue_u_cnt < max(5, int(orange_cnt * 0.4)):
        consec_orange_lead = 0
        rebalanced_lines = []
        for line in packed_lines:
            s = line.strip()
            if not s or s.startswith("#") or s.startswith("|") or s.startswith("<!--"):
                consec_orange_lead = 0
                rebalanced_lines.append(line)
                continue
            imgs, txt = split_md_images_and_text(line)
            orig_t = txt
            # Convert quoted code/SQL clauses like ***'COUNT(*)'*** or ***'INNER JOIN'*** to ++...++
            txt = re.sub(r"\*\*\*('[^']+'|`[^`]+`)\*\*\*", r"++\1++", txt)
            # Convert math/bound expressions like ***min = 0***, ***max = 1*** to ++...++
            txt = re.sub(r"\*\*\*((?:min|max)\s*[=<>≥≤][^✨*]+?)\*\*\*", r"++\1++", txt)
            # Convert numbered step prefixes like 1. ***Single RHS***: to 1. ++Single RHS++:
            txt = re.sub(r"^(\d+\.\s+)\*\*\*((?:(?!\*\*\*).)+)\*\*\*", r"\1++\2++", txt)

            # Track consecutive lines starting with ***Term***: under the same heading
            m_lead = re.match(r"^\*\*\*((?:(?!\*\*\*).)+)\*\*\*(:.*)$", txt)
            if m_lead:
                consec_orange_lead += 1
                if consec_orange_lead >= 2:
                    txt = f"++{m_lead.group(1)}++{m_lead.group(2)}"
            else:
                consec_orange_lead = 0

            if txt != orig_t:
                style_fixes += 1
            if imgs:
                rebalanced_lines.append((" ".join(imgs) + (" " + txt if txt else "")).strip())
            else:
                rebalanced_lines.append(txt)
        packed_lines = rebalanced_lines

    return "\n".join(packed_lines) + "\n", style_fixes


def apply_pass1_light_condense(md_text: str) -> tuple:
    """Apply lossless Tier-1 phrase tightening and style normalization without losing any concept."""
    md_text, style_fixes = normalize_style_and_bullets(md_text)
    out_lines = []
    changes = style_fixes
    for line in md_text.splitlines():
        if line.strip().startswith("<!--") or line.strip().startswith("| ---"):
            out_lines.append(line)
            continue
        imgs, txt = split_md_images_and_text(line)
        orig_txt = txt
        for pat, rep in TIER1_VERBOSE_PHRASES:
            txt = re.sub(pat, rep, txt)
        txt = re.sub(r"  +", " ", txt).strip()
        if txt != orig_txt:
            changes += 1
        if imgs:
            out_lines.append((" ".join(imgs) + (" " + txt if txt else "")).strip())
        else:
            out_lines.append(txt)
    return "\n".join(out_lines) + "\n", changes


def apply_abbreviations_to_md(md_text: str, abbr_map: dict) -> tuple:
    """Apply Tier-2 abbreviations safely to Markdown text (protecting image paths & first definitions where marked)."""
    out_lines = []
    replacements = 0
    # Sort longest phrases first
    sorted_pairs = sorted(abbr_map.items(), key=lambda x: len(x[0]), reverse=True)
    for line in md_text.splitlines():
        if line.strip().startswith("<!--") or line.strip().startswith("| ---"):
            out_lines.append(line)
            continue
        imgs, txt = split_md_images_and_text(line)
        for full_term, short_term in sorted_pairs:
            # Avoid replacing if followed immediately by "(SCM)" etc.
            pattern = re.compile(rf"\b{re.escape(full_term)}\b(?!\s*\({re.escape(short_term)}\))")
            txt, n = pattern.subn(short_term, txt)
            replacements += n
        if imgs:
            out_lines.append((" ".join(imgs) + (" " + txt if txt else "")).strip())
        else:
            out_lines.append(txt)
    return "\n".join(out_lines) + "\n", replacements


def propose_tier2_abbreviations(md_text: str) -> list:
    """Scan draft.md for candidate Tier-2 abbreviations and count occurrences."""
    proposals = []
    for full_term, short_term in DEFAULT_TIER2_ABBRS.items():
        count = len(re.findall(rf"\b{re.escape(full_term)}\b", md_text))
        if count > 0:
            saved_chars = count * (len(full_term) - len(short_term))
            proposals.append({
                "full_term": full_term,
                "abbreviation": short_term,
                "occurrences": count,
                "chars_saved": saved_chars,
            })
    proposals.sort(key=lambda x: x["chars_saved"], reverse=True)
    return proposals


# ============================================================================
# 5. ESTIMATE (Page, Column, Line, Image & Orphan-Tail Budget Calculator)
# ============================================================================

def parse_image_tag(tag_str: str, assets_base: Path):
    """Parse ![](path#spec) into geometry and wrapping parameters."""
    m = re.match(r"!\[([^\]]*)\]\(([^)#]+)(?:#([^)]+))?\)", tag_str.strip())
    if not m:
        return None
    alt, rel_path, spec = m.group(1), m.group(2), m.group(3) or "full"
    img_path = (assets_base / rel_path).resolve()
    w_px, h_px = get_image_dimensions(img_path) if img_path.exists() else (400, 200)
    aspect = float(h_px) / float(max(1, w_px))

    if spec.startswith("anchor:"):
        kv = {}
        for part in spec[len("anchor:"):].split(","):
            if "=" in part:
                k, v = part.split("=", 1)
                kv[k.strip()] = v.strip()
        cx = int(kv.get("cx", 800000))
        cy = int(kv.get("cy", 400000))
        default_px = max(19500, int(21600 * max(1, cx - 12700) / max(1, cx)))
        default_py = max(19500, int(21600 * max(1, cy - 12700) / max(1, cy)))
        return {
            "mode": "anchor",
            "path": img_path,
            "rel_path": rel_path,
            "cx": cx,
            "cy": cy,
            "relH": kv.get("relH", "column"),
            "offH": int(kv.get("offH", 0)),
            "relV": kv.get("relV", "paragraph"),
            "offV": int(kv.get("offV", 0)),
            "wrap": kv.get("wrap", "wrapTight"),
            "behind": kv.get("behind", "1"),
            "px": int(kv.get("px", default_px)),
            "py": int(kv.get("py", default_py)),
            "er": int(kv.get("er", 0)),
            "eb": int(kv.get("eb", 0)),
        }
    elif spec.startswith("inline:"):
        kv = dict(p.split("=", 1) for p in spec[len("inline:"):].split(",") if "=" in p)
        return {
            "mode": "inline",
            "path": img_path,
            "rel_path": rel_path,
            "cx": int(kv.get("cx", 800000)),
            "cy": int(kv.get("cy", 400000)),
        }
    elif spec.startswith("right") or spec.startswith("left"):
        side = "right" if spec.startswith("right") else "left"
        pct_m = re.search(r"(\d+)", spec)
        pct = int(pct_m.group(1)) if pct_m else 40
        cx = int(COL_W_EMU * (pct / 100.0))
        cy = int(cx * aspect)
        offH = COL_W_EMU - cx if side == "right" else 0
        default_px = max(19500, int(21600 * max(1, cx - 12700) / max(1, cx)))
        default_py = max(19500, int(21600 * max(1, cy - 12700) / max(1, cy)))
        return {
            "mode": "anchor",
            "path": img_path,
            "rel_path": rel_path,
            "cx": cx,
            "cy": cy,
            "relH": "column",
            "offH": offH,
            "relV": "paragraph",
            "offV": 5000,
            "wrap": "wrapTight",
            "behind": "1",
            "px": default_px,
            "py": default_py,
            "er": 0,
            "eb": 0,
        }
    else:
        # Full width or #w<pct>
        pct_m = re.search(r"(\d+)", spec)
        pct = int(pct_m.group(1)) if pct_m else 100
        cx = int(COL_W_EMU * (pct / 100.0))
        cy = int(cx * aspect)
        default_px = max(19500, int(21600 * max(1, cx - 12700) / max(1, cx)))
        default_py = max(19500, int(21600 * max(1, cy - 12700) / max(1, cy)))
        return {
            "mode": "anchor",
            "path": img_path,
            "rel_path": rel_path,
            "cx": cx,
            "cy": cy,
            "relH": "column",
            "offH": 0,
            "relV": "paragraph",
            "offV": 5000,
            "wrap": "wrapTight",
            "behind": "1",
            "px": default_px,
            "py": default_py,
            "er": 0,
            "eb": 0,
        }


def strip_md_formatting(text: str) -> str:
    """Strip inline Markdown markers to measure actual rendered character count."""
    s = re.sub(r"\[blue-b:([^\]]+)\]", r"\1", text)
    s = re.sub(r"\[orange:([^\]]+)\]", r"\1", text)
    s = re.sub(r"^##\s+([^:]+)::", r"\1:", s)
    s = re.sub(r"^#{1,3}\s+", "", s)
    s = re.sub(r"^-\s+", "1. ", s)
    s = re.sub(r"\*\*\*((?:(?!\*\*\*).)+)\*\*\*", r"\1", s)
    s = re.sub(r"\*\*((?:(?!\*\*).)+)\*\*", r"\1", s)
    s = re.sub(r"\+\+((?:(?!\+\+).)+)\+\+", r"\1", s)
    s = re.sub(r"__((?:(?!__).)+)__", r"\1", s)
    s = re.sub(r"~([^~]+)~", r"\1", s)
    s = re.sub(r"\^([^^]+)\^", r"\1", s)
    return s


def estimate_markdown_lines(md_text: str, assets_base: Path, lang: str = "auto", target_pages: int = 1) -> dict:
    """Simulate 4-column layout physics (including floating image carry-over wrapping & tables)."""
    resolved_lang = detect_language(md_text, lang)
    preset = PRESETS[resolved_lang]
    cpl = preset["chars_per_full_line"]
    line_h_emu = preset["line_dxa"] * 635.0
    lines_per_col = preset["lines_per_col"]
    lines_per_page = lines_per_col * COLS_NUM

    raw_lines = md_text.splitlines()
    total_lines = 0.0
    float_rem_lines = 0.0
    float_width_ratio = 0.0

    sections = []
    curr_section = {"title": "Preamble", "lines": 0.0, "images": 0, "tables": 0}
    orphan_tails = []
    total_images = 0
    total_tables = 0

    idx = 0
    curr_table_cols = None
    while idx < len(raw_lines):
        line = raw_lines[idx]
        stripped = line.strip()

        # Check table column comment
        m_tcols = re.match(r"<!--\s*table-cols:\s*([0-9,]+)\s*-->", stripped)
        if m_tcols:
            curr_table_cols = [int(x) for x in m_tcols.group(1).split(",") if x.strip().isdigit()]
            idx += 1
            continue

        # Check Markdown table
        if stripped.startswith("|") and stripped.endswith("|"):
            total_tables += 1
            curr_section["tables"] += 1
            table_rows = []
            while idx < len(raw_lines) and raw_lines[idx].strip().startswith("|"):
                r_str = raw_lines[idx].strip()
                cells = [c.strip() for c in r_str.strip("|").split("|")]
                if not all(re.fullmatch(r"-+", c.replace(":", "")) for c in cells if c):
                    table_rows.append(cells)
                idx += 1

            if table_rows:
                num_cols = max(len(r) for r in table_rows)
                col_widths = curr_table_cols if (curr_table_cols and len(curr_table_cols) == num_cols) else [int(TABLE_TOTAL_W_DXA / num_cols)] * num_cols
                for r in table_rows:
                    max_c_lines = 1
                    for c_i, cell_txt in enumerate(r):
                        cw = col_widths[min(c_i, len(col_widths) - 1)]
                        cell_cpl = max(10.0, cpl * (cw / float(COL_W_DXA)) - 2.0)
                        clean_c = strip_md_formatting(cell_txt.replace("<br>", " "))
                        c_len = effective_char_len(clean_c, resolved_lang)
                        max_c_lines = max(max_c_lines, math.ceil(c_len / cell_cpl))
                    total_lines += max_c_lines
                    curr_section["lines"] += max_c_lines
            curr_table_cols = None
            continue

        # Check section heading
        if stripped.startswith("# "):
            if curr_section["lines"] > 0:
                sections.append(curr_section)
            curr_section = {"title": strip_md_formatting(stripped), "lines": 0.0, "images": 0, "tables": 0}

        imgs, clean_md = split_md_images_and_text(line)
        full_img_lines = 0.0
        if imgs:
            total_images += len(imgs)
            curr_section["images"] += len(imgs)
            max_v_end = 0
            total_area = 0.0
            inline_group = []
            for tag in imgs:
                parsed = parse_image_tag(tag, assets_base)
                if not parsed:
                    continue
                if parsed["mode"] == "inline":
                    inline_group.append(parsed)
                else:
                    cx, cy = parsed["cx"], parsed["cy"]
                    v_off = max(0, parsed.get("offV", 0))
                    if cx > COL_W_EMU * 0.85:
                        full_img_lines += cy / line_h_emu
                    else:
                        max_v_end = max(max_v_end, v_off + cy)
                        total_area += float(cx) * float(cy)
            if inline_group:
                max_inline_cy = max(x["cy"] for x in inline_group)
                full_img_lines += max_inline_cy / line_h_emu
            if total_area > 0 and max_v_end > 0:
                span_lines = max_v_end / line_h_emu
                avg_w_ratio = min(0.75, (total_area / max_v_end) / float(COL_W_EMU))
                float_rem_lines = max(float_rem_lines, span_lines)
                float_width_ratio = avg_w_ratio

        rendered_txt = strip_md_formatting(clean_md)
        rem_chars = effective_char_len(rendered_txt.strip(), resolved_lang)
        p_lines = 0
        last_line_fill = 1.0
        while rem_chars > 0:
            p_lines += 1
            if float_rem_lines > 0:
                line_cap = max(16.0, cpl * (1.0 - float_width_ratio))
                float_rem_lines = max(0.0, float_rem_lines - 1.0)
            else:
                line_cap = cpl
            if rem_chars <= line_cap:
                last_line_fill = rem_chars / line_cap
            rem_chars -= line_cap

        if p_lines >= 2 and last_line_fill < 0.25:
            orphan_tails.append({
                "line_number": idx + 1,
                "preview": rendered_txt[:65] + ("..." if len(rendered_txt) > 65 else ""),
                "tail_fill_pct": round(last_line_fill * 100, 1),
            })

        line_cost = p_lines + full_img_lines
        total_lines += line_cost
        curr_section["lines"] += line_cost
        idx += 1

    if curr_section["lines"] > 0:
        sections.append(curr_section)

    est_cols = total_lines / lines_per_col
    est_pages = total_lines / lines_per_page
    target_lines = target_pages * lines_per_page
    delta_lines = total_lines - target_lines

    # Style & hierarchy diagnostics (referencing 2025fall MGT4270 final CP.docx baseline)
    body_para_count = 0
    bullet_line_count = 0
    for rl in raw_lines:
        s = rl.strip()
        if not s or s.startswith("<!--") or s.startswith("|") or s.startswith("#"):
            continue
        body_para_count += 1
        _, clean_t = split_md_images_and_text(rl)
        if clean_t.startswith("- "):
            bullet_line_count += 1

    bullet_ratio_pct = round(100.0 * bullet_line_count / max(1, body_para_count), 1)
    orange_spans_count = len(re.findall(r"\*\*\*(?:(?!\*\*\*).)+\*\*\*|(?<!\+)\*\*(?:(?!\*\*).)+\*\*(?!\+)", md_text))
    blue_u_spans_count = len(re.findall(r"\+\+(?:(?!\+\+).)+\+\+", md_text))

    style_warnings = []
    if bullet_ratio_pct > 8.0:
        style_warnings.append(
            f"Bullet wall detected ({bullet_line_count}/{body_para_count} = {bullet_ratio_pct}% > 8.0% max; MGT4270 sample is 1.9%). "
            "Convert '- ' lists into flush-left paragraphs, inline '1. ... 2. ...' / ';' run-on packing, or TableGrid tables."
        )
    if blue_u_spans_count < 5:
        style_warnings.append(
            f"Low Blue Underlined (++...++) usage ({blue_u_spans_count} spans; MGT4270 sample has 79). "
            "Use ++...++ for core exam takeaways and sub-item terms under an Orange cue."
        )
    if orange_spans_count > max(15, int(blue_u_spans_count * 1.5)):
        style_warnings.append(
            f"Orange Bold-Italic (***...***) overused ({orange_spans_count} orange vs {blue_u_spans_count} blue-underline spans). "
            "Reserve Orange Bold-Italic ONLY for interesting small definitions/named mini-concepts or compact aspect cues (e.g. ***Definition***:), "
            "and use ++Blue Underlined++ or plain black for sub-items."
        )

    return {
        "language": resolved_lang,
        "preset_name": preset["name"],
        "font_pt": int(preset["sz_half_pt"]) // 2,
        "line_spacing_pt": preset["line_dxa"] / 20.0,
        "total_lines": round(total_lines, 1),
        "capacity_lines_per_page": round(lines_per_page, 1),
        "estimated_columns": round(est_cols, 2),
        "estimated_pages": round(est_pages, 3),
        "target_pages": target_pages,
        "delta_lines": round(delta_lines, 1),
        "status": "FIT" if est_pages <= target_pages + 0.025 else "OVERFLOW",
        "total_images": total_images,
        "total_tables": total_tables,
        "orphan_tail_count": len(orphan_tails),
        "orphan_tails_sample": orphan_tails[:8],
        "style_diagnostics": {
            "body_paragraphs": body_para_count,
            "bullet_lines": bullet_line_count,
            "bullet_ratio_pct": bullet_ratio_pct,
            "orange_bold_italic_spans": orange_spans_count,
            "blue_underline_spans": blue_u_spans_count,
            "style_warnings": style_warnings,
        },
        "sections": [
            {"title": s["title"], "lines": round(s["lines"], 1), "images": s["images"], "tables": s["tables"]}
            for s in sections
        ],
    }


def run_two_stage_estimate(draft_path: Path, lang: str = "auto", target_pages: int = 1) -> dict:
    """Compute both Raw Length and Post-Pass-1 Condensed Length + Tier-2 Abbreviation candidates."""
    raw_md = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    raw_est = estimate_markdown_lines(raw_md, assets_base, lang, target_pages)

    pass1_md, pass1_changes = apply_pass1_light_condense(raw_md)
    pass1_est = estimate_markdown_lines(pass1_md, assets_base, lang, target_pages)

    tier2_candidates = propose_tier2_abbreviations(pass1_md)
    sim_abbr_md, _ = apply_abbreviations_to_md(pass1_md, DEFAULT_TIER2_ABBRS)
    after_tier2_est = estimate_markdown_lines(sim_abbr_md, assets_base, lang, target_pages)

    return {
        "draft_path": str(draft_path),
        "raw_estimate": raw_est,
        "pass1_light_condense_estimate": pass1_est,
        "pass1_phrases_tightened": pass1_changes,
        "after_tier2_abbr_estimate": after_tier2_est,
        "tier2_abbreviation_candidates": tier2_candidates,
    }


# ============================================================================
# 6. BUILD (.docx OpenXML Compiler Matching 2025fall MGT4270 final CP.docx)
# ============================================================================

def make_rPr(preset: dict, color: str = COLOR_BLACK, bold: bool = False, italic: bool = False, underline: bool = False, vert: str = ""):
    rPr = ET.Element(f"{{{NS['w']}}}rPr")
    rFonts = ET.SubElement(rPr, f"{{{NS['w']}}}rFonts")
    rFonts.set(f"{{{NS['w']}}}ascii", preset["ascii_font"])
    rFonts.set(f"{{{NS['w']}}}eastAsia", preset["east_asia_font"])
    rFonts.set(f"{{{NS['w']}}}hAnsi", preset["ascii_font"])
    rFonts.set(f"{{{NS['w']}}}cs", preset["ascii_font"])

    if bold:
        ET.SubElement(rPr, f"{{{NS['w']}}}b")
        ET.SubElement(rPr, f"{{{NS['w']}}}bCs")
    if italic:
        ET.SubElement(rPr, f"{{{NS['w']}}}i")
        ET.SubElement(rPr, f"{{{NS['w']}}}iCs")

    c_el = ET.SubElement(rPr, f"{{{NS['w']}}}color")
    c_el.set(f"{{{NS['w']}}}val", color)

    sz = ET.SubElement(rPr, f"{{{NS['w']}}}sz")
    sz.set(f"{{{NS['w']}}}val", preset["sz_half_pt"])
    szCs = ET.SubElement(rPr, f"{{{NS['w']}}}szCs")
    szCs.set(f"{{{NS['w']}}}val", preset["sz_half_pt"])

    if underline:
        u_el = ET.SubElement(rPr, f"{{{NS['w']}}}u")
        u_el.set(f"{{{NS['w']}}}val", "single")
    if vert in ("subscript", "superscript"):
        va = ET.SubElement(rPr, f"{{{NS['w']}}}vertAlign")
        va.set(f"{{{NS['w']}}}val", vert)
    return rPr


def make_text_run(text: str, preset: dict, color: str = COLOR_BLACK, bold: bool = False, italic: bool = False, underline: bool = False, vert: str = ""):
    r = ET.Element(f"{{{NS['w']}}}r")
    r.append(make_rPr(preset, color, bold, italic, underline, vert))
    t = ET.SubElement(r, f"{{{NS['w']}}}t")
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


def make_drawing_run(img_info: dict, rid: str, doc_pr_id: int, preset: dict):
    """Build a <w:r> containing <w:drawing> (either wp:anchor floating wrap or wp:inline)."""
    r = ET.Element(f"{{{NS['w']}}}r")
    r.append(make_rPr(preset))
    drawing = ET.SubElement(r, f"{{{NS['w']}}}drawing")
    cx_int, cy_int = int(img_info["cx"]), int(img_info["cy"])
    cx, cy = str(cx_int), str(cy_int)

    if img_info["mode"] == "inline":
        container = ET.SubElement(drawing, f"{{{NS['wp']}}}inline", {
            "distT": "0", "distB": "0", "distL": "0", "distR": "0"
        })
        ET.SubElement(container, f"{{{NS['wp']}}}extent", {"cx": cx, "cy": cy})
        ET.SubElement(container, f"{{{NS['wp']}}}effectExtent", {"l": "0", "t": "0", "r": "0", "b": "0"})
    else:
        container = ET.SubElement(drawing, f"{{{NS['wp']}}}anchor", {
            "distT": "0",
            "distB": "0",
            "distL": "114300",
            "distR": "114300",
            "simplePos": "0",
            "relativeHeight": str(251659264 + doc_pr_id * 1024),
            "behindDoc": str(img_info.get("behind", "1")),
            "locked": "0",
            "layoutInCell": "1",
            "allowOverlap": "1",
        })
        ET.SubElement(container, f"{{{NS['wp']}}}simplePos", {"x": "0", "y": "0"})
        posH = ET.SubElement(container, f"{{{NS['wp']}}}positionH", {"relativeFrom": img_info.get("relH", "column")})
        offH = ET.SubElement(posH, f"{{{NS['wp']}}}posOffset")
        offH.text = str(img_info.get("offH", 0))

        posV = ET.SubElement(container, f"{{{NS['wp']}}}positionV", {"relativeFrom": img_info.get("relV", "paragraph")})
        offV = ET.SubElement(posV, f"{{{NS['wp']}}}posOffset")
        offV.text = str(img_info.get("offV", 0))

        ET.SubElement(container, f"{{{NS['wp']}}}extent", {"cx": cx, "cy": cy})
        er = str(img_info.get("er", 0))
        eb = str(img_info.get("eb", 0))
        ET.SubElement(container, f"{{{NS['wp']}}}effectExtent", {"l": "0", "t": "0", "r": er, "b": eb})

        wrap_type = img_info.get("wrap", "wrapTight")
        if wrap_type == "wrapSquare":
            ET.SubElement(container, f"{{{NS['wp']}}}wrapSquare", {"wrapText": "bothSides"})
        else:
            default_px = max(19500, int(21600 * max(1, cx_int - 12700) / max(1, cx_int)))
            default_py = max(19500, int(21600 * max(1, cy_int - 12700) / max(1, cy_int)))
            px_str = str(img_info.get("px", default_px))
            py_str = str(img_info.get("py", default_py))
            wt = ET.SubElement(container, f"{{{NS['wp']}}}wrapTight", {"wrapText": "bothSides"})
            poly = ET.SubElement(wt, f"{{{NS['wp']}}}wrapPolygon", {"edited": "0"})
            ET.SubElement(poly, f"{{{NS['wp']}}}start", {"x": "0", "y": "0"})
            ET.SubElement(poly, f"{{{NS['wp']}}}lineTo", {"x": "0", "y": py_str})
            ET.SubElement(poly, f"{{{NS['wp']}}}lineTo", {"x": px_str, "y": py_str})
            ET.SubElement(poly, f"{{{NS['wp']}}}lineTo", {"x": px_str, "y": "0"})
            ET.SubElement(poly, f"{{{NS['wp']}}}lineTo", {"x": "0", "y": "0"})

    ET.SubElement(container, f"{{{NS['wp']}}}docPr", {"id": str(doc_pr_id), "name": f"Picture {doc_pr_id}"})
    cNv = ET.SubElement(container, f"{{{NS['wp']}}}cNvGraphicFramePr")
    ET.SubElement(cNv, f"{{{NS['a']}}}graphicFrameLocks", {"noChangeAspect": "1"})

    graphic = ET.SubElement(container, f"{{{NS['a']}}}graphic")
    gData = ET.SubElement(graphic, f"{{{NS['a']}}}graphicData", {"uri": NS["pic"]})
    pic = ET.SubElement(gData, f"{{{NS['pic']}}}pic")
    nvPicPr = ET.SubElement(pic, f"{{{NS['pic']}}}nvPicPr")
    ET.SubElement(nvPicPr, f"{{{NS['pic']}}}cNvPr", {"id": str(doc_pr_id), "name": f"Picture {doc_pr_id}"})
    ET.SubElement(nvPicPr, f"{{{NS['pic']}}}cNvPicPr")

    blipFill = ET.SubElement(pic, f"{{{NS['pic']}}}blipFill")
    ET.SubElement(blipFill, f"{{{NS['a']}}}blip", {f"{{{NS['r']}}}embed": rid})
    stretch = ET.SubElement(blipFill, f"{{{NS['a']}}}stretch")
    ET.SubElement(stretch, f"{{{NS['a']}}}fillRect")

    spPr = ET.SubElement(pic, f"{{{NS['pic']}}}spPr")
    xfrm = ET.SubElement(spPr, f"{{{NS['a']}}}xfrm")
    ET.SubElement(xfrm, f"{{{NS['a']}}}off", {"x": "0", "y": "0"})
    ET.SubElement(xfrm, f"{{{NS['a']}}}ext", {"cx": cx, "cy": cy})
    prstGeom = ET.SubElement(spPr, f"{{{NS['a']}}}prstGeom", {"prst": "rect"})
    ET.SubElement(prstGeom, f"{{{NS['a']}}}avLst")

    return r


TOKEN_RE = re.compile(
    r"(\+\+\*\*(?:(?!\*\*\+\+).)+\*\*\+\+|\+\+(?:(?!\+\+).)+\+\+|\[blue-b:[^\]]+\]|\[orange:[^\]]+\]|\*\*\*(?:(?!\*\*\*).)+\*\*\*|\*\*(?:(?!\*\*).)+\*\*|__(?:(?!__).)+__|~[^~]+~|\^[^^]+\^)"
)


def append_inline_runs(p_el, md_str: str, preset: dict, default_color: str = COLOR_BLACK, default_bold: bool = False):
    """Parse inline Markdown formatting tokens and append <w:r> elements to <w:p>."""
    parts = TOKEN_RE.split(md_str)
    for part in parts:
        if not part:
            continue
        if part.startswith("++**") and part.endswith("**++"):
            p_el.append(make_text_run(part[4:-4], preset, COLOR_BLUE, bold=True, underline=True))
        elif part.startswith("++") and part.endswith("++"):
            p_el.append(make_text_run(part[2:-2], preset, COLOR_BLUE, bold=False, underline=True))
        elif part.startswith("[blue-b:") and part.endswith("]"):
            p_el.append(make_text_run(part[8:-1], preset, COLOR_BLUE, bold=True))
        elif part.startswith("[orange:") and part.endswith("]"):
            p_el.append(make_text_run(part[8:-1], preset, COLOR_ORANGE, bold=False))
        elif part.startswith("***") and part.endswith("***"):
            core_orange = part[3:-3].strip("*_")
            p_el.append(make_text_run(core_orange, preset, COLOR_ORANGE, bold=True, italic=True))
        elif part.startswith("**") and part.endswith("**"):
            core_orange = part[2:-2].strip("*_")
            p_el.append(make_text_run(core_orange, preset, COLOR_ORANGE, bold=True, italic=True))
        elif part.startswith("__") and part.endswith("__"):
            p_el.append(make_text_run(part[2:-2], preset, COLOR_BLACK, bold=True))
        elif part.startswith("~") and part.endswith("~"):
            p_el.append(make_text_run(part[1:-1], preset, default_color, bold=default_bold, vert="subscript"))
        elif part.startswith("^") and part.endswith("^"):
            p_el.append(make_text_run(part[1:-1], preset, default_color, bold=default_bold, vert="superscript"))
        else:
            p_el.append(make_text_run(part, preset, default_color, bold=default_bold))


def build_paragraph_el(line: str, preset: dict, assets_base: Path, register_image_fn, in_table: bool = False):
    """Build a <w:p> element from a single line of draft.md."""
    p = ET.Element(f"{{{NS['w']}}}p")
    pPr = ET.SubElement(p, f"{{{NS['w']}}}pPr")

    imgs, txt = split_md_images_and_text(line)
    if not in_table and txt.startswith("- "):
        txt = txt[2:]
        pStyle = ET.SubElement(pPr, f"{{{NS['w']}}}pStyle")
        pStyle.set(f"{{{NS['w']}}}val", "ListParagraph")
        numPr = ET.SubElement(pPr, f"{{{NS['w']}}}numPr")
        ilvl = ET.SubElement(numPr, f"{{{NS['w']}}}ilvl")
        ilvl.set(f"{{{NS['w']}}}val", "0")
        numId = ET.SubElement(numPr, f"{{{NS['w']}}}numId")
        # Use numId=15 from template (compact left=144 dxa, hanging=72 dxa list indent)
        numId.set(f"{{{NS['w']}}}val", "15")

    spacing = ET.SubElement(pPr, f"{{{NS['w']}}}spacing")
    if not in_table:
        spacing.set(f"{{{NS['w']}}}after", "0")
    spacing.set(f"{{{NS['w']}}}line", str(preset["line_dxa"]))
    spacing.set(f"{{{NS['w']}}}lineRule", "exact")
    pPr.append(make_rPr(preset))

    # Add image drawing runs first
    parsed_imgs = [parse_image_tag(tag, assets_base) for tag in imgs]
    parsed_imgs = [pi for pi in parsed_imgs if pi is not None]
    # If multiple inline images are on the same line, auto-scale widths if their sum exceeds COL_W_EMU
    inline_imgs = [pi for pi in parsed_imgs if pi["mode"] == "inline"]
    if len(inline_imgs) > 1:
        total_cx = sum(pi["cx"] for pi in inline_imgs)
        if total_cx > COL_W_EMU:
            ratio = float(COL_W_EMU) / float(total_cx)
            for pi in inline_imgs:
                pi["cx"] = int(pi["cx"] * ratio)
                pi["cy"] = int(pi["cy"] * ratio)

    for pi in parsed_imgs:
        rid, doc_pr_id = register_image_fn(pi["path"])
        p.append(make_drawing_run(pi, rid, doc_pr_id, preset))

    # Add text runs
    if txt.startswith("# "):
        append_inline_runs(p, txt[2:], preset, default_color=COLOR_BLACK, default_bold=True)
    elif txt.startswith("## "):
        body_part = txt[3:]
        if "::" in body_part:
            lead, rest = body_part.split("::", 1)
            p.append(make_text_run(lead, preset, COLOR_BLUE, bold=True))
            append_inline_runs(p, rest, preset, default_color=COLOR_BLACK, default_bold=False)
        else:
            append_inline_runs(p, body_part, preset, default_color=COLOR_BLUE, default_bold=True)
    else:
        append_inline_runs(p, txt, preset, default_color=COLOR_BLACK, default_bold=False)

    return p


def compute_table_col_widths(rows: list, explicit_cols: list = None) -> list:
    """Auto-proportion table column widths to sum to 3840 dxa (or use explicit_cols if provided)."""
    num_cols = max(len(r) for r in rows)
    if explicit_cols and len(explicit_cols) == num_cols:
        return explicit_cols
    max_lens = [1] * num_cols
    for r in rows:
        for i, cell in enumerate(r):
            clean = strip_md_formatting(cell)
            max_lens[i] = max(max_lens[i], len(clean))
    # Use dampened square-root / bounded weighting so narrow label columns get ~625-1075 dxa
    weights = [max(8.0, min(45.0, float(l) ** 0.75)) for l in max_lens]
    total_w = sum(weights)
    widths = [max(620, int(round(TABLE_TOTAL_W_DXA * (w / total_w)))) for w in weights]
    diff = TABLE_TOTAL_W_DXA - sum(widths)
    widths[-1] += diff
    return widths


def build_table_el(rows: list, preset: dict, assets_base: Path, register_image_fn, explicit_cols: list = None):
    """Build a compact <w:tbl> element with TableGrid styling summing to 3840 dxa."""
    tbl = ET.Element(f"{{{NS['w']}}}tbl")
    tblPr = ET.SubElement(tbl, f"{{{NS['w']}}}tblPr")
    tblStyle = ET.SubElement(tblPr, f"{{{NS['w']}}}tblStyle")
    tblStyle.set(f"{{{NS['w']}}}val", "TableGrid")
    tblW = ET.SubElement(tblPr, f"{{{NS['w']}}}tblW")
    tblW.set(f"{{{NS['w']}}}w", "0")
    tblW.set(f"{{{NS['w']}}}type", "auto")
    tblLook = ET.SubElement(tblPr, f"{{{NS['w']}}}tblLook", {
        f"{{{NS['w']}}}val": "04A0",
        f"{{{NS['w']}}}firstRow": "1",
        f"{{{NS['w']}}}lastRow": "0",
        f"{{{NS['w']}}}firstColumn": "1",
        f"{{{NS['w']}}}lastColumn": "0",
        f"{{{NS['w']}}}noHBand": "0",
        f"{{{NS['w']}}}noVBand": "1",
    })

    col_widths = compute_table_col_widths(rows, explicit_cols)
    tblGrid = ET.SubElement(tbl, f"{{{NS['w']}}}tblGrid")
    for cw in col_widths:
        gc = ET.SubElement(tblGrid, f"{{{NS['w']}}}gridCol")
        gc.set(f"{{{NS['w']}}}w", str(cw))

    for r_cells in rows:
        tr = ET.SubElement(tbl, f"{{{NS['w']}}}tr")
        for c_i in range(len(col_widths)):
            cell_md = r_cells[c_i] if c_i < len(r_cells) else ""
            tc = ET.SubElement(tr, f"{{{NS['w']}}}tc")
            tcPr = ET.SubElement(tc, f"{{{NS['w']}}}tcPr")
            tcW = ET.SubElement(tcPr, f"{{{NS['w']}}}tcW")
            tcW.set(f"{{{NS['w']}}}w", str(col_widths[c_i]))
            tcW.set(f"{{{NS['w']}}}type", "dxa")

            sub_paras = cell_md.split("<br>") if cell_md else [""]
            for sp in sub_paras:
                tc.append(build_paragraph_el(sp.strip(), preset, assets_base, register_image_fn, in_table=True))

    return tbl


def compile_draft_to_docx(draft_path: Path, output_docx_path: Path, template_docx_path: Path, lang: str = "auto", target_pages: int = 1) -> dict:
    """Compile draft.md + assets/ into a 4-column A4 Landscape .docx file."""
    md_text = draft_path.read_text(encoding="utf-8")
    md_text, _ = normalize_style_and_bullets(md_text)
    resolved_lang = detect_language(md_text, lang)
    preset = PRESETS[resolved_lang]
    assets_base = draft_path.parent

    # Inspect non-image relationship IDs in template first so we NEVER collide with existing rIds (e.g. rId24/rId25)
    with zipfile.ZipFile(template_docx_path, "r") as zin_rels:
        rels_xml_orig = zin_rels.read("word/_rels/document.xml.rels")
    rels_root_orig = ET.fromstring(rels_xml_orig)
    reserved_rids = set()
    for rel in list(rels_root_orig):
        if "image" in rel.attrib.get("Type", ""):
            rels_root_orig.remove(rel)
        else:
            reserved_rids.add(rel.attrib.get("Id", ""))

    doc_root = ET.Element(f"{{{NS['w']}}}document")
    body = ET.SubElement(doc_root, f"{{{NS['w']}}}body")

    image_registry = {}  # abs_path -> (rid, media_filename, Path)
    next_rid_num = 7
    next_doc_pr_id = 1

    def register_image(img_path: Path):
        nonlocal next_rid_num, next_doc_pr_id
        doc_pr_id = next_doc_pr_id
        next_doc_pr_id += 1
        key = str(img_path.resolve())
        if key in image_registry:
            return image_registry[key][0], doc_pr_id
        while f"rId{next_rid_num}" in reserved_rids:
            next_rid_num += 1
        rid = f"rId{next_rid_num}"
        reserved_rids.add(rid)
        next_rid_num += 1
        media_name = f"image{len(image_registry) + 1}{img_path.suffix.lower() or '.png'}"
        image_registry[key] = (rid, media_name, img_path)
        return rid, doc_pr_id

    raw_lines = md_text.splitlines()
    idx = 0
    curr_table_cols = None
    while idx < len(raw_lines):
        line = raw_lines[idx]
        stripped = line.strip()

        m_tcols = re.match(r"<!--\s*table-cols:\s*([0-9,]+)\s*-->", stripped)
        if m_tcols:
            curr_table_cols = [int(x) for x in m_tcols.group(1).split(",") if x.strip().isdigit()]
            idx += 1
            continue

        if stripped.startswith("<!--"):
            idx += 1
            continue

        if stripped.startswith("|") and stripped.endswith("|"):
            table_rows = []
            while idx < len(raw_lines) and raw_lines[idx].strip().startswith("|"):
                r_str = raw_lines[idx].strip()
                cells = [c.strip().replace("\\|", "|") for c in r_str.strip("|").split("|")]
                if not all(re.fullmatch(r"-+", c.replace(":", "")) for c in cells if c):
                    table_rows.append(cells)
                idx += 1
            if table_rows:
                body.append(build_table_el(table_rows, preset, assets_base, register_image, curr_table_cols))
            curr_table_cols = None
            continue

        body.append(build_paragraph_el(line, preset, assets_base, register_image))
        idx += 1

    # Add 4-Column A4 Landscape Section Properties (<w:sectPr>)
    sectPr = ET.SubElement(body, f"{{{NS['w']}}}sectPr")
    ET.SubElement(sectPr, f"{{{NS['w']}}}pgSz", {
        f"{{{NS['w']}}}w": str(PAGE_W_DXA),
        f"{{{NS['w']}}}h": str(PAGE_H_DXA),
        f"{{{NS['w']}}}orient": "landscape",
    })
    ET.SubElement(sectPr, f"{{{NS['w']}}}pgMar", {
        f"{{{NS['w']}}}top": str(MARGIN_DXA),
        f"{{{NS['w']}}}right": str(MARGIN_DXA),
        f"{{{NS['w']}}}bottom": str(MARGIN_DXA),
        f"{{{NS['w']}}}left": str(MARGIN_DXA),
        f"{{{NS['w']}}}header": "0",
        f"{{{NS['w']}}}footer": "0",
        f"{{{NS['w']}}}gutter": "0",
    })
    ET.SubElement(sectPr, f"{{{NS['w']}}}cols", {
        f"{{{NS['w']}}}num": str(COLS_NUM),
        f"{{{NS['w']}}}space": str(COL_SPACE_DXA),
    })
    ET.SubElement(sectPr, f"{{{NS['w']}}}docGrid", {
        f"{{{NS['w']}}}type": "lines",
        f"{{{NS['w']}}}linePitch": "312",
    })

    # Package into .docx using base styles/numbering/settings from template_docx_path
    output_docx_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(template_docx_path, "r") as zin:
        # Build clean OpenXML Relationships XML without ns0: prefix or duplicate rIds
        rel_lines = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        ]
        for rel in rels_root_orig:
            r_id = rel.attrib.get("Id", "")
            r_type = rel.attrib.get("Type", "")
            r_target = rel.attrib.get("Target", "")
            rel_lines.append(f'  <Relationship Id="{r_id}" Type="{r_type}" Target="{r_target}"/>')
        for _, (rid, media_name, _) in image_registry.items():
            rel_lines.append(
                f'  <Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{media_name}"/>'
            )
        rel_lines.append("</Relationships>")
        rels_bytes = "\n".join(rel_lines).encode("utf-8")

        with zipfile.ZipFile(output_docx_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml" or item.filename == "word/_rels/document.xml.rels":
                    continue
                if item.filename.startswith("word/media/"):
                    continue
                zout.writestr(item, zin.read(item.filename))

            doc_bytes = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(doc_root, encoding="utf-8")
            zout.writestr("word/document.xml", doc_bytes)
            zout.writestr("word/_rels/document.xml.rels", rels_bytes)

            for _, (_, media_name, img_p) in image_registry.items():
                if img_p.exists():
                    zout.writestr(f"word/media/{media_name}", img_p.read_bytes())

    est = estimate_markdown_lines(md_text, assets_base, resolved_lang, target_pages)
    return {
        "output_docx": str(output_docx_path.resolve()),
        "embedded_images": len(image_registry),
        "estimate": est,
    }


# ============================================================================
# 7. VERIFY (.docx Structural, Page-Fit, Image, Table & Color Audit)
# ============================================================================

def verify_docx(docx_path: Path, expected_pages: int = 1, expected_images: int = None, expected_tables: int = None) -> dict:
    """Verify a generated .docx cheat sheet against all template and OpenXML integrity constraints."""
    with zipfile.ZipFile(docx_path, "r") as z:
        doc_xml = z.read("word/document.xml")
        rels_xml = z.read("word/_rels/document.xml.rels")
        namelist = set(z.namelist())
        media_files = [f for f in namelist if f.startswith("word/media/")]

    # Validate word/_rels/document.xml.rels integrity (no duplicate Id attributes, valid default namespace)
    rels_root = ET.fromstring(rels_xml)
    rel_ids = [r.attrib.get("Id", "") for r in rels_root]
    unique_rel_ids = len(rel_ids) == len(set(rel_ids))
    rel_map = {r.attrib.get("Id", ""): r.attrib.get("Target", "") for r in rels_root}

    root = ET.fromstring(doc_xml)
    body = root.find("w:body", NS)
    sectPr = body.find("w:sectPr", NS)
    pgSz = sectPr.find("w:pgSz", NS) if sectPr is not None else None
    cols = sectPr.find("w:cols", NS) if sectPr is not None else None

    orient = pgSz.attrib.get(f"{{{NS['w']}}}orient") if pgSz is not None else ""
    col_num = int(cols.attrib.get(f"{{{NS['w']}}}num", "0")) if cols is not None else 0

    tables = body.findall("w:tbl", NS)
    drawings = body.findall(".//w:drawing", NS)
    colors_used = set(
        c.attrib.get(f"{{{NS['w']}}}val")
        for c in body.findall(".//w:color", NS)
    )
    underlines_count = len(body.findall(".//w:u", NS))

    # Check bullet paragraph ratio (MGT4270 sample is 3/160 = 1.9%; max allowed is 8.0%)
    body_paras = [p for p in body.findall("w:p", NS) if "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()]
    bullet_paras = 0
    for p in body_paras:
        pPr = p.find("w:pPr", NS)
        if pPr is not None:
            pStyle_el = pPr.find("w:pStyle", NS)
            pStyle_val = pStyle_el.attrib.get(f"{{{NS['w']}}}val", "") if pStyle_el is not None else ""
            if pPr.find("w:numPr", NS) is not None or pStyle_val == "ListParagraph":
                bullet_paras += 1
    bullet_ratio = bullet_paras / float(max(1, len(body_paras)))

    # Check that all Orange (#E97132) Bold runs are bound with Italics (<w:i/>), matching MGT4270 100%
    orange_bold_italic_runs = 0
    orange_bold_non_italic_runs = 0
    for r in body.findall(".//w:r", NS):
        rPr = r.find("w:rPr", NS)
        if rPr is None:
            continue
        r_txt = "".join(t.text or "" for t in r.findall("w:t", NS)).strip()
        if not r_txt:
            continue
        c_el = rPr.find("w:color", NS)
        c_val = c_el.attrib.get(f"{{{NS['w']}}}val", "") if c_el is not None else ""
        if c_val == COLOR_ORANGE and rPr.find("w:b", NS) is not None:
            if rPr.find("w:i", NS) is not None:
                orange_bold_italic_runs += 1
            else:
                orange_bold_non_italic_runs += 1

    # Verify all drawing r:embed references resolve to valid media files
    all_blips_resolve = True
    for blip in body.findall(".//a:blip", NS):
        rid = blip.attrib.get(f"{{{NS['r']}}}embed", "")
        target = rel_map.get(rid, "")
        if not target or f"word/{target}" not in namelist:
            all_blips_resolve = False

    # Verify no leftover raw Markdown syntax in rendered <w:t> text
    full_rendered_text = "".join(t.text or "" for t in body.findall(".//w:t", NS))
    leftover_md = bool(re.search(r"(\*\*|\+\+|__|\[blue-b:|\[orange:)", full_rendered_text))

    # Check image widths fit within column width (2,444,750 EMU)
    oversized_images = 0
    for d in drawings:
        ext = d.find(".//wp:extent", NS)
        if ext is not None:
            cx = int(ext.attrib.get("cx", "0"))
            if cx > COL_W_EMU + 5000:
                oversized_images += 1

    # Check table widths sum to ~3840 dxa
    table_widths_ok = True
    for tbl in tables:
        gcols = [int(c.attrib.get(f"{{{NS['w']}}}w", "0")) for c in tbl.findall("w:tblGrid/w:gridCol", NS)]
        if gcols and abs(sum(gcols) - TABLE_TOTAL_W_DXA) > 20:
            table_widths_ok = False

    # Extract temporary markdown in system temp dir to run physics line-fit model without touching input folder
    tmp_dir = Path(tempfile.mkdtemp(prefix="cheatsheet_verify_"))
    extract_docx_to_draft(docx_path, tmp_dir)
    est = estimate_markdown_lines((tmp_dir / "draft.md").read_text(encoding="utf-8"), tmp_dir, "auto", expected_pages)
    shutil.rmtree(tmp_dir, ignore_errors=True)

    checks = {
        "openxml_rels_valid": unique_rel_ids and all_blips_resolve,
        "no_unparsed_md_markers": not leftover_md,
        "is_a4_landscape": orient == "landscape",
        "is_4_columns": col_num == 4,
        "has_3_color_hierarchy": {COLOR_BLACK, COLOR_BLUE, COLOR_ORANGE}.issubset(colors_used),
        "orange_bound_with_italic": (orange_bold_non_italic_runs == 0) and (orange_bold_italic_runs > 0),
        "orange_selective_vs_blue_underline": underlines_count >= max(5, int((orange_bold_italic_runs + orange_bold_non_italic_runs) * 0.4)),
        "bullet_ratio_within_limit": bullet_ratio <= 0.08,
        "has_underlined_emphasis": underlines_count >= 5,
        "no_oversized_images": oversized_images == 0,
        "table_widths_fit_column": table_widths_ok,
        "fits_page_budget": est["estimated_pages"] <= expected_pages + 0.03,
        "image_count_matches": (expected_images is None) or (len(drawings) == expected_images),
        "table_count_matches": (expected_tables is None) or (len(tables) == expected_tables),
    }

    return {
        "docx_path": str(docx_path),
        "all_passed": all(checks.values()),
        "checks": checks,
        "metrics": {
            "media_files_count": len(media_files),
            "drawing_nodes_count": len(drawings),
            "tables_count": len(tables),
            "body_paragraphs_count": len(body_paras),
            "bullet_paragraphs_count": bullet_paras,
            "bullet_ratio_pct": round(bullet_ratio * 100.0, 1),
            "orange_bold_italic_runs": orange_bold_italic_runs,
            "orange_bold_non_italic_runs": orange_bold_non_italic_runs,
            "underlines_count": underlines_count,
            "total_rendered_chars": len(full_rendered_text),
            "colors_used": sorted(list(colors_used)),
            "estimated_lines": est["total_lines"],
            "estimated_pages": est["estimated_pages"],
        },
    }


# ============================================================================
# CLI Entrypoint
# ============================================================================

DEFAULT_TEMPLATE = Path(__file__).resolve().parent.parent / "assets" / "template.docx"


def main():
    parser = argparse.ArgumentParser(description="Exam Cheat Sheet Universal Builder Engine")
    sub = parser.add_subparsers(dest="cmd", required=True)

    # 1. extract-docx
    p_ext = sub.add_parser("extract-docx", help="Extract rough or existing .docx into draft.md + assets/")
    p_ext.add_argument("docx", type=Path, help="Input .docx path")
    p_ext.add_argument("-o", "--out-dir", type=Path, required=True, help="Output directory for draft.md and assets/")

    # 2. ingest-folder
    p_ing = sub.add_parser("ingest-folder", help="Combine text.md and external loose images into draft.md + assets/")
    p_ing.add_argument("--text", type=Path, required=True, help="Input text.md path")
    p_ing.add_argument("--images-dir", type=Path, required=True, help="Directory of loose images")
    p_ing.add_argument("-o", "--out-dir", type=Path, required=True, help="Output directory")
    p_ing.add_argument("--image-map", type=Path, default=None, help="Optional JSON mapping file")

    # 3. patch-chat
    p_pat = sub.add_parser("patch-chat", help="Apply conversational updates, removals, and abbreviations to draft.md")
    p_pat.add_argument("draft", type=Path, help="Path to draft.md")
    p_pat.add_argument("--patch-json", type=Path, required=True, help="JSON patch specification")

    # 4. estimate
    p_est = sub.add_parser("estimate", help="Run two-stage page/column/line length estimation on draft.md")
    p_est.add_argument("draft", type=Path, help="Path to draft.md")
    p_est.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_est.add_argument("--pages", type=int, default=1)

    # 5. condense
    p_con = sub.add_parser("condense", help="Apply Pass-1 tightening and Tier-2 abbreviations to draft.md")
    p_con.add_argument("draft", type=Path, help="Input draft.md")
    p_con.add_argument("-o", "--out", type=Path, default=None, help="Output condensed draft.md (default: overwrite)")
    p_con.add_argument("--apply-default-tier2", action="store_true", help="Apply standard Tier-2 abbreviations")
    p_con.add_argument("--abbr-json", type=Path, default=None, help="Custom JSON dictionary of Tier-2 abbreviations")

    # 6. build
    p_bld = sub.add_parser("build", help="Compile draft.md + assets/ into 4-column A4 Landscape .docx")
    p_bld.add_argument("draft", type=Path, help="Input draft.md")
    p_bld.add_argument("-o", "--out-docx", type=Path, required=True, help="Output .docx file path")
    p_bld.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="Reference .docx for base styles")
    p_bld.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_bld.add_argument("--pages", type=int, default=1)

    # 7. verify
    p_ver = sub.add_parser("verify", help="Verify generated .docx structure, page fit, images, and tables")
    p_ver.add_argument("docx", type=Path, help="Path to generated .docx")
    p_ver.add_argument("--pages", type=int, default=1)
    p_ver.add_argument("--expected-images", type=int, default=None)
    p_ver.add_argument("--expected-tables", type=int, default=None)

    args = parser.parse_args()

    if args.cmd == "extract-docx":
        res = extract_docx_to_draft(args.docx, args.out_dir)
        print(json.dumps(res, indent=2))
    elif args.cmd == "ingest-folder":
        res = ingest_folder_to_draft(args.text, args.images_dir, args.out_dir, args.image_map)
        print(json.dumps(res, indent=2))
    elif args.cmd == "patch-chat":
        spec = json.loads(args.patch_json.read_text(encoding="utf-8"))
        res = apply_chat_patch(args.draft, spec)
        print(json.dumps(res, indent=2))
    elif args.cmd == "estimate":
        res = run_two_stage_estimate(args.draft, args.lang, args.pages)
        print(json.dumps(res, indent=2))
    elif args.cmd == "condense":
        md = args.draft.read_text(encoding="utf-8")
        md, p1_cnt = apply_pass1_light_condense(md)
        t2_cnt = 0
        if args.apply_default_tier2:
            md, c = apply_abbreviations_to_md(md, DEFAULT_TIER2_ABBRS)
            t2_cnt += c
        if args.abbr_json and args.abbr_json.exists():
            custom_map = json.loads(args.abbr_json.read_text(encoding="utf-8"))
            md, c = apply_abbreviations_to_md(md, custom_map)
            t2_cnt += c
        out_p = args.out or args.draft
        out_p.write_text(md, encoding="utf-8")
        est = estimate_markdown_lines(md, out_p.parent, "auto", 1)
        print(json.dumps({
            "output_draft": str(out_p),
            "pass1_phrases_tightened": p1_cnt,
            "tier2_abbreviations_applied": t2_cnt,
            "post_condense_estimate": est,
        }, indent=2))
    elif args.cmd == "build":
        res = compile_draft_to_docx(args.draft, args.out_docx, args.template, args.lang, args.pages)
        print(json.dumps(res, indent=2))
    elif args.cmd == "verify":
        res = verify_docx(args.docx, args.pages, args.expected_images, args.expected_tables)
        print(json.dumps(res, indent=2))
        if not res["all_passed"]:
            sys.exit(1)


if __name__ == "__main__":
    main()
