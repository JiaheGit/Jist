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
7. verify        : Validate generated .docx structure, page fit, image bounds, tables; warn on over-highlighting
7b. restyle-docx : Highlight-only edit of a finished .docx (titles, clear/mark highlights; text untouched)
8. render        : Measure real page count / fill by laying the .docx out in Microsoft Word (macOS)
   export-pdf    : Export the .docx to PDF through Microsoft Word (macOS), to look at the real layout
9. outline / reorder / redundancy : structure review (section order, AI notes, repeated content)
10. math-scan / transcribe-check  : LaTeX formulas ($...$ -> native Word equations) and picture-vs-typed space check
    redraw-check                    : hand-drawn sketch vs the clean redraw (label size, lines, side-by-side review page)
11. trim-images  : crop blank margins off screenshots (content keeps its printed size)
12. image-check / split-image : measure the text in pictures, flag the ones that need a decision, size them to
                   the narrowest readable width, cut text off a drawing
13. log-question / question-gate : record questions asked to the user and their answers; build refuses to run
                   until enough specific questions were answered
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
import time
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from latex_omml import (M_NS, latex_to_omml, omml_to_latex, measure_latex, compact_latex, latex_plain_text,
                        normalize_math_delimiters, wrap_bare_latex, find_bare_latex)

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
    "m": M_NS,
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
        "chars_per_full_line": 42.0, # Weighted CJK char units (1 CJK = 1.0, 1 Latin = ZH_LATIN_WEIGHT)
        "lines_per_col": USABLE_H_DXA / 120.0,  # 91.65 lines/col -> 366.6 lines/page
    },
}

# Width of one Latin character in CJK units, taken from the English calibration at the same font size
# (78 chars/line at 6pt vs 42 CJK units/line at 5pt -> 0.449). The old fixed 0.52 overcounted Latin-heavy
# mixed sheets: a 91%-Latin CN/EN sheet measured 1.532 pages in Word was estimated at 1.70.
ZH_LATIN_WEIGHT = (PRESETS["zh"]["chars_per_full_line"] * int(PRESETS["zh"]["sz_half_pt"])) / \
    (PRESETS["en"]["chars_per_full_line"] * int(PRESETS["en"]["sz_half_pt"]))

# Colors
# Hidden credit in every built sheet: Word shows it as the file's "Comments" property (File > Info); nothing prints
CREDIT_TEXT = "Made with Jist (exam cheat sheet builder) by Jiahe · https://github.com/JiaheGit/Jist"

COLOR_BLACK = "000000"
COLOR_BLUE = "215E99"
COLOR_BLUE_ALT = "156082"
COLOR_ORANGE = "E97132"
COLOR_WHITE = "FFFFFF"
COLOR_TEAL = "3C898A"         # class-title banner fill (colour sheet)
COLOR_MONO_FILL = "D9D9D9"    # class-title banner fill on a black-and-white print: light grey behind black text

# House colour scheme, by role. It stays the default; a style.json (only written when the user explicitly
# asks for a different look, e.g. "titles in 156082, no underlines") overrides individual role fields.
#   class_title: # class / module titles, printed as a banner (text on a shaded fill)
#   heading    : ## concept headers, ## Lead:: inline headers, [blue-b:...]
#   key_phrase : ++...++ exam takeaways (++**...**++ adds bold)
#   concept    : ***...*** / **...** named mini-concepts
#   label      : black bold lead labels (__Model:__); also what a cleared concept becomes in restyle-docx
DEFAULT_STYLE = {
    "class_title": {"color": COLOR_WHITE, "bold": True, "italic": False, "underline": False, "fill": COLOR_TEAL},
    "heading": {"color": COLOR_BLUE, "bold": True, "italic": False, "underline": False},
    "key_phrase": {"color": COLOR_BLUE, "bold": False, "italic": False, "underline": True},
    "concept": {"color": COLOR_ORANGE, "bold": True, "italic": True, "underline": False},
    "label": {"color": COLOR_BLACK, "bold": True, "italic": False, "underline": False},
    "plain": {"color": COLOR_BLACK, "bold": False, "italic": False, "underline": False},
}
STYLE = json.loads(json.dumps(DEFAULT_STYLE))


def load_style_profile(path=None, mono: bool = False) -> dict:
    """Merge a user style.json onto DEFAULT_STYLE and make it the active STYLE.

    A role may be given as a partial dict ({"color": "156082"}) or as "off" (renders as plain black).
    mono=True (black-and-white print) then sets every role's colour to black; bold/italic/underline stay, so the
    roles remain distinguishable on paper. Pictures are not changed.
    """
    global STYLE
    style = json.loads(json.dumps(DEFAULT_STYLE))
    if path and Path(path).exists():
        user = json.loads(Path(path).read_text(encoding="utf-8"))
        for role, spec in user.items():
            if role not in style:
                continue
            if spec == "off":
                style[role] = dict(DEFAULT_STYLE["plain"])
            elif isinstance(spec, dict):
                for k, v in spec.items():
                    if k in ("color", "fill"):
                        # "fill": null / "" / "none" removes the banner shading
                        style[role][k] = v.upper().lstrip("#") if v and str(v).lower() != "none" else ""
                    else:
                        style[role][k] = bool(v)
    if mono:
        for spec in style.values():
            spec["color"] = COLOR_BLACK
            # A dark fill under black text would be unreadable; a light grey band keeps the banner on paper
            if spec.get("fill"):
                spec["fill"] = COLOR_MONO_FILL
    STYLE = style
    return style


def _role_style(role: str, **extra) -> dict:
    s = dict(STYLE[role])
    s.update(extra)
    return s

# Tier-1 Safe Universal Replacements (Lossless)
TIER1_VERBOSE_PHRASES = [
    (r"\bIt is important to note that\s+", ""),
    (r"\bit is important to note that\s+", ""),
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
    (r"\bVersus\b", "Vs."),
    # "≈" not "~": a bare "~" collides with the ~subscript~ syntax ("~5 and ~10" became a subscript).
    (r"\bapproximately\b", "≈"),
    # Only rewrite comparisons with a number right after them; "no less than" / "less than ideal" are not symbols.
    (r"(?<!no )(?<!not )\bgreater than (?=[-+$€£¥]?\d)", "> "),
    (r"(?<!no )(?<!not )\bless than (?=[-+$€£¥]?\d)", "< "),
    (r"\b leads to a significant increase in\b", " significantly increases"),
]

# Built-in Tier-2 candidates. They originate from one supply-chain course and simply never match in other
# subjects; course-independent candidates come from discover_defined_abbreviations() on the user's draft.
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
    "Moving Averages": "MA",
    "Weighted Moving Averages": "WMA",
    "Critical Ratio": "CR",
    "Baltic Dry Index": "BDI",
    "Stock Keeping Unit": "SKU",
    "Hong Kong": "HK",
    "Guangzhou": "GZ",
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


def _printed_text(md_text: str) -> str:
    """The characters draft.md will actually print: no markers, image tags, comments or table separators.

    Counting markers made the language flip: adding highlights (++, ***) to a mixed CN/EN draft lowered its
    CJK share from 8.6% to 7.8% and switched the whole estimate to the English preset.
    """
    out = []
    for line in md_text.splitlines():
        s = line.strip()
        if not s or s.startswith("<!--") or re.fullmatch(r"\|[\s:|-]*\|", s):
            continue
        _, txt = split_md_images_and_text(line)
        out.append(strip_md_formatting(txt))
    return "\n".join(out)


def detect_language(text: str, explicit_lang: str = "auto") -> str:
    if explicit_lang in ("en", "zh"):
        return explicit_lang
    printed = _printed_text(text)
    cjk_count = len(re.findall(r"[\u4e00-\u9fff]", printed))
    return "zh" if cjk_count > max(30, len(printed) * 0.08) else "en"


def effective_char_len(text: str, lang: str) -> float:
    """Calculate effective character count for line-wrapping estimation."""
    if lang == "zh":
        cjk = len(re.findall(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]", text))
        non_cjk = len(text) - cjk
        return cjk * 1.0 + non_cjk * ZH_LATIN_WEIGHT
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
            # An identifier-like run ("__init__"-shaped) would read back as literal text, so use [b:...]
            if re.fullmatch(r"[a-z0-9_]+", core):
                return f"{lead}[b:{core}]{trail}"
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


# Run containers whose text is visible in Word (hyperlinks, tracked insertions, content controls, fields).
# w:del / w:moveFrom (tracked deletions) are deliberately not listed so deleted text is not extracted.
_RUN_CONTAINER_TAGS = {"hyperlink", "ins", "moveTo", "smartTag", "sdt", "sdtContent", "fldSimple", "customXml"}


def _iter_paragraph_runs(p_el):
    """Yield every visible <w:r> of a paragraph, including runs nested in hyperlinks / tracked insertions."""
    for child in p_el:
        ctag = child.tag.split("}")[-1]
        if ctag == "r" or (ctag == "oMath" and child.tag.startswith(f"{{{M_NS}}}")):
            yield child
        elif ctag == "oMathPara":
            yield from (c for c in child if c.tag == f"{{{M_NS}}}oMath")
        elif ctag in _RUN_CONTAINER_TAGS:
            yield from _iter_paragraph_runs(child)


def _heading_level_from_style(p_style: str) -> int:
    """Map Word paragraph style IDs (Title, Heading1, heading 2, CN-localized '1'/'2') to a heading level."""
    if not p_style:
        return 0
    if p_style.lower() == "title":
        return 1
    m = re.fullmatch(r"(?i)heading\s*(\d)|(\d)", p_style)
    if m:
        return int(m.group(1) or m.group(2))
    return 0


def _clamp_to_column(cx: int, cy: int) -> tuple:
    """Scale an image down proportionally so it never exceeds one cheat-sheet column width."""
    if cx > COL_W_EMU:
        cy = int(cy * COL_W_EMU / float(cx))
        cx = COL_W_EMU
    return cx, cy


def _source_column_width_emu(sectPr) -> int:
    """Compute the text-column width of the source .docx from its page size, margins and column settings."""
    if sectPr is None:
        return COL_W_EMU
    pgSz = sectPr.find("w:pgSz", NS)
    pgMar = sectPr.find("w:pgMar", NS)
    cols_el = sectPr.find("w:cols", NS)
    w_attr = f"{{{NS['w']}}}"
    page_w = int(pgSz.attrib.get(f"{w_attr}w", "11906")) if pgSz is not None else 11906
    left = int(pgMar.attrib.get(f"{w_attr}left", "1440")) if pgMar is not None else 1440
    right = int(pgMar.attrib.get(f"{w_attr}right", "1440")) if pgMar is not None else 1440
    num = int(cols_el.attrib.get(f"{w_attr}num", "1")) if cols_el is not None else 1
    space = int(cols_el.attrib.get(f"{w_attr}space", "720")) if cols_el is not None else 720
    num = max(1, num)
    col_w_dxa = (page_w - left - right - (num - 1) * space) / float(num)
    return max(COL_W_EMU // 4, int(col_w_dxa * 635))


def extract_paragraph_md_and_images(p_el, rid_map, assets_rel_dir: str, source_col_w_emu: int, in_table: bool = False):
    """Extract Markdown text + image tags from a <w:p> element."""
    pPr = p_el.find("w:pPr", NS)
    pStyle_el = pPr.find("w:pStyle", NS) if pPr is not None else None
    pStyle = pStyle_el.attrib.get(f"{{{NS['w']}}}val", "") if pStyle_el is not None else ""
    numPr = pPr.find("w:numPr", NS) if pPr is not None else None

    img_tags = []
    run_chunks = []
    raw_text_parts = []  # the characters the user typed, before any formatting -> Markdown conversion

    for child in _iter_paragraph_runs(p_el):
        if child.tag == f"{{{M_NS}}}oMath":
            # Word equations come back as $LaTeX$ so they rebuild as native equations
            latex = omml_to_latex(child)
            if latex:
                # \x02 / \x03 mark the formula edges; they become a space only where the $ would otherwise
                # touch a word or digit (a "$" glued to a letter is not parsed as math)
                run_chunks.append(f"\x02${latex}$\x03")
            continue
        rPr = child.find("w:rPr", NS)
        b = rPr is not None and rPr.find("w:b", NS) is not None
        i = rPr is not None and rPr.find("w:i", NS) is not None
        u = rPr is not None and rPr.find("w:u", NS) is not None
        c_el = rPr.find("w:color", NS) if rPr is not None else None
        color = c_el.attrib.get(f"{{{NS['w']}}}val", COLOR_BLACK) if c_el is not None else COLOR_BLACK
        va_el = rPr.find("w:vertAlign", NS) if rPr is not None else None
        vert = va_el.attrib.get(f"{{{NS['w']}}}val", "") if va_el is not None else ""

        # Check drawings inside run (including Word 2010+ mc:AlternateContent wrappers)
        for d in child.iter(f"{{{NS['w']}}}drawing"):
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
                cx, cy = _clamp_to_column(cx, cy)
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
                cx, cy = _clamp_to_column(cx, cy)
                img_tags.append(f"![]({img_path_str}#inline:cx={cx},cy={cy})")

        # w:br / w:tab become spaces so "Line one<br/>Line two" never fuses into "Line oneLine two"
        t_parts = []
        for node in child:
            ntag = node.tag.split("}")[-1]
            if ntag == "t":
                t_parts.append(node.text or "")
            elif ntag in ("br", "tab", "cr"):
                t_parts.append(" ")
        t_text = "".join(t_parts)
        raw_text_parts.append(t_text)
        if t_text:
            run_chunks.append(format_run_to_md(t_text, color, b, i, u, vert))

    joined = "".join(run_chunks)
    joined = re.sub(r"\x03(?=[\w$])", " ", re.sub(r"(?<=[\w$])\x02", " ", joined)).replace("\x02", "").replace("\x03", "")
    md_text = merge_adjacent_markers(joined)
    heading_level = _heading_level_from_style(pStyle)
    # A paragraph the user TYPED as "# ..." / "## ..." (not a Word heading style) is a note to the AI about
    # its section: kept as a hidden comment, never printed. "#" = the whole section, "##" = this sub-topic.
    # Only literally typed "#" counts: format_run_to_md also emits "#"/"##" for bold/blue heading runs.
    typed = "".join(raw_text_parts).strip() if not in_table and not heading_level else ""
    m_note = re.match(r"^(#{1,6})\s*(.*)$", typed, re.S)
    if m_note and m_note.group(2).strip():
        scope = "section" if len(m_note.group(1)) == 1 else "subsection"
        note = m_note.group(2).strip().replace("--", "\u2013")
        note_line = f"<!-- ai-note ({scope}): {note} -->"
        return f"{' '.join(img_tags)}\n{note_line}" if img_tags else note_line
    if not in_table and heading_level and md_text.strip() and not md_text.lstrip().startswith("#"):
        md_text = ("# " if heading_level == 1 else "## ") + md_text.strip()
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
    # Skip externally linked images (TargetMode="External"): there is no local file to embed
    rid_map = {
        rel.attrib.get("Id"): rel.attrib.get("Target")
        for rel in rels_root
        if rel.attrib.get("TargetMode") != "External"
    }
    root = ET.fromstring(doc_xml)
    body = root.find("w:body", NS)

    # Measure the source column width so images keep their relative width when rescaled into a 6.8 cm column
    sectPr = body.find("w:sectPr", NS)
    source_cols = 1
    if sectPr is not None and sectPr.find("w:cols", NS) is not None:
        source_cols = int(sectPr.find("w:cols", NS).attrib.get(f"{{{NS['w']}}}num", "1"))
    source_col_w_emu = _source_column_width_emu(sectPr)

    lines_out = []
    table_count = 0
    image_count = len(media_files)

    # Where each draft line came from in the Word file, so questions can point the user to it (`locate`).
    # Page numbers come from the page breaks Word saved with the file (w:lastRenderedPageBreak), so they
    # match what the user saw when they last saved it; a file never laid out by Word only has manual breaks.
    has_rendered_breaks = any(True for _ in body.iter(f"{{{NS['w']}}}lastRenderedPageBreak"))
    page = 1
    heading = ""
    para_no = 0
    picture_no = 0
    map_entries, map_images = [], {}

    def _page_breaks(el) -> int:
        n = sum(1 for _ in el.iter(f"{{{NS['w']}}}lastRenderedPageBreak"))
        if not has_rendered_breaks:
            n += sum(1 for br in el.iter(f"{{{NS['w']}}}br") if br.attrib.get(f"{{{NS['w']}}}type") == "page")
        return n

    def _record(md_text: str, el, **extra):
        nonlocal heading, picture_no
        first_line = sum(l.count("\n") + 1 for l in lines_out) + 1
        if md_text.lstrip().startswith("#"):
            heading = strip_md_formatting(md_text.strip().lstrip("#").strip())
        if el.tag == f"{{{NS['w']}}}tr":
            # Word's search does not run across cells, so search for one cell's text
            cells = [re.sub(r"\s+", " ", "".join(t.text or "" for t in tc.iter(f"{{{NS['w']}}}t"))).strip()
                     for tc in el.findall("w:tc", NS)]
            plain = " | ".join(cells)
            search_for = _search_phrase(next((c for c in cells if c), ""))
        else:
            plain = re.sub(r"\s+", " ", "".join(t.text or "" for t in el.iter(f"{{{NS['w']}}}t"))).strip()
            search_for = _search_phrase(plain)
        entry = {"draft_line": first_line, "paragraph": para_no,
                 "page": page if (has_rendered_breaks or page > 1) else None, "heading": heading, "text": plain[:300],
                 "search_for": search_for}
        entry.update(extra)
        map_entries.append(entry)
        for name in re.findall(r"assets/([^)#\s]+)", md_text):
            if f"assets/{name}" not in map_images:
                picture_no += 1
                map_images[f"assets/{name}"] = {"picture_no": picture_no, "draft_line": first_line,
                                                "paragraph": para_no, "page": entry["page"], "heading": heading,
                                                "text_near": plain[:120]}

    for child in body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            para_no += 1
            md_line = extract_paragraph_md_and_images(child, rid_map, "assets", source_col_w_emu)
            _record(md_line, child)
            lines_out.append(md_line)
            page += _page_breaks(child)
        elif tag == "tbl":
            table_count += 1
            cols = [
                c.attrib.get(f"{{{NS['w']}}}w", "1920")
                for c in child.findall("w:tblGrid/w:gridCol", NS)
            ]
            tblpPr = child.find("w:tblPr/w:tblpPr", NS)
            if tblpPr is not None:
                side = "left" if tblpPr.attrib.get(f"{{{NS['w']}}}tblpXSpec") == "left" else "right"
                lines_out.append(f"<!-- table-float: {side} {sum(int(c) for c in cols if str(c).isdigit())} -->")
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
                row_md = "| " + " | ".join(cells_md) + " |"
                _record(row_md, row, table=table_count, row=r_idx + 1)
                lines_out.append(row_md)
                if r_idx == 0:
                    lines_out.append("| " + " | ".join(["---"] * len(cells_md)) + " |")
            page += _page_breaks(child)

    draft_path = output_dir / "draft.md"
    draft_path.write_text("\n".join(lines_out) + "\n", encoding="utf-8")
    write_source_map(output_dir, {"kind": "docx", "source": str(Path(docx_path).resolve()),
                                  "pages_known": has_rendered_breaks, "paragraphs": para_no,
                                  "entries": map_entries, "images": map_images})
    return {
        "draft_path": str(draft_path),
        "assets_dir": str(assets_dir),
        "extracted_images": image_count,
        "extracted_tables": table_count,
        "source_columns": source_cols,
        "ai_notes": [l for ln in lines_out for l in ln.split("\n") if l.startswith("<!-- ai-note")],
    }


# ============================================================================
# 2. INGEST-FOLDER (Situation 2: text.md + loose_images/ -> draft.md + assets/)
# ============================================================================

def classify_image_for_manifest(img_path: Path) -> dict:
    """Return pixel dimensions, aspect ratio, and recommended shorthand spec for a loose image."""
    w_px, h_px = get_image_dimensions(img_path)
    aspect = round(float(h_px) / float(max(1, w_px)), 3)
    if aspect < 0.25:
        shape = "wide_formula_strip"
        suggested_spec = "right-42"
    elif w_px >= 1000 and aspect >= 0.35:
        shape = "wide_diagram"
        suggested_spec = "full"
    elif aspect >= 0.75:
        shape = "square_or_tall_chart"
        suggested_spec = "right-32"
    else:
        shape = "compact_figure"
        suggested_spec = "right-38"
    return {
        "image": img_path.name,
        "asset_path": f"assets/{img_path.name}",
        "width_px": w_px,
        "height_px": h_px,
        "aspect_ratio": aspect,
        "shape": shape,
        "suggested_spec": suggested_spec,
    }


def safe_asset_name(name: str) -> str:
    """Return a filename that is safe inside ![](assets/<name>#spec): no spaces, parentheses, brackets or '#'.
    e.g. 'Screenshot 2026-10-22 at 10.15 (1).png' -> 'Screenshot_2026-10-22_at_10.15_1.png'."""
    stem, suffix = os.path.splitext(name)
    stem = re.sub(r"[\s()\[\]#]+", "_", stem).strip("_") or "image"
    return f"{stem}{suffix.lower()}"


def _build_tags_from_map_entry(entry: dict, name_map: dict = None) -> str:
    """Convert an image-map entry into one or more Markdown image tags ![](assets/name#spec)."""
    name_map = name_map or {}
    default_spec = entry.get("spec", "right-38")
    pairs = []
    if "images" in entry and isinstance(entry["images"], list):
        for item in entry["images"]:
            if isinstance(item, dict):
                pairs.append((item["image"], item.get("spec", default_spec)))
            else:
                pairs.append((item, default_spec))
    elif "image" in entry:
        img_val = entry["image"]
        for im_name in (img_val if isinstance(img_val, list) else [img_val]):
            pairs.append((im_name, default_spec))
    return " ".join(f"![](assets/{name_map.get(n, safe_asset_name(n))}#{s})" for n, s in pairs)


def _find_matching_line(lines: list, pattern: str) -> int:
    """Find the first body line matching `pattern`: literal (case-insensitive) first, then as a regex.
    Literal-first matters because natural anchors like 'Critical Ratio (CR)' are not valid literal regexes.
    Table rows and comments are skipped so an image tag never breaks a Markdown table."""
    candidates = [
        (idx, line, strip_md_formatting(line))
        for idx, line in enumerate(lines)
        if not line.strip().startswith(("|", "<!--"))
    ]
    needle = pattern.lower()
    for idx, line, clean in candidates:
        if needle in line.lower() or needle in clean.lower():
            return idx
    try:
        rx = re.compile(pattern, re.IGNORECASE)
    except re.error:
        return -1
    for idx, line, clean in candidates:
        if rx.search(line) or rx.search(clean):
            return idx
    return -1


def ingest_folder_to_draft(text_md_path: Path, images_dir: Path, output_dir: Path, image_map_path: Path = None) -> dict:
    """
    Combine text.md + external loose_images/ into draft.md + assets/.
    - Copies all images into assets/ and returns an image manifest with dimensions & suggested specs.
    - When --image-map is provided, supports both attaching to existing lines ("position": "prepend"|"append")
      and inserting new standalone or text-bearing lines ("position": "insert_after"|"insert_before"|"append_eof",
      with optional "text" and single "image" or multi-image "images" list).
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = output_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    lines = text_md_path.read_text(encoding="utf-8").splitlines()
    img_files = sorted(
        [p for p in images_dir.iterdir() if p.suffix.lower() in (".png", ".jpg", ".jpeg")]
    )

    manifest = []
    name_map = {}  # original filename -> safe asset filename
    for p in img_files:
        safe_name = safe_asset_name(p.name)
        name_map[p.name] = safe_name
        shutil.copy2(p, assets_dir / safe_name)
        item = classify_image_for_manifest(p)
        item["asset_path"] = f"assets/{safe_name}"
        manifest.append(item)

    placed_count = 0
    unmatched_mappings = []

    if image_map_path and image_map_path.exists():
        mappings = json.loads(image_map_path.read_text(encoding="utf-8"))
        for m in mappings:
            tag_str = _build_tags_from_map_entry(m, name_map)
            if not tag_str:
                continue
            n_imgs_in_entry = len(re.findall(r"!\[[^\]]*\]\([^)]+\)", tag_str))

            pos = m.get("position", "prepend").lower()
            extra_text = m.get("text", "").strip()
            new_line_content = f"{tag_str} {extra_text}".strip() if extra_text else tag_str
            pattern = m.get("match", "")

            if pos in ("append_eof", "eof") or not pattern:
                lines.append(new_line_content)
                placed_count += n_imgs_in_entry
                continue

            idx = _find_matching_line(lines, pattern)
            if idx >= 0:
                line = lines[idx]
                if pos == "insert_after":
                    lines.insert(idx + 1, new_line_content)
                elif pos == "insert_before":
                    lines.insert(idx, new_line_content)
                elif pos == "append":
                    lines[idx] = f"{line} {new_line_content}".strip()
                else:  # "prepend" (default)
                    if extra_text and extra_text not in line:
                        lines[idx] = f"{tag_str} {line} {extra_text}".strip()
                    else:
                        lines[idx] = f"{tag_str} {line}".strip()
                placed_count += n_imgs_in_entry
            elif m.get("fallback_match") and _find_matching_line(lines, m["fallback_match"]) >= 0:
                fb_idx = _find_matching_line(lines, m["fallback_match"])
                lines.insert(fb_idx if pos == "insert_before" else fb_idx + 1, new_line_content)
                placed_count += n_imgs_in_entry
            else:
                unmatched_mappings.append(m)

    # Count an image as placed only if its tag actually landed in the draft
    placed_image_names = set()

    # Also detect any images already referenced in text.md / draft.md
    joined_draft = "\n".join(lines)
    for im_match in re.findall(r"assets/([^)#\s]+)", joined_draft):
        placed_image_names.add(im_match)

    unplaced_manifest = [item for item in manifest if name_map[item["image"]] not in placed_image_names]

    draft_path = output_dir / "draft.md"
    draft_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    # The user knows their screenshots by the original file names, not the safe asset names
    write_source_map(output_dir, {"kind": "text", "source": str(Path(text_md_path).resolve()),
                                  "images_dir": str(Path(images_dir).resolve()),
                                  "images": {f"assets/{safe}": {"original": orig,
                                                                "original_path": str((Path(images_dir) / orig).resolve())}
                                             for orig, safe in name_map.items()}})
    return {
        "draft_path": str(draft_path),
        "assets_dir": str(assets_dir),
        "total_loose_images": len(img_files),
        "placed_images": len(placed_image_names),
        "placed_tag_instances": placed_count,
        "unmatched_mappings": unmatched_mappings,
        "unplaced_images": len(unplaced_manifest),
        "unplaced_images_count": len(unplaced_manifest),
        "unplaced_images_manifest": unplaced_manifest,
        "all_images_manifest": manifest,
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
    unmatched_blocks = []
    missing_images = []
    if patch_spec.get("append_blocks"):
        for blk in patch_spec["append_blocks"]:
            block_lines = list(blk.get("lines", []))
            for img_info in blk.get("images", []):
                src_p = Path(img_info["src"])
                asset_name = safe_asset_name(src_p.name)
                if src_p.exists():
                    shutil.copy2(src_p, assets_dir / asset_name)
                elif not (assets_dir / asset_name).exists():
                    missing_images.append(str(src_p))
                    continue
                tag = f"![](assets/{asset_name}#{img_info.get('spec', 'right-40')})"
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
                idx = _find_matching_line(lines, after_match)
                if idx >= 0:
                    lines = lines[:idx + 1] + block_lines + lines[idx + 1:]
                    inserted_blocks += 1
                else:
                    unmatched_blocks.append(after_match)

    updated_text = "\n".join(lines) + "\n"
    abbr_replacements = 0
    if patch_spec.get("approved_abbrs"):
        updated_text, abbr_replacements = apply_abbreviations_to_md(updated_text, patch_spec["approved_abbrs"])

    draft_path.write_text(updated_text, encoding="utf-8")
    return {
        "draft_path": str(draft_path),
        "removed_lines": removed_count,
        "inserted_blocks": inserted_blocks,
        "unmatched_after_match": unmatched_blocks,
        "missing_images": missing_images,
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


_MATH_SHIELD_RE = re.compile(r"(?<![\\$\w])\$(?=\S)(?:[^$\\]|\\.)+?(?<=\S)\$(?![\d$])")


def shield_math(txt: str) -> tuple:
    """Swap $...$ formulas for placeholders so text rewrites (bold fixes, phrase tightening, abbreviations)
    never edit LaTeX. Returns (shielded_text, saved_formulas)."""
    saved = []

    def _keep(m):
        saved.append(m.group(0))
        return f"\x01{len(saved) - 1}\x01"
    return _MATH_SHIELD_RE.sub(_keep, txt), saved


def unshield_math(txt: str, saved: list) -> str:
    return re.sub(r"\x01(\d+)\x01", lambda m: saved[int(m.group(1))], txt) if saved else txt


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
        txt, math_saved = shield_math(txt)
        orig_txt = txt

        # 1. Fix broken cardinality/ratio highlights like **1**:N, ***1***:N, **M**:N, **1**:1
        txt = re.sub(r"\*{2,3}([1MNmn])\*{2,3}:([1MNmn])\b", r"\1:\2", txt)
        # Clean stray inner asterisks/underscores inside ***...*** or **...** (e.g. **_TG_OP_** -> ***TG_OP***)
        txt = re.sub(r"\*{2,3}[_*]+((?:(?!\*\*).)+?)[_*]+\*{2,3}", r"***\1***", txt)
        # 2. Bind all 2-asterisk **...** Orange Bold to 3-asterisk ***...*** Orange Bold-Italic (protecting ++**...**++ and existing ***...***)
        # The opener must not be the tail of an existing ***Term*** closer, or "***A***: x **b**" became "***A***: x ***b**"
        txt = re.sub(r"(?<![*+])\*\*(?!\*)((?:(?!\*\*).)+?)(?<!\*)\*\*(?![*+])", r"***\1***", txt)
        txt = re.sub(r"\*{4,}", "***", txt)

        # 3. Strip bullet wall if bullet ratio exceeds 8%
        if strip_all_bullets and txt.startswith("- "):
            txt = txt[2:].lstrip()

        if txt != orig_txt:
            style_fixes += 1
        txt = unshield_math(txt, math_saved)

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

    # 5. If Orange Bold-Italic (***...***) is overused (more than MAX_CONCEPT_SPANS_PER_PARA per body line),
    # demote code/SQL literals, math bounds, numbered step labels and consecutive sub-items to black bold labels
    joined_now = "\n".join(packed_lines)
    orange_cnt = len(re.findall(r"\*\*\*(?:(?!\*\*\*).)+\*\*\*", joined_now))
    body_line_cnt = sum(1 for ln in packed_lines if ln.strip() and not ln.strip().startswith(("#", "|", "<!--")))

    def _label(t: str) -> str:
        return f"[b:{t}]" if re.fullmatch(r"[a-z0-9_]+", t) else f"__{t}__"
    if orange_cnt > 10 and orange_cnt > MAX_CONCEPT_SPANS_PER_PARA * max(1, body_line_cnt):
        consec_orange_lead = 0
        rebalanced_lines = []
        for line in packed_lines:
            s = line.strip()
            if not s or s.startswith("#") or s.startswith("|") or s.startswith("<!--"):
                consec_orange_lead = 0
                rebalanced_lines.append(line)
                continue
            imgs, txt = split_md_images_and_text(line)
            txt, math_saved = shield_math(txt)
            orig_t = txt
            # Quoted code/SQL clauses like ***'COUNT(*)'*** or ***'INNER JOIN'***
            txt = re.sub(r"\*\*\*('[^']+'|`[^`]+`)\*\*\*", lambda m: _label(m.group(1)), txt)
            # Math/bound expressions like ***min = 0***, ***max = 1***
            txt = re.sub(r"\*\*\*((?:min|max)\s*[=<>≥≤][^✨*]+?)\*\*\*", lambda m: _label(m.group(1)), txt)
            # Numbered step prefixes like 1. ***Single RHS***:
            txt = re.sub(r"^(\d+\.\s+)\*\*\*((?:(?!\*\*\*).)+)\*\*\*", lambda m: m.group(1) + _label(m.group(2)), txt)

            # Track consecutive lines starting with ***Term***: under the same heading
            m_lead = re.match(r"^\*\*\*((?:(?!\*\*\*).)+)\*\*\*(:.*)$", txt)
            if m_lead:
                consec_orange_lead += 1
                if consec_orange_lead >= 2:
                    txt = _label(m_lead.group(1)) + m_lead.group(2)
            else:
                consec_orange_lead = 0

            if txt != orig_t:
                style_fixes += 1
            txt = unshield_math(txt, math_saved)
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
        txt, math_saved = shield_math(txt)
        orig_txt = txt
        for pat, rep in TIER1_VERBOSE_PHRASES:
            if rep == "" and pat[2:3].isupper():
                # Deleting a sentence-opening filler ("It is important to note that every ...") must
                # re-capitalise the word that now starts the sentence
                txt = re.sub(pat + r"(\w)", lambda m: m.group(1).upper(), txt)
            txt = re.sub(pat, rep, txt)
        txt = re.sub(r"  +", " ", txt).strip()
        if txt != orig_txt:
            changes += 1
        txt = unshield_math(txt, math_saved)
        if imgs:
            out_lines.append((" ".join(imgs) + (" " + txt if txt else "")).strip())
        else:
            out_lines.append(txt)
    return "\n".join(out_lines) + "\n", changes


def apply_abbreviations_to_md(md_text: str, abbr_map: dict) -> tuple:
    """
    Apply Tier-2 abbreviations safely to Markdown text:
    - Protects image paths and table separator/comment lines.
    - Protects both forward definitions ("Full Term (ABBR)", "Full Term (++ABBR++)")
      and reverse definitions ("ABBR (Full Term)", "++**3PL**++ (Third-Party Logistics)")
      using longest-first placeholder shielding so shorter rules (e.g. "Supply Chain" -> "SC")
      never corrupt longer defined terms ("Supply Chain Management (SCM)").
    """
    out_lines = []
    replacements = 0
    sorted_pairs = sorted(abbr_map.items(), key=lambda x: len(x[0]), reverse=True)
    opt_fmt = r"(?:\+\+\*\*|\*\*\+\+|\+\+|\*\*\*|\*\*|__|\[blue-b:|\[orange:|\])*"

    # An abbreviation the draft never defines keeps its first occurrence expanded as "Full Term (ABBR)",
    # so the finished sheet never contains an acronym the student cannot decode.
    defined_terms = set()
    for full_term, short_term in sorted_pairs:
        def_pat = (
            rf"{opt_fmt}\b{re.escape(full_term)}\b{opt_fmt}\s*\(\s*{opt_fmt}{re.escape(short_term)}{opt_fmt}\s*\)"
            rf"|{opt_fmt}\b{re.escape(short_term)}\b{opt_fmt}\s*\(\s*{opt_fmt}{re.escape(full_term)}{opt_fmt}\s*\)"
        )
        if re.search(def_pat, md_text, re.IGNORECASE):
            defined_terms.add(full_term)
    introduced_terms = set()

    for line in md_text.splitlines():
        if line.strip().startswith("<!--") or line.strip().startswith("| ---"):
            out_lines.append(line)
            continue
        imgs, txt = split_md_images_and_text(line)
        txt, math_saved = shield_math(txt)
        shields = {}
        shield_idx = 0

        def _shield_match(m):
            nonlocal shield_idx
            token = f"\x00DEF_{shield_idx}\x00"
            shield_idx += 1
            shields[token] = m.group(0)
            return token

        # Phase A: Shield forward and reverse definitions (longest full_term first)
        for full_term, short_term in sorted_pairs:
            fwd_pat = re.compile(
                rf"{opt_fmt}\b{re.escape(full_term)}\b{opt_fmt}\s*\(\s*{opt_fmt}{re.escape(short_term)}{opt_fmt}\s*\)",
                re.IGNORECASE,
            )
            txt = fwd_pat.sub(_shield_match, txt)
            rev_pat = re.compile(
                rf"{opt_fmt}\b{re.escape(short_term)}\b{opt_fmt}\s*\(\s*{opt_fmt}{re.escape(full_term)}{opt_fmt}\s*\)",
                re.IGNORECASE,
            )
            txt = rev_pat.sub(_shield_match, txt)

        # Phase B: Replace remaining standalone occurrences using placeholders so shorter rules never re-match
        rep_tokens = {}
        rep_idx = 0
        for full_term, short_term in sorted_pairs:
            pat = re.compile(rf"\b{re.escape(full_term)}\b")

            def _rep_match(m):
                nonlocal rep_idx, replacements
                token = f"\x00REP_{rep_idx}\x00"
                rep_idx += 1
                if full_term not in defined_terms and full_term not in introduced_terms:
                    introduced_terms.add(full_term)
                    rep_tokens[token] = f"{m.group(0)} ({short_term})"
                else:
                    rep_tokens[token] = short_term
                    replacements += 1
                return token

            txt = pat.sub(_rep_match, txt)

        # Phase C: Restore replacement tokens and definition shields
        for token, val in rep_tokens.items():
            txt = txt.replace(token, val)
        for token, val in shields.items():
            txt = txt.replace(token, val)
        txt = unshield_math(txt, math_saved)

        if imgs:
            out_lines.append((" ".join(imgs) + (" " + txt if txt else "")).strip())
        else:
            out_lines.append(txt)
    return "\n".join(out_lines) + "\n", replacements


_ACRONYM_STOPWORDS = {"of", "and", "for", "the", "in", "to", "on", "&", "a", "an"}


def discover_defined_abbreviations(md_text: str) -> dict:
    """Find acronyms the draft already defines as 'Full Term (ABBR)', e.g. 'Entity Relationship Diagram (ERD)'
    or 'Research and Development (R&D)'. Initials must match exactly, so irregular acronyms such as
    'Online Analytical Processing (OLAP)' are not proposed (the user can still add them by hand). Works for any course, unlike the fixed DEFAULT_TIER2_ABBRS list.
    Acronyms with digits (3NF, B2B) are skipped because their initials cannot be checked reliably."""
    found = {}
    for line in md_text.splitlines():
        if line.strip().startswith(("<!--", "| ---")):
            continue
        _, txt = split_md_images_and_text(line)
        clean = strip_md_formatting(txt)
        for m in re.finditer(r"((?:[A-Za-z][\w'-]*\s+){0,7}[A-Za-z][\w'-]*)\s*\(\s*([A-Z][A-Z&]{1,7}s?)\s*\)", clean):
            words, abbr = m.group(1).split(), m.group(2)
            abbr_letters = re.sub(r"[^A-Z]", "", abbr)
            # Trim leading words until the initials of the remaining capitalised words spell the acronym
            for start in range(len(words)):
                cand = [w for w in words[start:] if w.lower() not in _ACRONYM_STOPWORDS]
                initials = "".join(part[0] for w in cand for part in w.split("-") if part).upper()
                if (cand and initials == abbr_letters and words[start][0].isupper()
                        and words[start].lower() not in _ACRONYM_STOPWORDS):
                    found.setdefault(" ".join(words[start:]), abbr)
                    break
    return found


def propose_tier2_abbreviations(md_text: str) -> list:
    """Scan draft.md for candidate Tier-2 abbreviations and count replaceable (non-definition) occurrences.
    Candidates come from acronyms the draft itself defines plus the generic DEFAULT_TIER2_ABBRS list."""
    proposals = []
    discovered = discover_defined_abbreviations(md_text)
    candidates = {**DEFAULT_TIER2_ABBRS, **discovered}
    for full_term, short_term in candidates.items():
        _, count = apply_abbreviations_to_md(md_text, {full_term: short_term})
        if count > 0:
            saved_chars = count * (len(full_term) - len(short_term))
            proposals.append({
                "full_term": full_term,
                "abbreviation": short_term,
                "occurrences": count,
                "chars_saved": saved_chars,
                "source": "defined_in_draft" if full_term in discovered else "default_list",
            })
    proposals.sort(key=lambda x: x["chars_saved"], reverse=True)
    return proposals


# ============================================================================
# 5. ESTIMATE & SHORTHAND IMAGE LAYOUT RESOLVER (Anti-Gap / Anti-Pinch Engine)
# ============================================================================

def _calc_wrap_poly_bounds(cx: int, cy: int) -> tuple:
    default_px = max(19500, int(21600 * max(1, cx - 12700) / max(1, cx)))
    default_py = max(19500, int(21600 * max(1, cy - 12700) / max(1, cy)))
    return default_px, default_py


def format_parsed_image_to_tag(pi: dict) -> str:
    """Serialize a parsed/resolved image dict back to a Markdown ![](path#...) tag."""
    rel_path = pi["rel_path"]
    sh_flag = ",shorthand=1" if pi.get("shorthand") else ""
    if pi["mode"] == "inline":
        return f"![]({rel_path}#inline:cx={int(pi['cx'])},cy={int(pi['cy'])}{sh_flag})"
    px, py = _calc_wrap_poly_bounds(int(pi["cx"]), int(pi["cy"]))
    px = pi.get("px", px)
    py = pi.get("py", py)
    return (
        f"![]({rel_path}#anchor:cx={int(pi['cx'])},cy={int(pi['cy'])},"
        f"relH={pi.get('relH', 'column')},offH={int(pi.get('offH', 0))},"
        f"relV={pi.get('relV', 'paragraph')},offV={int(pi.get('offV', 0))},"
        f"wrap={pi.get('wrap', 'wrapTight')},behind={pi.get('behind', '1')},"
        f"px={int(px)},py={int(py)},er={int(pi.get('er', 0))},eb={int(pi.get('eb', 0))}{sh_flag})"
    )


# A side strip narrower than this share of the column is not left beside a #full / #w picture (see parse_image_tag)
NARROW_STRIP_RATIO = 0.30


def parse_image_tag(tag_str: str, assets_base: Path):
    """Parse ![](path#spec) into geometry and wrapping parameters with aspect-aware caps for shorthand specs."""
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
        cx, cy = _clamp_to_column(int(kv.get("cx", 800000)), int(kv.get("cy", 400000)))
        default_px, default_py = _calc_wrap_poly_bounds(cx, cy)
        is_sh = kv.get("shorthand") == "1"
        offH_val = int(kv.get("offH", 0))
        side_val = "right" if offH_val > (COL_W_EMU - cx) // 2 else "left"
        return {
            "mode": "anchor",
            "path": img_path,
            "rel_path": rel_path,
            "cx": cx,
            "cy": cy,
            "w_px": w_px,
            "h_px": h_px,
            "aspect": aspect,
            "relH": kv.get("relH", "column"),
            "offH": offH_val,
            "relV": kv.get("relV", "paragraph"),
            "offV": int(kv.get("offV", 0)),
            "wrap": kv.get("wrap", "wrapTight"),
            "behind": kv.get("behind", "1"),
            "px": int(kv.get("px", default_px)),
            "py": int(kv.get("py", default_py)),
            "er": int(kv.get("er", 0)),
            "eb": int(kv.get("eb", 0)),
            "shorthand": is_sh,
            "side": side_val,
        }
    elif spec.startswith("inline:"):
        kv = dict(p.split("=", 1) for p in spec[len("inline:"):].split(",") if "=" in p)
        cx, cy = _clamp_to_column(int(kv.get("cx", 800000)), int(kv.get("cy", 400000)))
        return {
            "mode": "inline",
            "path": img_path,
            "rel_path": rel_path,
            "cx": cx,
            "cy": cy,
            "w_px": w_px,
            "h_px": h_px,
            "aspect": aspect,
            "shorthand": True,
        }
    elif spec == "inline" or re.fullmatch(r"inline-\d+", spec):
        # Shorthand #inline / #inline-<pct>: in-line picture at its natural 96-dpi width (or pct of column)
        pct_m = re.search(r"(\d+)", spec)
        cx = int(COL_W_EMU * min(100, int(pct_m.group(1))) / 100.0) if pct_m else min(COL_W_EMU, w_px * 9525)
        cy = int(cx * aspect)
        if cy > 876935:  # keep aspect ratio when capping tall pictures at the #full height limit
            cy = 876935
            cx = int(cy / max(0.01, aspect))
        return {
            "mode": "inline",
            "path": img_path,
            "rel_path": rel_path,
            "cx": cx,
            "cy": cy,
            "w_px": w_px,
            "h_px": h_px,
            "aspect": aspect,
            "shorthand": True,
        }
    elif spec.startswith("right") or spec.startswith("left"):
        side = "right" if spec.startswith("right") else "left"
        pct_m = re.search(r"(\d+)", spec)
        pct = int(pct_m.group(1)) if pct_m else 38
        pct = max(12, min(48, pct))
        cx = int(COL_W_EMU * (pct / 100.0))
        cy = int(cx * aspect)

        # Aspect-aware height caps so shorthand side floats never tower 9-11 lines high or choke column bottoms
        if w_px <= 320 and h_px <= 320:
            max_cy = 290000
            max_cx = 340000
            if cx > max_cx:
                cx = max_cx
                cy = int(cx * aspect)
        elif aspect < 0.25:
            # Wide formula strip on side
            max_cy = 185000
            max_cx = int(COL_W_EMU * 0.46)
            if cx > max_cx:
                cx = max_cx
                cy = int(cx * aspect)
        elif aspect >= 0.72:
            # Square or portrait diagram/chart (e.g. Shenzhen 434x428, Procurement 570x468, SC model 882x758)
            max_cy = 580000
        else:
            # Standard landscape chart/figure
            max_cy = 480000

        if cy > max_cy:
            cy = max_cy
            cx = min(int(COL_W_EMU * 0.48), max(260000, int(cy / max(0.05, aspect))))

        offH = COL_W_EMU - cx if side == "right" else 0
        default_px, default_py = _calc_wrap_poly_bounds(cx, cy)
        return {
            "mode": "anchor",
            "path": img_path,
            "rel_path": rel_path,
            "cx": cx,
            "cy": cy,
            "w_px": w_px,
            "h_px": h_px,
            "aspect": aspect,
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
            "shorthand": True,
            "side": side,
        }
    else:
        # Full width or #w<pct>
        pct_m = re.search(r"(\d+)", spec)
        pct = int(pct_m.group(1)) if pct_m else 100
        cx = int(COL_W_EMU * (min(100, pct) / 100.0))
        cy = int(cx * aspect)
        # Cap full-column diagram height to match MGT4270 sample Kraljic model (876,935 EMU = 9.86 lines)
        max_full_cy = 220000 if aspect < 0.25 else 876935
        if cy > max_full_cy:
            # Shrink width with height so the diagram is scaled, not squashed
            cy = max_full_cy
            cx = int(cy / max(0.01, aspect))
        # The height cap can leave a strip beside the picture. A strip under 30% of the column only fits a word or
        # two per line, so Word would squeeze headings and text into it: keep nothing beside it instead.
        # The picture keeps its size; `gap-check` reports the strip so the user can choose (widen, shrink, move text).
        wrap = "wrapTopAndBottom" if 0 < COL_W_EMU - cx < COL_W_EMU * NARROW_STRIP_RATIO else "wrapTight"
        default_px, default_py = _calc_wrap_poly_bounds(cx, cy)
        return {
            "mode": "anchor",
            "path": img_path,
            "rel_path": rel_path,
            "cx": cx,
            "cy": cy,
            "w_px": w_px,
            "h_px": h_px,
            "aspect": aspect,
            "relH": "column",
            "offH": 16510 if cx >= int(COL_W_EMU * 0.95) else ((COL_W_EMU - cx) // 2 if wrap == "wrapTopAndBottom" else 0),
            "relV": "paragraph",
            "offV": 5000,
            "wrap": wrap,
            "behind": "1",
            "px": default_px,
            "py": default_py,
            "er": 0,
            "eb": 0,
            "shorthand": True,
            "side": "full",
        }


def resolve_draft_layout_lines(raw_lines: list, assets_base: Path, preset: dict, resolved_lang: str) -> list:
    """
    Pre-process draft lines before estimation and .docx compilation to eliminate Word layout gaps:
    1. Merge standalone shorthand #full image paragraphs onto an immediately preceding heading paragraph
       with offV=89535 so the heading sits on Line 1 above the full-width diagram (matching MGT4270 sample P[102]).
    2. Pair consecutive standalone #inline formula strips (aspect < 0.35) 2-per-row side-by-side so they do not
       waste 4-6 separate full-column paragraphs.
    3. Track active shorthand floating anchors across consecutive paragraphs to prevent Left+Right corridor pinching
       (which forces Word to push text down and leave empty white gaps) and stagger overlapping same-side floats.
    4. Clamp shorthand side-float vertical span before Markdown tables (<w:tbl>) so side floats do not push tables down.
    """
    cpl = preset["chars_per_full_line"]
    line_h_emu = preset["line_dxa"] * 635.0
    # Pass 0: fill blank strips beside pictures by moving nearby text up beside them (pictures keep their size)
    raw_lines, _ = auto_fill_picture_gaps(raw_lines, assets_base, resolved_lang)

    # Pass 1: Merge standalone shorthand #full onto preceding heading & pair consecutive standalone #inline formulas
    stage1_lines = []
    i = 0
    while i < len(raw_lines):
        line = raw_lines[i]
        s = line.strip()
        if not s or s.startswith("<!--") or s.startswith("|"):
            stage1_lines.append(line)
            i += 1
            continue

        imgs, txt = split_md_images_and_text(line)
        if imgs and not txt.strip():
            parsed_list = [parse_image_tag(t, assets_base) for t in imgs]
            parsed_list = [p for p in parsed_list if p is not None]

            # Case 1A: Standalone shorthand #full image right after a heading line without images
            if (
                len(parsed_list) == 1
                and parsed_list[0].get("shorthand")
                and parsed_list[0]["mode"] == "anchor"
                and parsed_list[0]["cx"] >= int(COL_W_EMU * 0.75)
                and stage1_lines
            ):
                prev_imgs, prev_txt = split_md_images_and_text(stage1_lines[-1])
                if not prev_imgs and prev_txt.strip().startswith("#"):
                    stage1_lines[-1] = f"{imgs[0]} {stage1_lines[-1].strip()}"
                    i += 1
                    continue

            # Case 1C: Standalone #full picture narrower than the column, right before a table or heading. Neither
            # wraps beside a float, so the strip next to the picture would stay blank (a table is pushed below it,
            # a heading is squeezed into it). Float it on the right of the preceding text paragraph when that is
            # tall enough; otherwise keep nothing beside it (centred, top-and-bottom wrap).
            nxt = next((raw_lines[j].strip() for j in range(i + 1, len(raw_lines))
                        if raw_lines[j].strip() and not raw_lines[j].strip().startswith("<!--")), "")
            if (
                len(parsed_list) == 1
                and parsed_list[0].get("shorthand")
                and parsed_list[0]["mode"] == "anchor"
                and parsed_list[0].get("side") == "full"
                and parsed_list[0]["cx"] < int(COL_W_EMU * 0.75)
                and (nxt.startswith("|") or nxt.startswith("#"))
            ):
                pi = parsed_list[0]
                prev = stage1_lines[-1] if stage1_lines else ""
                prev_imgs, prev_txt = split_md_images_and_text(prev)
                prev_clean = strip_md_formatting(prev_txt).strip()
                fits_beside = False
                if prev_clean and not prev_imgs and not prev.strip().startswith(("#", "|", "<!--")):
                    width_left = 1.0 - pi["cx"] / float(COL_W_EMU) - 0.05
                    prev_lines = math.ceil(effective_char_len(prev_clean, resolved_lang) / max(16.0, cpl * width_left))
                    fits_beside = width_left >= NARROW_STRIP_RATIO and prev_lines * line_h_emu >= pi["cy"] * 0.9
                if fits_beside:
                    pi.update({"side": "right", "offH": COL_W_EMU - pi["cx"], "offV": 5000})
                    stage1_lines[-1] = f"{format_parsed_image_to_tag(pi)} {prev.strip()}"
                else:
                    pi.update({"wrap": "wrapTopAndBottom", "offH": (COL_W_EMU - pi["cx"]) // 2, "offV": 5000})
                    stage1_lines.append(format_parsed_image_to_tag(pi))
                i += 1
                continue

            # Case 1B: Consecutive standalone #inline formula strips -> pair 2-per-row side-by-side
            if (
                len(parsed_list) == 1
                and parsed_list[0]["mode"] == "inline"
                and parsed_list[0].get("aspect", 1.0) < 0.35
                and i + 1 < len(raw_lines)
            ):
                nxt_imgs, nxt_txt = split_md_images_and_text(raw_lines[i + 1])
                if nxt_imgs and not nxt_txt.strip():
                    nxt_parsed = [parse_image_tag(t, assets_base) for t in nxt_imgs]
                    nxt_parsed = [p for p in nxt_parsed if p is not None]
                    if len(nxt_parsed) == 1 and nxt_parsed[0]["mode"] == "inline" and nxt_parsed[0].get("aspect", 1.0) < 0.35:
                        p1, p2 = parsed_list[0], nxt_parsed[0]
                        target_cx = int(COL_W_EMU * 0.48)
                        p1["cx"] = target_cx
                        p1["cy"] = min(165000, int(target_cx * p1["aspect"]))
                        p2["cx"] = target_cx
                        p2["cy"] = min(165000, int(target_cx * p2["aspect"]))
                        stage1_lines.append(f"{format_parsed_image_to_tag(p1)} {format_parsed_image_to_tag(p2)}")
                        i += 2
                        continue

        stage1_lines.append(line)
        i += 1

    # Helper to estimate wrapped text lines between paragraph idx and next Markdown table
    def _avail_emu_before_next_table(start_idx: int):
        acc_lines = 0.0
        for j in range(start_idx, min(len(stage1_lines), start_idx + 10)):
            sj = stage1_lines[j].strip()
            if sj.startswith("<!--"):
                continue
            if sj.startswith("|") and sj.endswith("|"):
                return max(1.0, acc_lines) * line_h_emu
            _, tj = split_md_images_and_text(stage1_lines[j])
            clean_j = strip_md_formatting(tj).strip()
            if clean_j:
                c_len = effective_char_len(clean_j, resolved_lang)
                acc_lines += max(1.0, math.ceil(c_len / (cpl * 0.65)))
            else:
                acc_lines += 1.0
        return None

    # Pass 2: Active Float Tracking across consecutive paragraphs
    resolved_lines = []
    active_rem_emu = 0.0
    active_side = "right"
    active_width_ratio = 0.0

    for idx, line in enumerate(stage1_lines):
        s = line.strip()
        if not s or s.startswith("<!--"):
            resolved_lines.append(line)
            continue
        if s.startswith("|") and s.endswith("|"):
            # Tables reset active floating corridor
            active_rem_emu = 0.0
            active_width_ratio = 0.0
            resolved_lines.append(line)
            continue

        imgs, txt = split_md_images_and_text(line)
        clean_txt = strip_md_formatting(txt).strip()
        eff_cpl = cpl * (1.0 - active_width_ratio - 0.05) if active_rem_emu > 25000 else cpl
        est_txt_lines = max(1, math.ceil(effective_char_len(clean_txt, resolved_lang) / max(16.0, eff_cpl))) if clean_txt else 0

        if not imgs:
            active_rem_emu = max(0.0, active_rem_emu - max(1, est_txt_lines) * line_h_emu)
            if active_rem_emu <= 0:
                active_width_ratio = 0.0
            resolved_lines.append(line)
            continue

        parsed_imgs = [parse_image_tag(t, assets_base) for t in imgs]
        parsed_imgs = [pi for pi in parsed_imgs if pi is not None]

        # If none of the images on this line are shorthand, preserve exact coordinates (e.g. Situation 1 extract-docx)
        if not any(pi.get("shorthand") for pi in parsed_imgs):
            max_v = 0
            for pi in parsed_imgs:
                if pi["mode"] == "anchor" and pi["cx"] < int(COL_W_EMU * 0.85):
                    rel_v_off = max(0, pi.get("offV", 0)) if pi.get("relV", "paragraph") == "paragraph" else 0
                    max_v = max(max_v, rel_v_off + pi["cy"])
                    active_width_ratio = max(active_width_ratio, min(0.70, pi["cx"] / float(COL_W_EMU)))
            if max_v > 0:
                active_rem_emu = max(active_rem_emu, float(max_v))
            active_rem_emu = max(0.0, active_rem_emu - max(1, est_txt_lines) * line_h_emu)
            resolved_lines.append(line)
            continue

        avail_before_tbl = _avail_emu_before_next_table(idx)
        inline_imgs = [pi for pi in parsed_imgs if pi["mode"] == "inline"]
        full_imgs = [pi for pi in parsed_imgs if pi["mode"] == "anchor"
                     and (pi["cx"] >= int(COL_W_EMU * 0.75) or pi.get("wrap") == "wrapTopAndBottom")]
        side_imgs = [pi for pi in parsed_imgs if pi["mode"] == "anchor" and pi not in full_imgs]

        # 2A. Cap standalone single inline formula height so it stays compact
        if len(inline_imgs) == 1 and not clean_txt and inline_imgs[0].get("aspect", 1.0) < 0.30:
            pi = inline_imgs[0]
            if pi["cy"] > 175000:
                pi["cy"] = 175000
                pi["cx"] = min(COL_W_EMU, int(pi["cy"] / max(0.05, pi["aspect"])))

        # 2B. Shorthand #full image on a paragraph WITH text: set offV below the paragraph's text lines!
        for pi in full_imgs:
            if pi.get("shorthand"):
                if clean_txt:
                    # Place full-width diagram immediately below the heading/paragraph text (89,535 EMU per line)
                    heading_lines = max(1, math.ceil(effective_char_len(clean_txt, resolved_lang) / cpl))
                    pi["offV"] = int(heading_lines * 89535)
                else:
                    pi["offV"] = 5000
                pi["px"], pi["py"] = _calc_wrap_poly_bounds(pi["cx"], pi["cy"])

        # 2C. Shorthand side-wrapped images (#right-XX / #left-XX)
        if len(side_imgs) == 2 and all(pi.get("shorthand") for pi in side_imgs):
            # Two side images on the same paragraph (e.g. Main Carrier Types img_03 + img_04):
            # Place side-by-side on the right starting below Line 1 (offV = 89535), matching MGT4270 sample P[73]!
            p0, p1 = side_imgs[0], side_imgs[1]
            max_pair_cy = 400000
            for p_item in (p0, p1):
                if p_item["cy"] > max_pair_cy:
                    p_item["cy"] = max_pair_cy
                    p_item["cx"] = int(p_item["cy"] / max(0.05, p_item["aspect"]))
            total_pair_cx = p0["cx"] + p1["cx"] + 19050
            max_pair_cx = int(COL_W_EMU * 0.64)
            if total_pair_cx > max_pair_cx:
                scale = float(max_pair_cx - 19050) / float(max(1, p0["cx"] + p1["cx"]))
                for p_item in (p0, p1):
                    p_item["cx"] = int(p_item["cx"] * scale)
                    p_item["cy"] = int(p_item["cy"] * scale)
            offV_base = 89535 if clean_txt else 5000
            if active_rem_emu > offV_base:
                offV_base = int(min(320000, active_rem_emu + 12700))
            p0["offH"] = COL_W_EMU - p0["cx"]
            p1["offH"] = max(0, p0["offH"] - p1["cx"] - 19050)
            p0["offV"] = offV_base
            p1["offV"] = offV_base
            for p_item in (p0, p1):
                p_item["px"], p_item["py"] = _calc_wrap_poly_bounds(p_item["cx"], p_item["cy"])
            active_side = "right"
            active_rem_emu = max(active_rem_emu, float(offV_base + max(p0["cy"], p1["cy"])))
            active_width_ratio = (p0["cx"] + p1["cx"] + 19050) / float(COL_W_EMU)
        elif side_imgs:
            for pi in side_imgs:
                if not pi.get("shorthand"):
                    continue
                if active_rem_emu > 25000:
                    # Anti-Pinch: align to the same side as the currently active float so we never pinch left+right!
                    side = active_side
                    pi["side"] = side
                    # Gently compact height when stacking multiple consecutive floats
                    if active_rem_emu > 100000 and pi["cy"] > 220000:
                        pi["cy"] = int(pi["cy"] * 0.84)
                        pi["cx"] = int(pi["cx"] * 0.84)
                    pi["offV"] = int(min(360000, active_rem_emu + 12700))
                else:
                    side = pi.get("side", "right")
                    active_side = side
                    pi["offV"] = 5000

                # Pre-Table Clamp: prevent side float from hanging down into an upcoming <w:tbl>
                if avail_before_tbl is not None and (pi["offV"] + pi["cy"]) > avail_before_tbl:
                    pi["offV"] = max(5000, int(avail_before_tbl - pi["cy"]))
                    if (pi["offV"] + pi["cy"]) > avail_before_tbl and avail_before_tbl >= 180000:
                        new_cy = max(175000, int(avail_before_tbl - pi["offV"]))
                        if new_cy < pi["cy"]:
                            pi["cx"] = max(240000, int(pi["cx"] * (new_cy / float(pi["cy"]))))
                            pi["cy"] = new_cy

                pi["offH"] = (COL_W_EMU - pi["cx"]) if side == "right" else 0
                pi["px"], pi["py"] = _calc_wrap_poly_bounds(pi["cx"], pi["cy"])
                active_rem_emu = max(active_rem_emu, float(pi["offV"] + pi["cy"]))
                active_width_ratio = max(active_width_ratio, pi["cx"] / float(COL_W_EMU))

        # Recompute estimated wrapped text lines for this paragraph under updated float width
        eff_cpl_now = cpl * (1.0 - active_width_ratio - 0.05) if active_rem_emu > 25000 else cpl
        est_txt_lines_now = max(1, math.ceil(effective_char_len(clean_txt, resolved_lang) / max(16.0, eff_cpl_now))) if clean_txt else 1
        active_rem_emu = max(0.0, active_rem_emu - est_txt_lines_now * line_h_emu)
        if active_rem_emu <= 0:
            active_width_ratio = 0.0

        new_tags_prefix = " ".join(format_parsed_image_to_tag(pi) for pi in parsed_imgs)
        resolved_lines.append(f"{new_tags_prefix} {txt}".strip() if txt.strip() else new_tags_prefix)

    return resolved_lines


def strip_md_formatting(text: str) -> str:
    """Strip inline Markdown markers to measure actual rendered character count."""
    s = re.sub(r"\[blue-b:([^\]]+)\]", r"\1", text)
    s = re.sub(r"\[orange:([^\]]+)\]", r"\1", s)
    s = re.sub(r"^##\s+([^:]+)::", r"\1:", s)
    s = re.sub(r"^#{1,6}\s+", "", s)
    s = re.sub(r"^-\s+", "1. ", s)
    # Rendered text is exactly what append_inline_runs emits, so reuse its tokenizer
    return "".join(_token_inner_text(part) for part in _token_split(s) if part)


FLOAT_WRAP_GAP_EMU = 57150   # distL/distR the builder writes on shorthand side floats (4.5 pt)


def estimate_markdown_lines(md_text: str, assets_base: Path, lang: str = "auto", target_pages: int = 1,
                            preset_override: dict = None) -> dict:
    """Simulate 4-column layout physics (including resolved floating image carry-over wrapping & tables).

    preset_override: geometry measured from an existing .docx (see preset_from_docx) instead of the build preset.
    """
    resolved_lang = detect_language(md_text, lang)
    preset = preset_override or PRESETS[resolved_lang]
    cpl = preset["chars_per_full_line"]
    line_h_emu = preset["line_dxa"] * 635.0
    lines_per_col = preset["lines_per_col"]
    lines_per_page = lines_per_col * COLS_NUM

    raw_lines = resolve_draft_layout_lines(md_text.splitlines(), assets_base, preset, resolved_lang)
    total_lines = 0.0
    float_rem_lines = 0.0
    float_width_ratio = 0.0

    sections = []
    curr_section = {"title": "Preamble", "lines": 0.0, "images": 0, "tables": 0}
    orphan_tails = []
    total_images = 0
    total_tables = 0
    formula_count = 0
    tall_formulas = []
    unwrapped_latex_lines = []
    table_fit_savings = []

    idx = 0
    curr_table_cols = None
    curr_table_float = None
    while idx < len(raw_lines):
        line = raw_lines[idx]
        stripped = line.strip()

        # Check table column comment
        m_tcols = re.match(r"<!--\s*table-cols:\s*([0-9,]+)\s*-->", stripped)
        if m_tcols:
            curr_table_cols = [int(x) for x in m_tcols.group(1).split(",") if x.strip().isdigit()]
            idx += 1
            continue
        if parse_table_float(stripped):
            curr_table_float = parse_table_float(stripped)
            idx += 1
            continue
        # Comments (AI notes, transcription markers) never reach the Word file
        if stripped.startswith("<!--"):
            idx += 1
            continue

        # Check Markdown table
        if stripped.startswith("|") and stripped.endswith("|"):
            # Any active floating anchor hanging into a full-column table pushes the table down in Word
            if float_rem_lines > 0 and not curr_table_float:
                total_lines += float_rem_lines
                curr_section["lines"] += float_rem_lines
                float_rem_lines = 0.0
                float_width_ratio = 0.0

            total_tables += 1
            curr_section["tables"] += 1
            table_rows = []
            while idx < len(raw_lines) and raw_lines[idx].strip().startswith("|"):
                cells = split_table_row(raw_lines[idx])
                if not all(re.fullmatch(r"-+", c.replace(":", "")) for c in cells if c):
                    table_rows.append(cells)
                idx += 1

            if table_rows:
                fl_w = curr_table_float[1] if curr_table_float else None
                if fl_w:
                    col_widths = (_fit_total(curr_table_cols, fl_w) if curr_table_cols
                                  else optimize_table_col_widths(table_rows, preset, resolved_lang, total=fl_w))
                else:
                    col_widths = compute_table_col_widths(table_rows, curr_table_cols, preset, resolved_lang)
                formula_count += sum(len(find_math_spans(c)) for r in table_rows for c in r)
                t_lines = table_lines(table_rows, col_widths, preset, resolved_lang)
                if fl_w:
                    # Floated: the next text wraps beside it; whatever height is not used by text is added later
                    float_rem_lines = max(float_rem_lines, t_lines)
                    float_width_ratio = (fl_w + TABLE_FLOAT_GAP_DXA) / float(COL_W_DXA) - FLOAT_WRAP_GAP_EMU / COL_W_EMU
                else:
                    total_lines += t_lines
                    curr_section["lines"] += t_lines
                if curr_table_cols:
                    # Widths fixed by a table-cols comment (e.g. copied from the rough Word file): say what better
                    # widths would save, so the agent can run table-fit
                    best = optimize_table_col_widths(table_rows, preset, resolved_lang)
                    saved = t_lines - table_lines(table_rows, best, preset, resolved_lang)
                    if saved >= 1:
                        table_fit_savings.append({"table": total_tables, "section": curr_section["title"],
                                                  "lines_now": round(t_lines, 1), "lines_saved": round(saved, 1)})
            curr_table_cols = None
            curr_table_float = None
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
            max_cy = 0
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
                    if cx >= COL_W_EMU * 0.75 or parsed.get("wrap") == "wrapTopAndBottom":
                        full_img_lines += cy / line_h_emu
                    else:
                        max_cy = max(max_cy, cy)
                        total_area += float(cx) * float(cy)
            if inline_group:
                max_inline_cy = max(x["cy"] for x in inline_group)
                full_img_lines += max_inline_cy / line_h_emu
            if total_area > 0 and max_cy > 0:
                span_lines = max_cy / line_h_emu
                avg_w_ratio = min(0.75, (total_area / max_cy) / float(COL_W_EMU))
                float_rem_lines = max(float_rem_lines, span_lines)
                float_width_ratio = avg_w_ratio

        rendered_txt = strip_md_formatting(clean_md)
        rem_chars = effective_char_len(rendered_txt.strip(), resolved_lang)
        p_lines = 0
        last_line_fill = 1.0
        while rem_chars > 0:
            p_lines += 1
            if float_rem_lines > 0:
                # Text beside a side picture also loses the 4.5 pt wrap gap (distL of a shorthand float)
                line_cap = max(16.0, cpl * (1.0 - float_width_ratio - FLOAT_WRAP_GAP_EMU / COL_W_EMU))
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

        math_extra = 0.0
        # An exact formula line height applies to every printed line of the paragraph
        math_extra = math_paragraph_extra_lines(clean_md, p_lines, preset)
        for latex in find_math_spans(clean_md):
            formula_count += 1
            extra = math_extra_lines(latex, preset)
            if extra > 0:
                compact = compact_latex(latex)
                tall_formulas.append({
                    "line_number": idx + 1,
                    "latex": latex,
                    "extra_lines": round(extra, 2),
                    "compact_latex": compact if compact != latex else None,
                    "compact_extra_lines": round(math_extra_lines(compact, preset), 2),
                })
        if find_bare_latex(clean_md) or re.search(r"\\\(|\\\[|\$\$", clean_md):
            unwrapped_latex_lines.append(idx + 1)

        line_cost = p_lines + full_img_lines + math_extra
        total_lines += line_cost
        curr_section["lines"] += line_cost
        idx += 1

    if float_rem_lines > 0:
        total_lines += float_rem_lines
        curr_section["lines"] += float_rem_lines

    if curr_section["lines"] > 0:
        sections.append(curr_section)

    est_cols = total_lines / lines_per_col
    est_pages = total_lines / lines_per_page
    target_lines = target_pages * lines_per_page
    delta_lines = total_lines - target_lines

    # Strict page-fit status: never report FIT if est_pages > target_pages
    if est_pages <= target_pages * 0.988:
        fit_status = "FIT"
    elif est_pages <= target_pages:
        fit_status = "TIGHT_FIT"
    else:
        fit_status = "OVERFLOW"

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
            f"Bullet wall detected ({bullet_line_count}/{body_para_count} = {bullet_ratio_pct}% > 8.0% max; the calibration sheet has 1.9%). "
            "Convert '- ' lists into flush-left paragraphs, inline '1. ... 2. ...' / ';' run-on packing, or TableGrid tables."
        )
    # Only too MUCH highlighting is flagged (same limits as verify); a sparse sheet is the user's choice
    body_text_chars = key_chars = heading_look_paras = 0
    generic = []
    for rl in raw_lines:
        s = rl.strip()
        if not s or s.startswith("<!--") or s.startswith("|") or s.startswith("#"):
            continue
        _, clean_t = split_md_images_and_text(rl)
        body_text_chars += len(strip_md_formatting(clean_t))
        parts = [p for p in _token_split(clean_t) if p]
        for i, part in enumerate(parts):
            if part.startswith("++") and part.endswith("++") and len(part) > 4:
                key_chars += len(_token_inner_text(part))
            elif part.startswith("**") and part.endswith("**") and is_generic_label(_token_inner_text(part)):
                generic.append(_token_inner_text(part))
        if re.search(r".\[blue-b:", clean_t.strip()):
            heading_look_paras += 1
    draft_highlight = {
        "body_paragraphs": body_para_count,
        "heading_color": STYLE["heading"]["color"],
        "key_phrase_spans": blue_u_spans_count,
        "key_phrase_spans_per_para": round(blue_u_spans_count / max(1, body_para_count), 2),
        "key_phrase_char_share_pct": round(100.0 * key_chars / max(1, body_text_chars), 1),
        "concept_spans": orange_spans_count,
        "concept_spans_per_para": round(orange_spans_count / max(1, body_para_count), 2),
        "underlined_runs": 0,
        "body_paras_with_title_colour_bold": heading_look_paras,
        "generic_labels_in_concept_colour": generic,
    }
    style_warnings.extend(highlight_warnings(draft_highlight))

    if unwrapped_latex_lines:
        style_warnings.append(
            f"LaTeX without $...$ delimiters on line(s) {unwrapped_latex_lines[:10]}: it would print as raw code. "
            "Run `math-scan --apply` to wrap it."
        )

    return {
        "language": resolved_lang,
        "preset_name": preset["name"],
        "font_pt": int(preset["sz_half_pt"]) / 2.0,
        "line_spacing_pt": preset["line_dxa"] / 20.0,
        "total_lines": round(total_lines, 1),
        "capacity_lines_per_page": round(lines_per_page, 1),
        "estimated_columns": round(est_cols, 2),
        "estimated_pages": round(est_pages, 3),
        "target_pages": target_pages,
        "delta_lines": round(delta_lines, 1),
        "status": fit_status,
        "total_images": total_images,
        "total_tables": total_tables,
        "table_fit_savings": table_fit_savings,
        "orphan_tail_count": len(orphan_tails),
        "orphan_tails_sample": orphan_tails[:8],
        "math": {
            "formulas": formula_count,
            "tall_formulas": len(tall_formulas),
            "extra_lines_from_tall_formulas": round(sum(t["extra_lines"] for t in tall_formulas), 1),
            "lines_saved_if_compacted": round(sum(t["extra_lines"] - t["compact_extra_lines"]
                                                  for t in tall_formulas if t["compact_latex"]), 1),
            "tall_formulas_sample": tall_formulas[:12],
            "unwrapped_latex_lines": unwrapped_latex_lines,
        },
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
    candidate_map = {c["full_term"]: c["abbreviation"] for c in tier2_candidates}
    sim_abbr_md, _ = apply_abbreviations_to_md(pass1_md, candidate_map)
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

def make_rPr(preset: dict, color: str = COLOR_BLACK, bold: bool = False, italic: bool = False, underline: bool = False, vert: str = "",
             fill: str = ""):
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
    if fill:
        shd = ET.SubElement(rPr, f"{{{NS['w']}}}shd")
        shd.set(f"{{{NS['w']}}}val", "clear")
        shd.set(f"{{{NS['w']}}}color", "auto")
        shd.set(f"{{{NS['w']}}}fill", fill)
    if vert in ("subscript", "superscript"):
        va = ET.SubElement(rPr, f"{{{NS['w']}}}vertAlign")
        va.set(f"{{{NS['w']}}}val", vert)
    return rPr


def make_text_run(text: str, preset: dict, color: str = COLOR_BLACK, bold: bool = False, italic: bool = False, underline: bool = False, vert: str = "",
                  fill: str = ""):
    r = ET.Element(f"{{{NS['w']}}}r")
    r.append(make_rPr(preset, color, bold, italic, underline, vert, fill))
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
        dist_h = "57150" if img_info.get("shorthand") else "114300"
        container = ET.SubElement(drawing, f"{{{NS['wp']}}}anchor", {
            "distT": "0",
            "distB": "0",
            "distL": dist_h,
            "distR": dist_h,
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
        elif wrap_type == "wrapTopAndBottom":
            ET.SubElement(container, f"{{{NS['wp']}}}wrapTopAndBottom")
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


# Inline grammar tokens. Openers must not follow a letter/digit so literal text such as "C++ and C++",
# "2**10" or "x_1__y" is never parsed as formatting; ~sub~ / ^sup^ cannot contain whitespace (Pandoc rule),
# so "~5 and ~10" stays literal; Python dunders (__init__, __repr__, any __name_with_underscore__) stay literal,
# use [b:...] for black bold in that case; a plain lowercase word such as __undirected__ is black bold.
# `code spans` and backslash escapes (\+ \* \_ \~ \^) are always literal.
_DUNDER_NAMES = (
    "init|new|del|repr|str|bytes|format|hash|bool|getattr|getattribute|setattr|delattr|dir|get|set|delete|call|len|"
    "iter|aiter|next|anext|reversed|contains|getitem|setitem|delitem|missing|enter|exit|aenter|aexit|await|eq|ne|lt|"
    "le|gt|ge|add|radd|iadd|sub|rsub|isub|mul|rmul|imul|matmul|truediv|floordiv|mod|divmod|pow|neg|pos|abs|invert|"
    "and|or|xor|lshift|rshift|round|index|int|float|complex|name|main|doc|file|dict|class|slots|module|all|version|"
    "future|builtins|annotations|qualname|path|package|loader|spec|cached|mro|bases|subclasses|weakref|sizeof|"
    "reduce|copy|deepcopy|getstate|setstate|fspath|length_hint"
)
# A dunder: a known Python special name, or any lowercase name with an inner underscore (__post_init__)
_DUNDER_LOOKAHEAD = rf"(?:(?:{_DUNDER_NAMES})|[a-z0-9]+_[a-z0-9_]*)__(?![A-Za-z0-9_])"
TOKEN_RE = re.compile(
    r"(`[^`]+`"
    r"|(?<![\\$\w])\$(?=\S)(?:[^$\\]|\\.)+?(?<=\S)\$(?![\d$])"
    r"|\\[*+_~^\[\]`|]"
    r"|(?<![A-Za-z0-9+])\+\+\*\*(?:(?!\*\*\+\+).)+\*\*\+\+"
    r"|(?<![A-Za-z0-9+])\+\+(?=\S)(?:(?!\+\+).)+?\+\+(?![A-Za-z0-9])"
    r"|\[blue-b:[^\]]+\]|\[orange:[^\]]+\]|\[b:[^\]]+\]"
    r"|(?<![A-Za-z0-9*])\*\*\*(?=\S)(?:(?!\*\*\*).)+\*\*\*"
    r"|(?<![A-Za-z0-9*])\*\*(?=\S)(?:(?!\*\*).)+\*\*"
    rf"|(?<![A-Za-z0-9_])__(?!{_DUNDER_LOOKAHEAD})(?=\S)(?:(?!__).)+__(?![A-Za-z0-9_])"
    r"|~[^~\s]+~|\^[^^\s]+\^)"
)


_SPAN_RE = re.compile(r"(\+\+\*\*|\+\+|\*\*\*|\*\*|__)(.+?)(\*\*\+\+|\+\+|\*\*\*|\*\*|__)")
_MATH_IN_SPAN_RE = re.compile(r"(?<![\\$\w])\$(?=\S)(?:[^$\\]|\\.)+?(?<=\S)\$(?![\d$])")
_SPAN_PAIRS = {"++**": "**++", "++": "++", "***": "***", "**": "**", "__": "__"}


def _lift_math_out_of_spans(s: str) -> str:
    """A $formula$ inside a styled span (++key++, __label__, ***concept***) cannot be parsed as one token, so it
    printed as raw LaTeX. Close the span around each formula: the formula renders as a real equation and the text
    on either side keeps its style. "++the test $t=b_1/SE$ decides++" -> "++the test++ $t=b_1/SE$ ++decides++"."""
    if "$" not in s:
        return s

    def fix(m):
        op, inner, cl = m.group(1), m.group(2), m.group(3)
        if _SPAN_PAIRS.get(op) != cl or not _MATH_IN_SPAN_RE.search(inner):
            return m.group(0)
        out, pos = [], 0
        for mm in _MATH_IN_SPAN_RE.finditer(inner):
            before = inner[pos:mm.start()]
            if before.strip():
                lead, core, trail = re.match(r"(\s*)(.*?)(\s*)$", before, re.S).groups()
                out.append(f"{lead}{op}{core}{cl}{trail}")
            else:
                out.append(before)
            out.append(mm.group(0))
            pos = mm.end()
        after = inner[pos:]
        if after.strip():
            lead, core, trail = re.match(r"(\s*)(.*?)(\s*)$", after, re.S).groups()
            out.append(f"{lead}{op}{core}{cl}{trail}")
        else:
            out.append(after)
        return "".join(out)

    return _SPAN_RE.sub(fix, s)


def _token_split(s: str) -> list:
    return TOKEN_RE.split(_lift_math_out_of_spans(s))


def _classify_token(part: str):
    """Return (rendered_text, style) for one TOKEN_RE.split() piece; style is None for plain text."""
    if part.startswith("`") and part.endswith("`") and len(part) >= 2:
        return part[1:-1], None
    if part.startswith("$") and part.endswith("$") and len(part) >= 3:
        return latex_plain_text(part[1:-1]), {"math": part[1:-1]}
    if len(part) == 2 and part.startswith("\\"):
        return part[1], None
    if part.startswith("++**") and part.endswith("**++"):
        return part[4:-4], _role_style("key_phrase", bold=True)
    if part.startswith("++") and part.endswith("++") and len(part) > 4:
        return part[2:-2], _role_style("key_phrase")
    if part.startswith("[blue-b:") and part.endswith("]"):
        return part[8:-1], _role_style("heading")
    if part.startswith("[orange:") and part.endswith("]"):
        return part[8:-1], {"color": STYLE["concept"]["color"]}
    if part.startswith("[b:") and part.endswith("]"):
        return part[3:-1], _role_style("label")
    if part.startswith("***") and part.endswith("***") and len(part) > 6:
        return part[3:-3].strip("*_"), _role_style("concept")
    if part.startswith("**") and part.endswith("**") and len(part) > 4:
        return part[2:-2].strip("*_"), _role_style("concept")
    if part.startswith("__") and part.endswith("__") and len(part) > 4 \
            and not re.fullmatch("__" + _DUNDER_LOOKAHEAD, part):   # a lone __init__ is literal text
        return part[2:-2], _role_style("label")
    if part.startswith("~") and part.endswith("~") and len(part) > 2:
        return part[1:-1], {"vert": "subscript"}
    if part.startswith("^") and part.endswith("^") and len(part) > 2:
        return part[1:-1], {"vert": "superscript"}
    return part, None


# Sub/superscripts and escapes inside a styled span (__Why c~i~≥0:__, ++y~j~ ≥ y~i~++, ***B^-1^***)
_INNER_RE = re.compile(r"(~[^~\s]+~|\^[^^\s]+\^|\\[*+_~^\[\]`|])")


def _inner_pieces(text: str) -> list:
    """[(text, vert)] for the inside of a styled span: ~sub~ / ^sup^ become subscript / superscript pieces."""
    out = []
    for piece in _INNER_RE.split(text):
        if not piece:
            continue
        if len(piece) > 2 and piece[0] == piece[-1] == "~":
            out.append((piece[1:-1], "subscript"))
        elif len(piece) > 2 and piece[0] == piece[-1] == "^":
            out.append((piece[1:-1], "superscript"))
        elif len(piece) == 2 and piece[0] == "\\":
            out.append((piece[1], ""))
        else:
            out.append((piece, ""))
    return out


def _token_inner_text(part: str) -> str:
    text, style = _classify_token(part)
    if style and "math" not in style and "vert" not in style:
        return "".join(t for t, _ in _inner_pieces(text))
    return text


# Word math is set in Cambria Math at the body size. A formula up to MATH_EXACT_MAX_EM tall (plain symbols,
# simple sub/superscripts, like vertAlign text) fits the normal exact 7pt / 6pt line. A taller one (stacked
# fraction, root over a fraction, cases, matrix) gets its own exact line height computed from the formula:
# measured in Word, an "at least" line jumps to Cambria Math's natural height (~2.2 body lines) for ANY such
# formula, while an exact line sized to the formula prints it unclipped in fewer lines.
# Word keeps the baseline near the bottom of an exact line (body-text descent below it), so the part of a
# formula that hangs lower than that would overprint the next paragraph: it is reserved as "space after".
MATH_EXACT_MAX_EM = 1.3
MATH_LINE_SCALE = 1.05   # safety factor on the measured formula box (checked against Word PDF output)
_TEXT_DESCENT_EM = 0.22


def math_spacing_dxa(text: str, preset: dict):
    """(exact line height, space after) in dxa for a paragraph holding tall formulas, or None if it fits."""
    boxes = [measure_latex(m) for m in find_math_spans(text)]
    if not boxes or max(b["height_em"] for b in boxes) <= MATH_EXACT_MAX_EM:
        return None
    font_dxa = int(preset["sz_half_pt"]) * 10  # half-points -> twentieths of a point
    ascent = max([0.72] + [b["ascent_em"] for b in boxes])
    descent = max([_TEXT_DESCENT_EM] + [b["descent_em"] for b in boxes])
    # The line holds the ascent; a descent deeper than body text goes into the next line's spare top room
    # (inside the paragraph, since ascent - 0.72 >= descent - 0.22 for centred formulas) or into "space after".
    line = max(preset["line_dxa"], int(math.ceil((ascent + _TEXT_DESCENT_EM) * font_dxa * MATH_LINE_SCALE)))
    after = int(math.ceil(max(0.0, descent - _TEXT_DESCENT_EM) * font_dxa * MATH_LINE_SCALE))
    return line, after


def math_line_dxa(text: str, preset: dict):
    """Exact line height (dxa) for a paragraph holding tall formulas, or None when the normal line fits."""
    sp = math_spacing_dxa(text, preset)
    return sp[0] if sp else None


def math_paragraph_extra_lines(text: str, printed_lines: int, preset: dict) -> float:
    """Body lines a paragraph costs beyond printed_lines because of its tall formulas."""
    sp = math_spacing_dxa(text, preset)
    if not sp:
        return 0.0
    line, after = sp
    return max(1, printed_lines) * (line / float(preset["line_dxa"]) - 1.0) + after / float(preset["line_dxa"])


def find_math_spans(text: str) -> list:
    """LaTeX sources of all $...$ formulas in a line (code spans and escapes excluded)."""
    return [part[1:-1] for part in _token_split(text)
            if part and part.startswith("$") and part.endswith("$") and len(part) >= 3]


def math_extra_lines(latex: str, preset: dict = None) -> float:
    """Extra body lines a formula costs on a one-line paragraph (0 when it fits the normal line)."""
    return math_paragraph_extra_lines(f"${latex}$", 1, preset or PRESETS["en"])


def append_inline_runs(p_el, md_str: str, preset: dict, default_color: str = COLOR_BLACK, default_bold: bool = False,
                       default_fill: str = ""):
    """Parse inline Markdown formatting tokens and append <w:r> elements to <w:p>.

    default_fill (a class-title banner): every run gets the banner's colour, bold and fill so the band stays one
    piece; only italic, underline and sub/superscript of inner tokens are kept.
    """
    for part in _token_split(md_str):
        if not part:
            continue
        text, style = _classify_token(part)
        if default_fill and not (style and "math" in style):
            style = style or {}
            pieces = _inner_pieces(text) if style and "vert" not in style else [(text, style.get("vert", ""))]
            for t, vert in pieces:
                p_el.append(make_text_run(t, preset, default_color, bold=default_bold, italic=style.get("italic", False),
                                          underline=style.get("underline", False), vert=vert, fill=default_fill))
        elif style and "math" in style:
            p_el.append(latex_to_omml(style["math"], preset["sz_half_pt"])[0])
        elif style is None or "color" not in style:
            # Plain text, code spans, escapes and sub/superscripts inherit the paragraph's default look
            p_el.append(make_text_run(text, preset, default_color, bold=default_bold, vert=(style or {}).get("vert", "")))
        else:
            for t, vert in _inner_pieces(text):
                p_el.append(make_text_run(
                    t, preset, style["color"],
                    bold=style.get("bold", False), italic=style.get("italic", False),
                    underline=style.get("underline", False), vert=vert,
                ))


def build_paragraph_el(line: str, preset: dict, assets_base: Path, register_image_fn, in_table: bool = False):
    """Build a <w:p> element from a single line of draft.md."""
    p = ET.Element(f"{{{NS['w']}}}p")
    pPr = ET.SubElement(p, f"{{{NS['w']}}}pPr")

    imgs, txt = split_md_images_and_text(line)
    # A title line ("# " / "## ", not a "## Lead:: body" line) stays in the same column as the next paragraph's
    # first line, so a heading is never stranded alone at a column bottom.
    if not in_table and re.match(r"#{1,6}\s", txt) and "::" not in txt:
        ET.SubElement(pPr, f"{{{NS['w']}}}keepNext")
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

    # Parse image drawing runs first so we know if <wp:inline> is present
    parsed_imgs = [parse_image_tag(tag, assets_base) for tag in imgs]
    parsed_imgs = [pi for pi in parsed_imgs if pi is not None]
    inline_imgs = [pi for pi in parsed_imgs if pi["mode"] == "inline"]
    if len(inline_imgs) > 1:
        total_cx = sum(pi["cx"] for pi in inline_imgs)
        if total_cx > COL_W_EMU:
            ratio = float(COL_W_EMU) / float(total_cx)
            for pi in inline_imgs:
                pi["cx"] = int(pi["cx"] * ratio)
                pi["cy"] = int(pi["cy"] * ratio)

    spacing = ET.SubElement(pPr, f"{{{NS['w']}}}spacing")
    if not in_table:
        spacing.set(f"{{{NS['w']}}}after", "0")
    # A tall formula sets its own exact line height ("at least" would give Cambria Math's ~2.2-line natural height)
    math_sp = math_spacing_dxa(txt, preset)
    spacing.set(f"{{{NS['w']}}}line", str(math_sp[0] if math_sp else preset["line_dxa"]))
    if math_sp and (math_sp[1] or in_table):
        # In a table cell the row border sits right under the text, so a deep formula gets 1 pt more room
        spacing.set(f"{{{NS['w']}}}after", str(math_sp[1] + (TABLE_MATH_PAD_DXA if in_table else 0)))
    # Never use lineRule="exact" on paragraphs containing <wp:inline> drawings, as Word clips inline images to 7pt!
    spacing.set(f"{{{NS['w']}}}lineRule", "auto" if inline_imgs else "exact")
    pPr.append(make_rPr(preset))

    for pi in parsed_imgs:
        rid, doc_pr_id = register_image_fn(pi["path"])
        p.append(make_drawing_run(pi, rid, doc_pr_id, preset))

    # Add text runs (### and deeper Markdown headings render like ## concept headers)
    txt = re.sub(r"^#{3,6}\s+", "## ", txt)
    if txt.startswith("# "):
        t = STYLE["class_title"]
        append_inline_runs(p, txt[2:], preset, default_color=t["color"], default_bold=t["bold"],
                           default_fill=t.get("fill", ""))
    elif txt.startswith("## "):
        body_part = txt[3:]
        if "::" in body_part:
            lead, rest = body_part.split("::", 1)
            h = STYLE["heading"]
            p.append(make_text_run(lead, preset, h["color"], bold=h["bold"], italic=h["italic"], underline=h["underline"]))
            append_inline_runs(p, rest, preset, default_color=COLOR_BLACK, default_bold=False)
        else:
            append_inline_runs(p, body_part, preset, default_color=STYLE["heading"]["color"],
                               default_bold=STYLE["heading"]["bold"])
    else:
        append_inline_runs(p, txt, preset, default_color=COLOR_BLACK, default_bold=False)

    # A paragraph that holds nothing but a formula (typically a table cell) is laid out by Word as a *display*
    # equation: full-size fractions, centred, taller than the inline formula the line height was measured for,
    # so it overprints the row below. A zero-width space before it keeps Word in inline mode.
    maths = [c for c in p if c.tag == f"{{{M_NS}}}oMath"]
    has_text = any((t.text or "").strip() for t in p.iter(f"{{{NS['w']}}}t"))
    if maths and not has_text:
        zw = make_text_run("​", preset, COLOR_BLACK)
        p.insert(list(p).index(maths[0]), zw)

    return p


def split_table_row(row_line: str) -> list:
    """Split a Markdown table row into stripped cells, honouring escaped pipes (\\|) inside cells."""
    inner = row_line.strip()
    if inner.startswith("|"):
        inner = inner[1:]
    if inner.endswith("|") and not inner.endswith("\\|"):
        inner = inner[:-1]
    return [c.strip() for c in re.split(r"(?<!\\)\|", inner)]


# Word's default cell padding (108 dxa = 0.19 cm each side) eats ~22% of a 960-dxa column, so short entries
# such as "-1" wrap. build writes 30 dxa each side (<w:tblCellMar>); the line model uses the same number.
TABLE_CELL_SIDE_DXA = 30
TABLE_MATH_PAD_DXA = 20   # 1 pt below a tall formula in a table cell (the row border is right under it)
TABLE_CELL_MARGIN_DXA = 2 * TABLE_CELL_SIDE_DXA   # left + right padding of every cell the builder writes
TABLE_MIN_COL_DXA = 400        # narrowest column: about 4 characters of text after the padding
# Body text is calibrated as characters / line, which already absorbs the space lost at the end of each wrapped
# line (half a word on average). Cells are wrapped word by word, so they use the raw width per character.
CELL_WRAP_GAIN = 1.04
_WRAP_TOKEN_RE = re.compile(r"[一-鿿　-〿＀-￯]|[^\s一-鿿　-〿＀-￯]+")


# Times New Roman advance widths (Adobe Times-Roman metrics, 1/1000 em) for ASCII. Table cells are narrow, so
# "ill" vs "WWW" matters there: cells are measured with these widths, scaled by the average width of real table
# text (0.4146 em per character over 41,681 characters of test and user drafts) so average text keeps its length.
_TIMES_W = dict(zip(" !\"#$%&'()*+,-./0123456789:;<=>?@ABCDEFGHIJKLMNOPQRSTUVWXYZ[\\]^_`abcdefghijklmnopqrstuvwxyz{|}~",
    [250, 333, 408, 500, 500, 833, 778, 333, 333, 333, 500, 564, 250, 333, 250, 278] + [500] * 10
    + [278, 278, 564, 564, 564, 444, 921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722,
       556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500, 333, 444, 500, 444, 500, 444,
       333, 500, 500, 278, 278, 500, 278, 778, 500, 500, 500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480,
       200, 480, 541]))
_TIMES_AVG_EM = 0.4146
_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]")


def measured_char_len(text: str, lang: str) -> float:
    """Like effective_char_len, but Latin text is measured with Times New Roman widths (for table cells)."""
    cjk = len(_CJK_RE.findall(text))
    latin = sum(_TIMES_W.get(ch, 500) for ch in text if not _CJK_RE.match(ch)) / 1000.0 / _TIMES_AVG_EM
    return cjk * 1.0 + latin * (ZH_LATIN_WEIGHT if lang == "zh" else 1.0)


def _cell_capacity(width_dxa: float, preset: dict) -> float:
    """Characters (CJK units for zh) that fit on one line of a cell `width_dxa` wide."""
    return max(1.0, preset["chars_per_full_line"] * CELL_WRAP_GAIN * (width_dxa - TABLE_CELL_MARGIN_DXA) / COL_W_DXA)


def _wrapped_lines(text: str, capacity: float, lang: str, measured: bool = False) -> int:
    """Lines one paragraph takes when wrapped word by word (CJK characters break anywhere; a word longer
    than the line is broken, as Word does). measured=True uses real font widths (table cells)."""
    length = measured_char_len if measured else effective_char_len
    space = length(" ", lang)
    lines, used = 1, 0.0
    for tok in _WRAP_TOKEN_RE.findall(text):
        w = length(tok, lang)
        gap = space if used and not re.match(r"[一-鿿　-〿＀-￯]", tok) else 0.0
        if used + gap + w <= capacity:
            used += gap + w
        elif w <= capacity:
            lines, used = lines + 1, w
        else:
            if used:
                lines += 1
            lines += int(w // capacity)
            used = w - capacity * int(w // capacity)
            if used == 0:
                lines -= 1
                used = capacity
    return lines


def table_cell_lines(cell_md: str, width_dxa: float, preset: dict, lang: str) -> float:
    """Body lines a table cell needs: each <br> part is its own paragraph; tall formulas add their extra."""
    cap = _cell_capacity(width_dxa, preset)
    total = 0.0
    for part in (cell_md.split("<br>") if cell_md else [""]):
        clean = strip_md_formatting(part).strip()
        printed = _wrapped_lines(clean, cap, lang, measured=True) if clean else 1
        total += printed + math_paragraph_extra_lines(part, printed, preset)
        if math_spacing_dxa(part, preset):
            total += TABLE_MATH_PAD_DXA / float(preset["line_dxa"])   # the builder's extra 1 pt under the formula
    return max(1.0, total)


# TableGrid draws a 0.5 pt (sz=4) border above, between and below rows, and Word adds each to the row height.
# Measured on a Word-made 2-page sheet: tables of 4-7 rows ran 0.4-0.6 lines over a border-free model,
# = (rows + 1) x 0.5 pt / 7 pt.
TABLE_BORDER_PT = 0.5


def table_lines(rows: list, widths: list, preset: dict, lang: str) -> float:
    """Body lines a whole table needs: every row is as tall as its tallest cell, plus the row borders."""
    border_lines = (len(rows) + 1) * TABLE_BORDER_PT / (preset["line_dxa"] / 20.0) if rows else 0.0
    return sum(max(table_cell_lines(r[i] if i < len(r) else "", widths[i], preset, lang)
                   for i in range(len(widths))) for r in rows) + border_lines


def _fit_total(widths: list, total: int = TABLE_TOTAL_W_DXA) -> list:
    """Scale widths to sum exactly to `total`."""
    s = float(sum(widths)) or 1.0
    out = [int(round(w * total / s)) for w in widths]
    out[-1] += total - sum(out)
    return out


def optimize_table_col_widths(rows: list, preset: dict, lang: str, total: int = TABLE_TOTAL_W_DXA) -> list:
    """Column widths (dxa, summing to `total`) that make the table take the fewest lines.

    Every column first gets room for its longest word, so no word is broken. Then width moves between
    pairs of columns in steps of 480, 240, 120 and 40 dxa whenever the table gets shorter. Ties go to the
    layout with fewer wrapped cell lines overall, which leaves more slack against Word's real line breaks."""
    n = max(len(r) for r in rows)
    if n == 1:
        return [total]
    dxa_per_char = COL_W_DXA / (preset["chars_per_full_line"] * CELL_WRAP_GAIN)
    mins = []
    for i in range(n):
        longest = max((effective_char_len(tok, lang) for r in rows if i < len(r)
                       for tok in _WRAP_TOKEN_RE.findall(strip_md_formatting(r[i].replace("<br>", " ")))), default=1.0)
        mins.append(max(TABLE_MIN_COL_DXA, int(math.ceil(longest * dxa_per_char + TABLE_CELL_MARGIN_DXA))))
    if sum(mins) > total:
        mins = [max(TABLE_MIN_COL_DXA, int(m * total / sum(mins))) for m in mins]

    def score(w):
        cells = [[table_cell_lines(r[i] if i < len(r) else "", w[i], preset, lang) for i in range(n)] for r in rows]
        return (sum(max(c) for c in cells), sum(sum(c) for c in cells))

    def clamp(w):
        w = [max(m, x) for m, x in zip(mins, w)]
        over = sum(w) - total
        while over > 0:  # take the excess from the columns with the most room above their minimum
            k = max(range(n), key=lambda j: w[j] - mins[j])
            take = min(over, w[k] - mins[k])
            if take <= 0:
                break
            w[k] -= take
            over -= take
        return _fit_total(w, total)

    text_len = [sum(effective_char_len(strip_md_formatting(r[i]), lang) for r in rows if i < len(r)) + 1 for i in range(n)]
    starts = [compute_table_col_widths(rows), [total // n] * n, [total * t / sum(text_len) for t in text_len]]
    best_w, best_s = None, None
    for start in starts:
        w = clamp([int(x) for x in start])
        s = score(w)
        for step in (480, 240, 120, 40):
            improved = True
            while improved:
                improved = False
                for i in range(n):
                    for j in range(n):
                        if i == j or w[j] - step < mins[j]:
                            continue
                        cand = list(w)
                        cand[i] += step
                        cand[j] -= step
                        cs = score(cand)
                        if cs < s:
                            w, s, improved = cand, cs, True
        if best_s is None or s < best_s:
            best_w, best_s = w, s
    return best_w


def table_wording_hints(rows: list, widths: list, preset: dict, lang: str, max_cut: int = 15) -> list:
    """Rows that would be one line shorter if their single tallest cell lost a few characters.
    Each hint: row (1 = first row), column, the cell, its lines, characters to cut. For the user to decide."""
    hints = []
    for r_i, r in enumerate(rows):
        cells = [table_cell_lines(r[i] if i < len(r) else "", widths[i], preset, lang) for i in range(len(widths))]
        h = max(cells)
        tallest = [i for i, c in enumerate(cells) if c == h]
        if h <= 1 or len(tallest) != 1:
            continue
        i = tallest[0]
        text = strip_md_formatting(r[i].replace("<br>", " "))
        for cut in range(1, max_cut + 1):
            if table_cell_lines(text[:-cut], widths[i], preset, lang) < h:
                hints.append({"row": r_i + 1, "column": i + 1, "cell": text[:80], "lines": h, "cut_chars": cut,
                              "saves_lines": 1})
                break
    return hints


def compute_table_col_widths(rows: list, explicit_cols: list = None, preset: dict = None, lang: str = None) -> list:
    """Column widths summing to 3840 dxa: explicit_cols (scaled to the column) when given, else the
    fewest-lines widths when preset/lang are given, else the text-length proportion."""
    num_cols = max(len(r) for r in rows)
    if explicit_cols and len(explicit_cols) == num_cols:
        # Widths copied from a rough document were set for its own page width; keep the proportions only
        if abs(sum(explicit_cols) - TABLE_TOTAL_W_DXA) > 0.02 * TABLE_TOTAL_W_DXA:
            return _fit_total(explicit_cols)
        return explicit_cols
    if preset is not None and lang:
        return optimize_table_col_widths(rows, preset, lang)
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


def build_table_el(rows: list, preset: dict, assets_base: Path, register_image_fn, explicit_cols: list = None,
                   lang: str = "en", float_spec: tuple = None):
    """Build a compact <w:tbl> element with TableGrid styling summing to 3840 dxa; with float_spec ('right'|'left',
    width_dxa) a narrower table floats at that side and the following paragraphs wrap beside it."""
    tbl = ET.Element(f"{{{NS['w']}}}tbl")
    tblPr = ET.SubElement(tbl, f"{{{NS['w']}}}tblPr")
    tblStyle = ET.SubElement(tblPr, f"{{{NS['w']}}}tblStyle")
    tblStyle.set(f"{{{NS['w']}}}val", "TableGrid")
    if float_spec:
        side, _ = float_spec
        ET.SubElement(tblPr, f"{{{NS['w']}}}tblpPr", {
            f"{{{NS['w']}}}leftFromText": str(TABLE_FLOAT_GAP_DXA if side == "right" else 0),
            f"{{{NS['w']}}}rightFromText": str(TABLE_FLOAT_GAP_DXA if side == "left" else 0),
            f"{{{NS['w']}}}vertAnchor": "text", f"{{{NS['w']}}}horzAnchor": "text",
            f"{{{NS['w']}}}tblpXSpec": side, f"{{{NS['w']}}}tblpY": "1"})
        ET.SubElement(tblPr, f"{{{NS['w']}}}tblOverlap", {f"{{{NS['w']}}}val": "never"})
    tblW = ET.SubElement(tblPr, f"{{{NS['w']}}}tblW")
    tblW.set(f"{{{NS['w']}}}w", "0")
    tblW.set(f"{{{NS['w']}}}type", "auto")
    # Fixed layout: Word keeps the computed column widths instead of re-balancing them by content
    ET.SubElement(tblPr, f"{{{NS['w']}}}tblLayout", {f"{{{NS['w']}}}type": "fixed"})
    tblCellMar = ET.SubElement(tblPr, f"{{{NS['w']}}}tblCellMar")   # schema order: before tblLook
    for side, width in (("top", 0), ("left", TABLE_CELL_SIDE_DXA), ("bottom", 0), ("right", TABLE_CELL_SIDE_DXA)):
        ET.SubElement(tblCellMar, f"{{{NS['w']}}}{side}", {f"{{{NS['w']}}}w": str(width), f"{{{NS['w']}}}type": "dxa"})
    tblLook = ET.SubElement(tblPr, f"{{{NS['w']}}}tblLook", {
        f"{{{NS['w']}}}val": "04A0",
        f"{{{NS['w']}}}firstRow": "1",
        f"{{{NS['w']}}}lastRow": "0",
        f"{{{NS['w']}}}firstColumn": "1",
        f"{{{NS['w']}}}lastColumn": "0",
        f"{{{NS['w']}}}noHBand": "0",
        f"{{{NS['w']}}}noVBand": "1",
    })

    if float_spec:
        fw = float_spec[1]
        col_widths = _fit_total(explicit_cols, fw) if explicit_cols else optimize_table_col_widths(rows, preset, lang, total=fw)
    else:
        col_widths = compute_table_col_widths(rows, explicit_cols, preset, lang)
    tblGrid = ET.SubElement(tbl, f"{{{NS['w']}}}tblGrid")
    for cw in col_widths:
        gc = ET.SubElement(tblGrid, f"{{{NS['w']}}}gridCol")
        gc.set(f"{{{NS['w']}}}w", str(cw))

    for row_i, r_cells in enumerate(rows):
        tr = ET.SubElement(tbl, f"{{{NS['w']}}}tr")
        if row_i == 0 and len(rows) > 1:
            # Header row: never split, repeated by Word when the table breaks, and kept with the first body row
            # (keepNext on its paragraphs) so it is never stranded alone at a column bottom.
            trPr = ET.SubElement(tr, f"{{{NS['w']}}}trPr")
            ET.SubElement(trPr, f"{{{NS['w']}}}cantSplit")
            ET.SubElement(trPr, f"{{{NS['w']}}}tblHeader")
        for c_i in range(len(col_widths)):
            cell_md = r_cells[c_i] if c_i < len(r_cells) else ""
            tc = ET.SubElement(tr, f"{{{NS['w']}}}tc")
            tcPr = ET.SubElement(tc, f"{{{NS['w']}}}tcPr")
            tcW = ET.SubElement(tcPr, f"{{{NS['w']}}}tcW")
            tcW.set(f"{{{NS['w']}}}w", str(col_widths[c_i]))
            tcW.set(f"{{{NS['w']}}}type", "dxa")

            sub_paras = cell_md.split("<br>") if cell_md else [""]
            for sp in sub_paras:
                cell_p = build_paragraph_el(sp.strip(), preset, assets_base, register_image_fn, in_table=True)
                if row_i == 0 and len(rows) > 1:
                    cell_p.find("w:pPr", NS).insert(0, ET.Element(f"{{{NS['w']}}}keepNext"))
                tc.append(cell_p)

    return tbl


IMAGE_CONTENT_TYPES = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif"}


def _add_credit_to_core_xml(core_xml: bytes) -> bytes:
    """Write CREDIT_TEXT as <dc:description> (Word's "Comments" property), replacing any existing one."""
    xml = core_xml.decode("utf-8")
    xml = re.sub(r"<dc:description>.*?</dc:description>|<dc:description\s*/>", "", xml, flags=re.S)
    credit = CREDIT_TEXT.replace("&", "&amp;").replace("<", "&lt;")
    xml = xml.replace("</cp:coreProperties>", f"<dc:description>{credit}</dc:description></cp:coreProperties>")
    return xml.encode("utf-8")


def _add_image_content_types(ct_xml: bytes, used_exts: set) -> bytes:
    """Declare a <Default> content type for every embedded image extension; Word reports
    'unreadable content' for a .jpg part when the template only declares png."""
    text = ct_xml.decode("utf-8")
    declared = {e.lower() for e in re.findall(r'Default Extension="([^"]+)"', text)}
    additions = "".join(
        f'<Default Extension="{ext}" ContentType="{IMAGE_CONTENT_TYPES[ext]}"/>'
        for ext in sorted(used_exts)
        if ext in IMAGE_CONTENT_TYPES and ext not in declared
    )
    return text.replace("</Types>", additions + "</Types>").encode("utf-8") if additions else ct_xml


_TEMPLATE_CACHE = {}


def resolve_template(template_path: Path) -> Path:
    """Return a .docx path for the template. The bundled template is stored as text (assets/template.json:
    part name -> XML) because some skill stores (e.g. RED SkillHub) refuse binary .docx files; it is zipped
    into a temporary .docx once per run. A .docx passed with --template is used as it is."""
    template_path = Path(template_path)
    if template_path.suffix.lower() != ".json":
        return template_path
    key = str(template_path.resolve())
    if key not in _TEMPLATE_CACHE or not _TEMPLATE_CACHE[key].exists():
        parts = json.loads(template_path.read_text(encoding="utf-8"))["parts"]
        out = Path(tempfile.mkdtemp(prefix="jist-template-")) / "template.docx"
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for name, xml in parts.items():
                z.writestr(name, xml.encode("utf-8"))
        _TEMPLATE_CACHE[key] = out
    return _TEMPLATE_CACHE[key]


def compile_draft_to_docx(draft_path: Path, output_docx_path: Path, template_docx_path: Path, lang: str = "auto", target_pages: int = 1) -> dict:
    """Compile draft.md + assets/ into a 4-column A4 Landscape .docx file."""
    # Build compiles the draft exactly as the user approved it; style normalization only happens in
    # estimate/condense, where its effect is reported, never silently at build time.
    template_docx_path = resolve_template(template_docx_path)
    md_text = draft_path.read_text(encoding="utf-8")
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

    raw_lines = resolve_draft_layout_lines(md_text.splitlines(), assets_base, preset, resolved_lang)
    idx = 0
    curr_table_cols = None
    curr_table_float = None
    while idx < len(raw_lines):
        line = raw_lines[idx]
        stripped = line.strip()

        m_tcols = re.match(r"<!--\s*table-cols:\s*([0-9,]+)\s*-->", stripped)
        if m_tcols:
            curr_table_cols = [int(x) for x in m_tcols.group(1).split(",") if x.strip().isdigit()]
            idx += 1
            continue
        if parse_table_float(stripped):
            curr_table_float = parse_table_float(stripped)
            idx += 1
            continue

        # Blank lines only separate Markdown paragraphs; an empty Word paragraph would waste a full line
        if not stripped or stripped.startswith("<!--"):
            idx += 1
            continue

        if stripped.startswith("|") and stripped.endswith("|"):
            table_rows = []
            while idx < len(raw_lines) and raw_lines[idx].strip().startswith("|"):
                cells = [c.replace("\\|", "|") for c in split_table_row(raw_lines[idx])]
                if not all(re.fullmatch(r"-+", c.replace(":", "")) for c in cells if c):
                    table_rows.append(cells)
                idx += 1
            if table_rows:
                body.append(build_table_el(table_rows, preset, assets_base, register_image, curr_table_cols,
                                           resolved_lang, float_spec=curr_table_float))
            curr_table_cols = None
            curr_table_float = None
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
                if item.filename == "[Content_Types].xml":
                    used_exts = {Path(media_name).suffix.lstrip(".") for _, (_, media_name, _) in image_registry.items()}
                    zout.writestr(item, _add_image_content_types(zin.read(item.filename), used_exts))
                    continue
                if item.filename == "docProps/core.xml":
                    zout.writestr(item, _add_credit_to_core_xml(zin.read(item.filename)))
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
        "missing_images": [str(p) for _, (_, _, p) in image_registry.items() if not p.exists()],
        "estimate": est,
    }


# ============================================================================
# 7. VERIFY (.docx Structural, Page-Fit, Image, Table & Color Audit)
# ============================================================================

WORD_APP_PATH = Path("/Applications/Microsoft Word.app")
# Word is sandboxed: opening a file outside its own container makes it ask the user to "Grant File Access".
# Files inside the container's tmp folder open silently.
WORD_SANDBOX_TMP = Path.home() / "Library" / "Containers" / "com.microsoft.Word" / "Data" / "tmp"


def _word_is_running() -> bool:
    import subprocess
    out = subprocess.run(["osascript", "-e", 'application "Microsoft Word" is running'],
                         capture_output=True, text=True, timeout=30)
    return out.stdout.strip() == "true"

_WORD_MEASURE_SCRIPT = """
on run argv
    set docPath to item 1 of argv
    -- "1" when the caller started Word hidden for this measurement and wants it closed afterwards
    set quitAfter to (item 2 of argv) is "1"
    set docName to item 3 of argv
    set d to missing value
    with timeout of 300 seconds
        tell application "Microsoft Word"
            try
                open POSIX file docPath
                -- Wait for OUR copy by name: the user may have other documents open, so never 'active document'
                repeat 120 times
                    try
                        set d to document docName
                        exit repeat
                    end try
                    delay 0.5
                end repeat
                if d is missing value then error "document did not open"
                -- Wait until background pagination has settled
                repeat 60 times
                    set p1 to compute statistics d statistic statistic pages
                    delay 0.5
                    if (compute statistics d statistic statistic pages) = p1 then exit repeat
                end repeat
                set e to end of content of text object of d
                -- Step back over paragraph marks, end-of-cell/row marks and spaces: a sheet that ends in a table
                -- ends with an empty paragraph whose position says nothing about where the printed text stops
                set k to e
                repeat 400 times
                    if k < 2 then exit repeat
                    set ch to content of (create range d start (k - 1) end k)
                    if ch is not in {return, linefeed, space, tab, (ASCII character 7), (ASCII character 13), ""} then exit repeat
                    set k to k - 1
                end repeat
                set r to create range d start (k - 1) end k
                set lastPage to get range information r information type active end page number
                set h to get range information r information type horizontal position relative to page
                set v to get range information r information type vertical position relative to page
                set n to compute statistics d statistic statistic pages
                close document docName saving no
                if quitAfter then quit saving no
            on error errMsg
                -- Never leave the temp document (or a Word we started) open after a failure
                try
                    if d is not missing value then close document docName saving no
                end try
                if quitAfter then quit saving no
                error errMsg
            end try
        end tell
    end timeout
    return (n as text) & "," & (lastPage as text) & "," & (h as text) & "," & (v as text)
end run
"""


_WORD_PDF_SCRIPT = """
on run argv
    set docPath to item 1 of argv
    set pdfPath to item 2 of argv
    set quitAfter to (item 3 of argv) is "1"
    set docName to item 4 of argv
    set d to missing value
    with timeout of 300 seconds
        tell application "Microsoft Word"
            try
                open POSIX file docPath
                repeat 120 times
                    try
                        set d to document docName
                        exit repeat
                    end try
                    delay 0.5
                end repeat
                if d is missing value then error "document did not open"
                save as d file name pdfPath file format format PDF
                close document docName saving no
                if quitAfter then quit saving no
            on error errMsg
                try
                    if d is not missing value then close document docName saving no
                end try
                if quitAfter then quit saving no
                error errMsg
            end try
        end tell
    end timeout
end run
"""


def export_pdf(docx_path: Path, out_pdf: Path) -> dict:
    """Export a .docx to PDF exactly as Microsoft Word lays it out (macOS + Word). Works on a copy inside Word's
    sandbox folder (no file-access prompt); the PDF bytes are copied out, so no sandbox attributes follow it."""
    if sys.platform != "darwin" or not WORD_APP_PATH.exists() or not shutil.which("osascript"):
        return {"exported": False, "reason": "Microsoft Word for macOS not available"}
    import subprocess
    sandbox_parent = WORD_SANDBOX_TMP if WORD_SANDBOX_TMP.is_dir() else None
    tmp_dir = Path(tempfile.mkdtemp(prefix="jist_pdf_", dir=sandbox_parent))
    try:
        tmp_docx = tmp_dir / f"jist_export_{int(time.time() * 1000)}.docx"
        tmp_pdf = tmp_docx.with_suffix(".pdf")
        tmp_docx.write_bytes(Path(docx_path).read_bytes())
        started_here = not _word_is_running()
        if started_here:
            subprocess.run(["open", "-g", "-j", "-a", str(WORD_APP_PATH)], capture_output=True, timeout=60)
            for _ in range(60):
                if _word_is_running():
                    break
                time.sleep(0.5)
        proc = subprocess.run(["osascript", "-e", _WORD_PDF_SCRIPT, str(tmp_docx), str(tmp_pdf),
                               "1" if started_here else "0", tmp_docx.name], capture_output=True, text=True, timeout=360)
        if proc.returncode != 0 or not tmp_pdf.exists():
            return {"exported": False, "reason": f"Word export failed: {proc.stderr.strip()[:300]}"}
        out_pdf = Path(out_pdf)
        out_pdf.write_bytes(tmp_pdf.read_bytes())
        return {"exported": True, "pdf": str(out_pdf.resolve())}
    except subprocess.TimeoutExpired:
        return {"exported": False, "reason": "Microsoft Word did not respond within 360 s"}
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def render_page_fit(docx_path: Path, target_pages: int = 1) -> dict:
    """Measure real page usage by laying the .docx out in Microsoft Word (macOS, via AppleScript).

    Returns the rendered page count plus where the last character lands (page, column, height), converted
    into filled_pages, e.g. 0.995 = last text ends 98% down column 4 of page 1. The line model in
    estimate_markdown_lines is only an approximation; this is the ground truth Word will print.
    Returns {"renderer": None, "reason": ...} when Word is not available (Windows/Linux, no Office)."""
    if sys.platform != "darwin" or not WORD_APP_PATH.exists() or not shutil.which("osascript"):
        return {"renderer": None, "reason": "Microsoft Word for macOS not available; page fit is a line-model estimate"}
    import subprocess

    # Work on a copy inside Word's sandbox (no "Grant File Access" prompt, no ~$ lock files in the user's folder)
    sandbox_parent = WORD_SANDBOX_TMP if WORD_SANDBOX_TMP.is_dir() else None
    tmp_dir = Path(tempfile.mkdtemp(prefix="cheatsheet_render_", dir=sandbox_parent))
    try:
        tmp_docx = tmp_dir / f"cheatsheet_render_{int(time.time() * 1000)}.docx"
        shutil.copy2(docx_path, tmp_docx)
        started_here = not _word_is_running()
        if started_here:
            # Launch hidden (-j) and in the background (-g) so Word does not take focus
            subprocess.run(["open", "-g", "-j", "-a", str(WORD_APP_PATH)], capture_output=True, timeout=60)
            for _ in range(60):
                if _word_is_running():
                    break
                time.sleep(0.5)
        for attempt in range(3):
            proc = subprocess.run(
                ["osascript", "-e", _WORD_MEASURE_SCRIPT, str(tmp_docx), "1" if started_here else "0", tmp_docx.name],
                capture_output=True, text=True, timeout=360,
            )
            # -2700/-609 "isn't running": a previous call is still quitting Word; wait and retry
            if proc.returncode == 0 or not any(c in proc.stderr for c in ("-2700", "-609", "-600")):
                break
            time.sleep(3)
        if started_here:
            # Return only once Word has fully quit, so a following call does not mistake the
            # still-closing instance for one the user had open (and then leave it running)
            for _ in range(60):
                if not _word_is_running():
                    break
                time.sleep(0.5)
    except subprocess.TimeoutExpired:
        return {"renderer": None, "reason": "Microsoft Word did not respond within 360 s"}
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    if proc.returncode != 0:
        return {"renderer": None, "reason": f"Word automation failed: {proc.stderr.strip()[:300]}"}

    n_pages, last_page, h_pt, v_pt = (float(x) for x in proc.stdout.strip().split(","))
    margin_pt = MARGIN_DXA / 20.0
    col_pitch_pt = (COL_W_DXA + COL_SPACE_DXA) / 20.0
    usable_h_pt = USABLE_H_DXA / 20.0
    column = min(COLS_NUM, max(1, int((h_pt - margin_pt) // col_pitch_pt) + 1))
    col_fill = min(1.0, max(0.0, (v_pt - margin_pt) / usable_h_pt))
    filled_pages = (last_page - 1) + (column - 1 + col_fill) / COLS_NUM
    return {
        "renderer": "microsoft_word",
        "rendered_pages": int(n_pages),
        "last_text_page": int(last_page),
        "last_text_column": column,
        "last_column_fill_pct": round(col_fill * 100, 1),
        "filled_pages": round(filled_pages, 3),
        "fits": int(n_pages) <= target_pages,
    }


# Highlight budget. On the hand-made calibration sheet ~10% of body characters are key phrases (~0.4 spans per
# body paragraph) and ~0.4 concept spans per body paragraph. A real-user test (stats course, Oct 2026) showed
# models over-highlighting at 26% / 3.1 key spans and 0.84 concept spans per paragraph, which the user rejected
# as "too many"; the user's corrected sheet had ~0.14 concept spans per paragraph. Warn above these limits.
MAX_KEY_PHRASE_CHAR_SHARE = 0.15
MAX_KEY_PHRASE_SPANS_PER_PARA = 1.0
MAX_CONCEPT_SPANS_PER_PARA = 0.5
MAX_HEADING_LOOK_PARA_SHARE = 0.10
# Generic lead labels: they open an aspect of a concept but are not themselves a concept worth orange
_GENERIC_LABELS = {"definition", "def", "why", "how", "what", "example", "examples", "e.g.", "note", "notes",
                   "model", "purpose", "goal", "idea", "intuition", "steps", "process", "method", "formula",
                   "result", "results", "summary", "key", "tip", "warning", "limitation", "limitations", "decision",
                   "pros", "cons", "advantages", "disadvantages", "types", "assumptions", "assumption", "logic",
                   "interpretation", "meaning", "use", "usage", "application", "test", "h0", "h₀", "mechanism"}


def is_generic_label(text: str) -> bool:
    t = text.strip().strip(":：?？()（）").strip().lower()
    return t in _GENERIC_LABELS or t.split(" ")[0] in {"why", "how", "what"}


def _run_format(r) -> dict:
    """Effective direct formatting of a <w:r> (color / bold / italic / underline)."""
    rPr = r.find("w:rPr", NS)

    def on(tag):
        el = rPr.find(f"w:{tag}", NS) if rPr is not None else None
        if el is None:
            return False
        return el.attrib.get(f"{{{NS['w']}}}val", "true") not in ("0", "false", "none")
    c_el = rPr.find("w:color", NS) if rPr is not None else None
    color = (c_el.attrib.get(f"{{{NS['w']}}}val", "") if c_el is not None else "").upper()
    return {"color": color if color not in ("", "AUTO") else COLOR_BLACK,
            "bold": on("b"), "italic": on("i"), "underline": on("u")}


def _text_runs(p_el) -> list:
    """(run, text) for every visible text run of a paragraph."""
    out = []
    for r in _iter_paragraph_runs(p_el):
        if r.tag != f"{{{NS['w']}}}r":
            continue
        t = "".join(x.text or "" for x in r.findall("w:t", NS))
        if t:
            out.append((r, t))
    return out


def is_heading_paragraph(runs: list) -> bool:
    """A paragraph whose visible text is all bold in one colour (section banner, n.n title, ## header)."""
    fmts = [_run_format(r) for r, t in runs if t.strip()]
    return bool(fmts) and all(f["bold"] for f in fmts) and len({f["color"] for f in fmts}) == 1


def classify_run_role(fmt: dict, style: dict = None) -> str:
    """concept (orange-like), key_phrase (underlined or coloured regular text), colored_bold, label or plain."""
    style = style or STYLE
    if fmt["color"] in (style["concept"]["color"], COLOR_ORANGE) and fmt["color"] != COLOR_BLACK:
        return "concept"
    if fmt["underline"]:
        return "key_phrase"
    if fmt["color"] not in (COLOR_BLACK, COLOR_WHITE):
        return "colored_bold" if fmt["bold"] else "key_phrase"
    return "label" if fmt["bold"] else "plain"


def _paragraph_spans(runs: list, style: dict) -> list:
    """Merge consecutive runs of the same role into spans: [(role, text, first_fmt, starts_paragraph)]."""
    spans = []
    for r, t in runs:
        fmt = _run_format(r)
        role = classify_run_role(fmt, style)
        if spans and (spans[-1][0] == role or not t.strip()):
            spans[-1][1] += t
        else:
            spans.append([role, t, fmt, not spans])
    return spans


def docx_highlight_metrics(body, style: dict = None) -> dict:
    """Highlight density of a sheet's body paragraphs (headings excluded) plus over-highlighting warnings."""
    style = style or STYLE
    paras = [_text_runs(p) for p in body.iter(f"{{{NS['w']}}}p")]
    paras = [runs for runs in paras if "".join(t for _, t in runs).strip()]
    headings = [runs for runs in paras if is_heading_paragraph(runs)]
    body_paras = [runs for runs in paras if not is_heading_paragraph(runs)]
    heading_colors = {}
    for runs in headings:
        c = _run_format(runs[0][0])["color"]
        if c not in (COLOR_BLACK, COLOR_WHITE):
            heading_colors[c] = heading_colors.get(c, 0) + 1
    heading_color = max(heading_colors, key=heading_colors.get) if heading_colors else None

    body_chars = key_chars = key_spans = concept_spans = heading_look_paras = underline_runs = 0
    generic_concepts = []
    for runs in body_paras:
        body_chars += sum(len(t) for _, t in runs)
        underline_runs += sum(_run_format(r)["underline"] for r, _ in runs)
        heading_look = False
        for role, text, fmt, first in _paragraph_spans(runs, style):
            if role == "key_phrase":
                key_spans += 1
                key_chars += len(text)
            elif role == "concept":
                concept_spans += 1
                if is_generic_label(text):
                    generic_concepts.append(text.strip())
            # Title-coloured bold after the paragraph's lead label makes body text look like a title
            elif role == "colored_bold" and not first and fmt["color"] == heading_color:
                heading_look = True
        heading_look_paras += heading_look

    n = max(1, len(body_paras))
    m = {
        "body_paragraphs": len(body_paras),
        "heading_paragraphs": len(headings),
        "heading_color": heading_color,
        "key_phrase_spans": key_spans,
        "key_phrase_spans_per_para": round(key_spans / n, 2),
        "key_phrase_char_share_pct": round(100.0 * key_chars / max(1, body_chars), 1),
        "concept_spans": concept_spans,
        "concept_spans_per_para": round(concept_spans / n, 2),
        "underlined_runs": underline_runs,
        "body_paras_with_title_colour_bold": heading_look_paras,
        "generic_labels_in_concept_colour": generic_concepts,
    }
    m["warnings"] = highlight_warnings(m, style)
    return m


def highlight_warnings(m: dict, style: dict = None) -> list:
    """Over-highlighting warnings from docx_highlight_metrics / draft metrics (same keys)."""
    style = style or STYLE
    w = []
    # Ratios are noise on a few lines, so each budget applies from 5 spans on
    if m["key_phrase_spans"] >= 5 and (m["key_phrase_char_share_pct"] > MAX_KEY_PHRASE_CHAR_SHARE * 100 or
                                       m["key_phrase_spans_per_para"] > MAX_KEY_PHRASE_SPANS_PER_PARA):
        w.append(f"Too many key phrases: {m['key_phrase_char_share_pct']}% of body text, "
                 f"{m['key_phrase_spans_per_para']} spans per paragraph (limits {int(MAX_KEY_PHRASE_CHAR_SHARE * 100)}% / "
                 f"{MAX_KEY_PHRASE_SPANS_PER_PARA}). Keep only what a student must recall; most paragraphs need 0-1.")
    if m["concept_spans"] >= 5 and m["concept_spans_per_para"] > MAX_CONCEPT_SPANS_PER_PARA:
        w.append(f"Too much concept colour: {m['concept_spans']} spans = {m['concept_spans_per_para']} per paragraph "
                 f"(limit {MAX_CONCEPT_SPANS_PER_PARA}). Reserve it for named concepts, about one per subsection.")
    if m["generic_labels_in_concept_colour"]:
        w.append("Generic labels in concept colour (keep them black bold): "
                 + ", ".join(sorted(set(m["generic_labels_in_concept_colour"]))[:15]))
    if m["body_paras_with_title_colour_bold"] > MAX_HEADING_LOOK_PARA_SHARE * max(1, m["body_paragraphs"]):
        w.append(f"Title colour #{m['heading_color']} used as bold inside {m['body_paras_with_title_colour_bold']} of "
                 f"{m['body_paragraphs']} body paragraphs, so titles no longer stand out. Keep the title colour for titles.")
    if not style["key_phrase"]["underline"] and m["underlined_runs"]:
        w.append(f"{m['underlined_runs']} underlined runs, but the style profile turns underlines off.")
    return w


def docx_text_geometry(docx_path: Path) -> dict:
    """Font size, line pitch, page and column geometry a .docx really uses (by share of printed characters).

    verify used to estimate every file with the build presets (6pt/7pt EN or 5pt/6pt CN), chosen by language.
    A hand-made sheet can differ (e.g. 6pt text on 7pt exact lines in a CN/EN mixed sheet), so read it instead.
    """
    with zipfile.ZipFile(docx_path, "r") as z:
        root = ET.fromstring(z.read("word/document.xml"))
        styles = ET.fromstring(z.read("word/styles.xml")) if "word/styles.xml" in z.namelist() else None
    w = f"{{{NS['w']}}}"

    def _val(el, attr="val"):
        return el.attrib.get(w + attr) if el is not None else None
    default_sz, default_line = "24", None   # Word's built-in default: 12 pt, single spacing
    style_sz, style_line = {}, {}
    if styles is not None:
        default_sz = _val(styles.find("w:docDefaults/w:rPrDefault/w:rPr/w:sz", NS)) or default_sz
        sp = styles.find("w:docDefaults/w:pPrDefault/w:pPr/w:spacing", NS)
        if sp is not None and _val(sp, "lineRule") in ("exact", "atLeast"):
            default_line = _val(sp, "line")
        for st in styles.findall("w:style", NS):
            sid = _val(st, "styleId")
            style_sz[sid] = _val(st.find("w:rPr/w:sz", NS))
            sp = st.find("w:pPr/w:spacing", NS)
            if sp is not None and _val(sp, "lineRule") in ("exact", "atLeast"):
                style_line[sid] = _val(sp, "line")

    sz_chars, line_chars = {}, {}
    body = root.find("w:body", NS)
    for p in body.iter(w + "p"):
        runs = _text_runs(p)
        n = sum(len(t) for _, t in runs)
        if not n:
            continue
        pPr = p.find("w:pPr", NS)
        pstyle = _val(pPr.find("w:pStyle", NS)) if pPr is not None else None
        sp = pPr.find("w:spacing", NS) if pPr is not None else None
        line = _val(sp, "line") if sp is not None and _val(sp, "lineRule") in ("exact", "atLeast") else None
        line = line or style_line.get(pstyle) or default_line
        if line:
            line_chars[line] = line_chars.get(line, 0) + n
        for r, t in runs:
            rPr = r.find("w:rPr", NS)
            sz = _val(rPr.find("w:sz", NS)) if rPr is not None else None
            sz = sz or style_sz.get(pstyle) or default_sz
            sz_chars[sz] = sz_chars.get(sz, 0) + len(t)

    sz_half_pt = int(max(sz_chars, key=sz_chars.get)) if sz_chars else 24
    # No exact line pitch anywhere: single spacing is ~1.17 x the font size (same ratio as 6pt on 7pt)
    line_dxa = int(max(line_chars, key=line_chars.get)) if line_chars else round(sz_half_pt * 10 * 7 / 6)
    sectPr = body.find("w:sectPr", NS)
    pg = sectPr.find("w:pgSz", NS) if sectPr is not None else None
    mar = sectPr.find("w:pgMar", NS) if sectPr is not None else None
    cols = sectPr.find("w:cols", NS) if sectPr is not None else None
    page_w = int(_val(pg, "w") or PAGE_W_DXA)
    page_h = int(_val(pg, "h") or PAGE_H_DXA)
    top, bottom = int(_val(mar, "top") or MARGIN_DXA), int(_val(mar, "bottom") or MARGIN_DXA)
    left, right = int(_val(mar, "left") or MARGIN_DXA), int(_val(mar, "right") or MARGIN_DXA)
    n_cols = int(_val(cols, "num") or 1)
    space = int(_val(cols, "space") or 0)
    return {
        "sz_half_pt": sz_half_pt,
        "line_dxa": line_dxa,
        "usable_h_dxa": page_h - top - bottom,
        "col_w_dxa": (page_w - left - right - space * (n_cols - 1)) / float(max(1, n_cols)),
    }


def preset_from_docx(lang: str, geom: dict) -> dict:
    """Build preset scaled to a measured geometry: characters per line shrink with a bigger font or a
    narrower column, lines per column follow the real line pitch."""
    base = PRESETS[lang]
    scale = (int(base["sz_half_pt"]) / float(geom["sz_half_pt"])) * (geom["col_w_dxa"] / float(COL_W_DXA))
    preset = dict(base)
    preset.update({
        "name": f"Measured from file ({geom['sz_half_pt'] / 2:g}pt / {geom['line_dxa'] / 20:g}pt line, {lang})",
        "sz_half_pt": str(geom["sz_half_pt"]),
        "line_dxa": geom["line_dxa"],
        "chars_per_full_line": base["chars_per_full_line"] * scale,
        "lines_per_col": geom["usable_h_dxa"] / float(geom["line_dxa"]),
    })
    return preset


def verify_docx(docx_path: Path, expected_pages: int = 1, expected_images: int = None, expected_tables: int = None, render: bool = False) -> dict:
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

    # Verify no leftover grammar markers in rendered <w:t> text. Only markers with no legitimate literal use
    # are flagged, so text such as "C++", "2**10" or "__init__" is not a false positive.
    full_rendered_text = "".join(t.text or "" for t in body.findall(".//w:t", NS))
    # Checked per paragraph: raw ~sub~ / ^sup^, a bold label left as __text__ (not a Python dunder), and
    # backslash escapes that printed their backslash (\|).
    leftover_re = re.compile(r"\[blue-b:|\[orange:|\[b:|\*\*\*|\+\+\*\*|\*\*\+\+"
                             r"|~[^~\s]{1,25}~|\^[^^\s]{1,25}\^|\\[*+_~^|]"
                             rf"|(?<![A-Za-z0-9_])__(?!{_DUNDER_LOOKAHEAD})[^\s_](?:(?!__).)*?__(?![A-Za-z0-9_])")
    leftover_samples = []
    for p_el in body.iter(f"{{{NS['w']}}}p"):
        p_text = "".join(t.text or "" for t in p_el.findall(".//w:t", NS))
        for m in leftover_re.finditer(p_text):
            leftover_samples.append(p_text[max(0, m.start() - 20):m.end() + 10])
    leftover_md = bool(leftover_samples)
    # LaTeX that reached the page as text (missing $...$) prints as code instead of an equation
    raw_latex_in_text = bool(re.search(r"\\(?:frac|sum|sqrt|begin|left|right|alpha|beta|sigma|mu|bar|hat|cdot|times|le|ge)\b",
                                       full_rendered_text))
    equations_count = len(body.findall(".//m:oMath", NS))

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
        floated = tbl.find("w:tblPr/w:tblpPr", NS) is not None
        if gcols and (sum(gcols) > TABLE_TOTAL_W_DXA + 20 if floated else abs(sum(gcols) - TABLE_TOTAL_W_DXA) > 20):
            table_widths_ok = False

    # Extract temporary markdown in system temp dir to run physics line-fit model without touching input folder
    tmp_dir = Path(tempfile.mkdtemp(prefix="cheatsheet_verify_"))
    extract_docx_to_draft(docx_path, tmp_dir)
    draft_md = (tmp_dir / "draft.md").read_text(encoding="utf-8")
    geometry = docx_text_geometry(docx_path)
    measured_preset = preset_from_docx(detect_language(draft_md), geometry)
    est = estimate_markdown_lines(draft_md, tmp_dir, "auto", expected_pages, preset_override=measured_preset)
    shutil.rmtree(tmp_dir, ignore_errors=True)

    # Real Word layout beats the line model whenever it is available
    render_res = render_page_fit(docx_path, expected_pages) if render else None
    if render_res and render_res.get("renderer"):
        page_fit_ok = render_res["fits"]
        page_fit_source = "microsoft_word_render"
        render_res["spare_lines_approx"] = round(
            (expected_pages - render_res["filled_pages"]) * est["capacity_lines_per_page"], 1)
    else:
        # +0.03 page calibration margin: the hand-made reference sheet, which fits one page in Word,
        # itself estimates at ~1.002 pages under this line model.
        page_fit_ok = est["estimated_pages"] <= expected_pages + 0.03
        page_fit_source = "line_model_estimate"
        # Measured against Word on reference builds the line model is within about +/-0.025 pages, so a
        # result inside that band cannot distinguish "fits" from "spills a few lines onto the next page".
        if abs(est["estimated_pages"] - expected_pages) <= 0.03:
            page_fit_source = "line_model_estimate_uncertain"

    # Structural checks gate all_passed: a failure means the file is broken or does not fit.
    structural_checks = {
        "openxml_rels_valid": unique_rel_ids and all_blips_resolve,
        "no_unparsed_md_markers": not leftover_md,
        "is_a4_landscape": orient == "landscape",
        "is_4_columns": col_num == 4,
        "no_oversized_images": oversized_images == 0,
        "table_widths_fit_column": table_widths_ok,
        "fits_page_budget": page_fit_ok,
        "image_count_matches": (expected_images is None) or (len(drawings) == expected_images),
        "table_count_matches": (expected_tables is None) or (len(tables) == expected_tables),
    }
    # Style checks are house-style heuristics; they are reported as warnings (style_passed), never failures.
    # They only warn about too MUCH highlighting: a sparse or uncoloured sheet is the user's choice.
    highlight = docx_highlight_metrics(body)
    style_checks = {
        "orange_bound_with_italic": orange_bold_non_italic_runs == 0 or not STYLE["concept"]["italic"],
        "bullet_ratio_within_limit": bullet_ratio <= 0.08,
        "highlighting_selective": not highlight["warnings"],
        "no_raw_latex_text": not raw_latex_in_text,
    }
    checks = {**structural_checks, **style_checks}

    return {
        "docx_path": str(docx_path),
        "all_passed": all(structural_checks.values()),
        "style_passed": all(style_checks.values()),
        "style_warnings": [name for name, ok in style_checks.items() if not ok],
        "highlight": highlight,
        "page_fit_source": page_fit_source,
        "render": render_res,
        "checks": checks,
        "unparsed_md_samples": leftover_samples[:10],
        "metrics": {
            "media_files_count": len(media_files),
            "drawing_nodes_count": len(drawings),
            "tables_count": len(tables),
            "equations_count": equations_count,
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
            "layout_measured_from_file": est["preset_name"],
        },
    }


# ============================================================================
# 7b. RESTYLE-DOCX (highlight-only edit of a finished sheet: text and layout untouched)
# ============================================================================
# A finished sheet (often hand-made, with its own fonts and banners) must not be rebuilt from draft.md just to
# change highlights. restyle-docx edits run formatting in place: it splits runs at phrase boundaries, never
# changes a character, and checks that afterwards.

# CT_RPr child order (ECMA-376); Word rejects run properties out of this order
_RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
              "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w",
              "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
              "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]


def _rpr_set(rPr, tag: str, val=None, present: bool = True):
    """Add/replace (present=True) or remove a run property, keeping schema order."""
    for el in rPr.findall(f"w:{tag}", NS):
        rPr.remove(el)
    if not present:
        return
    el = ET.Element(f"{{{NS['w']}}}{tag}")
    if val is not None:
        el.set(f"{{{NS['w']}}}val", val)
    rank = _RPR_ORDER.index(tag)
    pos = len(rPr)
    for i, child in enumerate(rPr):
        name = child.tag.split("}")[-1]
        if name in _RPR_ORDER and _RPR_ORDER.index(name) > rank:
            pos = i
            break
    rPr.insert(pos, el)


def _apply_role_format(r, fmt: dict):
    rPr = r.find("w:rPr", NS)
    if rPr is None:
        rPr = ET.Element(f"{{{NS['w']}}}rPr")
        r.insert(0, rPr)
    for tag in ("b", "bCs"):
        _rpr_set(rPr, tag, present=fmt["bold"])
    for tag in ("i", "iCs"):
        _rpr_set(rPr, tag, present=fmt["italic"])
    _rpr_set(rPr, "color", fmt["color"])
    _rpr_set(rPr, "u", "single", present=fmt["underline"])
    if fmt.get("fill"):
        _rpr_set(rPr, "shd")
        rPr.find("w:shd", NS).attrib.update({f"{{{NS['w']}}}val": "clear", f"{{{NS['w']}}}color": "auto",
                                             f"{{{NS['w']}}}fill": fmt["fill"]})
    # Source files are not always in schema order (e.g. color after sz); re-sort the runs we touch
    rank = {name: i for i, name in enumerate(_RPR_ORDER)}
    kids = sorted(list(rPr), key=lambda c: rank.get(c.tag.split("}")[-1], len(_RPR_ORDER)))
    for c in list(rPr):
        rPr.remove(c)
    rPr.extend(kids)


def _split_run(r, k: int, parent_map: dict):
    """Split a single-<w:t> run at character k; returns the new right-hand run, or None if not splittable."""
    kids = [c for c in r if c.tag != f"{{{NS['w']}}}rPr"]
    if len(kids) != 1 or kids[0].tag != f"{{{NS['w']}}}t":
        return None
    t_el = kids[0]
    text = t_el.text or ""
    if not 0 < k < len(text):
        return None
    parent = parent_map[r]
    right = ET.fromstring(ET.tostring(r))
    for el, part in ((t_el, text[:k]), (right.find("w:t", NS), text[k:])):
        el.text = part
        if part != part.strip():
            el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    parent.insert(list(parent).index(r) + 1, right)
    parent_map[right] = parent
    return right


def _isolate_range(p_el, start: int, end: int, parent_map: dict):
    """Split runs so [start, end) of the paragraph's run text is covered by whole runs; returns them or None."""
    for cut in (start, end):
        pos = 0
        for r, t in _text_runs(p_el):
            if pos < cut < pos + len(t):
                if _split_run(r, cut - pos, parent_map) is None:
                    return None
                break
            pos += len(t)
    covered, pos = [], 0
    for r, t in _text_runs(p_el):
        if pos >= start and pos + len(t) <= end:
            covered.append(r)
        pos += len(t)
    return covered


def _find_phrase(text: str, phrase: str) -> list:
    """Start offsets of phrase in text; a phrase starting/ending with a letter or digit must match whole words."""
    hits, i = [], text.find(phrase)
    while i >= 0:
        before = text[i - 1] if i > 0 else " "
        after = text[i + len(phrase)] if i + len(phrase) < len(text) else " "
        ok_left = not (phrase[0].isascii() and phrase[0].isalnum() and before.isascii() and before.isalnum())
        ok_right = not (phrase[-1].isascii() and phrase[-1].isalnum() and after.isascii() and after.isalnum())
        if ok_left and ok_right:
            hits.append(i)
        i = text.find(phrase, i + 1)
    return hits


def _read_xml_preserving_namespaces(xml_bytes: bytes):
    """Parse a Word part so it can be written back with its original prefixes and root declarations.

    ElementTree renames unknown prefixes (ns0:) and drops unused declarations, which breaks mc:Ignorable and
    makes Word report unreadable content. Register every prefix first; the original root start tag is put back
    by _write_xml_preserving_namespaces.
    """
    text = xml_bytes.decode("utf-8")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z_][\w.-]*)="([^"]+)"', text):
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass
    root_tag = re.search(r"<(?!\?)[^>]+>", text).group(0)
    return ET.fromstring(xml_bytes), root_tag


def _write_xml_preserving_namespaces(root, original_root_tag: str) -> bytes:
    out = ET.tostring(root, encoding="unicode")
    new_tag = re.match(r"<[^>]+>", out).group(0)
    # ElementTree hoists every used declaration to the root; keep the ones the original root lacked
    # (prefixes the source declared locally deeper down), then restore the original root tag.
    known = set(re.findall(r'xmlns:([\w.-]+)=', original_root_tag))
    extra = [m.group(0) for m in re.finditer(r'xmlns:([\w.-]+)="[^"]*"', new_tag) if m.group(1) not in known]
    tag = original_root_tag
    if extra:
        tag = tag[:-1] + " " + " ".join(extra) + ">"
    out = tag + out[len(new_tag):]
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + out).encode("utf-8")


def restyle_docx(docx_path: Path, out_path: Path, spec: dict, dry_run: bool = False) -> dict:
    """Highlight-only edit of an existing .docx. spec keys (applied in this order):

    clear    : [{"role": "concept"|"key_phrase"|"colored_bold"} or {"color": "156082"}, "to": role]  body text only
    headings : [{"pattern": regex}]  whole matching paragraphs get the heading role
    mark     : [{"text": phrase, "role": role, "in": paragraph substring, "all": bool}]
    Roles: class_title (banner), heading, key_phrase, concept, label (black bold), plain (black).
    """
    if out_path.resolve() == docx_path.resolve():
        raise SystemExit("restyle-docx never overwrites its input; pass a different -o path")
    with zipfile.ZipFile(docx_path, "r") as z:
        doc_xml = z.read("word/document.xml")
    root, root_tag = _read_xml_preserving_namespaces(doc_xml)
    body = root.find("w:body", NS)
    parent_map = {c: p for p in root.iter() for c in p}
    paragraphs = list(body.iter(f"{{{NS['w']}}}p"))
    text_before = ["".join(t for _, t in _text_runs(p)) for p in paragraphs]
    metrics_before = docx_highlight_metrics(body)
    roles = {name: dict(fmt) for name, fmt in STYLE.items()}
    default_to = {"concept": "label", "key_phrase": "plain", "colored_bold": "plain"}
    bold_added = 0
    report = {"cleared_runs": 0, "headings_painted": 0, "marked": [], "unmatched": [], "unsplittable": []}

    def paint(r, role):
        nonlocal bold_added
        t = "".join(x.text or "" for x in r.findall("w:t", NS))
        if roles[role]["bold"] and not _run_format(r)["bold"]:
            bold_added += len(t)
        _apply_role_format(r, roles[role])

    for rule in spec.get("clear", []):
        for p in paragraphs:
            runs = _text_runs(p)
            if is_heading_paragraph(runs):
                continue
            for r, t in runs:
                fmt = _run_format(r)
                role = classify_run_role(fmt)
                hit = (fmt["color"] == rule["color"].upper().lstrip("#")) if "color" in rule else role == rule.get("role")
                if hit:
                    paint(r, rule.get("to") or default_to.get(role, "plain"))
                    report["cleared_runs"] += 1

    for rule in spec.get("headings", []):
        rx = re.compile(rule["pattern"])
        for p, txt in zip(paragraphs, text_before):
            if txt.strip() and rx.search(txt):
                for r, _ in _text_runs(p):
                    paint(r, rule.get("role", "heading"))
                report["headings_painted"] += 1

    for m in spec.get("mark", []):
        phrase, role = m["text"], m.get("role", "key_phrase")
        candidates = [(p, txt) for p, txt in zip(paragraphs, text_before) if m.get("in", "") in txt]
        hits = [(p, i) for p, txt in candidates for i in _find_phrase(txt, phrase)]
        if not hits:
            report["unmatched"].append(m)
            continue
        chosen = hits if m.get("all") else hits[:1]
        for p, i in chosen:
            runs = _isolate_range(p, i, i + len(phrase), parent_map)
            if not runs:
                report["unsplittable"].append(m)
                continue
            for r in runs:
                paint(r, role)
        report["marked"].append({"text": phrase, "role": role, "marked": len(chosen), "occurrences": len(hits)})

    text_after = ["".join(t for _, t in _text_runs(p)) for p in paragraphs]
    if text_after != text_before:
        raise SystemExit("restyle-docx internal error: paragraph text changed; nothing written")
    metrics_after = docx_highlight_metrics(body)
    if not dry_run:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/document.xml":
                    data = _write_xml_preserving_namespaces(root, root_tag)
                zout.writestr(item, data)
    return {
        "output_docx": None if dry_run else str(out_path.resolve()),
        "dry_run": dry_run,
        "text_unchanged": True,
        **report,
        # Bold glyphs are wider: many newly bold characters can push a full sheet onto another page
        "chars_made_bold": bold_added,
        "highlight_before": metrics_before,
        "highlight_after": metrics_after,
    }


# ============================================================================
# 8. STRUCTURE REVIEW: outline / reorder / redundancy / AI notes / math-scan / transcribe-check
# ============================================================================
# draft.md is parsed into a tree of "units": a heading line, a paragraph line, a table block or an AI note.
# Blank lines stay with the unit above; other comments (table-cols, transcribed-from) stay with the unit below,
# so moving a unit never separates a table from its column widths or an image from its paragraph.

_SEQ_RE = re.compile(
    r"(?i)\b(lecture|lec|week|wk|class|session|chapter|chap|ch|module|unit|topic|part|lesson|tutorial|tut|lab|seminar)"
    r"\.?\s*(\d+)\b|^\s*([LWC])(\d+)\b"
)
_CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
           "十一": 11, "十二": 12, "十三": 13, "十四": 14, "十五": 15, "十六": 16}
_SEQ_CN_RE = re.compile(r"第\s*(\d+|[一二三四五六七八九十]{1,3})\s*(讲|周|章|课|节|部分|单元|次课)")
_OVERVIEW_RE = re.compile(r"(?i)\b(overview|introduction|intro|framework|big picture|roadmap|course map|outline|"
                          r"structure|foundations?|basics)\b|概述|导论|总览|框架|绪论|引言|概论")
# Orange aspect cues are not concepts, so they never count as "defined terms"
_ASPECT_CUES = {"definition", "def", "why", "how", "example", "examples", "e.g.", "note", "notes", "trade-off",
                "tradeoff", "exam trap", "exam tip", "assumptions", "assumption", "pros", "cons", "steps",
                "formula", "key", "intuition", "limitations", "advantages", "disadvantages", "types", "goal",
                "purpose", "process", "method", "result", "results", "summary", "warning", "tip", "idea"}
_STOPWORDS = {"the", "a", "an", "of", "and", "or", "to", "in", "on", "for", "is", "are", "be", "by", "with",
              "as", "at", "it", "its", "this", "that", "from", "if", "then", "than", "when", "which", "can",
              "e.g.", "i.e.", "vs", "not", "no", "so", "we", "you", "all", "each", "per"}


def _sequence_number(title: str):
    m = _SEQ_RE.search(title)
    if m:
        return int(m.group(2) or m.group(4))
    m = _SEQ_CN_RE.search(title)
    if m:
        raw = m.group(1)
        return int(raw) if raw.isdigit() else _CN_NUM.get(raw)
    return None


def parse_draft_units(md_text: str) -> list:
    """Split draft.md into units: {"kind": heading|para|table|note, "level", "lines", "line_no", "text"}."""
    lines = md_text.splitlines()
    units, pending = [], []
    i = 0
    while i < len(lines):
        line = lines[i]
        s_line = line.strip()
        if not s_line:
            (units[-1]["lines"] if units else pending).append(line)
            i += 1
            continue
        if s_line.startswith("<!--") and not s_line.startswith("<!-- ai-note"):
            pending.append(line)
            i += 1
            continue
        start = i + 1
        if s_line.startswith("|"):
            block = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                block.append(lines[i])
                i += 1
            unit = {"kind": "table", "level": 0, "lines": pending + block, "line_no": start,
                    "text": " ".join(block)}
        else:
            _, txt = split_md_images_and_text(line)
            m_h = re.match(r"^(#{1,6})\s+", txt)
            if s_line.startswith("<!-- ai-note"):
                unit = {"kind": "note", "level": 0}
            elif m_h:
                unit = {"kind": "heading", "level": len(m_h.group(1))}
            else:
                unit = {"kind": "para", "level": 0}
            unit.update({"lines": pending + [line], "line_no": start, "text": line})
            i += 1
        pending = []
        units.append(unit)
    if pending:
        units.append({"kind": "para", "level": 0, "lines": pending, "line_no": len(lines), "text": ""})
    return units


def build_draft_tree(md_text: str) -> dict:
    """Nest units under headings. Ids: S1, S1.2 for headings; S1.2.p3 for paragraphs/tables/notes; S0 = preamble."""
    root = {"id": "root", "kind": "root", "level": 0, "children": [], "lines": [], "title": ""}
    preamble = {"id": "S0", "kind": "heading", "level": 0, "children": [], "lines": [], "title": "(before first heading)",
                "line_no": 1, "text": ""}
    stack = [root]
    for u in parse_draft_units(md_text):
        if u["kind"] == "heading":
            while len(stack) > 1 and stack[-1]["level"] >= u["level"]:
                stack.pop()
            parent = stack[-1]
            node = dict(u, children=[], title=strip_md_formatting(split_md_images_and_text(u["text"])[1]).strip())
            parent["children"].append(node)
            stack.append(node)
        else:
            parent = stack[-1]
            if parent is root:
                if not preamble["children"]:
                    root["children"].insert(0, preamble)
                parent = preamble
            parent["children"].append(dict(u))
    _assign_ids(root)
    return root


def _assign_ids(node, prefix=""):
    h_count = p_count = 0
    for child in node["children"]:
        if child.get("id") == "S0":
            continue
        if child["kind"] == "heading":
            h_count += 1
            child["id"] = f"{prefix}{'.' if prefix else 'S'}{h_count}" if prefix else f"S{h_count}"
            _assign_ids(child, child["id"])
        else:
            p_count += 1
            child["id"] = f"{prefix or 'S0'}.p{p_count}"
    if node.get("id") == "root":
        for child in node["children"]:
            if child.get("id") == "S0":
                for k, g in enumerate(child["children"], 1):
                    g["id"] = f"S0.p{k}"


def _walk(node):
    for c in node.get("children", []):
        yield c
        yield from _walk(c)


def _node_lines(node) -> list:
    out = list(node.get("lines", []))
    for c in node.get("children", []):
        out.extend(_node_lines(c))
    return out


def _unit_plain(unit) -> str:
    if unit["kind"] == "table":
        cells = [c for ln in unit["lines"] if ln.strip().startswith("|") for c in split_table_row(ln)
                 if not re.fullmatch(r":?-+:?", c or "-")]
        return strip_md_formatting(" ".join(cells).replace("<br>", " "))
    return strip_md_formatting(split_md_images_and_text(unit["text"])[1]).strip()


def _defined_terms(unit) -> list:
    """Terms a unit defines: '***Term***:' / '***Term*** =' leads, 'Full Term (ABBR)', and heading titles."""
    if unit["kind"] == "heading":
        t = re.sub(r"::.*$", "", split_md_images_and_text(unit["text"])[1])
        t = strip_md_formatting(re.sub(r"^#+\s*", "", t)).strip(" :")
        t = re.sub(r"^(?:(?:week|lecture|chapter|class|session|module|unit|topic|part|lesson)\s*\d+\s*[:.\-–]\s*)",
                   "", t, flags=re.I)
        return [t] if 2 < len(t) <= 60 else []
    _, txt = split_md_images_and_text(unit["text"])
    terms = []
    for m in re.finditer(r"\*\*\*((?:(?!\*\*\*).)+)\*\*\*\s*(?:[:=—–]|\(|is\b|are\b|means\b)", txt):
        term = strip_md_formatting(m.group(1)).strip(" :")
        if term.lower() not in _ASPECT_CUES and 2 < len(term) <= 60:
            terms.append(term)
    for full, _abbr in discover_defined_abbreviations(txt).items():
        terms.append(full)
    return terms


def outline_draft(draft_path: Path, lang: str = "auto", include_paragraphs: bool = False) -> dict:
    """Section map + ordering diagnostics + AI notes, for the structure review with the user."""
    md_text = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    root = build_draft_tree(md_text)

    def _summ(node, depth=0):
        body = "\n".join(_node_lines(node))
        est = estimate_markdown_lines(body, assets_base, lang) if body.strip() else {"total_lines": 0.0}
        entry = {
            "id": node["id"], "level": node["level"], "title": node.get("title", ""),
            "line": node.get("line_no"), "est_lines": est["total_lines"],
            "images": len(re.findall(r"!\[[^\]]*\]\(", body)),
            "formulas": sum(len(find_math_spans(ln)) for ln in body.splitlines()),
            "sequence_number": _sequence_number(node.get("title", "")),
            "notes": [re.sub(r"^<!--\s*ai-note\s*(?:\(\w+\))?\s*:?\s*|\s*-->$", "", c["text"].strip())
                      for c in node["children"] if c["kind"] == "note"],
            "children": [],
        }
        for c in node["children"]:
            if c["kind"] == "heading":
                entry["children"].append(_summ(c, depth + 1))
            elif include_paragraphs:
                entry["children"].append({"id": c["id"], "kind": c["kind"], "line": c["line_no"],
                                          "preview": _unit_plain(c)[:70]})
        return entry

    sections = [_summ(c) for c in root["children"]]

    # 1. Numbered sibling sequences (Week 3, Week 1, Week 2 ...)
    sequence_issues = []

    def _check_siblings(parent_title, kids):
        numbered = [(k["id"], k["sequence_number"]) for k in kids if k.get("sequence_number") is not None]
        if len(numbered) >= 2:
            nums = [n for _, n in numbered]
            if nums != sorted(nums):
                kind = "descending" if nums == sorted(nums, reverse=True) else "shuffled"
                sequence_issues.append({
                    "parent": parent_title or "(top level)", "order_found": nums, "pattern": kind,
                    "ids_in_course_order": [i for i, _ in sorted(numbered, key=lambda x: x[1])],
                })
        for k in kids:
            if k.get("children"):
                _check_siblings(k["title"], [c for c in k["children"] if "level" in c])
    _check_siblings("", sections)

    # 2. Overview / framework sections that come after detail sections
    overview_late = []
    for node in [root] + [n for n in _walk(root) if n["kind"] == "heading"]:
        kids = [c for c in node["children"] if c["kind"] == "heading" and c["id"] != "S0"]
        for pos, k in enumerate(kids):
            if pos > 0 and _OVERVIEW_RE.search(k["title"]):
                overview_late.append({"id": k["id"], "title": k["title"], "position_among_siblings": pos + 1,
                                      "suggest": f"move before {kids[0]['id']} ({kids[0]['title']})"})

    # 3. Terms used before the unit that defines them
    units = [u for u in _walk(root) if u["kind"] in ("heading", "para", "table")]
    order = {id(u): k for k, u in enumerate(units)}
    plain = [_unit_plain(u).lower() for u in units]
    owner = {}
    for n in _walk(root):
        for c in n.get("children", []):
            owner[id(c)] = n
    forward_refs = []
    seen_terms = set()
    for u in units:
        for term in _defined_terms(u):
            key = term.lower()
            if key in seen_terms:
                continue
            seen_terms.add(key)
            pat = re.compile(rf"(?<![\w]){re.escape(key)}(?![\w])")
            def_pos = order[id(u)]
            for k in range(def_pos):
                if pat.search(plain[k]) and owner.get(id(units[k])) is not owner.get(id(u)) and units[k] is not owner.get(id(u)):
                    forward_refs.append({"term": term, "defined_in": u["id"], "defined_line": u["line_no"],
                                         "first_used_in": units[k]["id"], "first_used_line": units[k]["line_no"]})
                    break
    notes = []
    for c in _walk(root):
        if c["kind"] == "note":
            m_n = re.match(r"<!--\s*ai-note\s*(?:\((\w+)\))?\s*:?\s*(.*?)\s*-->", c["text"].strip(), re.S)
            notes.append({"id": c["id"], "line": c["line_no"], "scope": (m_n.group(1) if m_n else None) or "section",
                          "section": owner[id(c)].get("id"), "section_title": owner[id(c)].get("title", ""),
                          "note": m_n.group(2) if m_n else c["text"]})
    return {
        "draft_path": str(draft_path),
        "sections": sections,
        "ai_notes": notes,
        "order_diagnostics": {
            "sequence_issues": sequence_issues,
            "overview_sections_late": overview_late,
            "forward_references": forward_refs[:30],
            "forward_reference_count": len(forward_refs),
        },
    }


COLUMN_FIT_MARK = "<!-- column-fit -->"   # set by column-fit: the text after it stays before its picture


def find_picture_gaps(lines: list, assets_base: Path, resolved_lang: str) -> list:
    """Blank space beside floating pictures, with the text that could fill it.

    Text wraps beside a side picture only until the next table, heading or picture: those stop the wrap and the
    rest of the strip stays blank (a heading would even be squeezed into it). A strip under 30% of the column holds
    no text at all (nothing is put beside it). For each other gap this lists the plain-text paragraphs just before
    the picture (nearest first, same section) and the ones after the blocker (same section, within 8 lines)."""
    preset = PRESETS[resolved_lang]
    cpl, line_h_emu = preset["chars_per_full_line"], preset["line_dxa"] * 635.0

    def kind(ln):
        st = ln.strip()
        if not st or st.startswith("<!--"):
            return "skip"
        if st.startswith("|"):
            return "table"
        if st.startswith("#"):
            return "heading"
        imgs, _ = split_md_images_and_text(ln)
        return "picture" if imgs else "text"

    def wrapped(ln, width_ratio):
        _, txt = split_md_images_and_text(ln)
        clean = strip_md_formatting(txt).strip()
        if not clean:
            return 0
        return math.ceil(effective_char_len(clean, resolved_lang) / max(4.0, cpl * (width_ratio - 0.05)))

    def movable(m):
        if kind(lines[m]) != "text" or (m > 0 and lines[m - 1].strip() == COLUMN_FIT_MARK):
            return False
        # A lead-in ending in ':' belongs to the table or list after it
        plain = strip_md_formatting(lines[m]).strip()
        nxt = next((kind(lines[n]) for n in range(m + 1, len(lines)) if kind(lines[n]) != "skip"), "end")
        return not (plain.endswith((":", "：")) and nxt == "table")

    gaps = []
    for i, ln in enumerate(lines):
        if kind(ln) != "picture":
            continue
        imgs, own_txt = split_md_images_and_text(ln)
        parsed = [parse_image_tag(t, assets_base) for t in imgs]
        anchors = [pi for pi in parsed if pi and pi["mode"] == "anchor"]
        if len(anchors) != 1 or len(parsed) != 1 or not anchors[0].get("shorthand") \
                or anchors[0]["cx"] >= COL_W_EMU * 0.95 or anchors[0].get("wrap") == "wrapTopAndBottom":
            continue
        pi = anchors[0]
        strip_ratio = 1.0 - pi["cx"] / float(COL_W_EMU)
        pic_lines = (max(0, pi.get("offV", 0)) + pi["cy"]) / line_h_emu
        entry = {"line": i + 1, "image": pi["rel_path"], "strip_pt": round(strip_ratio * COL_W_EMU / 12700, 1)}
        if strip_ratio < NARROW_STRIP_RATIO:
            gaps.append(dict(entry, blank_lines=round(pic_lines, 1), stopped_by="strip too narrow for text",
                             before=[], after=[]))
            continue
        used = wrapped(ln, strip_ratio)
        stop, j = "end of draft", i + 1
        while j < len(lines) and used < pic_lines:
            k = kind(lines[j])
            if k == "skip":
                j += 1
                continue
            if k != "text":
                stop = k
                break
            used += wrapped(lines[j], strip_ratio)
            j += 1
        blank = pic_lines - used
        if blank < 1.5:
            continue
        # A standalone picture before a table/heading is floated beside the text above it (layout Case 1C)
        if not own_txt.strip() and stop in ("table", "heading") and i > 0 and kind(lines[i - 1]) == "text" \
                and wrapped(lines[i - 1], strip_ratio) * line_h_emu >= pi["cy"] * 0.9:
            continue
        sec_end = next((m for m in range(j, len(lines)) if lines[m].strip().startswith("#")), len(lines))
        before = []
        for m in range(i - 1, -1, -1):
            if kind(lines[m]) == "skip":
                continue
            if not movable(m) or len(before) >= 4:
                break
            before.append(m)
        after = [m for m in range(j, min(sec_end, j + 9)) if movable(m)]
        cand = lambda m: {"line": m + 1, "lines_beside_picture": wrapped(lines[m], strip_ratio),
                          "preview": strip_md_formatting(lines[m]).strip()[:80]}
        gaps.append(dict(entry, blank_lines=round(blank, 1), stopped_by=stop,
                         before=[cand(m) for m in before], after=[cand(m) for m in after[:4]]))
    return gaps


def auto_fill_picture_gaps(lines: list, assets_base: Path, resolved_lang: str, max_moves: int = 30):
    """Fill the blank strip beside pictures by moving nearby text beside them (pictures keep their size).

    Takes the paragraphs just before the picture (nearest first, so the picture effectively moves up beside them)
    until the strip is full, then paragraphs from after the blocker. Text may run on below the picture. If the
    strip still cannot be filled and a heading would be squeezed into it, nothing is put beside the picture
    (top-and-bottom wrap). Each paragraph moves once and never leaves its section. Returns (new_lines, moves)."""
    lines, moves, done = list(lines), [], set()
    for _ in range(max_moves):
        gaps = [g for g in find_picture_gaps(lines, assets_base, resolved_lang)
                if g["image"] not in done and g["stopped_by"] != "strip too narrow for text"]
        if not gaps:
            break
        g = gaps[0]
        done.add(g["image"])
        take, filled = [], 0
        for c in g["before"] + g["after"]:
            if filled >= g["blank_lines"] - 1:
                break
            take.append(c)
            filled += c["lines_beside_picture"]
        if filled < g["blank_lines"] - 1.5 and g["stopped_by"] == "heading":
            # Keep the heading out of the strip: nothing beside this picture
            pic = g["line"] - 1
            imgs, txt = split_md_images_and_text(lines[pic])
            pi = parse_image_tag(imgs[0], assets_base)
            pi.update({"wrap": "wrapTopAndBottom", "offH": (COL_W_EMU - pi["cx"]) // 2, "offV": 5000})
            lines[pic] = f"{format_parsed_image_to_tag(pi)} {txt.strip()}".strip()
            moves.append({"image": g["image"], "action": "nothing beside the picture (a heading would be squeezed in)"})
            continue
        if not take:
            continue
        pic_text = lines[g["line"] - 1]
        moved = [lines[c["line"] - 1] for c in sorted(take, key=lambda c: c["line"])]
        for c in sorted(take, key=lambda c: -c["line"]):
            lines.pop(c["line"] - 1)
        at = lines.index(pic_text) + 1
        lines[at:at] = moved
        moves.append({"image": g["image"], "action": "text moved beside the picture",
                      "paragraphs": [c["preview"][:60] for c in take], "fills_lines": filled})
    return lines, moves


_WORD_POSITIONS_SCRIPT = """
on run argv
    set docPath to item 1 of argv
    set docName to item 2 of argv
    set quitAfter to (item 3 of argv) is "1"
    set out to ""
    with timeout of 600 seconds
        tell application "Microsoft Word"
            open POSIX file docPath
            -- Use the copy by name: the user may have other documents open (never 'active document')
            set d to missing value
            repeat 120 times
                try
                    set d to document docName
                    exit repeat
                end try
                delay 0.5
            end repeat
            if d is missing value then error "document did not open"
            try
                repeat 60 times
                    set p1 to compute statistics d statistic statistic pages
                    delay 0.5
                    if (compute statistics d statistic statistic pages) = p1 then exit repeat
                end repeat
                set n to count of paragraphs of d
                repeat with i from 1 to n
                    set r to text object of paragraph i of d
                    set s to start of content of r
                    set e to end of content of r
                    set r1 to create range d start s end (s + 1)
                    set r2 to create range d start (e - 1) end e
                    set out to out & (get range information r1 information type with in table) & "|" & ¬
                        (get range information r1 information type active end page number) & "|" & ¬
                        (get range information r1 information type horizontal position relative to page) & "|" & ¬
                        (get range information r1 information type vertical position relative to page) & "|" & ¬
                        (get range information r2 information type active end page number) & "|" & ¬
                        (get range information r2 information type horizontal position relative to page) & "|" & ¬
                        (get range information r2 information type vertical position relative to page) & linefeed
                end repeat
            on error errMsg
                close document docName saving no
                if quitAfter then quit saving no
                error errMsg
            end try
            close document docName saving no
            if quitAfter then quit saving no
        end tell
    end timeout
    return out
end run
"""


def word_paragraph_positions(docx_path: Path) -> dict:
    """Lay the .docx out in Microsoft Word (macOS) and return where each paragraph starts and ends:
    [{"in_table", "page", "col", "top_pt", "end_page", "end_col", "end_top_pt"}] in Word's paragraph order
    (table cells included). Works on a copy in Word's sandbox and opens/closes only that copy."""
    if sys.platform != "darwin" or not WORD_APP_PATH.exists() or not shutil.which("osascript"):
        return {"error": "Microsoft Word for macOS not available"}
    import subprocess
    sandbox_parent = WORD_SANDBOX_TMP if WORD_SANDBOX_TMP.is_dir() else None
    tmp_dir = Path(tempfile.mkdtemp(prefix="cheatsheet_colfit_", dir=sandbox_parent))
    name = f"colfit_{int(time.time())}.docx"
    try:
        tmp_docx = tmp_dir / name
        shutil.copy2(docx_path, tmp_docx)
        started_here = not _word_is_running()
        if started_here:
            subprocess.run(["open", "-g", "-j", "-a", str(WORD_APP_PATH)], capture_output=True, timeout=60)
            for _ in range(60):
                if _word_is_running():
                    break
                time.sleep(0.5)
        for attempt in range(3):
            proc = subprocess.run(["osascript", "-e", _WORD_POSITIONS_SCRIPT, str(tmp_docx), name,
                                   "1" if started_here else "0"], capture_output=True, text=True, timeout=660)
            # -1712 "AppleEvent timed out" / -2700 / -609 / -600 "isn't running": Word was busy opening or
            # quitting. Seen twice in a real run; one retry after a pause usually succeeds.
            if proc.returncode == 0 or not any(c in proc.stderr for c in ("-1712", "-2700", "-609", "-600")):
                break
            time.sleep(5)
            if not _word_is_running():
                subprocess.run(["open", "-g", "-j", "-a", str(WORD_APP_PATH)], capture_output=True, timeout=60)
                time.sleep(5)
    except subprocess.TimeoutExpired:
        return {"error": "Microsoft Word did not respond"}
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    if proc.returncode != 0:
        return {"error": f"Word automation failed after 3 tries: {proc.stderr.strip()[:300]}. No text was moved; "
                         "use gap-check (no Word) for the likely gaps, or verify --render for the page count"}
    margin_pt, pitch_pt = MARGIN_DXA / 20.0, (COL_W_DXA + COL_SPACE_DXA) / 20.0
    # +2 pt: Word puts a column's first character a fraction of a point left of the computed column edge
    col = lambda h: min(COLS_NUM, max(1, int((h - margin_pt + 2.0) // pitch_pt) + 1))
    paras = []
    for row in proc.stdout.strip().splitlines():
        f = row.split("|")
        if len(f) != 7:
            continue
        paras.append({"in_table": f[0] == "true", "page": int(float(f[1])), "col": col(float(f[2])),
                      "top_pt": float(f[3]), "end_page": int(float(f[4])), "end_col": col(float(f[5])),
                      "end_top_pt": float(f[6])})
    return {"paragraphs": paras}


def _docx_ends_with_table(docx_path: Path) -> bool:
    """True when the body ends with a table (bare, or followed only by an empty paragraph): Word then has one more paragraph than the draft."""
    with zipfile.ZipFile(docx_path) as z:
        body = ET.fromstring(z.read("word/document.xml")).find("w:body", NS)
    blocks = [c for c in body if c.tag in (f"{{{NS['w']}}}p", f"{{{NS['w']}}}tbl")]
    if blocks and blocks[-1].tag == f"{{{NS['w']}}}tbl":
        return True   # Word adds the closing paragraph itself when it opens the file
    if len(blocks) < 2 or blocks[-1].tag != f"{{{NS['w']}}}p" or blocks[-2].tag != f"{{{NS['w']}}}tbl":
        return False
    return not "".join(t.text or "" for t in blocks[-1].iter(f"{{{NS['w']}}}t")).strip()


def column_fit(draft_path: Path, out_docx: Path, template: Path = None, lang: str = "auto", pages: int = 1,
               rounds: int = 5, min_gap_lines: float = 1.5) -> dict:
    """Fill blank space at the bottom of columns, using Word's real layout (macOS + Word only).

    A picture too tall for what is left of a column jumps to the next one and leaves the bottom blank. The fix
    moves the text paragraph that follows the picture (same section, plain text) ahead of it, so that text fills
    the bottom of the column and the picture follows. Build, lay out in Word, move, repeat (up to `rounds`): the
    next paragraph follows while the blank keeps shrinking by at least a line; a move that does not help is undone.
    draft.md is changed (draft.pre-columnfit.md kept); a COLUMN_FIT_MARK comment keeps the moved text in place."""
    template = template or DEFAULT_TEMPLATE
    md0 = draft_path.read_text(encoding="utf-8")
    resolved_lang = detect_language(md0, lang)
    preset = PRESETS[resolved_lang]
    line_pt = preset["line_dxa"] / 20.0
    bottom_pt = (PAGE_H_DXA - MARGIN_DXA) / 20.0
    assets_base = draft_path.parent
    backup, moves, report = None, [], []

    def kind(ln):
        st = ln.strip()
        if not st or st.startswith("<!--"):
            return "skip"
        if st.startswith("|"):
            return "table"
        if st.startswith("#"):
            return "heading"
        return "picture" if split_md_images_and_text(ln)[0] else "text"

    tried, pending, res = set(), None, None
    for rnd in range(rounds + 1):
        res = compile_draft_to_docx(draft_path, out_docx, template, lang, pages)
        compiled = draft_path.read_text(encoding="utf-8")
        pos = word_paragraph_positions(out_docx)
        if "error" in pos:
            return {"applied": bool(moves), "moves": moves, "error": pos["error"], "build": res}
        all_paras = pos["paragraphs"]
        body_idx = [n for n, w in enumerate(all_paras) if not w["in_table"]]
        word_paras = [all_paras[n] for n in body_idx]
        md = draft_path.read_text(encoding="utf-8")
        resolved = [ln for ln in resolve_draft_layout_lines(md.splitlines(), assets_base, preset, resolved_lang)
                    if kind(ln) not in ("skip", "table")]
        if len(word_paras) == len(resolved) + 1 and _docx_ends_with_table(out_docx):
            # Word needs a paragraph after a table that ends the document; it has no draft line
            word_paras = word_paras[:-1]
        if len(resolved) != len(word_paras):
            return {"applied": bool(moves), "moves": moves, "build": res,
                    "error": f"paragraph count differs (draft {len(resolved)}, Word {len(word_paras)}); stopped"}
        # Column ends: the next paragraph starts at the top of a later column, with no table in between
        gaps = []
        for k in range(len(word_paras) - 1):
            a, b = word_paras[k], word_paras[k + 1]
            if body_idx[k + 1] != body_idx[k] + 1 or (b["page"], b["col"]) <= (a["end_page"], a["end_col"]) \
                    or a["end_top_pt"] <= 0:
                continue
            gap_lines = (bottom_pt - (a["end_top_pt"] + line_pt)) / line_pt
            nxt = resolved[k + 1]
            pic_line = nxt if kind(nxt) == "picture" else (
                resolved[k + 2] if kind(nxt) == "heading" and k + 2 < len(resolved) and kind(resolved[k + 2]) == "picture" else None)
            img = re.search(r"\]\(([^)#]+)", pic_line).group(1) if pic_line else None
            gaps.append({"page": a["end_page"], "column": a["end_col"], "blank_lines": round(gap_lines, 1),
                         "picture_jumped": img})
        report.append({"round": rnd + 1, "column_ends": gaps})
        # Judge the previous move: keep it only if that column's blank shrank by at least one line
        if pending:
            now = next((g for g in gaps if (g["page"], g["column"]) == pending["where"]), None)
            if now is not None and now["blank_lines"] > pending["blank_lines"] - 1:
                draft_path.write_text(pending["undo"], encoding="utf-8")
                moves.pop()
                tried.add(pending["picture"])  # it did not help: leave this picture alone from now on
                pending = None
                continue  # rebuild from the restored draft
            pending = None
        if rnd == rounds:
            break
        lines = md.splitlines()
        move = None
        for g in gaps:
            if g["blank_lines"] < min_gap_lines or not g["picture_jumped"] or g["picture_jumped"] in tried:
                continue
            src_pic = next((n for n, ln in enumerate(lines) if f"]({g['picture_jumped']}" in ln), None)
            if src_pic is None:
                continue
            # First movable text paragraph after the picture, in the same section
            follow = None
            for n in range(src_pic + 1, len(lines)):
                kn = kind(lines[n])
                if kn == "skip":
                    continue
                if kn != "text" or lines[n - 1].strip() == COLUMN_FIT_MARK:
                    break
                plain = strip_md_formatting(lines[n]).strip()
                nxt_k = next((kind(lines[q]) for q in range(n + 1, len(lines)) if kind(lines[q]) != "skip"), "end")
                if not (plain.endswith((":", "：")) and nxt_k == "table"):
                    follow = n
                break
            if follow is None:
                tried.add(g["picture_jumped"])
                continue
            text_line = lines.pop(follow)
            lines[src_pic:src_pic] = [COLUMN_FIT_MARK, text_line]
            move = dict(g, moved_ahead=strip_md_formatting(text_line).strip()[:70])
            break
        if not move:
            break
        if backup is None:
            backup = draft_path.with_name(draft_path.stem + ".pre-columnfit" + draft_path.suffix)
            shutil.copy2(draft_path, backup)
        pending = {"where": (move["page"], move["column"]), "blank_lines": move["blank_lines"], "undo": md,
                   "picture": move["picture_jumped"]}
        draft_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        moves.append(move)
    if draft_path.read_text(encoding="utf-8") != compiled:
        res = compile_draft_to_docx(draft_path, out_docx, template, lang, pages)
    return {"applied": bool(moves), "moves": moves, "backup_draft": str(backup) if backup else None,
            "rounds": report, "build": res}


def gap_check(draft_path: Path, lang: str = "auto", apply: bool = False) -> dict:
    """Report blank space beside pictures and the text moves the builder makes to fill it (it does so on every
    build). apply=True also writes those moves into draft.md, so the draft reads in the printed order
    (draft.pre-gapfill.md kept)."""
    md_text = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    resolved_lang = detect_language(md_text, lang)
    lines = md_text.splitlines()
    gaps_before = find_picture_gaps(lines, assets_base, resolved_lang)
    new_lines, moves = auto_fill_picture_gaps(lines, assets_base, resolved_lang)
    gaps_after = find_picture_gaps(new_lines, assets_base, resolved_lang)
    result = {"draft_path": str(draft_path), "gaps_before": gaps_before, "auto_moves": moves,
              "gaps_left": gaps_after,
              "blank_lines_before": round(sum(g["blank_lines"] for g in gaps_before), 1),
              "blank_lines_left": round(sum(g["blank_lines"] for g in gaps_after), 1)}
    if apply and moves:
        assert sorted(new_lines) == sorted(lines), "content changed"
        backup = draft_path.with_name(draft_path.stem + ".pre-gapfill" + draft_path.suffix)
        shutil.copy2(draft_path, backup)
        draft_path.write_text("\n".join(new_lines) + "\n", encoding="utf-8")
        result.update({"applied": True, "backup_draft": str(backup)})
    return result


def reorder_draft(draft_path: Path, order_spec, dry_run: bool = False) -> dict:
    """Rearrange sections / paragraphs by id without changing any line.

    order_spec: list of ids for the top level, where any item may be {"id": "S2", "children": [...]} to also set
    that node's child order. A listed child may come from another section (it is moved). Children not listed
    keep their original order after the listed ones. Every top-level section must be listed exactly once."""
    md_text = draft_path.read_text(encoding="utf-8")
    root = build_draft_tree(md_text)
    by_id = {n["id"]: n for n in _walk(root)}
    errors, warnings = [], []
    seen = set()

    def _collect(spec):
        for item in spec:
            nid = item if isinstance(item, str) else item.get("id")
            if nid not in by_id:
                errors.append(f"unknown id: {nid}")
                continue
            if nid in seen:
                errors.append(f"id listed twice: {nid}")
            seen.add(nid)
            if isinstance(item, dict):
                _collect(item.get("children", []))
    _collect(order_spec)
    top_ids = [c["id"] for c in root["children"]]
    missing_top = [t for t in top_ids if t not in seen and t != "S0"]
    if missing_top:
        errors.append(f"top-level sections missing from the order: {missing_top}")
    if errors:
        return {"applied": False, "errors": errors}

    moved = seen

    def _rebuild(node, spec):
        listed = []
        for item in spec:
            nid = item if isinstance(item, str) else item["id"]
            child = by_id[nid]
            if isinstance(item, dict) and "children" in item:
                _rebuild(child, item["children"])
            else:
                _rebuild(child, [])
            listed.append(child)
        listed_ids = {c["id"] for c in listed}
        rest = [c for c in node.get("children", []) if c["id"] not in listed_ids and c["id"] not in moved]
        for c in rest:
            _rebuild(c, [])
        if spec and rest and node is not root:
            warnings.append(f"{node['id']}: unlisted children kept after the listed ones: {[c['id'] for c in rest]}")
        node["children"] = listed + rest

    preamble = [c for c in root["children"] if c["id"] == "S0"]
    _rebuild(root, [i for i in order_spec if (i if isinstance(i, str) else i["id"]) != "S0"])
    if preamble and preamble[0] not in root["children"]:
        root["children"].insert(0, preamble[0])
    new_lines = _node_lines(root)

    before = sorted(l for l in md_text.splitlines() if l.strip())
    after = sorted(l for l in new_lines if l.strip())
    if before != after:
        return {"applied": False, "errors": ["internal check failed: reordering would change content; nothing written"]}

    new_text = "\n".join(new_lines).rstrip("\n") + "\n"
    # Heading levels decide nesting, so a "## sub-topic" moved to the top level joins the "#" section above it
    new_tree = build_draft_tree(new_text)
    new_outline = [{"id": n["id"], "title": n["title"]} for n in _walk(new_tree) if n["kind"] == "heading"]
    backup = None
    if not dry_run:
        backup = draft_path.with_name(draft_path.stem + ".pre-reorder" + draft_path.suffix)
        shutil.copy2(draft_path, backup)
        draft_path.write_text(new_text, encoding="utf-8")
    return {"applied": not dry_run, "backup_draft": str(backup) if backup else None, "warnings": warnings,
            "lines_unchanged": True, "new_outline": new_outline}


def _token_set(text: str) -> set:
    t = text.lower()
    words = {w for w in re.findall(r"[a-z0-9][a-z0-9'\-]*", t) if w not in _STOPWORDS and len(w) > 1}
    cjk = re.findall(r"[一-鿿]", t)
    words.update(a + b for a, b in zip(cjk, cjk[1:]))
    return words


def find_redundancy(draft_path: Path, lang: str = "auto", min_similarity: float = 0.55) -> dict:
    """Candidate repeats for the user to decide on: near-duplicate paragraphs, terms defined in more than one
    place, repeated headings, repeated formulas and images used twice. Nothing is changed."""
    md_text = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    root = build_draft_tree(md_text)
    owner = {}
    for n in [root] + list(_walk(root)):
        for c in n.get("children", []):
            owner[id(c)] = n
    units = [u for u in _walk(root) if u["kind"] in ("para", "table")]
    info = []
    for u in units:
        txt = _unit_plain(u)
        info.append({"unit": u, "plain": txt, "tokens": _token_set(txt)})

    def _where(u):
        sec = owner.get(id(u), {})
        return {"id": u["id"], "line": u["line_no"], "section": sec.get("title", ""),
                "preview": _unit_plain(u)[:90]}

    def _lines(u):
        return estimate_markdown_lines("\n".join(u["lines"]), assets_base, lang)["total_lines"]

    near_dups = []
    for a_i in range(len(info)):
        a = info[a_i]
        if len(a["tokens"]) < 5:
            continue
        for b_i in range(a_i + 1, len(info)):
            b = info[b_i]
            if len(b["tokens"]) < 5:
                continue
            inter = len(a["tokens"] & b["tokens"])
            if not inter:
                continue
            jac = inter / len(a["tokens"] | b["tokens"])
            small, big = (a, b) if len(a["tokens"]) <= len(b["tokens"]) else (b, a)
            contain = inter / len(small["tokens"])
            if jac >= min_similarity or (contain >= 0.8 and len(small["tokens"]) >= 6):
                if re.sub(r"\W+", "", a["plain"].lower()) == re.sub(r"\W+", "", b["plain"].lower()):
                    kind, hint = "identical", "keep one copy"
                elif contain >= 0.8:
                    kind, hint = "contained", f"{small['unit']['id']} is mostly inside {big['unit']['id']}: keep the fuller one or merge the extra detail"
                else:
                    kind, hint = "overlapping", "merge into one paragraph, keep the clearer wording"
                near_dups.append({"type": kind, "similarity": round(jac, 2), "containment": round(contain, 2),
                                  "a": _where(a["unit"]), "b": _where(b["unit"]),
                                  "lines_saved_if_shorter_removed": _lines(small["unit"]), "suggestion": hint})
    near_dups.sort(key=lambda d: (-d["containment"], -d["similarity"]))

    definitions = {}
    for u in [x for x in _walk(root) if x["kind"] in ("para", "table", "heading")]:
        for term in _defined_terms(u):
            definitions.setdefault(term.lower(), []).append((term, u))
    repeated_defs = [{"term": v[0][0], "places": [_where(u) if u["kind"] != "heading" else
                                                   {"id": u["id"], "line": u["line_no"], "heading": u.get("title", "")}
                                                   for _, u in v]}
                     for v in definitions.values() if len({id(u) for _, u in v}) > 1]

    formulas = {}
    for u in units:
        for ln in u["lines"]:
            for f in find_math_spans(ln):
                formulas.setdefault(re.sub(r"\s+", "", f), []).append(u)
    repeated_formulas = [{"latex": k, "places": [_where(u) for u in v]} for k, v in formulas.items()
                         if len({id(u) for u in v}) > 1]

    images, hashes = {}, {}
    for u in _walk(root):
        for tag in re.findall(r"!\[[^\]]*\]\(([^)#]+)", "\n".join(u.get("lines", []))):
            images.setdefault(tag, []).append(u)
    for path_str, us in images.items():
        p = (assets_base / path_str)
        if p.exists():
            hashes.setdefault(get_image_sha256(p), []).append(path_str)
    repeated_images = [{"image": k, "places": [{"id": u["id"], "line": u["line_no"]} for u in v]}
                       for k, v in images.items() if len(v) > 1]
    repeated_images += [{"identical_files": v} for v in hashes.values() if len(v) > 1]

    return {
        "draft_path": str(draft_path),
        "near_duplicate_paragraphs": near_dups[:40],
        "terms_defined_more_than_once": repeated_defs[:40],
        "repeated_formulas": repeated_formulas[:20],
        "repeated_images": repeated_images,
        "total_findings": len(near_dups) + len(repeated_defs) + len(repeated_formulas) + len(repeated_images),
    }


def math_scan(draft_path: Path, apply: bool = False) -> dict:
    """Find LaTeX that is not in $...$ (pasted from an AI chat as plain text, or written with $$ / \\( \\) / \\[ \\]),
    and optionally wrap it. Also lists LaTeX commands the converter does not know."""
    md_text = draft_path.read_text(encoding="utf-8")
    out_lines, findings, unknown = [], [], []
    for n, line in enumerate(md_text.splitlines(), 1):
        if line.strip().startswith("<!--"):
            out_lines.append(line)
            continue
        imgs, txt = split_md_images_and_text(line)
        new_txt, delim_count = normalize_math_delimiters(txt)
        new_txt, wrapped = wrap_bare_latex(new_txt)
        if delim_count or wrapped:
            findings.append({"line": n, "delimiters_normalized": delim_count, "wrapped": wrapped,
                             "before": txt[:120], "after": new_txt[:120]})
        for f in find_math_spans(new_txt):
            for cmd in measure_latex(f)["unknown_commands"]:
                unknown.append({"line": n, "command": "\\" + cmd, "formula": f})
        out_lines.append((" ".join(imgs) + (" " + new_txt if new_txt else "")).strip() if imgs else
                         (line if new_txt == txt else new_txt))
    backup = None
    if apply and findings:
        backup = draft_path.with_name(draft_path.stem + ".pre-math-scan" + draft_path.suffix)
        shutil.copy2(draft_path, backup)
        draft_path.write_text("\n".join(out_lines) + "\n", encoding="utf-8")
    return {"draft_path": str(draft_path), "applied": bool(apply and findings), "backup_draft": str(backup) if backup else None,
            "findings": findings, "unknown_latex_commands": unknown}


def _apply_swap(lines: list, swap: dict):
    """Replace one image tag with typed text (formula / table). Returns (new_lines, error)."""
    target = swap["image"]
    text = swap["text"].strip("\n")
    for i, line in enumerate(lines):
        tags = [t for t in re.findall(r"!\[[^\]]*\]\([^)]+\)", line) if target in t]
        if not tags:
            continue
        rest = line.replace(tags[0], "", 1).strip()
        marker = f"<!-- transcribed-from: {target.split('#')[0]} -->"
        multi = "\n" in text or text.lstrip().startswith("|")
        placement = swap.get("placement", "auto")
        if not rest:
            new = [marker] + text.splitlines()
        elif multi or placement == "after":
            new = [rest, marker] + text.splitlines()
        else:
            # The typed formula takes the picture's place at the start of its paragraph
            new = [marker, f"{text} {rest}"]
        return lines[:i] + new + lines[i + 1:], None
    return lines, f"image not found in draft: {target}"


def transcribe_check(draft_path: Path, swaps: list, lang: str = "auto", pages: int = 1, apply: bool = False,
                     floor_pt: float = None) -> dict:
    """Compare a picture (formula / table / plain-text screenshot) with its typed version, in sheet lines.
    swaps: [{"image": "assets/f1.png", "text": "$...$", table Markdown or plain text, "placement": "auto"|"after",
             "uncertain": ["β or B in line 2"], "confirmed": false, "force": false, "pure_text": false}].
    "pure_text": true marks a picture that holds only text, a formula/expression or code (no drawing): it is typed
    without asking the user (no Part C question), whatever the line cost.
    A picture whose text would print below the readable floor is compared with the same picture enlarged to a
    readable size, because keeping an unreadable picture saves nothing. Swaps with "uncertain" readings are
    never applied until the user has checked them ("confirmed": true). The image file stays in assets/."""
    md_text = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    floor = floor_pt or READABLE_FLOOR_PT[detect_language(md_text, lang)]
    base_lines = md_text.splitlines()
    base_total = estimate_markdown_lines(md_text, assets_base, lang, pages)["total_lines"]
    tags = {r: t for _, t, r in reversed(_draft_image_tags(md_text))}
    results, accepted = [], []
    for sw in swaps:
        new_lines, err = _apply_swap(base_lines, sw)
        if err:
            results.append({"image": sw.get("image"), "error": err})
            continue
        total = estimate_markdown_lines("\n".join(new_lines), assets_base, lang, pages)["total_lines"]
        saved = round(base_total - total, 2)
        unknown = [c for f in find_math_spans(sw["text"]) for c in measure_latex(f)["unknown_commands"]]
        uncertain = sw.get("uncertain") or []
        res = {"image": sw["image"], "lines_with_picture": base_total, "lines_with_text": total, "lines_saved": saved}

        # How readable is the picture as it is now?
        rel = sw["image"].split("#")[0]
        tag = tags.get(rel)
        meas = None
        if tag and (assets_base / rel).exists():
            pi = parse_image_tag(tag, assets_base)
            try:
                meas = measure_picture(assets_base / rel, pi["cx"], floor, sw.get("text_px"))
            except Exception:
                meas = None
        readable_now = not meas or meas.get("printed_text_pt") is None or meas["printed_text_pt"] >= floor
        if meas and meas.get("printed_text_pt") is not None:
            res["picture_text_pt_now"] = meas["printed_text_pt"]
        if readable_now:
            decision = "use_text" if saved > 0 else "keep_picture"
            reason = "typed text saves lines" if saved > 0 else "the picture is readable and costs fewer lines"
        elif meas["readable_width_pt"] * EMU_PER_PT > COL_W_EMU:
            decision, reason = "use_text", (f"the picture cannot be readable in one column "
                                            f"({meas['text_pt_at_full_column']} pt at full width)")
        else:
            new_tag = _resize_tag(tag, pi, int(meas["readable_width_pt"] * EMU_PER_PT), assets_base)
            readable_total = estimate_markdown_lines(md_text.replace(tag, new_tag, 1), assets_base, lang, pages)["total_lines"]
            res["lines_with_readable_picture"] = readable_total
            if total <= readable_total:
                decision, reason = "use_text", "typed text costs no more lines than the picture at a readable size"
            else:
                decision, reason = "ask_user", (f"the picture is unreadable now ({meas['printed_text_pt']} pt); readable it "
                                                f"costs {round(total - readable_total, 1)} fewer lines than typed text")
        if sw.get("force"):
            decision, reason = "use_text", "user asked for the typed version"
        elif sw.get("pure_text"):
            decision, reason = "use_text", "pure-text picture (text / formula / code only): always typed"
        res.update({"decision": decision, "reason": reason, "unknown_latex_commands": unknown,
                    "uncertain": uncertain, "needs_user_check": bool(uncertain) and not sw.get("confirmed"),
                    "pure_text": bool(sw.get("pure_text"))})
        results.append(res)
        if decision == "use_text" and not unknown and not res["needs_user_check"]:
            accepted.append(sw)
    combined_lines = base_lines
    for sw in accepted:
        combined_lines, _ = _apply_swap(combined_lines, sw)
    combined_total = estimate_markdown_lines("\n".join(combined_lines), assets_base, lang, pages)["total_lines"]
    backup = None
    if apply and accepted:
        backup = draft_path.with_name(draft_path.stem + ".pre-transcribe" + draft_path.suffix)
        shutil.copy2(draft_path, backup)
        draft_path.write_text("\n".join(combined_lines) + "\n", encoding="utf-8")
    return {"draft_path": str(draft_path), "applied": bool(apply and accepted), "backup_draft": str(backup) if backup else None,
            "readable_floor_pt": floor, "lines_before": base_total, "lines_after_accepted_swaps": combined_total,
            "total_lines_saved": round(base_total - combined_total, 2), "swaps": results}


def _redraw_review_page(work_dir: Path, results: list) -> str:
    """_review/redraws.html: each hand-drawn original next to its redraw, with the numbers and the label
    checklist, so the user can confirm in one look that nothing was lost or changed."""
    import html
    out_dir = Path(work_dir) / "_review"
    out_dir.mkdir(exist_ok=True)
    cards = []
    for n, r in enumerate(results, 1):
        if r.get("error"):
            continue
        labels = "".join(f"<li>{html.escape(str(x))}</li>" for x in r.get("labels", [])) or "<li>(none listed)</li>"
        unsure = "".join(f"<li>{html.escape(str(x))}</li>" for x in r.get("uncertain", []))
        cards.append(
            f"<section><h2>{n}. {html.escape(r['image'])} → {html.escape(r['redraw'])}</h2>"
            f"<div class='pair'><figure><img src='../{html.escape(r['image'])}'><figcaption>Your original</figcaption></figure>"
            f"<figure><img src='../{html.escape(r['redraw'])}'><figcaption>Redraw</figcaption></figure></div>"
            f"<p>Prints at {r.get('redraw_text_pt')} pt (readable from {r.get('readable_floor_pt')} pt) · "
            f"sheet lines: original {r.get('lines_with_original')}, redraw {r.get('lines_with_redraw')} "
            f"({r.get('lines_saved')} saved)</p>"
            f"<p>Check every label and value from your drawing is on the redraw:</p><ul>{labels}</ul>"
            + (f"<p><b>Not sure I read these right:</b></p><ul>{unsure}</ul>" if unsure else "")
            + "</section>")
    page = ("<!doctype html><meta charset='utf-8'><title>Redraw review</title><style>"
            "body{font-family:Georgia,serif;max-width:1100px;margin:24px auto;color:#222}"
            ".pair{display:flex;gap:24px;align-items:flex-start}figure{flex:1;margin:0}"
            "img{max-width:100%;border:1px solid #ccc;background:#fff}figcaption{color:#666;font-size:14px}"
            "section{border-top:1px solid #ddd;padding:12px 0}</style>"
            "<h1>Redrawn figures: please compare</h1>" + "".join(cards))
    path = out_dir / "redraws.html"
    path.write_text(page, encoding="utf-8")
    return str(path)


def redraw_check(draft_path: Path, redraws: list, lang: str = "auto", pages: int = 1, apply: bool = False,
                 floor_pt: float = None) -> dict:
    """Compare a hand-drawn picture (sketch, graph, tree, network) with the clean figure the agent redrew from it.
    redraws: [{"image": "assets/image27.png", "redraw": "assets/k_bb.png", "drawn_font_pt": 6,
               "width_pct": 70 (optional), "labels": ["every label and value copied from the original"],
               "uncertain": ["is it 1950 or 1930?"], "confirmed": false}].
    The redraw must be saved by a plotting tool with its dpi (>= 200), so its printed label size is exact.
    Measures the redraw's printed label size (placed at width_pct, or at the narrowest readable width), and the
    sheet lines with the original (now, and enlarged to a readable size if it is unreadable) vs with the redraw.
    A redraw changes the student's own drawing, so it is applied only after the user compared the two
    ("confirmed": true, after looking at _review/redraws.html) and only if its labels print readably."""
    md_text = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    floor = floor_pt or READABLE_FLOOR_PT[detect_language(md_text, lang)]
    col_pt = COL_W_EMU / float(EMU_PER_PT)
    base_total = estimate_markdown_lines(md_text, assets_base, lang, pages)["total_lines"]
    tags = {r: t for _, t, r in reversed(_draft_image_tags(md_text))}
    results, accepted = [], []
    for rd in redraws:
        orig_rel, new_rel = rd.get("image", "").split("#")[0], rd.get("redraw", "").split("#")[0]
        res = {"image": orig_rel, "redraw": new_rel, "labels": rd.get("labels") or [],
               "uncertain": rd.get("uncertain") or [], "readable_floor_pt": floor}
        tag = tags.get(orig_rel)
        drawn_w = rd.get("drawn_width_pt") or (png_drawn_width_pt(assets_base / new_rel)
                                               if (assets_base / new_rel).exists() else None)
        if not tag:
            res["error"] = f"image not found in draft: {orig_rel}"
        elif not (assets_base / new_rel).exists():
            res["error"] = f"redraw file not found: {new_rel}"
        elif not rd.get("drawn_font_pt"):
            res["error"] = "drawn_font_pt missing: give the smallest normal label size you drew with"
        elif not drawn_w:
            res["error"] = "drawn width unknown: save the redraw with savefig(dpi=300 or more), or add drawn_width_pt"
        if res.get("error"):
            results.append(res)
            continue
        font = float(rd["drawn_font_pt"])
        pi = parse_image_tag(tag, assets_base)
        # The original as it is now, and at a readable size (keeping an unreadable original saves nothing)
        try:
            meas = measure_picture(assets_base / orig_rel, pi["cx"], floor)
        except Exception:
            meas = None
        res["lines_with_original"] = base_total
        if meas and meas.get("printed_text_pt") is not None:
            res["original_text_pt_now"] = meas["printed_text_pt"]
            if meas["printed_text_pt"] < floor and meas["readable_width_pt"] * EMU_PER_PT <= COL_W_EMU:
                big = _resize_tag(tag, pi, int(meas["readable_width_pt"] * EMU_PER_PT), assets_base)
                res["lines_with_readable_original"] = estimate_markdown_lines(
                    md_text.replace(tag, big, 1), assets_base, lang, pages)["total_lines"]
            elif meas["printed_text_pt"] < floor:
                res["original_note"] = (f"the original cannot be readable in one column "
                                        f"({meas['text_pt_at_full_column']} pt at full width)")
        # The redraw, placed where the original was
        want = drawn_figure_measure(drawn_w, font, drawn_w, floor)["readable_width_pt"]
        width_pt = col_pt * float(rd["width_pct"]) / 100.0 if rd.get("width_pct") else min(col_pt, max(want, 1.0))
        # A fresh shorthand in the original's layout family, so the redraw keeps its own proportions
        pct = max(5, min(100, math.ceil(100 * width_pt / col_pt)))
        if pi["mode"] == "inline":
            spec = f"inline-{pct}"
        elif pi.get("side") == "left" and pct <= 48:
            spec = f"left-{pct}"
        elif pi["mode"] == "anchor" and pct <= 48:
            spec = f"right-{pct}"
        else:
            spec = f"w{pct}"
        new_tag = f"![]({new_rel}#{spec})"
        placed = parse_image_tag(new_tag, assets_base)["cx"] / float(EMU_PER_PT)
        dm = drawn_figure_measure(placed, font, drawn_w, floor)
        new_md = md_text.replace(tag, new_tag, 1)
        total = estimate_markdown_lines(new_md, assets_base, lang, pages)["total_lines"]
        readable = dm["printed_text_pt"] >= floor
        res.update({"redraw_tag": new_tag, "redraw_width_pct_of_column": round(100 * placed / col_pt),
                    "redraw_text_pt": dm["printed_text_pt"], "redraw_readable": readable,
                    "redraw_readable_width_pct_of_column": dm["readable_width_pct_of_column"],
                    "lines_with_redraw": total, "lines_saved": round(base_total - total, 2),
                    "needs_user_check": not rd.get("confirmed")})
        if not readable:
            res["next_step"] = (f"labels print at {dm['printed_text_pt']} pt (< {floor}): place it wider (needs "
                                f"{dm['readable_width_pct_of_column']}% of the column) or redraw with larger labels")
        elif not rd.get("confirmed"):
            res["next_step"] = ("show _review/redraws.html; ask the user to compare (Part C, --about the original) "
                                "and every uncertain reading (Part E); then add \"confirmed\": true")
        if not res["labels"]:
            res.setdefault("warnings", []).append("no labels listed: copy every label and value from the original "
                                                  "into \"labels\" so the user can check none was lost")
        results.append(res)
        if readable and rd.get("confirmed"):
            accepted.append((tag, new_tag, orig_rel))
    review = _redraw_review_page(assets_base, results) if any(not r.get("error") for r in results) else None
    new_lines, backup = md_text.splitlines(), None
    for tag, new_tag, orig_rel in accepted:
        i = next(k for k, ln in enumerate(new_lines) if tag in ln)
        new_lines[i] = new_lines[i].replace(tag, new_tag, 1)
        new_lines.insert(i, f"<!-- redrawn-from: {orig_rel} -->")
    new_text = "\n".join(new_lines) + "\n"
    combined_total = estimate_markdown_lines(new_text, assets_base, lang, pages)["total_lines"] if accepted else base_total
    if apply and accepted:
        backup = draft_path.with_name(draft_path.stem + ".pre-redraw" + draft_path.suffix)
        shutil.copy2(draft_path, backup)
        draft_path.write_text(new_text, encoding="utf-8")
    return {"draft_path": str(draft_path), "applied": bool(apply and accepted), "backup_draft": str(backup) if backup else None,
            "review_page": review, "readable_floor_pt": floor, "lines_before": base_total,
            "lines_after_confirmed_redraws": combined_total, "total_lines_saved": round(base_total - combined_total, 2),
            "redraws": results}


TABLE_FLOAT_RE = re.compile(r"<!--\s*table-float:\s*(left|right)\s+(\d+)\s*-->")
TABLE_FLOAT_GAP_DXA = 113          # text keeps ~2 mm away from a floated table
TABLE_FLOAT_MAX_SHARE = 0.55       # table-fit suggests floating a table that needs at most 55% of the column


def parse_table_float(line: str):
    """('right'|'left', width_dxa) from a <!-- table-float: right 1960 --> comment, else None."""
    m = TABLE_FLOAT_RE.match(line.strip())
    if not m:
        return None
    return m.group(1), max(800, min(TABLE_TOTAL_W_DXA - 600, int(m.group(2))))


_TAG_RE = re.compile(r"(!\[[^\]]*\]\()([^)#]+)(?:#([^)]+))?\)")


def _rescale_image_tag(tag: str, fw: float, fh: float, new_rel: str = None) -> str:
    """Rewrite an image tag after its picture lost blank margins, so the remaining content keeps its printed
    size (fw / fh = new / old pixel width / height). Only the margin's space is saved."""
    m = _TAG_RE.match(tag)
    head, rel, spec = m.group(1), new_rel or m.group(2), m.group(3) or "full"
    if spec.startswith(("anchor:", "inline:")):
        kind, body = spec.split(":", 1)
        kv = [p.split("=", 1) for p in body.split(",") if "=" in p]
        vals = dict(kv)
        old_cx = int(vals.get("cx", 800000))
        new_cx = max(1, int(old_cx * fw))
        out = []
        for k, v in kv:
            if k == "cx":
                v = str(new_cx)
            elif k == "cy":
                v = str(max(1, int(int(v) * fh)))
            elif k == "offH" and kind == "anchor" and int(v) > 0 and abs(int(v) + old_cx - COL_W_EMU) < 60000:
                v = str(int(v) + old_cx - new_cx)  # right-aligned picture stays right-aligned
            out.append(f"{k}={v}")
        new_spec = f"{kind}:" + ",".join(out)
    elif spec == "inline":
        new_spec = spec  # natural 96-dpi width already follows the pixel width
    elif re.fullmatch(r"inline-\d+", spec):
        new_spec = f"inline-{max(5, round(int(spec[7:]) * fw))}"
    elif spec.startswith(("right", "left")):
        side = "right" if spec.startswith("right") else "left"
        pct_m = re.search(r"(\d+)", spec)
        new_spec = f"{side}-{max(12, round((int(pct_m.group(1)) if pct_m else 38) * fw))}"
    else:
        pct_m = re.search(r"(\d+)", spec)
        pct = round((int(pct_m.group(1)) if pct_m else 100) * fw)
        new_spec = spec if pct >= 99 else f"w{max(10, pct)}"
    return f"{head}{rel}#{new_spec})"


def trim_images(draft_path: Path, only: list = None, tolerance: int = 10, pad_px: int = None,
                min_saving: float = 0.05, apply: bool = False, lang: str = "auto", pages: int = 1) -> dict:
    """Crop blank margins off the draft's screenshots. Reports per image and the sheet lines saved; with
    apply=True writes the cropped files (originals kept in assets/_untrimmed/) and rescales the image tags."""
    import image_trim
    md_text = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    rels = []
    for tag in re.findall(r"!\[[^\]]*\]\([^)]+\)", md_text):
        rel = _TAG_RE.match(tag).group(2)
        if rel not in rels and (not only or any(o in rel for o in only)):
            rels.append(rel)

    tmp_dir = Path(tempfile.mkdtemp(prefix="cheatsheet_trim_est_"))
    plans, swaps = [], {}
    try:
        for rel in rels:
            src = (assets_base / rel)
            if not src.exists():
                plans.append({"image": rel, "trim": False, "reason": "file not found"})
                continue
            plan = image_trim.plan_trim(src, tolerance, pad_px, min_saving)
            plan["image"] = rel
            if plan.get("trim"):
                new_rel = rel if not plan["converted_from_jpeg"] else str(Path(rel).with_suffix(".png"))
                tmp_out = tmp_dir / f"{len(swaps)}_{Path(new_rel).name}"
                image_trim.write_png(tmp_out, plan["_img"], tuple(plan["box"]))
                ow, oh = plan["original_px"]
                nw, nh = plan["trimmed_px"]
                swaps[rel] = {"new_rel": new_rel, "tmp": tmp_out, "fw": nw / float(ow), "fh": nh / float(oh), "plan": plan}
            if plan.get("_tmp"):
                shutil.rmtree(plan["_tmp"], ignore_errors=True)
            plans.append({k: v for k, v in plan.items() if not k.startswith("_") and k != "box"})

        def _rewrite(text, use_tmp):
            def _one(m):
                tag = m.group(0)
                rel = _TAG_RE.match(tag).group(2)
                if rel not in swaps:
                    return tag if not use_tmp else tag.replace(f"]({rel}", f"]({(assets_base / rel).resolve()}", 1)
                sw = swaps[rel]
                return _rescale_image_tag(tag, sw["fw"], sw["fh"], str(sw["tmp"]) if use_tmp else sw["new_rel"])
            return re.sub(r"!\[[^\]]*\]\([^)]+\)", _one, text)

        before = estimate_markdown_lines(md_text, assets_base, lang, pages)["total_lines"]
        after = estimate_markdown_lines(_rewrite(md_text, True), assets_base, lang, pages)["total_lines"] if swaps else before

        backup_draft = None
        if apply and swaps:
            untrimmed = assets_base / "assets" / "_untrimmed"
            untrimmed.mkdir(parents=True, exist_ok=True)
            for rel, sw in swaps.items():
                src = assets_base / rel
                keep = untrimmed / src.name
                if not keep.exists():
                    shutil.copy2(src, keep)
                shutil.copy2(sw["tmp"], assets_base / sw["new_rel"])
            backup_draft = draft_path.with_name(draft_path.stem + ".pre-trim" + draft_path.suffix)
            shutil.copy2(draft_path, backup_draft)
            draft_path.write_text(_rewrite(md_text, False), encoding="utf-8")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    return {"draft_path": str(draft_path), "applied": bool(apply and swaps),
            "backup_draft": str(backup_draft) if backup_draft else None,
            "originals_kept_in": "assets/_untrimmed/" if apply and swaps else None,
            "images_checked": len(rels), "images_to_trim": len(swaps),
            "lines_before": before, "lines_after": after, "lines_saved": round(before - after, 1),
            "images": plans}


# ============================================================================
# Picture readability: image-check (measure + resize) and split-image
# ============================================================================

# Smallest printed font size a student can still read on a laser-printed sheet. Starting values: the sheet
# body is 6 pt (EN) / 5 pt (CN); Chinese characters need more strokes, so their floor is higher. The user's
# own print test should replace them (--floor-pt).
READABLE_FLOOR_PT = {"en": 4.5, "zh": 5.0}
OVERSIZE_FACTOR = 1.25   # text this much above the floor is "bigger than needed" (criterion 5)
FIT_MARGIN = 1.05        # resize to 5% above the floor to absorb the measuring error
EMU_PER_PT = 12700


def _draft_image_tags(md_text: str) -> list:
    """(line_index, tag, rel_path) for every image tag in the draft, in order."""
    out = []
    for i, line in enumerate(md_text.splitlines()):
        for tag in re.findall(r"!\[[^\]]*\]\([^)]+\)", line):
            out.append((i, tag, _TAG_RE.match(tag).group(2)))
    return out


def _resize_tag(tag: str, pi: dict, new_cx: int, assets_base: Path) -> str:
    """Rewrite an image tag so the picture prints new_cx EMU wide (same aspect, same layout family). The
    shorthand spec is rescaled first; if its height caps would stop it reaching the width, explicit sizes are
    written instead (the shorthand flag is kept, so pairing and anti-pinch still apply)."""
    new_cx = int(min(COL_W_EMU, max(1, new_cx)))
    cand = _rescale_image_tag(tag, new_cx / float(pi["cx"]), new_cx / float(pi["cx"]))
    got = parse_image_tag(cand, assets_base)
    if got and abs(got["cx"] - new_cx) <= 0.03 * new_cx:
        return cand
    q = dict(pi)
    q["cx"], q["cy"] = new_cx, int(new_cx * pi["aspect"])
    if q["mode"] == "anchor":
        if pi.get("side") == "left":
            q["offH"] = 0
        elif new_cx >= int(COL_W_EMU * 0.95):
            q["offH"] = 16510
        else:
            # Right-hand float (the skill's default side), also for a full-width picture shrunk to a side float
            q["offH"] = COL_W_EMU - new_cx
        q["px"], q["py"] = _calc_wrap_poly_bounds(q["cx"], q["cy"])
    return format_parsed_image_to_tag(q).replace("![](", tag[:tag.index("](") + 2], 1)


def _replace_tag_once(md_text: str, old: str, new: str) -> str:
    return md_text.replace(old, new, 1)


def measure_picture(img_path: Path, cx_emu: int, floor_pt: float, text_px: float = None) -> dict:
    """Text size of one picture now, and the width it needs to stay readable."""
    import image_text
    a = image_text.analyze(img_path, text_px)
    col_pt = COL_W_EMU / float(EMU_PER_PT)
    width_pt = cx_emu / float(EMU_PER_PT)
    res = {"analysis": a, "printed_width_pt": round(width_pt, 1),
           "printed_width_pct_of_column": round(100 * width_pt / col_pt)}
    basis = a.get("basis_text_px")
    if not basis or a.get("kind_guess") in ("blank", "graphic"):
        res.update({"printed_text_pt": None, "readable_width_pt": None})
        return res
    now_pt = image_text.printed_text_pt(width_pt, a["width_px"], basis)
    need_pt = image_text.readable_width_pt(floor_pt, a["width_px"], basis) * FIT_MARGIN
    res.update({
        "printed_text_pt": round(now_pt, 2),
        "readable_width_pt": round(need_pt, 1),
        "readable_width_pct_of_column": round(100 * need_pt / col_pt),
        "text_pt_at_full_column": round(image_text.printed_text_pt(col_pt, a["width_px"], basis), 2),
    })
    return res


def png_drawn_width_pt(img_path: Path):
    """Width the picture was drawn at, from the PNG's pHYs (pixels per metre) chunk, or None. Figures saved by a
    plotting tool (e.g. matplotlib savefig(dpi=600)) record it; screenshots record 72/144 dpi, which says nothing
    about a drawn size, so only >= 200 dpi counts."""
    data = Path(img_path).read_bytes()
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    i = data.find(b"pHYs", 8)
    if i < 0 or data[i + 12] != 1:   # unit 1 = metre
        return None
    ppm = struct.unpack(">I", data[i + 4:i + 8])[0]
    width_px = struct.unpack(">I", data[16:20])[0]
    if ppm * 0.0254 < 200:
        return None
    return width_px / (ppm * 0.0254) * 72.0


def drawn_figure_measure(width_pt: float, drawn_font_pt: float, drawn_width_pt: float, floor_pt: float) -> dict:
    """Text size of a figure the agent drew itself, from the font size it drew with: Word scales the whole figure
    by placed width / drawn width, so labels drawn at 6 pt on a 100 pt-wide figure placed 50 pt wide print at 3 pt.
    Uses the drawn label size (not sub/superscripts, which body text also prints smaller)."""
    col_pt = COL_W_EMU / float(EMU_PER_PT)
    scale = width_pt / drawn_width_pt
    need_pt = drawn_width_pt * floor_pt / drawn_font_pt * FIT_MARGIN
    return {"printed_text_pt": round(drawn_font_pt * scale, 2), "readable_width_pt": round(need_pt, 1),
            "readable_width_pct_of_column": round(100 * need_pt / col_pt),
            "text_pt_at_full_column": round(drawn_font_pt * col_pt / drawn_width_pt, 2),
            "drawn_width_pt": round(drawn_width_pt, 1), "placed_pct_of_drawn": round(100 * scale),
            "measured_by": f"agent: drawn with {drawn_font_pt} pt labels, {round(drawn_width_pt, 1)} pt wide",
            "confidence": "high"}


def image_check(draft_path: Path, plan: dict = None, floor_pt: float = None, lang: str = "auto", pages: int = 1,
                apply: bool = False, only: list = None) -> dict:
    """Measure the text in every picture of the draft, flag the pictures that need the user's decision, and
    (with apply=True, for the pictures named in `only`) resize them to the narrowest readable width.
    plan: {"assets/x.png": {"text_px": 14, "no_text_to_read": true, "flag": "reason", "floor_pt": 4,
                            "drawn_font_pt": 6, "drawn_width_pt": 120}} (drawn_*: a figure the agent drew itself;
    drawn_width_pt defaults to the PNG's own dpi record)."""
    plan = plan or {}
    md_text = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    resolved_lang = detect_language(md_text, lang)
    floor = floor_pt or READABLE_FLOOR_PT[resolved_lang]
    base_total = estimate_markdown_lines(md_text, assets_base, lang, pages)["total_lines"]

    seen, images, resized = set(), [], {}
    for _, tag, rel in _draft_image_tags(md_text):
        if rel in seen:
            continue
        seen.add(rel)
        entry = {"image": rel, "tag": tag}
        src = assets_base / rel
        pi = parse_image_tag(tag, assets_base)
        if not src.exists() or pi is None:
            entry["error"] = "file not found"
            images.append(entry)
            continue
        opts = plan.get(rel) or plan.get(Path(rel).name) or {}
        img_floor = float(opts.get("floor_pt", floor))
        try:
            m = measure_picture(src, pi["cx"], img_floor, opts.get("text_px"))
        except Exception as exc:  # unreadable file format: report, never stop the run
            entry["error"] = f"cannot measure: {exc}"
            images.append(entry)
            continue
        a = m.pop("analysis")
        entry.update(m)
        entry.update({
            "px": [a["width_px"], a["height_px"]],
            "kind_guess": a.get("kind_guess"),
            "text_lines_found": a.get("text_lines", 0),
            "text_sizes_px": a.get("text_sizes", []),
            "smallest_text_used_px": a.get("basis_text_px"),
            "measured_by": a.get("basis_source"),
            "confidence": a.get("confidence", "low"),
            "low_confidence_reasons": a.get("low_confidence_reasons", []),
            "smaller_text_ignored": a.get("smaller_text_ignored", []),
            "separable_text": a.get("separable_text", []),
        })
        if opts.get("no_text_to_read"):
            entry.update({"printed_text_pt": None, "readable_width_pt": None, "measured_by": "agent: no text to read"})
        drawn_w = opts.get("drawn_width_pt") or png_drawn_width_pt(src)
        if opts.get("drawn_font_pt"):
            if drawn_w:
                entry.update(drawn_figure_measure(entry["printed_width_pt"], float(opts["drawn_font_pt"]),
                                                  float(drawn_w), img_floor))
            else:
                entry["drawn_note"] = ("drawn_font_pt given but the drawn width is unknown: save the figure with its "
                                       "dpi (savefig(dpi=...)) or add drawn_width_pt; measured from pixels instead")
        elif drawn_w and entry["printed_width_pt"] < 0.9 * drawn_w:
            # A plotted figure placed narrower than it was drawn shrinks every label by the same ratio
            entry["drawn_note"] = (f"drawn {round(drawn_w)} pt wide but placed {entry['printed_width_pt']} pt "
                                   f"({round(100 * entry['printed_width_pt'] / drawn_w)}%): its labels print that much "
                                   "smaller. Place it at its drawn width, or redraw it at the placed width")

        flags = []
        now_pt = entry.get("printed_text_pt")
        target_cx = None
        if entry["kind_guess"] in ("text_only", "table_or_boxed_text") and not opts.get("no_text_to_read"):
            flags.append("1_mostly_text")
        if entry["separable_text"]:
            flags.append("2_separable_text")
        if now_pt is not None:
            need_cx = int(entry["readable_width_pt"] * EMU_PER_PT)
            if entry["readable_width_pt"] * EMU_PER_PT > COL_W_EMU:
                flags.append("4_cannot_fit_column")
                target_cx = COL_W_EMU
            elif now_pt < img_floor:
                flags.append("3_unreadable")
                target_cx = need_cx
            elif now_pt >= img_floor * OVERSIZE_FACTOR:
                target_cx = need_cx  # criterion 5 only if the shrink saves >= 1 line (checked below)
        if opts.get("flag"):
            flags.append("agent: " + str(opts["flag"]))

        if target_cx and abs(target_cx - pi["cx"]) > 0.03 * pi["cx"]:
            new_tag = _resize_tag(tag, pi, target_cx, assets_base)
            new_total = estimate_markdown_lines(_replace_tag_once(md_text, tag, new_tag), assets_base, lang, pages)["total_lines"]
            entry["resized_tag"] = new_tag
            entry["lines_change_if_resized"] = round(new_total - base_total, 1)
            if now_pt >= img_floor * OVERSIZE_FACTOR and new_total <= base_total - 1:
                flags.append("5_bigger_than_needed")
            if any(f[:2] in ("3_", "4_", "5_") for f in flags):
                resized[rel] = (tag, new_tag)
        entry["flags"] = flags
        entry["flagged"] = bool(flags)
        entry["next_step"] = _picture_next_step(entry, img_floor)
        images.append(entry)

    applied = []
    backup = None
    if apply and only:
        new_md = md_text
        for rel, (old, new) in resized.items():
            if any(o in rel for o in only):
                new_md = new_md.replace(old, new)
                applied.append(rel)
        if applied:
            backup = draft_path.with_name(draft_path.stem + ".pre-image-check" + draft_path.suffix)
            shutil.copy2(draft_path, backup)
            draft_path.write_text(new_md, encoding="utf-8")

    flagged = [e for e in images if e.get("flagged")]
    low_conf = [e["image"] for e in images if e.get("confidence") == "low" and e.get("measured_by") == "auto"]
    for e in images:
        e.pop("tag", None)
    return {"draft_path": str(draft_path), "readable_floor_pt": floor, "language": resolved_lang,
            "images_checked": len(images), "images_flagged": len(flagged),
            "flagged_images": [e["image"] for e in flagged],
            "check_by_looking": low_conf,
            "applied": applied, "backup_draft": str(backup) if backup else None,
            "lines_before": base_total, "images": images}


def picture_review_page(draft_path: Path, check: dict) -> dict:
    """One HTML page with every picture numbered (flagged ones first): shown at its printed size and enlarged,
    with where it is in the user's files, the measured text size, the flags and the suggested change. The user
    looks once and replies with the numbers they want changed (one Part C question for the whole page)."""
    import html
    work_dir = Path(draft_path).parent
    out_dir = work_dir / "_review"
    out_dir.mkdir(exist_ok=True)
    entries = [e for e in check["images"] if not e.get("error")]
    entries.sort(key=lambda e: (not e.get("flagged"), check["images"].index(e)))
    cards, numbered = [], []
    for n, e in enumerate(entries, 1):
        try:
            where = locate(draft_path, image=e["image"]).get("say", "")
        except Exception:  # a missing source map must not stop the page
            where = ""
        numbered.append({"number": n, "image": e["image"], "flagged": bool(e.get("flagged"))})
        w = e.get("printed_width_pt") or 50
        text_pt = e.get("printed_text_pt")
        facts = [f"printed {w} pt wide ({e.get('printed_width_pct_of_column')}% of column)",
                 f"text prints at {text_pt} pt" if text_pt else "no text measured",
                 f"measured: {e.get('measured_by')}"]
        notes = [e.get("next_step") or ""] + ([e["drawn_note"]] if e.get("drawn_note") else [])
        cards.append(
            f'<div class="card{" flag" if e.get("flagged") else ""}"><h2>{n}. {html.escape(Path(e["image"]).name)}'
            f'{" &mdash; " + html.escape(", ".join(e.get("flags", []))) if e.get("flags") else ""}</h2>'
            f'<p class="where">{html.escape(where)}</p><div class="pics">'
            f'<figure><img src="../{html.escape(e["image"])}" style="width:{w}pt"><figcaption>as printed</figcaption></figure>'
            f'<figure><img src="../{html.escape(e["image"])}" style="width:{min(3 * w, 520)}pt"><figcaption>enlarged</figcaption></figure>'
            f'</div><p>{html.escape(" · ".join(facts))}</p><p class="next">{html.escape(" ".join(notes))}</p></div>')
    page = ("<!doctype html><meta charset='utf-8'><title>Picture review</title><style>"
            "body{font:14px -apple-system,Segoe UI,sans-serif;margin:16px;background:#fff;color:#111}"
            ".card{border:1px solid #ccc;border-radius:6px;padding:8px 12px;margin:10px 0}.flag{border-color:#c60}"
            "h2{font-size:15px;margin:4px 0}.pics{display:flex;gap:24px;align-items:flex-start;flex-wrap:wrap}"
            "figure{margin:0}img{border:1px dashed #999;max-width:100%}figcaption{font-size:11px;color:#666}"
            ".where{color:#555;margin:2px 0}.next{color:#a40}</style>"
            "<h1>Pictures on your cheat sheet</h1><p>View at 100% zoom: the left copy is about the printed size. "
            "Reply with the numbers you want changed and how (e.g. <i>3 bigger, 7 type it out</i>). "
            f"Pictures 1&ndash;{sum(1 for x in numbered if x['flagged'])} are flagged.</p>" + "".join(cards))
    path = out_dir / "pictures.html"
    path.write_text(page, encoding="utf-8")
    return {"review_page": str(path), "numbered": numbered}


def _picture_next_step(e: dict, floor: float) -> str:
    """One-line recommendation following the picture decision order in SKILL.md."""
    f = e.get("flags", [])
    if "1_mostly_text" in f:
        return "Type it out: write the LaTeX / table / text and run transcribe-check (it also compares with a readable-size picture)."
    if "2_separable_text" in f:
        return "Split it: split-image with the 'separable_text' boxes; type the title/caption, keep the drawing."
    if "4_cannot_fit_column" in f:
        return (f"Even a full column prints its text at {e.get('text_pt_at_full_column')} pt (< {floor}). "
                "Ask: crop to the needed part, split off the text, type it, or accept it small.")
    if "3_unreadable" in f:
        return (f"Text prints at {e.get('printed_text_pt')} pt (< {floor}). Ask: enlarge to "
                f"{e.get('readable_width_pct_of_column')}% of the column ({e.get('lines_change_if_resized'):+} lines), crop, or type it.")
    if "5_bigger_than_needed" in f:
        return (f"Text prints at {e.get('printed_text_pt')} pt; shrinking to {e.get('readable_width_pct_of_column')}% "
                f"saves {-e.get('lines_change_if_resized', 0)} lines. Ask before applying.")
    if any(x.startswith("agent:") for x in f):
        return "Ask the user about the issue you flagged."
    return "No change needed."


def split_image(draft_path: Path, specs: list, lang: str = "auto", pages: int = 1, floor_pt: float = None,
                apply: bool = False) -> dict:
    """Cut a picture into pieces: drawing pieces stay pictures (each sized on its own), text pieces become typed
    text. spec: {"image": "assets/c.png", "pieces": [{"box": [l,t,r,b], "size": "fit"|"same"|"<spec>"},
    {"box": [...], "text": "typed text"}], "uncertain": [...], "confirmed": bool}. Typed text from above the first
    drawing piece goes before it, the rest after it ("text_position": "before"|"after" puts it all on one side)."""
    import image_text
    import image_trim
    md_text = draft_path.read_text(encoding="utf-8")
    assets_base = draft_path.parent
    resolved_lang = detect_language(md_text, lang)
    floor = floor_pt or READABLE_FLOOR_PT[resolved_lang]
    base_total = estimate_markdown_lines(md_text, assets_base, lang, pages)["total_lines"]
    tmp_dir = Path(tempfile.mkdtemp(prefix="cheatsheet_split_"))
    results, writes, new_md = [], [], md_text
    try:
        for n, sp in enumerate(specs):
            rel = sp["image"]
            hit = next(((i, t) for i, t, r in _draft_image_tags(new_md) if r == rel), None)
            if hit is None:
                results.append({"image": rel, "error": "image not found in draft"})
                continue
            line_idx, tag = hit
            pi = parse_image_tag(tag, assets_base)
            src = assets_base / rel
            img, tmp = image_text.load_image(src)
            if tmp:
                shutil.rmtree(tmp, ignore_errors=True)
            W, H = img["width"], img["height"]
            pic_tags, texts, pieces_out = [], [], []
            for k, piece in enumerate(sp.get("pieces", [])):
                l, t, r, b = [int(v) for v in piece["box"]]
                l, t, r, b = max(0, l), max(0, t), min(W, r), min(H, b)
                if r <= l or b <= t:
                    pieces_out.append({"box": piece["box"], "error": "empty box"})
                    continue
                if "text" in piece:
                    texts.append(((t, b), piece["text"]))
                    pieces_out.append({"box": [l, t, r, b], "becomes": "typed text"})
                    continue
                stem = Path(rel).stem
                piece_rel = str(Path(rel).with_name(f"{stem}__part{k + 1}.png"))
                tmp_png = tmp_dir / f"{n}_{k}.png"
                image_trim.write_png(tmp_png, img, (l, t, r, b))
                size = piece.get("size", "fit")
                same_cx = int(pi["cx"] * (r - l) / float(W))
                tmp_tag = tag.replace(f"]({rel}", f"]({tmp_png}", 1)
                ppi = parse_image_tag(tmp_tag, assets_base)
                info = {"box": [l, t, r, b], "becomes": "picture", "file": piece_rel}
                if size == "same":
                    target = same_cx
                elif size == "fit":
                    meas = measure_picture(tmp_png, same_cx, floor, piece.get("text_px"))
                    target = int(meas["readable_width_pt"] * EMU_PER_PT) if meas.get("readable_width_pt") else same_cx
                    info.update({"text_pt_at_same_scale": meas.get("printed_text_pt"),
                                 "readable_width_pct_of_column": meas.get("readable_width_pct_of_column")})
                    if meas.get("readable_width_pt") and meas["readable_width_pt"] * EMU_PER_PT > COL_W_EMU:
                        info["warning"] = f"text stays below {floor} pt even at full column width"
                else:
                    target = None
                if target is None:
                    new_tag = f"![]({tmp_png}#{size})"
                else:
                    new_tag = _resize_tag(tmp_tag, ppi, target, assets_base)
                pic_tags.append((new_tag, str(tmp_png), piece_rel, t))
                info["printed_width_pct_of_column"] = round(100 * min(COL_W_EMU, target or same_cx) / COL_W_EMU)
                pieces_out.append(info)
                writes.append((tmp_png, assets_base / piece_rel))

            lines = new_md.splitlines()
            line = lines[line_idx]
            joined_tags = " ".join(pt[0] for pt in pic_tags)
            new_line = line.replace(tag, joined_tags, 1).strip()
            marker = f"<!-- split-from: {rel} -->"
            # Text cut from above the drawing (a title) goes before it, text from below (a caption) after it
            first_pic_top = min((pt[3] for pt in pic_tags), default=H)
            pos = sp.get("text_position")
            before = [x for (tb, tx) in texts if pos == "before" or (pos is None and tb[1] <= first_pic_top)
                      for x in tx.splitlines()]
            after = [x for (tb, tx) in texts if not (pos == "before" or (pos is None and tb[1] <= first_pic_top))
                     for x in tx.splitlines()]
            block = [marker] + before + ([new_line] if new_line else []) + after
            new_md_try = "\n".join(lines[:line_idx] + block + lines[line_idx + 1:])
            est_md = new_md_try
            new_md_final = new_md_try
            for _, tmp_path, final_rel, _ in pic_tags:
                new_md_final = new_md_final.replace(tmp_path, final_rel)
            total = estimate_markdown_lines(est_md, assets_base, lang, pages)["total_lines"]
            uncertain = sp.get("uncertain") or []
            blocked = bool(uncertain) and not sp.get("confirmed")
            results.append({"image": rel, "pieces": pieces_out, "lines_saved": round(base_total - total, 1),
                            "uncertain": uncertain, "blocked_until_user_confirms": blocked})
            if not blocked:
                new_md = new_md_final
                base_total = estimate_markdown_lines(new_md, assets_base, lang, pages)["total_lines"] if apply else base_total

        backup = None
        written = []
        if apply and new_md != md_text:
            for tmp_png, dst in writes:
                if dst.name in new_md:
                    shutil.copy2(tmp_png, dst)
                    written.append(str(dst.relative_to(assets_base)))
            backup = draft_path.with_name(draft_path.stem + ".pre-split" + draft_path.suffix)
            shutil.copy2(draft_path, backup)
            draft_path.write_text(new_md + ("\n" if not new_md.endswith("\n") else ""), encoding="utf-8")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    return {"draft_path": str(draft_path), "applied": bool(apply and backup), "backup_draft": str(backup) if backup else None,
            "files_written": written, "readable_floor_pt": floor, "splits": results}


# ============================================================================
# Question gate: the agent must ask the user enough specific questions
# ============================================================================
# Ledger of what needed the user's decision (written by outline, redundancy, image-check, estimate,
# transcribe-check, redraw-check and split-image; values only grow, so fixing an issue never lowers the requirement), and the
# question log (questions.json, written with log-question). `build` refuses to run until the gate passes.

REQUIREMENTS_FILE = "question_requirements.json"
QUESTIONS_FILE = "questions.json"
QUESTION_FLOOR = 8
PARTS = {
    "A": "structure (order, repeats, notes to the AI)",
    "B": "rewriting & highlighting (first batch; later batches are reported, not asked)",
    "C": "flagged pictures",
    "D": "page budget (pages, abbreviations, cuts)",
    "E": "doubts (uncertain readings, unclear notes or terms)",
}
_VAGUE_QUESTION_RE = re.compile(
    r"(?i)^\s*(is (this|that|it|everything) (ok|okay|fine|good|correct|alright)|"
    r"(shall|should|can|may) i (proceed|continue|go ahead|start|build)|"
    r"(ok|okay|good|fine|proceed|continue|go ahead)|any (other )?(questions|changes|comments|feedback)|"
    r"does (this|that|it) look (ok|okay|good|fine|right)|((it|this|that) )?looks? (ok|okay|good|fine|right)|"
    r"sounds? good|(all|everything) good|do you (agree|approve)|"
    r"(are you|is everyone) (happy|ok|okay|satisfied)( with (this|that|it))?|"
    r"这样(可以|行)吗|可以吗|行吗|继续吗|没问题吧)\s*[?？]?\s*$")


def _load_json(path: Path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return default


def record_requirements(work_dir: Path, update: dict):
    """Merge new findings into the ledger. Lists are unioned, numbers keep their maximum."""
    path = Path(work_dir) / REQUIREMENTS_FILE
    led = _load_json(path, {})
    for k, v in update.items():
        if isinstance(v, list):
            cur = led.get(k, [])
            led[k] = cur + [x for x in v if x not in cur]
        elif isinstance(v, (int, float)):
            led[k] = max(led.get(k, 0), v)
        else:
            led[k] = v
    path.write_text(json.dumps(led, indent=2, ensure_ascii=False), encoding="utf-8")
    return led


def count_top_sections(md_text: str) -> int:
    """Sections = headings at the shallowest heading level used in the draft (# if any, else ## ...)."""
    levels = [len(m.group(1)) for m in re.finditer(r"(?m)^(#{1,6})\s+\S", md_text)]
    if not levels:
        return 1
    top = min(levels)
    return sum(1 for lv in levels if lv == top)


def _flagged_needing_question(led: dict) -> list:
    """Flagged pictures minus the pure-text ones typed out by transcribe-check (the user asked not to be asked)."""
    typed = set(led.get("pure_text_typed", []))
    out = [i for i in led.get("flagged_images", []) if i not in typed and i.split("#")[0] not in typed]
    seen = {i.split("#")[0] for i in out}
    return out + [i for i in led.get("redraws_to_confirm", []) if i.split("#")[0] not in seen]


def question_requirements(work_dir: Path, draft_path: Path = None) -> dict:
    """Minimum answered questions per part (A-E) and in total, from the ledger."""
    led = _load_json(Path(work_dir) / REQUIREMENTS_FILE, {})
    sections = led.get("sections", 0)
    if draft_path and Path(draft_path).exists():
        sections = max(sections, count_top_sections(Path(draft_path).read_text(encoding="utf-8")))
    images = led.get("images_in_draft", 0)
    over = led.get("overflow_lines", 0)
    req = {
        "A": max(2, len(led.get("structure_checks_with_findings", []))),
        # Highlighting is format: the user sets the taste on the first batch, then Jist continues on its own
        "B": 1,
        "C": len(_flagged_needing_question(led)),
        "D": 1 + max(1, math.ceil(led.get("abbreviation_candidates", 0) / 8.0)) + math.ceil(max(0, over) / 20.0)
             + (1 if led.get("under_85pct_budget") else 0),
        "E": len(led.get("doubts", [])),
    }
    missing_steps = []
    if "estimated" not in led:
        missing_steps.append("estimate has not been run (Phase 2), so part D cannot be known")
    if images and "image_check_done" not in led:
        missing_steps.append("the draft has pictures but image-check has not been run, so part C cannot be known")
    if "structure_checked" not in led:
        missing_steps.append("outline / redundancy have not been run (Phase 1.5), so part A cannot be known")
    return {"per_part": req, "total": max(QUESTION_FLOOR, sum(req.values())), "sections": sections,
            "flagged_images": _flagged_needing_question(led), "doubts": led.get("doubts", []),
            "missing_steps": missing_steps}


def _norm_q(text: str) -> str:
    return re.sub(r"\W+", " ", text.lower()).strip()


def log_question(work_dir: Path, part: str = None, question: str = None, about: str = None,
                 qid: str = None, answer: str = None) -> dict:
    """Add an asked question (part + question) or record the user's answer to one (qid + answer)."""
    path = Path(work_dir) / QUESTIONS_FILE
    log = _load_json(path, {"questions": []})
    now = time.strftime("%Y-%m-%dT%H:%M:%S")
    if qid:
        # "q3,q4,q5": one reply to a numbered proposal list ("all as recommended except 2") answers each item
        ids = [x.strip() for x in qid.split(",") if x.strip()]
        found = [next((x for x in log["questions"] if x["id"] == i), None) for i in ids]
        missing = [i for i, q in zip(ids, found) if q is None]
        if missing:
            return {"error": f"no question with id {', '.join(missing)}"}
        for q in found:
            q["answer"], q["answered_at"] = answer, now
        if len(found) > 1:
            path.write_text(json.dumps(log, indent=2, ensure_ascii=False), encoding="utf-8")
            return {"answered": ids}
    else:
        if part not in PARTS:
            return {"error": f"part must be one of {list(PARTS)}"}
        q = {"id": f"q{len(log['questions']) + 1}", "part": part, "question": question, "about": about,
             "asked_at": now, "answer": None}
        log["questions"].append(q)
    path.write_text(json.dumps(log, indent=2, ensure_ascii=False), encoding="utf-8")
    if not qid and not _LOCATION_HINT_RE.search(question or ""):
        return {"logged": q, "warning": "the question does not tell the user where to look; run `locate` and put its "
                                        "`say` sentence (file, page, heading, quoted words, picture region) in the question"}
    return {"logged": q}


def question_gate(work_dir: Path, draft_path: Path = None) -> dict:
    """Compare the answered questions with the minimum. passed=False blocks build."""
    work_dir = Path(work_dir)
    req = question_requirements(work_dir, draft_path)
    log = _load_json(work_dir / QUESTIONS_FILE, {"questions": []})
    counted = {p: 0 for p in PARTS}
    covered_images, covered_doubts, rejected, seen = set(), set(), [], {}
    for q in log.get("questions", []):
        text = (q.get("question") or "").strip()
        ans = (q.get("answer") or "").strip()
        reason = None
        if not ans:
            reason = "no answer from the user recorded"
        elif len(text) < 20 or not re.search(r"[?？]", text):
            reason = "not a specific question (needs a full question with a '?')"
        elif any(_VAGUE_QUESTION_RE.match(part) for part in
                 (text, re.split(r"[:：]", text)[-1], re.split(r"(?<=[.。!！])\s*", text.rstrip("?？ "))[-1] + "?")):
            reason = "rubber-stamp question ('Is this OK?' / 'Shall I proceed?') does not count"
        elif _norm_q(ans) == _norm_q(text):
            reason = "answer repeats the question"
        elif _norm_q(text) in seen:
            reason = (f"same wording as {seen[_norm_q(text)]}, which already counts; ask about something new, "
                      "or attach a follow-up answer to that question with --id")
        if reason:
            rejected.append({"id": q.get("id"), "question": text[:120], "reason": reason})
            continue
        seen[_norm_q(text)] = q.get("id")
        about = q.get("about") or ""
        weight = 1
        if q["part"] == "C":
            named = {Path(x.strip()).name for x in about.split(",") if x.strip()}
            hits = [img for img in req["flagged_images"] if Path(img).name in named]
            covered_images.update(hits)
            # one review-page question (--about "a.png,b.png,...") counts once for each flagged picture it showed
            weight = max(1, len(hits))
        counted[q["part"]] = counted.get(q["part"], 0) + weight
        if q["part"] == "E":
            for d in req["doubts"]:
                if about and (about in d or d.startswith(about)):
                    covered_doubts.add(d)
    waivers = _waivers(log)
    waived = {p for w in waivers for p in w["parts"]}
    shortfall = []
    for p, need in req["per_part"].items():
        if p not in waived and counted.get(p, 0) < need:
            shortfall.append(f"Part {p} ({PARTS[p]}): {counted.get(p, 0)} answered, needs {need}")
    total = sum(counted.values())
    # A waived part drops out of the total too, but never below the floor: a waiver can not skip the gate
    required_total = max(QUESTION_FLOOR, sum(n for p, n in req["per_part"].items() if p not in waived))
    if total < required_total:
        shortfall.append(f"Total: {total} answered, needs {required_total}"
                         + (f" (parts {', '.join(sorted(waived))} waived; the floor of {QUESTION_FLOOR} still applies)"
                            if waived else ""))
    uncovered_images = [i for i in req["flagged_images"] if i not in covered_images] if "C" not in waived else []
    if uncovered_images:
        shortfall.append("Flagged pictures with no answered question about them (log with --about <image>): "
                         + ", ".join(uncovered_images))
    uncovered_doubts = [d for d in req["doubts"] if d not in covered_doubts] if "E" not in waived else []
    if uncovered_doubts:
        shortfall.append("Doubts never asked about (log with --about '<doubt text>'): " + "; ".join(uncovered_doubts))
    shortfall += [m for m in req["missing_steps"] if not ("C" in waived and "image-check" in m)]
    passed = not shortfall
    used_waiver = any(counted.get(p, 0) < req["per_part"][p] for p in waived)
    return {"passed": passed, "status": ("passed_with_waiver" if used_waiver else "passed") if passed else "refused",
            "waived_parts": sorted(waived), "waivers": waivers, "required": req["per_part"],
            "required_total": required_total, "answered": counted, "answered_total": total,
            "shortfall": shortfall, "rejected_questions": rejected}


def _waivers(log: dict) -> list:
    """Waivers in questions.json, each {"parts", "user_quote", "at"}. An old whole-gate waiver (no parts) now
    covers Part C only: whole-gate waivers let agents skip every question, so they are no longer accepted."""
    out = [w for w in log.get("waivers", []) if w.get("parts")]
    old = log.get("waiver")
    if old:
        out.append({**old, "parts": ["C"], "note": "old whole-gate waiver, now counted for Part C only"})
    return out


def waive_questions(work_dir: Path, user_quote: str, parts: list) -> dict:
    """Record the user's own words asking not to be asked about some parts (e.g. C = pictures).
    Only for an explicit user request; only the named parts are waived and the total floor still applies."""
    parts = sorted({p.upper() for p in parts or []})
    bad = [p for p in parts if p not in PARTS]
    if not parts or bad:
        return {"error": f"name the waived part(s) with --waive-part, one of {list(PARTS)}"
                         + (f" (unknown: {bad})" if bad else "")}
    path = Path(work_dir) / QUESTIONS_FILE
    log = _load_json(path, {"questions": []})
    waiver = {"parts": parts, "user_quote": user_quote, "at": time.strftime("%Y-%m-%dT%H:%M:%S")}
    log.setdefault("waivers", []).append(waiver)
    path.write_text(json.dumps(log, indent=2, ensure_ascii=False), encoding="utf-8")
    return waiver


# ============================================================================
# TABLE-FIT (column widths that make each table take the fewest lines)
# ============================================================================

def table_fit(draft_path: Path, apply: bool = False, only: list = None, lang: str = "auto") -> dict:
    """For every Markdown table: lines with its current widths, the fewest-lines widths, the lines saved, and
    wording hints (a row's single tallest cell that is a few characters too long). apply=True writes the
    better widths as `<!-- table-cols: ... -->` above the tables that get shorter (only = table numbers).
    Changing widths never changes text, so it is safe to apply; the wording hints are for the user to decide."""
    draft_path = Path(draft_path)
    lines = draft_path.read_text(encoding="utf-8").splitlines()
    resolved_lang = detect_language("\n".join(lines), lang)
    preset = PRESETS[resolved_lang]
    tables, i, heading, n = [], 0, "", 0
    while i < len(lines):
        s = lines[i].strip()
        if s.startswith("#"):
            heading = strip_md_formatting(s.lstrip("#").strip())
        if s.startswith("|"):
            start = i
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = split_table_row(lines[i])
                if not all(re.fullmatch(r"-+", c.replace(":", "")) for c in cells if c):
                    rows.append(cells)
                i += 1
            n += 1
            m = re.match(r"<!--\s*table-cols:\s*([0-9,]+)\s*-->", lines[start - 1].strip()) if start else None
            explicit = [int(x) for x in m.group(1).split(",") if x.strip().isdigit()] if m else None
            now_w = compute_table_col_widths(rows, explicit, preset, resolved_lang)
            best_w = optimize_table_col_widths(rows, preset, resolved_lang)
            now_l, best_l = table_lines(rows, now_w, preset, resolved_lang), table_lines(rows, best_w, preset, resolved_lang)
            if best_l >= now_l:
                best_w, best_l = now_w, now_l
            float_hint = None
            if len(rows) >= 2 and not (start and parse_table_float(lines[start - 1])):
                for w in range(int(TABLE_TOTAL_W_DXA * 0.30) // 40 * 40, int(TABLE_TOTAL_W_DXA * TABLE_FLOAT_MAX_SHARE) + 1, 40):
                    if table_lines(rows, optimize_table_col_widths(rows, preset, resolved_lang, total=w),
                                   preset, resolved_lang) <= best_l + 0.01:
                        float_hint = {"width_dxa": w, "share_of_column": round(w / TABLE_TOTAL_W_DXA, 2),
                                      "comment": f"<!-- table-float: right {w} -->",
                                      "why": "the table keeps its line count at this width, so the next text "
                                             "of the same section can wrap beside it (put the table before that text)"}
                        break
            tables.append({"table": n, "line": start + 1, "section": heading, "rows": len(rows),
                           "float_hint": float_hint,
                           "first_row": " | ".join(strip_md_formatting(c) for c in rows[0])[:80] if rows else "",
                           "widths_now": now_w, "lines_now": round(now_l, 1), "widths_best": best_w,
                           "lines_best": round(best_l, 1), "lines_saved": round(now_l - best_l, 1),
                           "fixed_by_comment": bool(explicit),
                           "wording_hints": table_wording_hints(rows, best_w, preset, resolved_lang),
                           "_comment_line": start - 1 if m else None, "_start": start})
            continue
        i += 1

    applied = []
    if apply:
        backup = draft_path.with_name(draft_path.stem + ".pre-table-fit" + draft_path.suffix)
        shutil.copy2(draft_path, backup)
        # From the bottom up, so earlier line numbers stay valid while comments are inserted
        for t in sorted(tables, key=lambda x: -x["_start"]):
            if (only and t["table"] not in only) or t["lines_saved"] <= 0:
                continue
            comment = f"<!-- table-cols: {','.join(str(w) for w in t['widths_best'])} -->"
            if t["_comment_line"] is not None:
                lines[t["_comment_line"]] = comment
            elif t["fixed_by_comment"] is False:
                lines.insert(t["_start"], comment)
            applied.append(t["table"])
        draft_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    for t in tables:
        t.pop("_comment_line", None)
        t.pop("_start", None)
    hints = sum(len(t["wording_hints"]) for t in tables)
    return {"language": resolved_lang, "tables": tables,
            "lines_saved_by_widths": round(sum(t["lines_saved"] for t in tables), 1),
            "lines_saved_by_wording_hints": hints, "applied_to_tables": sorted(applied) if apply else None,
            "backup": str(backup) if apply else None}


# ============================================================================
# LOCATE (point the user to the spot a question is about, in their own files)
# ============================================================================

SOURCE_MAP_FILE = "source_map.json"
LOCATE_DIR = "_locate"
_LOCATION_HINT_RE = re.compile(r"[\"“”'‘’`「」『』]|\bp(age|\.)\s*~?\d|第\s*\d+\s*页|\.(png|jpe?g|docx|md|txt)\b|\bunder\b|\bline\s*\d"
                               r"|(left|right|top|bottom|middle|centre|center)\b|[左右上下]", re.IGNORECASE)


def write_source_map(work_dir: Path, source_map: dict):
    (Path(work_dir) / SOURCE_MAP_FILE).write_text(json.dumps(source_map, indent=1, ensure_ascii=False), encoding="utf-8")


def _search_phrase(text: str, words: int = 6) -> str:
    """The first words of a paragraph, as typed, for Cmd+F / Ctrl+F in the user's file."""
    text = re.sub(r"\s+", " ", text).strip()
    phrase = " ".join(text.split(" ")[:words])
    if len(phrase) > 40:  # Chinese or mixed text has few spaces; a long phrase rarely matches exactly
        cut = phrase[:40]
        phrase = cut.rsplit(" ", 1)[0] if " " in cut[20:] else cut
    return phrase


def _region_words(box: tuple, w: int, h: int) -> str:
    """'top-right (about 70% across, 15% down)' for a pixel box [left, top, right, bottom]."""
    cx, cy = (box[0] + box[2]) / 2.0 / max(1, w), (box[1] + box[3]) / 2.0 / max(1, h)
    horiz = "left" if cx < 1 / 3 else ("right" if cx > 2 / 3 else "centre")
    vert = "top" if cy < 1 / 3 else ("bottom" if cy > 2 / 3 else "middle")
    name = "centre" if (horiz, vert) == ("centre", "middle") else (
        vert if horiz == "centre" else horiz if vert == "middle" else f"{vert}-{horiz}")
    return f"{name} (about {round(cx * 100)}% across, {round(cy * 100)}% down)"


def _rgb_rows(img: dict) -> list:
    """Any decoded PNG -> list of RGB rows (alpha composited on white, palette resolved)."""
    ct, pb = img["color_type"], img["pixel_bytes"]
    plte = next((body for tag, body in img.get("extra", []) if tag == b"PLTE"), b"")
    out = []
    for r in img["rows"]:
        row = bytearray()
        for x in range(img["width"]):
            px = r[x * pb:(x + 1) * pb]
            if ct == 0:
                rgb, a = (px[0],) * 3, 255
            elif ct == 4:
                rgb, a = (px[0],) * 3, px[1]
            elif ct == 3:
                i = px[0] * 3
                rgb, a = (tuple(plte[i:i + 3]) if i + 3 <= len(plte) else (0, 0, 0)), 255
            else:
                rgb, a = tuple(px[:3]), (px[3] if ct == 6 else 255)
            row += bytes(int(c * a / 255 + 255 * (255 - a) / 255) for c in rgb)
        out.append(bytes(row))
    return out


def _mark_picture(src: Path, box: tuple, out_dir: Path, stem: str) -> dict:
    """Write two PNGs for the user: the whole picture with the box drawn in red, and a zoom of the box."""
    import image_text
    import image_trim
    img, tmp_dir = image_text.load_image(src)
    try:
        w, h = img["width"], img["height"]
        l, t, r, b = max(0, box[0]), max(0, box[1]), min(w, box[2]), min(h, box[3])
        rows = [bytearray(x) for x in _rgb_rows(img)]
        thick = max(2, round(min(w, h) / 200))
        for y in range(max(0, t - thick), min(h, b + thick)):
            for x in range(max(0, l - thick), min(w, r + thick)):
                if not (l <= x < r and t <= y < b):
                    rows[y][x * 3:x * 3 + 3] = b"\xe0\x10\x10"
        marked = {"width": w, "height": h, "depth": 8, "color_type": 2, "pixel_bytes": 3,
                  "rows": [bytes(x) for x in rows], "extra": []}
        out_dir.mkdir(parents=True, exist_ok=True)
        overview, zoom = out_dir / f"{stem}_where.png", out_dir / f"{stem}_zoom.png"
        image_trim.write_png(overview, marked, (0, 0, w, h))
        margin = max(20, (r - l) // 2, (b - t) // 2)
        image_trim.write_png(zoom, marked, (max(0, l - margin), max(0, t - margin), min(w, r + margin), min(h, b + margin)))
    finally:
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)
    return {"region": _region_words((l, t, r, b), w, h), "box": [l, t, r, b], "picture_px": [w, h],
            "marked_picture": str(overview), "zoom": str(zoom)}


def _draft_heading_above(lines: list, idx: int) -> str:
    for k in range(min(idx, len(lines) - 1), -1, -1):
        s = lines[k].strip()
        if s.startswith("#"):
            return strip_md_formatting(s.lstrip("#").strip())
    return ""


def _best_source_entry(entries: list, target: str):
    """The source paragraph holding `target`: exact text first, then the largest word overlap (>= 40%)."""
    norm = lambda s: re.sub(r"\s+", " ", strip_md_formatting(s)).strip().lower()
    t = norm(target)
    if not t:
        return None
    probe = t[:60]
    for e in entries:
        if probe and probe in norm(e.get("text", "")):
            return e
    t_tokens = set(re.findall(r"\w+", t))
    best, best_score = None, 0.0
    for e in entries:
        e_tokens = set(re.findall(r"\w+", norm(e.get("text", ""))))
        if not e_tokens or not t_tokens:
            continue
        score = len(t_tokens & e_tokens) / float(len(t_tokens))
        if score > best_score:
            best, best_score = e, score
    return best if best_score >= 0.4 else None


def locate(draft_path: Path, line: int = None, text: str = None, image: str = None, box: tuple = None) -> dict:
    """Say where a draft line, phrase or picture (or a box inside a picture) is in the user's own files.
    Returns the draft position, the source position (file, page, heading, search phrase), the original picture
    name, marked/zoomed copies of the picture when a box is given, and `say`: one sentence to put in the question."""
    draft_path = Path(draft_path)
    work_dir = draft_path.parent
    lines = draft_path.read_text(encoding="utf-8").splitlines() if draft_path.exists() else []
    smap = _load_json(work_dir / SOURCE_MAP_FILE, {})
    src_name = Path(smap["source"]).name if smap.get("source") else None
    res = {"draft": {}, "source": None, "picture": None}
    says = []

    idx = None
    if line:
        idx = line - 1
    elif text:
        idx = _find_matching_line(lines, text)
        idx = None if idx < 0 else idx
    elif image:
        idx = next((k for k, l in enumerate(lines) if image in l), None)
    if idx is not None and 0 <= idx < len(lines):
        res["draft"] = {"line": idx + 1, "section": _draft_heading_above(lines, idx),
                        "text": strip_md_formatting(lines[idx])[:160]}

    target_text = text or (lines[idx] if idx is not None and 0 <= idx < len(lines) else "")
    if target_text and not image:
        if smap.get("kind") == "docx":
            e = _best_source_entry(smap.get("entries", []), target_text)
            if e:
                res["source"] = {"file": src_name, "path": smap["source"], "page": e.get("page"),
                                 "pages_known": smap.get("pages_known"), "heading": e.get("heading"),
                                 "paragraph": e.get("paragraph"), "table": e.get("table"), "row": e.get("row"),
                                 "search_for": e.get("search_for") or _search_phrase(e.get("text", ""))}
                where = [f"page {'~' if not smap.get('pages_known') else ''}{e['page']}"] if e.get("page") else \
                    [f"about {round(100 * e.get('paragraph', 0) / max(1, smap.get('paragraphs', 1)))}% of the way down"]
                if e.get("heading"):
                    where.append(f"under \"{e['heading']}\"")
                if e.get("table"):
                    where.append(f"table {e['table']}, row {e['row']}")
                says.append(f"In {src_name}, {', '.join(where)}: the text "
                            f"starting \"{res['source']['search_for']}\" (Cmd+F / Ctrl+F that phrase).")
        elif smap.get("kind") == "text" and Path(smap.get("source", "")).exists():
            src_lines = Path(smap["source"]).read_text(encoding="utf-8").splitlines()
            k = _find_matching_line(src_lines, strip_md_formatting(target_text)[:60])
            if k >= 0:
                res["source"] = {"file": src_name, "path": smap["source"], "line": k + 1,
                                 "heading": _draft_heading_above(src_lines, k),
                                 "search_for": _search_phrase(strip_md_formatting(src_lines[k]))}
                heading = f", under \"{res['source']['heading']}\"" if res["source"]["heading"] else ""
                says.append(f"In {src_name}, line {k + 1}{heading}: \"{res['source']['search_for']}\".")
        if not res["source"] and res["draft"]:
            sec = f" under \"{res['draft']['section']}\"" if res["draft"]["section"] else ""
            says.append(f"In the draft{sec}: \"{_search_phrase(res['draft']['text'])}\".")

    if image:
        images = smap.get("images") or {}
        # A piece cut by split-image (assets/<name>__partN.png) is located by the picture it came from
        info = images.get(image) or images.get(re.sub(r"__part\d+(\.\w+)$", r"\1", image), {})
        pic = {"asset": image, "asset_path": str(work_dir / image)}
        if smap.get("kind") == "docx" and info:
            pic.update({"source_file": src_name, "picture_no": info["picture_no"], "page": info.get("page"),
                        "heading": info.get("heading"), "text_near": info.get("text_near")})
            where = [f"Picture {info['picture_no']} of {src_name}"]
            if info.get("page"):
                where.append(f"page {'~' if not smap.get('pages_known') else ''}{info['page']}")
            else:
                where.append(f"about {round(100 * info.get('paragraph', 0) / max(1, smap.get('paragraphs', 1)))}% "
                             f"of the way down")
            if info.get("heading"):
                where.append(f"under \"{info['heading']}\"")
            near = f", next to the text \"{_search_phrase(info['text_near'])}\"" if info.get("text_near") else ""
            says.append(f"{', '.join(where)}{near}.")
        elif info.get("original"):
            pic.update({"original": info["original"], "original_path": info["original_path"]})
            sec = f" (in the sheet under \"{res['draft']['section']}\")" if res["draft"].get("section") else ""
            says.append(f"Your file \"{info['original']}\"{sec}.")
        else:
            sec = f" under \"{res['draft']['section']}\"" if res["draft"].get("section") else ""
            says.append(f"Picture {image}{sec}.")
        if box:
            stem = re.sub(r"\W+", "_", Path(image).stem) + "_" + "_".join(str(v) for v in box)
            try:
                pic.update(_mark_picture(work_dir / image, tuple(box), work_dir / LOCATE_DIR, stem))
                says.append(f"The part I mean is the {pic['region']}, boxed in red in {pic['marked_picture']} "
                            f"(close-up: {pic['zoom']}).")
            except Exception as exc:  # unreadable format: still give the words
                pic["mark_error"] = str(exc)
                w, h = get_image_dimensions(work_dir / image)
                pic["region"] = _region_words(tuple(box), w, h)
                says.append(f"The part I mean is the {pic['region']}.")
        res["picture"] = pic

    res["say"] = " ".join(says) if says else "No location found; quote the exact words or name the picture file."
    return res


# ============================================================================
# CLI Entrypoint
# ============================================================================

DEFAULT_TEMPLATE = Path(__file__).resolve().parent.parent / "assets" / "template.json"


def main():
    parser = argparse.ArgumentParser(description="Jist — Exam Cheat Sheet Universal Builder Engine")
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
    p_con.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_con.add_argument("--pages", type=int, default=1)

    # 6. build
    p_bld = sub.add_parser("build", help="Compile draft.md + assets/ into 4-column A4 Landscape .docx")
    p_bld.add_argument("draft", type=Path, help="Input draft.md")
    p_bld.add_argument("-o", "--out-docx", type=Path, required=True, help="Output .docx file path")
    p_bld.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="Reference .docx (or the bundled template.json) for base styles")
    p_bld.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_bld.add_argument("--pages", type=int, default=1)
    p_bld.add_argument("--style", type=Path, default=None,
                       help="Colour-scheme overrides (default: style.json next to draft.md, if present)")
    p_bld.add_argument("--waive-questions", default=None, metavar="USER_QUOTE",
                       help="ONLY when the user explicitly said not to be asked about something: their exact words. "
                            "Needs --waive-part; recorded in questions.json")
    p_bld.add_argument("--waive-part", action="append", default=[], metavar="PART",
                       help="Part the user's words waive (A-E, repeatable), e.g. C for 'don't ask about pictures'. "
                            "The other parts and the total floor of 8 answered questions still apply")
    p_bld.add_argument("--mono", action="store_true",
                       help="Black-and-white print: every text colour black (bold/italic/underline kept)")

    # 7. verify
    p_ver = sub.add_parser("verify", help="Verify generated .docx structure, page fit, images, and tables")
    p_ver.add_argument("docx", type=Path, help="Path to generated .docx")
    p_ver.add_argument("--pages", type=int, default=1)
    p_ver.add_argument("--expected-images", type=int, default=None)
    p_ver.add_argument("--expected-tables", type=int, default=None)
    p_ver.add_argument("--render", action="store_true",
                       help="Also lay the file out in Microsoft Word (macOS) to measure real page fit; opens Word in the background")
    p_ver.add_argument("--style", type=Path, default=None, help="style.json the sheet was made with")
    p_ver.add_argument("--mono", action="store_true", help="The sheet was built with --mono")

    # 7b. restyle-docx
    p_rs = sub.add_parser("restyle-docx", help="Highlight-only edit of a finished .docx (text and layout untouched)")
    p_rs.add_argument("docx", type=Path, help="Input .docx (never overwritten)")
    p_rs.add_argument("--spec-json", type=Path, required=True, help="clear / headings / mark rules")
    p_rs.add_argument("-o", "--out-docx", type=Path, required=True)
    p_rs.add_argument("--style", type=Path, default=None, help="style.json with role colours")
    p_rs.add_argument("--dry-run", action="store_true", help="Report only, write nothing")

    # 8. render (Word ground-truth page measurement only)
    p_pdf = sub.add_parser("export-pdf", help="Export a .docx to PDF through Microsoft Word (macOS), for checking the real layout")
    p_pdf.add_argument("docx", type=Path)
    p_pdf.add_argument("-o", "--out-pdf", type=Path, default=None, help="Output PDF (default: next to the .docx)")

    p_ren = sub.add_parser("render", help="Measure real page count and fill of a .docx in Microsoft Word (macOS)")
    p_ren.add_argument("docx", type=Path, help="Path to .docx")
    p_ren.add_argument("--pages", type=int, default=1)

    # 9. structure review
    p_out = sub.add_parser("outline", help="Section map, order diagnostics and AI notes of draft.md")
    p_out.add_argument("draft", type=Path)
    p_out.add_argument("--paragraphs", action="store_true", help="Also list paragraph/table ids (for reorder)")
    p_out.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")

    p_gap = sub.add_parser("gap-check", help="Blank space beside pictures and the text moves the build makes to fill it")
    p_gap.add_argument("draft", type=Path)
    p_gap.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_gap.add_argument("--apply", action="store_true")
    p_cf = sub.add_parser("column-fit", help="Build, lay out in Word (macOS) and move text ahead of pictures that "
                                             "jumped to the next column, leaving blank space at the bottom")
    p_cf.add_argument("draft", type=Path)
    p_cf.add_argument("-o", "--out-docx", type=Path, required=True)
    p_cf.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    p_cf.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_cf.add_argument("--pages", type=int, default=1)
    p_cf.add_argument("--rounds", type=int, default=5)
    p_reo = sub.add_parser("reorder", help="Rearrange sections/paragraphs of draft.md by id (content unchanged)")
    p_reo.add_argument("draft", type=Path)
    p_reo.add_argument("--order-json", type=Path, required=True, help='JSON list, e.g. ["S2", {"id": "S1", "children": ["S1.2", "S1.1"]}]')
    p_reo.add_argument("--dry-run", action="store_true")

    p_red = sub.add_parser("redundancy", help="Find repeated content in draft.md for the user to decide on")
    p_red.add_argument("draft", type=Path)
    p_red.add_argument("--min-similarity", type=float, default=0.55)
    p_red.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")

    p_ms = sub.add_parser("math-scan", help="Find LaTeX outside $...$ (e.g. pasted from an AI chat) and unknown commands")
    p_ms.add_argument("draft", type=Path)
    p_ms.add_argument("--apply", action="store_true", help="Wrap the found LaTeX in $...$ (backup kept)")

    p_tc = sub.add_parser("transcribe-check", help="Compare formula/table pictures with their typed version in sheet lines")
    p_tc.add_argument("draft", type=Path)
    p_tc.add_argument("--swaps-json", type=Path, required=True, help='[{"image": "assets/f.png", "text": "$...$"}]')
    p_tc.add_argument("--apply", action="store_true", help="Write the swaps that save space (backup kept)")
    p_tc.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_tc.add_argument("--pages", type=int, default=1)
    p_tc.add_argument("--floor-pt", type=float, default=None)

    p_rd = sub.add_parser("redraw-check", help="Compare hand-drawn pictures with their clean redraws (size, lines, review page)")
    p_rd.add_argument("draft", type=Path)
    p_rd.add_argument("--redraws-json", type=Path, required=True,
                      help='[{"image": "assets/sketch.png", "redraw": "assets/k_x.png", "drawn_font_pt": 6, '
                           '"labels": [...], "uncertain": [...], "confirmed": false}]')
    p_rd.add_argument("--apply", action="store_true", help="Swap in the confirmed, readable redraws (backup kept)")
    p_rd.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_rd.add_argument("--pages", type=int, default=1)
    p_rd.add_argument("--floor-pt", type=float, default=None)

    p_tf = sub.add_parser("table-fit", help="Column widths that make each table take the fewest lines (+ wording hints)")
    p_tf.add_argument("draft", type=Path)
    p_tf.add_argument("--apply", action="store_true", help="Write the better widths as table-cols comments (backup kept)")
    p_tf.add_argument("--only", type=int, nargs="+", default=None, help="Table numbers to apply to")
    p_tf.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")

    p_tr = sub.add_parser("trim-images", help="Crop blank margins off screenshots in draft.md (report first, --apply to write)")
    p_tr.add_argument("draft", type=Path)
    p_tr.add_argument("--only", nargs="*", default=None, help="Only images whose path contains one of these strings")
    p_tr.add_argument("--tolerance", type=int, default=10, help="Max per-channel difference from the background colour")
    p_tr.add_argument("--pad", type=int, default=None, help="Pixels of margin to keep (default 2%% of the shorter side)")
    p_tr.add_argument("--min-saving", type=float, default=0.05, help="Skip images with less blank area than this fraction")
    p_tr.add_argument("--apply", action="store_true", help="Write cropped images and rescale tags (originals kept)")
    p_tr.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_tr.add_argument("--pages", type=int, default=1)

    p_ic = sub.add_parser("image-check", help="Measure the text in every picture, flag pictures that need a decision, resize")
    p_ic.add_argument("draft", type=Path)
    p_ic.add_argument("--plan-json", type=Path, default=None,
                      help='{"assets/x.png": {"text_px": 14, "no_text_to_read": true, "flag": "why", "floor_pt": 4, '
                           '"drawn_font_pt": 6}} (drawn_font_pt: smallest label size of a figure you drew yourself)')
    p_ic.add_argument("--floor-pt", type=float, default=None, help="Smallest readable printed font size (default 4.5 EN / 5 CN)")
    p_ic.add_argument("--apply", action="store_true", help="Resize the pictures named in --only to their readable width")
    p_ic.add_argument("--only", nargs="*", default=None, help="Pictures the user approved for resizing")
    p_ic.add_argument("--review-page", action="store_true",
                      help="Also write _review/pictures.html: every picture numbered, printed size + enlarged, for one review")
    p_ic.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_ic.add_argument("--pages", type=int, default=1)

    p_sp = sub.add_parser("split-image", help="Cut a picture into drawing pieces (pictures) and text pieces (typed)")
    p_sp.add_argument("draft", type=Path)
    p_sp.add_argument("--spec-json", type=Path, required=True)
    p_sp.add_argument("--floor-pt", type=float, default=None)
    p_sp.add_argument("--apply", action="store_true", help="Write the pieces and the new draft (backup kept)")
    p_sp.add_argument("--lang", choices=["auto", "en", "zh"], default="auto")
    p_sp.add_argument("--pages", type=int, default=1)

    p_lq = sub.add_parser("log-question", help="Log a question asked to the user, or the user's answer to it")
    p_lq.add_argument("work_dir", type=Path)
    p_lq.add_argument("--part", choices=list(PARTS), help="A structure, B rewriting, C pictures, D budget, E doubts")
    p_lq.add_argument("--question", default=None)
    p_lq.add_argument("--about", default=None, help="Picture path (part C) or doubt text (part E) the question is about")
    p_lq.add_argument("--id", dest="qid", default=None, help="Question id to attach the answer to; several ids (q3,q4,q5) when one reply answered a numbered list")
    p_lq.add_argument("--answer", default=None, help="The user's reply, in their own words")

    p_qg = sub.add_parser("question-gate", help="Check that enough specific questions were asked and answered")
    p_qg.add_argument("draft", type=Path)

    p_loc = sub.add_parser("locate", help="Say where a draft line, phrase or picture region is in the user's own files")
    p_loc.add_argument("draft", type=Path)
    p_loc.add_argument("--line", type=int, default=None, help="Draft line number (from outline / redundancy / estimate)")
    p_loc.add_argument("--text", default=None, help="Words from the passage the question is about")
    p_loc.add_argument("--image", default=None, help="Picture path as in the draft, e.g. assets/image7.png")
    p_loc.add_argument("--box", default=None, help="Region inside the picture in pixels: left,top,right,bottom")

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
        load_style_profile(args.draft.parent / "style.json")
        res = run_two_stage_estimate(args.draft, args.lang, args.pages)
        raw = res["raw_estimate"]
        md_now = args.draft.read_text(encoding="utf-8")
        record_requirements(args.draft.parent, {
            "estimated": True,
            "abbreviation_candidates": len(res["tier2_abbreviation_candidates"]),
            "overflow_lines": max(0, raw["delta_lines"]),
            "sections": count_top_sections(md_now),
            "images_in_draft": len(re.findall(r"!\[[^\]]*\]\(", md_now)),
            **({"under_85pct_budget": True} if raw["estimated_pages"] < 0.85 * args.pages else {}),
        })
        res["question_minimum"] = question_requirements(args.draft.parent, args.draft)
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
        backup_p = None
        if out_p.resolve() == args.draft.resolve():
            # Keep the pre-condense draft so any unwanted rewrite can be reverted
            backup_p = args.draft.with_name(args.draft.stem + ".pre-condense" + args.draft.suffix)
            shutil.copy2(args.draft, backup_p)
        if args.abbr_json and not args.abbr_json.exists():
            sys.exit(f"--abbr-json not found: {args.abbr_json}")
        out_p.write_text(md, encoding="utf-8")
        est = estimate_markdown_lines(md, out_p.parent, args.lang, args.pages)
        print(json.dumps({
            "output_draft": str(out_p),
            "backup_draft": str(backup_p) if backup_p else None,
            "pass1_phrases_tightened": p1_cnt,
            "tier2_abbreviations_applied": t2_cnt,
            "post_condense_estimate": est,
        }, indent=2))
    elif args.cmd == "build":
        if args.waive_questions or args.waive_part:
            w = waive_questions(args.draft.parent, args.waive_questions, args.waive_part)
            if "error" in w or not args.waive_questions:
                print(json.dumps({"build_refused": True, "why": w.get("error") or
                                  "--waive-part needs --waive-questions with the user's own words"}, indent=2))
                sys.exit(2)
        gate = question_gate(args.draft.parent, args.draft)
        if not gate["passed"]:
            print(json.dumps({"build_refused": True,
                              "why": "Not enough specific questions were asked and answered. Ask the user the missing "
                                     "questions (log them with log-question), then build again.",
                              "question_gate": gate}, indent=2, ensure_ascii=False))
            sys.exit(2)
        load_style_profile(args.style or (args.draft.parent / "style.json"), mono=args.mono)
        res = compile_draft_to_docx(args.draft, args.out_docx, args.template, args.lang, args.pages)
        res["question_gate"] = {k: gate[k] for k in ("status", "answered_total", "required_total", "waived_parts")}
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "restyle-docx":
        load_style_profile(args.style)
        res = restyle_docx(args.docx, args.out_docx, json.loads(args.spec_json.read_text(encoding="utf-8")), args.dry_run)
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "verify":
        load_style_profile(args.style, mono=args.mono)
        res = verify_docx(args.docx, args.pages, args.expected_images, args.expected_tables, render=args.render)
        print(json.dumps(res, indent=2))
        if not res["all_passed"]:
            sys.exit(1)
    elif args.cmd == "outline":
        res = outline_draft(args.draft, args.lang, args.paragraphs)
        od = res["order_diagnostics"]
        found = (["order"] if (od["sequence_issues"] or od["overview_sections_late"] or od["forward_reference_count"]) else []) \
            + (["notes_to_ai"] if res["ai_notes"] else [])
        record_requirements(args.draft.parent, {"structure_checked": True, "structure_checks_with_findings": found})
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "column-fit":
        gate = question_gate(args.draft.parent, args.draft)
        if not gate["passed"]:
            print(json.dumps({"build_refused": True, "question_gate": gate}, indent=2, ensure_ascii=False))
            sys.exit(2)
        load_style_profile(args.draft.parent / "style.json")
        print(json.dumps(column_fit(args.draft, args.out_docx, args.template, args.lang, args.pages, args.rounds),
                         indent=2, ensure_ascii=False, default=str))
    elif args.cmd == "gap-check":
        print(json.dumps(gap_check(args.draft, args.lang, args.apply), indent=2, ensure_ascii=False))
    elif args.cmd == "reorder":
        res = reorder_draft(args.draft, json.loads(args.order_json.read_text(encoding="utf-8")), args.dry_run)
        print(json.dumps(res, indent=2, ensure_ascii=False))
        if res.get("errors"):
            sys.exit(1)
    elif args.cmd == "redundancy":
        res = find_redundancy(args.draft, args.lang, args.min_similarity)
        record_requirements(args.draft.parent, {"structure_checked": True,
                                                "structure_checks_with_findings": ["repeats"] if res["total_findings"] else []})
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "math-scan":
        print(json.dumps(math_scan(args.draft, args.apply), indent=2, ensure_ascii=False))
    elif args.cmd == "transcribe-check":
        swaps = json.loads(args.swaps_json.read_text(encoding="utf-8"))
        res = transcribe_check(args.draft, swaps, args.lang, args.pages, args.apply, args.floor_pt)
        typed = [r["image"].split("#")[0] for r in res["swaps"] if res["applied"] and r.get("pure_text")
                 and r.get("decision") == "use_text" and not r.get("needs_user_check") and not r.get("unknown_latex_commands")]
        record_requirements(args.draft.parent, {"doubts": [f"{r['image']}: {u}" for r in res["swaps"] for u in r.get("uncertain", [])],
                                                "pure_text_typed": typed})
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "redraw-check":
        redraws = json.loads(args.redraws_json.read_text(encoding="utf-8"))
        res = redraw_check(args.draft, redraws, args.lang, args.pages, args.apply, args.floor_pt)
        ok = [r for r in res["redraws"] if not r.get("error")]
        record_requirements(args.draft.parent, {"redraws_to_confirm": [r["image"] for r in ok],
                                                "doubts": [f"{r['image']}: {u}" for r in ok for u in r.get("uncertain", [])]})
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "table-fit":
        print(json.dumps(table_fit(args.draft, args.apply, args.only, args.lang), indent=2, ensure_ascii=False))
    elif args.cmd == "trim-images":
        print(json.dumps(trim_images(args.draft, args.only, args.tolerance, args.pad, args.min_saving, args.apply,
                                     args.lang, args.pages), indent=2, ensure_ascii=False))
    elif args.cmd == "image-check":
        plan = json.loads(args.plan_json.read_text(encoding="utf-8")) if args.plan_json else None
        res = image_check(args.draft, plan, args.floor_pt, args.lang, args.pages, args.apply, args.only)
        if args.review_page:
            res["review"] = picture_review_page(args.draft, res)
        record_requirements(args.draft.parent, {"image_check_done": True, "flagged_images": res["flagged_images"],
                                                "images_in_draft": res["images_checked"]})
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "split-image":
        specs = json.loads(args.spec_json.read_text(encoding="utf-8"))
        res = split_image(args.draft, specs if isinstance(specs, list) else [specs], args.lang, args.pages,
                          args.floor_pt, args.apply)
        record_requirements(args.draft.parent, {"doubts": [f"{r['image']}: {u}" for r in res["splits"] for u in r.get("uncertain", [])]})
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "log-question":
        if args.qid:
            res = log_question(args.work_dir, qid=args.qid, answer=args.answer)
        else:
            res = log_question(args.work_dir, args.part, args.question, args.about)
        print(json.dumps(res, indent=2, ensure_ascii=False))
        if "error" in res:
            sys.exit(1)
    elif args.cmd == "question-gate":
        res = question_gate(args.draft.parent, args.draft)
        print(json.dumps(res, indent=2, ensure_ascii=False))
        if not res["passed"]:
            sys.exit(2)
    elif args.cmd == "locate":
        box = [int(v) for v in args.box.split(",")] if args.box else None
        res = locate(args.draft, line=args.line, text=args.text, image=args.image, box=box)
        print(json.dumps(res, indent=2, ensure_ascii=False))
    elif args.cmd == "export-pdf":
        res = export_pdf(args.docx, args.out_pdf or args.docx.with_suffix(".pdf"))
        print(json.dumps(res, indent=2))
        if not res["exported"]:
            sys.exit(1)
    elif args.cmd == "render":
        res = render_page_fit(args.docx, args.pages)
        print(json.dumps(res, indent=2))
        if res.get("renderer") and not res["fits"]:
            sys.exit(1)


if __name__ == "__main__":
    main()
