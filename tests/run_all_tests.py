#!/usr/bin/env python3
"""
run_all_tests.py — Comprehensive Verification Suite for All Input Situations & 4-Model Blind Test Fixes

Tests the `exam-cheatsheet` skill engine (`scripts/build.py`) against:
- Situation 1: Rough 1-column 12pt Word (.docx) with expanded abbreviations, verbose phrasing,
               and embedded images scaled to the wider 1-column text width (floating + multi-image groups) -> Reconstruct .docx
- Situation 2: Expanded text.md (0 image links) + 17 shuffled external PNGs in loose_images/
               -> Verify zero leaked context when --image-map is omitted (17/17 in unplaced_images_manifest),
                  then place all 17 images via explicit --image-map, condense, and reconstruct .docx
- Situation 3: Incomplete/bloated draft + conversational patch (remove low-yield filler,
               insert Course Cases text + 2 chat images, approve Level-2 abbreviations)
               -> Reconstruct .docx
- Situation 4: Style & Bullet Normalization (MGT4270 Sample vs Codex DBA5110 Output)
- Situation 5: 4-Model Blind Test Feedback & Anti-Gap/Anti-Pinch Layout Verification
               (Definition-safe Tier-2 abbreviations, cleaned DEFAULT_TIER2_ABBRS,
                --image-map "insert_after" new-line insertion, and rebuilding Opus & AGY drafts)
- Situation 6: Generic non-sample inputs (overfitting guard); fully self-contained, runs anywhere.
- Situation 7: $LaTeX$ -> Word equations, pasted LaTeX, typed #/## AI notes, order diagnostics + reorder,
               redundancy, picture-vs-typed checks and screenshot margin trimming; fully self-contained.
- Situation 8: highlight-only restyle of a finished sheet (restyle-docx), over-highlighting warnings and
               style.json colour overrides; fully self-contained.
- Situation 9: text measured inside pictures, the five picture flags, resize to the readable width, split
               into drawing + typed title/caption, typed-vs-readable-picture check; fully self-contained.
- Situation 10: question gate (minimum per part, vague/unanswered questions rejected, build refusal); self-contained.
- Situation 11: questions point to the spot in the user's files (source page/heading/search phrase, picture region
               boxed in red); self-contained.
- Situation 12: table column widths with the fewest lines (table-fit), rough-doc widths rescaled, wording hints;
               self-contained.
- Situation 13: blank space around pictures filled by moving text (headings never squeezed in, narrow strips left
               empty, a picture before a table floats beside the text above it), gap-check --apply, pure-text
               pictures typed without a question; self-contained.
- Situation 14: column-fit moves text ahead of a picture that jumped to the next column, measured in Word
               (opt-in: CHEATSHEET_TEST_RENDER=1).

Situations 1-5 need private course material that is NOT in the repository (the MGT4270 reference sheet,
the DBA5110 sheet and the tests/situation2_* fixtures); when it is missing they are reported as SKIPPED.

Set CHEATSHEET_TEST_RENDER=1 (macOS + Microsoft Word) to also lay the Situation 1/2 rebuilds out in Word and
check that the line-model estimate stays within 0.05 pages of the real layout, and to run Situation 14
(column-fit). Word only ever opens the tests' own copies, by name; the user's open documents are left alone.
"""

import json
import os
import re
import struct
import zlib
import shutil
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

TESTS_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = TESTS_DIR.parent
REPO_ROOT = PROJECT_ROOT.parent
SAMPLE_DOCX = REPO_ROOT / "ZG0002 cheat_sheet sample" / "2025fall MGT4270 final CP.docx"
DBA5110_DOCX = REPO_ROOT / "ZG0001 reference" / "ZG0002 DBA5110_Exam_Cheat_Sheet.docx"
BUILD_SCRIPT = PROJECT_ROOT / "plugins" / "exam-cheatsheet" / "skills" / "exam-cheatsheet" / "scripts" / "build.py"

sys.path.insert(0, str(BUILD_SCRIPT.parent))
import build as engine  # noqa: E402


def prepare_work_root() -> Path:
    """
    Always use an isolated _suite_output directory (or tempfile.mkdtemp() in sandbox)
    so user benchmark folders in tests/situation2_text_and_loose_images* are NEVER touched.
    """
    # System temp dir: writing/deleting hundreds of files inside a OneDrive-synced folder stalls for minutes
    return Path(tempfile.mkdtemp(prefix="cheatsheet_test_suite_"))


def decondense_markdown(md_text: str) -> str:
    """
    Reverse standard domain abbreviations and inject verbose filler phrasing to simulate an
    un-condensed student review draft (~15-20% longer than the final cheat sheet).
    """
    reverse_map = [
        (r"\bSCM\b", "Supply Chain Management"),
        (r"\bSCRM\b", "Supply Chain Risk Management"),
        (r"\bSC\b", "Supply Chain"),
        (r"\bEOQ\b", "Economic Order Quantity"),
        (r"\bRM\b", "Revenue Management"),
        (r"\bDF\b", "Demand Forecasting"),
        (r"\bLND\b", "Logistics Network Design"),
        (r"\bGBA\b", "Greater Bay Area"),
        (r"\bWMA\b", "Weighted Moving Averages"),
        (r"\bMA\b", "Moving Averages"),
        (r"\bES\b", "Exponential Smoothing"),
        (r"\bMAD\b", "Mean Absolute Deviation"),
        (r"\bMSE\b", "Mean Squared Error"),
        (r"\bMAPE\b", "Mean Absolute Percent Error"),
        (r"\bTS\b", "Tracking Signal"),
        (r"\bCR\b", "Critical Ratio"),
        (r"\bBDI\b", "Baltic Dry Index"),
        (r"\bSKU\b", "Stock Keeping Unit"),
        (r"\bvs\.", "versus"),
        (r"\bVS\b", "Versus"),
        (r"\be\.g\.", "for example"),
        (r"\bE\.g\.", "For example"),
        (r"\bbecause\b", "due to the fact that"),
    ]

    out_lines = []
    for idx, line in enumerate(md_text.splitlines()):
        if line.strip().startswith("<!--") or line.strip().startswith("| ---"):
            out_lines.append(line)
            continue
        imgs, txt = engine.split_md_images_and_text(line)
        for pat, full_str in reverse_map:
            # Do not expand inside an explicit parenthetical definition like "(SCM)" or "(++WMA++)"
            txt = re.sub(rf"(?<!\()(?<!\+\+){pat}(?!\+\+)(?!\))", full_str, txt)

        # Add verbose academic filler prefixes to every 5th regular body line
        if txt and not txt.startswith("#") and not txt.startswith("|") and not txt.startswith("-"):
            if idx % 5 == 1:
                txt = "It is important to note that " + txt
            elif idx % 7 == 2:
                txt = "It should be noted that " + txt

        if imgs:
            out_lines.append((" ".join(imgs) + " " + txt).strip())
        else:
            out_lines.append(txt)
    return "\n".join(out_lines) + "\n"


def create_1col_12pt_rough_docx(expanded_draft_path: Path, rough_docx_path: Path):
    """
    Build a 1-column, Portrait, 12pt rough Word .docx where all image dimensions
    and offsets keep their share of the wider 1-column text width (as in a normal rough Word doc).
    """
    raw_md = expanded_draft_path.read_text(encoding="utf-8")

    # Images keep the same share of the (much wider) 1-column text width, as in a real rough doc
    scale = (engine.PAGE_W_DXA - 2 * engine.MARGIN_DXA) / float(engine.COL_W_DXA)

    def scale_up_match(m):
        key, val = m.group(1), int(m.group(2))
        return f"{key}={int(val * scale)}"

    scaled_lines = []
    for line in raw_md.splitlines():
        imgs, txt = engine.split_md_images_and_text(line)
        scaled_imgs = [
            re.sub(r"(cx|cy|offH|offV)=(-?\d+)", scale_up_match, tag)
            for tag in imgs
        ]
        scaled_lines.append((" ".join(scaled_imgs) + (" " + txt if txt else "")).strip())

    tmp_rough_md = expanded_draft_path.parent / "rough_1col_scaled.md"
    tmp_rough_md.write_text("\n".join(scaled_lines) + "\n", encoding="utf-8")

    engine.compile_draft_to_docx(tmp_rough_md, rough_docx_path, engine.DEFAULT_TEMPLATE, lang="en", target_pages=2)
    tmp_rough_md.unlink(missing_ok=True)

    with zipfile.ZipFile(rough_docx_path, "r") as zin:
        doc_xml = zin.read("word/document.xml")
        other_items = {
            item.filename: zin.read(item.filename)
            for item in zin.infolist()
            if item.filename != "word/document.xml"
        }

    root = ET.fromstring(doc_xml)
    body = root.find("w:body", engine.NS)
    sectPr = body.find("w:sectPr", engine.NS)
    cols = sectPr.find("w:cols", engine.NS)
    if cols is not None:
        cols.set(f"{{{engine.NS['w']}}}num", "1")
    for sz_el in root.findall(".//w:sz", engine.NS):
        sz_el.set(f"{{{engine.NS['w']}}}val", "24")  # 12pt in rough doc

    with zipfile.ZipFile(rough_docx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for fname, content in other_items.items():
            zout.writestr(fname, content)
        zout.writestr(
            "word/document.xml",
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding="utf-8"),
        )


def get_paragraph_image_positions(docx_path: Path) -> list:
    """Return list of (paragraph_index, num_drawings_in_paragraph) for paragraphs with images."""
    with zipfile.ZipFile(docx_path, "r") as z:
        doc_xml = z.read("word/document.xml")
    root = ET.fromstring(doc_xml)
    body = root.find("w:body", engine.NS)
    positions = []
    for idx, child in enumerate(body):
        if child.tag.split("}")[-1] == "p":
            drawings = child.findall(".//w:drawing", engine.NS)
            if drawings:
                positions.append((idx, len(drawings)))
    return positions


def test_situation_1_rough_word(work_root: Path, baseline_dir: Path, sample_img_positions: list) -> dict:
    """
    SITUATION 1: Rough 1-Column 12pt Word Doc with Expanded Text & Embedded Images
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 1: Rough 1-Col 12pt Word (.docx) Input -> Reconstruct")
    print("=" * 72)

    sit1_dir = work_root / "situation1_rough_word"
    if sit1_dir.exists():
        shutil.rmtree(sit1_dir, ignore_errors=True)
    input_dir = sit1_dir / "input"
    work_dir = sit1_dir / "work"
    input_dir.mkdir(parents=True, exist_ok=True)
    shutil.copytree(baseline_dir / "assets", input_dir / "assets", dirs_exist_ok=True)

    orig_md = (baseline_dir / "draft.md").read_text(encoding="utf-8")
    expanded_md = decondense_markdown(orig_md)
    expanded_md_path = input_dir / "expanded_draft.md"
    expanded_md_path.write_text(expanded_md, encoding="utf-8")

    rough_docx = input_dir / "rough_mgt4270_1col_12pt.docx"
    create_1col_12pt_rough_docx(expanded_md_path, rough_docx)

    ext_res = engine.extract_docx_to_draft(rough_docx, work_dir)
    work_draft = Path(ext_res["draft_path"])

    est_before = engine.run_two_stage_estimate(work_draft, lang="en", target_pages=1)
    raw_pages = est_before["raw_estimate"]["estimated_pages"]
    p1_pages = est_before["pass1_light_condense_estimate"]["estimated_pages"]
    print(f"  [Estimate] Raw Expanded Length : {raw_pages:.3f} pages ({est_before['raw_estimate']['total_lines']} lines)")
    print(f"  [Estimate] Pass-1 Tight Length : {p1_pages:.3f} pages ({est_before['pass1_light_condense_estimate']['total_lines']} lines)")

    md_now = work_draft.read_text(encoding="utf-8")
    md_now, p1_cnt = engine.apply_pass1_light_condense(md_now)
    md_now, t2_cnt = engine.apply_abbreviations_to_md(md_now, engine.DEFAULT_TIER2_ABBRS)
    work_draft.write_text(md_now, encoding="utf-8")

    out_docx = sit1_dir / "situation1_reconstructed.docx"
    engine.compile_draft_to_docx(work_draft, out_docx, engine.DEFAULT_TEMPLATE, lang="en", target_pages=1)
    ver_res = engine.verify_docx(out_docx, expected_pages=1, expected_images=17, expected_tables=6)
    recon_img_positions = get_paragraph_image_positions(out_docx)

    positions_match = recon_img_positions == sample_img_positions
    print(f"  [Condense] Pass-1 phrases tightened: {p1_cnt}, Tier-2 abbrs applied: {t2_cnt}")
    print(f"  [Verify]   Final Reconstructed Pages: {ver_res['metrics']['estimated_pages']:.3f} pages ({ver_res['metrics']['estimated_lines']} lines)")
    print(f"  [Verify]   Image Anchor Positions Match Sample 100%: {positions_match}")
    print(f"  [Verify]   All Structural Checks Passed: {ver_res['all_passed']}")

    return {
        "situation": "Situation 1: Rough 1-Column 12pt Word (.docx) Input",
        "passed": ver_res["all_passed"] and positions_match and (raw_pages > 1.0),
        "raw_expanded_pages": raw_pages,
        "pass1_pages": p1_pages,
        "final_reconstructed_pages": ver_res["metrics"]["estimated_pages"],
        "image_positions_exact_match": positions_match,
        "verification": ver_res,
    }


def test_situation_2_text_and_loose_images(work_root: Path, baseline_dir: Path, sample_img_positions: list) -> dict:
    """
    SITUATION 2: Expanded text.md (0 image links) + 17 Shuffled External Images in loose_images/
    - Step 1: Verify zero leaked context when --image-map is omitted (placed_images == 0, 17 in manifest)
    - Step 2: Apply explicit --image-map (generated from vision/manifest mapping) and verify 17/17 placed
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 2: Expanded text.md + 17 Shuffled Loose Images -> Reconstruct")
    print("=" * 72)

    sit2_dir = work_root / "situation2_text_and_loose_images_suite"
    if sit2_dir.exists():
        shutil.rmtree(sit2_dir, ignore_errors=True)
    input_dir = sit2_dir / "input"
    loose_imgs_dir = input_dir / "loose_images"
    work_dir = sit2_dir / "work"
    loose_imgs_dir.mkdir(parents=True, exist_ok=True)

    orig_md = (baseline_dir / "draft.md").read_text(encoding="utf-8")
    expanded_md = decondense_markdown(orig_md)
    text_only_lines = []
    orig_line_specs = []
    for line in expanded_md.splitlines():
        imgs, clean_txt = engine.split_md_images_and_text(line)
        text_only_lines.append(clean_txt)
        if imgs:
            orig_line_specs.append((clean_txt, imgs))
    text_md_path = input_dir / "text.md"
    text_md_path.write_text("\n".join(text_only_lines) + "\n", encoding="utf-8")

    src_imgs = sorted((baseline_dir / "assets").glob("*.png"))
    shuffled_order = src_imgs[::2][::-1] + src_imgs[1::2]
    old_to_shuffled = {}
    for new_idx, old_path in enumerate(shuffled_order, start=1):
        new_name = f"shuffled_fig_{new_idx:02d}.png"
        shutil.copy2(old_path, loose_imgs_dir / new_name)
        old_to_shuffled[old_path.name] = new_name

    # Step 3A: Run ingest-folder WITHOUT --image-map -> verify zero leaked context
    ing_no_map = engine.ingest_folder_to_draft(text_md_path, loose_imgs_dir, work_dir)
    zero_leaked_context = (
        ing_no_map["placed_images"] == 0
        and ing_no_map["unplaced_images"] == 17
        and len(ing_no_map.get("unplaced_images_manifest", [])) == 17
    )
    print(f"  [Blind Check] Zero leaked context without --image-map: {zero_leaked_context} (unplaced manifest={ing_no_map['unplaced_images']})")

    # Step 3B: Build explicit image_map.json and run ingest-folder WITH --image-map
    image_map_entries = []
    for clean_txt, imgs in orig_line_specs:
        plain_match = re.escape(engine.strip_md_formatting(clean_txt).strip()[:48])
        entry_imgs = []
        for tag in imgs:
            m = re.match(r"!\[[^\]]*\]\(assets/([^)#]+)#([^)]+)\)", tag)
            if m:
                old_fname, spec = m.group(1), m.group(2)
                entry_imgs.append({"image": old_to_shuffled[old_fname], "spec": spec})
        image_map_entries.append({
            "match": plain_match,
            "position": "prepend",
            "images": entry_imgs,
        })
    image_map_path = work_dir / "image_map.json"
    image_map_path.write_text(json.dumps(image_map_entries, indent=2), encoding="utf-8")

    ing_res = engine.ingest_folder_to_draft(text_md_path, loose_imgs_dir, work_dir, image_map_path)
    work_draft = Path(ing_res["draft_path"])
    print(f"  [Ingest]      Loose images matched & placed via --image-map: {ing_res['placed_images']} / {ing_res['total_loose_images']}")

    est_before = engine.run_two_stage_estimate(work_draft, lang="en", target_pages=1)
    raw_pages = est_before["raw_estimate"]["estimated_pages"]

    md_now = work_draft.read_text(encoding="utf-8")
    md_now, p1_cnt = engine.apply_pass1_light_condense(md_now)
    md_now, t2_cnt = engine.apply_abbreviations_to_md(md_now, engine.DEFAULT_TIER2_ABBRS)
    work_draft.write_text(md_now, encoding="utf-8")

    out_docx = sit2_dir / "situation2_reconstructed.docx"
    engine.compile_draft_to_docx(work_draft, out_docx, engine.DEFAULT_TEMPLATE, lang="en", target_pages=1)
    ver_res = engine.verify_docx(out_docx, expected_pages=1, expected_images=17, expected_tables=6)
    recon_img_positions = get_paragraph_image_positions(out_docx)

    positions_match = recon_img_positions == sample_img_positions
    print(f"  [Estimate]    Raw Expanded Length : {raw_pages:.3f} pages")
    print(f"  [Verify]      Final Reconstructed Pages: {ver_res['metrics']['estimated_pages']:.3f} pages ({ver_res['metrics']['estimated_lines']} lines)")
    print(f"  [Verify]      Shuffled Image Anchor Positions Match Sample 100%: {positions_match}")
    print(f"  [Verify]      All Structural Checks Passed: {ver_res['all_passed']}")

    return {
        "situation": "Situation 2: text.md + 17 Shuffled External Images",
        "passed": zero_leaked_context and ver_res["all_passed"] and positions_match and (ing_res["placed_images"] == 17),
        "zero_leaked_context": zero_leaked_context,
        "placed_images": ing_res["placed_images"],
        "raw_expanded_pages": raw_pages,
        "final_reconstructed_pages": ver_res["metrics"]["estimated_pages"],
        "image_positions_exact_match": positions_match,
        "verification": ver_res,
    }


def test_situation_3_conversation_input(work_root: Path, baseline_dir: Path, sample_img_positions: list) -> dict:
    """
    SITUATION 3: Conversational Input & Back-and-Forth Co-Editing
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 3: Conversational Input, Pruning, Abbr Approval & Add-ons")
    print("=" * 72)

    sit3_dir = work_root / "situation3_conversation_input"
    if sit3_dir.exists():
        shutil.rmtree(sit3_dir, ignore_errors=True)
    work_dir = sit3_dir / "work"
    chat_uploads_dir = sit3_dir / "chat_uploads"
    work_dir.mkdir(parents=True, exist_ok=True)
    chat_uploads_dir.mkdir(parents=True, exist_ok=True)
    shutil.copytree(baseline_dir / "assets", work_dir / "assets", dirs_exist_ok=True)

    for img_name in ("image16.png", "image17.png"):
        src_p = work_dir / "assets" / img_name
        shutil.move(str(src_p), str(chat_uploads_dir / img_name))

    orig_md = (baseline_dir / "draft.md").read_text(encoding="utf-8")
    expanded_md = decondense_markdown(orig_md)
    all_lines = expanded_md.splitlines()

    split_idx = next(i for i, l in enumerate(all_lines) if "Course Cases (Week 5)" in l)
    initial_lines = list(all_lines[:split_idx])
    chat_addon_lines = list(all_lines[split_idx:])

    clean_addon_lines = []
    for l in chat_addon_lines:
        _, txt = engine.split_md_images_and_text(l)
        clean_addon_lines.append(txt)

    filler_lines = [
        "[LOW-YIELD NOTE 1] This introductory background paragraph repeats syllabus grading policies and office hours that will never be tested on the final exam.",
        "[LOW-YIELD NOTE 2] Historical trivia about ancient silk road caravans that is purely for lecture motivation and not part of any quantitative model.",
        "[LOW-YIELD NOTE 3] Verbose step-by-step arithmetic walkthrough of plugging numbers into a calculator for basic addition and subtraction.",
        "[LOW-YIELD NOTE 4] Duplicate summary paragraph repeating the exact definition of supply chain management already stated at the top of column 1.",
    ]
    initial_lines = initial_lines[:15] + filler_lines + initial_lines[15:]

    work_draft = work_dir / "draft.md"
    work_draft.write_text("\n".join(initial_lines) + "\n", encoding="utf-8")

    est_turn1 = engine.run_two_stage_estimate(work_draft, lang="en", target_pages=1)
    print(f"  [Turn 1 Estimate] Partial + Bloated Draft: {est_turn1['raw_estimate']['estimated_pages']:.3f} pages, {len(est_turn1['tier2_abbreviation_candidates'])} Tier-2 abbr candidates proposed")

    patch_spec = {
        "remove_patterns": [r"^\[LOW-YIELD NOTE \d+\]"],
        "append_blocks": [
            {
                "after_match": "EOF",
                "lines": clean_addon_lines,
                "images": [
                    {
                        "src": str(chat_uploads_dir / "image16.png"),
                        "line_match": r"customer-centric",
                        "spec": "anchor:cx=1044575,cy=897890,relH=column,offH=-8255,relV=paragraph,offV=179705,wrap=wrapTight,behind=1,px=21272,py=21386,er=0,eb=3810",
                    },
                    {
                        "src": str(chat_uploads_dir / "image17.png"),
                        "line_match": r"Soft 3 Dollars",
                        "spec": "anchor:cx=884555,cy=520065,relH=column,offH=1703705,relV=paragraph,offV=379730,wrap=wrapTight,behind=1,px=21398,py=21099,er=4445,eb=635",
                    },
                ],
            }
        ],
        "approved_abbrs": engine.DEFAULT_TIER2_ABBRS,
    }
    patch_json_path = sit3_dir / "chat_patch.json"
    patch_json_path.write_text(json.dumps(patch_spec, indent=2), encoding="utf-8")

    patch_res = engine.apply_chat_patch(work_draft, patch_spec)
    md_now = work_draft.read_text(encoding="utf-8")
    md_now, p1_cnt = engine.apply_pass1_light_condense(md_now)
    work_draft.write_text(md_now, encoding="utf-8")

    out_docx = sit3_dir / "situation3_reconstructed.docx"
    engine.compile_draft_to_docx(work_draft, out_docx, engine.DEFAULT_TEMPLATE, lang="en", target_pages=1)
    ver_res = engine.verify_docx(out_docx, expected_pages=1, expected_images=17, expected_tables=6)
    recon_img_positions = get_paragraph_image_positions(out_docx)

    positions_match = recon_img_positions == sample_img_positions
    print(f"  [Turn 2 Patch]    Removed filler lines: {patch_res['removed_lines']}, Inserted chat blocks: {patch_res['inserted_blocks']}, Abbrs applied: {patch_res['abbr_replacements']}")
    print(f"  [Turn 3 Verify]   Final Reconstructed Pages: {ver_res['metrics']['estimated_pages']:.3f} pages ({ver_res['metrics']['estimated_lines']} lines)")
    print(f"  [Turn 3 Verify]   Image Anchor Positions Match Sample 100%: {positions_match}")
    print(f"  [Turn 3 Verify]   All Structural Checks Passed: {ver_res['all_passed']}")

    return {
        "situation": "Situation 3: Conversational Input, Pruning, Abbr Approval & Add-ons",
        "passed": ver_res["all_passed"] and positions_match and (patch_res["removed_lines"] == 4),
        "removed_low_yield_lines": patch_res["removed_lines"],
        "abbr_replacements": patch_res["abbr_replacements"],
        "final_reconstructed_pages": ver_res["metrics"]["estimated_pages"],
        "image_positions_exact_match": positions_match,
        "verification": ver_res,
    }


def test_situation_4_style_and_bullet_normalization(work_root: Path) -> dict:
    """
    SITUATION 4: Style & Bullet Audit (MGT4270 Sample vs Codex DBA5110 Output)
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 4: Style & Bullet Normalization (MGT4270 vs DBA5110)")
    print("=" * 72)

    sit4_dir = work_root / "situation4_style_audit"
    if sit4_dir.exists():
        shutil.rmtree(sit4_dir, ignore_errors=True)
    sit4_dir.mkdir(parents=True, exist_ok=True)

    sample_ver = engine.verify_docx(SAMPLE_DOCX, expected_pages=1, expected_images=17, expected_tables=6)
    dba_raw_ver = engine.verify_docx(DBA5110_DOCX, expected_pages=1, expected_images=0, expected_tables=0)
    raw_caught_issues = (
        not dba_raw_ver["checks"]["orange_bound_with_italic"]
        and not dba_raw_ver["checks"]["highlighting_selective"]
        and not dba_raw_ver["checks"]["bullet_ratio_within_limit"]
    )

    ext_dir = sit4_dir / "extracted_dba5110"
    engine.extract_docx_to_draft(DBA5110_DOCX, ext_dir)
    draft_path = ext_dir / "draft.md"
    raw_md = draft_path.read_text(encoding="utf-8")
    norm_md, norm_fixes = engine.normalize_style_and_bullets(raw_md)
    draft_path.write_text(norm_md, encoding="utf-8")

    rebuilt_docx = sit4_dir / "dba5110_normalized.docx"
    engine.compile_draft_to_docx(draft_path, rebuilt_docx, engine.DEFAULT_TEMPLATE, lang="en", target_pages=1)
    rebuilt_ver = engine.verify_docx(rebuilt_docx, expected_pages=1, expected_images=0, expected_tables=0)

    print(f"  [MGT4270 Sample]  All Checks Passed: {sample_ver['all_passed']} (Bullets: {sample_ver['metrics']['bullet_ratio_pct']}%, Orange Bold-Italic: {sample_ver['metrics']['orange_bold_italic_runs']}, Underlines: {sample_ver['metrics']['underlines_count']})")
    print(f"  [DBA5110 Raw]     Caught Style Defects: {raw_caught_issues} (Bullets: {dba_raw_ver['metrics']['bullet_ratio_pct']}%, Non-Italic Orange: {dba_raw_ver['metrics']['orange_bold_non_italic_runs']}, Underlines: {dba_raw_ver['metrics']['underlines_count']})")
    print(f"  [DBA5110 Norm]    All Checks Passed: {rebuilt_ver['all_passed']} (Fixes: {norm_fixes}, Bullets: {rebuilt_ver['metrics']['bullet_ratio_pct']}%, Orange Bold-Italic: {rebuilt_ver['metrics']['orange_bold_italic_runs']}, Non-Italic Orange: {rebuilt_ver['metrics']['orange_bold_non_italic_runs']}, Underlines: {rebuilt_ver['metrics']['underlines_count']})")

    passed = (
        sample_ver["all_passed"]
        and raw_caught_issues
        and rebuilt_ver["all_passed"]
        and ("**1**:N" not in norm_md)
        and ("****" not in norm_md)
    )
    return {
        "situation": "Situation 4: Style & Bullet Normalization (MGT4270 vs DBA5110)",
        "passed": passed,
        "sample_verification": sample_ver,
        "dba5110_raw_caught_defects": raw_caught_issues,
        "normalization_fixes_count": norm_fixes,
        "rebuilt_metrics": rebuilt_ver["metrics"],
    }


def test_situation_5_4model_feedback_and_anti_gap(work_root: Path) -> dict:
    """
    SITUATION 5: 4-Model Blind Test Feedback & Anti-Gap/Anti-Pinch Layout Verification
    1. Verifies 2-phase longest-first definition shielding in apply_abbreviations_to_md
       ("Supply Chain Management (SCM)", "Weighted Moving Averages (++WMA++)", "++**3PL**++ (Third-Party Logistics)")
    2. Verifies bad word clippings ("Low Pric", "expment", "lgsts", "Third-Party Logistics") are absent from DEFAULT_TIER2_ABBRS
    3. Verifies --image-map "position": "insert_after" + "text" + multi-image "images" list
    4. Rebuilds Opus and AGY Blind drafts and verifies anti-gap geometry (#full offV >= 89535 & cy <= 876935,
       no left+right corridor pinch, w:lineRule="auto" on inline drawings, and 1-page FIT)
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 5: 4-Model Feedback, Abbr Shielding & Anti-Gap Layout")
    print("=" * 72)

    sit5_dir = work_root / "situation5_4model_fixes"
    if sit5_dir.exists():
        shutil.rmtree(sit5_dir, ignore_errors=True)
    sit5_dir.mkdir(parents=True, exist_ok=True)

    # 1. Test abbreviation definition shielding
    sample_abbr_text = (
        "# 1. Introduction to Supply Chain Management (SCM)\n"
        "Supply Chain Management and Supply Chain are core concepts.\n"
        "Weighted Moving Averages (++WMA++) and Weighted Moving Averages are used with Moving Averages (MA) and Moving Averages.\n"
        "- ++**3PL**++ (Third-Party Logistics): Outsourced logistics and Third-Party Logistics providers.\n"
    )
    test_abbr_dict = dict(engine.DEFAULT_TIER2_ABBRS)
    test_abbr_dict["Third-Party Logistics"] = "3PL"
    condensed_abbr_text, _ = engine.apply_abbreviations_to_md(sample_abbr_text, test_abbr_dict)
    abbr_shield_ok = (
        "Introduction to Supply Chain Management (SCM)" in condensed_abbr_text
        # "Supply Chain" is never defined in this text, so its first use keeps the definition
        and "SCM and Supply Chain (SC) are core concepts." in condensed_abbr_text
        and "Weighted Moving Averages (++WMA++) and WMA" in condensed_abbr_text
        and "Moving Averages (MA) and MA." in condensed_abbr_text
        and "++**3PL**++ (Third-Party Logistics): Outsourced logistics and 3PL providers." in condensed_abbr_text
    )
    bad_abbrs_removed = all(
        bad_key not in engine.DEFAULT_TIER2_ABBRS
        for bad_key in ("Low Price", "experiments", "logistics", "Third-Party Logistics", "decision", "description", "negative", "end-to-end")
    )
    print(f"  [Abbr Shield]     Forward & Reverse Definitions Protected: {abbr_shield_ok}")
    print(f"  [Abbr Defaults]   Bad Word Clippings Removed: {bad_abbrs_removed}")

    # 2. Test ingest-folder --image-map with "position": "insert_after" + "text" + "images"
    opus_input_dir = TESTS_DIR / "situation2_text_and_loose_images_opus" / "input"
    insert_test_dir = sit5_dir / "insert_after_test"
    insert_map_path = sit5_dir / "insert_map.json"
    insert_map = [
        {
            "match": "Basic models: Stationary Data",
            "position": "insert_after",
            "text": "***Forecast Error*** = Actual - Forecast; accuracy metrics:",
            "images": [
                {"image": "shuffled_fig_12.png", "spec": "right-45"},
                {"image": "shuffled_fig_13.png", "spec": "inline"},
                {"image": "shuffled_fig_14.png", "spec": "inline"},
            ],
        }
    ]
    insert_map_path.write_text(json.dumps(insert_map, indent=2), encoding="utf-8")
    ing_insert_res = engine.ingest_folder_to_draft(
        opus_input_dir / "text.md",
        opus_input_dir / "loose_images",
        insert_test_dir,
        insert_map_path,
    )
    inserted_md = (insert_test_dir / "draft.md").read_text(encoding="utf-8")
    insert_after_ok = (
        ing_insert_res["placed_images"] == 3
        and "***Forecast Error*** = Actual - Forecast; accuracy metrics:" in inserted_md
    )
    print(f"  [Image Map]       insert_after + text + multi-image list: {insert_after_ok}")

    # 3. Rebuild Opus and AGY Blind drafts and verify anti-gap geometry
    opus_draft = TESTS_DIR / "situation2_text_and_loose_images_opus" / "work" / "draft.md"
    opus_rebuilt = sit5_dir / "SCM_CheatSheet_OPUS_rebuilt.docx"
    engine.compile_draft_to_docx(opus_draft, opus_rebuilt, engine.DEFAULT_TEMPLATE, target_pages=1)
    opus_ver = engine.verify_docx(opus_rebuilt, expected_pages=1, expected_images=17, expected_tables=6)

    agy_orig_docx = TESTS_DIR / "situation2_text_and_loose_images_agy" / "SCM_CheatSheet.docx"
    agy_ext_dir = sit5_dir / "agy_work"
    engine.extract_docx_to_draft(agy_orig_docx, agy_ext_dir)
    agy_md = (agy_ext_dir / "draft.md").read_text(encoding="utf-8")

    def _to_shorthand(m):
        rel_path, spec = m.group(1), m.group(2)
        if spec.startswith("inline"):
            return f"![img]({rel_path}#inline)"
        kv = dict(p.split("=", 1) for p in spec[len("anchor:"):].split(",") if "=" in p)
        cx = int(kv.get("cx", 800000))
        offH = int(kv.get("offH", 0))
        pct = round(cx * 100.0 / 2444750.0)
        if pct >= 85:
            return f"![img]({rel_path}#full)"
        side = "left" if offH < 100000 else "right"
        return f"![img]({rel_path}#{side}-{pct})"

    agy_short_md = re.sub(r"!\[[^\]]*\]\(([^)#]+)#([^)]+)\)", _to_shorthand, agy_md)
    agy_short_path = agy_ext_dir / "draft_shorthand.md"
    agy_short_path.write_text(agy_short_md, encoding="utf-8")
    agy_rebuilt = sit5_dir / "SCM_CheatSheet_AGY_rebuilt.docx"
    engine.compile_draft_to_docx(agy_short_path, agy_rebuilt, engine.DEFAULT_TEMPLATE, target_pages=1)
    agy_ver = engine.verify_docx(agy_rebuilt, expected_pages=1, expected_images=17, expected_tables=6)

    print(f"  [Opus Rebuilt]    All Checks Passed: {opus_ver['all_passed']} (Pages: {opus_ver['metrics']['estimated_pages']:.3f}, Lines: {opus_ver['metrics']['estimated_lines']})")
    print(f"  [AGY Rebuilt]     All Checks Passed: {agy_ver['all_passed']} (Pages: {agy_ver['metrics']['estimated_pages']:.3f}, Lines: {agy_ver['metrics']['estimated_lines']})")

    passed = (
        abbr_shield_ok
        and bad_abbrs_removed
        and insert_after_ok
        and opus_ver["all_passed"]
        and agy_ver["all_passed"]
        and opus_ver["metrics"]["estimated_pages"] <= 0.988
        and agy_ver["metrics"]["estimated_pages"] <= 0.988
    )
    return {
        "situation": "Situation 5: 4-Model Blind Test Feedback & Anti-Gap Layout Fixes",
        "passed": passed,
        "abbr_shield_ok": abbr_shield_ok,
        "bad_abbrs_removed": bad_abbrs_removed,
        "insert_after_ok": insert_after_ok,
        "opus_rebuilt_pages": opus_ver["metrics"]["estimated_pages"],
        "agy_rebuilt_pages": agy_ver["metrics"]["estimated_pages"],
    }


def write_synthetic_png(path: Path, width: int, height: int):
    """Write a small solid-grey RGB PNG so the generic tests need no course images."""
    raw = b"".join(b"\x00" + b"\xc8" * (width * 3) for _ in range(height))

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    path.write_bytes(
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def _run_texts(line: str) -> list:
    """Return (text, color, underline, vertAlign) for each run append_inline_runs emits for `line`."""
    p_el = ET.Element("p")
    engine.append_inline_runs(p_el, line, engine.PRESETS["en"])
    w = engine.NS["w"]
    out = []
    for r in p_el:
        rPr = r.find("w:rPr", engine.NS)
        va = rPr.find("w:vertAlign", engine.NS)
        out.append((
            r.find("w:t", engine.NS).text,
            rPr.find("w:color", engine.NS).get(f"{{{w}}}val"),
            rPr.find("w:u", engine.NS) is not None,
            va.get(f"{{{w}}}val") if va is not None else "",
        ))
    return out


def test_situation_6_generic_non_sample_inputs(work_root: Path) -> dict:
    """
    SITUATION 6: Inputs that do NOT come from the MGT4270 sample (guards against overfitting):
    programming text (C++, 2**10, ~5), a database course draft, a hand-written Word doc with
    Heading styles / hyperlinks / full-width screenshot, loose images with spaces and parentheses
    in their names, a JPEG, escaped table pipes, ### headings and blank lines.
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 6: Generic Non-Sample Inputs (Overfitting Guard)")
    print("=" * 72)
    sit6 = work_root / "situation6_generic"
    sit6.mkdir(parents=True, exist_ok=True)
    checks = {}
    any_png = sit6 / "synthetic.png"
    write_synthetic_png(any_png, 400, 160)

    # 1. Literal programming text is never parsed as formatting
    checks["literal_cpp"] = _run_texts("C++ and C++ are languages") == [("C++ and C++ are languages", "000000", False, "")]
    checks["literal_pow_tilde"] = all(len(_run_texts(t)) == 1 for t in ("2**10 and 3**2", "~5 units and ~10 units"))
    checks["code_span_literal"] = _run_texts("use `**bold**` here")[1][0] == "**bold**"
    checks["dunder_literal"] = _run_texts("def __init__(self) and __repr__") == [
        ("def __init__(self) and __repr__", "000000", False, "")]
    checks["black_bold_still_works"] = len(_run_texts("__Key Point__: x")) == 2
    # A lowercase one-word label is bold (not mistaken for a Python dunder); a lone dunder stays literal
    checks["lowercase_label_bold"] = [t for t, *_ in _run_texts("__undirected__ arcs")] == ["undirected", " arcs"]
    checks["lone_dunder_literal"] = [t for t, *_ in _run_texts("__init__")] == ["__init__"] and \
        [t for t, *_ in _run_texts("__post_init__")] == ["__post_init__"]
    # ~sub~ / ^sup^ inside a styled span keep the span's style (they printed raw tildes before)
    nested = _run_texts("__Why c~i~≥0:__ ++B^-1^b++")
    checks["nested_sub_sup_in_styles"] = [(t, v) for t, _, _, v in nested if t.strip()] == [
        ("Why c", ""), ("i", "subscript"), ("≥0:", ""), ("B", ""), ("-1", "superscript"), ("b", "")]
    checks["grammar_still_works"] = [c for _, c, _, _ in _run_texts("***Term***: ++key++ and H~2~O")][:3] == [
        engine.COLOR_ORANGE, "000000", engine.COLOR_BLUE]

    # 2. Pass-1 never produces lossy or grammar-colliding symbols
    p1, _ = engine.apply_pass1_light_condense("Cost is approximately 5.\nScore is no less than 3; less than ideal.\n")
    checks["pass1_safe"] = "≈ 5" in p1 and "no less than 3" in p1 and "less than ideal" in p1 and "~" not in p1
    p1b, _ = engine.apply_pass1_light_condense("Keys matter. It is important to note that every table has one.\n")
    checks["pass1_recapitalizes"] = p1b.strip() == "Keys matter. Every table has one."

    # 3. Abbreviations: discovered from the draft itself; undefined ones are defined on first use
    db_md = ("An Entity Relationship Diagram (ERD) models data.\n"
             "Draw the Entity Relationship Diagram first; every Entity Relationship Diagram has keys.\n")
    cands = {c["full_term"]: c for c in engine.propose_tier2_abbreviations(db_md)}
    checks["abbr_discovered"] = cands.get("Entity Relationship Diagram", {}).get("source") == "defined_in_draft"
    undefined, _ = engine.apply_abbreviations_to_md("Data Warehouse design. A Data Warehouse is big.\n", {"Data Warehouse": "DW"})
    checks["abbr_defined_on_first_use"] = undefined.strip() == "Data Warehouse (DW) design. A DW is big."

    # 4. Build: escaped pipes, ### headings, blank lines skipped, JPEG content type, #inline shorthand
    d = sit6 / "build"
    (d / "assets").mkdir(parents=True, exist_ok=True)
    shutil.copy2(any_png, d / "assets" / "fig.png")
    jpg_ok = subprocess.run(["sips", "-s", "format", "jpeg", str(any_png), "--out", str(d / "assets" / "p.jpg")],
                            capture_output=True).returncode == 0 if shutil.which("sips") else False
    jpg_line = "![](assets/p.jpg#right-30) jpeg beside text\n" if jpg_ok else ""
    (d / "draft.md").write_text(
        "# Week 3 Normal Forms\n\n| Form | Rule a \\| b |\n| --- | --- |\n| 1NF | atomic |\n\n"
        "### Third Normal Form\n\n![](assets/fig.png#inline)\n" + jpg_line, encoding="utf-8")
    out_docx = d / "o.docx"
    engine.compile_draft_to_docx(d / "draft.md", out_docx, engine.DEFAULT_TEMPLATE, "en", 1)
    with zipfile.ZipFile(out_docx) as z:
        root = ET.fromstring(z.read("word/document.xml"))
        ctypes = z.read("[Content_Types].xml").decode()
    body = root.find("w:body", engine.NS)
    texts = ["".join(t.text or "" for t in p.iter(f"{{{engine.NS['w']}}}t")) for p in body.findall("w:p", engine.NS)]
    tbl = body.find("w:tbl", engine.NS)
    checks["escaped_pipe_cell"] = len(tbl.findall("w:tblGrid/w:gridCol", engine.NS)) == 2
    checks["h3_rendered_as_header"] = "Third Normal Form" in texts and not any(t.startswith("#") for t in texts)
    checks["blank_lines_skipped"] = "" not in [t for t, p in zip(texts, body.findall("w:p", engine.NS))
                                               if p.find(".//w:drawing", engine.NS) is None]
    checks["inline_shorthand_is_inline"] = body.find(".//wp:inline", engine.NS) is not None
    checks["jpeg_content_type"] = (not jpg_ok) or 'Extension="jpg"' in ctypes
    ver = engine.verify_docx(out_docx, 1)
    checks["plain_sheet_structurally_valid"] = ver["all_passed"]

    # 5. extract-docx on a hand-written portrait Word doc (Heading style, hyperlink, w:br, full-width image)
    w_ns, r_ns = engine.NS["w"], engine.NS["r"]
    doc_xml = (
        f'<w:document xmlns:w="{w_ns}" xmlns:r="{r_ns}" xmlns:wp="{engine.NS["wp"]}" xmlns:a="{engine.NS["a"]}" '
        f'xmlns:pic="{engine.NS["pic"]}"><w:body>'
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Week 3</w:t></w:r></w:p>'
        '<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rIdL"><w:r><w:t>the slides</w:t></w:r></w:hyperlink></w:p>'
        '<w:p><w:r><w:t>one</w:t><w:br/><w:t>two</w:t></w:r></w:p>'
        '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="5731510" cy="2865755"/><a:graphic><a:graphicData><pic:pic>'
        '<pic:blipFill><a:blip r:embed="rIdI"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
        '</w:body></w:document>')
    rels_xml = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdI" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>'
                '<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="http://x" TargetMode="External"/>'
                '</Relationships>')
    rough = sit6 / "rough.docx"
    with zipfile.ZipFile(rough, "w") as z:
        z.writestr("word/document.xml", doc_xml)
        z.writestr("word/_rels/document.xml.rels", rels_xml)
        z.writestr("word/media/image1.png", any_png.read_bytes())
    engine.extract_docx_to_draft(rough, sit6 / "rough_work")
    ext_lines = (sit6 / "rough_work" / "draft.md").read_text(encoding="utf-8").splitlines()
    checks["heading_style_extracted"] = ext_lines[0] == "# Week 3"
    checks["hyperlink_text_kept"] = ext_lines[1] == "See the slides"
    checks["line_break_is_space"] = ext_lines[2] == "one two"
    cx_m = re.search(r"cx=(\d+)", ext_lines[3])
    checks["full_width_image_fits_column"] = bool(cx_m) and int(cx_m.group(1)) <= engine.COL_W_EMU

    # 6. ingest-folder: literal match with parentheses, filenames with spaces/parentheses, honest counts
    imgs_dir = sit6 / "loose"
    imgs_dir.mkdir(exist_ok=True)
    shutil.copy2(any_png, imgs_dir / "Screenshot 2026 (1).png")
    (sit6 / "text.md").write_text("## Critical Ratio (CR) explained\n| a | b |\n| --- | --- |\n", encoding="utf-8")
    (sit6 / "map.json").write_text(json.dumps([
        {"match": "Critical Ratio (CR)", "image": "Screenshot 2026 (1).png", "spec": "right-30"},
        {"match": "no such line anywhere", "image": "Screenshot 2026 (1).png"},
    ]), encoding="utf-8")
    ing = engine.ingest_folder_to_draft(sit6 / "text.md", imgs_dir, sit6 / "ing_work", sit6 / "map.json")
    ing_md = (sit6 / "ing_work" / "draft.md").read_text(encoding="utf-8")
    parsed = engine.parse_image_tag(engine.split_md_images_and_text(ing_md.splitlines()[0])[0][0], sit6 / "ing_work")
    checks["literal_match_with_parens"] = ing_md.startswith("![](assets/Screenshot_2026_1.png#right-30) ## Critical")
    checks["safe_asset_name_resolves"] = parsed is not None and parsed["path"].exists()
    checks["unmatched_reported"] = len(ing["unmatched_mappings"]) == 1

    # Only over-highlighting is flagged: a sparse draft passes, a draft with every phrase highlighted does not
    def _over(md: str) -> list:
        warns = engine.estimate_markdown_lines(md, sit6)["style_diagnostics"]["style_warnings"]
        return [w for w in warns if w.startswith(("Too many key phrases", "Too much concept", "Generic labels"))]
    checks["sparse_draft_not_flagged"] = not _over(
        "## Joins\n***Inner Join***: combines rows of ≥2 tables ++on matching values++.\nEach ON clause = join condition.\n")
    checks["over_highlighted_flagged"] = len(_over(
        "***Why***: ++combines rows++ ++on matching values++ ++INNER = JOIN++.\n"
        "***Model***: ++ON clause++ = ++join condition++.\n***Purpose***: ++clearer++ ++queries++.\n"
        "***Example***: ***Inner Join*** ++keeps matches++; ***Left Join*** ++keeps left rows++.\n")) == 3

    failed = [k for k, v in checks.items() if not v]
    print(f"  [Generic Checks]  {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    if not jpg_ok:
        print("  [Note]            'sips' unavailable: JPEG content-type check skipped")
    return {"situation": "Situation 6: Generic Non-Sample Inputs", "passed": not failed, "checks": checks}


def test_situation_7_formulas_structure_review(work_root: Path) -> dict:
    """
    SITUATION 7: $LaTeX$ -> native Word equations (build, extract round-trip, condense safety, height model),
    LaTeX pasted without delimiters, the user's typed #/## notes to the AI in a Word draft, section order
    diagnostics + lossless reorder, redundancy detection, and the picture-vs-typed space check.
    Fully self-contained.
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 7: Formulas, AI Notes, Order & Redundancy Review")
    print("=" * 72)
    sit7 = work_root / "situation7_review"
    (sit7 / "assets").mkdir(parents=True, exist_ok=True)
    write_synthetic_png(sit7 / "assets" / "mean_formula.png", 600, 90)
    write_synthetic_png(sit7 / "assets" / "mean_copy.png", 600, 90)
    checks = {}
    M = engine.M_NS

    # 1. Formulas build as <m:oMath>, survive extract-docx, and money amounts stay text
    draft = sit7 / "draft.md"
    draft.write_text(
        "# Week 3: Hypothesis Testing\n"
        "<!-- ai-note (section): exam focuses on p-values -->\n"
        "***Type I error***: reject a true H~0~; uses the Standard Error.\n"
        "***z statistic***: $z = \\frac{\\bar{x}-\\mu}{\\sigma/\\sqrt{n}}$ and it costs $5 and $10 to print.\n"
        "# Week 1: Course Overview\n"
        "***Sample Mean***: the average of observations, an unbiased estimator of the population mean.\n"
        "# Week 2: Sampling Distributions\n"
        "***Standard Error***: standard deviation of a sampling distribution; shrinks with n.\n"
        "***Sample Mean***: average of the observations, an unbiased estimator of the population mean.\n"
        "| Case | Rule |\n| --- | --- |\n| piecewise | $f(x)=\\begin{cases} 1 & x>0 \\\\ 0 & \\text{else}\\end{cases}$ |\n"
        "The mean is \\bar{x} = \\frac{1}{n}\\sum_{i=1}^{n} x_i for a sample.\n"
        "![](assets/mean_formula.png#inline)\n",
        encoding="utf-8")
    out_docx = sit7 / "formulas.docx"
    engine.compile_draft_to_docx(draft, out_docx, engine.DEFAULT_TEMPLATE, "auto", 1)
    with zipfile.ZipFile(out_docx) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
    omaths = doc.findall(f".//{{{M}}}oMath")
    checks["equations_built"] = len(omaths) == 2
    checks["fraction_is_native"] = doc.find(f".//{{{M}}}f") is not None and doc.find(f".//{{{M}}}rad") is not None
    texts = "".join(t.text or "" for t in doc.iter(f"{{{engine.NS['w']}}}t"))
    checks["money_stays_text"] = "costs $5 and $10" in texts
    w = engine.NS["w"]
    # Tall formulas get their own exact line (never "atLeast": Word then jumps to ~2.2 lines for any formula)
    spacings = list(doc.iter(f"{{{w}}}spacing"))
    checks["tall_formula_line_grows"] = (all(sp.get(f"{{{w}}}lineRule") in ("exact", "auto") for sp in spacings)
                                         and any(int(sp.get(f"{{{w}}}line", "0")) > 140 for sp in spacings))
    back = engine.extract_docx_to_draft(out_docx, sit7 / "back")
    back_md = (sit7 / "back" / "draft.md").read_text(encoding="utf-8")
    checks["equation_round_trip"] = "$z=\\frac{\\bar{x}-μ}{σ/\\sqrt{n}}$" in back_md and "\\begin{cases}" in back_md
    ver = engine.verify_docx(out_docx, 1)
    checks["verify_counts_equations"] = ver["metrics"]["equations_count"] == 2 and ver["all_passed"]
    checks["verify_flags_raw_latex"] = "no_raw_latex_text" in ver["style_warnings"]

    # 2. Height model: a plain formula costs nothing extra, stacked forms do, compact a/b form is offered
    checks["simple_formula_no_extra"] = engine.math_extra_lines("x_i^2 + \\sigma^2") == 0
    checks["stacked_formula_extra"] = engine.math_extra_lines("\\frac{a+b}{c+d}") > 0
    checks["compact_is_linear"] = engine.compact_latex("\\frac{a+b}{2}") == "{(a+b)/2}" \
        and engine.math_extra_lines(engine.compact_latex("\\frac{a+b}{2}")) == 0
    est = engine.estimate_markdown_lines(draft.read_text(encoding="utf-8"), sit7)
    checks["estimate_reports_math"] = est["math"]["formulas"] == 2 and est["math"]["unwrapped_latex_lines"]
    # 3. Condense / abbreviations never edit inside a formula; the "***A***: x **b**" bold bug stays fixed
    cond, _ = engine.apply_pass1_light_condense("Use $\\text{in order to} x^2$ in order to win.\n")
    checks["condense_skips_math"] = cond.strip() == "Use $\\text{in order to} x^2$ to win."
    ab, _ = engine.apply_abbreviations_to_md("Standard Error (SE) and $\\text{Standard Error}$; Standard Error.\n",
                                             {"Standard Error": "SE"})
    checks["abbr_skips_math"] = ab.strip() == "Standard Error (SE) and $\\text{Standard Error}$; SE."
    bold, _ = engine.apply_pass1_light_condense("***Variance***: x and **bold** here\n")
    checks["bold_normalize_fixed"] = bold.strip() == "***Variance***: x and ***bold*** here"

    # 4. LaTeX pasted from an AI chat without $ is found and wrapped; prose with snake_case is not
    ms = engine.math_scan(draft, apply=True)
    fixed = draft.read_text(encoding="utf-8")
    checks["bare_latex_wrapped"] = "$\\bar{x} = \\frac{1}{n}\\sum_{i=1}^{n} x_i$ for a sample" in fixed and ms["applied"]
    checks["bare_latex_no_false_positive"] = engine.find_bare_latex("rename my_var in C:\\Users folder") == []
    checks["alt_delimiters_normalized"] = engine.normalize_math_delimiters("\\(a^2\\) and $$b$$ and \\[c\\]")[0] == "$a^2$ and $b$ and $c$"

    # 5. Typed "#"/"##" paragraphs in a Word draft become AI notes; Word Heading styles stay headings
    notes_docx = sit7 / "notes.docx"
    shutil.copy2(out_docx, notes_docx)
    with zipfile.ZipFile(notes_docx) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    xml = parts["word/document.xml"].decode("utf-8")
    note_p = ('<w:p><w:r><w:t xml:space="preserve">## check this formula, slide had a typo</w:t></w:r></w:p>'
              '<w:p><w:r><w:t xml:space="preserve"># keep this whole week short</w:t></w:r></w:p>'
              '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Week 4: Regression</w:t></w:r></w:p>')
    xml = xml.replace("<w:sectPr", note_p + "<w:sectPr", 1)
    parts["word/document.xml"] = xml.encode("utf-8")
    with zipfile.ZipFile(notes_docx, "w") as z:
        for n, data in parts.items():
            z.writestr(n, data)
    ex = engine.extract_docx_to_draft(notes_docx, sit7 / "notes_work")
    notes_md = (sit7 / "notes_work" / "draft.md").read_text(encoding="utf-8")
    checks["typed_hash_becomes_note"] = ("<!-- ai-note (subsection): check this formula, slide had a typo -->" in notes_md
                                         and "<!-- ai-note (section): keep this whole week short -->" in notes_md
                                         and len(ex["ai_notes"]) == 2)
    checks["heading_style_still_heading"] = "\n# Week 4: Regression" in notes_md
    notes_docx_built = sit7 / "notes_rebuilt.docx"
    engine.compile_draft_to_docx(sit7 / "notes_work" / "draft.md", notes_docx_built, engine.DEFAULT_TEMPLATE, "auto", 1)
    with zipfile.ZipFile(notes_docx_built) as z:
        checks["notes_never_printed"] = b"slide had a typo" not in z.read("word/document.xml")

    # 6. Order diagnostics + lossless reorder
    outline = engine.outline_draft(draft)
    od = outline["order_diagnostics"]
    checks["sequence_shuffled_detected"] = bool(od["sequence_issues"]) and od["sequence_issues"][0]["ids_in_course_order"] == ["S2", "S3", "S1"]
    checks["overview_late_detected"] = any(o["id"] == "S2" for o in od["overview_sections_late"])
    checks["forward_reference_detected"] = any(f["term"] == "Standard Error" for f in od["forward_references"])
    checks["outline_lists_notes"] = outline["ai_notes"] and outline["ai_notes"][0]["note"] == "exam focuses on p-values"
    before = sorted(l for l in draft.read_text(encoding="utf-8").splitlines() if l.strip())
    bad = engine.reorder_draft(draft, ["S2", "S2"])
    re_res = engine.reorder_draft(draft, ["S2", "S3", "S1"])
    after_md = draft.read_text(encoding="utf-8")
    checks["reorder_rejects_bad_spec"] = not bad["applied"] and len(bad["errors"]) == 2
    checks["reorder_lossless"] = re_res["applied"] and sorted(l for l in after_md.splitlines() if l.strip()) == before
    checks["reorder_course_order"] = after_md.index("# Week 1") < after_md.index("# Week 2") < after_md.index("# Week 3")
    checks["table_and_image_moved_with_section"] = after_md.index("| Case | Rule |") < after_md.index("# Week 3")

    # 7. Redundancy candidates: near-duplicate definition, term defined twice, identical images
    (sit7 / "assets" / "mean_copy.png").write_bytes((sit7 / "assets" / "mean_formula.png").read_bytes())
    draft.write_text(after_md + "![](assets/mean_copy.png#right-30) Copy of the mean figure.\n", encoding="utf-8")
    red = engine.find_redundancy(draft)
    checks["near_duplicate_found"] = any("Sample Mean" in d["a"]["preview"] for d in red["near_duplicate_paragraphs"])
    checks["term_defined_twice_found"] = any(t["term"] == "Sample Mean" for t in red["terms_defined_more_than_once"])
    checks["identical_images_found"] = any("identical_files" in r for r in red["repeated_images"])

    # 8. Picture vs typed: a full-width formula picture is replaced only because it saves lines
    swaps = [{"image": "assets/mean_formula.png", "text": "$\\bar{x} = \\frac{1}{n}\\sum x_i$"},
             {"image": "assets/mean_copy.png",
              "text": "| a | b |\n| --- | --- |\n" + "\n".join(f"| {i} | {i} |" for i in range(12))}]
    tc = engine.transcribe_check(draft, swaps, apply=True)
    final_md = draft.read_text(encoding="utf-8")
    checks["formula_picture_swapped"] = tc["swaps"][0]["decision"] == "use_text" and "<!-- transcribed-from: assets/mean_formula.png -->" in final_md
    checks["long_table_keeps_picture"] = tc["swaps"][1]["decision"] == "keep_picture" and "mean_copy.png#right-30" in final_md
    checks["picture_file_kept"] = (sit7 / "assets" / "mean_formula.png").exists()

    # 9. Blank screenshot margins are cropped; content keeps its printed size; solid images are left alone
    trim_dir = sit7 / "trim"
    (trim_dir / "assets").mkdir(parents=True, exist_ok=True)
    rows = [bytes(b"\xff" * 3 * 100 + (b"\x20" * 3 * 200 if 40 <= y < 120 else b"\xff" * 3 * 200) + b"\xff" * 3 * 100)
            for y in range(200)]
    import image_trim
    image_trim.write_png(trim_dir / "assets" / "shot.png", {"width": 400, "height": 200, "depth": 8, "color_type": 2,
                                                              "pixel_bytes": 3, "rows": rows, "extra": []}, (0, 0, 400, 200))
    write_synthetic_png(trim_dir / "assets" / "solid.png", 200, 100)
    (trim_dir / "draft.md").write_text("![](assets/shot.png#right-40) ***Chart***: text beside it\n"
                                       "![](assets/solid.png#right-30) solid grey\n", encoding="utf-8")
    tr = engine.trim_images(trim_dir / "draft.md", apply=True, pad_px=0)
    trimmed_md = (trim_dir / "draft.md").read_text(encoding="utf-8")
    checks["trim_crops_margins"] = engine.get_image_dimensions(trim_dir / "assets" / "shot.png") == (200, 80)
    checks["trim_keeps_content_size"] = "shot.png#right-20)" in trimmed_md and "solid.png#right-30)" in trimmed_md
    checks["trim_keeps_original"] = (trim_dir / "assets" / "_untrimmed" / "shot.png").exists() and tr["lines_saved"] >= 0

    failed = [k for k, v in checks.items() if not v]
    print(f"  [Review Checks]   {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    return {"situation": "Situation 7: Formulas, AI Notes, Order & Redundancy Review", "passed": not failed,
            "checks": {k: bool(v) for k, v in checks.items()}}


def test_situation_8_restyle_and_style_profile(work_root: Path) -> dict:
    """
    SITUATION 8: highlight-only edit of a finished sheet (restyle-docx) and user colour overrides (style.json).
    Mirrors a real request: "fewer orange, cancel all blue underline, n.n titles dark blue 156082 bold".
    Fully self-contained.
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 8: Restyle a Finished Sheet & Style Profile")
    print("=" * 72)
    sit8 = work_root / "situation8_restyle"
    sit8.mkdir(parents=True, exist_ok=True)
    checks = {}
    W = engine.NS["w"]

    draft = sit8 / "draft.md"
    lines = ["# 1. Regression", "__1.1 OLS & BLUE__"]
    for i in range(6):
        lines.append(f"***WHY {i}***: ++minimum variance++ among ++linear unbiased++ estimators; "
                     f"Unbiased = ++E(b++|++X)=β++ and ++OLS is BLUE++ case {i}.")
    lines.append("__1.2 Inference__")
    lines.append("***Spurious Regression***: two ++unrelated I(1)++ series look related.")
    draft.write_text("\n".join(lines) + "\n", encoding="utf-8")
    engine.load_style_profile(None)
    src = sit8 / "sheet.docx"
    engine.compile_draft_to_docx(draft, src, engine.DEFAULT_TEMPLATE, lang="en", target_pages=1)
    before = engine.verify_docx(src)
    checks["over_highlighting_warned"] = not before["checks"]["highlighting_selective"]

    style = sit8 / "style.json"
    style.write_text(json.dumps({"heading": {"color": "#156082"}}), encoding="utf-8")
    engine.load_style_profile(style)
    spec = {"clear": [{"role": "key_phrase"}, {"role": "concept"}],
            "headings": [{"pattern": r"^\d+\.\d+\s"}],
            "mark": [{"text": "Spurious Regression", "role": "concept"},
                     {"text": "E(b|X)=β", "role": "key_phrase", "in": "case 2"},
                     {"text": "no such phrase", "role": "concept"}]}
    out = sit8 / "sheet_restyled.docx"
    res = engine.restyle_docx(src, out, spec)
    after = engine.verify_docx(out)
    root = ET.fromstring(zipfile.ZipFile(out).read("word/document.xml"))
    paras = [p for p in root.iter(f"{{{W}}}p") if engine._text_runs(p)]
    texts = ["".join(t for _, t in engine._text_runs(p)) for p in paras]
    src_root = ET.fromstring(zipfile.ZipFile(src).read("word/document.xml"))
    src_texts = ["".join(t for _, t in engine._text_runs(p)) for p in src_root.iter(f"{{{W}}}p") if engine._text_runs(p)]

    def fmt_of(text_pred):
        return [engine._run_format(r) for p in paras for r, t in engine._text_runs(p) if text_pred(t)]
    checks["text_unchanged"] = texts == src_texts
    checks["titles_dark_blue_bold"] = all(f["color"] == "156082" and f["bold"]
                                          for f in fmt_of(lambda t: re.match(r"1\.\d ", t)))
    checks["generic_orange_cleared_to_black_bold"] = all(f["color"] == "000000" and f["bold"]
                                                         for f in fmt_of(lambda t: t.startswith("WHY")))
    case2 = next(p for p, t in zip(paras, texts) if "case 2" in t)
    marked = [(t, engine._run_format(r)) for r, t in engine._text_runs(case2) if engine._run_format(r)["underline"]]
    checks["phrase_across_runs_fully_marked"] = "".join(t for t, _ in marked) == "E(b|X)=β"
    checks["unmatched_reported"] = len(res["unmatched"]) == 1
    checks["selective_after_restyle"] = after["checks"]["highlighting_selective"] and after["all_passed"]
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
        checks["other_parts_untouched"] = all(a.read(n) == b.read(n) for n in a.namelist() if n != "word/document.xml")
        checks["no_renamed_prefixes"] = not re.search(r"<ns\d+:", b.read("word/document.xml").decode("utf-8"))
    try:
        engine.restyle_docx(src, src, spec)
        checks["never_overwrites_input"] = False
    except SystemExit:
        checks["never_overwrites_input"] = True

    # Title colour reused as inline bold in body text is flagged (titles stop standing out)
    look = sit8 / "title_look.docx"
    engine.restyle_docx(out, look, {"mark": [{"text": "minimum variance", "role": "heading", "all": True}]})
    checks["title_colour_in_body_warned"] = any("Title colour" in w for w in engine.verify_docx(look)["highlight"]["warnings"])

    # style.json overrides at build time: ## headers in the user's colour, ++...++ turned off
    style.write_text(json.dumps({"heading": {"color": "156082"}, "key_phrase": "off"}), encoding="utf-8")
    engine.load_style_profile(style)
    built = sit8 / "styled_build.docx"
    engine.compile_draft_to_docx(draft, built, engine.DEFAULT_TEMPLATE, lang="en", target_pages=1)
    broot = ET.fromstring(zipfile.ZipFile(built).read("word/document.xml"))
    checks["build_profile_no_underline"] = not broot.findall(".//w:u", engine.NS)
    engine.load_style_profile(None)
    (sit8 / "d2").mkdir(exist_ok=True)
    (sit8 / "d2" / "draft.md").write_text("## 2.1 Topic\nBody.\n", encoding="utf-8")
    (sit8 / "d2" / "style.json").write_text(json.dumps({"heading": {"color": "156082"}}), encoding="utf-8")
    engine.load_style_profile(sit8 / "d2" / "style.json")
    engine.compile_draft_to_docx(sit8 / "d2" / "draft.md", sit8 / "d2.docx", engine.DEFAULT_TEMPLATE, lang="en")
    d2 = ET.fromstring(zipfile.ZipFile(sit8 / "d2.docx").read("word/document.xml"))
    checks["build_profile_heading_colour"] = "156082" in {c.attrib.get(f"{{{W}}}val") for c in d2.iter(f"{{{W}}}color")}
    engine.load_style_profile(None)

    # Highlight markers must not change the detected language (mixed CN/EN just above the 8% CJK line)
    # (9.4% CJK printed; counting the markers too would give 7.8% and flip it to the English preset)
    mixed = "".join(f"Model {i}: 残差序列相关检验 serial correlation, auxiliary regression, lagged terms in OLS fit.\n"
                    for i in range(12))
    marked = re.sub(r"(auxiliary regression|serial correlation|lagged terms)", r"++\1++", mixed)
    marked = re.sub(r"Model (\d+)", r"***Model \1***", marked)
    checks["language_ignores_markers"] = engine.detect_language(mixed) == engine.detect_language(marked) == "zh"

    # verify sizes its estimate from the file's real font / line pitch, not from the build preset
    geom = engine.docx_text_geometry(src)
    checks["geometry_read_from_built_file"] = geom["sz_half_pt"] == 12 and geom["line_dxa"] == 140
    big = sit8 / "bigger_font.docx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(big, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data = data.replace(b'w:val="12"', b'w:val="16"').replace(b'w:line="140"', b'w:line="190"')
            zout.writestr(item, data)
    g_big = engine.docx_text_geometry(big)
    small_pages = engine.verify_docx(src)["metrics"]["estimated_pages"]
    big_pages = engine.verify_docx(big)["metrics"]["estimated_pages"]
    checks["geometry_bigger_font_more_pages"] = g_big["sz_half_pt"] == 16 and g_big["line_dxa"] == 190 \
        and big_pages > small_pages * 1.3

    failed = [k for k, v in checks.items() if not v]
    print(f"  [Restyle Checks]  {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    return {"situation": "Situation 8: Restyle a Finished Sheet & Style Profile", "passed": not failed,
            "checks": {k: bool(v) for k, v in checks.items()}}


def write_drawn_png(path: Path, width: int, height: int, rects: list):
    """White RGB PNG with black filled rectangles (x0, y0, x1, y1): glyph-like blocks, lines and bars, so the
    picture tests need no font library."""
    rows = [bytearray(b"\xff" * (width * 3)) for _ in range(height)]
    for x0, y0, x1, y1 in rects:
        for y in range(max(0, y0), min(height, y1)):
            rows[y][max(0, x0) * 3:min(width, x1) * 3] = b"\x00" * (3 * (min(width, x1) - max(0, x0)))
    raw = b"".join(b"\x00" + bytes(r) for r in rows)

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def glyph_line(x: int, y: int, h: int, words: int, letters: int = 5) -> list:
    """Rectangles that look like one line of text: outlined letter boxes h px tall, 1 px apart, words 0.4h apart."""
    rects, w, stroke = [], max(3, int(0.6 * h)), max(1, h // 8)
    for _ in range(words):
        for _ in range(letters):
            rects += [(x, y, x + w, y + stroke), (x, y + h - stroke, x + w, y + h),
                      (x, y, x + stroke, y + h), (x + w - stroke, y, x + w, y + h)]
            x += w + 2
        x += int(0.4 * h)
    return rects


def test_situation_9_picture_readability(work_root: Path) -> dict:
    """
    SITUATION 9: text inside pictures is measured, pictures are flagged by the five criteria, resized to the
    narrowest readable width, split into a drawing + typed title/caption, and a formula picture is compared with
    its typed version at a readable size. Fully self-contained (pictures are drawn, no font library).
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 9: Picture Readability, Resize & Split")
    print("=" * 72)
    import image_text
    d = work_root / "situation9_pictures"
    (d / "assets").mkdir(parents=True, exist_ok=True)
    checks = {}

    # A text-only picture: 3 lines of 12 px text on 400 px (readable only at ~78% of a column)
    write_drawn_png(d / "assets" / "notes.png", 400, 100, sum((glyph_line(10, 10 + i * 28, 12, 6) for i in range(3)), []))
    a = image_text.analyze(d / "assets" / "notes.png")
    checks["measures_text_height"] = a["kind_guess"] == "text_only" and abs(a["basis_text_px"] - 12) <= 1
    checks["agent_override_wins"] = image_text.analyze(d / "assets" / "notes.png", text_px=20)["basis_text_px"] == 20

    # Large text on a full-width picture (criterion 5) and a chart with a title and a caption (criterion 2)
    write_drawn_png(d / "assets" / "big.png", 160, 90, glyph_line(10, 10, 20, 1, 4) + glyph_line(10, 50, 20, 1, 4))
    chart = [(40, 60, 42, 260), (40, 258, 580, 260)]                     # axes
    chart += [(60 + 50 * i, 258 - 15 * i, 90 + 50 * i, 258) for i in range(10)]  # bars
    for i in range(10):
        chart += glyph_line(62 + 50 * i, 266, 10, 1, 2)                    # tick labels, far apart
    chart += glyph_line(150, 10, 16, 3)                                    # title, set off by space
    chart += glyph_line(40, 312, 11, 6)                                    # caption, set off by space
    write_drawn_png(d / "assets" / "chart.png", 600, 340, chart)
    ca = image_text.analyze(d / "assets" / "chart.png")
    where = [b["where"] for b in ca["separable_text"]]
    checks["finds_title_and_caption"] = where == ["top", "bottom", "graphic"]
    graphic_box = ca["separable_text"][-1]["box"] if ca["separable_text"] else [0, 0, 0, 0]
    checks["tick_labels_stay_with_chart"] = graphic_box[3] > 276

    draft = d / "draft.md"
    draft.write_text("# Testing\n***Test***: reject when p is small. ![](assets/notes.png#right-30)\n"
                     "# Shapes\n![](assets/big.png#full) Big labels: " + "this paragraph wraps beside a smaller picture. " * 8 + "\n"
                     "# Demand\n![](assets/chart.png#full) ***Demand***: falls with price.\n", encoding="utf-8")
    ic = engine.image_check(draft)
    by = {e["image"]: e for e in ic["images"]}
    n, b, c = by["assets/notes.png"], by["assets/big.png"], by["assets/chart.png"]
    expected_pt = (12 / image_text.INK_HEIGHT_PER_EM) * (engine.COL_W_EMU * 0.30 / engine.EMU_PER_PT) / 400
    checks["printed_size_formula"] = abs(n["printed_text_pt"] - expected_pt) < 0.05
    checks["flag_mostly_text_and_unreadable"] = "1_mostly_text" in n["flags"] and "3_unreadable" in n["flags"]
    checks["flag_bigger_than_needed"] = "5_bigger_than_needed" in b["flags"] and b["lines_change_if_resized"] <= -1
    checks["flag_separable_text"] = "2_separable_text" in c["flags"]
    checks["flagged_list"] = set(ic["flagged_images"]) == {"assets/notes.png", "assets/big.png", "assets/chart.png"}

    engine.image_check(draft, apply=True, only=["notes.png", "big.png"])
    after = {e["image"]: e for e in engine.image_check(draft)["images"]}
    floor = engine.READABLE_FLOOR_PT["en"]
    checks["resize_reaches_floor"] = (floor <= after["assets/notes.png"]["printed_text_pt"] <= floor * 1.15
                                      and floor <= after["assets/big.png"]["printed_text_pt"] <= floor * 1.15)
    checks["resize_backup_kept"] = (d / "draft.pre-image-check.md").exists()

    # Split: title before the drawing, caption after it, the drawing as a new picture file
    boxes = {b["where"]: b["box"] for b in ca["separable_text"]}
    spec = [{"image": "assets/chart.png", "pieces": [{"box": boxes["top"], "text": "***Demand vs Price***"},
                                                     {"box": boxes["graphic"], "size": "same"},
                                                     {"box": boxes["bottom"], "text": "Fig 1: demand falls."}]}]
    sp = engine.split_image(draft, spec, apply=True)
    md = draft.read_text(encoding="utf-8").splitlines()
    i_title = next(i for i, l in enumerate(md) if "Demand vs Price" in l)
    i_pic = next(i for i, l in enumerate(md) if "chart__part2.png" in l)
    i_cap = next(i for i, l in enumerate(md) if "Fig 1" in l)
    checks["split_order_title_pic_caption"] = i_title < i_pic < i_cap
    checks["split_files_and_marker"] = ((d / "assets" / "chart__part2.png").exists() and (d / "assets" / "chart.png").exists()
                                        and any("split-from: assets/chart.png" in l for l in md) and sp["applied"])
    blocked = engine.split_image(draft, [{"image": "assets/big.png", "pieces": [{"box": [0, 0, 160, 40], "text": "WORD"}],
                                          "uncertain": ["first letter W or V"]}], apply=True)
    checks["split_uncertain_blocked"] = blocked["splits"][0]["blocked_until_user_confirms"] and not blocked["applied"]

    # Typed vs picture: an unreadable formula picture is compared with the picture at a readable size
    write_drawn_png(d / "assets" / "f.png", 500, 60, glyph_line(10, 20, 14, 4))
    d2 = d / "t"
    (d2 / "assets").mkdir(parents=True, exist_ok=True)
    shutil.copy2(d / "assets" / "f.png", d2 / "assets" / "f.png")
    (d2 / "draft.md").write_text("# F\n![](assets/f.png#right-20) ***z***: standard score.\n", encoding="utf-8")
    tc = engine.transcribe_check(d2 / "draft.md", [{"image": "assets/f.png", "text": "$z = (x-\\mu)/\\sigma$",
                                                    "uncertain": ["sigma or s"]}], apply=True)
    sw = tc["swaps"][0]
    checks["transcribe_compares_readable_picture"] = sw["picture_text_pt_now"] < floor and sw["decision"] in ("use_text", "ask_user") \
        and ("lines_with_readable_picture" in sw or "cannot be readable" in sw["reason"])
    checks["transcribe_uncertain_not_applied"] = sw["needs_user_check"] and not tc["applied"]

    # A figure the agent drew itself: 600 px saved at 600 dpi = drawn 72 pt wide with 6 pt labels. Placed at 20%
    # of the column (38.5 pt) every label shrinks to 6 x 38.5 / 72 = 3.2 pt, below the 4.5 pt floor.
    def with_dpi(path: Path, dpi: int):
        data = path.read_bytes()
        ppm = int(round(dpi / 0.0254))
        body = b"pHYs" + struct.pack(">IIB", ppm, ppm, 1)
        chunk = struct.pack(">I", 9) + body + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)
        path.write_bytes(data[:33] + chunk + data[33:])
    d3 = d / "drawn"
    (d3 / "assets").mkdir(parents=True, exist_ok=True)
    write_drawn_png(d3 / "assets" / "fig.png", 600, 300, chart[:12])
    with_dpi(d3 / "assets" / "fig.png", 600)
    write_drawn_png(d3 / "assets" / "shot.png", 600, 300, chart[:12])
    with_dpi(d3 / "assets" / "shot.png", 144)
    checks["drawn_width_from_dpi"] = abs(engine.png_drawn_width_pt(d3 / "assets" / "fig.png") - 72.0) < 0.5 \
        and engine.png_drawn_width_pt(d3 / "assets" / "shot.png") is None
    (d3 / "draft.md").write_text("# F\n![](assets/fig.png#right-20) Text beside the figure.\n"
                                 "# S\n![](assets/shot.png#right-20) Text beside the screenshot.\n", encoding="utf-8")
    plain = {e["image"]: e for e in engine.image_check(d3 / "draft.md")["images"]}
    checks["drawn_note_when_placed_narrower"] = "placed" in (plain["assets/fig.png"].get("drawn_note") or "") \
        and not plain["assets/shot.png"].get("drawn_note")
    ic3 = engine.image_check(d3 / "draft.md", {"fig.png": {"drawn_font_pt": 6}})
    fig = next(e for e in ic3["images"] if e["image"] == "assets/fig.png")
    checks["drawn_font_sets_printed_size"] = abs(fig["printed_text_pt"] - 6 * fig["printed_width_pt"] / 72.0) < 0.05 \
        and "3_unreadable" in fig["flags"] and abs(fig["readable_width_pt"] - 72 * 4.5 / 6 * 1.05) < 0.5 \
        and fig["measured_by"].startswith("agent: drawn with 6")
    rv = engine.picture_review_page(d3 / "draft.md", ic3)
    page = Path(rv["review_page"]).read_text(encoding="utf-8")
    checks["review_page_numbers_flagged_first"] = len(rv["numbered"]) == 2 and rv["numbered"][0]["flagged"] \
        and page.count('class="card') == 2 and 'src="../assets/fig.png"' in page and "as printed" in page

    failed = [k for k, v in checks.items() if not v]
    print(f"  [Picture Checks]  {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    return {"situation": "Situation 9: Picture Readability, Resize & Split", "passed": not failed,
            "checks": {k: bool(v) for k, v in checks.items()}}


def test_situation_10_question_gate(work_root: Path) -> dict:
    """
    SITUATION 10: the question minimum (agreed formula and worked example: 10 sections, 6 flagged pictures,
    15 abbreviation candidates, 125 lines over, 3 structure findings, 2 doubts -> 24), rejection of vague or
    unanswered questions, per-picture and per-doubt coverage, and build refusing / waived via the CLI.
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 10: Question Gate")
    print("=" * 72)
    d = work_root / "situation10_gate"
    d.mkdir(parents=True, exist_ok=True)
    checks = {}
    draft = d / "draft.md"
    draft.write_text("".join(f"# Lecture {i}\nText {i}.\n" for i in range(1, 11)), encoding="utf-8")
    imgs = [f"assets/p{i}.png" for i in range(6)]
    engine.record_requirements(d, {"structure_checked": True, "estimated": True, "image_check_done": True,
                                   "structure_checks_with_findings": ["order", "repeats", "notes_to_ai"],
                                   "flagged_images": imgs, "abbreviation_candidates": 15, "overflow_lines": 125,
                                   "doubts": ["assets/p0.png: sigma or delta", "assets/p3.png: 0.031 or 0.081"]})
    req = engine.question_requirements(d, draft)
    checks["worked_example_24"] = req["per_part"] == {"A": 3, "B": 3, "C": 6, "D": 10, "E": 2} and req["total"] == 24
    engine.record_requirements(d, {"overflow_lines": 10})
    checks["ledger_never_shrinks"] = engine.question_requirements(d, draft)["per_part"]["D"] == 10

    small = d / "small"
    small.mkdir()
    (small / "draft.md").write_text("# A\nx\n# B\ny\n# C\nz\n", encoding="utf-8")
    engine.record_requirements(small, {"structure_checked": True, "estimated": True})
    checks["small_sheet_floor_8"] = engine.question_requirements(small, small / "draft.md")["total"] == 8

    def ask(part, q, ans=None, about=None):
        qid = engine.log_question(d, part, q, about)["logged"]["id"]
        if ans is not None:
            engine.log_question(d, qid=qid, answer=ans)
    ask("A", "Is this OK?", "yes")
    ask("A", "Here is the new section order. Does this look good?", "yes")
    ask("A", "Sections run Lecture 10 to 1: reorder to 1 to 10, or keep the review order?")
    ask("C", "Picture p0 prints at 2.8 pt: type it out, enlarge to 70%, or drop it?", "type it", about=None)
    g = engine.question_gate(d, draft)
    reasons = " ".join(r["reason"] for r in g["rejected_questions"])
    checks["rejects_vague_and_unanswered"] = ("not a specific question" in reasons and "rubber-stamp" in reasons
                                              and "no answer" in reasons and g["status"] == "refused")
    checks["picture_needs_about"] = any("Flagged pictures with no answered question" in x for x in g["shortfall"])

    for i, q in enumerate(["Sections run Lecture 10 to 1: reorder to 1 to 10, or keep the review order?",
                           "Lecture 3 and 7 both define the CLT: keep the Lecture 3 wording, or merge both?",
                           "Your note on Lecture 5 says 'fix the typo': which formula has the typo?"]):
        ask("A", q, f"answer {i}")
    for i in range(3):
        ask("B", f"Batch {i + 1} rewrite: keep the shorter wording, and 'CLT' orange or black bold?", "keep, orange")
    for img in imgs:
        ask("C", f"Picture {img} prints at 3 pt: type it, enlarge it, or crop it?", "type it", about=img)
    for i in range(10):
        ask("D", f"Budget question {i + 1}: keep or cut block {i + 1} (about 20 lines)?", "cut")
    ask("E", "In p0, is the symbol sigma or delta?", "sigma", about="assets/p0.png")
    g = engine.question_gate(d, draft)
    checks["doubt_needs_its_own_question"] = (not g["passed"]
                                              and any("assets/p3.png: 0.031 or 0.081" in x for x in g["shortfall"]))
    ask("E", "In p3, is the coefficient 0.031 or 0.081?", "0.031", about="assets/p3.png")
    g = engine.question_gate(d, draft)
    checks["gate_passes_when_complete"] = g["passed"] and g["status"] == "passed" and g["answered_total"] >= 24

    # CLI: build refuses (exit 2) without answers and builds with the user's waiver
    cli = d / "cli"
    cli.mkdir()
    (cli / "draft.md").write_text("# A\nText.\n", encoding="utf-8")
    run = lambda *a: subprocess.run([sys.executable, str(BUILD_SCRIPT), *a], capture_output=True, text=True)
    r1 = run("build", str(cli / "draft.md"), "-o", str(cli / "x.docx"))
    checks["cli_build_refused"] = r1.returncode == 2 and '"build_refused": true' in r1.stdout and not (cli / "x.docx").exists()
    # A waiver must name the part(s) it covers; "don't ask me, just build" can not switch the whole gate off
    r2 = run("build", str(cli / "draft.md"), "-o", str(cli / "x.docx"), "--waive-questions", "don't ask me, just build")
    checks["cli_whole_gate_waiver_refused"] = r2.returncode == 2 and "--waive-part" in r2.stdout \
        and not (cli / "x.docx").exists()
    r3 = run("build", str(cli / "draft.md"), "-o", str(cli / "x.docx"), "--waive-questions", "don't ask me",
             *[a for p in "ABCDE" for a in ("--waive-part", p)])
    checks["waiving_every_part_keeps_floor_8"] = r3.returncode == 2 and "needs 8" in r3.stdout

    # Scoped waiver: "ask less about pictures" waives Part C only; every other part is still enforced
    w = d / "waive_pictures"
    w.mkdir()
    (w / "draft.md").write_text(draft.read_text(encoding="utf-8"), encoding="utf-8")
    engine.record_requirements(w, json.loads((d / engine.REQUIREMENTS_FILE).read_text(encoding="utf-8")))
    log = json.loads((d / engine.QUESTIONS_FILE).read_text(encoding="utf-8"))
    log["questions"] = [q for q in log["questions"] if q["part"] != "C"]
    (w / engine.QUESTIONS_FILE).write_text(json.dumps(log), encoding="utf-8")
    checks["pictures_unasked_refused"] = not engine.question_gate(w, w / "draft.md")["passed"]
    rw = run("build", str(w / "draft.md"), "-o", str(w / "x.docx"), "--waive-questions",
             "Ask less questions about how to tackle image", "--waive-part", "C")
    gate_w = engine.question_gate(w, w / "draft.md")
    checks["cli_build_waives_part_c_only"] = rw.returncode == 0 and (w / "x.docx").exists() \
        and gate_w["status"] == "passed_with_waiver" and gate_w["waived_parts"] == ["C"]
    log = json.loads((w / engine.QUESTIONS_FILE).read_text(encoding="utf-8"))
    log["questions"] = [q for q in log["questions"] if q["part"] != "B"]
    (w / engine.QUESTIONS_FILE).write_text(json.dumps(log), encoding="utf-8")
    checks["other_parts_still_enforced"] = any(x.startswith("Part B") for x in
                                               engine.question_gate(w, w / "draft.md")["shortfall"])
    # An old whole-gate waiver ({"waiver": {...}} with no parts) now counts for Part C only
    log.pop("waivers")
    log["waiver"] = {"user_quote": "old", "at": "2026-11-02T00:00:00"}
    (w / engine.QUESTIONS_FILE).write_text(json.dumps(log), encoding="utf-8")
    g_old = engine.question_gate(w, w / "draft.md")
    checks["old_waiver_counts_for_c_only"] = g_old["waived_parts"] == ["C"] and not g_old["passed"]

    # One review-page question about several pictures counts once for each picture it showed; a vague
    # --about ("png") covers none
    rv_dir = d / "review_page"
    rv_dir.mkdir()
    (rv_dir / "draft.md").write_text(draft.read_text(encoding="utf-8"), encoding="utf-8")
    engine.record_requirements(rv_dir, json.loads((d / engine.REQUIREMENTS_FILE).read_text(encoding="utf-8")))
    qv = engine.log_question(rv_dir, "C", "Pictures 1-6 are on the review page: which numbers should change?",
                             "png")["logged"]["id"]
    engine.log_question(rv_dir, qid=qv, answer="none")
    checks["vague_about_covers_nothing"] = engine.question_gate(rv_dir, rv_dir / "draft.md")["answered"]["C"] == 1
    qb = engine.log_question(rv_dir, "C", "On the review page (pictures 1-6), which numbers do you want changed?",
                             ",".join(imgs))["logged"]["id"]
    engine.log_question(rv_dir, qid=qb, answer="3 bigger, the rest fine")
    g_rv = engine.question_gate(rv_dir, rv_dir / "draft.md")
    checks["review_question_covers_each_picture"] = g_rv["answered"]["C"] == 7 \
        and not any("Flagged pictures" in x for x in g_rv["shortfall"])

    failed = [k for k, v in checks.items() if not v]
    print(f"  [Gate Checks]     {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    return {"situation": "Situation 10: Question Gate", "passed": not failed, "checks": {k: bool(v) for k, v in checks.items()}}


def write_located_docx(path: Path, png_path: Path):
    """A small Word file as Word saves it: a rendered page break before "Topic B", a picture and a table."""
    W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' \
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' \
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' \
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    def para(text, style=""):
        ppr = '<w:pPr><w:pStyle w:val="%s"/></w:pPr>' % style if style else ""
        return f'<w:p>{ppr}<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'
    body = (para("Topic A", "Heading1") + para("Alpha paragraph about inventory turns and safety stock levels.")
            + '<w:p><w:r><w:lastRenderedPageBreak/><w:t>Topic B</w:t></w:r></w:p>'.replace("<w:p>", '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>', 1)
            + para("Beta paragraph explaining the bullwhip effect in long supply chains.")
            + '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="1200000"/><a:graphic><a:graphicData>'
              '<a:blip r:embed="rId9"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
            + '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
              '<w:tr><w:tc><w:p><w:r><w:t>Term</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Meaning</w:t></w:r></w:p></w:tc></w:tr>'
              '<w:tr><w:tc><w:p><w:r><w:t>EOQ</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Economic order quantity</w:t></w:r></w:p></w:tc></w:tr>'
              '</w:tbl>')
    rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="media/image1.png"/></Relationships>')
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("word/document.xml", f'<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>')
        z.writestr("word/_rels/document.xml.rels", rels)
        z.write(png_path, "word/media/image1.png")


def test_situation_11_locate(work_root: Path) -> dict:
    """
    SITUATION 11: questions point the user to the spot in their own files. extract-docx / ingest-folder write
    source_map.json; `locate` gives the source page, heading, a Cmd+F phrase, the table row, the picture number or
    original screenshot name, and a red-boxed copy + close-up of a region inside a picture.
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 11: Locate for Questions")
    print("=" * 72)
    d = work_root / "situation11_locate"
    d.mkdir(parents=True, exist_ok=True)
    checks = {}
    png = d / "chart.png"
    write_drawn_png(png, 200, 100, [(150, 70, 190, 90)])
    write_located_docx(d / "notes.docx", png)
    work = d / "work"
    engine.extract_docx_to_draft(d / "notes.docx", work)
    draft = work / "draft.md"

    beta = engine.locate(draft, text="bullwhip effect")
    checks["page_from_rendered_break"] = beta["source"] and beta["source"]["page"] == 2 and beta["source"]["pages_known"]
    checks["heading_and_phrase"] = beta["source"]["heading"] == "Topic B" and \
        beta["source"]["search_for"] == "Beta paragraph explaining the bullwhip" and "page 2" in beta["say"]
    alpha = engine.locate(draft, text="safety stock")
    checks["page_1_before_break"] = alpha["source"]["page"] == 1 and alpha["source"]["heading"] == "Topic A"
    row = engine.locate(draft, text="Economic order quantity")
    checks["table_row_one_cell_phrase"] = row["source"]["table"] == 1 and row["source"]["row"] == 2 and \
        row["source"]["search_for"] == "EOQ"
    pic = engine.locate(draft, image="assets/image1.png", box=[150, 70, 190, 90])
    p = pic["picture"]
    checks["picture_number_and_page"] = p["picture_no"] == 1 and p["page"] == 2 and "Picture 1 of notes.docx" in pic["say"]
    checks["region_words"] = p["region"].startswith("bottom-right")
    import image_trim as _it
    marked = _it.read_png(Path(p["marked_picture"]))
    zoom = _it.read_png(Path(p["zoom"]))
    checks["marked_copy_has_red_box"] = marked["rows"][68][160 * 3:160 * 3 + 3] == b"\xe0\x10\x10" and \
        (marked["width"], marked["height"]) == (200, 100) and zoom["width"] < 200
    checks["original_untouched"] = _it.read_png(work / "assets" / "image1.png")["rows"][68][160 * 3:160 * 3 + 3] == b"\xff\xff\xff"

    # Loose screenshots: the user knows them by their own file names
    loose = d / "loose"
    loose.mkdir()
    write_drawn_png(loose / "Screenshot 2026-10-22 at 10.15 (1).png", 80, 40, [(5, 5, 30, 20)])
    (d / "text.md").write_text("# Forecasting\nMoving averages smooth noise.\n", encoding="utf-8")
    work2 = d / "work2"
    engine.ingest_folder_to_draft(d / "text.md", loose, work2)
    with open(work2 / "draft.md", "a", encoding="utf-8") as f:
        f.write("![](assets/Screenshot_2026-10-22_at_10.15_1.png#right-38)\n")
    shot = engine.locate(work2 / "draft.md", image="assets/Screenshot_2026-10-22_at_10.15_1.png")
    checks["original_screenshot_name"] = shot["picture"]["original"] == "Screenshot 2026-10-22 at 10.15 (1).png" and \
        "Screenshot 2026-10-22 at 10.15 (1).png" in shot["say"]
    txt = engine.locate(work2 / "draft.md", text="Moving averages")
    checks["text_source_line"] = txt["source"]["line"] == 2 and txt["source"]["heading"] == "Forecasting"

    # log-question warns when a question does not say where to look
    vague = engine.log_question(work2, part="A", question="Should the two definitions be merged into one?")
    placed = engine.log_question(work2, part="A", question='In notes.docx page 2 under "Topic B": merge the two definitions?')
    checks["warns_without_location"] = "warning" in vague and "warning" not in placed

    failed = [k for k, v in checks.items() if not v]
    print(f"  [Locate Checks]   {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    return {"situation": "Situation 11: Locate for Questions", "passed": not failed, "checks": {k: bool(v) for k, v in checks.items()}}


def test_situation_12_table_fit(work_root: Path) -> dict:
    """
    SITUATION 12: table column widths. Widths copied from a rough document are rescaled to the column; table-fit
    finds the widths with the fewest lines, applies them as a table-cols comment without touching any text,
    and lists rows that a few characters less would make one line shorter (for the user to decide).
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 12: Table Column Widths & Wording Hints")
    print("=" * 72)
    d = work_root / "situation12_table_fit"
    d.mkdir(parents=True, exist_ok=True)
    checks = {}
    en = engine.PRESETS["en"]
    checks["rough_widths_rescaled"] = engine.compute_table_col_widths([["a", "b"]], [6000, 3000]) == [2560, 1280]
    checks["sheet_widths_kept"] = engine.compute_table_col_widths([["a", "b"]], [1075, 2765]) == [1075, 2765]
    # Word wrap: a word never splits across lines while it fits; a 2-line paragraph per <br> part is counted
    cap = engine._cell_capacity(3840, en)
    checks["wrap_word_by_word"] = engine._wrapped_lines("a " * int(cap // 2), cap, "en") == 1 and \
        engine._wrapped_lines("word " * int(cap // 4), cap, "en") == 2
    checks["br_parts_are_paragraphs"] = engine.table_cell_lines("x<br>y<br>z", 1500, en, "en") == 3

    table = ("# Inventory\n<!-- table-cols: 6000,3000 -->\n| Term | Meaning |\n| --- | --- |\n"
             "| EOQ | Economic order quantity: the order size that minimises holding plus ordering cost per year |\n"
             "| ROP | Reorder point = demand during lead time + safety stock |\n"
             "| Safety stock | Extra units held to cover demand and lead time uncertainty |\n")
    draft = d / "draft.md"
    draft.write_text(table, encoding="utf-8")
    before = engine.estimate_markdown_lines(table, d, "en", 1)
    checks["estimate_reports_saving"] = before["table_fit_savings"] and before["table_fit_savings"][0]["lines_saved"] >= 5
    rep = engine.table_fit(draft)
    t = rep["tables"][0]
    # 4 rows (header + 3) of 0.5 pt borders: 5 x 0.5 / 7 = 0.36 lines on top of the text lines
    border = round(5 * engine.TABLE_BORDER_PT / 7.0, 2)
    checks["fit_saves_lines"] = abs(t["lines_now"] - (11 + border)) <= 0.05 and abs(t["lines_best"] - (5 + border)) <= 0.05 and t["widths_best"][0] < t["widths_best"][1]
    checks["fit_widths_sum_to_column"] = sum(t["widths_best"]) == engine.TABLE_TOTAL_W_DXA
    checks["no_word_broken"] = all(engine._wrapped_lines(w, engine._cell_capacity(t["widths_best"][0], en), "en") == 1
                                   for w in ("Safety", "stock", "EOQ", "ROP"))
    engine.table_fit(draft, apply=True)
    after_md = draft.read_text(encoding="utf-8")
    checks["apply_rewrites_comment_only"] = f"<!-- table-cols: {','.join(map(str, t['widths_best']))} -->" in after_md and \
        [l for l in after_md.splitlines() if not l.startswith("<!--")] == [l for l in table.splitlines() if not l.startswith("<!--")] \
        and (d / "draft.pre-table-fit.md").exists()
    after = engine.estimate_markdown_lines(after_md, d, "en", 1)
    checks["estimate_drops"] = before["total_lines"] - after["total_lines"] == 6 and not after["table_fit_savings"]
    # The built table carries the same small cell padding the line model assumes (30 dxa each side)
    docx = d / "table.docx"
    engine.compile_draft_to_docx(draft, docx, engine.DEFAULT_TEMPLATE, "en", 1)
    xml = zipfile.ZipFile(docx).read("word/document.xml").decode("utf-8")
    side = engine.TABLE_CELL_SIDE_DXA
    checks["built_table_small_padding"] = engine.TABLE_CELL_MARGIN_DXA == 2 * side and \
        re.search(rf'<w:left w:w="{side}" w:type="dxa" ?/>', xml) is not None and xml.index("<w:tblCellMar>") < xml.index("<w:tblLook")
    # --mono: one build option for black-and-white print; bold/italic/underline kept
    (d / "mono.md").write_text("# Mono\n## Heading:: ***Concept*** and ++key phrase++ text.\n", encoding="utf-8")
    engine.load_style_profile(None, mono=True)
    engine.compile_draft_to_docx(d / "mono.md", d / "mono.docx", engine.DEFAULT_TEMPLATE, "en", 1)
    engine.load_style_profile(None)
    mono_xml = zipfile.ZipFile(d / "mono.docx").read("word/document.xml").decode("utf-8")
    colours = set(re.findall(r'<w:color w:val="([0-9A-Fa-f]{6})"', mono_xml))
    checks["mono_all_black"] = colours <= {"000000"} and "<w:u " in mono_xml and re.search(r"<w:i ?/>", mono_xml) is not None
    # "# Class title" is a banner: white bold on teal in colour, black bold on light grey in mono
    core_xml = zipfile.ZipFile(d / "mono.docx").read("docProps/core.xml").decode("utf-8")
    checks["hidden_credit_in_properties"] = "<dc:description>Made with Exam Cheat Sheet Builder by Jiahe" in core_xml \
        and "Jiahe" not in mono_xml
    checks["mono_class_title_light_band"] = 'w:fill="D9D9D9"' in mono_xml and 'w:fill="3C898A"' not in mono_xml
    engine.compile_draft_to_docx(d / "mono.md", d / "colour.docx", engine.DEFAULT_TEMPLATE, "en", 1)
    colour_xml = zipfile.ZipFile(d / "colour.docx").read("word/document.xml").decode("utf-8")
    title_run = re.search(r"<w:r>(?:(?!</w:r>).)*>Mono</w:t>", colour_xml, re.S).group(0)
    checks["colour_class_title_banner"] = 'w:fill="3C898A"' in title_run and 'w:val="FFFFFF"' in title_run

    # Wording hint: a one-column row a few characters over one line
    over = ("x" * 5 + " ") * int(cap // 6) + "tail end"
    hints = engine.table_wording_hints([[over]], [3840], en, "en")
    checks["wording_hint_few_chars"] = len(hints) == 1 and hints[0]["cut_chars"] <= 15 and hints[0]["lines"] == 2
    # Build uses the same widths the estimate used
    out = d / "t.docx"
    engine.compile_draft_to_docx(draft, out, engine.DEFAULT_TEMPLATE, "en", 1)
    with zipfile.ZipFile(out) as z:
        grid = re.findall(r'gridCol w:w="(\d+)"', z.read("word/document.xml").decode("utf-8"))
    checks["build_uses_fit_widths"] = [int(g) for g in grid] == t["widths_best"]

    failed = [k for k, v in checks.items() if not v]
    print(f"  [Table Checks]    {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    return {"situation": "Situation 12: Table Column Widths", "passed": not failed, "checks": {k: bool(v) for k, v in checks.items()}}


def _anchors(docx_path: Path) -> list:
    """[(paragraph text, wrap element, offH EMU, cx EMU)] for every floating picture in a built sheet."""
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
          "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"}
    with zipfile.ZipFile(docx_path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    out = []
    for para in root.iter(f"{{{ns['w']}}}p"):
        for a in para.iter(f"{{{ns['wp']}}}anchor"):
            wrap = next((c.tag.split("}")[1] for c in a if c.tag.split("}")[1].startswith("wrap")), None)
            off = a.find("wp:positionH/wp:posOffset", ns)
            out.append(("".join(t.text or "" for t in para.iter(f"{{{ns['w']}}}t")), wrap,
                        int(off.text) if off is not None else 0, int(a.find("wp:extent", ns).get("cx"))))
    return out


def test_situation_13_picture_gaps_and_pure_text(work_root: Path) -> dict:
    """
    SITUATION 13: blank space around pictures is filled by moving text, never by enlarging pictures; a heading is
    never squeezed beside a picture; a picture leaving a strip too narrow for text gets nothing beside it; a narrow
    picture before a table floats beside the text above it; pure-text pictures are typed without a question.
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 13: Picture Gaps (move text) & Pure-Text Pictures")
    print("=" * 72)
    d = work_root / "situation13_picture_gaps"
    (d / "assets").mkdir(parents=True, exist_ok=True)
    checks = {}
    write_synthetic_png(d / "assets" / "tall.png", 400, 600)     # #right-40: ~6.5 lines tall, 60% strip
    write_synthetic_png(d / "assets" / "wide.png", 1000, 420)    # #full: height cap leaves a ~15% strip
    write_synthetic_png(d / "assets" / "square.png", 600, 600)   # #full: height cap leaves a ~64% strip
    write_synthetic_png(d / "assets" / "strip.png", 900, 200)    # narrow formula strip
    long = lambda tag: f"__{tag}__: " + "relation schema tuple attribute closure dependency " * 3

    # 1. Paragraphs before the picture move beside it until the strip is full; text never leaves its section
    lines = ["# A", long("B1"), long("B2"), "![](assets/tall.png#right-40) Short.", "# B", long("C1")]
    new, moves = engine.auto_fill_picture_gaps(lines, d, "en")
    pic = next(i for i, l in enumerate(new) if "tall.png" in l)
    checks["moves_text_beside_picture"] = bool(moves) and new[pic + 1].startswith(("__B1__", "__B2__"))
    checks["content_unchanged"] = sorted(new) == sorted(lines)
    checks["text_stays_in_section"] = new.index("# B") > pic and new[new.index("# B") + 1].startswith("__C1__")
    checks["picture_size_kept"] = "tall.png#right-40" in new[pic]
    checks["no_gap_left_before_heading"] = not any(g["image"] == "assets/tall.png" and g["stopped_by"] == "heading"
                                                   for g in engine.find_picture_gaps(new, d, "en"))

    # 1b. Chinese text is measured with the Chinese preset and moves the same way
    zh = lambda tag: f"__{tag}__：" + "关系模式中的函数依赖决定了规范化的方向和分解的方法。" * 3
    zlines = ["# 第一讲", zh("甲"), zh("乙"), "![](assets/tall.png#right-40) 短。", "# 第二讲", zh("丙")]
    znew, zmoves = engine.auto_fill_picture_gaps(zlines, d, "zh")
    zpic = next(i for i, l in enumerate(znew) if "tall.png" in l)
    checks["chinese_text_moves"] = bool(zmoves) and znew[zpic + 1].startswith("__甲__") and sorted(znew) == sorted(zlines) \
        and znew[znew.index("# 第二讲") + 1].startswith("__丙__")

    # 2. Nothing to move and a heading follows: nothing beside the picture (heading not squeezed in)
    new2, moves2 = engine.auto_fill_picture_gaps(["# A", "![](assets/tall.png#right-40) Hi.", "# B", "Text."], d, "en")
    checks["heading_never_squeezed"] = "wrapTopAndBottom" in new2[1] and moves2 and "nothing beside" in moves2[0]["action"]

    # 3. After a table blocker, a lead-in ending in ':' stays with its table; the next plain paragraph moves up
    lines3 = ["# A", "![](assets/tall.png#right-40)", "| a | b |", "| --- | --- |", "| 1 | 2 |",
              "Lead-in for the next table:", "| c | d |", "| --- | --- |", "| 3 | 4 |", long("After"), "# B"]
    new3, moves3 = engine.auto_fill_picture_gaps(lines3, d, "en")
    pic3 = next(i for i, l in enumerate(new3) if "tall.png" in l)
    checks["lead_in_stays_with_table"] = new3[pic3 + 1].startswith("__After__") and \
        new3.index("Lead-in for the next table:") + 1 == new3.index("| c | d |")

    # 4. Height cap leaves a strip under 30%: kept size, centred, nothing beside; a wide strip keeps text wrap
    wide = engine.parse_image_tag("![](assets/wide.png#full)", d)
    square = engine.parse_image_tag("![](assets/square.png#full)", d)
    checks["narrow_strip_top_and_bottom"] = wide["wrap"] == "wrapTopAndBottom" and wide["cx"] < engine.COL_W_EMU \
        and wide["offH"] == (engine.COL_W_EMU - wide["cx"]) // 2
    checks["wide_strip_keeps_wrap"] = square["wrap"] == "wrapTight"

    # 5. Built sheet: the narrow-strip picture is written top-and-bottom; a narrow picture right before a table
    #    floats on the right of the paragraph above it
    draft = d / "draft.md"
    draft.write_text("# A\n![](assets/wide.png#full)\n" + long("Text1") + "\n" + long("Lead") +
                     "\n![](assets/strip.png#full)\n| x | y |\n| --- | --- |\n| 1 | 2 |\n", encoding="utf-8")
    out = d / "gaps.docx"
    engine.compile_draft_to_docx(draft, out, engine.DEFAULT_TEMPLATE, "en", 1)
    anchors = _anchors(out)
    checks["docx_top_and_bottom_written"] = any(w == "wrapTopAndBottom" for _, w, _, _ in anchors)
    checks["picture_before_table_beside_text"] = any(t.startswith("Lead") and w == "wrapTight" and off > 0
                                                     for t, w, off, _ in anchors)

    # 6. gap-check --apply writes the moves into draft.md (backup kept, same lines)
    draft.write_text("\n".join(lines) + "\n", encoding="utf-8")
    r = subprocess.run([sys.executable, str(BUILD_SCRIPT), "gap-check", str(draft), "--apply"], capture_output=True, text=True)
    rep = json.loads(r.stdout) if r.returncode == 0 else {}
    after = draft.read_text(encoding="utf-8").splitlines()
    checks["gap_check_apply"] = rep.get("applied") and (d / "draft.pre-gapfill.md").exists() and \
        sorted(after) == sorted(lines) and after != lines

    # 7. Pure-text pictures: typed without a Part C question; an unreadable character is still asked (Part E)
    pt = d / "pure"
    (pt / "assets").mkdir(parents=True)
    write_synthetic_png(pt / "assets" / "t.png", 300, 60)
    write_synthetic_png(pt / "assets" / "u.png", 300, 60)
    (pt / "draft.md").write_text("# A\nNote.\n\n![](assets/t.png#right-35)\n\n![](assets/u.png#right-35)\n", encoding="utf-8")
    engine.record_requirements(pt, {"flagged_images": ["assets/t.png", "assets/u.png"]})
    (pt / "swaps.json").write_text(json.dumps([
        {"image": "assets/t.png", "text": "Power = 1 − β", "pure_text": True},
        {"image": "assets/u.png", "text": "p = 0.031", "pure_text": True, "uncertain": ["0.031 or 0.081"]}]),
        encoding="utf-8")
    r = subprocess.run([sys.executable, str(BUILD_SCRIPT), "transcribe-check", str(pt / "draft.md"),
                        "--swaps-json", str(pt / "swaps.json"), "--apply"], capture_output=True, text=True)
    md = (pt / "draft.md").read_text(encoding="utf-8")
    req = engine.question_requirements(pt, pt / "draft.md")
    checks["pure_text_typed"] = "Power = 1 − β" in md and "transcribed-from: assets/t.png" in md
    checks["pure_text_no_picture_question"] = req["per_part"]["C"] == 1 and "assets/t.png" not in req["flagged_images"]
    checks["pure_text_doubt_still_asked"] = "u.png#right-35" in md and req["per_part"]["E"] == 1

    failed = [k for k, v in checks.items() if not v]
    print(f"  [Gap Checks]      {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    return {"situation": "Situation 13: Picture Gaps & Pure-Text Pictures", "passed": not failed,
            "checks": {k: bool(v) for k, v in checks.items()}}


def _word_documents() -> list:
    """Names of the documents open in Word; asking a closed Word would launch it, so check first."""
    if not engine._word_is_running():
        return []
    out = subprocess.run(["osascript", "-e", 'tell application "Microsoft Word" to get name of documents'],
                         capture_output=True, text=True)
    return sorted(x.strip() for x in out.stdout.strip().split(",") if x.strip() and x.strip() != "missing value")


def test_situation_14_column_fit_in_word(work_root: Path) -> dict:
    """
    SITUATION 14 (opt-in, macOS + Word): column-fit finds a picture that jumped to the next column and moves the
    next paragraph ahead of it; Word measurements never touch the user's open documents.
    """
    print("\n" + "=" * 72)
    print("RUNNING SITUATION 14: Column-Bottom Gaps in Word (column-fit)")
    print("=" * 72)
    if not engine.WORD_APP_PATH.exists():
        return _skipped("Situation 14", ["Microsoft Word"], reason="Word unavailable")
    import random
    d = work_root / "situation14_column_fit"
    (d / "assets").mkdir(parents=True, exist_ok=True)
    write_synthetic_png(d / "assets" / "big.png", 600, 600)
    rnd = random.Random(1)
    words = "relation schema tuple attribute key closure dependency normal form join query index table column value".split()
    para = lambda n: " ".join(rnd.choice(words) for _ in range(n)) + "."
    checks = {}
    best = None
    # Find a filler length that leaves a picture-sized gap at the bottom of column 1
    for n in (18, 19, 20, 21):
        rnd.seed(1)
        lines = ["# Section A"] + [f"__P{i}__: " + para(40) for i in range(n)] + ["![](assets/big.png#full)"] + \
                [f"__After{i}__: " + para(30) for i in range(2)] + [f"__Q{i}__: " + para(40) for i in range(6)]
        draft = d / f"draft{n}.md"
        draft.write_text("\n".join(lines) + "\n", encoding="utf-8")
        docs_before = _word_documents()
        res = engine.column_fit(draft, d / f"out{n}.docx", pages=1, rounds=4)
        checks.setdefault("user_documents_untouched", True)
        checks["user_documents_untouched"] &= _word_documents() == docs_before
        first = res.get("rounds", [{}])[0].get("column_ends", []) if not res.get("error") else []
        if any(g["picture_jumped"] and g["blank_lines"] >= 1.5 for g in first):
            best = (n, res, draft)
            break
    checks["found_column_gap"] = best is not None
    if best:
        n, res, draft = best
        md = draft.read_text(encoding="utf-8")
        checks["moved_text_ahead"] = bool(res["moves"]) and md.index("__After0__") < md.index("big.png")
        last = res["rounds"][-1]["column_ends"]
        checks["gap_filled"] = not any(g["picture_jumped"] == "assets/big.png" and g["blank_lines"] >= 1.5 for g in last)
        checks["backup_kept"] = (d / f"draft{n}.pre-columnfit.md").exists()
    # The page-fit measurement opens its own copy by name too
    if best:
        docs_before = _word_documents()
        render = engine.render_page_fit(d / f"out{best[0]}.docx", 1)
        checks["render_page_fit_works"] = render.get("renderer") == "microsoft_word"
        checks["render_leaves_user_documents"] = _word_documents() == docs_before
    failed = [k for k, v in checks.items() if not v]
    print(f"  [Word Checks]     {len(checks) - len(failed)}/{len(checks)} passed" + (f"; FAILED: {failed}" if failed else ""))
    return {"situation": "Situation 14: Column-Bottom Gaps in Word", "passed": not failed,
            "checks": {k: bool(v) for k, v in checks.items()}}


def _skipped(name: str, missing: list, reason: str = "missing local fixture(s)") -> dict:
    print(f"\n[SKIPPED] {name}: {reason}: {', '.join(str(m) for m in missing)}")
    return {"situation": name, "passed": True, "skipped": True, "reason": reason, "missing": [str(m) for m in missing]}


def test_render_calibration(docx_paths: list) -> dict:
    """Opt-in: compare the line model with Microsoft Word's real layout on reconstructed sheets."""
    print("\n" + "=" * 72)
    print("RUNNING RENDER CALIBRATION: Line Model vs Microsoft Word Layout")
    print("=" * 72)
    rows = []
    for p in docx_paths:
        render = engine.render_page_fit(p, 1)
        if not render.get("renderer"):
            return _skipped("Render calibration", [render.get("reason")], reason="Word unavailable")
        model = engine.verify_docx(p, 1)["metrics"]["estimated_pages"]
        rows.append({"docx": p.name, "line_model_pages": model, "word_filled_pages": render["filled_pages"],
                     "word_pages": render["rendered_pages"]})
        print(f"  [{p.name}] line model {model:.3f} vs Word {render['filled_pages']:.3f} ({render['rendered_pages']} page(s))")
    passed = all(abs(r["line_model_pages"] - r["word_filled_pages"]) <= 0.05 for r in rows)
    return {"situation": "Render calibration (line model vs Word)", "passed": passed, "rows": rows}


def main():
    work_root = prepare_work_root()
    results = []
    sample_fixtures = [SAMPLE_DOCX]
    if all(p.exists() for p in sample_fixtures):
        print("Preparing Baseline Extraction from Read-Only Sample MGT4270 Cheat Sheet...")
        baseline_dir = work_root / "_baseline_mgt4270"
        engine.extract_docx_to_draft(SAMPLE_DOCX, baseline_dir)
        sample_img_positions = get_paragraph_image_positions(SAMPLE_DOCX)
        results.append(test_situation_1_rough_word(work_root, baseline_dir, sample_img_positions))
        results.append(test_situation_2_text_and_loose_images(work_root, baseline_dir, sample_img_positions))
        results.append(test_situation_3_conversation_input(work_root, baseline_dir, sample_img_positions))
    else:
        for name in ("Situation 1", "Situation 2", "Situation 3"):
            results.append(_skipped(name, [p for p in sample_fixtures if not p.exists()]))

    sit4_fixtures = [SAMPLE_DOCX, DBA5110_DOCX]
    missing4 = [p for p in sit4_fixtures if not p.exists()]
    results.append(_skipped("Situation 4", missing4) if missing4 else test_situation_4_style_and_bullet_normalization(work_root))

    sit5_fixtures = [
        TESTS_DIR / "situation2_text_and_loose_images_opus" / "input",
        TESTS_DIR / "situation2_text_and_loose_images_opus" / "work" / "draft.md",
        TESTS_DIR / "situation2_text_and_loose_images_agy" / "SCM_CheatSheet.docx",
    ]
    missing5 = [p for p in sit5_fixtures if not p.exists()]
    results.append(_skipped("Situation 5", missing5) if missing5 else test_situation_5_4model_feedback_and_anti_gap(work_root))

    results.append(test_situation_6_generic_non_sample_inputs(work_root))
    results.append(test_situation_7_formulas_structure_review(work_root))
    results.append(test_situation_8_restyle_and_style_profile(work_root))
    results.append(test_situation_9_picture_readability(work_root))
    results.append(test_situation_10_question_gate(work_root))
    results.append(test_situation_11_locate(work_root))
    results.append(test_situation_12_table_fit(work_root))
    results.append(test_situation_13_picture_gaps_and_pure_text(work_root))

    if os.environ.get("CHEATSHEET_TEST_RENDER") == "1":
        results.append(test_situation_14_column_fit_in_word(work_root))
        rebuilt = [Path(r["verification"]["docx_path"]) for r in results[:2] if "verification" in r]
        if rebuilt:
            results.append(test_render_calibration(rebuilt))

    shutil.rmtree(work_root, ignore_errors=True)

    all_passed = all(r["passed"] for r in results)
    ran = [r for r in results if not r.get("skipped")]
    summary = {"all_situations_passed": all_passed, "ran": len(ran), "skipped": len(results) - len(ran), "results": results}
    report_path = TESTS_DIR / "test_report.json"
    try:
        report_path.write_text(json.dumps(summary, indent=2, default=str), encoding="utf-8")
    except PermissionError:
        fallback_report = Path(tempfile.gettempdir()) / "cheatsheet_test_report.json"
        fallback_report.write_text(json.dumps(summary, indent=2, default=str), encoding="utf-8")

    n_pass = sum(1 for r in ran if r["passed"])
    print("\n" + "=" * 72)
    print(f"OVERALL TEST SUITE RESULT: {'PASS' if all_passed else 'FAIL'} ({n_pass}/{len(ran)} ran, {len(results) - len(ran)} skipped)")
    print("=" * 72)
    if not all_passed:
        sys.exit(1)


if __name__ == "__main__":
    main()
