---
name: cheatsheet-estimate
description: Sub-skill 1 — Evaluate the length and A4 page budget of rough Word (.docx) notes, Markdown/text drafts, and images. Outputs Raw Length vs. Pass-1 Light Condensed Length, per-section density, orphan-tail lines, style diagnostics, and candidate Level-2 abbreviations.
---

# Sub-Skill 1: Cheat Sheet Length & Budget Evaluator (`cheatsheet-estimate`)

Use this sub-skill when the user wants to evaluate how many 4-column A4 pages (`6pt` EN / `5pt` CN) their current notes and images will occupy before committing to heavy edits.

> `<skills_root>` is the folder that contains this skill's folder; the engine lives in the sibling `exam-cheatsheet/scripts/build.py`. Always use an absolute path — the command runs from the user's working directory, not from the skill folder.

## Workflow
1. **Ingest Input**:
   - If the input is a rough `.docx`:
     ```bash
     python3 "<skills_root>/exam-cheatsheet/scripts/build.py" extract-docx "<input.docx>" -o "<work_dir>"
     ```
   - If the input is `text.md` + external images folder:
     1. First run `ingest-folder` without `--image-map` to copy assets and inspect `unplaced_images_manifest`:
        ```bash
        python3 "<skills_root>/exam-cheatsheet/scripts/build.py" ingest-folder --text "<text.md>" --images-dir "<images_dir>" -o "<work_dir>"
        ```
     2. Inspect each image with vision (your image-viewing tool, e.g. `Read` in Claude Code), create `image_map.json` (using `"position": "prepend"`, `"append"`, `"insert_after"`, or `"insert_before"`), and re-run `ingest-folder --image-map "<work_dir>/image_map.json"`.
   - Then run the structure & content review from `exam-cheatsheet/SKILL.md` Phase 1.5 (`outline` for AI notes and section order, `redundancy`, `transcribe-check` for formula/table pictures, `math-scan` for pasted LaTeX) and settle it with the user before estimating the final length.
2. **Run Two-Stage Estimation & Style Diagnostics**:
   ```bash
   python3 "<skills_root>/exam-cheatsheet/scripts/build.py" estimate "<work_dir>/draft.md" --pages <target_pages>
   ```
3. **Report to User & STOP FOR CONFIRMATION**:
   - **Raw Length** (pages, columns, lines, status) vs. **Pass-1 Light Condensed Length** (after automatic lossless phrase tightening and de-bulleting).
   - **Fit Status Calibration** (line model, accurate to about ±0.025 pages; the final `verify` measures real Word layout when available):
     - `FIT`: `<= 0.988 * target_pages` (`<= 310.5 lines` for 1 EN page) — safe against Word column-break push-downs.
     - `TIGHT_FIT`: `0.988 * target_pages < pages <= target_pages` (`310.6–314.2 lines`) — borderline in Word; recommend trimming 4–8 lines.
     - `OVERFLOW`: `> target_pages` (`> 314.2 lines`).
   - **Style Diagnostics (`style_diagnostics`)**: Check `bullet_ratio_pct` (must be `<= 8%`; reference sample is `1.9%`), `orange_bold_italic_spans` (`***...***`, named concepts only, at most 1 per 2 paragraphs), `blue_underline_spans` (`++...++`, 0–1 exam takeaway per paragraph, under 15% of the text), and the `style_warnings` for over-highlighting.
   - **Formulas (`math`)**: number of formulas, tall formulas with their extra lines, and `lines_saved_if_compacted` (stacked fractions written as `a/b`).
   - **Projected Length After Candidate Level-2 Abbreviations**.
   - **Section Breakdown** (lines, images, and tables per module).
   - **MANDATORY INTERACTIVE CHECKPOINT**: Ask the user to confirm:
     1. Their **target page count** (`1`, `2`, `3`... A4 pages; minimum unit is 1 A4 page).
     2. Which **Level-2 abbreviations** from `tier2_abbreviation_candidates` they want to approve or exclude.
     3. Which content or image adjustments they want to apply next.
