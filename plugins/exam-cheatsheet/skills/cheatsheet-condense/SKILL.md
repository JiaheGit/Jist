---
name: cheatsheet-condense
description: Sub-skill 2 — Interactive co-editing and condensing assistant for exam cheat sheets. Applies lossless Pass-1 phrase tightening, de-bulleting, user-approved Level-2 abbreviations, low-yield content pruning, orphan-tail line packing, and image wrap optimization.
---

# Sub-Skill 2: Interactive Cheat Sheet Condenser (`cheatsheet-condense`)

Use this sub-skill to interactively adjust the length and formatting style of `draft.md` with the user so it fits their target A4 page budget (`1`, `2`, `3`+ pages, targeting `FIT <= 0.988 * target_pages`) with maximum information density, following the style rules in `exam-cheatsheet/SKILL.md`.

> `<skills_root>` is the folder that contains this skill's folder; the engine lives in the sibling `exam-cheatsheet/scripts/build.py`. Always use an absolute path — the command runs from the user's working directory, not from the skill folder.

## Mandatory Interactive Co-Editing Rule
Never apply a deletion, merge, abbreviation, picture change or highlight decision without the user's answer. Follow the "Questioning Rules" in `exam-cheatsheet/SKILL.md`: one specific question per decision, with options and their line cost; no "Is this OK?" questions; log every question and answer with `log-question`. Part D needs one question per ~20 lines to cut and one per 8 abbreviation candidates; `build` refuses until the minimum is met.

## Style & Layout Rules Enforced During Condensing
1. **No Bullet Walls (`<= 8%` Bullets)**: Convert `- ` bullet lists into **inline run-on paragraphs** (`1. ... 2. ... 3. ...` or `;`), **flush-left unbulleted lines**, or **compact `TableGrid` tables (`3840 dxa`)**.
2. **Selective highlights**: `***...***` (`#E97132` bold + italic) only for named concepts, about one per subsection; generic labels (`Definition:`, `Why:`) are black bold `__...__`. `++...++` for 0–1 exam takeaway per paragraph. When orange is overused, `condense` demotes code literals, step labels and repeated lead terms to black bold.
3. **Compact Code/SQL**: Pack standalone trivial delimiters (`BEGIN`, `END;`, `END IF;`, `AS $$`, `)`, `);`) onto adjacent code lines.
4. **No Left+Right Floating Image Pinch**: Keep consecutive side-wrapped images on the **same side** (`#right-35`) and attach `#full` diagrams directly to their heading paragraph.

## The Length Adjustment Levers
0. **Note-Style Rewrite & Highlight Re-Judging (agent, before the engine)**: The engine does not rewrite full sentences or decide highlights. Follow Phase 1.6 in `exam-cheatsheet/SKILL.md` (rewrite rules, highlight rules, worked examples) for every section first.
1. **Pass-1 Lossless Tightening, Style Normalization & Tier-1 Symbols**: Automatically removes a fixed list of filler phrases, strips bullet walls (`>8%` bullets), binds Orange with Italics, and applies standard symbols (`&`, `vs.`, `e.g.`).
2. **Level-2 Custom Abbreviations (User-Approved & Definition-Safe)**: Present the candidate table from `estimate` and apply approved terms (`apply_abbreviations_to_md` automatically shields both `Full Term (ABBR)` and `ABBR (Full Term)` parenthetical definitions):
   ```bash
   python3 "<skills_root>/exam-cheatsheet/scripts/build.py" condense "<work_dir>/draft.md" --abbr-json "<work_dir>/abbr.json" --pages <target_pages>
   ```
   `abbr.json` holds ONLY the user-approved `{"Full Term": "ABBR"}` pairs. Use `--apply-default-tier2` only if the user approved the whole default list. A previous draft is saved as `draft.pre-condense.md`.
3. **Low-Yield Content Pruning**: Suggest specific background definitions or multi-line examples to remove via `patch-chat` or direct edits.
4. **Orphan-Tail & Inline Run-On Line Packing**: Merge fragmented short lines or tighten paragraphs whose final wrapped line uses `<25%` of the column width.
5. **Image Layout Compression**: Crop blank screenshot margins with `trim-images` (content keeps its size). Shrink pictures flagged `5_bigger_than_needed` by `image-check` to their readable width (`--apply --only`, after the user's yes). Never shrink a picture below its readable width to save lines: unreadable pictures are typed (`transcribe-check`), split (`split-image`) or cropped instead (Phase 1.7). Convert standalone images into tight-wrapped floating side images (`#right-35`) or pair narrow formula strips side-by-side.
6. **Formula & Picture Compaction**: Offer `compact_latex` for tall formulas from `estimate.math.tall_formulas_sample` (e.g. a stacked fraction as `a/b`), and swap formula/table pictures for typed text only where `transcribe-check` shows `lines_saved > 0` and the user approved the transcription. Pure-text pictures (only text, formula or code) are typed without asking (`"pure_text": true`).
6b. **Table Column Widths & Near-Fit Cells**: `table-fit draft.md` (`--apply` writes the widths) gives each column room for its longest word and moves width to where the table gets shortest; apply it with a one-line mention (text unchanged). For each `wording_hints` entry (a row's tallest cell only `cut_chars` characters over a line), propose a shorter note-style wording and ask the user (Part B, with `locate`); never change meaning, numbers or terms. See Phase 3 step 6 in `exam-cheatsheet/SKILL.md`.
7. **Merge Repeats**: Resolve `redundancy` findings the user chose to merge (keep the fuller wording, one definition per term).
8. **Under-Budget Expansion**: If the draft is under budget (`<0.85` pages), offer to add worked exam problem templates or formula checklists.
