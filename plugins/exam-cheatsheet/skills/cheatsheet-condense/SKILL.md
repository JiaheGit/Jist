---
name: cheatsheet-condense
description: Sub-skill 2 — Interactive co-editing and condensing assistant for exam cheat sheets. Applies lossless Pass-1 phrase tightening, de-bulleting, user-approved Level-2 abbreviations, low-yield content pruning, orphan-tail line packing, and image wrap optimization.
---

# Sub-Skill 2: Interactive Cheat Sheet Condenser (`cheatsheet-condense`)

Use this sub-skill to interactively adjust the length and formatting style of `draft.md` with the user so it fits their target A4 page budget (`1`, `2`, `3`+ pages, targeting `FIT <= 0.988 * target_pages`) with maximum information density, following the style rules in `exam-cheatsheet/SKILL.md`.

> `<skills_root>` is the folder that contains this skill's folder; the engine lives in the sibling `exam-cheatsheet/scripts/build.py`. Always use an absolute path — the command runs from the user's working directory, not from the skill folder.

## Mandatory Interactive Co-Editing Rule
Never apply aggressive content deletions or Level-2 abbreviations silently unless the user explicitly requested a non-interactive run. Present the **Two-Stage Estimate** and **Candidate Level-2 Abbreviations**, ask the user for approval, and then apply their chosen levers.

## Style & Layout Rules Enforced During Condensing
1. **No Bullet Walls (`<= 8%` Bullets)**: Convert `- ` bullet lists into **inline run-on paragraphs** (`1. ... 2. ... 3. ...` or `;`), **flush-left unbulleted lines**, or **compact `TableGrid` tables (`3840 dxa`)**.
2. **Orange Bold-Italic (`***...***`) Bound with Italics & Selective**: Reserve `***...***` (`#E97132` Bold + Italic) strictly for interesting small definitions/named mini-concepts or compact aspect cues (`***Definition***:`, `***Trade-off***:`). Use `++Blue Underlined++` (`#215E99` single underline) or plain black for sub-items under a cue.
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
5. **Image Layout Compression**: Crop blank screenshot margins with `trim-images` (content keeps its size). Convert standalone images into tight-wrapped floating side images (`#right-35`) or pair narrow formula strips side-by-side.
6. **Formula & Picture Compaction**: Offer `compact_latex` for tall formulas from `estimate.math.tall_formulas_sample` (e.g. a stacked fraction as `a/b`), and swap formula/table pictures for typed text only where `transcribe-check` shows `lines_saved > 0` and the user approved the transcription.
7. **Merge Repeats**: Resolve `redundancy` findings the user chose to merge (keep the fuller wording, one definition per term).
8. **Under-Budget Expansion**: If the draft is under budget (`<0.85` pages), offer to add worked exam problem templates or formula checklists.
