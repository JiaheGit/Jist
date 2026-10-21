---
name: cheatsheet-condense
description: Sub-skill 2 — Interactive co-editing and condensing assistant for exam cheat sheets. Applies lossless Pass-1 phrase tightening, user-approved Level-2 abbreviations, low-yield content pruning, orphan-tail line packing, and image wrap optimization.
---

# Sub-Skill 2: Interactive Cheat Sheet Condenser (`cheatsheet-condense`)

Use this sub-skill to interactively adjust the length of `draft.md` with the user so it fits their target A4 page budget (`1`, `2`, `3`+ pages) with maximum information density.

## The 6 Length Adjustment Levers
1. **Pass-1 Lossless Tightening & Tier-1 Symbols**: Automatically removes filler phrases and applies standard symbols (`&`, `vs.`, `e.g.`).
2. **Level-2 Custom Abbreviations (User-Approved)**: Present the candidate table from `estimate` and apply approved terms:
   ```bash
   python3 "../exam-cheatsheet/scripts/build.py" condense "<work_dir>/draft.md" --apply-default-tier2
   ```
3. **Low-Yield Content Pruning**: Suggest specific background definitions or multi-line examples to remove via `patch-chat` or direct edits.
4. **Orphan-Tail Line Packing**: Merge fragmented short lines or tighten paragraphs whose final wrapped line uses `<25%` of the column width.
5. **Image Layout Compression**: Convert full-width images into tight-wrapped floating side images (`#right-35` or `#left-40`) or side-by-side strips.
6. **Under-Budget Expansion**: If the draft is under budget (`<0.85` pages), offer to add worked exam problem templates or formula checklists.
