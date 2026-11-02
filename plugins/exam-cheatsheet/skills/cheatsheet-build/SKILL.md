---
name: cheatsheet-build
description: Sub-skill 3 — Compile a finalized cheat sheet draft (draft.md + assets/) into a 4-column A4 Landscape Microsoft Word (.docx) file in the current working directory and run structural/overflow verification.
---

# Sub-Skill 3: Word (`.docx`) Cheat Sheet Compiler (`cheatsheet-build`)

Use this sub-skill once the content, Level-2 abbreviations, and target page budget of `draft.md` have been confirmed with the user to generate the Microsoft Word `.docx` file in the user's current working directory (`pwd`).

> `<skills_root>` is the folder that contains this skill's folder; the engine lives in the sibling `exam-cheatsheet/scripts/build.py`. Always use an absolute path — the command runs from the user's working directory, not from the skill folder.

## Question gate (build refuses without it)
`build` first checks that enough specific questions were asked and answered (`question-gate`, see "Questioning Rules" in `exam-cheatsheet/SKILL.md`). If not, it prints `"build_refused": true` with the `shortfall` per part, writes no file and exits with code 2. **Do not work around it**: ask the missing questions, log each with `log-question`, then build again. Use `--waive-questions "<the user's exact words>" --waive-part <A-E>` only when the user said in this conversation that they do not want to be asked about something, and waive only the part(s) their words cover (e.g. pictures → `C`). The other parts and the floor of 8 answered questions still apply; there is no whole-gate waiver.

## Workflow
1. **Compile `.docx`**:
   ```bash
   python3 "<skills_root>/exam-cheatsheet/scripts/build.py" build "<work_dir>/draft.md" -o "<pwd>/<Output_Name>.docx" --lang auto --pages <target_pages>
   ```
   - A `style.json` next to `draft.md` (the user's explicit colour overrides) is applied automatically; pass it to `verify --style` too.
   - Black-and-white copy: add `--mono` (all text black, bold/italic/underline kept); verify it with `verify --mono`.
   - Tables are written with 30 dxa (0.05 cm) cell padding left/right instead of Word's default 108 dxa; `estimate` and `table-fit` assume the same, so no post-processing of the `.docx` is needed.
   - During `build`, `resolve_draft_layout_lines` automatically resolves shorthand image tags (`#full`, `#right-XX`, `#left-XX`, `#inline`):
     - Merges standalone `#full` diagrams onto preceding short headings, caps `cy <= 876,935 EMU`, and sets `offV = heading_lines * 89535` so diagrams sit cleanly below heading text.
     - Pairs 2 shorthand side floats on the same paragraph side-by-side on the right (`offV = 89535`), aligns consecutive overlapping side floats to the same side (`active_side`) so left+right pinches never happen, and clamps side floats above `<w:tbl>` tables.
     - Pairs consecutive standalone narrow `#inline` formula strips 2-per-row and sets `w:lineRule="auto"` on inline-image paragraphs so Word never clips them.
2. **Verify Output Integrity & Style**:
   ```bash
   python3 "<skills_root>/exam-cheatsheet/scripts/build.py" verify "<pwd>/<Output_Name>.docx" --pages <target_pages>
   ```
   - Real page check (macOS + Microsoft Word only, opt-in): add `--render` when the line-model result is borderline (`line_model_estimate_uncertain`) and the user agrees. If the user has Word open, the copy opens inside their session and interrupts their work, so ask right before each run. It reports `render.filled_pages` / `render.spare_lines_approx`; on overflow, return to `cheatsheet-condense` with the measured overflow.
   - Without Word, a `page_fit_source` of `line_model_estimate_uncertain` means the result is within the model's ±0.025-page error; tell the user to check in Word or trim a few lines.
3. **Deliver**:
   - Confirm that `all_passed` is `true` (structural checks). Report any `style_warnings` to the user as suggestions, not failures:
     - A4 Landscape, 4 columns
     - `orange_bound_with_italic: true` (100% of Orange Bold runs have `<w:i/>`)
     - `highlighting_selective: true` (no over-highlighting; details in `highlight.warnings`)
     - `bullet_ratio_within_limit: true` (`<= 8%` of body paragraphs are `ListParagraph` bullets)
     - All images within `2,444,750 EMU` column bounds, all tables `3840 dxa` wide, and page estimate `<= target_pages`.
   - Report the question count (`question_gate.answered_total` / `required_total`, and any `waived_parts`) and any picture the user chose to keep below the readable floor.
   - Provide a clickable `file://` link to the generated `.docx` in the user's working directory.
