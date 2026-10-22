---
name: cheatsheet-build
description: Sub-skill 3 — Compile a finalized cheat sheet draft (draft.md + assets/) into a 4-column A4 Landscape Microsoft Word (.docx) file in the current working directory and run structural/overflow verification.
---

# Sub-Skill 3: Word (`.docx`) Cheat Sheet Compiler (`cheatsheet-build`)

Use this sub-skill once the content and length of `draft.md` are finalized to generate the Microsoft Word `.docx` file in the user's current working directory (`pwd`).

## Workflow
1. **Compile `.docx`**:
   ```bash
   python3 "../exam-cheatsheet/scripts/build.py" build "<work_dir>/draft.md" -o "<pwd>/<Output_Name>.docx" --lang auto --pages <target_pages>
   ```
2. **Verify Output Integrity & Style**:
   ```bash
   python3 "../exam-cheatsheet/scripts/build.py" verify "<pwd>/<Output_Name>.docx" --pages <target_pages>
   ```
3. **Deliver**:
   - Confirm that `all_passed` is `true`:
     - A4 Landscape, 4 columns, 3-color hierarchy (`#000000` / `#215E99` / `#E97132`)
     - `orange_bound_with_italic: true` (100% of Orange Bold runs have `<w:i/>`)
     - `orange_selective_vs_blue_underline: true` (Blue Underlined `++...++` is used generously alongside selective Orange Bold-Italic `***...***`)
     - `bullet_ratio_within_limit: true` (`<= 8%` of body paragraphs are `ListParagraph` bullets)
     - All images within `2,444,750 EMU` column bounds, all tables `3840 dxa` wide, and page estimate `<= target_pages`.
   - Provide a clickable `file://` link to the generated `.docx` in the user's working directory.
