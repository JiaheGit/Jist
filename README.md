# Exam Cheat Sheet Universal Skill (`exam-cheatsheet`)

A cross-agent skill package for **Claude Code**, **Antigravity**, and **Codex** that converts course review materials (rough Word `.docx` drafts, Markdown/text notes, external screenshot folders, and conversational add-ons) into ultra-dense **4-column A4 Landscape Microsoft Word (`.docx`) exam cheat sheets**.

## Key Features
- **3 Input Modes Supported**:
  1. **Rough Word Doc (`extract-docx`)**: Preserves embedded images' relative paragraph positions, floating tight-wrap (`wp:anchor`), and multi-image groupings while auto-scaling from 1-column rough notes to the `6.8 cm` 4-column grid.
  2. **Markdown/Text + Loose Image Folder (`ingest-folder`)**: Zero-context image manifest generation + explicit `--image-map` support (`prepend`, `append`, `insert_after`, `insert_before`, `append_eof`, optional `"text"`, and multi-image `"images"` lists) with automatic anti-gap/anti-pinch layout resolution.
  3. **Conversational Back-and-Forth (`patch-chat`)**: Insert add-on text/images, prune low-yield sections, and apply user-approved Level-2 abbreviations with longest-first forward & reverse definition shielding.
- **Language Presets**:
  - **English (`--lang en`)**: `6 pt` font (`w:sz=12`), `7 pt` exact line spacing (`w:line=140`), `Times New Roman` + `Songti SC` (`~314.2 lines/page`).
  - **Chinese / Mixed (`--lang zh`)**: `5 pt` font (`w:sz=10`, number `5` in Word), `6 pt` exact line spacing (`w:line=120`), `Songti SC` + `Times New Roman` (`~366.6 lines/page`).
- **Modular Sub-Skills**:
  - `exam-cheatsheet` (Master pipeline)
  - `cheatsheet-estimate` (Two-stage Raw vs. Pass-1 Condensed length evaluator)
  - `cheatsheet-condense` (Interactive condensing levers, table column fitting & Level-2 abbreviation co-editor)
  - `cheatsheet-build` (OpenXML `.docx` compiler & verifier)

- **Formulas as native Word equations**: `$LaTeX$` in the draft becomes an editable Word equation; formula pictures and LaTeX pasted from AI chats (`math-scan`) are converted, tall formulas are measured, and a compact `a/b` form is offered when space is tight. Word equations in rough drafts survive `extract-docx`.
- **Structure & content review**: `outline` (section map, out-of-order Week/Lecture numbers, late overview sections, terms used before their definition, and the user's `#`/`##` notes to the AI typed in Word), `reorder` (moves sections/paragraphs by id, content checked unchanged), `redundancy` (near-duplicate paragraphs, terms defined twice, repeated formulas/images) and `transcribe-check` (formula/table picture vs typed version, in sheet lines). Findings are discussed with the user before anything changes.
- **Highlight-only restyle**: `restyle-docx` changes highlights on a finished `.docx` in place (paint titles, clear or mark phrases) without touching text, fonts or layout; `verify` warns on over-highlighting, and a `style.json` holds the user's colour overrides.
- **Picture readability**: `image-check` measures the text inside every picture and the font size it will print at, flags pictures that are mostly text, have a separable title/caption, are unreadable, cannot be readable in one column, or are bigger than needed, and resizes approved pictures to the narrowest readable width (4.5 pt EN / 5 pt CN floor). `split-image` cuts a title/caption off a drawing and types it; `transcribe-check` compares typed text with the picture at a readable size.
- **Question gate**: the agent must ask specific questions (structure, rewrite batches, each flagged picture, page budget, each doubt) and log the user's answers (`log-question`); `build` refuses to write the sheet until the computed minimum is met (`question-gate`), A user may waive single parts (e.g. pictures, `--waive-part C`), never the whole gate: the other parts and a floor of 8 answered questions still apply.
- **Picture review page**: `image-check --review-page` writes one HTML page with every picture numbered at printed size; the user answers with numbers. Figures the agent drew are judged by their drawn font size (`drawn_font_pt`) and flagged when placed narrower than drawn.
- **Class-title banner**: `# Class titles` print white bold on a teal band (`#3C898A`); `style.json` `class_title` changes it.
- **Mono copy**: `build --mono` prints every text colour black (bold/italic/underline kept) and the class-title banner as black on light grey, for black-and-white printing.
- **Table column widths**: `table-fit` sizes each table's columns for the fewest lines (every column keeps room for its longest word; cells wrap word by word, `<br>` parts count as paragraphs), rescales widths copied from a rough document, and lists cells that are only a few characters over a line so the agent can propose a shorter wording to the user.
- **Questions that point to the spot**: `extract-docx` / `ingest-folder` record where every line and picture came from (`source_map.json`); `locate` turns a draft line, phrase or picture region into "page 3 of notes.docx, under *Regression*, starting *The fitted model is*" or "your file *Screenshot … (1).png*, bottom-right", and writes a copy of the picture with the spot boxed in red plus a close-up. Every question starts with that location.
- **Screenshot margin trimming**: `trim-images` crops blank borders (white, solid colour, transparent; JPEG via macOS `sips`) and rescales the tags so content keeps its printed size; originals are kept.
- **No blank space around pictures**: pictures keep their size; blank space is filled by moving nearby text of the same section. Beside a picture, the build moves the paragraphs before it (or after the next table/heading) into the strip, and never squeezes a heading into it (`gap-check` shows the moves). At the bottom of a column, `column-fit` (macOS + Word) finds pictures that jumped to the next column and moves the following paragraph ahead of them, keeping a move only if the blank shrinks.
- **Pure-text pictures typed without asking**: pictures that hold only text, a formula or code are typed out (`"pure_text": true` in `transcribe-check`); unreadable characters are still asked about.
- **Real Page-Fit Check (opt-in)**: on macOS with Microsoft Word, `verify --render` (or `render`) lays the sheet out in a hidden background Word, without file-access prompts, and reports the real page count, where the last line ends (`filled_pages`) and spare/overflow lines. Elsewhere it falls back to a line model (about ±0.025 pages).

## Tests
```bash
python3 tests/run_all_tests.py                            # generic suite runs anywhere
CHEATSHEET_TEST_RENDER=1 python3 tests/run_all_tests.py   # + line model vs Word calibration (macOS + Word)
```
Situations 1–5 use private course material that is not in the repository and are reported as SKIPPED when it is absent; Situations 6–10 are self-contained.

## Install

**Claude Code, Codex, Antigravity, and other agents** (one command, installs all four skills):

```bash
npx skills add Jiahe1137602405/Skill-Exam_cheat_sheet_build_up -a claude-code codex antigravity -g -y
```

Update with `npx skills update -g -y`.

**Host plugin**, if you prefer the host's own update command (skills are then namespaced, e.g. `/exam-cheatsheet:exam-cheatsheet`):

```bash
# Claude Code (update: claude plugin update exam-cheatsheet)
/plugin marketplace add Jiahe1137602405/Skill-Exam_cheat_sheet_build_up
/plugin install exam-cheatsheet@exam-cheatsheet

# Codex
codex plugin marketplace add Jiahe1137602405/Skill-Exam_cheat_sheet_build_up
codex plugin add exam-cheatsheet@exam-cheatsheet
```

**Manual**: copy or symlink `plugins/exam-cheatsheet/skills/*` into your skills directory (`~/.claude/skills/`, `~/.codex/skills/`, or `~/.gemini/config/skills/`). Keep the four folders side by side: the sub-skills call the engine in the sibling `exam-cheatsheet/scripts/build.py`.

**Requirements**: Python 3 (standard library only; `numpy` is optional). Microsoft Word on macOS is only needed for the opt-in `verify --render` page check.
