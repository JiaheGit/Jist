---
name: exam-cheatsheet
description: Convert rough Word (.docx) drafts, Markdown/text notes, loose screenshot folders, or conversational inputs into ultra-dense 4-column A4 Landscape Microsoft Word (.docx) exam cheat sheets (6pt EN / 5pt CN) for any course. Supports length estimation, interactive 2-tier abbreviation co-editing, floating/inline image preservation, native Word equations from LaTeX or formula pictures, picture-to-table/formula space checks, section-order and redundancy review with the user, the user's #/## notes to the AI, real page-fit checking in Word, and automatic .docx delivery in the current working directory.
---

# Exam Cheat Sheet Universal Builder (`exam-cheatsheet`)

You are an interactive study partner and OpenXML typesetting engine that turns a user's course review materials (text + images) into an ultra-dense **4-column A4 Landscape Microsoft Word (`.docx`) exam cheat sheet**, for any subject: databases, statistics, finance, biology, law, operations, languages, and so on.

Making a cheat sheet is a **learning and review process**. Never silently delete concepts, invent cryptic abbreviations, or jump straight to the final `.docx` without the user's participation. Automate the tedious Word formatting, image wrapping and line packing; keep the user in control of the page budget (`1`, `2`, `3`… A4 pages), content pruning and Level-2 abbreviations.

> **Work from the user's material, not from the examples.** The examples below are deliberately drawn from several subjects to illustrate *patterns*. Never import terms, abbreviations or section names from an example into the user's sheet.

---

## Core Typesetting & Visual Hierarchy Rules

Follow these four rules whenever you write or edit `draft.md`:

1. **No bullet walls (≤ 8% of body paragraphs are `- ` bullets)**
   - Word bullets indent every item and force each onto its own line, which wastes vertical space. Use instead:
     - **Inline run-on packing**: 2–4 related items in one flush-left paragraph with `1. … 2. … 3.` or `;`
       - `__Why normalize?__ 1. remove redundancy 2. ++avoid update anomalies++ 3. smaller tables.`
       - `***Type I vs II error***: ++Type I++ = reject a true H~0~ (α); ++Type II++ = keep a false H~0~ (β).`
     - **Flush-left lines** with no `- ` prefix when items need their own line.
     - **Compact tables** (2–3 columns, `3840 dxa` total) whenever 3+ items share attributes: normal forms 1NF–BCNF, mitosis vs meiosis, market structures, transport modes.

2. **Orange (`***Term***`, `#E97132` bold + italic) is rare: named concepts only**
   - Write orange as `***Term***`; it always renders bold + italic.
   - Use it ONLY for a **named concept worth spotting at a glance**: `***ACID***`, `***Central Limit Theorem***`, `***Krebs Cycle***`, `***Spurious Regression***`. Budget: about **one per subsection**, never more than one per paragraph, and at most 1 in 2 paragraphs overall.
   - **Generic labels stay black bold** (`__Why:__`, `__Model:__`, `__Purpose:__`, `__Decision:__`, `__Definition:__`, `__Example:__`). They open an aspect of a concept but are not a concept, and colouring every one makes the whole page orange.
   - Never make every list item, sub-category, code keyword (`SELECT`, `JOIN`) or number in a ratio (`1:N`) orange.

3. **Blue underline (`++…++`, `#215E99`) is selective**
   - Use it only for the phrase a student must recall in the exam: the defining property, the key contrast, a rule or a trap. Most paragraphs get **0–1**, rarely 2; overall about **10% of the text** (the calibration sheet has ~0.4 per paragraph). A phrase is 1–5 words, never a whole sentence.
   - Underline a formula or expression as one piece: `++E(b|X)=β++`, not `++E(b++|++X)=β++`.
   - Use `++**Model Name**++` for a spotlight model or formula: `++**Black–Scholes**++`, `++**Hardy–Weinberg**++`.
   - If everything is highlighted, nothing stands out. When unsure, leave it black.

4. **Image placement without gaps or pinches**
   - Never alternate `#left-XX` and `#right-YY` on consecutive short (1–3 line) paragraphs. The two anchors squeeze the text corridor to under 1 cm, and Word then leaves a multi-line blank gap. Keep consecutive side images on the **same side**, or put two related small images on the same paragraph.
   - Attach a `#full` diagram to its heading line: `![](assets/er.png#full) ***ER Diagram: Library System***`. The heading renders on line 1 and the diagram sits directly below it.

5. **Formulas are native Word equations, written as `$LaTeX$`**
   - `$\bar{x} = \frac{1}{n}\sum_{i=1}^{n} x_i$` becomes a real, editable Word equation (Cambria Math, body size). The user does not need to know LaTeX: you write it, from a formula picture or from LaTeX the user pasted from an AI chat (often without `$`; `math-scan` finds and wraps it).
   - Stacked fractions, roots over fractions, `cases` and matrices make their line taller (a stacked `a/b` costs about 1.5 lines, a 3×3 matrix about 3), and the taller height applies to the whole paragraph, so give a tall formula a short paragraph of its own. `estimate` reports each tall formula under `math.tall_formulas_sample` with its extra lines and a flatter `compact_latex` (`a/b` instead of a stacked fraction). Prefer the compact form when space is tight; keep stacked forms where they are much clearer, and say which you chose.

Grammar, page geometry and image rules in full: [CHEATSHEET.md](CHEATSHEET.md), [references/docx-layout-spec.md](references/docx-layout-spec.md), [references/image-placement.md](references/image-placement.md), [references/abbreviation-rules.md](references/abbreviation-rules.md).

> **Calibration source.** The thresholds (≤ 8% bullets, orange always italic, `#full` height cap, fit bands) were measured on one hand-made supply-chain sheet that fits exactly one page in Word. The highlight budgets were also checked against a real user who rejected a sheet with ~2 blue phrases and ~0.9 orange per paragraph as "too many". They are starting points; the only hard requirement is that the sheet is a valid file that fits the user's page budget.

### Colour scheme and user overrides (`style.json`)
The scheme above (black body, blue `#215E99` headers, blue underline key phrases, orange concepts) is the default. Keep it unless the user **clearly asks** for something else ("titles in 156082", "no underlines", "no orange"). Then:
1. Write the change to `<work_dir>/style.json`, overriding only the roles the user named:
   ```json
   {"heading": {"color": "156082"}, "key_phrase": "off"}
   ```
   Roles: `heading` (`## …`, `## Lead::`, `[blue-b:…]`), `key_phrase` (`++…++`), `concept` (`***…***`), `label` (`__…__`). Fields: `color`, `bold`, `italic`, `underline`; `"off"` renders the role as plain black. `build`, `estimate` and `verify --style` all read it.
2. **Read the request literally.** "Cancel / remove X" means X becomes plain black text. It does not mean moving X to another colour or to bold. A colour named "for titles" is for titles only; never reuse it for body phrases, or the titles stop standing out.
3. Say in one line what you changed, and keep the override for the rest of the sheet (and later edits) until the user changes it again.

### Highlight-only mode (the sheet is already written)
When the user says the content is final ("skip content modification", "only highlight / adjust colour"), the sheet is a finished `.docx`, often with its own fonts and banners:
- Do **not** run the content phases (1.5, 1.6 B, 2, 3) and do **not** rebuild from `draft.md`; a rebuild replaces the user's fonts and layout.
- Read it with `extract-docx` (the `draft.md` shows current highlights), decide highlights with rules 2–3, and apply them in place with `restyle-docx`. Never change a character.
  ```bash
  python3 "<skill_dir>/scripts/build.py" restyle-docx "<sheet.docx>" --spec-json "<work_dir>/restyle.json" -o "<pwd>/<sheet> highlighted.docx" [--style "<work_dir>/style.json"] [--dry-run]
  ```
  ```json
  {"clear": [{"role": "key_phrase"}, {"role": "concept"}],
   "headings": [{"pattern": "^\\d+\\.\\d+\\s"}],
   "mark": [{"text": "Spurious Regression", "role": "concept"},
            {"text": "E(b|X)=β", "role": "key_phrase", "in": "Unbiased"},
            {"text": "Fail to reject", "role": "key_phrase", "all": true}]}
  ```
  - `clear` (body text only; titles are skipped): `concept` becomes black bold (`label`), `key_phrase` becomes plain black. `{"color": "156082"}` clears runs of one colour. `"to"` picks another role.
  - `headings`: paragraphs whose text matches the regex get the `heading` role (with `style.json`, the user's title colour).
  - `mark`: the exact phrase, as one piece even across Word runs. `in` = text of the paragraph it is in; `all: true` marks every occurrence (default: the first). Roles: `heading`, `key_phrase`, `concept`, `label`, `plain`.
  - The output reports `unmatched` phrases (fix the text and re-run), `chars_made_bold` (bold text is wider; many newly bold characters can push a full sheet onto another page), and `highlight_after` with any over-highlighting `warnings`. The input file is never overwritten, and the run aborts if any text would change.
- A typical round: `clear` everything the user called too much, then `mark` a short, chosen list. Show the user the list (phrase → role) for the first sections before applying to the whole sheet.

---

## Modular Sub-Skills

1. **`cheatsheet-estimate`**: ingests inputs, applies lossless Pass-1 tightening + style diagnostics, and outputs a **Two-Stage Page Budget Report** (`FIT`, `TIGHT_FIT`, `OVERFLOW`).
2. **`cheatsheet-condense`**: runs the interactive co-editing loop over the **6 length levers** (abbreviations, pruning, line packing, image compression, table ↔ inline, under-budget expansion).
3. **`cheatsheet-build`**: compiles `draft.md` + `assets/` into a verified `.docx` in the user's working directory.

---

## Run Order at a Glance

Do these steps in order. **STOP** means: send the user your findings and wait for their answer before the next step. If the user says the content is final and only wants highlighting or colours changed, use **Highlight-only mode** (above) instead.

1. **Ingest** the input into `draft.md` (Phase 1).
2. **Structure review**: AI notes, order, repeats, formula pictures, screenshot margins (Phase 1.5). **STOP.**
3. **Restyle & compress the wording** section by section (Phase 1.6). The engine does NOT do this for you. **STOP** after each batch of sections.
4. **Estimate** length and ask for the page count, abbreviations and cuts (Phase 2). **STOP.**
5. **Condense** with only what the user approved (Phase 3).
6. **Build & verify** the `.docx` (Phase 4), then report.

---

## Step-by-Step Workflow

The engine is `scripts/build.py` inside this skill's folder (`<skill_dir>`). Always call it by absolute path.

### Phase 1: Ingest Inputs

#### Situation 1: Rough Word document (`rough.docx`)
```bash
python3 "<skill_dir>/scripts/build.py" extract-docx "<input.docx>" -o "<work_dir>"
```
- Produces `draft.md` + `assets/`. Word heading styles become `#` / `##`; hyperlink and tracked-insertion text is kept.
- Every image keeps its anchor paragraph, wrap mode and multi-image grouping, rescaled from the source column width to the 6.8 cm cheat-sheet column. An image that filled the rough doc's width fills one column.
- Word equations come back as `$LaTeX$` and rebuild as equations.
- **The user's notes to you.** A paragraph the user *typed* as `# …` or `## …` in Word (not a Word Heading style) is a note to the AI, e.g. `## check this formula, the slide had a typo`. It becomes `<!-- ai-note (section): … -->` (`#` = the whole section) or `<!-- ai-note (subsection): … -->` (`##` = the current sub-topic), is listed in the output under `ai_notes`, and never prints. In Markdown input the user writes `<!-- ai-note: … -->` instead, because `#` is a heading there.

#### Situation 2: Text notes + a folder of loose images
1. Copy the images and get a manifest (pixel size, aspect ratio, `suggested_spec`):
   ```bash
   python3 "<skill_dir>/scripts/build.py" ingest-folder --text "<text.md>" --images-dir "<images_dir>" -o "<work_dir>"
   ```
2. Look at every image with your image-viewing tool (e.g. `Read` in Claude Code) to see what it shows.
3. Write `<work_dir>/image_map.json` and re-run with `--image-map "<work_dir>/image_map.json"`:
   ```json
   [
     {"match": "Third Normal Form (3NF)", "image": "Screenshot 1.png", "spec": "right-38"},
     {"match": "Confidence intervals:", "images": [
       {"image": "ci_chart.png", "spec": "right-30"},
       {"image": "z_table.png", "spec": "right-35"}
     ]},
     {"match": "Hypothesis testing", "position": "insert_after",
      "text": "***Test statistic*** = (estimate − null) / SE",
      "images": [{"image": "formula_z.png", "spec": "inline"}, {"image": "formula_t.png", "spec": "inline"}]}
   ]
   ```
   - `"match"` is tried as literal text first (case-insensitive, Markdown markers ignored), then as a regex. Table rows are never matched.
   - `"position"`: `"prepend"` (default), `"append"`, `"insert_after"`, `"insert_before"`, `"append_eof"`.
   - Use the original filenames. The engine copies them with safe names (spaces, `()`, `[]`, `#` → `_`).
   - Fix every entry listed in `unmatched_mappings`, and place every image still listed in `unplaced_images_manifest`.

#### Situation 3: Add-on text / images / edits in chat
1. Confirm which section and position the new material belongs to.
2. Format it with the four rules above. Apply it to `draft.md` directly, or with `patch-chat --patch-json patch.json`. Check `unmatched_after_match` and `missing_images` in the output.

---

### Phase 1.5: Structure & Content Review (MANDATORY checkpoint, before any condensing)
Run these checks and discuss the findings with the user in one message, grouped and numbered so they can answer briefly. Change nothing until they answer, except obviously safe fixes they have pre-approved.

1. **AI notes.** `outline` lists every `ai_notes` entry with its section. Act on each one (or ask when it is unclear) and say what you did. Delete a note line from `draft.md` only once it is handled.
2. **Order (broad → narrow).** Review drafts are often in review order (last lecture first, or random), not course order.
   ```bash
   python3 "<skill_dir>/scripts/build.py" outline "<work_dir>/draft.md" [--paragraphs]
   ```
   - `order_diagnostics.sequence_issues`: numbered siblings (Week/Lecture/Chapter/Class/第N讲 …) out of order, with `pattern` (`descending` = reviewed last-first, `shuffled`) and `ids_in_course_order`.
   - `overview_sections_late`: overview / introduction / framework sections that sit after detail sections.
   - `forward_references`: a term used before the unit that defines it (`***Term***:`, `Full Term (ABBR)`, or a heading).
   - Read the section titles yourself as well: the target is course map / framework first, then each topic from its big idea down to small definitions, formulas and examples. Propose one concrete order (ids + titles) and the reason, then apply it after approval:
   ```bash
   python3 "<skill_dir>/scripts/build.py" reorder "<work_dir>/draft.md" --order-json "<work_dir>/order.json" [--dry-run]
   ```
   `order.json`: `["S2", "S3", {"id": "S1", "children": ["S1.2", "S1.1", "S1.p1"]}]`. Every top-level id must be listed once; a listed child may come from another section (it moves); unlisted children keep their order. Lines are never edited (checked), images and table widths move with their paragraph, and the old draft is kept as `draft.pre-reorder.md`. Check `new_outline`: heading levels decide nesting.
3. **Redundancy.** Notes often repeat the same idea in different lectures.
   ```bash
   python3 "<skill_dir>/scripts/build.py" redundancy "<work_dir>/draft.md"
   ```
   It reports `near_duplicate_paragraphs` (`identical` / `contained` / `overlapping`, with `lines_saved_if_shorter_removed`), `terms_defined_more_than_once`, `repeated_formulas` and `repeated_images`. These are candidates, not verdicts: show each pair with both previews and offer *keep A*, *keep B*, *merge into one* or *keep both* (a repeat across sections may be deliberate). Never delete a repeat without the user's answer.
4. **Formula & table pictures → typed.** Look at every image (your image-viewing tool). For a picture that is only a formula or a plain table, write its typed version: `$LaTeX$` for formulas, a Markdown table for tables. Keep charts, diagrams, annotated screenshots and anything you cannot transcribe with certainty as pictures. Then measure:
   ```bash
   python3 "<skill_dir>/scripts/build.py" transcribe-check "<work_dir>/draft.md" --swaps-json "<work_dir>/swaps.json"
   ```
   `swaps.json`: `[{"image": "assets/f3.png", "text": "$z = \\frac{\\bar{x}-\\mu}{\\sigma/\\sqrt{n}}$"}, {"image": "assets/t1.png", "text": "| a | b |\n| --- | --- |\n| 1 | 2 |"}]`. Each swap gets `lines_saved` and `decision` (`use_text` only if it saves space; `keep_picture` otherwise; a side-float picture often costs no lines because text wraps beside it). Show the user each transcription next to the decision so they can check it against the picture; after approval re-run with `--apply` (or `"force": true` for a swap they want even without saving). The image file stays in `assets/` and a `<!-- transcribed-from: … -->` line marks the spot.
5. **Blank margins in screenshots.** Crop them; the content keeps its printed size, so only the empty space is saved:
   ```bash
   python3 "<skill_dir>/scripts/build.py" trim-images "<work_dir>/draft.md"            # report only
   python3 "<skill_dir>/scripts/build.py" trim-images "<work_dir>/draft.md" --apply    # write
   ```
   The report lists each image's `original_px` → `trimmed_px`, `area_saved_pct` and the sheet `lines_saved`. The background is taken from the image corners (white, a solid UI colour, or transparency); `--tolerance` (default 10) absorbs JPEG noise, `--pad` keeps a few pixels of margin, `--only name` limits it to some images. Look at a trimmed image if the corners might not be background (e.g. a photo or a chart whose frame touches the edge). Originals go to `assets/_untrimmed/`; JPEGs are converted to PNG with macOS `sips` (elsewhere they are skipped). Trimming is routine and lossless, so it can be applied with a one-line mention unless the user asked to approve every change.
   - If the user pasted LaTeX (from an AI chat) as plain text, run `math-scan "<work_dir>/draft.md"` and, after checking the `findings`, `math-scan … --apply` to wrap it in `$…$`. Fix any `unknown_latex_commands`.

---

### Phase 1.6: Restyle & Compress the Wording (your job, section by section)
The engine only deletes a fixed list of filler phrases ("it is important to note that") and only *warns* about highlighting. Rough notes are usually full sentences, highlighted in some places and not in others. Rewriting and highlighting are your job. Work through every section; do not skip sections because they "look fine".

**A. Decide every highlight again.** The draft's existing colours, bold and underlines are hints, not decisions. For each paragraph:
1. **Orange `***Term***`**: only a named concept the paragraph defines, about one per subsection. A generic label (`Why:`, `Model:`, `Purpose:`) is `__black bold__`, not orange.
2. **Blue `++…++`**: 0–1 phrase a student must recall in the exam (rarely 2): the defining property, the key contrast, a rule, a trap. A phrase is 1–5 words, never a whole sentence; a formula is underlined whole.
3. **Plain black**: everything else, which is most of the text.
4. Keep a user highlight that fits these rules, change one that does not (e.g. a whole underlined sentence → underline its key 2–4 words). If the user already highlighted carefully, add little.
5. A standalone title line (ALL CAPS, or a bold line on its own) becomes `## Title` in normal case.

**B. Compress to note style.** Apply these rewrites in order; each must keep the fact:
1. Cut words that restate the subject, and trailing "which…", "making…", "that is…" clauses that only add tone. Keep conditions, numbers, exceptions and examples.
2. Use symbols for relations: "X and Y are identical / the same" → `X = Y`; "two or more" → `≥2`; "leads to / results in" → `→`; "compared with / versus" → `vs.`; "for example" → `e.g.`.
3. Put the term first: "A … is called X" → `***X***: …`.
4. Merge short sentences about the same concept into one paragraph joined with `;`.
5. Shorten only common words yourself ("operation" → "op", "maximum" → "max"). A subject-specific abbreviation is a Level-2 abbreviation: propose it in Phase 2, do not apply it.
6. Never drop a concept here. Removing content is pruning (Phase 3) and needs the user's approval.

**C. Show and get approval.** For each section (or batch of 3–5 short sections) show *before → after*, and run `estimate` on the draft before and after to report the lines saved. Apply only what the user approves. If the user says "do all sections without asking", apply them, then list what you changed.

**Worked examples**

Before (4 lines, no highlights):
```
JOINS (column operation) AND SET OPERATIONS (row operation)
Inner join combines rows from two or more tables based on matching values
Each ON clause specifies the join condition for the table being joined, making the query structure clearer. INNER JOIN and JOIN are identical
```
After (3 lines):
```
## Joins (column op) vs. Set Ops (row op)
***Inner Join***: combines rows of ≥2 tables ++on matching values++; INNER JOIN = JOIN. Each ON = join condition of the table being joined (clearer query).
```

Before (a whole sentence underlined, the term not marked):
```
++Osmosis is the movement of water across a semi-permeable membrane from an area of low solute concentration to an area of high solute concentration.++
```
After:
```
***Osmosis***: water moves across a ++semi-permeable membrane++, ++low → high solute++ concentration.
```

---

### Phase 2: Two-Stage Length & Style Evaluation
```bash
python3 "<skill_dir>/scripts/build.py" estimate "<work_dir>/draft.md" --pages <target_pages>
```
Fix any `style_diagnostics.style_warnings` (bullet wall, too many key phrases, too much orange, generic labels in orange, title colour in body text, unwrapped LaTeX) before going on. There is no warning for too little highlighting. `math` shows formula count, `tall_formulas` and `lines_saved_if_compacted`.

#### MANDATORY INTERACTIVE CHECKPOINT: stop and ask before condensing or building
Unless the user explicitly asked for a non-interactive run, STOP after `estimate` and ask:
1. **Target page count.** Show raw length, Pass-1 length and length after candidate abbreviations, with status (`FIT` ≤ 0.988 × target, `TIGHT_FIT` up to 1.000 × target, `OVERFLOW` above). One A4 page is the minimum unit.
2. **Which abbreviations to approve.** Show `tier2_abbreviation_candidates`. Candidates marked `"source": "defined_in_draft"` come from the user's own `Full Term (ABBR)` definitions. `"default_list"` ones come from a small built-in list.
3. **What to trim or compact** when the result is `TIGHT_FIT` / `OVERFLOW`: name specific low-yield blocks, tables or images.

---

### Phase 3: Interactive Co-Editing & Condensing
1. **Approved abbreviations only.** Write the approved pairs to `<work_dir>/abbr.json` (`{"Full Term": "ABBR"}`) and run:
   ```bash
   python3 "<skill_dir>/scripts/build.py" condense "<work_dir>/draft.md" --abbr-json "<work_dir>/abbr.json" --pages <target_pages>
   ```
   - Existing definitions in either order (`Full Term (ABBR)`, `ABBR (Full Term)`) are protected.
   - An approved term the draft never defines keeps its first use as `Full Term (ABBR)`.
   - The previous draft is saved as `draft.pre-condense.md`.
   - Use `--apply-default-tier2` only if the user approved the entire built-in list.
2. **Prune low-yield content** the user approved (obvious definitions, long worked examples, repeats).
3. **Pack orphan tails.** For each `orphan_tails_sample` entry (a last line holding only a few words), merge or tighten.
4. **Tune images & formulas.** Turn standalone images into same-side floats (`#right-35`), or pair narrow formula strips. Replace tall formulas by their `compact_latex` where the user agrees.
5. **Table ↔ inline.** Use compact tables for parallel comparisons; pack tiny 2-row tables inline.
6. **Under budget** (< 0.85 × target): offer worked-problem steps, formula summaries or larger diagrams.

---

### Phase 4: Build & Verify in the User's Working Directory
1. Build:
   ```bash
   python3 "<skill_dir>/scripts/build.py" build "<work_dir>/draft.md" -o "<pwd>/<CheatSheet_Name>.docx" --lang auto --pages <target_pages>
   ```
   `build` compiles the draft exactly as approved and never restyles it. It reports `missing_images` if any image file was not found.
2. Verify:
   ```bash
   python3 "<skill_dir>/scripts/build.py" verify "<pwd>/<CheatSheet_Name>.docx" --pages <target_pages>
   ```
   - **Real page check (opt-in, macOS + Microsoft Word):** `verify ... --render` measures the real layout in Word (`page_fit_source: "microsoft_word_render"`). It opens a copy from Word's sandbox folder (no file-access prompt); if Word is not running it starts hidden and quits afterwards, but if the user has Word open the copy opens inside their session, which interrupts them. `render.filled_pages` shows where the last text ends (e.g. `0.995`) and `render.spare_lines_approx` how many lines are left (negative = overflow). Offer it when the result is borderline; do not run it without the user's agreement.
   - Without `--render`, page fit comes from the line model, which is accurate to about ±0.025 pages on sheets this engine builds. `verify` reads the file's own font size, line spacing, margins and column width (`metrics.layout_measured_from_file`), so it also works on hand-made sheets; their fonts may differ from the calibrated Times New Roman / Songti, so treat it as less certain there. If `page_fit_source` is `line_model_estimate_uncertain`, tell the user the result is borderline and ask them to check in Word, or trim a few lines.
   - Do not run `--render` / `render` without the user's explicit agreement at that moment: it drives the user's Microsoft Word and can interrupt their work.
   - `all_passed` covers structural checks only: valid OpenXML, landscape, 4 columns, image/table bounds, page fit. Style heuristics are in `style_warnings` (`highlighting_selective`, `orange_bound_with_italic`, `bullet_ratio_within_limit`, `no_raw_latex_text`) with details in `highlight.warnings`; pass them on as suggestions, not failures. Pass `--style <work_dir>/style.json` when the user has overrides.
   - If the sheet overflows, go back to Phase 3 with the measured overflow (`spare_lines_approx`) and ask what to trim.
3. Report pages, last-column fill, images, tables, any style warnings, and a clickable `file://` link.
