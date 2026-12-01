# CHEATSHEET.md — Design System & Markdown Grammar Reference

This document defines the OpenXML design tokens of the 4-column A4 Landscape cheat sheet and the Markdown grammar used in `draft.md`. Examples come from several subjects; they illustrate syntax only.

---

## 1. Page Setup & 4-Column Grid (`w:sectPr`)

| Parameter | OpenXML Value | Physical Measurement |
| :--- | :--- | :--- |
| **Paper Size** | `w:pgSz w="16838" h="11906" orient="landscape"` | A4 Landscape (`29.7 cm × 21.0 cm`) |
| **Margins** | `w:pgMar top="454" right="454" bottom="454" left="454"` | `0.8 cm` (`8 mm`) on all 4 sides |
| **Header / Footer** | `header="0" footer="0" gutter="0"` | `0 cm` |
| **Columns** | `w:cols num="4" space="176"` | 4 equal columns, `0.31 cm` gap |
| **Single Column Width** | `3850 dxa` (`2,444,750 EMU`) | `6.79 cm` (`192.5 pt`) |
| **Table Total Width** | `3840 dxa` (`TableGrid`) | Fits 100% inside 1 column |

---

## 2. Language Typography Presets (`6pt` EN vs. `5pt` CN) & Fit Thresholds

| Token | English Preset (`--lang en`) | Chinese / Mixed Preset (`--lang zh`) |
| :--- | :--- | :--- |
| **Word Font Size** | **`6 pt`** (`w:sz val="12"`) | **`5 pt`** (`w:sz val="10"`, size `5` in Word) |
| **Line Spacing** | **`7 pt` exact** (`w:spacing line="140" lineRule="exact"`) | **`6 pt` exact** (`w:spacing line="120" lineRule="exact"`) |
| **ASCII / HAnsi Font** | `Times New Roman` | `Times New Roman` |
| **East Asia (CJK) Font** | `Songti SC` (`宋体`) | `Songti SC` (`宋体`) |
| **Lines per Column** | `78.55 lines` | `91.65 lines` |
| **Lines per A4 Page (4 cols)** | **`314.2 lines / page`** (~78 chars/line) | **`366.6 lines / page`** (~42 CJK chars/line) |
| **Safe `FIT` Threshold (`<= 0.988p`)** | **`<= 310.5 lines`** (`<= 0.988 pages`) | **`<= 362.2 lines`** (`<= 0.988 pages`) |
| **`TIGHT_FIT` Zone (`0.988–1.000p`)** | `310.6 – 314.2 lines` (trim 4–8 lines for safety) | `362.3 – 366.6 lines` (trim 5–10 lines for safety) |

The line model is accurate to about ±0.025 pages against real Word layout; `verify` measures the real layout in Microsoft Word when it is available.

---

## 3. Visual Hierarchy & Markdown Syntax in `draft.md`

| Visual Role | Word Styling | Markdown in `draft.md` | Example |
| :--- | :--- | :--- | :--- |
| **1. Class / module / week title** | Banner: white bold on teal `#3C898A` (mono: black bold on light grey) | `# Title` | `# 1. Regression Framework (Notes 1–2)` |
| **2. Concept header** | Blue `#215E99` bold (or the user's `style.json` heading colour) | `## Header` (`###`+ renders the same) | `## Normal Forms` |
| **3. Inline concept header** | Blue bold lead + black body | `## Lead:: body` or `[blue-b:Lead]` | `## Mitosis:: one division, 2 identical diploid cells` |
| **4. Named concept** (about one per subsection) | Orange `#E97132` bold + italic | `***Term***` (`**Term**` renders the same) | `***ACID***: Atomicity, Consistency, Isolation, Durability` |
| **5. Exam takeaway** (0–1 per paragraph) | Blue underline | `++text++`; `++**Model**++` = bold + underline | `the ++p-value++ is P(data this extreme ∣ H~0~)` |
| **6. Label / black bold phrase** | Black bold | `__Bold Phrase__`, or `[b:text]` for identifier-like text | `__Why:__ …`, `__Exam tip__: show units` |
| **7. Subscript / superscript** | `vertAlign` | `~sub~` / `^sup^` (no spaces inside) | `H~2~O`, `x^2^`, `σ^2^` |
| **8. Literal text** | Plain | `` `code span` `` or `\+ \* \_ \~ \^` | `` `SELECT * FROM t` ``, `\~5%` |
| **9. Formula** | Native Word equation (Cambria Math) | `$LaTeX$` | `$\hat{\beta}_1 = \frac{\sum (x_i-\bar{x})(y_i-\bar{y})}{\sum (x_i-\bar{x})^2}$` |
| **10. Note to the AI** | Never printed | `<!-- ai-note: … -->` (from Word: a paragraph typed as `# …` / `## …`) | `<!-- ai-note (section): prof stressed this, keep examples -->` |

**Parsing rules**
- Blank lines are ignored; they never become empty Word lines.
- A marker that directly follows a letter or digit is literal: `C++`, `2**10`, `x~1`, `my__var` need no escaping.
- `~` / `^` pairs with whitespace inside are literal: `~5 to ~10 units` stays as typed.
- Python dunders in double underscores (`__init__`, `__repr__`, `__post_init__`) are literal; use `[b:...]` if you really want such text in black bold. A plain word (`__undirected__`) is black bold.
- A `$formula$` inside a styled span (`++the test $t=b_1/SE$ decides++`) is lifted out of the span: it prints as a real equation and the text around it keeps the span's style.
- `~sub~` and `^sup^` work inside every styled span (`__Why c~i~≥0:__`, `++B^-1^b++`, `***x~1~***`).
- Formulas: `$…$` opens on a non-space and closes on a non-space not followed by a digit, so `costs $5 and $10` stays text. `$$…$$`, `\(…\)` and `\[…\]` are not parsed: `math-scan --apply` rewrites them (and bare LaTeX) to `$…$`. Supported LaTeX: `\frac` `\sfrac` `\sqrt[n]{}` `_` `^` `\sum` `\prod` `\int` (limits beside the symbol), `\hat` `\bar` `\tilde` `\vec` `\dot` `\overline`, `\left( … \right)`, `\text{}` `\mathrm{}` `\mathbf{}`, `\log` `\max` `\lim` …, `cases`, `matrix`/`pmatrix`/`bmatrix`/`vmatrix`, Greek letters, common operators and arrows; Unicode symbols may be typed directly. Unknown commands print literally and are reported by `math-scan`.
- Formula height: plain symbols and simple sub/superscripts fit the normal exact line. A paragraph with a taller formula (stacked fraction, root over a fraction, cases, matrix) gets an exact line height sized to its tallest formula plus "space after" for the part below the baseline, so nothing is clipped or overprinted (checked in Word PDF output). That height applies to every printed line of the paragraph, so put a tall formula in a short paragraph. `estimate` counts it (within ~0.02 pages of Word on a formula-heavy test sheet). Never use an "at least" line for math: Word then gives every such line ~2.2 lines. `a/b` keeps a fraction on one line.
- Comment lines (`<!-- … -->`) never print and count zero lines.
- Tables: `| a | b |` rows with a `| --- |` separator; write `\|` for a literal pipe in a cell. `<!-- table-cols: 1100,2740 -->` above a table sets column widths (they must sum to 3840).
- Narrow tables can float: `<!-- table-float: right 1960 -->` above a table makes it 1960 dxa wide at the right side, and the next text of the same section wraps beside it. `table-fit` suggests it (`float_hint`) when a table keeps its line count at ≤ 55% of the column; put the floated table *before* the paragraphs that should wrap beside it.

---

## 4. Style Rules

### Rule A: No bullet walls (≤ 8% bullets)
- Word bullets indent by `144 dxa` and give every short item its own line. Prefer:
  1. **Inline run-on packing**: `__Assumptions:__ 1. independence 2. normality (n ≥ 30 via CLT) 3. equal variance.`
  2. **Flush-left lines** without `- ` when items need separate lines.
  3. **Compact tables** for 3+ items with parallel attributes.

### Rule B: Highlights are selective
- Orange (always bold + italic) marks **named concepts** only (`***Central Limit Theorem***`, `***Opportunity Cost***`, `***Krebs Cycle***`), about one per subsection. Generic labels (`Why:`, `Model:`, `Definition:`, `Exam trap:`) are black bold `__…__`. Code keywords and ratios (`SELECT`, `1:N`) are never orange.
- Blue underline marks 0–1 exam takeaway per paragraph (about 10% of the text), a formula as one piece.
- `estimate` and `verify` warn when key phrases exceed 15% of body text or 1 per paragraph, when orange exceeds 1 per 2 paragraphs, on generic labels in orange, and when the title colour is used as bold inside body text. They never warn about too little highlighting.
- The user may override colours with `style.json` (see SKILL.md, "Colour scheme and user overrides").

### Rule C: Compact code
- Do not leave trivial delimiters (`BEGIN`, `END;`, `)`, `}`) on their own lines; pack short code onto 1–3 dense lines, inside backticks when it contains `*`, `_` or `+`.

---

## 5. Image Layout Modes

Put image tags at the start of the paragraph they belong to.

1. **Side float `#right-<pct>` / `#left-<pct>`** (12–48% of column width)
   - `![](assets/boxplot.png#right-30) ***Box plot***: median, IQR, whiskers = 1.5×IQR`
   - Keep consecutive side floats on the **same side**; two small related images can share one paragraph (`![](a.png#right-30) ![](b.png#right-30) text`). The engine aligns overlapping floats, staggers them vertically, caps their height and keeps them clear of tables.
2. **Full-column diagram `#full` (or `#w<pct>`)**
   - `![](assets/er.png#full) ***ER Diagram: Library System***`. The diagram is scaled (never squashed) to at most 9.9 lines high and sits below the heading text.
3. **Inline picture `#inline` / `#inline-<pct>`**
   - `![](assets/f1.png#inline) ![](assets/f2.png#inline)`: in-line pictures; consecutive narrow formula strips are paired 2 per row.
4. **Exact anchor `#anchor:cx=…,cy=…,relH=…,offH=…,relV=…,offV=…`**
   - Written by `extract-docx` to preserve floating images from an existing `.docx`. Widths beyond one column are clamped.

---

## 6. Picture Readability (Phase 1.7) & Question Gate: Quick Reference

| Command | Does | Writes |
| :--- | :--- | :--- |
| `trim-images draft.md [--apply]` | Crops blank margins; content keeps its printed size | `assets/_untrimmed/`, `draft.pre-trim.md` |
| `image-check draft.md [--plan-json p.json] [--floor-pt 4.5]` | Measures text in every picture, printed size now, readable width, 5 flags | report only (+ ledger) |
| `image-check draft.md --apply --only a.png b.png` | Resizes the approved pictures to the readable width | `draft.pre-image-check.md` |
| `transcribe-check draft.md --swaps-json s.json [--apply]` | Typed vs. picture (vs. readable picture if unreadable) | `draft.pre-transcribe.md` |
| `redraw-check draft.md --redraws-json r.json [--apply]` | Hand-drawn sketch vs. clean redraw: printed label pt, lines; applies only `"confirmed"` redraws | `_review/redraws.html`, `draft.pre-redraw.md` |
| `split-image draft.md --spec-json sp.json [--apply]` | Drawing pieces stay pictures, title/caption pieces become typed | `assets/<name>__partN.png`, `draft.pre-split.md` |
| `log-question <work_dir> --part A-E --question "…" [--about x]` / `--id qN[,qM…] --answer "…"` | Records a question and the user's reply | `questions.json` |
| `question-gate draft.md` | Answered vs. minimum per part; `build` runs it and refuses (exit 2) when short | — |
| `table-fit draft.md [--apply] [--only N]` | Fewest-lines column widths per table (`lines_now` → `lines_best`) + `wording_hints` (cells a few characters over a line) | `<!-- table-cols -->` comments, `draft.pre-table-fit.md` |
| `locate draft.md --text "…" \| --line N \| --image a.png [--box l,t,r,b]` | Where it is in the user's own file (page, heading, Cmd+F phrase, table row, picture number / original screenshot name, region); put its `say` first in every question | `_locate/<pic>_<box>_where.png` + `_zoom.png` |

| Readable floor | English 4.5 pt · Chinese 5 pt (sheet body 6 / 5 pt) |
| :--- | :--- |
| Printed font size of a picture's text | ink height px ÷ 0.95 × printed width ÷ picture width px |
| Column width | 192.5 pt (6.79 cm) |

| Flag | Criterion |
| :--- | :--- |
| `1_mostly_text` | ≥ 80% of the ink is text, no large drawing |
| `2_separable_text` | Title/caption/notes above or below the drawing, set off by ≥ ~1 line of space |
| `3_unreadable` | Smallest essential text < floor now |
| `4_cannot_fit_column` | < floor even at full column width |
| `5_bigger_than_needed` | ≥ 1.25 × floor and shrinking saves ≥ 1 line |

| Question part | Minimum answered questions |
| :--- | :--- |
| A structure | 1 per check with findings, ≥ 2 |
| B rewriting & highlighting | 1 (first batch; later batches reported, not asked) |
| C pictures | 1 per flagged picture and 1 per redraw (`--about <picture>`) |
| D page budget | 1 + ⌈abbreviation candidates ÷ 8⌉ (≥ 1) + ⌈lines over ÷ 20⌉ + 1 if under 85% |
| E doubts | 1 per doubt (`--about`) |
| Total | sum, ≥ 8. Rubber-stamp ("Is this OK?"), unanswered and duplicate questions do not count |
