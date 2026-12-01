<div align="center">
  <img src="assets/brand/jist-lockup.png" width="420" alt="Jist 芥子" />
  <p><b>Your whole course, on one page.</b></p>
  <p>English · <a href="README_CN.md">中文</a></p>
  <a href="https://github.com/JiaheGit/Jist/stargazers"><img src="https://img.shields.io/github/stars/JiaheGit/Jist?style=flat-square" alt="Stars"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-PolyForm%20Noncommercial-blue.svg?style=flat-square" alt="License"></a>
</div>

## Why

**Jist** (say "gist") is a skill for AI coding agents (Claude Code, Codex, Antigravity) that turns your course notes into a dense, printable exam cheat sheet: a Microsoft Word (`.docx`) file, A4 landscape, 4 columns, 6 pt English / 5 pt Chinese.

The name has two halves. *Gist* is the essence of a thing. **芥子** (jièzǐ) is a mustard seed: in the Chinese saying 芥子纳须弥, a single mustard seed holds a whole mountain. That is the job: the gist of a whole course, inside one small page.

**You decide what goes on your cheat sheet. Jist does the boring part.** It works only from your own notes. Before anything is removed, merged, abbreviated or guessed, it brings you a concrete proposal to accept or change; the formatting it handles itself.

## Showcase

<table>
<tr>
  <td align="center" width="33%"><img src="assets/showcase/card-02.jpg" alt="Condense"><br><b>Condense</b><br><sub>68 pages of rough notes → 2 A4 pages</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/card-03.jpg" alt="Compare"><br><b>Compare</b><br><sub>scattered points → one table</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/card-04.jpg" alt="Formulas"><br><b>Formulas</b><br><sub>handwriting → Word equation</sub></td>
</tr>
<tr>
  <td align="center" width="33%"><img src="assets/showcase/card-05.jpg" alt="Drawings"><br><b>Drawings</b><br><sub>your sketch → a clean figure</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/card-06.jpg" alt="Print"><br><b>Print</b><br><sub>colour or mono, still clear</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/card-07.jpg" alt="In practice"><br><b>In practice</b><br><sub>dense, yet readable</sub></td>
</tr>
</table>

## Install

**Not technical? Ask your AI agent to do it.** Open Claude Code (or Codex / Antigravity) and send:

> Install the Jist exam cheat sheet skill for me by reading https://raw.githubusercontent.com/JiaheGit/Jist/main/INSTALL.md

The agent checks what your computer needs, explains each step in plain words, and asks before installing anything.

**Comfortable with a terminal?** One command (needs Node.js) installs the skill for all three agents:

```bash
npx skills add JiaheGit/Jist -a claude-code codex antigravity -g -y
```

Update later with `npx skills update -g -y`.

<details>
<summary>Other ways to install</summary>

**As a host plugin** (skills are then namespaced, e.g. `/jist:jist`):

```bash
# Claude Code (update: claude plugin update jist)
/plugin marketplace add JiaheGit/Jist
/plugin install jist@jist

# Codex
codex plugin marketplace add JiaheGit/Jist
codex plugin add jist@jist
```

**Manually**: copy the four folders in `plugins/jist/skills/` into your agent's skills folder (`~/.claude/skills/`, `~/.codex/skills/` or `~/.gemini/config/skills/`). Keep them side by side: the three smaller skills use the engine inside `jist/`.

</details>

**What your computer needs**
- **Python 3**. Nothing else to install; `numpy` is used only if you already have it.
- **Something to open `.docx` files**: Microsoft Word (best), WPS, Pages, LibreOffice or Google Docs.
- **Optional**: Microsoft Word on a Mac, for the real page-fit check. Without it, Jist uses its own length model.

## Use

**What you give it.** Jist is built for three kinds of input:

| Input | Example | What Jist does with it |
| :--- | :--- | :--- |
| **1. A rough Word draft** | `Stats_review.docx`: your notes, unformatted, with pictures and equations | Reads the text, headings, pictures (with their positions) and equations; a line you type as `# …` or `## …` is read as a note to the AI |
| **2. Text notes + a folder of pictures** | `notes.md` plus `slides/`: screenshots of slides, textbook pages, photos of handwritten formulas or sketches | Looks at every picture and places it next to the passage it belongs to |
| **3. Additions in the chat** | "Add this formula under *Regression*", a pasted photo, LaTeX from an AI chat | Adds it to the right section of the sheet you are working on |

Already have a finished sheet? Jist can also just fix its highlighting.

**What you get back:** one `.docx` cheat sheet, built to the page count you choose.

Just talk to your agent; no slash command needed:

- "Make a 1-page cheat sheet from `Stats_review.docx`."
- "Turn `notes.md` and the screenshots in `slides/` into a 2-page exam cheat sheet."
- "My cheat sheet is finished. Only fix the highlighting in `final.docx`."
- "帮我把这份复习笔记做成一页考试小抄（Word）。"

| Language | Body size | Support |
| :--- | :--- | :--- |
| English | 6 pt | complete |
| Chinese (简体 / 繁體) | 5 pt | complete |

The sheet is saved in the folder you are working in.

## What Jist does

Jist splits the work. **Your AI agent** reads, understands and rewrites; **Jist's instructions** decide when it must stop and ask you; **Jist's engine** (`build.py`) measures and lays out, the same way every time.

| Function | What happens | How it is checked |
| :--- | :--- | :--- |
| **Condense** | Lossless tightening, then note-style rewriting a few sections at a time, then only the abbreviations you approve | Page estimate after every stage: raw → tightened → abbreviated → final |
| **Compare** | Points spread across lectures become compact comparison tables | Column widths chosen for the fewest lines (`table-fit`) |
| **Formulas** | A photo of a handwritten formula, or LaTeX pasted from an AI chat, becomes a real, editable Word equation; unclear symbols are listed and asked | Unknown LaTeX is reported (`math-scan`); typed vs picture compared in lines (`transcribe-check`) |
| **Drawings** | Hand-drawn graphs, trees and networks are redrawn as clean figures, every label kept | Printed label size and lines saved (`redraw-check`); a side-by-side review page; swapped in only after you confirm |
| **Pictures** | Screenshots are cropped, typed out, split or resized | The printed text size of every picture is measured against a readable floor (4.5 pt English / 5 pt Chinese) |
| **Structure** | Lecture order, repeated ideas and your own `#` notes to the AI are reviewed before rewriting | `outline` and `redundancy` find them; `reorder` moves sections without changing a word |
| **Page fit** | You choose 1, 2, 3… A4 pages | Length model while editing; on a Mac with Word, the real layout and column-gap filling |
| **Print** | Colour and black-and-white versions; a highlight-only mode for a finished sheet | Highlight limits are checked so the important things stay rare |
| **You decide** | Content: a concrete proposal per decision, pointing to the exact spot in your own file; answer a whole list in one reply. Format: Jist leads and reports | The build refuses to run until enough real questions have been answered |

Nothing extra is printed: the sheet carries only your notes. A one-line credit sits in the Word file's properties (File → Info → Comments), never on the page.

## Background

During my bachelor's, every midterm and final came with the same ritual: making a cheat sheet. It overwhelmed me. Most of the hours didn't go into the course at all. They went into fixing format errors (tables breaking, screenshots that wouldn't fit, a column spilling onto a second page) and into agonising over how to condense each topic. Formulas were the worst part: I never learned to type them, so I pasted photos of my handwritten formulas, and those pictures ate up space I didn't have.

Then I noticed something. In the exam itself, I barely looked at the sheet. The real value had already happened while I was making it: deciding what mattered, cutting what didn't, seeing how the ideas connected. The cheat sheet was a way of learning; the paper was almost a by-product.

So I wanted to keep the learning and drop the suffering. Jist leaves every content decision with you and takes over the formatting grind, including turning handwritten formulas and sketches into real, compact Word equations and figures. I built it to help me survive my finals. I hope it helps you survive yours.

## Support

- If Jist helped you, give it a star or share it with a classmate.
- Found a problem or have an idea? Open an issue or a pull request.

<details>
<summary>For developers</summary>

- The skill instructions are in [`plugins/jist/skills/jist/SKILL.md`](plugins/jist/skills/jist/SKILL.md); the formatting grammar is in [`CHEATSHEET.md`](plugins/jist/skills/jist/CHEATSHEET.md).
- The engine is one standard-library Python script, `scripts/build.py` (run it with `--help` to see the commands).

</details>

## License

[PolyForm Noncommercial 1.0.0](LICENSE). Copyright (c) 2026 Jiahe.

- **Free for any non-commercial use:** personal study, students, schools, research. You may change Jist and share it (changed or not), as long as the licence and the copyright line go with it.
- **Not for sale:** selling Jist, or using it in a paid product or service, needs my permission. Open an issue to ask.
- **No warranty:** Jist comes as is.
