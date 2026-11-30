# Exam Cheat Sheet Builder

**You decide what goes on your cheat sheet. The AI does the boring part.**

Made by [Jiahe](https://github.com/Jiahe1137602405) · [PolyForm Noncommercial License](LICENSE)

A skill for AI coding agents (Claude Code, Codex, Antigravity) that helps you turn your course notes into a dense, printable exam cheat sheet: a Microsoft Word (`.docx`) file, A4 landscape, 4 columns, small print (6 pt English / 5 pt Chinese).

## What it is, and what it is not

Making a cheat sheet is one of the best ways to review a course. Deciding what matters, what to cut and how ideas connect is where the learning happens. The painful part is everything around it: reordering lecture notes, shortening sentences, resizing screenshots, fixing tables, and fighting Word until it all fits on one page.

This skill takes over that painful part. It is **not** a "make me a cheat sheet" button:

- It works only from **your** notes. It does not invent content.
- It **asks you** before anything is removed, merged, abbreviated or guessed, and it points to the exact spot in your own file (page, heading, first words) so you can answer quickly.
- You stay in charge of the page budget: 1, 2, 3… A4 pages.

## How a session goes

1. **Give it your notes**: a rough Word document, a Markdown/text file with a folder of screenshots, or pasted text in chat.
2. **Structure check**: it shows sections that are out of order, ideas that appear twice, and the notes you left for the AI (a line you type as `# …` or `## …` in Word). You decide.
3. **Rewrite in note style**: full sentences become short notes, a few sections at a time. You approve each batch and which terms get highlighted.
4. **Pictures**: it measures whether the text in each screenshot will still be readable when printed small, and offers to type it out, crop it or resize it. You choose.
5. **Fit the page budget**: it estimates the length and asks which abbreviations to use and what to trim if it is too long.
6. **Build**: you get the Word file (plus a black-and-white copy if you want one), checked for page count and layout.

## What it does for you

- **Restructuring**: puts lectures back in course order, finds repeated explanations, and moves sections without changing a word.
- **Note-style rewriting**: shortens wording, packs lists into compact lines or small tables, and suggests abbreviations you approve one by one.
- **Clean formatting**: class titles as a coloured banner, blue sub-headings, orange for key named concepts, blue underline for the phrase to remember. Highlights are kept selective so the important things stand out.
- **Formulas**: written as real, editable Word equations (also from formula screenshots or LaTeX pasted from an AI chat).
- **Pictures**: crops blank margins, keeps pictures readable, and wraps text beside them so no space is wasted.
- **Tables**: sets column widths so each table takes as few lines as possible.
- **Page fit**: estimates the length while you edit; on a Mac with Microsoft Word it can also check the real layout in Word.
- **Black-and-white copy**: a mono version for printers without colour.
- **Nothing extra printed**: the sheet carries only your notes. A one-line credit to this project sits in the Word file's properties (File → Info → Comments), never on the page.
- **Already have a finished sheet?** It can change only the highlighting and colours of an existing `.docx`, without touching your text or layout.

## Install

**Not technical? Ask your AI agent to do it.** Open Claude Code (or Codex / Antigravity) and send:

> Install the exam cheat sheet skill for me by reading https://raw.githubusercontent.com/Jiahe1137602405/Skill-Exam_cheat_sheet_build_up/main/INSTALL.md

The agent checks what your computer needs, explains each step in plain words, and asks before installing anything.

**Comfortable with a terminal?** One command (needs Node.js), installs the skill for all three agents:

```bash
npx skills add Jiahe1137602405/Skill-Exam_cheat_sheet_build_up -a claude-code codex antigravity -g -y
```

Update later with `npx skills update -g -y`.

<details>
<summary>Other ways to install</summary>

**As a host plugin** (skills are then namespaced, e.g. `/exam-cheatsheet:exam-cheatsheet`):

```bash
# Claude Code (update: claude plugin update exam-cheatsheet)
/plugin marketplace add Jiahe1137602405/Skill-Exam_cheat_sheet_build_up
/plugin install exam-cheatsheet@exam-cheatsheet

# Codex
codex plugin marketplace add Jiahe1137602405/Skill-Exam_cheat_sheet_build_up
codex plugin add exam-cheatsheet@exam-cheatsheet
```

**Manually**: copy the four folders in `plugins/exam-cheatsheet/skills/` into your agent's skills folder (`~/.claude/skills/`, `~/.codex/skills/` or `~/.gemini/config/skills/`). Keep them side by side: the three smaller skills use the engine inside `exam-cheatsheet/`.

</details>

### What your computer needs

- **Python 3**. Nothing else to install; `numpy` is used only if you already have it.
- **Something to open `.docx` files**: Microsoft Word (best), WPS, Pages, LibreOffice or Google Docs.
- **Optional**: Microsoft Word on a Mac, for the real page-fit check. Without it, the skill uses its own length model (accurate to about ±0.025 page).

## Start using it

Just talk to your agent. For example:

- "Make a 1-page cheat sheet from `Stats_review.docx`."
- "Turn `notes.md` and the screenshots in `slides/` into a 2-page exam cheat sheet."
- "My cheat sheet is finished. Only fix the highlighting in `final.docx`."
- "帮我把这份复习笔记做成一页考试小抄（Word）。"

The sheet is saved in the folder you are working in.

## For developers

- The skill instructions are in [`plugins/exam-cheatsheet/skills/exam-cheatsheet/SKILL.md`](plugins/exam-cheatsheet/skills/exam-cheatsheet/SKILL.md); the formatting grammar is in [`CHEATSHEET.md`](plugins/exam-cheatsheet/skills/exam-cheatsheet/CHEATSHEET.md).
- The engine is one standard-library Python script, `scripts/build.py` (run it with `--help` to see the commands).
- Tests: `python3 tests/run_all_tests.py`. Situations 1–5 use private course material that is not in this repository and are reported as SKIPPED without it; add `CHEATSHEET_TEST_RENDER=1` to also compare the length model with real Word layout (macOS + Word).

## License

[PolyForm Noncommercial 1.0.0](LICENSE)
