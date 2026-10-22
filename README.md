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
  - `cheatsheet-condense` (Interactive 6-lever condensing & Level-2 abbreviation co-editor)
  - `cheatsheet-build` (OpenXML `.docx` compiler & verifier)

## Installation Across Agents
- **Antigravity / Codex / Claude Code**: Copy or symlink `plugins/exam-cheatsheet/skills/*` into your local skills directory (`~/.gemini/config/skills/`, `~/.codex/skills/`, or `.claude/skills/`).
