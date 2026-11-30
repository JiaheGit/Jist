# Install guide for AI agents: Exam Cheat Sheet Builder

> You are an AI agent (Claude Code, Codex, Antigravity or similar). The person you are helping asked you to install this skill. They may have no technical background. Follow the steps below on their computer.

## What this skill is

`exam-cheatsheet` helps a student turn their own course notes (a Word document, Markdown/text notes with screenshots, or text pasted in chat) into a dense exam cheat sheet: a Microsoft Word `.docx`, A4 landscape, 4 columns. It takes over the tedious work (reordering, shortening wording, sizing pictures, fitting the page budget, formatting) and asks the student about every content decision. It is a study aid, not an automatic cheat-sheet generator.

- Repository: https://github.com/Jiahe1137602405/Skill-Exam_cheat_sheet_build_up
- Package: four skill folders in `plugins/exam-cheatsheet/skills/`: `exam-cheatsheet` (main skill and the engine `scripts/build.py`), `cheatsheet-estimate`, `cheatsheet-condense`, `cheatsheet-build`.
- Runs locally. No account, API key or internet service is needed after installation.

## How to talk to the person while installing

- Use plain words. Say what each step does and why ("I'm checking whether Python is installed; the skill needs it to create the Word file").
- **Ask before you install any software** (Python, Node.js, Git) or run anything with administrator rights (`sudo`, an installer). Never type their password for them.
- Do one step at a time and tell them the result. If something fails, explain what happened simply and offer the next option below; do not keep retrying the same command.
- Do not change anything unrelated (no shell settings, no other skills).

## Step 1: Find out the computer and the agent

1. Operating system: macOS, Windows or Linux.
2. Which agent you are, which decides the skills folder:

   | Agent | Skills folder |
   | :--- | :--- |
   | Claude Code | `~/.claude/skills/` |
   | Codex | `~/.codex/skills/` |
   | Antigravity | `~/.gemini/config/skills/` |

   On Windows, `~` is the user folder, e.g. `C:\Users\<name>\`.

## Step 2: Check Python 3 (required)

Run `python3 --version`. On Windows also try `python --version` and `py -3 --version`.

- Version 3.8 or newer: fine. Remember which command worked.
- Missing or older: tell the person the skill needs Python, ask whether to install it, then:
  - **macOS**: download the installer from https://www.python.org/downloads/ and let them run it (or `brew install python` if Homebrew is already installed).
  - **Windows**: download from https://www.python.org/downloads/ and tell them to tick **"Add python.exe to PATH"** on the first installer screen. Then open a new terminal and check again.
  - **Linux**: use the system package manager (e.g. `sudo apt install python3`), after asking.

No Python packages are needed (`numpy` is optional and only makes picture checks faster; do not install it unless they ask).

## Step 3: Install the skill (use the first option that works)

**Option A: one command (needs Node.js).** Check `npx --version`. If it works:

```bash
npx skills add Jiahe1137602405/Skill-Exam_cheat_sheet_build_up -a claude-code codex antigravity -g -y
```

**Option B: with Git.** Check `git --version`. If it works, clone to a temporary folder and copy the four skill folders:

```bash
git clone --depth 1 https://github.com/Jiahe1137602405/Skill-Exam_cheat_sheet_build_up.git <temp folder>
```

Then copy every folder inside `<temp folder>/plugins/exam-cheatsheet/skills/` into the skills folder from Step 1 (create it if it does not exist), and delete the temporary folder.

**Option C: without Node.js or Git.** Download https://github.com/Jiahe1137602405/Skill-Exam_cheat_sheet_build_up/archive/refs/heads/main.zip, unzip it, and copy the four folders from `plugins/exam-cheatsheet/skills/` into the skills folder, as in Option B. Delete the zip and the unzipped folder afterwards.

All three options must end with these four folders side by side in the skills folder:

```
<skills folder>/exam-cheatsheet/
<skills folder>/cheatsheet-estimate/
<skills folder>/cheatsheet-condense/
<skills folder>/cheatsheet-build/
```

If the person also uses another agent (e.g. both Claude Code and Codex), copy the folders into that agent's skills folder too, or use Option A, which installs for all three.

## Step 4: Check that it works

Run the engine's help with the Python command from Step 2:

```bash
python3 "<skills folder>/exam-cheatsheet/scripts/build.py" --help
```

It should print a list of commands (`extract-docx`, `estimate`, `build`, …). If it prints an error, show the person the first line of it and stop.

## Step 5: Tell the person how to use it

Tell them, in their language:

1. **Restart the agent** (close and reopen Claude Code / Codex / Antigravity) so it loads the new skill.
2. Open the agent in the folder that holds their notes, and ask in plain words, e.g.:
   - "Make a 1-page cheat sheet from `Stats_review.docx`."
   - "Turn `notes.md` and the screenshots in `slides/` into a 2-page cheat sheet."
   - "My cheat sheet is finished. Only fix the highlighting in `final.docx`."
3. The skill will ask them many specific questions (what to keep, which abbreviations, how big pictures should be). That is by design: deciding is how they review the course.
4. The finished sheet is a Word file saved in that folder. They can open it with Microsoft Word, WPS, Pages, LibreOffice or Google Docs. On a Mac with Microsoft Word, the skill can also check the real page layout in Word, but only after asking them.

## Updating later

- Installed with Option A: `npx skills update -g -y`.
- Installed with Option B or C: repeat the same option; replace the four folders.
