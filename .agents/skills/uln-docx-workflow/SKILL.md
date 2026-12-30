---
name: uln-docx-workflow
description: >-
  Use this skill when converting Markdown, grammar notes, handouts, or raw ULN
  text into formatted Microsoft Word (.docx) files, exporting PDF/PNG previews,
  running OOXML audits, or modifying ULN compiler formatting rules and fixtures.
---

# ULN to DOCX Workflow

## 1. Author Clean ULN Source
- Follow [prompt.txt](../../../prompt.txt) (including Section K for grammar handouts, formula boxes, examples, and bullet lists), `.agents/rules/docx-formatting-standards.md`, the shared **`docx-presentation`** skill (`C:\Users\ACER\Desktop\Mr.P Projects\.agents\skills\docx-presentation\SKILL.md`) for editorial handout layout craft, and universal `docx-pywin32-only.md` (always headless `pywin32` Word COM with `finally` teardown, staging files out of `Downloads`, and verifying rendered PDF numbering via PyMuPDF rather than raw `<w:t>` XML since Word auto-numbering uses `<w:numPr>`).
- **Match local format rules by default:** When converting scanned/raw sources to `.docx`, standardize headings, numbering (`Question #N.`), T/F tables (`Statements {align:left} | :True: | :False:`), British English spelling, and layout to local standards unless the user explicitly asks to preserve source formatting. Split multi-test packs into separate test `.docx` files plus a paired Answer Key `.docx`.
- **Isolated real-world signs, side-by-side body-sized notice cards & centered passage titles:** Never drop raw cropped scan rectangles into `[PIC]`. For sign questions, always search online first for a clean, watermark-free **isolated real-world sign graphic** (official ISO/traffic/safety SVG/PNG with zero background scenery, zero Vietnamese text, diversified across Prohibition/Mandatory/Warning/Public Info, and instantly clear for the target grade). For notice/announcement questions, render **compact real-exam graphic notice cards** placed **side-by-side** via `[TAB2] Question #N. What does the notice say? | [PIC: ...]` at the **exact vertical height of the Q + A–D options block** (`~2.5–2.8 cm` tall × `~6.7 cm` wide, short 2–3 line centered paragraphs, zero oversized standalone blocks or bulky bulleted `[BOX]` walls, diverse real-world notice genres rather than repeated opening-hours schedules, grade-suitable language, and mathematically verified rendered physical font size `>=` test body font size, e.g., `430 × 176 px` SVG with `23.5 px` body -> `11.1pt`). Always center Cloze and Reading passage titles (`[CENTER] **Title**` inside `[QUOTE]`) and follow exact Department of Education section/exercise naming (`I. LISTENING`, `II. LANGUAGE`, `III. READING`, `IV. WRITING`).
- Save transient `.uln` drafts and PNG previews in the scratch directory rather than the repository root.
- If the user asks to omit exercises, drop both the exercise blocks and their answer keys.
- Use `[FORMULA] ... [/FORMULA]` for all grammar formulas (renders a centered 4-rounded-corner box with aligned `(+)`/`(-)`/`(?)` columns; never cram explanations onto formula lines).
- Format all examples consistently with **NO box**: `***Ví dụ:***` (bold italic) + *italic* content (`[word]{b,i,u}` for target focus words). Put Vietnamese translations on the next flush-aligned line (`[P2] *(...)*`) whenever an inline translation would wrap onto line 2 anyway.
- Flatten hierarchy with flush-left bold `[P0]` sub-labels + authentic Word Wingdings editorial bullets (`❖ ` 4-diamond for primary points, `➢ ` 3D arrowhead for rules/sub-points, `✓ ` checkmark for checklists/signals, `- ` for lightweight examples) inside `[P1]`/`[P2]` (hanging indents, native `<w:sym w:font="Wingdings"/>` rendering, and `KeepWithNext` are handled natively by the compiler; avoid `+ `, dots `•◦▪●○`, and Markdown `* `).
- Insert `[PAGE_BREAK]` on its own line before any major section (`[H2]`, etc.) that should start cleanly on a new page.
- Strip emojis, em/en dashes, raw LaTeX, backticks, stray visible pipes, and unrequested citation or disclaimer notes.

## 2. Compile, Audit & Render Previews in One Command
Run the existing CLI from the repository root instead of writing a per-file Python script:

```powershell
py tools/uln_cli.py "<input.uln>" "<output.docx>" --compact --verify --preview-dir "<preview_dir>"
```

Useful flags in [uln_cli.py](../../../tools/uln_cli.py):
- `--compact`: tighter handout spacing, compact shading boxes, auto-sized dense text tables, default `11.0pt` and margins `1.0 / 1.0 / 1.5 / 1.0 cm` (standard mode uses Nghị định 30/2020/NĐ-CP: `2.0 / 2.0 / 3.0 / 1.5 cm`).
- `--size <pt>` and `--margin-top/--margin-bottom/--margin-left/--margin-right <cm>`: override defaults without editing code.
- `--verify`: runs `audit_docx()` (ZIP CRC, ULN tag leaks, inline `{...}` leaks, stray `*`, bullet dots, em/en dashes, pipes, LaTeX, backticks, emojis, `<blank>` tags) and exits non-zero if any issue is found.
- `--pdf` / `--preview-dir <dir>`: exports PDF safely (auto-staging when targeting `Downloads`) and renders PNG pages via PyMuPDF.
- `--no-shading` / `--no-page-numbers`: turn off default subtle shading (`#ECEFF4` table headers, `#F7F8FA` rich callout boxes) or footer page numbers.

Locked output safety: when the target `.docx` in `Downloads` is currently open in Word, `uln_cli.py` writes to a timestamped fallback instead of crashing.

## 3. Visually Verify Previews
- Read key rendered `page_*.png` files (at minimum page 1, pages containing headings with IPA/tables/boxes, and the last page) to confirm:
  1. Clean page balance with no tiny 1-3 line trailing spillover page. Adjust `--size`, margins, or concise wording in the `.uln` file and re-run `uln_cli.py` if needed.
  2. Proper heading capitalization and lowercase IPA symbols inside `/.../`.
  3. Clean `- ` and `› ` hanging indents, crisp centered 4-rounded-corner `[FORMULA]` boxes, consistent box-free `***Ví dụ:***` italic examples, zero ragged mid-translation line wraps, and intact table borders.
- Check that no headless `WINWORD` process (`MainWindowHandle -eq 0`) remains after completion.

## 4. When Changing Core Formatting Code
1. Apply the minimal surgical fix in `core/` or `renderers/` (keeping the XML fast path in `ooxml_builder.py` and Word COM fallback paths in sync).
2. Update [prompt.txt](../../../prompt.txt) if syntax or renderer contract changed.
3. Add or update coverage in [uln_format_fixtures.json](../../../tests/uln_format_fixtures.json) (currently 33 fixtures).
4. Syntax-check modified Python modules with `py -m py_compile ...` and compile the full fixture suite to confirm 0 audit errors and embedded raw ULN round-trip via `extract_raw_uln()`.
5. Commit explicitly staged tracked files (never `settings.json`) and push to `origin main`.
