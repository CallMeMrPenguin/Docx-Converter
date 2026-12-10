---
trigger: always_on
description: Typography, bullet symbols, emphasis, character hygiene, and clean-heading rules for all ULN and DOCX deliverables in this workspace.
---

# DOCX & ULN Formatting Standards

## Layout & Block Tags
- Default font: `Times New Roman`. Compiler margin settings are always in **cm** (never inches).
- **Font size bounds (strict):** Minimum font size anywhere in generated `.docx` files is **`11pt`** (body text, table cells, legends, TOC entries, and footer page numbers — never shrink dense tables below `11pt`). Maximum normal font size is **`13pt`**, with the exception that **major headings** (`[TITLE]`, `[H1]`, major `UNIT` headings) may be **1 size larger (`14pt`)**.
- **Native Word Table of Contents:** Always use Word's built-in dynamic Table of Contents field via **`[TOC]`** (or **`[TOC: 1-1]`** / **`[TOC: 1-2]`** backed by `doc.TablesOfContents.Add(...)` with dot leaders, hyperlinks, and live `F9` update) — never build a manual `[TABLE]` filled with hard-coded page numbers. Use `[TITLE]` for the document title and `[CENTER]` for the `MỤC LỤC` label so they do not list themselves inside `[TOC]`.
- **Major headings centered:** Center-align major document headings and `UNIT` / `BÀI` / `CHAPTER` / `PART` headings (`Alignment = 1`, native Word `Heading 1` / `Heading 2`).
- **No borderless tables (`[TABLE: borderless]` is forbidden).** Use native paragraph tab stops (`[TAB2]`, `[TAB3]`, `[TAB4]`) for side-by-side layouts and reserve `[TABLE] ... [/TABLE]` strictly for visible bordered grid tables.
- Reading passages, articles, stories, emails, and dialogues with narrative text must always use `[QUOTE] ... [/QUOTE]`, never `[BOX]`.
- Use `[BOX] ... [/BOX]` only for grammar formulas, rule callouts, example blocks, or framed word banks.
- Use standalone `[PAGE_BREAK]` (aliases `[PAGEBREAK]`, `[PB]`) on its own line when a section must start at the top of a new page without adding blank paragraphs.
- `[H1]` and `[H2]` preserve standalone IPA slash tokens (e.g., `/æ/`, `/ɑː/`, `/e/`, `/h/`, `/r/`) automatically. `[H3]` applies Vietnamese sentence case when diacritics are present and preserves intentional ALL-CAPS tokens (e.g., `AT`, `ON`, `IN`, `KHÔNG`, `IELTS`, `THCS`).

## Bullets & Nesting
- Use literal **`- `** for level-1 bullets (`[P1] - ...`) and literal **`+ `** for level-2 sub-bullets (`[P2] + ...`), both in body text and inside multi-line `[BOX]` callouts.
- Never use bullet dot characters (`•`, `◦`, `▪`, `●`, `○`) or Word native `<w:numPr>` auto-bullets for bullet lists.
- Never use Markdown `* ` list bullets in ULN output.

## Emphasis & Highlighting
- When the user asks to "highlight" text in a document, **bold** it (`**text**` or `[text]{hl}`). Do not apply yellow background highlight (`{bg:yellow}`) unless explicitly requested.
- Format target synonym/antonym vocabulary words (in reading passages and stems) and target grammar focus words in example boxes as **bold + underlined** (`[word]{b,u}`).
- Format pronoun reference targets inside reading passages as **bold** (`**they**`).
- Close `*...*` cleanly around nested `[word]{b,u}` or `**word**` spans so no stray literal `*` leaks into DOCX output (e.g., `*There is a book* [on]{b,u} *the desk.*`).

## Character & Text Hygiene
- No emojis unless verbatim in the raw source text.
- No em-dashes or en-dashes; use a standard ASCII hyphen (`-`).
- No visible vertical pipes (`|`) in prose, headings, subtitles, or non-word-bank callout boxes (`|` is strictly a ULN delimiter inside `[TABLE]`, `[TAB2-4]`, `[OPT]`, and framed word banks).
- No raw LaTeX (replace `$\rightarrow$` with Unicode `→`, etc.) and no raw Markdown backticks.
- Preserve strict spelling and IPA accuracy (prefer British English consistent with Global Success textbooks: `neighbour`, `colour`, `speciality`, `favourite`, `centre`, `organise`, `prioritise`, `memorise`, `recognise`, `snorkelling`, `travelling`, `programme`, `apologise`, `behaviour`, `liveable`).

## Zero Unrequested Notes
- Never add unrequested explanatory subtitles, numbering/scoring disclaimers, audio-path hints, textbook/grade/unit/page citation tags, or design commentary inside generated documents unless explicitly requested or verbatim in the source.
- Keep headings plain and literal (e.g., `A. LISTENING`, `B. LANGUAGE, READING & WRITING`, `Ví dụ:`). Report caveats, citations, and audit results in chat only.
