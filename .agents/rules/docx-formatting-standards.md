---
trigger: always_on
description: Typography, bullet symbols, emphasis, character hygiene, and clean-heading rules for all ULN and DOCX deliverables in this workspace.
---

# DOCX & ULN Formatting Standards

## Conversion, Consistency & Asset Rules
- **Local format rules take precedence by default:** Whenever converting scanned images, PDFs, or raw text into `.docx`, ALWAYS normalize structure, headings, question numbering (`Question 1.` consistently), section titles, T/F tables, spacing, margins, and typography to these local `JSON TO DOCX CONVERTER` rules — never copy inconsistent or messy source formatting unless the user explicitly states to copy the source format verbatim.
- **Multi-test packets:** Split multi-test packets into **separate `.docx` files** (one test per file) plus a paired **Answer Key `.docx`** file, rather than merging all tests into one combined document, unless the user explicitly asks for a single merged file.
- **Signs & notices (isolated real-world sign graphics first + notice font-size floor):**
  - **Signs:** Never embed raw cropped scans, and **ideally find an isolated real-world sign graphic online** — a real existing official/standard sign plate (e.g., ISO 7010, Vienna Convention, OSHA/ANSI, MUTCD, official park/school/safety sign SVG/PNG on a clean transparent or white background, **just the sign itself with zero photo background clutter**) instead of drawing/inventing one from scratch. **Zero Vietnamese text** inside signs for English exams (English-only or zero-text universal pictograms). Across multi-test packs, **diversify across all sign categories** (Prohibition, Mandatory, Warning/Caution, and Public Information/Traffic — never only prohibition signs), and **match cognitive clarity to the target grade** (for Grade 6–7, choose concrete signs whose meaning is obvious at first glance, never overly abstract symbols). Visually verify every downloaded sign before embedding; fall back to clean high-DPI vector recreation **only** if no clean, isolated, watermark-free real sign graphic matches online.
  - **Notices / announcements:** Render as **compact real-exam graphic notice cards** placed **side-by-side with the question + options block** (`[TAB2] Question #N. What does the notice say? | [PIC: ...]`) sized to match the **exact vertical height of the Q + A–D options block** (`~2.5–2.8 cm` tall × `~6.7 cm` wide for 5 lines — NEVER oversized standalone `9.0 cm` blocks or bulky full-width bulleted `[BOX]` lists). Style like authentic door signs, memo cards, header-bar plaques, or bold double-bordered exam boxes with **short 2–3 line centered paragraphs**. Calibrate the SVG `viewBox` (e.g., `430 × 176 px` with `23.5 px` body font) so the rendered physical font size of notice text **is NEVER smaller than the test's body font size** (`source_font_px * (displayed_width_pt / source_width_px) >= test_font_size_pt`, e.g., `>= 11.0pt` on an `11pt` test, confirmed visually in PDF previews). Across multi-test packs, **diversify real-world notice genres** (Lost & Found, Out of Order/Maintenance, Shop Closure/Redirect, Special Offer/Sale, Bus Ticket Check, Beach/Weather Safety, Free Admission, Club Equipment, Wildlife Warning, Library Rules — never repeat opening-hours schedules) and keep vocabulary/grammar strictly suitable for the target grade's CEFR band.
- **Table statement alignment:** Never apply `:Header:` centering to wide text/statement columns in `[TABLE]` (e.g., always write `[TH] Statements {align:left} | :True: | :False:` — never `:Statements:`), so numbered statements always render cleanly left-aligned while narrow `True`/`False`/`Key` columns stay centered.

## Layout & Block Tags
- Default font: `Times New Roman`. Compiler margin settings are always in **cm** (never inches).
- **Page margins (strict, highest-to-lowest selection):** Use **only** `2.0 cm` (`20 mm`), `1.5 cm` (`15 mm`), `1.0 cm` (`10 mm`), or official Vietnam administrative law standard (**Nghị định 30/2020/NĐ-CP**: Portrait top/bottom `2.0 - 2.5 cm`, left `3.0 - 3.5 cm`, right `1.5 - 2.0 cm`; Landscape top `3.0 - 3.5 cm`, bottom `1.5 - 2.0 cm`, left/right `2.0 - 2.5 cm`). Always try margins from **highest to lowest** (`2.0 -> 1.5 -> 1.0 cm`) and keep the highest margin that prevents awkward wrapping so tables do not leave excessive empty whitespace. Never pick irregular margin decimals such as `0.72`, `0.90`, `1.25`, `1.3`, or `1.4 cm`. Keep `HeaderDistance` and `FooterDistance` at `0.5 cm` (for `1.0 - 1.5 cm` margins) or `1.0 cm` (for `>= 2.0 cm` margins).
- **Clean paragraph & table-cell numbers (strict):** All paragraph settings (`SpaceBefore`, `SpaceAfter`, `LineSpacing`, `LeftIndent`, `FirstLineIndent`, `TabStops`, and font sizes) must use clean whole integers or `.5` increments (e.g., `0`, `0.5`, `1.0`, `1.5`, `2.0`, `3.0`, `4.0`, `6.0`, `12.0 pt`; Single `1.0` or `1.5` line spacing; `0.5` / `1.0` / `1.5 cm` indents). Never use awkward decimals such as `0.2`, `0.4`, `0.6`, `0.8`, `0.92`, `0.96`, `1.16`, or `1.4 cm`. Keep table cell padding balanced and visibly even (`0.15 cm` top/bottom symmetric with `vAlign=center`; `0.25 cm` left/right so text sits comfortably away from borders without leaving wide empty voids).
- **Font size bounds (strict):** Minimum font size anywhere in generated `.docx` files is **`11pt`** (body text, table cells, legends, TOC entries, and footer page numbers — never shrink dense tables below `11pt`). Maximum normal font size is **`13pt`**, with the exception that **major headings** (`[TITLE]`, `[H1]`, major `UNIT` headings) may be **1 size larger (`14pt`)**.
- **Native Word Table of Contents:** Always use Word's built-in dynamic Table of Contents field via **`[TOC]`** (or **`[TOC: 1-1]`** / **`[TOC: 1-2]`** backed by `doc.TablesOfContents.Add(...)` with dot leaders, hyperlinks, **bold** entries, and live `F9` update) — never build a manual `[TABLE]` filled with hard-coded page numbers. Use `[TITLE]` for the centered document title and left-aligned `[H2] MỤC LỤC` (`Alignment = 0`) so neither lists itself inside `[TOC: 1-1]`.
- **Major headings & reading passage titles centered:** Center-align major document headings, `UNIT` / `BÀI` / `CHAPTER` / `PART` headings (`Alignment = 1`, native Word `Heading 1` / `Heading 2`), and **every Cloze / Reading passage title** (`[CENTER] **Title**` inside `[QUOTE]`).
- **Official Department of Education section & exercise naming:** Strictly follow official Department of Education / MOET section headers and exercise instructions (e.g., `I. LISTENING`, `II. LANGUAGE`, `III. READING`, `IV. WRITING` + verbatim `Sở GD&ĐT` instructions) — never invent long composite section headings like `B. LANGUAGE, READING & WRITING`.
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
