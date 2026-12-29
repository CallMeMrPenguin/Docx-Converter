---
name: english-exam-pack-builder
description: >-
  Use this skill when authoring, auditing, merging, updating, or packaging
  Global Success (Grades 6-9) English exam sets, answer keys (HDC), exam
  matrices, or unit theory compendiums grounded in local textbooks, uploaded
  matrices, and online references.
---

# Global Success Exam Pack & Theory Builder

## 1. Source Verification (Ground Truth Order)
1. **Master orchestrator & cumulative blueprint**: When invoked directly or via `/testcreation` (as the `.docx` exam deliverable adapter), check `C:\Users\ACER\Desktop\Mr.P Projects\.agents\skills\test-analysis\blueprints\` first; whenever a new sample test is given, run `test-analysis` to merge findings into the matching `<track><grade>_<nature>.md` blueprint for section counts, task types, scoring, cognitive levels `NB / TH / VD`, distractor DNA, and masthead style.
2. **Local textbook & reference files** under `C:\Users\ACER\Desktop\UpKids_Materials\` (`GS6` - `GS9` SGK/SBT scanned PDFs, Grammar/Vocabulary DOCX, and `grade 6` - `grade 9` CSVs):
   - Always check existing `info-extraction` saved caches/corpora first before re-rendering scanned PDF pages.
   - When verifying uncached pronunciation sounds, official `Remember!` grammar boxes, or Everyday English expressions, render exact scanned SGK PDF pages (Book Map, *A Closer Look 1*, *A Closer Look 2*, *Communication*, *Looking Back*) with PyMuPDF (`fitz` / `pdf-toolkit`) and read them directly.
   - Cross-check local DOCX/CSV references for source typos or shifted rows before reusing (never copy blindly).
3. **Web search** as a secondary cross-check only; never let generic online summaries override the scanned textbook Book Map or sample exam.

## 2. File Structure & Numbering Rules
- **Keep Listening and Written in the same test `.docx` file** per code (`GSX_Test_01_MaDe_001.docx`, etc.) unless the user explicitly asks for split files.
- When Listening is excluded from the Written question total, keep **independent question numbering** inside that same file:
  - `A. LISTENING`: starts at `Question 1.` (e.g., `1 - 10`, fitting cleanly on Page 1).
  - Insert `[PAGE_BREAK]`.
  - `B. LANGUAGE, READING & WRITING`: restarts cleanly at `Question 1.` (e.g., `1 - 50` on Page 2+).
- Use **official Department of Education / MOET section & exercise naming** (`I. LISTENING`, `II. LANGUAGE`, `III. READING`, `IV. WRITING` + verbatim `Sở GD&ĐT` exercise instructions — never invent long composite section titles like `B. LANGUAGE, READING & WRITING`, and never insert numbering/scoring disclaimers, `(10 QUESTIONS: 1 - 10)` suffixes, audio-path lines, or textbook/unit tags inside student files unless explicitly asked). Always center Cloze & Reading passage titles (`[CENTER] **Title**` inside `[QUOTE]`).
- For sample-test replicas, replace `ĐỀ MINH HỌA` in the masthead box with `MÃ ĐỀ 001` - `MÃ ĐỀ 0NN` and populate the exact dynamic page count `(Đề thi có XX trang)` after repagination.
- Pair the tests with combined teacher answer keys (`Teacher_Keys\*_HDC_*.docx`), a matching matrix/spec `.docx`, and organized `Audio\Test_XX\*.mp3` folders when Listening is included.

## 3. Content & Psychometric Quality
- Enforce the exact requested unit range across passages, stems, options, distractors, and listening scripts/metadata (zero leaks from excluded units).
- Mix section and question order across test codes (`002` - `0NN`) while keeping difficulty 1:1 with the reference test.
- Apply the shared **`mcq-item-design`** skill (`C:\Users\ACER\Desktop\Mr.P Projects\.agents\skills\mcq-item-design\SKILL.md`) for every multiple-choice section so options are strictly real attested English words calibrated to the grade's CEFR band and `NB / TH / VD` tier (no hallucinated pseudo-words, no out-of-level C1/C2 traps, no non-functional `a/an`/POS/length giveaways). Run `py "C:\Users\ACER\Desktop\Mr.P Projects\.agents\skills\mcq-item-design\scripts\audit_mcq_options.py" "<file.uln|file.json>" --grade <N>` before compiling final test packs.
- Vary distractor styles with no repeatable pattern across codes; use **realistic `A/B/C/D` key-distribution jitter** from `mcq-item-design` (for `E = N/4`, stay within `±1` unit e.g. `{9, 10, 11}` on `40` Qs, with at most one occasional random key at `±2` balanced by two `∓1` keys like `12/10/9/9` — never robotic exact `25%` every time and never `>= 3` units off), avoid more than 3 identical answers in a row (prefer `<= 2`), apply the **4-profile psychometric option-length distribution** (`1L+3S` & `1S+3L` odd-outlier key `5–10%`, `2L+2S` `~50/50`, `Random/Mixed` with shortest & longest slightly lower `~15–22%` each), enforce **spaced-retrieval repetition discipline** across multi-test packs (`0%` exact stems/audio/signs/notices/passages; `20–30%` grammar sub-facet & sign-category reuse spaced `3–4` tests apart; `15–25%` high-yield vocabulary/phonics word recycling across distinct item roles; avoid `> 30%` consecutive reuse of single Cloze function words), and avoid first-letter giveaways in rearrangement questions.
- Use `[word]{b,u}` for closest/opposite-meaning target words and `**word**` for pronoun reference targets (no yellow highlight fill).
- For Sign/Notice questions:
  - **Signs**: Source clean, watermark-free **isolated real-world sign graphics** online first (official ISO 7010 / Vienna Convention / QCVN / safety SVG/PNG with zero background scenery, **zero Vietnamese text**, **diversified across Prohibition, Mandatory, Warning, and Public/Traffic Info**, and **immediately clear, non-abstract icons matched to the target grade**).
  - **Notices**: Render **compact real-exam graphic notice cards** placed **side-by-side** via `[TAB2] Question #N. What does the notice say? | [PIC: ...]` at the **exact vertical height of the Q + A–D options block** (`~2.5–2.8 cm` tall × `~6.7 cm` wide, short 2–3 line centered paragraphs, varied card designs, zero oversized standalone blocks or bulky bulleted `[BOX]` lists) whose **physical rendered font size is `>=` test body size** (`>= 11.0pt` on `11pt` tests, e.g., `430 × 176 px` SVG w/ `23.5 px` body), **diversified across distinct real-world notice genres** (Lost & Found, Out of Order, Shop Closure/Redirect, Special Offer/Sale, Bus Ticket Check, Beach/Weather Safety, Free Admission, Club Equipment, Wildlife Warning, Library Rule — never repeating opening-hours schedules), with language strictly suited to the target grade's CEFR band.
- For theory compendiums (no exercises unless asked), organize each unit starting on a fresh page (`[H1]`), covering Pronunciation (with IPA preserved), Core Vocabulary, Word Forms & Collocations, Grammar (formulas, usages, signal words, common traps), Everyday English, plus a printable final summary matched to the exam matrix.

## 4. Verification & Packaging
- Build and edit all `.docx` files inside a scratch/temp folder (never open files in `Downloads` directly via Word COM), then copy verified files to the destination folder.
- Use `ULNCompiler(..., reuse_word=True)` for multi-test batches and call `ULNCompiler.close_shared_word()` in a `finally` block.
- For every generated `.docx`, verify:
  1. Valid ZIP CRC (`testzip() is None`), expected embedded image count (`word/media/`), and zero leftover masthead/page tokens (`__PHUTHO`, `__PGS__`).
  2. `audit_docx()` clean (`0` tag leaks, inline `{...}`, stray `**`/`*`, bullet dots, em/en dashes, visible pipes, LaTeX, backticks, emojis, `<blank>`).
  3. **Rendered PDF numbering check** via PyMuPDF text extraction (do not rely on raw XML `<w:t>` alone because Word auto-numbering uses `<w:numPr>`): confirm Part A lists exact `1..N_A` on Page 1 and Part B restarts at `1..N_B` starting on Page 2.
  4. Zero unrequested notes or textbook/unit citation tags in student deliverables.
  5. Visual PNG inspection on representative pages (including masthead, Part A/B transition, notice/sign alignment, and last page).
- When compressing deliverables, use ZIP (`ZIP_DEFLATED`, `compresslevel=9`), exclude any user duplicate backup folders if present, and verify `testzip() is None`. Report sizes truncated to 1 decimal place (no rounding) and confirm zero orphaned headless `WINWORD` processes.
