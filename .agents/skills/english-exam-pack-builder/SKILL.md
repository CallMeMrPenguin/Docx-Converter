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
- Use **plain headings only** (`A. LISTENING`, `B. LANGUAGE, READING & WRITING`). Never insert numbering/scoring disclaimers, `(10 QUESTIONS: 1 - 10)` suffixes, audio-path lines, or textbook/unit tags inside student files unless explicitly asked.
- For sample-test replicas, replace `ĐỀ MINH HỌA` in the masthead box with `MÃ ĐỀ 001` - `MÃ ĐỀ 0NN` and populate the exact dynamic page count `(Đề thi có XX trang)` after repagination.
- Pair the tests with combined teacher answer keys (`Teacher_Keys\*_HDC_*.docx`), a matching matrix/spec `.docx`, and organized `Audio\Test_XX\*.mp3` folders when Listening is included.

## 3. Content & Psychometric Quality
- Enforce the exact requested unit range across passages, stems, options, distractors, and listening scripts/metadata (zero leaks from excluded units).
- Mix section and question order across test codes (`002` - `0NN`) while keeping difficulty 1:1 with the reference test.
- Apply the shared **`mcq-item-design`** skill (`C:\Users\ACER\Desktop\Mr.P Projects\.agents\skills\mcq-item-design\SKILL.md`) for every multiple-choice section so options are strictly real attested English words calibrated to the grade's CEFR band and `NB / TH / VD` tier (no hallucinated pseudo-words, no out-of-level C1/C2 traps, no non-functional `a/an`/POS/length giveaways). Run `py "C:\Users\ACER\Desktop\Mr.P Projects\.agents\skills\mcq-item-design\scripts\audit_mcq_options.py" "<file.uln|file.json>" --grade <N>` before compiling final test packs.
- Vary distractor styles with no repeatable pattern across codes; balance A/B/C/D answer counts, avoid more than 3 identical answers in a row, balance option lengths, and avoid first-letter giveaways in rearrangement questions.
- Use `[word]{b,u}` for closest/opposite-meaning target words and `**word**` for pronoun reference targets (no yellow highlight fill).
- For Sign/Notice questions, source clean, watermark-free **isolated real-world sign graphics** online first (real existing official/standard ISO 7010, traffic, safety, park, or school sign plates showing just the sign with no photo background clutter) instead of drawing custom signs: **never include Vietnamese text** inside English-exam signs (English-only or zero-text universal pictograms), **diversify across Prohibition, Mandatory, Warning, and Public Information/Traffic sign types** across multi-test packs, and choose **immediately clear, non-abstract signs matched to the target grade** (especially Grade 6–7). Render Notice/Announcement content at a physical font size **never smaller than the test's body font size** (prefer native `[BOX]` at body font size `>= 11pt` and confirm in PNG previews).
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
