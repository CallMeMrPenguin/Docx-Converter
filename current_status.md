# Current Status - JSON TO DOCX CONVERTER (`ULN to DOCX Studio`)

- **Last Updated**: 2026-12-29
- **Status**: Active (`VERSION` = `1.0.7`)
- **Primary Stack**: Python (`py`), `pywin32` (`win32com.client` Microsoft Word COM) + Flat-OPC WordprocessingML batching, FastAPI + uvicorn, Vanilla HTML/CSS/JS (`web/`), Tkinter desktop GUI (`gui/`), PyMuPDF (`fitz`), PyInstaller (`tools/build_portable.py`)
- **Launch / Port**: `py start.py` -> `http://127.0.0.1:8899` | CLI: `py tools/uln_cli.py "<in.uln>" "<out.docx>" --compact --verify --preview-dir "<dir>"`
- **Deploy Target**: Local runtime + portable Windows EXE build (`tools/build_portable.py`, `tools/publish_release.py`)
- **Git**: Branch `main` | Remote `origin` (`https://github.com/CallMeMrPenguin/Docx-Converter.git`) | Auto-commits & pushes verified changes explicitly (excluding untracked `settings.json` and 5 loose root `.jpg` files)

## 1. Purpose & Core Capabilities
Structured ULN/text-to-Microsoft-Word (`.docx`) document compiler and authoring studio built specifically for Vietnamese English teaching materials (Global Success Grades 6-9 exam packs, theory compendiums, grammar handouts, worksheets, answer keys, matrices). Drives real MS Word via `pywin32` COM combined with Flat-OPC XML batching (`Range.InsertXML`) for up to 15x faster compilation while embedding raw ULN inside `.docx` for lossless round-trip editing.
- **Core features**: Native `[TOC]` dynamic Table of Contents, `[TITLE]` & centered major headings, `[H1]`/`[H2]` IPA-preserving casing, `[H3]` Vietnamese sentence case, landscape orientation, B&W table styles, column ratios, grouped `TR_SUB` rows, native `- `/`+ ` hanging-indent bullets, per-question MCQ alignment, `[QUOTE]` passages, `[BOX]` callouts, `[PIC]`/`[PIC_GRID]` image embedding, `11-13pt` (headings `14pt`) font bounds, clean `10/15/20mm` or Decree 30 margins, automated `audit_docx()` QA gate, and PyMuPDF PNG preview rendering.

## 2. Complete File & Module Map

### Root Entrypoints, Specs & Config
- `start.py` (`39L`) — Launches FastAPI `ULN to DOCX Studio` on `127.0.0.1:8899` with UTF-8 stdio reconfigure.
- `prompt.txt` (`461L`) — Canonical ULN syntax specification and AI authoring contract (must stay synced with compiler changes).
- `VERSION` (`1L`) — Current release string (`1.0.7`).
- `futureplan.md` (`342L`) — Commercial release & licensing roadmap (Cython `.pyd` + Nuitka EXE + VPS license server; not yet implemented).
- `AGENTS.md`, `.agents/skills.json`, `.agents/rules/{compiler-and-runtime.md, docx-formatting-standards.md}`, `.agents/skills/{uln-docx-workflow, english-exam-pack-builder}/SKILL.md`, `current_status.md` — Complete workspace agent rules, skills, and living status.
- `settings.json` (`15L`) — Untracked local user UI settings (never commit).
- **Clutter / legacy at root**: `new_session_default_rules.md` (`494L`, stale Center Manager copy), `RULE.md` (`75L`), `uln_test.txt` (`27L`), `backup_before_split/` (`0.2 MB`), `test pic/tofu.jpg`, and 5 untracked root `.jpg` images (`1796908124878_...jpg`..`1796908124923_...jpg`, `~643 KB`).

### `core/` (Parser, AST & Compiler Orchestrator)
- `core/compiler.py` (`612L`) — `ULNCompiler`, shared headless Word lifecycle (`_acquire_shared_word`, `close_shared_word`, `atexit` cleanup), `Downloads` Protected View staging, PDF export, `audit_docx()`, and `extract_raw_uln()`. Always import `core.compiler` before `renderers.*`.
- `core/parser.py` (`623L`) — `ULNParser`, `parse_pic_tag`, `parse_inline_spans`, `split_bracket_safe_columns`.
- `core/models.py` (`57L`) — Dataclasses (`InlineSpan`, `PicInfo`, `ULNTableCell`, `ULNTableRow`, `ULNTableData`, `ULNBlock`).
- `core/utils.py` (`253L`) — Natural sorting, question prefix splitting, option parsing, title/sentence casing, `uppercase_preserve_ipa`.

### `renderers/` (Word COM & Flat-OPC Rendering Engine)
- `renderers/base.py` (`1362L`) — `ULNWordRenderer` orchestrating mixins and progress block counting.
- `renderers/__init__.py` (`74L`) & `renderers/utils.py` (`37L`) — Mixin assembly (`RendererBlocksMixin`) and utility re-exports.
- `renderers/common/fast_com.py` (`720L`) — `FastSelectionProxy` / `FastFontProxy` / `FastTabStopsProxy` batching COM RPCs.
- `renderers/common/ooxml_builder.py` (`466L`) — Flat-OPC WordprocessingML XML generators for `Range.InsertXML()` fast path.
- `renderers/common/typography.py` (`233L`) — Font application and `GdiTextMeasurer` for width calculations.
- `renderers/common/inline_writer.py` (`134L`), `numbering.py` (`118L`), `units_and_colors.py` (`78L`) — Inline span writing, auto-numbering, cm/pt and color/highlight conversion.
- `renderers/exercises/` — `tab_columns.py` (`1053L`), `tables.py` (`555L`), `boxes.py` (`520L`), `mcq_options.py` (`362L`), `pictures.py` (`213L`), `containers.py` (`52L`).

### `server/`, `web/`, `services/`, `gui/`, `tools/`, `tests/`
- `server/app.py` (`701L`) — Local FastAPI REST server (`/api/heartbeat`, `/api/shutdown`, `/api/status`, `/api/sample`, `/api/prompt`, `/api/settings`, compile/export/image endpoints).
- `web/` — Active vanilla web studio UI: `index.html` (`502L`), `app.js` (`1619L`), `styles.css` (`1580L`).
- `services/image_service.py` (`139L`) — WEBP/HEIC/AVIF/BMP image conversion and thumbnails for Word compatibility.
- `services/updater_service.py` (`314L`) — GitHub Releases update checker, SHA-256 verification, and auto-installer.
- `gui/` — Tkinter Flat Minimal Light desktop GUI (`app.py`, `theme.py`, `components/{image_queue, search_bar, settings_panel, status_bar}.py`, `dialogs/{docx_picker, image_preview, prompt_editor, update_modal}.py`). `gui/legacy_tk/` holds 12 old backward-compatibility shims.
- `tools/` — `uln_cli.py` (`141L`, primary CLI compiler/verifier/previewer), `run_user_uln.py` (`112L`), `build_portable.py` (`108L`) + `DocxConverter_Portable.spec`, `publish_release.py` (`162L`).
- `tests/uln_format_fixtures.json` (`977L`) — 30-fixture ULN regression suite.
- `data/cache/gs6_endterm/index.json` — Persistent reorganized extraction & preparation cache for Global Success 6 End-of-Term I (`Công văn 7991`, 8 validated files): `matrix_and_samples.md`, `curriculum_u1_u6.md`, `grammar_subfacets_u1_u6.md` (44 researched grammar sub-facets from `GS 6 - Grammar.docx` + SGK), `audio_catalog.json` (26 live SGK/SBT MP3 tracks), `audio_transcripts_sgk.md`, `audio_transcripts_sbt.md`, and `ten_test_blueprint_plan.md` (50-Q: 10L+40W, IELTS `2.7`, zero-repeat audio & sub-facet rotation). Raw scans archived in `UpKids_Materials/Exam_Archive/Global_Success/Grade_6/endterm/2026-2027_HK1_School_VietTri_CV7991_N01-N04/`.
- `scratch/` — 2 old test scripts (`test_all_boxes_perfect.py`, `test_dynamic_stats.py`).
- `output/` (`8.0 MB`) — ~70 historical `test_*.docx` and timestamped PDFs plus stale Word lock file `~$ng_bai_bien_bao_traffic_signs.docx`.

## 3. Current State & Recently Completed Work
- **Dec 29 GS6 End-of-Term I (`Công văn 7991`) complete 10-test pack delivered (`Downloads/GS6_EndTerm1_10_Tests/`)**:
  - Analyzed 15 unique Downloads scans (4-page official `Đề cương ôn tập` + 4 complete sample tests `N01`–`N04`), reconstructed the exact `8.0-pt` written + `2.0-pt` separate Speaking matrix (pre-calculated **IELTS `2.4` / `2.5`**, `CEFR A1 - low A2`), merged findings into cumulative blueprint `gs6_endterm.md` (`Samples Analyzed: 5`), and logged all raw sample flaws for automatic upgrade.
  - Crawled and verified **26 live HTTP-200 MOET GS6 Tập 1 studio MP3 tracks** from `loigiaihay.com` (`c645` SGK + `c688` SBT 2026) and saved the validated preparation cache + 44-sub-facet GS6 grammar reference (`grammar_subfacets_u1_u6.md`) in `data/cache/gs6_endterm/`.
  - Authored, audited (`audit_mcq_options.py --grade 6` `0` errors, exact `A=B=C=D=10` written keys, max streak `<= 2`, `0` U7–U12 leaks, strict British English, 4-profile psychometric option-length distribution across `206` multi-word MCQs: `R1=21.8%`, `R2=33.4%`, `R3=29.6%`, `R4=15.0%`, `1L+3S` odd-long key `1/13` `7.6%`, `1S+3L` odd-short key `3/56` `5.3%`, `2L+2S` long-pair `7/12` `58.3%`), and compiled all **10 Student Tests (`50 Qs` each, exact 5 clean pages: `I. LISTENING` `1–10` on Page 1 + `II. LANGUAGE`, `III. READING`, `IV. WRITING` `1–40` on Pages 2–5 with verbatim Department of Education naming & centered `[QUOTE]` passage titles) + 20 unique MOET MP3 audio files + 10 Teacher Answer Keys** (`40` files total in `C:\Users\ACER\Downloads\GS6_EndTerm1_10_Tests\`). All 10 tests feature diverse isolated real-world signs (Prohibition, Mandatory, Warning, Public/Traffic Info; zero Vietnamese; Grade 6 clarity) and 10 distinct real-world graphic Notice Cards placed **side-by-side** via `[TAB2]` at the exact vertical height of Q16 + A–D options (`~2.76 cm` × `~6.75 cm`, `11.1pt` rendered text, Grade 6 vocabulary).
- **Dec 13 workspace hub relocation**: Relocated from `RANDOM PROJECT` into `C:\Users\ACER\Desktop\Mr.P Projects\JSON TO DOCX CONVERTER`; updated `.agents/skills/english-exam-pack-builder/SKILL.md` path references.
- **Dec 13 table auto-numbering & word-family upgrade**:
  - Added `[TABLE: autonum]` support (`core/models.py`, `core/parser.py`, `renderers/base.py`, `renderers/common/ooxml_builder.py`, `renderers/common/fast_com.py`, `renderers/exercises/tables.py`, `prompt.txt`) generating per-table native Word `/word/numbering.xml` continuous auto-numbering (**1 vertically-centered number per word family**: column 1 uses `vMerge` across `[TR]`/`[TR_SUB]` siblings, with a dedicated `abstractNum` per table and no `startOverride` so deleting whole rows or cutting chunks in Word never restarts numbering to `1`).
  - `[TR_SUB]` word-family rows render with subtle thin inner hairline dividers (`sz=2`, `#C2C2C2`), tightened inner vertical cell margins (~`22 dxa`) so family siblings sit closer together, and darker/thicker borders (`sz=6`, `#262626`) separating distinct entries/word families.
  - Enabled shared `test-analysis` skill (cumulative per-grade/nature exam blueprint system) and aligned `AGENTS.md` with universal `git-auto-push.md`.
- **Dec 10 compiler & typography upgrades (commits `5069029`..`78bac4b`)**:
  - Added landscape orientation, B&W table style, custom column ratios, and grouped `TR_SUB` rows.
  - Added native Word dynamic `[TOC]` (bold entries, live F9), `[TITLE]`, centered major headings, and strict `11-13pt` (`14pt` major heading) font bounds.
  - Enforced clean page margins (`20 -> 15 -> 10 mm` highest-to-lowest or Vietnam Decree 30/2020/NĐ-CP), whole/`.5` paragraph numbers, and symmetric `1.5mm / 2.5mm` table cell padding.
- Workspace `.agents/rules/` (`compiler-and-runtime.md`, `docx-formatting-standards.md`), both domain skills (`uln-docx-workflow`, `english-exam-pack-builder`), `AGENTS.md`, and `.agents/skills.json` are in place.

## 4. Known Issues, Gaps & What Is Missing
- **Commercial/subscription roadmap (`futureplan.md`) not built**: Cython `.pyd` compilation, Nuitka single-EXE packaging, and VPS license/Stripe auth server are documented plans only.
- **Untracked files in working tree**: 5 loose `.jpg` files dropped at repo root and untracked local `settings.json` (`settings.json` is not yet listed in `.gitignore`).
- **Known parser limitation**: `[PIC_GRID] ... [/PIC_GRID]` must remain standalone outside `[NUM] ... [/NUM]`.
- **Dual UI surfaces**: Both `web/` (active FastAPI localhost UI) and `gui/` (Tkinter desktop app + `gui/legacy_tk/` shims) exist; `gui/legacy_tk/` should be verified unused before pruning.
- **Clutter & stale files**: `output/` (`8.0 MB` of `test_*.docx` + stale `~$` lock file), `backup_before_split/`, stale `new_session_default_rules.md`, duplicate `RULE.md`, `test pic/` (space in folder name), and repo `scratch/` test scripts.
- **No automated CI / pytest runner**: Fixture verification runs manually via `tools/uln_cli.py` or scratch loops against `tests/uln_format_fixtures.json`.

## 5. Active Runtime, Data & Integration Dependencies
- Requires Windows + Microsoft Word installed locally (`pywin32` COM automation; never leave headless `WINWORD.EXE` with `MainWindowHandle -eq 0` orphaned).
- Local studio port `8899` (`py start.py`).
- Read-only textbook/curriculum reference files live externally under `C:\Users\ACER\Desktop\UpKids_Materials\`.
- Always stage `.docx` files located under `C:\Users\ACER\Downloads\` into a temp/scratch dir before calling `word.Documents.Open()` to prevent Protected View hangs.
- Untracked local file: `settings.json` (never commit).

## 6. Immediate Next Steps / Open Decisions
- Add `settings.json` and `output/` to `.gitignore`, inspect/remove or relocate the 5 untracked root `.jpg` files, and commit `AGENTS.md`, `.agents/skills.json`, and `current_status.md` to `origin main`.
- Clean `output/` (`test_*.docx` + stale `~$` lockfile), delete `backup_before_split/`, stale `new_session_default_rules.md`, and duplicate `RULE.md` once confirmed.
- Keep `tests/uln_format_fixtures.json` expanded to cover the new Dec 10 `[TOC]`, `[TITLE]`, landscape, and `TR_SUB` features if not yet covered.

## 7. Recent Change Log
- 2026-12-29: Completed full head-to-head re-analysis of authentic official `Sở GD&ĐT tỉnh Phú Thọ` GS9 HK I `Đề Chính Thức Mã đề 4568` (replacing watermarked retype in `Exam_Archive` with authentic 4-page official scans + verified keys) vs official `Đề Tham Khảo` (`86w` → `142w` Ad Cloze `+65.1%`, `157w` → `195w` Reading `+24.2%`, un-mixed `6/17/14/3` → mixed `10/10/10/10` keys, zero-split pagination `Q1–7 / Q8–16 / Q17–32 / Q33–40`, variable-length key ranks `20/10/50/20%`); codified **Realistic Answer-Key Distribution Jitter** (`±1` unit from `N/4`, occasional single-key `±2` balanced by two `∓1`) and **`Đề Tham Khảo` + `Đề Chính Thức` dual-tracking** across `gs9_endterm.md`, `gs9_vao_10.md`, `mcq-item-design`, `test-analysis`, `testcreation`, and `english-exam-pack-builder`.
- 2026-12-29: Upgraded all 10 GS6 End-of-Term I tests (`20` DOCX files, verified 5p Student / 3–4p Key, `ORPHAN_WINWORD=0`) to compact side-by-side `[TAB2]` Notice Cards matching the exact vertical height of Q16 + A–D options (`~2.76 cm` × `~6.75 cm`, `11.1pt` body font via `430×176` SVG) and balanced all `206` multi-word MCQs to the 4-profile psychometric option-length distribution (`1L+3S` odd-long key `1/13` `7.6%`, `1S+3L` odd-short key `3/56` `5.3%`, `2L+2S` `7/12`, overall `R1=21.8% / R2=33.4% / R3=29.6% / R4=15.0%`); fixed `T07` Cloze duplicate `and`; codified side-by-side same-height Notice Cards, 4-profile option-length rules, and multi-test spaced-retrieval repetition benchmarks across `.agents/rules/docx-formatting-standards.md`, `uln-docx-workflow`, `english-exam-pack-builder`, `mcq-item-design`, `test-analysis` (`gs6_endterm.md`), and `testcreation`.
- 2026-12-29: Fixed standalone `[PIC]` list-number removal, `KeepWithNext`, and alignment reset in `renderers/base.py`; upgraded all 10 GS6 End-of-Term I tests (`Test 01`–`Test 10`, `20` DOCX files) with official Department of Education section/exercise naming (`I. LISTENING`, `II. LANGUAGE`, `III. READING`, `IV. WRITING`), centered Cloze/Reading passage titles, 10 diverse real-world graphic Notice Cards (`11.5pt` text at `9.0 cm`, Grade 6 vocabulary), and balanced L2/L3 distractors (`key_is_longest` reduced from `48%` to `6%`, `0` length giveaways); codified all rules across `.agents/rules/`, `uln-docx-workflow`, `english-exam-pack-builder`, `mcq-item-design`, and `testcreation`.
- 2026-12-29: Completed and verified GS6 End-of-Term I Practice Tests `02`–`10` (18 DOCX files + 18 unique MOET MP3 tracks, completing all `40` deliverables in `Downloads/GS6_EndTerm1_10_Tests/`), and codified standing Sign diversity rules (zero Vietnamese text, mix Prohibition/Mandatory/Warning/Public Info, Grade 6–7 instant-recognition clarity) across `.agents/rules/docx-formatting-standards.md`, `.agents/skills/english-exam-pack-builder/SKILL.md`, and `testcreation/memory/learned_rules.md`.
- 2026-12-29: Completed 100% full 80-question audit of official `Sở GD&ĐT tỉnh Phú Thọ` Grade 10 Entrance Exam (`Vào 10`, `2026–2027` `Đề Tham Khảo` + `Đề Chính Thức Mã đề 001`, `IELTS 4.9/5.0`), created `test-analysis/blueprints/grade_9/vao_10/gs9_vao_10.md`, reorganized all 9 G6–G12 raw exam/matrix sets under 5-dimension `UpKids_Materials/Exam_Archive/<Curriculum>/Grade_<N>/<type>/<Time>_<Authority>_<Label>/` (`index.json` + `README.md`), upgraded `blueprint_manager.py`, and permanently codified passage-length floors and fixes for all 6 blind spots across `test-analysis` & `testcreation` (separating confirmed faults vs official multi-code exam variations).
- 2026-12-29: Completed 100% full 40-question audit of official `Sở GD&ĐT tỉnh Phú Thọ` Grade 9 End-of-Term I (`Đề Chính Thức - Mã đề 4568`), archived official matrix/sample/paper under `UpKids_Materials/Exam_Archive/Global_Success/Grade_9/endterm/`, created `test-analysis/blueprints/grade_9/endterm/gs9_endterm.md` (`samples=3`, `authority=department`), added mandatory full-analysis rule for Department of Education sources in `test-analysis` & `testcreation`, and benchmarked against 19 prior GS9 tests.
- 2026-12-29: Added standing Sign & Notice rules in `.agents/rules/docx-formatting-standards.md`, `.agents/skills/uln-docx-workflow/SKILL.md`, and `.agents/skills/english-exam-pack-builder/SKILL.md`: source clean isolated real-world sign graphics online first (just the sign, zero background scenery) instead of drawing custom signs, and enforce notice content physical font size `>=` test body font size (preferring native `[BOX]` at exact body size).
- 2026-12-29: Completed deep GS6 End-of-Term I (`Công văn 7991`) format analysis (`N01`–`N04` + 4-page study outline), merged into cumulative blueprint `gs6_endterm.md` (`samples=5`), verified 26 live SGK/SBT MP3 tracks from `loigiaihay.com`, and saved the validated preparation cache & 10-test master plan in `data/cache/gs6_endterm/`.
- 2026-12-27: Enabled new shared skills (`systematic-debugging`, `webapp-testing`, `fastapi-python`, `pdf-toolkit`) in `AGENTS.md` & `.agents/skills.json`, and refreshed local `uln-docx-workflow` & `english-exam-pack-builder` skills.
- 2026-12-21: Enabled shared `testcreation` (`/testcreation` master orchestrator + IELTS difficulty estimator + self-learning memory) in `.agents/skills.json` and `AGENTS.md`.
- 2026-12-18: Enabled shared `info-extraction` skill in `.agents/skills.json` and `AGENTS.md` (paired with universal `.agents/rules/file-size-limits.md`).
- 2026-12-17: Added standing conversion rules in `.agents/rules/docx-formatting-standards.md` and `.agents/skills/uln-docx-workflow/SKILL.md`: normalize converted documents to local formatting rules by default (unless told to copy source layout), split multi-test packs into separate `.docx` files with paired Answer Key files, recreate clean vector-grade signs/notices instead of embedding cropped scans, and enforce `{align:left}` on wide `[TABLE]` statement columns.
- 2026-12-13: Upgraded `[TABLE: autonum]` & `[TR_SUB]` renderer to emit vertically merged `No.` cells with per-table `abstractNum` live Word auto-numbering (`word/numbering.xml`, 1 vertically-centered auto-number per word family, zero restart on whole-row deletion), thin hairline + tighter inner spacing inside word families, and darker outer separators; enabled `test-analysis` skill and universal `git-auto-push.md` rule.
- 2026-12-12: Enabled shared `mcq-item-design` skill (CEFR/cognitive distractor calibration + offline `audit_mcq_options.py` gate) in `.agents/skills.json`, `AGENTS.md`, and `english-exam-pack-builder`.
- 2026-12-12: Created initial `current_status.md` baseline capturing Dec 10 commits (`5069029`..`78bac4b`) and full module map.
- 2026-12-10 (`78bac4b`, `f0caeb2`, `41dada9`, `5069029`): Added `[TOC]`, `[TITLE]`, landscape, B&W tables, `TR_SUB`, clean margin/number rules, and `11-13pt` font bounds.
- 2026-12-10 (`4941a1b`): Added `.agents/` workspace rules and skills (`uln-docx-workflow`, `english-exam-pack-builder`) plus `AGENTS.md` and `.agents/skills.json`.
