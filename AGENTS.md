# JSON TO DOCX CONVERTER (`ULN to DOCX Studio`)

Python ULN/structured-text to Microsoft Word (`.docx`) compiler powered strictly by `pywin32` Word COM and Flat-OPC XML batching, packaged with a FastAPI localhost web UI, desktop GUI hooks, CLI verifier, and Global Success English exam-pack authoring workflows.

## 1. Quick Facts
- **Archetype**: Python document compiler + FastAPI local web studio
- **Stack**: Python (`py`), `pywin32` (`win32com.client`), FastAPI + uvicorn (`server/app.py`), vanilla HTML/CSS/JS (`web/`), PyMuPDF (`fitz`) for PDF/PNG previews, PyInstaller (`tools/build_portable.py`)
- **Version**: `1.0.7` (`VERSION`)
- **Entrypoint / Launch**: `py start.py` (CLI compile: `py tools/uln_cli.py "<input.uln>" "<output.docx>" --compact --verify --preview-dir "<dir>"`)
- **Local Port**: `8899` (or next free port)
- **Deploy Target**: Local runtime + portable Windows build (`tools/build_portable.py`, `tools/publish_release.py`)
- **Git Remote**: `origin` -> `https://github.com/CallMeMrPenguin/Docx-Converter.git` (`main`)
- **Status**: Active

## 2. Canonical Project Rules & Skills (Already Configured)
This repository already maintains detailed always-on rules and domain skills — read them rather than duplicating their text here:
- [.agents/rules/compiler-and-runtime.md](./.agents/rules/compiler-and-runtime.md) — `py` launcher, PowerShell 5.1, `pywin32` anti-workaround policy, import order (`core.compiler` before `renderers.*`), `[PIC_GRID]` constraint, `Downloads` staging for Protected View, headless `WINWORD` cleanup, explicit git staging.
- [.agents/rules/docx-formatting-standards.md](./.agents/rules/docx-formatting-standards.md) — Times New Roman, cm margins, no borderless tables, `[QUOTE]` vs `[BOX]`, `[PAGE_BREAK]`, `[H1]`/`[H2]` IPA preservation, `[H3]` Vietnamese sentence case, `- ` / `+ ` literal bullets, `[word]{b,u}` & `**word**` emphasis, British English spelling, character hygiene, zero unrequested notes.
- [.agents/skills/uln-docx-workflow/SKILL.md](./.agents/skills/uln-docx-workflow/SKILL.md) — End-to-end compile, `--verify` audit, PNG preview check, and core formatter change flow.
- [.agents/skills/english-exam-pack-builder/SKILL.md](./.agents/skills/english-exam-pack-builder/SKILL.md) — Global Success (GS6-GS9) exam packs, independent Listening/Written numbering in one `.docx`, answer keys, matrices, and ZIP packaging.

## 3. Architecture Map
- `core/` — `compiler.py` (`ULNCompiler`), `parser.py`, `models.py`, `utils.py`.
- `renderers/` — `base.py`, `common/` (`fast_com.py`, `ooxml_builder.py`, `inline_writer.py`, `numbering.py`, `typography.py`, `units_and_colors.py`), `exercises/` (`boxes.py`, `containers.py`, `mcq_options.py`, `pictures.py`, `tab_columns.py`, `tables.py`). Keep `ooxml_builder.py` fast path and Word COM fallback paths aligned.
- `server/app.py` — Local FastAPI server (port `8899`).
- `web/` — Active vanilla web studio UI (`index.html`, `app.js`, `styles.css`).
- `services/` — `image_service.py`, `updater_service.py`.
- `gui/` — Desktop GUI components & dialogs (`gui/legacy_tk/` is legacy compatibility code; avoid expanding it).
- `tools/` — `uln_cli.py`, `run_user_uln.py`, `build_portable.py`, `DocxConverter_Portable.spec`, `publish_release.py`.
- `tests/uln_format_fixtures.json` — Regression fixture suite (30 fixtures).
- `prompt.txt` — Live ULN syntax contract (must stay in sync when parser/renderer capabilities change).
- `start.py` — Studio launcher.

## 4. Skill & Rule Governance
- **Allowed (General)**: `project-architect`, `folder-organizer`, `info-extraction`, `systematic-debugging`, `webapp-testing`, `code-review`, `simplify-code`, `perf-opt`, `security-audit`, `diff-review`
- **Allowed (Stack / Domain)**: `uln-docx-workflow`, `english-exam-pack-builder`, `docx-presentation`, `mcq-item-design`, `test-analysis`, `testcreation`, `english-teaching-materials`, `fastapi-python`, `pdf-toolkit`, `ui-standards` (when editing `web/` only), `web-ui-audit` (when auditing `web/` only), `docx-pywin32-only`, `humanize-prose` (**only** when the user explicitly asks to rewrite/polish prose — never on verbatim textbook passages, exam keys, or ULN tags).
- **Disallowed**: `react-perf`, `react-patterns`, `react-transitions`, `vercel-deploy` (no React/Next.js/Vercel — `web/` is vanilla JS), `cf-worker-d1`, `postgres-sql`, `playwright-tool`, `scroll-landing`, `wayground-quiz-workflow`.
- **Shared Rule Overrides**:
  - Visible vertical pipes (`|`) are **forbidden** in prose, headings, subtitles, and non-word-bank boxes (`|` is strictly a ULN delimiter).
  - Do **not** force React `<DataTable />` into vanilla `web/`.
  - Ignore `new_session_default_rules.md` and root `RULE.md` (stale legacy copies pending user-approved cleanup).

## 5. Folder Placement & Target Tree
- Full blueprint: [project-trees.md](../.agents/skills/folder-organizer/references/project-trees.md).
- Write transient `.uln` drafts, one-off verification scripts, exported verification PDFs, and preview PNGs to the **conversation scratch directory** — do not drop new `test_*.docx` files into `output/` or scratch scripts into repo root / `scratch/`.
- Do not edit or add files under `backup_before_split/` or `gui/legacy_tk/`.
- **Never stage or commit** untracked `settings.json`.
- External textbook ground truth lives read-only under `C:\Users\ACER\Desktop\UpKids_Materials\`.

## 6. Verification Checklist (PowerShell 5.1)
1. Documents: `py tools/uln_cli.py "<input.uln>" "<output.docx>" --compact --verify --preview-dir "<scratch_preview_dir>"`, visually inspect key PNG pages, verify independent PDF numbering where applicable.
2. Python code changes: `py -m py_compile <modified_files>` and compile/audit `tests/uln_format_fixtures.json` (plus `extract_raw_uln()` round-trip).
3. Headless Word hygiene: verify no orphaned `WINWORD.EXE` with `MainWindowHandle -eq 0` remains (never kill `MainWindowHandle -ne 0`).
4. Git: after every verified change, update `current_status.md`, stage explicit paths (`git add <files>`, excluding `settings.json`), commit, and automatically push to `origin main`.

## 7. Session Handoff (`current_status.md`) & Context Updates
- **Always read [current_status.md](./current_status.md)** at the start of every new conversation before making changes.
- **Always update [current_status.md](./current_status.md)** after every compiler, UI, fixture, rule, or structure change.
- Put compiler/runtime invariants in `.agents/rules/compiler-and-runtime.md`, document styling rules in `.agents/rules/docx-formatting-standards.md`, workflow changes in `.agents/skills/*/SKILL.md`, and stack/skill scope updates here plus `.agents/skills.json` via `project-architect`.
