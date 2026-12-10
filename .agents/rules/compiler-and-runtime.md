---
trigger: always_on
description: Windows PowerShell 5.1, Python launcher, pywin32 COM safety, compiler architecture, and git conventions for JSON TO DOCX CONVERTER.
---

# Compiler, Runtime & Repo Conventions

## Shell & Python
- Invoke Python with **`py`** (not `python`, which triggers the Windows Microsoft Store stub).
- The shell is **Windows PowerShell 5.1**: never chain commands with `&&` or `||` (use `;` and check `$LASTEXITCODE`). Avoid complex `\"`, `<`, or `|` inside inline `py -c` commands; write a temporary script in the scratch folder when quoting gets nested.

## DOCX Engine & Anti-Workaround Rule
- Generate and edit `.docx` files strictly via the workspace **`pywin32` Word COM** pipeline (`tools/uln_cli.py` or `ULNCompiler` / `win32com.client.DispatchEx("Word.Application")`). Do not use `python-docx`.
- Do not write one-off per-file formatting post-processor scripts. Compile directly via `tools/uln_cli.py` (`--compact`, `--verify`, `--preview-dir`). If a general formatting flaw appears (heading casing, spacing, bullet indents, table layout, tag handling), fix it in `core/` or `renderers/`, document it in `prompt.txt`, and cover it in `tests/uln_format_fixtures.json`.
- Always import `from core.compiler import ULNCompiler` **before** importing anything from `renderers.*` to avoid circular imports.
- Known parser constraint: keep `[PIC_GRID] ... [/PIC_GRID]` standalone outside `[NUM] ... [/NUM]`.

## Word COM Safety (Windows)
- Never call `word.Documents.Open()` directly on files inside `C:\Users\ACER\Downloads\` (can hang on Word Protected View). Always stage through a temp or scratch directory, compile/export/edit there, then copy back with `shutil.copy2()`. (`tools/uln_cli.py` and `ULNCompiler.convert_docx_to_pdf()` already do this.)
- Always configure headless Word with `Visible = False` and `DisplayAlerts = 0`, and release resources in `finally` (`doc.Close(False)`, `word.Quit()`, `ULNCompiler.close_shared_word()`, `pythoncom.CoUninitialize()`).
- Prefer `reuse_word=True` when compiling batches in a single script, and always call `ULNCompiler.close_shared_word()` when done.
- Only terminate orphaned headless Word processes (`MainWindowHandle -eq 0`); never kill a visible user Word window (`MainWindowHandle -ne 0`).

## Git & Reporting
- Never stage or commit untracked `settings.json`. Stage modified/added tracked paths explicitly with `git add <files>`.
- Truncate all calculated decimals (scores, percentages, file sizes in MB/KB) to 1 decimal place without rounding (e.g., `39.28` -> `39.2`).
- Keep scratch files, intermediate logs, and preview PNGs out of the repository (write them in the conversation scratch directory).
