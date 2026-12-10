import os
import sys
import time
import shutil
import tempfile
import argparse

_project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _project_root not in sys.path:
    sys.path.insert(0, _project_root)

from core.compiler import ULNCompiler, audit_docx


def _render_pdf_previews(pdf_path: str, preview_dir: str, dpi: int = 135) -> int:
    import fitz
    if os.path.exists(preview_dir):
        shutil.rmtree(preview_dir)
    os.makedirs(preview_dir, exist_ok=True)
    pdf_doc = fitz.open(pdf_path)
    count = len(pdf_doc)
    for pi, page in enumerate(pdf_doc):
        pix = page.get_pixmap(dpi=dpi)
        pix.save(os.path.join(preview_dir, f"page_{pi + 1}.png"))
    pdf_doc.close()
    return count


def main():
    parser = argparse.ArgumentParser(description="ULN to DOCX Formatter CLI (pywin32)")
    parser.add_argument("input", help="Path to input ULN text file (.txt or .uln)")
    parser.add_argument("output", help="Path to output Word document (.docx)")
    parser.add_argument("--pdf", action="store_true", help="Also export as PDF")
    parser.add_argument("--preview-dir", default=None, help="Render PDF pages to PNG previews in this folder (requires PyMuPDF)")
    parser.add_argument("--verify", action="store_true", help="Run OOXML audit (tags, *, bullet dots, dashes, pipes, LaTeX, emojis)")
    parser.add_argument("--compact", action="store_true", help="Use compact handout spacing, dense tables, and tighter default margins")
    parser.add_argument("--landscape", action="store_true", help="Use landscape A4 page orientation (29.7 x 21.0 cm)")
    parser.add_argument("--bw", action="store_true", help="Use clean monochrome black-and-white print table styling (#E6E6E6 headers)")
    parser.add_argument("--no-shading", action="store_true", help="Disable light neutral fill on table headers and callout boxes")
    parser.add_argument("--no-page-numbers", action="store_true", help="Disable footer page numbers")
    parser.add_argument("--visible", action="store_true", help="Show MS Word while compiling")
    parser.add_argument("--font", default="Times New Roman", help="Font family name")
    parser.add_argument("--size", type=float, default=None, help="Font size in pt (default: 11.0 if --compact else 12.0)")
    parser.add_argument("--margin-top", type=float, default=None, help="Top margin in cm")
    parser.add_argument("--margin-bottom", type=float, default=None, help="Bottom margin in cm")
    parser.add_argument("--margin-left", type=float, default=None, help="Left margin in cm")
    parser.add_argument("--margin-right", type=float, default=None, help="Right margin in cm")

    args = parser.parse_args()

    default_size = 11.0 if args.compact else 12.0
    default_mt = 1.0 if args.compact else 2.0
    default_mb = 1.0 if args.compact else 2.0
    default_ml = 1.5 if args.compact else 3.0
    default_mr = 1.0 if args.compact else 1.5

    settings = {
        "font_name": args.font,
        "font_size": args.size if args.size is not None else default_size,
        "margin_top": args.margin_top if args.margin_top is not None else default_mt,
        "margin_bottom": args.margin_bottom if args.margin_bottom is not None else default_mb,
        "margin_left": args.margin_left if args.margin_left is not None else default_ml,
        "margin_right": args.margin_right if args.margin_right is not None else default_mr,
        "compact": args.compact,
        "orientation": "landscape" if args.landscape else "portrait",
        "bw_style": args.bw,
        "enable_page_numbers": not args.no_page_numbers,
        "table_header_shading": "" if args.no_shading else ("E6E6E6" if args.bw else "ECEFF4"),
        "box_shading": "" if args.no_shading else ("F4F4F4" if args.bw else "F7F8FA"),
        "listen_esc": False,
    }

    abs_out = os.path.abspath(args.output)
    out_dir = os.path.dirname(abs_out)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    # Stage inside temp dir when writing to Downloads to avoid Word Protected View locks
    stage_downloads = "downloads" in os.path.normpath(abs_out).lower().split(os.sep)
    tmp_ctx = tempfile.TemporaryDirectory(prefix="uln_cli_") if stage_downloads else None

    try:
        work_docx = os.path.join(tmp_ctx.name, os.path.basename(abs_out)) if tmp_ctx else abs_out
        t0 = time.perf_counter()
        compiler = ULNCompiler(settings)
        compiled_path = compiler.compile_file(args.input, work_docx, visible=args.visible)
        elapsed = time.perf_counter() - t0
        size_kb = int((os.path.getsize(compiled_path) / 1024.0) * 10) / 10.0

        issue_count = 0
        if args.verify:
            findings = audit_docx(compiled_path)
            print("[Audit] OOXML verification:")
            for key, hits in findings.items():
                if hits:
                    issue_count += 1
                    print(f"  FAIL {key}: {len(hits)} -> {hits[:5]}")
                else:
                    print(f"  OK   {key}: 0")

        final_docx = abs_out
        if tmp_ctx is not None:
            try:
                shutil.copy2(compiled_path, abs_out)
            except PermissionError:
                base, ext = os.path.splitext(abs_out)
                final_docx = f"{base}_{int(time.time())}{ext}"
                shutil.copy2(compiled_path, final_docx)
                print(f"[Warn] Target file is open/locked; saved to: {final_docx}")
        print(f"[Success] Compiled DOCX ({size_kb:.1f} KB, {elapsed:.1f}s) -> {final_docx}")

        if args.pdf or args.preview_dir:
            work_pdf = (
                os.path.join(tmp_ctx.name, os.path.splitext(os.path.basename(abs_out))[0] + ".pdf")
                if tmp_ctx
                else os.path.splitext(abs_out)[0] + ".pdf"
            )
            ok = compiler.convert_docx_to_pdf(compiled_path, work_pdf)
            if not ok:
                print("[Error] Failed to export PDF.")
                sys.exit(2)
            if args.preview_dir:
                pages = _render_pdf_previews(work_pdf, os.path.abspath(args.preview_dir))
                print(f"[Success] Rendered {pages} preview page(s) -> {os.path.abspath(args.preview_dir)}")
            if args.pdf:
                final_pdf = os.path.splitext(abs_out)[0] + ".pdf"
                if os.path.abspath(work_pdf) != os.path.abspath(final_pdf):
                    shutil.copy2(work_pdf, final_pdf)
                print(f"[Success] Exported PDF -> {final_pdf}")
            elif os.path.exists(work_pdf) and tmp_ctx is None:
                os.remove(work_pdf)

        if args.verify and issue_count > 0:
            sys.exit(1)
    finally:
        if tmp_ctx is not None:
            tmp_ctx.cleanup()


if __name__ == "__main__":
    main()
