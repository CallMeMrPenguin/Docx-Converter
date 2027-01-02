import os
import sys
import re
import zipfile
import html
import time
import shutil
import tempfile
import atexit
import threading
import xml.etree.ElementTree as ET
from datetime import datetime
from typing import Dict, Any, Optional, List, Callable

from core.parser import ULNParser
from renderers.base import ULNWordRenderer

try:
    import pythoncom
    import win32com.client
    from win32com.client import gencache as _win32_gencache
    pywin32_available = True
except ImportError:
    pywin32_available = False
    _win32_gencache = None


def _dispatch_word_app():
    """Creates an early-bound Word.Application COM proxy when gen_py cache is available,
    eliminating tens of thousands of late-bound TypeLib RPC lookups per document.
    Falls back cleanly to dynamic Dispatch if gen_py cannot be written (e.g. frozen/read-only)."""
    if _win32_gencache is not None:
        try:
            return _win32_gencache.EnsureDispatch("Word.Application")
        except Exception:
            pass
    return win32com.client.Dispatch("Word.Application")


_THREAD_WORD_LOCAL = threading.local()
_LIVE_SHARED_WORDS: List[Any] = []
_SHARED_WORDS_LOCK = threading.Lock()


def _configure_word_app_opts(word, is_live_view: bool):
    word.Visible = True if is_live_view else False
    word.DisplayAlerts = 0  # wdAlertsNone
    try:
        word.ScreenUpdating = True if is_live_view else False
    except Exception:
        pass
    try:
        opts = word.Options
        opts.CheckSpellingAsYouType = False
        opts.CheckGrammarAsYouType = False
        opts.Pagination = False
    except Exception:
        pass


def close_shared_word():
    """Cleanly quits any reusable background Word.Application instance owned by the current thread."""
    w = getattr(_THREAD_WORD_LOCAL, "word", None)
    if w is not None:
        _THREAD_WORD_LOCAL.word = None
        try:
            w.Quit()
        except Exception:
            pass
        with _SHARED_WORDS_LOCK:
            try:
                _LIVE_SHARED_WORDS.remove(w)
            except ValueError:
                pass
    if getattr(_THREAD_WORD_LOCAL, "co_count", 0) > 0:
        cnt = _THREAD_WORD_LOCAL.co_count
        _THREAD_WORD_LOCAL.co_count = 0
        for _ in range(cnt):
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def _atexit_close_all_shared_words():
    with _SHARED_WORDS_LOCK:
        items = list(_LIVE_SHARED_WORDS)
        _LIVE_SHARED_WORDS.clear()
    for w in items:
        try:
            w.Quit()
        except Exception:
            pass


atexit.register(_atexit_close_all_shared_words)


def _acquire_shared_word():
    """Returns a warm, thread-local hidden Word.Application proxy, recreating if dead."""
    w = getattr(_THREAD_WORD_LOCAL, "word", None)
    if w is not None:
        try:
            _ = w.Version  # cheap liveness probe
            return w
        except Exception:
            _THREAD_WORD_LOCAL.word = None
            with _SHARED_WORDS_LOCK:
                try:
                    _LIVE_SHARED_WORDS.remove(w)
                except ValueError:
                    pass
    w = _dispatch_word_app()
    _configure_word_app_opts(w, is_live_view=False)
    _THREAD_WORD_LOCAL.word = w
    with _SHARED_WORDS_LOCK:
        _LIVE_SHARED_WORDS.append(w)
    return w


class ULNCompiler:
    """
    Main Compiler module for Universal Layout Notation (ULN) to DOCX using pywin32 COM automation.
    Thread-safe, with zero-leak COM process lifecycle management.
    """
    def __init__(self, settings: Optional[Dict[str, Any]] = None):
        self.settings = settings or {}
        self.font_name = self.settings.get("font_name") or self.settings.get("font_family") or "Times New Roman"
        self.settings["font_name"] = self.font_name
        self.settings["font_family"] = self.font_name
        self.renderer = ULNWordRenderer(self.settings)

    @staticmethod
    def close_shared_word():
        """Closes any warm reusable background Word instance held by the current thread."""
        close_shared_word()

    def compile(
        self,
        uln_text: str,
        output_filepath: Optional[str] = None,
        visible: bool = False,
        keep_open: bool = False,
        background_mode: bool = False,
        cancel_check: Optional[Callable[[], bool]] = None,
        progress_callback: Optional[Callable[[str, float], None]] = None,
        reuse_word: bool = False,
    ) -> str:
        """
        Compiles raw ULN plain text into a formatted MS Word (.docx) file.
        Saves directly to output_filepath.
        """
        if not pywin32_available:
            raise RuntimeError("pywin32 package is not installed or available on this Python runtime.")

        if progress_callback:
            progress_callback("Đang phân tích cú pháp ULN...", 0.1)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if not output_filepath:
            output_filepath = os.path.abspath(f"uln_document_{timestamp}.docx")
        else:
            output_filepath = os.path.abspath(output_filepath)

        abs_output_path = output_filepath
        parent_dir = os.path.dirname(abs_output_path)
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)

        blocks = ULNParser.parse(uln_text)
        word = None
        doc = None
        compilation_succeeded = False
        was_cancelled = False

        if progress_callback:
            progress_callback("Đang khởi tạo Microsoft Word COM Engine...", 0.25)

        try:
            try:
                pythoncom.CoInitialize()
            except Exception:
                pass

            is_live_view = (visible or keep_open) and not background_mode
            using_shared_word = bool(reuse_word and not is_live_view and not keep_open)
            if using_shared_word:
                _THREAD_WORD_LOCAL.co_count = getattr(_THREAD_WORD_LOCAL, "co_count", 0) + 1
                word = _acquire_shared_word()
            else:
                word = _dispatch_word_app()
                _configure_word_app_opts(word, is_live_view=is_live_view)

            doc = word.Documents.Add()
            try:
                doc.SpellingChecked = True
                doc.GrammarChecked = True
                doc.ShowGrammaticalErrors = False
                doc.ShowSpellingErrors = False
            except Exception:
                pass

            if is_live_view:
                try:
                    word.Activate()
                    import ctypes
                    hwnd = word.ActiveWindow.Hwnd
                    ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
                    ctypes.windll.user32.SetForegroundWindow(hwnd)
                except Exception:
                    pass

            if progress_callback:
                progress_callback("Đang kết xuất tài liệu Word...", 0.25)

                def _render_progress(curr: int, total: int, msg: str):
                    if total > 0:
                        pct = 0.25 + (min(1.0, float(curr) / float(total))) * 0.60
                        status_text = msg if msg else f"Đang kết xuất toàn bộ file ({curr}/{total} khối)..."
                        progress_callback(status_text, pct)
                    else:
                        progress_callback(msg or "Đang kết xuất tài liệu Word...", 0.50)

                self.renderer.progress_callback = _render_progress

            # Pass cancel_check hook to renderer
            if cancel_check:
                self.renderer.cancel_check = cancel_check

            # Execute pywin32 rendering (unify_document_fonts already runs at end of renderer.render)
            self.renderer.render(blocks, doc, word)

            if cancel_check and cancel_check():
                raise KeyboardInterrupt("Đã tạm dừng tạo DOCX theo yêu cầu.")

            if progress_callback:
                progress_callback("Đang nhúng mã nguồn ULN gốc...", 0.85)

            # Embed raw ULN into Word CustomXMLParts (100% native OpenXML, invisible in Word UI)
            try:
                safe_uln = uln_text.replace("]]>", "]]]]><![CDATA[>")
                xml_part = f"<uln_raw_data><![CDATA[{safe_uln}]]></uln_raw_data>"
                doc.CustomXMLParts.Add(xml_part)
            except Exception as e_xml:
                print(f"[ULNCompiler] Warning adding CustomXMLParts: {e_xml}")

            if progress_callback:
                progress_callback("Đang lưu file DOCX...", 0.95)

            # Save as DOCX (FileFormat = 16)
            try:
                doc.SaveAs2(abs_output_path, FileFormat=16)
            except Exception:
                # If target filename is currently open/locked, save with a timestamp suffix
                base, ext = os.path.splitext(abs_output_path)
                fallback_path = f"{base}_{int(time.time())}{ext}"
                try:
                    doc.SaveAs2(fallback_path, FileFormat=16)
                    abs_output_path = fallback_path
                except Exception as save_err:
                    print(f"[ULNCompiler] Could not save DOCX file: {save_err}")

            compilation_succeeded = True

            if visible or keep_open:
                try:
                    doc.Saved = True
                    word.ScreenUpdating = True
                    word.Visible = True
                    try:
                        word.Selection.Collapse(0)
                    except Exception:
                        pass
                    try:
                        word.ActiveWindow.View.Type = 3  # wdPrintView = 3
                    except Exception:
                        pass
                    try:
                        word.WindowState = 1  # wdWindowStateMaximize = 1
                    except Exception:
                        pass
                    word.Activate()

                    try:
                        import ctypes
                        hwnd = word.ActiveWindow.Hwnd
                        ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
                        ctypes.windll.user32.SetForegroundWindow(hwnd)
                    except Exception:
                        pass
                except Exception:
                    pass

            if progress_callback:
                progress_callback("Hoàn tất tạo tài liệu!", 1.0)

            return abs_output_path

        except KeyboardInterrupt:
            was_cancelled = True
            if word and doc:
                try:
                    word.ScreenUpdating = True
                    word.Visible = True
                    word.Activate()
                except Exception:
                    pass
            raise KeyboardInterrupt("Đã tạm dừng tạo DOCX theo yêu cầu.")

        except Exception as e:
            # If an error occurred and Word is NOT left open successfully, we MUST quit word to prevent zombie processes!
            if word and not compilation_succeeded:
                try:
                    if doc:
                        doc.Close(False)
                except Exception:
                    pass
                if locals().get("using_shared_word"):
                    close_shared_word()
                else:
                    try:
                        word.Quit()
                    except Exception:
                        pass
                word = None
                doc = None
            raise e

        finally:
            if not keep_open and not was_cancelled:
                if doc:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
                if word and not locals().get("using_shared_word"):
                    try:
                        word.Quit()
                    except Exception:
                        pass
            elif compilation_succeeded or was_cancelled:
                # Fully detach COM object references so Word operates as a standalone user window
                try:
                    if doc:
                        doc.Saved = True
                except Exception:
                    pass
                doc = None
                word = None

            if not locals().get("using_shared_word"):
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    def compile_file(
        self,
        input_filepath: str,
        output_filepath: str,
        visible: bool = False,
        background_mode: Optional[bool] = None,
    ) -> str:
        """Loads a .txt/.uln ULN file and compiles it to DOCX (fast XML batch when headless)."""
        with open(input_filepath, "r", encoding="utf-8") as f:
            uln_text = f.read()
        bg = (not visible) if background_mode is None else bool(background_mode)
        return self.compile(uln_text, output_filepath, visible=visible, background_mode=bg)

    def convert_docx_to_pdf(self, docx_path: str, pdf_path: str) -> bool:
        """Converts DOCX to PDF using pywin32 COM (Word native engine).
        Stages input through a temp folder when inside Downloads to avoid Word Protected View hangs."""
        if not pywin32_available:
            return False

        abs_docx = os.path.abspath(docx_path)
        abs_pdf = os.path.abspath(pdf_path)
        pdf_dir = os.path.dirname(abs_pdf)
        if pdf_dir:
            os.makedirs(pdf_dir, exist_ok=True)

        needs_stage = "downloads" in os.path.normpath(abs_docx).lower().split(os.sep)
        tmp_dir_ctx = tempfile.TemporaryDirectory(prefix="uln_pdf_") if needs_stage else None

        word = None
        doc = None
        try:
            open_docx = abs_docx
            out_pdf = abs_pdf
            if tmp_dir_ctx is not None:
                open_docx = os.path.join(tmp_dir_ctx.name, os.path.basename(abs_docx))
                out_pdf = os.path.join(tmp_dir_ctx.name, os.path.basename(abs_pdf))
                shutil.copy2(abs_docx, open_docx)

            pythoncom.CoInitialize()
            word = _dispatch_word_app()
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(open_docx, ReadOnly=True)
            doc.ExportAsFixedFormat(out_pdf, 17)  # wdExportFormatPDF = 17
            doc.Close(False)
            doc = None

            if tmp_dir_ctx is not None and os.path.exists(out_pdf):
                shutil.copy2(out_pdf, abs_pdf)
            return os.path.exists(abs_pdf)
        except Exception as e:
            print(f"[ULNCompiler] PDF export failed: {e}")
            return False
        finally:
            if doc:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if word:
                try:
                    word.Quit()
                except Exception:
                    pass
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
            if tmp_dir_ctx is not None:
                try:
                    tmp_dir_ctx.cleanup()
                except Exception:
                    pass


_W_T_TAG = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"
_AUDIT_PATTERNS = {
    "uln_tags": re.compile(
        r"\[/?(?:TITLE|TOC|H[1-6]|P[0-2]|BOX|FORMULA|WORDBANK|BANNER|HR|DIVIDER|RULE|TABLE|TH|TR|TR_SUB|TD|CENTER|RIGHT|LEFT|JUSTIFY|QUOTE|NUM|OPT|TAB[2-4]?|PIC_GRID|INS|PAGE_BREAK|PAGEBREAK|PB)\b[^\]]*\]",
        re.IGNORECASE,
    ),
    "inline_braces": re.compile(r"\{(?:[biu]|sub|sup|subscript|superscript|hl|highlight|upper|color:[^}]+|bg:[^}]+|align:[^}]+)(?:,[a-z0-9#:-]+)*\}", re.IGNORECASE),
    "asterisks": re.compile(r"\*"),
    "bullet_dots": re.compile(r"[\u2022\u25e6\u25aa\u25cf\u25cb\u2023]"),
    "em_en_dashes": re.compile(r"[\u2013\u2014]"),
    "pipes": re.compile(r"\|"),
    "latex": re.compile(r"(?:\$(?!\d)|\\rightarrow|\\leftarrow|\\leftrightarrow)"),
    "backticks": re.compile(r"`"),
    "emojis": re.compile(r"(?![\u2713\u2714\u2756\u27a2])[\U0001F300-\U0001FAFF\u2600-\u27BF\uFE0F]"),
    "blank_tags": re.compile(r"<blank>", re.IGNORECASE),
}


def audit_docx(docx_path: str) -> Dict[str, List[str]]:
    """Audits a compiled .docx for ZIP integrity, leaked ULN tags, asterisks, bullet dots, dashes, pipes, LaTeX, and emojis."""
    findings: Dict[str, List[str]] = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        bad = zf.testzip()
        findings["zip_crc_error"] = [str(bad)] if bad is not None else []
        root = ET.fromstring(zf.read("word/document.xml"))
    full_text = "".join(el.text or "" for el in root.iter(_W_T_TAG))
    for key, pat in _AUDIT_PATTERNS.items():
        findings[key] = pat.findall(full_text)
    return findings


def extract_raw_uln(docx_path: str) -> Optional[str]:
    """
    Extracts raw ULN source text embedded in a .docx file without requiring MS Word.
    Returns the raw string if present, or None.
    """
    if not os.path.exists(docx_path):
        return None
    try:
        with zipfile.ZipFile(docx_path, 'r') as zf:
            for target_name in ['customXml/uln_raw_source.txt', 'uln_raw_source.txt', 'word/uln_raw_source.txt']:
                if target_name in zf.namelist():
                    raw = zf.read(target_name).decode('utf-8', errors='ignore')
                    return raw.replace('\r\n', '\n')

            for name in zf.namelist():
                if name.endswith('.xml') or 'custom' in name.lower():
                    xml_bytes = zf.read(name)
                    if b'uln_raw_data' in xml_bytes or b'ULN_RAW' in xml_bytes:
                        xml_str = xml_bytes.decode('utf-8', errors='ignore')
                        m = re.search(r'<uln_raw_data[^>]*>(?:<!\[CDATA\[)?(.*?)(?:\]\]>)?</uln_raw_data>', xml_str, re.DOTALL | re.IGNORECASE)
                        if m:
                            raw = m.group(1).replace("]]]]><![CDATA[>", "]]>")
                            raw = html.unescape(raw)
                            return raw.replace('\r\n', '\n')
    except Exception as e:
        print(f"[ULNCompiler] Could not extract raw ULN from {docx_path}: {e}")
    return None


def has_embedded_uln(docx_path: str) -> bool:
    """Checks if a docx file contains embedded raw ULN data."""
    raw = extract_raw_uln(docx_path)
    return raw is not None and len(raw.strip()) > 0


def embed_raw_uln_docx(docx_path: str, raw_uln_text: str) -> bool:
    """
    Natively embeds raw ULN into a DOCX file using both ZIP package injection
    and Word COM CustomXMLParts for maximum compatibility and resilience.
    """
    if not os.path.exists(docx_path):
        return False

    abs_path = os.path.abspath(docx_path)
    zip_success = False

    # 1. Pure Python zipfile injection (fast, safe, 100% reliable without needing MS Word)
    temp_zip = abs_path + ".tmp.zip"
    try:
        with zipfile.ZipFile(abs_path, 'r') as zin:
            with zipfile.ZipFile(temp_zip, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename not in ['customXml/uln_raw_source.txt', 'uln_raw_source.txt']:
                        zout.writestr(item, zin.read(item.filename))
                zout.writestr('customXml/uln_raw_source.txt', raw_uln_text.encode('utf-8'))
        os.replace(temp_zip, abs_path)
        zip_success = True
    except Exception as ze:
        print(f"[ULNCompiler] Zipfile embedding note: {ze}")
        if os.path.exists(temp_zip):
            try:
                os.remove(temp_zip)
            except Exception:
                pass

    # 2. Also sync with Word COM CustomXMLParts if Word COM is available
    word = None
    doc = None
    try:
        pythoncom.CoInitialize()
        word = win32com.client.Dispatch("Word.Application")
        try:
            word.DisplayAlerts = 0
        except Exception:
            pass
        doc = word.Documents.Open(abs_path)

        # Safe deletion: collect parts first to avoid modifying collection during forward iteration
        parts_to_delete = []
        for part in doc.CustomXMLParts:
            try:
                if 'uln_raw_data' in part.XML:
                    parts_to_delete.append(part)
            except Exception:
                pass

        for p in parts_to_delete:
            try:
                p.Delete()
            except Exception:
                pass

        safe_uln = raw_uln_text.replace("]]>", "]]]]><![CDATA[>")
        xml_part = f"<uln_raw_data><![CDATA[{safe_uln}]]></uln_raw_data>"
        doc.CustomXMLParts.Add(xml_part)
        doc.Save()
        return True
    except Exception as e:
        print(f"[ULNCompiler] Word COM note: {e}")
        return zip_success
    finally:
        if doc:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word:
            try:
                word.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def scan_folder_for_uln_docx(folder_path: str, only_embedded: bool = False) -> List[Dict[str, Any]]:
    """Scans a directory for .docx files, inspecting each for embedded raw ULN."""
    results = []
    if not os.path.exists(folder_path):
        return results
    try:
        entries = sorted(os.listdir(folder_path))
    except Exception:
        return results

    for fname in entries:
        if not fname.lower().endswith(".docx") or fname.startswith("~$"):
            continue
        fpath = os.path.join(folder_path, fname)
        try:
            stat = os.stat(fpath)
            size_kb = stat.st_size / 1024.0
            mtime = datetime.fromtimestamp(stat.st_mtime).strftime("%d/%m/%Y %H:%M")
            raw_uln = extract_raw_uln(fpath)
            has_uln = (raw_uln is not None and len(raw_uln.strip()) > 0)
            if only_embedded and not has_uln:
                continue
            results.append({
                "filename": fname,
                "filepath": fpath,
                "size_kb": size_kb,
                "mtime": mtime,
                "has_uln": has_uln,
                "raw_uln": raw_uln or ""
            })
        except Exception:
            continue
    return results
