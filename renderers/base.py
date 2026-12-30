"""
renderers/base.py - Core Word COM Document Renderer Engine.
Orchestrates tag-driven ULN rendering using modular mixins without method shadowing.
"""

import os
import re
import math
import threading
from typing import List, Dict, Any, Optional, Callable
from renderers.common.fast_com import FastSelectionProxy, flush_sel, invalidate_sel
from renderers.common.ooxml_builder import (
    build_hr_para_xml,
    build_banner_para_xml,
    build_section_h2_xml,
)

try:
    import pythoncom
    import win32com.client
    pywin32_available = True
except ImportError:
    pywin32_available = False

try:
    import ctypes
    _user32 = ctypes.windll.user32
    _get_async_key_state = _user32.GetAsyncKeyState
    _get_foreground_window = _user32.GetForegroundWindow
    _get_window_thread_process_id = _user32.GetWindowThreadProcessId
except Exception:
    _user32 = None
    _get_async_key_state = None
    _get_foreground_window = None
    _get_window_thread_process_id = None

from core.models import ULNBlock, InlineSpan, PicInfo
from core.parser import parse_pic_tag, parse_inline_spans
from renderers.utils import (
    cm_to_pt,
    pt_to_cm,
    COLOR_NAME_TO_RGB,
    HIGHLIGHT_NAME_TO_INDEX,
    parse_color_to_rgb_int,
    extract_question_prefix_and_body,
    split_line_into_option_items,
    apply_title_case_to_text,
    apply_sentence_case_to_text,
    SUPPORTED_IMAGE_EXTENSIONS,
    ensure_word_compatible_image,
    natural_sort_key,
)
from renderers import RendererBlocksMixin


def count_total_render_blocks(blocks: List[ULNBlock]) -> int:
    """Recursively counts all leaf/atomic render blocks across the document."""
    total = 0
    for b in blocks:
        if b.children:
            total += count_total_render_blocks(b.children)
        else:
            total += 1
    return max(1, total)


class ULNWordRenderer(RendererBlocksMixin):
    """
    Pure tag-driven pywin32 COM document renderer with adaptive column calculation,
    GDI text measurement, and zero text wrapping into column 1.
    Inherits all exercise and typography renderers cleanly via RendererBlocksMixin.
    """

    def __init__(self, settings: Optional[Dict[str, Any]] = None):
        self.settings = settings or {}

        # Document-wide Progress Tracking
        self.total_doc_blocks: int = 0
        self.processed_doc_blocks: int = 0

        # Default Typography and Margin Settings
        self.font_name = self.settings.get("font_name") or self.settings.get("font_family") or "Times New Roman"
        self.font_size = float(self.settings.get("font_size", 12.0))
        self.margin_top = float(self.settings.get("margin_top", 2.0))
        self.margin_bottom = float(self.settings.get("margin_bottom", 2.0))
        self.margin_left = float(self.settings.get("margin_left", 3.0))
        self.margin_right = float(self.settings.get("margin_right", 1.5))
        self.line_spacing = float(self.settings.get("line_spacing", 1.0))
        self.enable_page_numbers = self.settings.get("enable_page_numbers", True)
        self.compact = bool(self.settings.get("compact", False))
        self.orientation = str(self.settings.get("orientation", "portrait")).strip().lower()
        self.table_header_shading = self.settings.get("table_header_shading", "ECEFF4")
        self.box_shading = self.settings.get("box_shading", "F7F8FA")
        self.table_bw_style = bool(self.settings.get("bw_style", False))
        self._pending_page_break = False
        self._table_autonum_seq = 0

        # Question & Option Styling Settings
        self.question_prefix = self.settings.get("question_prefix", "")  # e.g. "", "Question ", "Câu "
        self.question_delimiter = self.settings.get("question_delimiter") or self.settings.get("question_delim") or "."
        self.question_color = self.settings.get("question_color", "#000000")  # Hex or color name
        self.opt_color = self.settings.get("opt_color") or self.settings.get("option_color") or "#000000"
        self.option_color = self.opt_color
        self.instruction_color = self.settings.get("instruction_color") or self.settings.get("ins_color") or "#000000"

        # Image Queue & State
        self.user_images = list(self.settings.get("user_images", []))
        self.user_img_idx = 0
        self.is_first_question_in_num_block = False
        self.current_group_opt_cols = None
        self.current_group_max_item_len = None
        self.last_rendered_tag = None
        self.current_exercise_q_num = 1

        # Cancellation & Progress Handlers
        self.cancel_event: Optional[threading.Event] = self.settings.get("cancel_event", None)
        self.cancel_checker: Optional[Callable[[], bool]] = self.settings.get("cancel_checker", None)
        self.progress_callback: Optional[Callable[[int, int, str], None]] = self.settings.get("progress_callback", None)
        self.listen_esc = self.settings.get("listen_esc", True)

    def check_cancellation(self):
        """Checks cancellation event, callback, or focused ESC key press without intercepting other apps."""
        if self.cancel_event and self.cancel_event.is_set():
            raise KeyboardInterrupt("Tác vụ tạo DOCX đã bị người dùng hủy.")

        if self.cancel_checker and self.cancel_checker():
            raise KeyboardInterrupt("Tác vụ tạo DOCX đã bị người dùng hủy.")

        # If ESC key check is enabled, verify foreground window belongs to current process or MS Word
        if self.listen_esc and _get_async_key_state and (_get_async_key_state(0x1B) & 0x8000):
            if _get_foreground_window and _get_window_thread_process_id:
                try:
                    hwnd = _get_foreground_window()
                    pid = ctypes.wintypes.DWORD()
                    _get_window_thread_process_id(hwnd, ctypes.byref(pid))
                    current_pid = os.getpid()
                    # Only cancel if user pressed ESC while active on our app or MS Word
                    if pid.value == current_pid:
                        raise KeyboardInterrupt("Tác vụ tạo DOCX đã bị người dùng hủy bằng phím ESC.")
                except Exception:
                    pass

    def get_next_image_path(self, pic: Optional[PicInfo] = None) -> Optional[str]:
        """Returns next user-queued image in order, or falls back to test pic directory, converted if needed."""
        found_path = None
        if self.user_img_idx < len(self.user_images):
            img_path = self.user_images[self.user_img_idx]
            self.user_img_idx += 1
            if os.path.exists(img_path):
                found_path = img_path

        if not found_path and pic and pic.filepath and os.path.exists(pic.filepath):
            found_path = pic.filepath

        if not found_path:
            test_pic_dir = os.path.abspath(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "test pic"))
            if os.path.exists(test_pic_dir):
                pics = [
                    os.path.join(test_pic_dir, f)
                    for f in os.listdir(test_pic_dir)
                    if f.lower().endswith(SUPPORTED_IMAGE_EXTENSIONS)
                ]
                if pics:
                    pics.sort(key=lambda p: natural_sort_key(os.path.basename(p)))
                    idx = abs(hash(pic.description if pic else "img")) % len(pics)
                    found_path = pics[idx]

        if found_path:
            img_cache = getattr(self, "_compat_img_cache", None)
            if img_cache is None:
                img_cache = {}
                self._compat_img_cache = img_cache
            if found_path not in img_cache:
                img_cache[found_path] = ensure_word_compatible_image(found_path)
            return img_cache[found_path]

        return None

    def configure_document(self, doc, blocks: Optional[List[ULNBlock]] = None, fast_styles: bool = False):
        """Applies page setup margins and configures consistent document-level typography styles."""
        self.check_cancellation()
        ps = doc.PageSetup
        is_landscape = (getattr(self, "orientation", "portrait") == "landscape")
        try:
            ps.Orientation = 1 if is_landscape else 0
        except Exception:
            pass
        ps.PageWidth = cm_to_pt(29.7 if is_landscape else 21.0)
        ps.PageHeight = cm_to_pt(21.0 if is_landscape else 29.7)
        ps.TopMargin = cm_to_pt(self.margin_top)
        ps.BottomMargin = cm_to_pt(self.margin_bottom)
        ps.LeftMargin = cm_to_pt(self.margin_left)
        ps.RightMargin = cm_to_pt(self.margin_right)
        try:
            ps.HeaderDistance = cm_to_pt(1.0 if self.margin_top >= 2.0 else 0.5)
            ps.FooterDistance = cm_to_pt(1.0 if self.margin_bottom >= 2.0 else 0.5)
        except Exception:
            pass

        self._styles_cache = {}
        # Enforce Normal style typography
        try:
            normal_style = doc.Styles("Normal")
            self._styles_cache["Normal"] = normal_style
            if fast_styles:
                nf = normal_style.Font
                nf.Name = self.font_name
                nf.Size = self.font_size
            else:
                self.apply_font_family(normal_style.Font, self.font_name, self.font_size)
            npf = normal_style.ParagraphFormat
            npf.SpaceBefore = 0
            npf.SpaceAfter = 0
            npf.LineSpacingRule = 0  # wdLineSpaceSingle (1.0)
        except Exception:
            pass

        # Collect only Heading levels present in blocks (avoids unused COM RPCs)
        used_headings = set()
        if blocks is not None:
            def _scan_h(blks):
                for b in blks:
                    if b.tag in ("H1", "H2", "H3", "H4", "H5", "H6"):
                        used_headings.add(int(b.tag[1]))
                    if b.children:
                        _scan_h(b.children)
            _scan_h(blocks)
        else:
            used_headings = {1, 2, 3, 4, 5, 6}

        for h_idx in sorted(used_headings):
            try:
                h_name = f"Heading {h_idx}"
                h_style = doc.Styles(h_name)
                self._styles_cache[h_name] = h_style
                if fast_styles:
                    h_style.Font.Name = self.font_name
                else:
                    self.apply_font_family(h_style.Font, self.font_name)
            except Exception:
                pass

    def unify_document_fonts(self, doc):
        """Unifies document-wide text runs, tables, and shape text ranges to the configured font."""
        try:
            self.apply_font_family(doc.Content.Font, self.font_name)
        except Exception:
            pass

        try:
            for tbl in doc.Tables:
                self.apply_font_family(tbl.Range.Font, self.font_name)
        except Exception:
            pass

        try:
            for shape in doc.Shapes:
                try:
                    if shape.TextFrame.HasText:
                        self.apply_font_family(shape.TextFrame.TextRange.Font, self.font_name)
                except Exception:
                    pass
        except Exception:
            pass

    def apply_page_numbers(self, doc):
        """Applies footer page numbering AFTER all content has finished rendering to avoid rendering lag."""
        if not self.enable_page_numbers:
            return

        try:
            self.check_cancellation()
            fields = doc.Fields
            for section in doc.Sections:
                footer = section.Footers(1)  # wdHeaderFooterPrimary = 1
                fr = footer.Range
                self.apply_font_family(fr.Font, self.font_name, 11.0)
                fr.Text = ""

                fields.Add(Range=fr, Type=-1, Text="PAGE")  # wdFieldPage = -1
                fr2 = footer.Range
                fr2.InsertAfter(" / ")
                fr2.Collapse(0)  # wdCollapseEnd = 0
                fields.Add(Range=fr2, Type=-1, Text="NUMPAGES")

                try:
                    fr_all = footer.Range
                    fpf = fr_all.ParagraphFormat
                    fpf.TabStops.ClearAll()
                    fpf.Alignment = 1  # wdAlignParagraphCenter = 1
                except Exception:
                    pass

            try:
                fields.Update()
            except Exception:
                pass
        except Exception as e:
            print(f"[ULNRenderer] Warning applying page numbers: {e}")

    def setup_tab_stops(self, sel, num_cols: int, left_indent_cm: float, printable_width_cm: float, max_item_len: int = 0) -> float:
        """Calculates exact equal column division for tab stops so option columns ALWAYS align vertically across all questions."""
        remaining_width_cm = printable_width_cm - left_indent_cm
        col_width_cm = remaining_width_cm / max(1, num_cols)

        sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
        sel.ParagraphFormat.TabStops.ClearAll()

        for c in range(1, num_cols):
            tab_pos_cm = left_indent_cm + (col_width_cm * c)
            sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(tab_pos_cm), Alignment=0)

    def is_in_multiple_choice_question(self, blocks: List[ULNBlock], curr_idx: int) -> bool:
        """
        Scans forward from curr_idx to determine if an [OPT] block follows within the current question/dialogue.
        Stops scanning when a new numbered question, section header (H1-H6), BOX, TABLE, or PIC_GRID is reached.
        """
        for k in range(curr_idx + 1, len(blocks)):
            b = blocks[k]
            if b.tag == "OPT":
                return True
            if b.tag in ("H1", "H2", "H3", "H4", "H5", "H6", "BOX", "FORMULA", "WORDBANK", "BANNER", "HR", "TABLE", "PIC_GRID") or b.tag.startswith("BOX:"):
                break
            if b.tag == "P0":
                pref, delim, q_num, _ = extract_question_prefix_and_body(b.content)
                if q_num is not None:
                    break
        return False

    def report_progress(self, block: ULNBlock):
        """Dispatches monotonic whole-document rendering progress updates."""
        if not self.progress_callback or block.children:
            return
        curr = min(self.total_doc_blocks, max(1, self.processed_doc_blocks))
        total = max(1, self.total_doc_blocks)

        q_info = ""
        if block.content:
            pref, delim, q_num, _ = extract_question_prefix_and_body(block.content)
            if q_num is not None:
                q_info = f"Câu #{q_num}"
            elif block.tag.startswith("H"):
                q_info = f"Tiêu đề {block.tag}"
        elif block.col1:
            pref, delim, q_num, _ = extract_question_prefix_and_body(block.col1)
            if q_num is not None:
                q_info = f"Câu #{q_num}"

        pct_val = int(round((curr / total) * 100))
        if q_info:
            msg = f"Đang kết xuất toàn bộ file ({curr}/{total}): {q_info}..."
        else:
            msg = f"Đang kết xuất toàn bộ file: {curr}/{total} khối ({pct_val}%)..."

        try:
            self.progress_callback(curr, total, msg)
        except Exception:
            pass

    def render(self, blocks: List[ULNBlock], doc, word, is_root: bool = True):
        """Renders parsed ULNBlocks into the active document purely driven by structural AST tags."""
        if is_root:
            try:
                self._word_is_visible = bool(word.Visible)
            except Exception:
                self._word_is_visible = False
            use_xml_batch = not self._word_is_visible
            self.configure_document(doc, blocks, fast_styles=use_xml_batch)
            self.total_doc_blocks = count_total_render_blocks(blocks)
            self.processed_doc_blocks = 0
            self._fast_sel = FastSelectionProxy(
                word.Selection,
                doc=doc,
                xml_batch=use_xml_batch,
                font_name=self.font_name,
                font_size=self.font_size,
                styles_cache=self._styles_cache,
            )
        sel = getattr(self, "_fast_sel", None)
        if sel is None:
            sel = FastSelectionProxy(word.Selection)
            self._fast_sel = sel
        word_is_visible = getattr(self, "_word_is_visible", False)

        page_width_cm = 29.7 if getattr(self, "orientation", "portrait") == "landscape" else 21.0
        printable_width_cm = page_width_cm - self.margin_left - self.margin_right
        total_blocks = len(blocks)

        idx_block = 0
        while idx_block < total_blocks:
            self.check_cancellation()
            block = blocks[idx_block]
            tag = block.tag

            if not block.children:
                self.processed_doc_blocks = min(self.total_doc_blocks, self.processed_doc_blocks + 1)
                self.report_progress(block)

            sel.Font.Italic = 0
            sel.Font.Bold = 0
            sel.Font.Underline = 0
            sel.Font.Subscript = 0
            sel.Font.Superscript = 0
            sel.Font.Color = 0

            if tag == "PAGE_BREAK":
                self._pending_page_break = True
                idx_block += 1
                continue

            consume_pb = bool(getattr(self, "_pending_page_break", False))
            if consume_pb and (tag in ("TABLE", "BOX", "FORMULA", "WORDBANK", "PIC", "PIC_GRID", "OPT") or tag.startswith("BOX:") or tag.startswith("TAB")):
                pb_xml = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>'
                if not (hasattr(sel, "append_block_xml") and sel.append_block_xml(pb_xml)):
                    try:
                        sel.InsertBreak(7)  # wdPageBreak = 7
                    except Exception:
                        pass
                self._pending_page_break = False
                consume_pb = False

            if tag == "HR":
                hr_sb = 4.0 if self.compact else 6.0
                hr_sa = 4.0 if self.compact else 6.0
                hr_xml = build_hr_para_xml(
                    space_before_pt=0.0 if consume_pb else hr_sb,
                    space_after_pt=hr_sa,
                    page_break_before=consume_pb,
                )
                self._pending_page_break = False
                if not (hasattr(sel, "append_block_xml") and sel.append_block_xml(hr_xml)):
                    try:
                        sel.Range.ListFormat.RemoveNumbers()
                    except Exception:
                        pass
                    sel.ParagraphFormat.LeftIndent = 0
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.SpaceBefore = 0 if consume_pb else hr_sb
                    sel.ParagraphFormat.SpaceAfter = hr_sa
                    sel.ParagraphFormat.PageBreakBefore = consume_pb
                    sel.ParagraphFormat.KeepWithNext = False
                    sel.Font.Size = 4
                    try:
                        bdr = sel.ParagraphFormat.Borders(-3)  # wdBorderBottom
                        bdr.LineStyle = 1
                        bdr.LineWidth = 6
                        bdr.Color = 0xBFBFBF
                    except Exception:
                        pass
                    sel.TypeParagraph()
                    try:
                        sel.ParagraphFormat.Borders(-3).LineStyle = 0
                    except Exception:
                        pass
                    sel.ParagraphFormat.PageBreakBefore = False
                    sel.Font.Size = self.font_size

            elif tag == "BANNER":
                self.current_exercise_q_num = 1
                self._exercise_list_template = None
                self.is_first_question_in_num_block = True
                is_after_box_b = (
                    self.last_rendered_tag in ("BOX", "FORMULA", "WORDBANK")
                    or str(self.last_rendered_tag or "").startswith("BOX:")
                )
                b_sb = 0.0 if consume_pb else ((4.0 if self.compact else 6.0) if is_after_box_b else (8.0 if self.compact else 10.0))
                b_sa = 4.0 if self.compact else 5.0
                b_fill = "F2F2F2" if self.table_bw_style else (self.box_shading or "F2F4F7")
                ins_col = parse_color_to_rgb_int(self.instruction_color)
                q_col = parse_color_to_rgb_int(self.question_color)
                banner_xml = build_banner_para_xml(
                    block.spans,
                    font_name=self.font_name,
                    font_size_pt=self.font_size,
                    fill_hex=b_fill,
                    border_hex="222222",
                    space_before_pt=b_sb,
                    space_after_pt=b_sa,
                    keep_with_next=True,
                    page_break_before=consume_pb,
                    align=block.align or "left",
                    instruction_color_bgr=ins_col,
                    question_color_bgr=q_col,
                )
                self._pending_page_break = False
                if not (hasattr(sel, "append_block_xml") and sel.append_block_xml(banner_xml)):
                    try:
                        sel.Range.ListFormat.RemoveNumbers()
                    except Exception:
                        pass
                    sel.ParagraphFormat.LeftIndent = cm_to_pt(0.1)
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.SpaceBefore = b_sb
                    sel.ParagraphFormat.SpaceAfter = b_sa
                    sel.ParagraphFormat.LineSpacingRule = 0
                    sel.ParagraphFormat.KeepWithNext = True
                    sel.ParagraphFormat.PageBreakBefore = consume_pb
                    sel.ParagraphFormat.Alignment = {"left": 0, "center": 1, "right": 2, "justify": 3}.get((block.align or "").lower(), 0)
                    try:
                        lb = sel.ParagraphFormat.Borders(-2)  # wdBorderLeft
                        lb.LineStyle = 1
                        lb.LineWidth = 24
                        lb.Color = 0x222222
                        f_bgr = parse_color_to_rgb_int(f"#{str(b_fill).lstrip('#')}")
                        if f_bgr is not None:
                            sel.ParagraphFormat.Shading.BackgroundPatternColor = f_bgr
                    except Exception:
                        pass
                    self.write_inline_spans(sel, block.spans, default_bold=True)
                    sel.TypeParagraph()
                    try:
                        sel.ParagraphFormat.Borders(-2).LineStyle = 0
                        sel.ParagraphFormat.Shading.BackgroundPatternColor = -16777216  # wdColorAutomatic
                    except Exception:
                        pass
                    sel.ParagraphFormat.LeftIndent = 0
                    sel.ParagraphFormat.KeepWithNext = False
                    sel.ParagraphFormat.PageBreakBefore = False
                    sel.ParagraphFormat.Alignment = 0

            elif tag == "TITLE":
                try:
                    sel.Style = self._styles_cache.get("Normal") or doc.Styles("Normal")
                except Exception:
                    pass
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.SpaceBefore = 0 if (self.compact and idx_block == 0) else (6 if self.compact else 12)
                sel.ParagraphFormat.SpaceAfter = 6 if self.compact else 8
                sel.ParagraphFormat.LineSpacingRule = 0
                sel.ParagraphFormat.KeepWithNext = True
                sel.ParagraphFormat.PageBreakBefore = consume_pb
                self._pending_page_break = False
                sel.ParagraphFormat.Alignment = {"left": 0, "center": 1, "right": 2, "justify": 3}.get((block.align or "").lower(), 1)
                title_sz = 14.0 if self.font_size >= 11.0 else min(14.0, self.font_size + 2.0)
                self.write_inline_spans(sel, block.spans, default_bold=True, default_uppercase=True, custom_font_size=title_sz, force_color=0)
                sel.TypeParagraph()
                sel.ParagraphFormat.KeepWithNext = False
                sel.ParagraphFormat.PageBreakBefore = False
                sel.ParagraphFormat.Alignment = 0

            elif tag == "TOC":
                marker = f"__ULN_TOC_{(block.content or '1-2').replace('-', '_')}__"
                if not hasattr(self, "_toc_markers"):
                    self._toc_markers = []
                self._toc_markers.append((marker, block.content or "1-2"))
                toc_p_xml = f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:t>{marker}</w:t></w:r></w:p>'
                if not (hasattr(sel, "append_block_xml") and sel.append_block_xml(toc_p_xml)):
                    sel.ParagraphFormat.PageBreakBefore = consume_pb
                    sel.TypeText(marker)
                    sel.TypeParagraph()
                self._pending_page_break = False

            elif tag == "H1":
                try:
                    sel.Style = self._styles_cache.get("Heading 1") or doc.Styles("Heading 1")
                except Exception:
                    pass
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.SpaceBefore = 0 if (self.compact and (idx_block == 0 or consume_pb)) else (6 if self.compact else 12)
                sel.ParagraphFormat.SpaceAfter = 4 if self.compact else 6
                sel.ParagraphFormat.LineSpacingRule = 0
                sel.ParagraphFormat.KeepWithNext = True
                sel.ParagraphFormat.PageBreakBefore = (idx_block > 0) or consume_pb
                self._pending_page_break = False
                sel.ParagraphFormat.Alignment = {"left": 0, "center": 1, "right": 2, "justify": 3}.get((block.align or "").lower(), 1)
                h1_sz = 14.0 if self.font_size >= 11.0 else min(14.0, self.font_size + 2.0)
                self.write_inline_spans(sel, block.spans, default_bold=True, default_uppercase=True, custom_font_size=h1_sz, force_color=0)
                sel.TypeParagraph()
                sel.ParagraphFormat.KeepWithNext = False
                sel.ParagraphFormat.PageBreakBefore = False
                sel.ParagraphFormat.Alignment = 0

            elif tag == "H2":
                h2_text = "".join(s.text for s in block.spans).strip()
                is_major_unit = bool(re.match(r'^(?:UNIT|BÀI|CHƯƠNG|CHAPTER|MODULE|THEME)\s+[0-9IVXLCDM]+\b', h2_text, re.IGNORECASE))
                is_part_section = bool(re.match(r'^(?:PHẦN|PART)\s+[0-9IVXLCDM]+\b', h2_text, re.IGNORECASE))
                default_h2_align = 1 if is_major_unit else 0
                resolved_h2_align = {"left": 0, "center": 1, "right": 2, "justify": 3}.get((block.align or "").lower(), default_h2_align)
                h2_sz = 14.0 if (is_major_unit and self.font_size >= 11.0) else min(13.0, max(11.0, self.font_size + 1.0))
                h2_sb = 0.0 if consume_pb else (10.0 if self.compact else 14.0)
                h2_sa = 4.0 if self.compact else 6.0
                self._pending_page_break = False

                used_xml_h2 = False
                if is_part_section and resolved_h2_align == 0 and hasattr(sel, "append_block_xml"):
                    h2_xml = build_section_h2_xml(
                        block.spans,
                        font_name=self.font_name,
                        font_size_pt=h2_sz,
                        space_before_pt=h2_sb,
                        space_after_pt=h2_sa,
                        page_break_before=consume_pb,
                        border_hex="404040",
                    )
                    used_xml_h2 = bool(sel.append_block_xml(h2_xml))

                if not used_xml_h2:
                    try:
                        sel.Style = self._styles_cache.get("Heading 2") or doc.Styles("Heading 2")
                    except Exception:
                        pass
                    sel.ParagraphFormat.LeftIndent = 0
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.SpaceBefore = h2_sb
                    sel.ParagraphFormat.SpaceAfter = h2_sa
                    sel.ParagraphFormat.LineSpacingRule = 0
                    sel.ParagraphFormat.KeepWithNext = True
                    sel.ParagraphFormat.PageBreakBefore = consume_pb
                    sel.ParagraphFormat.Alignment = resolved_h2_align
                    if is_part_section and resolved_h2_align == 0:
                        try:
                            bdr = sel.ParagraphFormat.Borders(-3)  # wdBorderBottom
                            bdr.LineStyle = 1
                            bdr.LineWidth = 6
                            bdr.Color = 0x404040
                        except Exception:
                            pass
                    self.write_inline_spans(sel, block.spans, default_bold=True, default_uppercase=True, custom_font_size=h2_sz, force_color=0)
                    sel.TypeParagraph()
                    if is_part_section and resolved_h2_align == 0:
                        try:
                            sel.ParagraphFormat.Borders(-3).LineStyle = 0
                        except Exception:
                            pass
                    sel.ParagraphFormat.KeepWithNext = False
                    sel.ParagraphFormat.PageBreakBefore = False
                    sel.ParagraphFormat.Alignment = 0

            elif tag == "H3":
                try:
                    sel.Style = self._styles_cache.get("Heading 3") or doc.Styles("Heading 3")
                except Exception:
                    pass
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.SpaceBefore = 0 if consume_pb else (8 if self.compact else 12)
                sel.ParagraphFormat.SpaceAfter = 3 if self.compact else 4
                sel.ParagraphFormat.LineSpacingRule = 0
                sel.ParagraphFormat.KeepWithNext = True
                sel.ParagraphFormat.PageBreakBefore = consume_pb
                self._pending_page_break = False
                sel.ParagraphFormat.Alignment = {"left": 0, "center": 1, "right": 2, "justify": 3}.get((block.align or "").lower(), 0)
                full_h3 = "".join(s.text for s in block.spans)
                has_vi = bool(re.search(r'[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđÀÁẠẢÃÂẦẤẬẨẪĂẰẮẶẲẴÈÉẸẺẼÊỀẾỆỂỄÌÍỊỈĨÒÓỌỎÕÔỒỐỘỔỖƠỜỚỢỞỠÙÚỤỦŨƯỪỨỰỬỮỲÝỴỶỸĐ]', full_h3))
                for s_idx, s in enumerate(block.spans):
                    if has_vi:
                        if s_idx == 0:
                            s.text = apply_sentence_case_to_text(s.text)
                    else:
                        s.text = apply_title_case_to_text(s.text)
                self.write_inline_spans(sel, block.spans, default_bold=True, force_color=0)
                sel.TypeParagraph()
                sel.ParagraphFormat.KeepWithNext = False
                sel.ParagraphFormat.PageBreakBefore = False
                sel.ParagraphFormat.Alignment = 0

            elif tag == "H4":
                try:
                    sel.Style = self._styles_cache.get("Heading 4") or doc.Styles("Heading 4")
                except Exception:
                    pass
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.SpaceBefore = 0 if consume_pb else (4 if self.compact else 8)
                sel.ParagraphFormat.SpaceAfter = 1.5 if self.compact else 4
                sel.ParagraphFormat.KeepWithNext = True
                sel.ParagraphFormat.PageBreakBefore = consume_pb
                self._pending_page_break = False
                sel.ParagraphFormat.Alignment = 0  # Left
                for s in block.spans:
                    s.text = apply_sentence_case_to_text(s.text)
                self.write_inline_spans(sel, block.spans, default_bold=True, force_color=0)
                sel.TypeParagraph()
                sel.ParagraphFormat.KeepWithNext = False
                sel.ParagraphFormat.PageBreakBefore = False

            elif tag == "H5":
                try:
                    sel.Style = self._styles_cache.get("Heading 5") or doc.Styles("Heading 5")
                except Exception:
                    pass
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.SpaceBefore = 0 if consume_pb else (3 if self.compact else 6)
                sel.ParagraphFormat.SpaceAfter = 1.5 if self.compact else 4
                sel.ParagraphFormat.KeepWithNext = True
                sel.ParagraphFormat.PageBreakBefore = consume_pb
                self._pending_page_break = False
                sel.ParagraphFormat.Alignment = 0  # Left
                for s in block.spans:
                    s.text = apply_sentence_case_to_text(s.text)
                self.write_inline_spans(sel, block.spans, default_bold=False, force_color=0)
                sel.TypeParagraph()
                sel.ParagraphFormat.KeepWithNext = False
                sel.ParagraphFormat.PageBreakBefore = False

            elif tag == "H6":
                try:
                    sel.Style = self._styles_cache.get("Heading 6") or doc.Styles("Heading 6")
                except Exception:
                    pass
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.SpaceBefore = 0 if consume_pb else (3 if self.compact else 6)
                sel.ParagraphFormat.SpaceAfter = 1.5 if self.compact else 4
                sel.ParagraphFormat.KeepWithNext = True
                sel.ParagraphFormat.PageBreakBefore = consume_pb
                self._pending_page_break = False
                sel.ParagraphFormat.Alignment = 0  # Left
                for s in block.spans:
                    s.text = apply_sentence_case_to_text(s.text)
                self.write_inline_spans(sel, block.spans, default_bold=False, default_italic=True, force_color=0)
                sel.TypeParagraph()
                sel.ParagraphFormat.KeepWithNext = False
                sel.ParagraphFormat.PageBreakBefore = False

            elif tag in ["P0", "P"]:
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.PageBreakBefore = consume_pb
                self._pending_page_break = False
                is_ins_block = block.is_instruction or any(s.is_instruction for s in block.spans)
                if is_ins_block:
                    self.current_exercise_q_num = 1
                    self._exercise_list_template = None
                    self.is_first_question_in_num_block = True

                has_next_opt = self.is_in_multiple_choice_question(blocks, idx_block)
                nxt_tag = blocks[idx_block + 1].tag.upper() if idx_block + 1 < len(blocks) else ""
                has_next_box = nxt_tag in ("BOX", "FORMULA", "WORDBANK") or nxt_tag.startswith("BOX:")
                has_next_table = (nxt_tag == "TABLE")
                has_next_bullet = (
                    idx_block + 1 < len(blocks)
                    and blocks[idx_block + 1].tag in ("P1", "P2")
                    and bool(re.match(r'^\s*(?:-|\+\)?|›|→|❖|➢|✓|✔)\s+', blocks[idx_block + 1].content or ""))
                )
                has_next_p1_trans = (
                    idx_block + 1 < len(blocks)
                    and blocks[idx_block + 1].tag == "P1"
                    and bool(re.match(r'^\s*\*?\(', blocks[idx_block + 1].content or ""))
                )
                has_next_indented_child = (
                    idx_block + 1 < len(blocks)
                    and blocks[idx_block + 1].tag == "P1"
                    and (
                        has_next_p1_trans
                        or bool(re.match(r'^\s*(?:\*{2,3}[^*]+?\*{2,3})\s*$', (block.content or "").strip()))
                    )
                )
                has_next_dlg = (idx_block + 1 < len(blocks) and blocks[idx_block + 1].tag in ["P1", "P0"] and bool(re.search(r'^\s*(?:(?:\*\*|\*|\[)?(?:Speaker\s+[A-Za-z0-9]+|[A-Za-z0-9_]+)\s*:(?:\*\*|\*|\])?)\s*', blocks[idx_block + 1].content, re.IGNORECASE)))
                has_next_rewrite_blank = (idx_block + 1 < len(blocks) and blocks[idx_block + 1].tag in ["P1", "P2"] and (
                    bool(re.search(r'<(?:blank|BLANK)>|\[(?:blank|BLANK)\]|_{3,}|(?:→|->)', blocks[idx_block + 1].content))
                ))
                pref_chk, delim_chk, q_num_chk, body_chk = extract_question_prefix_and_body(block.content)
                is_numbered_q = (q_num_chk is not None)
                is_dialogue_line = bool(re.search(r'(?:^|#\d+[\.\)]\s*)(?:(?:\*\*|\*|\[)?(?:Speaker\s+[A-Za-z0-9]+|[A-Za-z0-9_]+)\s*:(?:\*\*|\*|\])?)\s*', block.content, re.IGNORECASE))

                is_after_box = (
                    self.last_rendered_tag in ("BOX", "FORMULA", "WORDBANK")
                    or str(self.last_rendered_tag or "").startswith("BOX:")
                )
                if getattr(self, "is_inside_num_container", False) and tag != "PIC_GRID":
                    sel.ParagraphFormat.SpaceBefore = 0
                    sel.ParagraphFormat.SpaceAfter = 0 if (has_next_opt or has_next_dlg or has_next_rewrite_blank) else (1.5 if self.compact else 2.5)
                    sel.ParagraphFormat.LineSpacingRule = 0
                    sel.ParagraphFormat.KeepWithNext = bool(is_numbered_q and (has_next_opt or has_next_dlg or has_next_rewrite_blank))
                elif is_ins_block or (is_numbered_q and (has_next_opt or has_next_dlg or has_next_rewrite_blank)) or has_next_box:
                    sel.ParagraphFormat.SpaceBefore = (0 if self.compact else 4) if is_after_box else ((8 if self.compact else 10) if is_ins_block else (2 if self.compact else 4))
                    sel.ParagraphFormat.SpaceAfter = (6 if (has_next_box and not is_ins_block) else ((3 if self.compact else 4) if is_ins_block else (1 if self.compact else 2)))
                    sel.ParagraphFormat.KeepWithNext = True
                elif has_next_bullet or has_next_table or has_next_indented_child:
                    sel.ParagraphFormat.SpaceBefore = (0 if self.compact else 3) if is_after_box else (4.0 if self.compact else 6.0)
                    sel.ParagraphFormat.SpaceAfter = 0 if has_next_p1_trans else (1.5 if self.compact else 2.0)
                    sel.ParagraphFormat.KeepWithNext = True
                else:
                    sel.ParagraphFormat.SpaceBefore = (0 if self.compact else 3) if is_after_box else (3 if self.compact else 6)
                    sel.ParagraphFormat.SpaceAfter = 2 if self.compact else 4
                    sel.ParagraphFormat.KeepWithNext = False
                if self.compact and not getattr(self, "is_inside_num_container", False):
                    try:
                        sel.ParagraphFormat.LineSpacingRule = 0  # wdLineSpaceSingle (1.0)
                    except Exception:
                        pass
                p0_align = {"left": 0, "center": 1, "right": 2, "justify": 3}.get((block.align or "").lower(), 0)
                sel.ParagraphFormat.Alignment = p0_align

                blank_symbol_match = re.match(r'^\s*(?:_{3,}|<(?:blank|BLANK)>|\[(?:blank|BLANK)\])\s*([?\.\!:,;]?)\s*$', block.content, re.IGNORECASE)
                trailing_pic_match = re.search(r'\s*(\[PIC(?::[^\]]+)?\])\s*$', block.content, re.IGNORECASE)
                is_arrow_rewrite = bool(re.search(r'(?:→|->|=>|➔|➜)', block.content))
                should_allow_full_blank = (not has_next_opt) and (is_arrow_rewrite or bool(re.search(r'_{15,}', block.content)) or (is_dialogue_line and not has_next_opt))
                trailing_blank_symbol_match = re.match(r'^(.+?)\s*(?:<(?:blank|BLANK)>|\[(?:blank|BLANK)\]|_{3,})\s*([?\.\!:,;]?)\s*$', block.content, re.DOTALL | re.IGNORECASE) if (not blank_symbol_match and not trailing_pic_match and should_allow_full_blank) else None

                if blank_symbol_match:
                    trailing_sym = blank_symbol_match.group(1).strip()
                    if self.last_rendered_tag == "BOX":
                        sel.ParagraphFormat.SpaceBefore = 14
                    sel.ParagraphFormat.TabStops.ClearAll()
                    sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=4)
                    sel.Font.Name = self.font_name
                    sel.Font.Size = self.font_size
                    sel.Font.Bold = 0
                    sel.Font.Underline = 0
                    sel.Font.Color = 0
                    if trailing_sym:
                        sel.TypeText(f"\t{trailing_sym}")
                    else:
                        sel.TypeText("\t")
                    sel.TypeParagraph()
                    sel.ParagraphFormat.TabStops.ClearAll()
                elif trailing_pic_match:
                    text_part = block.content[:trailing_pic_match.start()].strip()
                    pic_str = trailing_pic_match.group(1).strip()
                    pref, delim, q_num, c_body = extract_question_prefix_and_body(text_part)

                    if has_next_opt:
                        tab_fake = ULNBlock(tag="TAB2", col1=text_part, col2=pic_str)
                        self.render_side_by_side_pic_mcq(sel, doc, word, tab_fake, blocks[idx_block + 1], printable_width_cm)
                        idx_block += 2
                        self.processed_doc_blocks = min(self.total_doc_blocks, self.processed_doc_blocks + 1)
                        continue

                    pic_info = parse_pic_tag(pic_str) or PicInfo(description="Sign / Picture", pos="center", size="small")

                    if q_num is not None and not c_body.strip():
                        sel.ParagraphFormat.LeftIndent = 0
                        sel.ParagraphFormat.FirstLineIndent = 0
                        sel.ParagraphFormat.TabStops.ClearAll()
                        sel.ParagraphFormat.SpaceBefore = 6 if self.last_rendered_tag == "OPT" else 3
                        sel.ParagraphFormat.SpaceAfter = 3
                        sel.ParagraphFormat.KeepWithNext = True

                        pref_str = pref if pref else ""
                        delim_char = delim if delim else "."
                        num_prefix_str = f"{pref_str}{q_num}{delim_char} "
                        sel.Font.Name = self.font_name
                        sel.Font.Size = self.font_size
                        sel.Font.Bold = 1
                        sel.Font.Italic = 0
                        sel.Font.Underline = 0
                        q_color_int = parse_color_to_rgb_int(self.question_color)
                        sel.Font.Color = q_color_int if q_color_int is not None else 0
                        sel.TypeText(num_prefix_str)
                        sel.Font.Bold = 0
                        sel.Font.Color = 0

                        pic_w_cm = 2.2
                        pic_h_cm = 2.2
                        self.current_tab2_pic_width_cm = pic_w_cm
                        self.current_tab2_pic_height_cm = pic_h_cm
                        self.render_pic(sel, doc, pic_info)
                        self.current_tab2_pic_width_cm = None
                        self.current_tab2_pic_height_cm = None
                        sel.TypeParagraph()
                    else:
                        pic_w_cm = 2.0
                        pic_h_cm = 1.4
                        col_pic_pos_cm = printable_width_cm - pic_w_cm

                        sel.ParagraphFormat.LeftIndent = 0
                        sel.ParagraphFormat.FirstLineIndent = 0
                        sel.ParagraphFormat.TabStops.ClearAll()
                        sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(col_pic_pos_cm), Alignment=0)
                        sel.ParagraphFormat.SpaceBefore = 3
                        sel.ParagraphFormat.SpaceAfter = 3
                        sel.ParagraphFormat.KeepWithNext = True

                        if q_num is not None and c_body.strip():
                            num_fmt = self.get_effective_number_format(pref, delim)
                            self.apply_native_numbered_list(word, sel, q_num=q_num, number_format=num_fmt)
                            text_spans = parse_inline_spans(c_body.strip())
                            self.write_inline_spans(sel, text_spans)
                        else:
                            try:
                                sel.Range.ListFormat.RemoveNumbers()
                            except Exception:
                                pass
                            text_spans = parse_inline_spans(text_part)
                            self.write_inline_spans(sel, text_spans)

                        sel.TypeText("\t")
                        self.current_tab2_pic_width_cm = pic_w_cm
                        self.current_tab2_pic_height_cm = pic_h_cm
                        self.render_pic(sel, doc, pic_info)
                        self.current_tab2_pic_width_cm = None
                        self.current_tab2_pic_height_cm = None
                        sel.TypeParagraph()
                        sel.ParagraphFormat.TabStops.ClearAll()
                elif trailing_blank_symbol_match:
                    text_part = trailing_blank_symbol_match.group(1)
                    trailing_sym = trailing_blank_symbol_match.group(2).strip()

                    pref, delim, q_num, c_body = extract_question_prefix_and_body(text_part)
                    if q_num is not None and c_body.strip():
                        if is_dialogue_line:
                            try:
                                sel.Range.ListFormat.RemoveNumbers()
                            except Exception:
                                pass
                            sel.ParagraphFormat.TabStops.ClearAll()
                            sel.ParagraphFormat.LeftIndent = 0
                            sel.ParagraphFormat.FirstLineIndent = 0
                            sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(0.63), Alignment=0)
                            sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=4)

                            sel.Font.Name = self.font_name
                            sel.Font.Size = self.font_size
                            sel.Font.Bold = 1
                            q_col = parse_color_to_rgb_int(self.question_color)
                            sel.Font.Color = q_col if q_col is not None else 0
                            num_fmt = self.get_effective_number_format(pref, delim)
                            num_str = num_fmt.replace("%1", str(q_num)) if "%1" in num_fmt else f"{q_num}."
                            sel.TypeText(num_str)
                            sel.TypeText("\t")
                            sel.Font.Bold = 0
                            sel.Font.Color = 0
                            text_part = c_body.strip()
                        else:
                            num_fmt = self.get_effective_number_format(pref, delim)
                            self.apply_native_numbered_list(word, sel, q_num=q_num, number_format=num_fmt)
                            if self.last_rendered_tag == "BOX":
                                sel.ParagraphFormat.SpaceBefore = 14
                            text_part = c_body.strip()
                            sel.ParagraphFormat.TabStops.ClearAll()
                            sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=4)
                    else:
                        q_num_match = re.match(r'^\s*(?:#?(\d+)[\.\)]|Question\s+#?(\d+)[\.\)]?|Câu\s+#?(\d+)[\.\)]?)\s*(.*)$', text_part, re.IGNORECASE)
                        if q_num_match and q_num_match.group(4).strip():
                            q_num_val = q_num_match.group(1) or q_num_match.group(2) or q_num_match.group(3)
                            if is_dialogue_line:
                                try:
                                    sel.Range.ListFormat.RemoveNumbers()
                                except Exception:
                                    pass
                                sel.ParagraphFormat.TabStops.ClearAll()
                                sel.ParagraphFormat.LeftIndent = 0
                                sel.ParagraphFormat.FirstLineIndent = 0
                                sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(0.63), Alignment=0)
                                sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=4)
                                sel.Font.Name = self.font_name
                                sel.Font.Size = self.font_size
                                sel.Font.Bold = 1
                                q_col = parse_color_to_rgb_int(self.question_color)
                                sel.Font.Color = q_col if q_col is not None else 0
                                sel.TypeText(f"{q_num_val}.")
                                sel.TypeText("\t")
                                sel.Font.Bold = 0
                                sel.Font.Color = 0
                                text_part = q_num_match.group(4).strip()
                            else:
                                self.apply_native_numbered_list(word, sel, q_num=q_num_val)
                                if self.last_rendered_tag == "BOX":
                                    sel.ParagraphFormat.SpaceBefore = 14
                                text_part = q_num_match.group(4).strip()
                                sel.ParagraphFormat.TabStops.ClearAll()
                                sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=4)
                        else:
                            try:
                                sel.Range.ListFormat.RemoveNumbers()
                            except Exception:
                                pass
                            if self.last_rendered_tag == "BOX":
                                sel.ParagraphFormat.SpaceBefore = 14
                            sel.ParagraphFormat.TabStops.ClearAll()
                            sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=4)

                    text_spans = parse_inline_spans(text_part)
                    self.write_inline_spans(sel, text_spans)
                    sel.Font.Color = 0
                    sel.Font.Underline = 0
                    sel.Font.Bold = 0
                    if trailing_sym:
                        sel.TypeText(f"\t{trailing_sym}")
                    else:
                        sel.TypeText("\t")
                    sel.TypeParagraph()
                    sel.ParagraphFormat.TabStops.ClearAll()
                else:
                    pref, delim, q_num, body_text = extract_question_prefix_and_body(block.content)
                    if q_num is not None:
                        if is_dialogue_line:
                            try:
                                sel.Range.ListFormat.RemoveNumbers()
                            except Exception:
                                pass
                            sel.ParagraphFormat.TabStops.ClearAll()
                            sel.ParagraphFormat.LeftIndent = 0
                            sel.ParagraphFormat.FirstLineIndent = 0
                            sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(0.63), Alignment=0)
                            sel.Font.Name = self.font_name
                            sel.Font.Size = self.font_size
                            sel.Font.Bold = 1
                            q_col = parse_color_to_rgb_int(self.question_color)
                            sel.Font.Color = q_col if q_col is not None else 0
                            num_fmt = self.get_effective_number_format(pref, delim)
                            num_str = num_fmt.replace("%1", str(q_num)) if "%1" in num_fmt else f"{q_num}."
                            sel.TypeText(num_str)
                            sel.TypeText("\t")
                            sel.Font.Bold = 0
                            sel.Font.Color = 0
                        else:
                            num_fmt = self.get_effective_number_format(pref, delim)
                            self.apply_native_numbered_list(word, sel, q_num=q_num, number_format=num_fmt)
                    else:
                        try:
                            sel.Range.ListFormat.RemoveNumbers()
                        except Exception:
                            pass

                    items = split_line_into_option_items(body_text)
                    if len(items) > 1:
                        num_cols = self.calculate_optimal_option_cols(items, 0.0, printable_width_cm)
                        max_item_len = max(len(i) for i in items)
                        self.setup_tab_stops(sel, num_cols, left_indent_cm=0.0, printable_width_cm=printable_width_cm, max_item_len=max_item_len)

                        opt_color_int = parse_color_to_rgb_int(self.opt_color)
                        for idx_item, item in enumerate(items):
                            m_let = re.match(r'^\s*(?:(?:\*\*|\*|\[|\(?)*([a-zA-Z0-9][\.\)])(?:\*\*|\*|\]|\}|\{u\}|\))*)\s+(.*)$', item.strip())
                            if m_let:
                                let_part = m_let.group(1).rstrip('.)')
                                body_part = m_let.group(2).strip()
                                sel.Font.Name = self.font_name
                                sel.Font.Size = self.font_size
                                sel.Font.Bold = 1
                                sel.Font.Italic = 0
                                sel.Font.Underline = 0
                                sel.Font.Color = opt_color_int if opt_color_int is not None else 0
                                sel.TypeText(f"{let_part}. ")
                                sel.Font.Bold = 0
                                sel.Font.Color = 0
                                spans = parse_inline_spans(body_part)
                                self.write_inline_spans(sel, spans)
                            else:
                                spans = parse_inline_spans(item.strip())
                                self.write_inline_spans(sel, spans)
                            if (idx_item + 1) % num_cols == 0 or idx_item == len(items) - 1:
                                sel.TypeParagraph()
                            else:
                                sel.TypeText("\t")
                        sel.ParagraphFormat.TabStops.ClearAll()
                    else:
                        if self.last_rendered_tag == "BOX":
                            sel.ParagraphFormat.SpaceBefore = 0
                        body_spans = parse_inline_spans(body_text)
                        self.write_inline_spans(sel, body_spans)
                        sel.TypeParagraph()
                        sel.ParagraphFormat.PageBreakBefore = False
                        sel.ParagraphFormat.KeepWithNext = False
                        sel.ParagraphFormat.Alignment = 0

            elif tag in ["P1", "P2"]:
                sel.ParagraphFormat.PageBreakBefore = consume_pb
                self._pending_page_break = False
                pref, delim, q_num, content_to_render = extract_question_prefix_and_body(block.content)
                is_dlg_speaker = bool(re.match(r'^\s*(?:(?:\*\*|\*|\[)?(?:Speaker\s+[A-Za-z0-9]+|[A-Za-z0-9_]+)\s*:(?:\*\*|\*|\])?)\s*', content_to_render, re.IGNORECASE))
                is_dash_bullet = (q_num is None) and (
                    tag == "P1" and bool(re.match(r'^(?:-|❖|➢|✓|✔)\s+', content_to_render.lstrip()))
                )
                is_sub_bullet = (q_num is None) and (
                    (tag == "P2" and bool(re.match(r'^(?:-|\+\)?|›|→|❖|➢|✓|✔)\s+', content_to_render.lstrip())))
                    or (tag == "P1" and bool(re.match(r'^(?:\+\)?|›|→)\s+', content_to_render.lstrip())))
                )
                has_next_sub_bullet = (
                    is_dash_bullet
                    and idx_block + 1 < len(blocks)
                    and blocks[idx_block + 1].tag == "P2"
                    and bool(re.match(r'^\s*(?:-|\+\)?|›|→|❖|➢|✓|✔)\s+', blocks[idx_block + 1].content or ""))
                )
                has_next_p2_cont = (
                    tag == "P1"
                    and idx_block + 1 < len(blocks)
                    and blocks[idx_block + 1].tag == "P2"
                    and not bool(re.match(r'^\s*(?:-|\+\)?|›|→|❖|➢|✓|✔)\s+', blocks[idx_block + 1].content or ""))
                )
                is_p1_trans_cont = (
                    tag == "P1"
                    and not is_dash_bullet
                    and not is_sub_bullet
                    and bool(re.match(r'^\s*\*?\(', content_to_render))
                    and idx_block > 0
                    and blocks[idx_block - 1].tag in ("P0", "P")
                )
                is_p2_cont = (
                    tag == "P2"
                    and not is_dash_bullet
                    and not is_sub_bullet
                    and idx_block > 0
                    and blocks[idx_block - 1].tag == "P1"
                )

                if q_num is not None:
                    left_indent_cm = 0.0
                else:
                    left_indent_cm = 0.5 if tag == "P1" else 1.0

                if q_num is not None:
                    num_fmt = self.get_effective_number_format(pref, delim)
                    self.apply_native_numbered_list(word, sel, q_num=q_num, number_format=num_fmt)
                else:
                    try:
                        sel.Range.ListFormat.RemoveNumbers()
                    except Exception:
                        pass

                has_next_dlg = (idx_block + 1 < len(blocks) and blocks[idx_block + 1].tag in ["P1", "P0"] and bool(re.match(r'^\s*(?:(?:\*\*|\*|\[)?(?:Speaker\s+[A-Za-z0-9]+|[A-Za-z0-9_]+)\s*:(?:\*\*|\*|\])?)\s*', blocks[idx_block + 1].content, re.IGNORECASE)))
                has_next_opt = self.is_in_multiple_choice_question(blocks, idx_block)

                if getattr(self, "is_inside_num_container", False) and tag != "PIC_GRID":
                    has_next_subline = (idx_block + 1 < len(blocks) and blocks[idx_block + 1].tag in ("P1", "P2"))
                    is_rewrite_blank_line = (
                        bool(re.search(r'(?:→|->|=>|➔|➜)', content_to_render))
                        or bool(re.match(r'^\s*(?:_{3,}|<(?:blank|BLANK)>|\[(?:blank|BLANK)\])', content_to_render, re.IGNORECASE))
                    )
                    if is_rewrite_blank_line:
                        sel.ParagraphFormat.SpaceBefore = 2.0 if self.compact else 3.0
                        sel.ParagraphFormat.SpaceAfter = 4.0 if self.compact else 6.0
                    else:
                        sel.ParagraphFormat.SpaceBefore = 0
                        sel.ParagraphFormat.SpaceAfter = 0 if (has_next_opt or has_next_subline) else (1.5 if self.compact else 2.5)
                    sel.ParagraphFormat.LineSpacingRule = 0
                    sel.ParagraphFormat.KeepWithNext = bool(has_next_opt or has_next_subline)
                elif is_dlg_speaker:
                    sel.ParagraphFormat.SpaceBefore = 1
                    sel.ParagraphFormat.SpaceAfter = 2 if has_next_dlg else 6
                    sel.ParagraphFormat.KeepWithNext = has_next_dlg
                elif is_dash_bullet or is_sub_bullet:
                    is_after_box_p1 = (
                        self.last_rendered_tag in ("BOX", "FORMULA", "WORDBANK")
                        or str(self.last_rendered_tag or "").startswith("BOX:")
                    )
                    if is_after_box_p1:
                        sel.ParagraphFormat.SpaceBefore = 0 if self.compact else 3
                    elif is_dash_bullet:
                        sel.ParagraphFormat.SpaceBefore = 1.0 if self.compact else 1.5
                    else:
                        sel.ParagraphFormat.SpaceBefore = 0.5
                    sel.ParagraphFormat.SpaceAfter = 0 if has_next_p2_cont else (1.0 if self.compact else 1.5)
                    sel.ParagraphFormat.KeepWithNext = bool(has_next_sub_bullet or has_next_p2_cont)
                    if self.compact:
                        try:
                            sel.ParagraphFormat.LineSpacingRule = 0  # wdLineSpaceSingle (1.0)
                        except Exception:
                            pass
                elif is_p2_cont or is_p1_trans_cont:
                    sel.ParagraphFormat.SpaceBefore = 0
                    sel.ParagraphFormat.SpaceAfter = 1.5 if self.compact else 2.5
                    sel.ParagraphFormat.KeepWithNext = False
                    if self.compact:
                        try:
                            sel.ParagraphFormat.LineSpacingRule = 0
                        except Exception:
                            pass
                else:
                    space_before_p1 = (3 if self.compact else 8) if (self.last_rendered_tag == "BOX") else ((1.5 if self.compact else 3) if tag == "P1" else (1.0 if self.compact else 2))
                    sel.ParagraphFormat.SpaceBefore = space_before_p1
                    sel.ParagraphFormat.SpaceAfter = 0 if has_next_p2_cont else (1.5 if self.compact else 2.5)
                    sel.ParagraphFormat.KeepWithNext = bool(has_next_p2_cont)

                p1_align = {"left": 0, "center": 1, "right": 2, "justify": 3}.get((block.align or "").lower(), 0)
                if p1_align in (1, 2):
                    left_indent_cm = 0.0
                sel.ParagraphFormat.Alignment = p1_align

                items = split_line_into_option_items(content_to_render)
                blank_symbol_match = re.match(r'^\s*(?:_{3,}|<(?:blank|BLANK)>|\[(?:blank|BLANK)\])\s*([?\.\!:,;]?)\s*$', content_to_render, re.IGNORECASE)
                trailing_pic_match = re.search(r'\s*(\[PIC(?::[^\]]+)?\])\s*$', content_to_render, re.IGNORECASE)
                is_arrow_rewrite = bool(re.search(r'(?:→|->|=>|➔|➜)', content_to_render)) or bool(re.search(r'(?:→|->|=>|➔|➜)', block.content))
                is_arrow_only = bool(re.match(r'^\s*(?:→|->|=>|➔|➜)\s*$', content_to_render))
                should_allow_full_blank = (not has_next_opt) and (is_arrow_rewrite or is_arrow_only or (tag == "P1") or bool(re.search(r'_{15,}', content_to_render)) or is_dlg_speaker)
                trailing_blank_symbol_match = re.match(r'^(.+?)\s*(?:<(?:blank|BLANK)>|\[(?:blank|BLANK)\]|_{3,})\s*([?\.\!:,;]?)\s*$', content_to_render, re.DOTALL | re.IGNORECASE) if (not blank_symbol_match and not trailing_pic_match and should_allow_full_blank) else None

                if blank_symbol_match:
                    trailing_sym = blank_symbol_match.group(1).strip()
                    sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.TabStops.ClearAll()
                    sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=4)
                    sel.Font.Name = self.font_name
                    sel.Font.Size = self.font_size
                    sel.Font.Bold = 0
                    sel.Font.Underline = 0
                    sel.Font.Color = 0
                    if trailing_sym:
                        sel.TypeText(f"\t{trailing_sym}")
                    else:
                        sel.TypeText("\t")
                    sel.TypeParagraph()
                    sel.ParagraphFormat.TabStops.ClearAll()
                elif trailing_pic_match:
                    text_part = content_to_render[:trailing_pic_match.start()].strip()
                    pic_str = trailing_pic_match.group(1).strip()

                    if has_next_opt:
                        tab_fake = ULNBlock(tag="TAB2", col1=text_part, col2=pic_str)
                        self.render_side_by_side_pic_mcq(sel, doc, word, tab_fake, blocks[idx_block + 1], printable_width_cm)
                        idx_block += 2
                        self.processed_doc_blocks = min(self.total_doc_blocks, self.processed_doc_blocks + 1)
                        continue

                    pic_info = parse_pic_tag(pic_str) or PicInfo(description="Activity Picture", pos="right", size="small")
                    pic_w_cm = 2.0
                    pic_h_cm = 1.4
                    col_pic_pos_cm = printable_width_cm - pic_w_cm

                    sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.TabStops.ClearAll()
                    sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(col_pic_pos_cm), Alignment=0)

                    text_spans = parse_inline_spans(text_part)
                    self.write_inline_spans(sel, text_spans)

                    sel.TypeText("\t")
                    self.current_tab2_pic_width_cm = pic_w_cm
                    self.current_tab2_pic_height_cm = pic_h_cm
                    self.render_pic(sel, doc, pic_info)
                    self.current_tab2_pic_width_cm = None
                    self.current_tab2_pic_height_cm = None
                    sel.TypeParagraph()
                    sel.ParagraphFormat.TabStops.ClearAll()
                elif trailing_blank_symbol_match or is_arrow_only:
                    text_part = trailing_blank_symbol_match.group(1) if trailing_blank_symbol_match else content_to_render.strip()
                    trailing_sym = trailing_blank_symbol_match.group(2).strip() if trailing_blank_symbol_match else ""

                    sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.TabStops.ClearAll()
                    sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=4)

                    pref, delim, q_num, c_body = extract_question_prefix_and_body(text_part)
                    if q_num is not None and c_body.strip():
                        pref_str = pref if pref else ""
                        delim_char = delim if delim else "."
                        num_prefix_str = f"{pref_str}{q_num}{delim_char} "
                        sel.Font.Name = self.font_name
                        sel.Font.Size = self.font_size
                        sel.Font.Bold = 1
                        sel.Font.Italic = 0
                        sel.Font.Underline = 0
                        q_color_int = parse_color_to_rgb_int(self.question_color)
                        sel.Font.Color = q_color_int if q_color_int is not None else 0
                        sel.TypeText(num_prefix_str)
                        sel.Font.Bold = 0
                        sel.Font.Color = 0
                        text_part = c_body.strip()

                    text_spans = parse_inline_spans(text_part)
                    self.write_inline_spans(sel, text_spans)

                    sel.Font.Color = 0
                    sel.Font.Underline = 0
                    sel.Font.Bold = 0
                    if trailing_sym:
                        sel.TypeText(f"\t{trailing_sym}")
                    else:
                        sel.TypeText("\t")
                    sel.TypeParagraph()
                    sel.ParagraphFormat.TabStops.ClearAll()
                else:
                    pic_matches = list(re.finditer(r'(?:\d+\.\s*)?\[PIC:[^\]]+\]\s*_{2,}', content_to_render))
                    if len(pic_matches) >= 2:
                        num_cols = min(4, len(pic_matches))
                        self.setup_tab_stops(sel, num_cols, left_indent_cm=left_indent_cm, printable_width_cm=printable_width_cm)
                        for idx_item, item in enumerate(items):
                            spans = parse_inline_spans(item.strip())
                            self.write_inline_spans(sel, spans)
                            if (idx_item + 1) % num_cols == 0 or idx_item == len(items) - 1:
                                sel.TypeParagraph()
                            else:
                                sel.TypeText("\t")
                        sel.ParagraphFormat.TabStops.ClearAll()
                    else:
                        if len(items) > 1:
                            num_cols = self.calculate_optimal_option_cols(items, left_indent_cm, printable_width_cm)
                            self.setup_tab_stops(sel, num_cols, left_indent_cm=left_indent_cm, printable_width_cm=printable_width_cm)

                            opt_color_int = parse_color_to_rgb_int(self.opt_color)
                            for idx_item, item in enumerate(items):
                                m_let = re.match(r'^\s*(?:(?:\*\*|\*|\[|\(?)*([a-zA-Z0-9][\.\)])(?:\*\*|\*|\]|\}|\{u\}|\))*)\s+(.*)$', item.strip())
                                if m_let:
                                    let_part = m_let.group(1).rstrip('.)')
                                    body_part = m_let.group(2).strip()
                                    sel.Font.Name = self.font_name
                                    sel.Font.Size = self.font_size
                                    sel.Font.Bold = 1
                                    sel.Font.Italic = 0
                                    sel.Font.Underline = 0
                                    sel.Font.Color = opt_color_int if opt_color_int is not None else 0
                                    sel.TypeText(f"{let_part}. ")
                                    sel.Font.Bold = 0
                                    sel.Font.Color = 0
                                    spans = parse_inline_spans(body_part)
                                    self.write_inline_spans(sel, spans)
                                else:
                                    spans = parse_inline_spans(item.strip())
                                    self.write_inline_spans(sel, spans)
                                if (idx_item + 1) % num_cols == 0 or idx_item == len(items) - 1:
                                    sel.TypeParagraph()
                                else:
                                    sel.TypeText("\t")
                            sel.ParagraphFormat.TabStops.ClearAll()
                        else:
                            if is_sub_bullet and p1_align not in (1, 2):
                                sel.ParagraphFormat.LeftIndent = cm_to_pt(1.5)
                                sel.ParagraphFormat.FirstLineIndent = cm_to_pt(-0.5)
                                content_to_render = re.sub(r'^(\s*(?:-|\+\)?|›|→|❖|➢|✓|✔))\s+', r'\1\t', content_to_render, count=1)
                            elif is_dash_bullet and p1_align not in (1, 2):
                                sel.ParagraphFormat.LeftIndent = cm_to_pt(1.0)
                                sel.ParagraphFormat.FirstLineIndent = cm_to_pt(-0.5)
                                content_to_render = re.sub(r'^(\s*(?:-|❖|➢|✓|✔))\s+', r'\1\t', content_to_render, count=1)
                            else:
                                sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
                                sel.ParagraphFormat.FirstLineIndent = 0
                            c_spans = parse_inline_spans(content_to_render)
                            self.write_inline_spans(sel, c_spans)
                            sel.TypeParagraph()
                            sel.ParagraphFormat.FirstLineIndent = 0
                            sel.ParagraphFormat.PageBreakBefore = False
                            sel.ParagraphFormat.KeepWithNext = False
                            sel.ParagraphFormat.Alignment = 0

            elif tag == "TABLE":
                if block.table_data:
                    self.render_table(sel, doc, block.table_data, printable_width_cm, idx_block=idx_block, blocks=blocks)

            elif tag.startswith("TAB") and tag != "TABLE":
                num_cols = len(block.cols) if block.cols else (3 if tag == "TAB3" else (4 if tag == "TAB4" else 2))
                if num_cols >= 3:
                    self.current_block_tag = tag
                    self.render_tab_multi(sel, doc, block, idx_block, blocks, printable_width_cm)
                else:
                    self.current_block_tag = "TAB2"
                    tab2_group = []
                    k = idx_block
                    while k < len(blocks) and blocks[k].tag.startswith("TAB") and blocks[k].tag != "TABLE" and (not blocks[k].cols or len(blocks[k].cols) == 2):
                        tab2_group.append(blocks[k])
                        k += 1

                    if len(tab2_group) == 1:
                        single_tab = tab2_group[0]
                        c1_txt = single_tab.col1 or ""
                        c2_txt = single_tab.col2 or ""
                        has_pic_in_tab = ("[PIC" in c1_txt.upper() or "[PIC" in c2_txt.upper() or parse_pic_tag(c1_txt) is not None or parse_pic_tag(c2_txt) is not None)
                        if has_pic_in_tab and k < len(blocks) and blocks[k].tag == "OPT":
                            self.render_side_by_side_pic_mcq(sel, doc, word, single_tab, blocks[k], printable_width_cm)
                            advanced = (k + 1) - idx_block
                            idx_block = k + 1
                            if advanced > 1:
                                self.processed_doc_blocks = min(self.total_doc_blocks, self.processed_doc_blocks + advanced - 1)
                            continue

                    self.render_tab2_group(sel, doc, word, tab2_group, printable_width_cm)
                    group_len = len(tab2_group)
                    idx_block += group_len
                    if group_len > 1:
                        self.processed_doc_blocks = min(self.total_doc_blocks, self.processed_doc_blocks + group_len - 1)
                    continue

            elif tag == "PIC_GRID":
                self.render_pic_grid(sel, doc, block.children, printable_width_cm)

            elif tag == "BOX" or tag.startswith("BOX:") or tag in ("WORDBANK", "FORMULA") or tag.startswith("FORMULA:"):
                self.render_box_shape(sel, doc, word, block, printable_width_cm, idx_block=idx_block, blocks=blocks)

            elif tag == "NUM":
                self.render_num_container(sel, doc, word, block, printable_width_cm)

            elif tag == "OPT":
                is_inside_num = getattr(self, "is_inside_num_container", False)
                if not is_inside_num and (idx_block == 0 or blocks[idx_block - 1].tag != "OPT"):
                    consecutive_opts = []
                    k = idx_block
                    while k < len(blocks) and blocks[k].tag == "OPT":
                        consecutive_opts.append(blocks[k])
                        k += 1
                    if consecutive_opts:
                        g_cols, g_len = self.compute_group_option_params(consecutive_opts, printable_width_cm)
                        self.current_group_opt_cols = g_cols
                        self.current_group_max_item_len = g_len
                        if hasattr(self, "compute_group_opt_start_cm"):
                            self.current_group_opt_start_cm = self.compute_group_opt_start_cm(consecutive_opts)

                self.render_opt(sel, doc, word, block, printable_width_cm)

                if not is_inside_num and (idx_block + 1 >= len(blocks) or blocks[idx_block + 1].tag != "OPT") and not getattr(self, "is_first_question_in_num_block", False):
                    self.current_group_opt_cols = None
                    self.current_group_max_item_len = None
                    self.current_group_opt_start_cm = None

            elif tag == "QUOTE":
                raw_c = block.content.strip()
                sub = getattr(block, "sub_tag", None)
                q_align_str = (getattr(block, "align", None) or "").lower()

                if sub == "P0" or q_align_str in ("center", "right"):
                    is_p0_title = True
                elif sub in ("P1", "P2"):
                    is_p0_title = False
                else:
                    is_p0_title = (len(raw_c) <= 70 and (raw_c.startswith('*') or raw_c.startswith('**') or raw_c.startswith('_')))

                space_before_quote = 14 if (self.last_rendered_tag == "BOX") else (6 if is_p0_title else 0)
                default_q_align = 0 if is_p0_title else 3
                resolved_q_align = {"left": 0, "center": 1, "right": 2, "justify": 3}.get(q_align_str, default_q_align)

                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.RightIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0 if (is_p0_title or resolved_q_align in (1, 2)) else cm_to_pt(1.0)
                sel.ParagraphFormat.SpaceBefore = 0 if consume_pb else space_before_quote
                sel.ParagraphFormat.SpaceAfter = 3 if is_p0_title else 4
                sel.ParagraphFormat.PageBreakBefore = consume_pb
                self._pending_page_break = False
                sel.ParagraphFormat.KeepWithNext = is_p0_title and (resolved_q_align != 2)
                sel.ParagraphFormat.Alignment = resolved_q_align

                self.write_inline_spans(sel, block.spans, default_italic=False)
                sel.TypeParagraph()
                sel.ParagraphFormat.RightIndent = 0
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.PageBreakBefore = False
                sel.ParagraphFormat.KeepWithNext = False
                sel.ParagraphFormat.Alignment = 0

            elif tag == "PIC":
                if block.pic:
                    try:
                        sel.Range.ListFormat.RemoveNumbers()
                    except Exception:
                        pass
                    space_before_pic = 14 if (self.last_rendered_tag == "BOX") else (4 if self.compact else 6)
                    sel.ParagraphFormat.LeftIndent = 0
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.SpaceBefore = space_before_pic
                    sel.ParagraphFormat.SpaceAfter = 4 if self.compact else 6
                    sel.ParagraphFormat.KeepWithNext = (idx_block + 1 < len(blocks) and blocks[idx_block + 1].tag == "OPT")
                    if block.pic.pos == "center":
                        sel.ParagraphFormat.Alignment = 1
                    else:
                        sel.ParagraphFormat.Alignment = 0

                    self.render_pic(sel, doc, block.pic)
                    sel.TypeParagraph()
                    sel.ParagraphFormat.Alignment = 0
                    sel.ParagraphFormat.KeepWithNext = False

            if word_is_visible:
                try:
                    flush_sel(sel)
                    word.ActiveWindow.ScrollIntoView(sel.raw.Range, True)
                except Exception:
                    pass

            self.last_rendered_tag = tag
            idx_block += 1

        if is_root:
            was_xml_batch = bool(getattr(sel, "is_xml_batch", False))
            flush_sel(sel)
            self.apply_page_numbers(doc)
            if not was_xml_batch:
                self.unify_document_fonts(doc)
            if getattr(self, "_toc_markers", None):
                self.populate_native_tocs(doc, word, printable_width_cm)
                self._toc_markers = []
            self._fast_sel = None
            self._styles_cache = {}

    def populate_native_tocs(self, doc, word, printable_width_cm: float):
        """Replaces [TOC] marker paragraphs with native Word Table of Contents fields and updates page numbers."""
        toc_font_sz = min(13.0, max(11.0, self.font_size + 1.0))
        # Ensure built-in TOC styles use clean monochrome typography and right-aligned dot leaders
        for lvl in range(1, 4):
            try:
                st = doc.Styles(f"TOC {lvl}")
                st.Font.Name = self.font_name
                st.Font.Size = toc_font_sz
                st.Font.Color = 0
                st.Font.Bold = (lvl == 1)
                st.Font.Italic = False
                pf = st.ParagraphFormat
                pf.LeftIndent = cm_to_pt((lvl - 1) * 0.5)
                pf.RightIndent = 0
                pf.SpaceBefore = 4.0 if self.compact else 6.0
                pf.SpaceAfter = 4.0 if self.compact else 6.0
                pf.LineSpacingRule = 0
                pf.Alignment = 0
                pf.TabStops.ClearAll()
                pf.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=1)
            except Exception:
                pass

        # Ensure Heading styles carry native outline levels for Word TOC indexing (O(1) style calls)
        for lvl in range(1, 7):
            try:
                hst = doc.Styles(f"Heading {lvl}")
                hst.ParagraphFormat.OutlineLevel = lvl
                hst.Font.Name = self.font_name
                hst.Font.Color = 0
            except Exception:
                pass

        inserted_tocs = []
        for marker, spec in list(self._toc_markers):
            try:
                parts = spec.split("-")
                u_lvl = int(parts[0])
                l_lvl = int(parts[1]) if len(parts) > 1 else u_lvl
            except Exception:
                u_lvl, l_lvl = 1, 2
            rng = doc.Content.Duplicate
            find = rng.Find
            find.ClearFormatting()
            find.Text = marker
            find.Forward = True
            find.Wrap = 0
            if find.Execute():
                toc_rng = rng.Duplicate
                toc_rng.Text = ""
                toc = doc.TablesOfContents.Add(
                    Range=toc_rng,
                    UseHeadingStyles=True,
                    UpperHeadingLevel=u_lvl,
                    LowerHeadingLevel=l_lvl,
                    UseFields=False,
                    TableID="",
                    RightAlignPageNumbers=True,
                    IncludePageNumbers=True,
                    AddedStyles="",
                    UseHyperlinks=True,
                    HidePageNumbersInWeb=True,
                    UseOutlineLevels=True,
                )
                toc.TabLeader = 1  # wdTabLeaderDots
                inserted_tocs.append(toc)

        if inserted_tocs:
            try:
                word.Options.Pagination = True
            except Exception:
                pass
            try:
                doc.Repaginate()
            except Exception:
                pass
            for toc in inserted_tocs:
                try:
                    toc.Update()
                except Exception:
                    pass
            try:
                doc.Repaginate()
            except Exception:
                pass
            for toc in inserted_tocs:
                try:
                    toc.Update()
                    tr = toc.Range
                    tr.Font.Name = self.font_name
                    tr.Font.Size = toc_font_sz
                    tr.Font.Color = 0
                    tr.Font.Underline = 0
                    tr.Font.Bold = True
                    for tp in tr.Paragraphs:
                        tpf = tp.Format
                        tpf.TabStops.ClearAll()
                        tpf.TabStops.Add(Position=cm_to_pt(printable_width_cm), Alignment=2, Leader=1)
                        tpf.SpaceBefore = 4.0 if self.compact else 6.0
                        tpf.SpaceAfter = 4.0 if self.compact else 6.0
                        tpf.LineSpacingRule = 0
                        tpf.Alignment = 0
                except Exception as e:
                    print(f"[ULNRenderer] Warning styling native TOC: {e}")
