import re
from typing import List, Tuple, Optional
from core.models import ULNBlock
from core.parser import parse_inline_spans
from renderers.utils import split_line_into_option_items, extract_question_prefix_and_body
from renderers.common.units_and_colors import cm_to_pt, pt_to_cm, parse_color_to_rgb_int
from renderers.common.typography import get_gdi_text_measurer


class McqOptionsRendererMixin:
    """Renders Multiple Choice Question options ([OPT]) and computes optimal column layouts."""

    def compute_group_opt_start_cm(self, opt_blocks: List[ULNBlock]) -> Optional[float]:
        """Computes uniform left tab start position (in cm) for options-only [OPT] blocks in an exercise."""
        measurer = get_gdi_text_measurer()
        font_name = getattr(self, "font_name", "Times New Roman")
        font_size = getattr(self, "font_size", 12.0)
        max_pref_w_pt = 0.0

        for b in opt_blocks:
            raw_text = b.content.strip()
            if '|' in raw_text:
                first_item = next((x.strip() for x in raw_text.split('|') if x.strip()), "")
            elif '\n' in raw_text:
                first_item = next((x.strip() for x in raw_text.split('\n') if x.strip()), "")
            else:
                items = split_line_into_option_items(raw_text)
                first_item = items[0] if items else ""
            if not first_item:
                continue

            pref, delim, q_num, _ = extract_question_prefix_and_body(first_item)
            if q_num is None:
                q_match = re.match(r'^\s*(?:#?(\d+)[\.\)]|Question\s+#?(\d+)[\.\)]?|Câu\s+#?(\d+)[\.\)]?)\s*(.*)$', first_item, re.IGNORECASE)
                if q_match:
                    q_num = q_match.group(1) or q_match.group(2) or q_match.group(3)
                    pref = "Question " if "question" in first_item.lower() else ("Câu " if "câu" in first_item.lower() else "")
                    delim = "."
                else:
                    continue

            num_fmt = self.get_effective_number_format(pref, delim)
            num_str = (num_fmt.replace("%1", str(q_num)) if "%1" in num_fmt else f"{q_num}.").strip()
            w_pt = measurer.measure_text_pt(num_str, font_name=font_name, font_size_pt=font_size, is_bold=True)
            if w_pt > max_pref_w_pt:
                max_pref_w_pt = w_pt

        if max_pref_w_pt <= 0:
            return None
        return pt_to_cm(max_pref_w_pt) * 1.06 + 0.25

    def compute_group_option_params(self, opt_blocks: List[ULNBlock], printable_width_cm: float) -> Tuple[Optional[int], Optional[float]]:
        """Pre-scans all OPT blocks in an exercise group to compute uniform column count and tab stops."""
        all_items = []
        for b in opt_blocks:
            raw_text = b.content.strip()
            if '|' in raw_text:
                items = [x.strip() for x in raw_text.split('|') if x.strip()]
            elif '\n' in raw_text:
                items = [x.strip() for x in raw_text.split('\n') if x.strip()]
            else:
                items = split_line_into_option_items(raw_text)

            for idx_i, item in enumerate(items):
                pref, delim, q_num, clean_item = extract_question_prefix_and_body(item) if idx_i == 0 else (None, None, None, item)
                m_let = re.match(r'^\s*(?:(?:\*\*|\*|\[|\(?)*([a-zA-Z][\.\)])(?:\*\*|\*|\]|\}|\{u\}|\))*)\s*(.*)$', clean_item)
                body_t = m_let.group(2) if m_let else clean_item
                clean_body = re.sub(r'\[(.*?)\]\{(?:u|b|i|[a-zA-Z0-9#]+)\}', r'\1', body_t)
                clean_body = re.sub(r'\[.*?\]|\{.*?\}|\*|_', '', clean_body).strip()
                item_str = f"{m_let.group(1)} {clean_body}" if m_let else f"A. {clean_body}"
                all_items.append(item_str)

        if all_items:
            opt_start = self.compute_group_opt_start_cm(opt_blocks)
            left_indent_cm = opt_start if opt_start is not None else 0.5
            cols = self.calculate_optimal_option_cols(all_items, left_indent_cm, printable_width_cm)
            clean_items = [self.strip_markup_for_measurement(i) for i in all_items]
            measurer = get_gdi_text_measurer()
            font_name = getattr(self, "font_name", "Times New Roman")
            font_size = getattr(self, "font_size", 12.0)
            max_w_pt = max(measurer.measure_text_pt(ci, font_name=font_name, font_size_pt=font_size, is_bold=False) for ci in clean_items) if clean_items else 0.0
            return cols, max_w_pt
        return None, None

    def calculate_optimal_option_cols(self, items: List[str], left_indent_cm: float, printable_width_cm: float) -> int:
        """
        Calculates optimal column count (1, 2, 3, or 4 columns) for multiple-choice options
        based on exact physical GDI typographical width with Word metrics (1.15x) so text wrapping NEVER occurs.
        """
        N = len(items)
        if N <= 1:
            return 1

        remaining_width_cm = max(5.0, printable_width_cm - left_indent_cm)
        remaining_width_pt = cm_to_pt(remaining_width_cm)

        # Measure exact physical width in points of each option item with Word typographical scaling (1.15x)
        clean_items = [self.strip_markup_for_measurement(item) for item in items]
        measurer = get_gdi_text_measurer()
        font_name = getattr(self, "font_name", "Times New Roman")
        font_size = getattr(self, "font_size", 12.0)
        item_widths_pt = [measurer.measure_text_pt(ci, font_name=font_name, font_size_pt=font_size, is_bold=False) * 1.15 for ci in clean_items]
        max_item_w_pt = max(item_widths_pt) if item_widths_pt else 0.0

        # Minimum safety distance between columns (strictly >= 5.0 mm = 0.50 cm)
        col_gap_pt = cm_to_pt(0.50)

        # Candidate column counts to evaluate based on total items
        if N >= 4:
            candidate_cols = [4, 2]
        elif N == 3:
            candidate_cols = [3]
        elif N == 2:
            candidate_cols = [2]
        else:
            candidate_cols = []

        for c in candidate_cols:
            col_slot_w_pt = (remaining_width_pt - ((c - 1) * col_gap_pt)) / c
            # If the longest item fits comfortably inside the column slot
            if max_item_w_pt <= col_slot_w_pt:
                return c

        return 1

    def render_opt(self, sel, doc, word, block: ULNBlock, printable_width_cm: float):
        """
        Renders dedicated multiple-choice option container [OPT] ... [/OPT].
        Automatically formats option letters (A., B., C., D.) as bold, and calculates optimal column count
        (1, 2, 3, or 4 columns) based on exact GDI physical text width so text wrapping NEVER occurs.
        """
        raw_text = block.content.strip()
        if not raw_text:
            return

        if '|' in raw_text:
            items = [x.strip() for x in raw_text.split('|') if x.strip()]
        elif '\n' in raw_text:
            items = [x.strip() for x in raw_text.split('\n') if x.strip()]
        else:
            items = split_line_into_option_items(raw_text)

        if not items:
            return

        font_name = getattr(self, "font_name", "Times New Roman")
        font_size = getattr(self, "font_size", 12.0)

        # Check if first item has a question number (Pronunciation/Stress question with options-only)
        q_num_extracted = None
        has_standalone_q_num = False
        extracted_pref, extracted_delim, extracted_num, clean_item_0 = extract_question_prefix_and_body(items[0])
        if extracted_num is not None:
            has_standalone_q_num = True
            q_num_extracted = extracted_num
            items[0] = clean_item_0
        else:
            q_match = re.match(r'^\s*(?:#?(\d+)[\.\)]|Question\s+#?(\d+)[\.\)]?|Câu\s+#?(\d+)[\.\)]?)\s*(.*)$', items[0], re.IGNORECASE)
            if q_match:
                has_standalone_q_num = True
                q_num_extracted = q_match.group(1) or q_match.group(2) or q_match.group(3)
                items[0] = q_match.group(4).strip() if q_match.group(4) else items[0]

        normalized_items = []
        for idx_item, item in enumerate(items):
            m_let = re.match(r'^\s*(?:(?:\*\*|\*|\[|\(?)*([a-zA-Z][\.\)])(?:\*\*|\*|\]|\}|\{u\}|\))*)\s*(.*)$', item)
            if m_let:
                let_part = m_let.group(1).rstrip('.)')
                body_part = m_let.group(2).strip()
                normalized_items.append((let_part, body_part))
            else:
                let_part = chr(65 + idx_item) if idx_item < 26 else str(idx_item + 1)
                normalized_items.append((let_part, item))

        measurer = get_gdi_text_measurer()
        opt_start_cm = None
        if has_standalone_q_num:
            opt_start_cm = getattr(self, "current_group_opt_start_cm", None)
            if opt_start_cm is None:
                num_fmt_tmp = self.get_effective_number_format(extracted_pref, extracted_delim)
                num_str_tmp = (num_fmt_tmp.replace("%1", str(q_num_extracted)) if "%1" in num_fmt_tmp else f"{q_num_extracted}.").strip()
                w_pt_tmp = measurer.measure_text_pt(num_str_tmp, font_name=font_name, font_size_pt=font_size, is_bold=True)
                opt_start_cm = pt_to_cm(w_pt_tmp) * 1.06 + 0.25

        left_indent_cm = opt_start_cm if has_standalone_q_num else 0.5

        formatted_item_strings = [f"{let}. {self.strip_markup_for_measurement(body)}" for let, body in normalized_items]
        local_cols = self.calculate_optimal_option_cols(formatted_item_strings, left_indent_cm, printable_width_cm)
        local_max_w_pt = max(measurer.measure_text_pt(s, font_name=font_name, font_size_pt=font_size) for s in formatted_item_strings) if formatted_item_strings else 0.0

        # opt_start_cm is shared per exercise (for aligned Question N: stops), while column count
        # is chosen per question on the fixed-ratio grid (4: 0/25/50/75%, 2: 0/50%, 1: 0%).
        num_cols = local_cols
        max_item_len = local_max_w_pt

        if has_standalone_q_num:
            num_fmt = self.get_effective_number_format(extracted_pref, extracted_delim)
            self.apply_native_numbered_list(word, sel, q_num=q_num_extracted, number_format=num_fmt)
        else:
            try:
                sel.Range.ListFormat.RemoveNumbers()
            except Exception:
                pass
            sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
            sel.ParagraphFormat.FirstLineIndent = 0

        is_inside_num = getattr(self, "is_inside_num_container", False)
        is_compact_opt = bool(getattr(self, "compact", False))
        if is_inside_num:
            sel.ParagraphFormat.SpaceBefore = 0
            sel.ParagraphFormat.SpaceAfter = 1.0 if is_compact_opt else 1.5
            sel.ParagraphFormat.LineSpacingRule = 0
        else:
            sel.ParagraphFormat.SpaceBefore = 3
            sel.ParagraphFormat.SpaceAfter = 3
            sel.ParagraphFormat.LineSpacingRule = 0
        sel.ParagraphFormat.Alignment = 0
        sel.ParagraphFormat.KeepTogether = True

        opt_color_int = parse_color_to_rgb_int(getattr(self, 'opt_color', '#000000'))
        total_items = len(normalized_items)
        is_multi_row = (num_cols <= 1) or (total_items > num_cols)

        if num_cols >= 2 and total_items >= 2:
            remaining_width_cm = max(5.0, printable_width_cm - left_indent_cm)
            col_width_cm = remaining_width_cm / max(1, num_cols)

            def _apply_row_tabs(add_opt_start: bool):
                sel.ParagraphFormat.TabStops.ClearAll()
                if add_opt_start:
                    sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(opt_start_cm), Alignment=0)
                for c in range(1, num_cols):
                    sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(left_indent_cm + col_width_cm * c), Alignment=0)

            if has_standalone_q_num:
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                _apply_row_tabs(add_opt_start=True)
                sel.TypeText("\t")
            else:
                sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
                sel.ParagraphFormat.FirstLineIndent = 0
                _apply_row_tabs(add_opt_start=False)

            total_rows = (total_items + num_cols - 1) // num_cols
            sel.ParagraphFormat.KeepWithNext = (total_rows > 1)
            if total_rows == 1 and is_inside_num:
                sel.ParagraphFormat.SpaceAfter = 3

            for idx_opt, (opt_letter, opt_body) in enumerate(normalized_items):
                col_idx = idx_opt % num_cols

                if idx_opt > 0 and col_idx == 0:
                    sel.TypeParagraph()
                    row_idx = idx_opt // num_cols
                    is_last_row = (row_idx == total_rows - 1)
                    if has_standalone_q_num:
                        try:
                            sel.Range.ListFormat.RemoveNumbers()
                        except Exception:
                            pass
                    sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
                    sel.ParagraphFormat.FirstLineIndent = 0
                    _apply_row_tabs(add_opt_start=False)
                    sel.ParagraphFormat.KeepTogether = True
                    sel.ParagraphFormat.KeepWithNext = not is_last_row
                    if is_inside_num:
                        sel.ParagraphFormat.SpaceBefore = 0
                        sel.ParagraphFormat.SpaceAfter = 3 if is_last_row else 0

                self.apply_font_family(sel.Font, font_name, font_size)
                sel.Font.Bold = 1
                sel.Font.Italic = 0
                sel.Font.Underline = 0
                if opt_color_int is not None:
                    try:
                        sel.Font.Color = opt_color_int
                    except Exception:
                        pass
                else:
                    sel.Font.Color = 0

                sel.TypeText(f"{opt_letter}. ")

                sel.Font.Bold = 0
                sel.Font.Color = 0

                spans = parse_inline_spans(opt_body)
                self.write_inline_spans(sel, spans)
                try:
                    sel.Font.Underline = 0
                except Exception:
                    pass

                if col_idx < num_cols - 1 and idx_opt < total_items - 1:
                    try:
                        sel.Font.Underline = 0
                    except Exception:
                        pass
                    sel.TypeText("\t")

            try:
                sel.Font.Underline = 0
            except Exception:
                pass
            sel.TypeParagraph()
        else:
            # 1-column layout
            if has_standalone_q_num:
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.TabStops.ClearAll()
                sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(opt_start_cm), Alignment=0)
                sel.TypeText("\t")

            for idx_opt, (opt_letter, opt_body) in enumerate(normalized_items):
                is_last_opt = (idx_opt == total_items - 1)
                if idx_opt > 0:
                    if has_standalone_q_num:
                        try:
                            sel.Range.ListFormat.RemoveNumbers()
                        except Exception:
                            pass
                    sel.ParagraphFormat.LeftIndent = cm_to_pt(left_indent_cm)
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.TabStops.ClearAll()
                sel.ParagraphFormat.KeepTogether = True
                sel.ParagraphFormat.KeepWithNext = not is_last_opt
                if is_inside_num:
                    sel.ParagraphFormat.SpaceBefore = 0
                    sel.ParagraphFormat.SpaceAfter = 3 if is_last_opt else 0

                self.apply_font_family(sel.Font, font_name, font_size)
                sel.Font.Bold = 1
                sel.Font.Italic = 0
                sel.Font.Underline = 0
                if opt_color_int is not None:
                    try:
                        sel.Font.Color = opt_color_int
                    except Exception:
                        pass
                else:
                    sel.Font.Color = 0

                sel.TypeText(f"{opt_letter}. ")

                sel.Font.Bold = 0
                sel.Font.Color = 0

                spans = parse_inline_spans(opt_body)
                self.write_inline_spans(sel, spans)
                try:
                    sel.Font.Underline = 0
                except Exception:
                    pass
                sel.TypeParagraph()

        sel.ParagraphFormat.LeftIndent = 0
        sel.ParagraphFormat.FirstLineIndent = 0
        sel.ParagraphFormat.KeepWithNext = False
        sel.ParagraphFormat.KeepTogether = False
        sel.ParagraphFormat.TabStops.ClearAll()
        self.last_rendered_tag = "OPT"
