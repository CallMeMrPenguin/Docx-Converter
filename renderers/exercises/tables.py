import os
import re
import math
from typing import Optional, List
from core.models import ULNBlock, PicInfo
from core.parser import parse_inline_spans, parse_pic_tag
from renderers.utils import extract_question_prefix_and_body
from renderers.common.units_and_colors import cm_to_pt, parse_color_to_rgb_int
from renderers.common.typography import get_gdi_text_measurer
from renderers.common.fast_com import flush_sel, invalidate_sel
from renderers.common.ooxml_builder import build_bordered_table_xml, wrap_flat_opc


class TableRendererMixin:
    """Renders bordered data grid tables ([TABLE]) and floating side-diagram MCQs."""

    _CENTER_HEADER_KEYWORDS = {
        "stt", "no", "no.", "#", "type", "từ loại", "loại từ", "pos", "part of speech",
        "word form", "điểm", "score", "đáp án", "key", "answer", "kết quả",
        "thứ tự", "số thứ tự", "page", "trang",
    }

    def compute_optimal_table_col_widths(self, doc, tdata, printable_width_cm: float) -> List[float]:
        """
        Computes GDI content-aware column widths (in pt).
        Honors explicit col_ratios when specified via [TABLE: cols=...].
        """
        num_cols = max(len(r.cells) for r in tdata.rows)
        printable_width_pt = cm_to_pt(printable_width_cm)
        if num_cols <= 1:
            return [printable_width_pt]
        explicit_ratios = getattr(tdata, "col_ratios", None)
        if explicit_ratios and len(explicit_ratios) == num_cols:
            ratio_sum = sum(explicit_ratios)
            if ratio_sum > 0:
                return [printable_width_pt * (r / ratio_sum) for r in explicit_ratios]

        font_name = getattr(self, "font_name", "Times New Roman")
        font_size = getattr(self, "font_size", 12.0)
        measurer = get_gdi_text_measurer()
        cell_pad_pt = cm_to_pt(0.65)
        min_floor_pt = cm_to_pt(1.2)

        header_w = [min_floor_pt] * num_cols
        max_data_w = [min_floor_pt] * num_cols
        longest_word_w = [min_floor_pt] * num_cols

        for r_idx, row in enumerate(tdata.rows):
            for c_idx, cell in enumerate(row.cells):
                if c_idx >= num_cols:
                    break
                clean_txt = self.strip_markup_for_measurement(cell.content) if hasattr(self, "strip_markup_for_measurement") else cell.content.strip()
                if not clean_txt:
                    continue
                is_hdr = (r_idx == 0 and cell.is_header)
                w_pt = measurer.measure_text_pt(clean_txt, font_name=font_name, font_size_pt=font_size, is_bold=is_hdr) * (1.08 if is_hdr else 1.05) + cell_pad_pt
                if is_hdr:
                    header_w[c_idx] = max(header_w[c_idx], w_pt)
                else:
                    max_data_w[c_idx] = max(max_data_w[c_idx], w_pt)
                    for word in clean_txt.split():
                        ww_pt = measurer.measure_text_pt(word, font_name=font_name, font_size_pt=font_size, is_bold=False) * 1.05 + cell_pad_pt
                        longest_word_w[c_idx] = max(longest_word_w[c_idx], ww_pt)

        natural_w = [max(header_w[c], max_data_w[c], min_floor_pt) for c in range(num_cols)]
        min_w = [max(header_w[c], min(longest_word_w[c], cm_to_pt(4.5)), min_floor_pt) for c in range(num_cols)]

        # Snug-width mode for compact tables (e.g. -s / -es verb tables)
        snug_pad = cm_to_pt(0.75)
        snug_widths = [w + snug_pad for w in natural_w]
        if sum(snug_widths) <= printable_width_pt * 0.85 and max(natural_w) <= printable_width_pt * 0.42:
            return snug_widths

        # Full-width content-weighted mode: lock compact columns, distribute remainder
        equal_share_pt = printable_width_pt / float(num_cols)
        locked = {}
        flex_indices = []
        for c in range(num_cols):
            if natural_w[c] <= equal_share_pt * 0.85:
                locked[c] = max(min_w[c], natural_w[c])
            else:
                flex_indices.append(c)

        if not flex_indices:
            total = sum(natural_w)
            return [w * (printable_width_pt / total) for w in natural_w]

        used_locked = sum(locked.values())
        remaining_pt = max(sum(min_w[c] for c in flex_indices), printable_width_pt - used_locked)
        weights = [math.sqrt(max(12.0, natural_w[c])) for c in flex_indices]
        weight_sum = sum(weights) or 1.0

        widths = [0.0] * num_cols
        for c, w in locked.items():
            widths[c] = w
        for idx_f, c in enumerate(flex_indices):
            widths[c] = max(min_w[c], remaining_pt * (weights[idx_f] / weight_sum))

        # Normalize flex columns so total table width equals printable_width_pt
        flex_total = sum(widths[c] for c in flex_indices)
        target_flex_total = printable_width_pt - used_locked
        if flex_total > 0 and target_flex_total > 0:
            scale = target_flex_total / flex_total
            for c in flex_indices:
                widths[c] = widths[c] * scale

        return widths

    def compute_table_col_alignments(self, tdata, num_cols: int) -> List[int]:
        """Determines Word paragraph alignment (0=Left, 1=Center, 2=Right) per column for data cells."""
        align_map = {"left": 0, "center": 1, "right": 2}
        alignments = [0] * num_cols
        short_token_pat = re.compile(r'^(?:\d+[\.\)]?|[ivxlcdmIVXLCDM]+|[a-zA-Z]{1,4}(?:\.[a-zA-Z]{1,3})?|[A-D]|[/\\][^/\\]{1,5}[/\\])$')

        has_header_row = bool(tdata.rows and tdata.rows[0].is_header)
        data_rows = tdata.rows[1:] if has_header_row else tdata.rows

        for c in range(num_cols):
            if has_header_row and c < len(tdata.rows[0].cells):
                hdr_cell = tdata.rows[0].cells[c]
                if hdr_cell.align in align_map:
                    alignments[c] = align_map[hdr_cell.align]
                    continue
                hdr_txt = re.sub(r'\s+', ' ', hdr_cell.content.strip().lower())
                if hdr_txt in self._CENTER_HEADER_KEYWORDS:
                    alignments[c] = 1
                    continue

            col_vals = []
            for row in data_rows:
                if c < len(row.cells):
                    val = row.cells[c].content.strip()
                    if val:
                        col_vals.append(val)
            if col_vals and all(len(v) <= 6 and short_token_pat.match(v) for v in col_vals):
                alignments[c] = 1

        return alignments

    def render_table(self, sel, doc, block_or_tdata, printable_width_cm: float, idx_block: int = 0, blocks: Optional[List[ULNBlock]] = None, **kwargs):
        """
        Renders native Microsoft Word Table objects for structured grid data,
        or uses paragraph tab stops for borderless lists.
        """
        tdata = block_or_tdata.table_data if hasattr(block_or_tdata, "table_data") else block_or_tdata
        if not tdata or not tdata.rows:
            return

        num_rows = len(tdata.rows)
        num_cols = max(len(r.cells) for r in tdata.rows)

        total_pics = sum(
            1 for row in tdata.rows for cell in row.cells
            if ("[PIC" in cell.content.upper() or parse_pic_tag(cell.content) is not None)
        )
        has_pic = (total_pics > 0)

        # Only use floating side-diagram layout if it is a single MCQ question with a side diagram
        is_single_diagram_mcq = (
            tdata.borderless
            and total_pics == 1
            and len(tdata.rows) >= 3
            and any(re.match(r'^\s*\*?\*?[A-Da-d][\.\)]', cell.content) for row in tdata.rows for cell in row.cells)
        )

        font_name = getattr(self, "font_name", "Times New Roman")
        font_size = getattr(self, "font_size", 12.0)

        if is_single_diagram_mcq:
            pic_info_found = None
            text_rows = []

            for row in tdata.rows:
                row_text_parts = []
                for cell in row.cells:
                    if "[PIC" in cell.content.upper() or parse_pic_tag(cell.content) is not None:
                        if not pic_info_found:
                            pic_info_found = parse_pic_tag(cell.content) or PicInfo(description="Activity Picture", pos="center", size="medium")
                    else:
                        if cell.content.strip() and not re.match(r'^\s*(?:_{2,}|<blank>|\[BLANK\])\s*$', cell.content, re.IGNORECASE):
                            row_text_parts.append(cell.content.strip())
                if row_text_parts:
                    text_rows.append(" ".join(row_text_parts))

            options_anchor_range = None
            opt_start_top_pt = 0.0

            for idx_r, txt_line in enumerate(text_rows):
                txt_line = re.sub(r'#(\d+)', r'\1', txt_line)

                if idx_r >= 1 and len(text_rows) >= 3:
                    m_opt = re.match(r'^\s*(?:(?:\*\*|\*|\[|\(?)*([a-zA-Z][\.\)])(?:\*\*|\*|\]|\}|\{u\}|\))*)\s*(.*)$', txt_line)
                    if m_opt:
                        let_str = m_opt.group(1).upper().rstrip('.')
                        body_str = m_opt.group(2).strip()
                        txt_line = f"**{let_str}.** {body_str}"
                    else:
                        let_str = chr(65 + idx_r - 1)
                        txt_line = f"**{let_str}.** {txt_line.strip()}"

                is_opt_line = bool(re.match(r'^\s*\*?\*?[A-Da-d][\.\)]', txt_line)) or (idx_r >= 1 and len(text_rows) >= 3)
                left_ind_cm = 0.5 if is_opt_line else 0.0

                from renderers.utils import extract_question_prefix_and_body
                pref_c, delim_c, q_num_c, clean_txt = extract_question_prefix_and_body(txt_line) if idx_r == 0 else (None, None, None, txt_line)

                if q_num_c is not None and clean_txt.strip():
                    try:
                        num_fmt = self.get_effective_number_format(pref_c, delim_c) if hasattr(self, "get_effective_number_format") else "%1."
                        if hasattr(self, "apply_native_numbered_list"):
                            self.apply_native_numbered_list(doc.Application, sel, q_num=q_num_c, number_format=num_fmt)
                        else:
                            sel.Range.ListFormat.ApplyNumberDefault()
                        sel.ParagraphFormat.LeftIndent = 0
                        sel.ParagraphFormat.FirstLineIndent = 0
                    except Exception:
                        pass
                    txt_line = clean_txt.strip()
                else:
                    try:
                        sel.Range.ListFormat.RemoveNumbers()
                    except Exception:
                        pass
                    sel.ParagraphFormat.LeftIndent = cm_to_pt(left_ind_cm)
                    sel.ParagraphFormat.FirstLineIndent = 0

                spans = parse_inline_spans(txt_line)

                last_tag = getattr(self, "last_rendered_tag", None)
                sel.ParagraphFormat.SpaceBefore = 14 if (idx_r == 0 and last_tag == "BOX") else 3
                sel.ParagraphFormat.SpaceAfter = 3
                sel.ParagraphFormat.LineSpacingRule = 0
                sel.ParagraphFormat.Alignment = 0

                if idx_r == 1 or (is_opt_line and options_anchor_range is None):
                    try:
                        options_anchor_range = sel.Range.Duplicate
                        opt_start_top_pt = options_anchor_range.Information(6)
                    except Exception:
                        pass

                self.write_inline_spans(sel, spans)
                sel.TypeParagraph()

            sel.ParagraphFormat.LeftIndent = 0

            opt_end_top_pt = 0.0
            try:
                opt_end_top_pt = sel.Range.Information(6)
            except Exception:
                pass

            if has_pic and pic_info_found and hasattr(self, "get_next_image_path"):
                pic_path = self.get_next_image_path(pic_info_found)
                if pic_path and os.path.exists(pic_path):
                    try:
                        total_opt_height_pt = max(60.0, opt_end_top_pt - opt_start_top_pt)
                        img_h_pt = max(60.0, min(140.0, total_opt_height_pt - 6.0))
                        img_w_pt = max(75.0, min(160.0, cm_to_pt(5.5)))

                        anchor_rng = options_anchor_range if options_anchor_range else sel.Range
                        shp = doc.Shapes.AddPicture(
                            FileName=os.path.abspath(pic_path),
                            LinkToFile=False,
                            SaveWithDocument=True,
                            Anchor=anchor_rng
                        )
                        shp.RelativeHorizontalPosition = 0
                        shp.RelativeVerticalPosition = 2
                        shp.Left = cm_to_pt(printable_width_cm) - img_w_pt
                        shp.Top = 0
                        shp.Width = img_w_pt
                        shp.Height = img_h_pt
                        shp.WrapFormat.Type = 1
                    except Exception as e:
                        print(f"[ULNRenderer] Warning adding borderless diagram picture: {e}")

            sel.ParagraphFormat.LeftIndent = 0
            sel.ParagraphFormat.FirstLineIndent = 0
            self.last_rendered_tag = "TABLE"
            return

        if tdata.borderless and not has_pic:
            # Render borderless multi-column items using native Paragraph Tab Stops (NO Word Table object)
            col_w_cm = printable_width_cm / max(1, num_cols)

            for row in tdata.rows:
                sel.ParagraphFormat.LeftIndent = 0
                sel.ParagraphFormat.FirstLineIndent = 0
                sel.ParagraphFormat.SpaceBefore = 2
                sel.ParagraphFormat.SpaceAfter = 2
                sel.ParagraphFormat.LineSpacingRule = 0
                sel.ParagraphFormat.Alignment = 0
                sel.ParagraphFormat.TabStops.ClearAll()

                for c in range(1, num_cols):
                    sel.ParagraphFormat.TabStops.Add(Position=cm_to_pt(col_w_cm * c), Alignment=0)

                try:
                    sel.Range.ListFormat.RemoveNumbers()
                except Exception:
                    pass

                for idx_cell, cell in enumerate(row.cells):
                    if idx_cell > 0:
                        sel.TypeText("\t")
                    if cell.spans:
                        self.write_inline_spans(sel, cell.spans, default_bold=cell.is_header)
                    else:
                        sel.Font.Bold = 1 if cell.is_header else 0
                        sel.TypeText(cell.content.strip())

                sel.TypeParagraph()
                sel.ParagraphFormat.TabStops.ClearAll()

            self.last_rendered_tag = "TABLE"
            return

        # Native Table Layout (Bordered Grid)
        col_widths_pt = self.compute_optimal_table_col_widths(doc, tdata, printable_width_cm)
        col_alignments = self.compute_table_col_alignments(tdata, num_cols)

        # Ultra-fast Flat-OPC XML path for text-only tables (zero COM calls when appended to XML batch!)
        is_compact = bool(getattr(self, "compact", False))
        hdr_fill = getattr(self, "table_header_shading", "ECEFF4")
        if not has_pic:
            try:
                ins_col = parse_color_to_rgb_int(getattr(self, "instruction_color", None))
                q_col = parse_color_to_rgb_int(getattr(self, "question_color", None))
                total_chars = sum(len(c.content.strip()) for r in tdata.rows for c in r.cells)
                is_dense_text = is_compact and total_chars >= 160
                tbl_font_pt = max(11.0, font_size - 1.0) if (is_dense_text and font_size > 11.0) else font_size
                bw_print = bool(getattr(self, "table_bw_style", False))
                hdr_font_pt = min(13.0, tbl_font_pt + 1.0) if bw_print else tbl_font_pt
                has_subrows = any(getattr(r, "is_subrow", False) for r in tdata.rows)
                use_autonum = bool(getattr(tdata, "auto_number", False))
                if not use_autonum and has_subrows and not tdata.borderless and tdata.rows and tdata.rows[0].is_header and tdata.rows[0].cells:
                    hdr0 = re.sub(r'\s+', ' ', tdata.rows[0].cells[0].content.strip().lower())
                    if hdr0 in {"no", "no.", "stt", "#"}:
                        data_c0 = [
                            r.cells[0].content.strip()
                            for r in tdata.rows[1:]
                            if r.cells and r.cells[0].content.strip()
                        ]
                        if not data_c0 or all(re.match(r'^\d+$', v) for v in data_c0):
                            use_autonum = True
                autonum_id = None
                if use_autonum:
                    next_nid = int(getattr(self, "_table_autonum_seq", 0)) + 1
                    self._table_autonum_seq = next_nid
                    autonum_id = next_nid
                tbl_xml = build_bordered_table_xml(
                    tdata, col_widths_pt, col_alignments, font_name, tbl_font_pt,
                    instruction_color_bgr=ins_col, question_color_bgr=q_col,
                    pad_v_cm=0.15 if (is_compact and bw_print) else (0.10 if is_compact else 0.15),
                    pad_h_cm=0.25 if (is_compact and bw_print) else (0.20 if is_compact else 0.25),
                    row_height_cm=0.0 if is_dense_text else 0.50,
                    header_fill=hdr_fill,
                    line_twips=240 if is_dense_text else None,
                    bw_print=bw_print,
                    header_font_size_pt=hdr_font_pt,
                    autonum_id=autonum_id,
                )
                queued = hasattr(sel, "append_block_xml") and sel.append_block_xml(tbl_xml)
                if not queued:
                    flush_sel(sel)
                    raw_sel = getattr(sel, "raw", sel)
                    raw_sel.InsertXML(wrap_flat_opc(tbl_xml, font_name=font_name, font_size_pt=tbl_font_pt))
                    end_pos = max(0, int(doc.Content.End) - 1)
                    doc.Range(end_pos, end_pos).Select()
                    invalidate_sel(sel)
                pf_after = sel.ParagraphFormat
                pf_after.LeftIndent = 0
                pf_after.RightIndent = 0
                pf_after.FirstLineIndent = 0
                pf_after.SpaceBefore = 0
                pf_after.SpaceAfter = 0
                pf_after.Alignment = 0
                if blocks and idx_block + 1 < len(blocks) and blocks[idx_block + 1].tag == "TABLE":
                    pf_after.SpaceBefore = 4
                    pf_after.SpaceAfter = 4
                    sel.Font.Size = 6
                    sel.TypeParagraph()
                    sel.Font.Size = font_size
                self.last_rendered_tag = "TABLE"
                return
            except Exception as xml_err:
                print(f"[ULNRenderer] InsertXML table fallback to COM: {xml_err}")

        flush_sel(sel)
        p_table_anchor = doc.Range(sel.Range.Start, sel.Range.Start)
        last_tag = getattr(self, "last_rendered_tag", None)
        try:
            p_table_anchor.ParagraphFormat.SpaceBefore = 14.0 if (last_tag == "BOX") else 8.0
            p_table_anchor.ParagraphFormat.SpaceAfter = 14.0
        except Exception:
            pass

        tbl = doc.Tables.Add(Range=p_table_anchor, NumRows=num_rows, NumColumns=num_cols)
        tbl.AllowAutoFit = False
        try:
            tbl.Rows.Alignment = 1  # wdAlignRowCenter = 1 (center entire table on page)
        except Exception:
            pass

        if tdata.borderless:
            tbl.Borders.Enable = False
        else:
            try:
                tbl.Borders.InsideLineStyle = 1
                tbl.Borders.InsideLineWidth = 8
                tbl.Borders.InsideColor = 0
                tbl.Borders.OutsideLineStyle = 1
                tbl.Borders.OutsideLineWidth = 8
                tbl.Borders.OutsideColor = 0
            except Exception:
                pass

        col_widths_pt = self.compute_optimal_table_col_widths(doc, tdata, printable_width_cm)
        col_alignments = self.compute_table_col_alignments(tdata, num_cols)

        try:
            tbl.PreferredWidthType = 3  # wdPreferredWidthPoints = 3
            tbl.PreferredWidth = sum(col_widths_pt)
        except Exception:
            pass

        for col_idx in range(1, num_cols + 1):
            w_pt = col_widths_pt[col_idx - 1]
            try:
                tbl.Columns(col_idx).PreferredWidthType = 3
                tbl.Columns(col_idx).PreferredWidth = w_pt
                tbl.Columns(col_idx).Width = w_pt
            except Exception:
                for r_i in range(1, num_rows + 1):
                    try:
                        tbl.Cell(r_i, col_idx).PreferredWidthType = 3
                        tbl.Cell(r_i, col_idx).Width = w_pt
                    except Exception:
                        pass

        try:
            tbl.TopPadding = cm_to_pt(0.15)
            tbl.BottomPadding = cm_to_pt(0.15)
            tbl.LeftPadding = cm_to_pt(0.2)
            tbl.RightPadding = cm_to_pt(0.2)
        except Exception:
            pass

        # Batch-format entire table range once instead of repeating COM calls per cell
        try:
            tbl.Range.ListFormat.RemoveNumbers()
        except Exception:
            pass
        try:
            self.apply_font_family(tbl.Range.Font, font_name, font_size)
            tbl.Range.ParagraphFormat.SpaceBefore = 0
            tbl.Range.ParagraphFormat.SpaceAfter = 0
            tbl.Range.ParagraphFormat.LineSpacingRule = 0
            tbl.Range.Cells.VerticalAlignment = 1  # wdCellAlignVerticalCenter = 1
        except Exception:
            pass

        if tdata.rows and tdata.rows[0].is_header:
            try:
                tbl.Rows(1).HeadingFormat = -1  # Repeat header row across page breaks
                if hdr_fill and not tdata.borderless:
                    hdr_bgr = parse_color_to_rgb_int(f"#{str(hdr_fill).lstrip('#')}")
                    if hdr_bgr is not None:
                        tbl.Rows(1).Shading.BackgroundPatternColor = hdr_bgr
            except Exception:
                pass

        align_map = {"left": 0, "center": 1, "right": 2}
        plain_special_pat = re.compile(r'<(?:blank|BLANK)>|\[(?:blank|BLANK)\]|\[PIC|#\d+')

        has_subrows_com = any(getattr(r, "is_subrow", False) for r in tdata.rows)
        is_compact_keep_com = (not tdata.borderless) and (not has_subrows_com) and (2 <= num_rows <= 6)

        for r_idx, row_obj in enumerate(tdata.rows, 1):
            try:
                tbl.Rows(r_idx).AllowBreakAcrossPages = False
            except Exception:
                pass
            if (r_idx == 1 and row_obj.is_header and num_rows >= 2) or (is_compact_keep_com and r_idx < num_rows):
                try:
                    tbl.Rows(r_idx).Range.ParagraphFormat.KeepWithNext = True
                except Exception:
                    pass
            try:
                tbl.Rows(r_idx).HeightRule = 1  # wdRowHeightAtLeast = 1
                tbl.Rows(r_idx).Height = cm_to_pt(0.68)
            except Exception:
                pass

            for c_idx, cell_obj in enumerate(row_obj.cells, 1):
                if c_idx > num_cols:
                    break
                cell = tbl.Cell(r_idx, c_idx)
                cell_range = cell.Range

                target_align = align_map[cell_obj.align] if cell_obj.align in align_map else (1 if cell_obj.is_header else col_alignments[c_idx - 1])
                try:
                    cell_range.ParagraphFormat.Alignment = target_align
                except Exception:
                    pass

                cell_txt = cell_obj.content.strip()
                if not cell_txt or re.match(r'^\s*(?:_{2,}|<blank>|\[BLANK\])\s*$', cell_txt, re.IGNORECASE):
                    continue

                is_simple_plain = (
                    len(cell_obj.spans) == 1
                    and not cell_obj.spans[0].italic
                    and not cell_obj.spans[0].underline
                    and not cell_obj.spans[0].color
                    and not cell_obj.spans[0].bg_color
                    and not cell_obj.spans[0].uppercase
                    and (cell_obj.spans[0].bold == cell_obj.is_header)
                    and not plain_special_pat.search(cell_txt)
                )

                if is_simple_plain or not cell_obj.spans:
                    cell_range.Font.Bold = 1 if cell_obj.is_header else 0
                    cell_range.Text = cell_obj.spans[0].text if cell_obj.spans else cell_txt
                else:
                    flush_sel(sel)
                    cell_range.Select()
                    invalidate_sel(sel)
                    cell_sel = sel
                    self.write_inline_spans(cell_sel, cell_obj.spans, default_bold=cell_obj.is_header)
                    flush_sel(cell_sel)

        # Merge column 1 vertically for consecutive [TR_SUB] continuation rows (bottom-up)
        r_ptr = num_rows
        while r_ptr >= 2:
            if getattr(tdata.rows[r_ptr - 1], "is_subrow", False):
                r_end = r_ptr
                r_start = r_ptr - 1
                while r_start >= 2 and getattr(tdata.rows[r_start - 1], "is_subrow", False):
                    r_start -= 1
                try:
                    tbl.Cell(r_start, 1).Merge(tbl.Cell(r_end, 1))
                except Exception:
                    pass
                r_ptr = r_start - 1
            else:
                r_ptr -= 1

        try:
            flush_sel(sel)
            tbl_end = tbl.Range.End
            rng_after = doc.Range(tbl_end, tbl_end)
            rng_after.Select()
            invalidate_sel(sel)
            sel.ParagraphFormat.LeftIndent = 0
            sel.ParagraphFormat.RightIndent = 0
            sel.ParagraphFormat.FirstLineIndent = 0
            sel.ParagraphFormat.SpaceBefore = 0
            sel.ParagraphFormat.SpaceAfter = 0
            sel.ParagraphFormat.Alignment = 0
            try:
                sel.Range.ListFormat.RemoveNumbers()
            except Exception:
                pass
            # Prevent Word COM from merging consecutive [TABLE] blocks
            if blocks and idx_block + 1 < len(blocks) and blocks[idx_block + 1].tag == "TABLE":
                sel.ParagraphFormat.SpaceBefore = 4
                sel.ParagraphFormat.SpaceAfter = 4
                sel.Font.Size = 6
                sel.TypeParagraph()
                sel.Font.Size = font_size
        except Exception:
            try:
                tbl.Select()
                invalidate_sel(sel)
                sel.Collapse(0)  # wdCollapseEnd = 0
            except Exception:
                pass

        self.last_rendered_tag = "TABLE"
