import re
import math
from typing import List, Tuple, Optional
from core.models import ULNBlock, InlineSpan
from core.parser import parse_inline_spans
from renderers.common.units_and_colors import cm_to_pt, parse_color_to_rgb_int
from renderers.common.fast_com import flush_sel, invalidate_sel
from renderers.common.ooxml_builder import (
    build_rich_box_table_xml, build_roundrect_box_para_xml, wrap_flat_opc,
)


class BoxesRendererMixin:
    """Renders framed callout boxes, grammar formula boxes, and optimized Word Bank shapes ([BOX])."""

    def clean_box_item(self, text: str) -> str:
        """Strips inline ULN phonetic/formatting markup tags so text displays clean words in Word Bank."""
        if not text:
            return ""
        # 1. Extract inner text from [text]{u/upper/sub/...}
        t = re.sub(r'\[(.*?)\]\{(?:u|b|i|upper|sub|[a-zA-Z0-9#:,]+)\}', r'\1', text)
        # 2. Strip markdown bold/italic asterisks
        t = re.sub(r'\*\*(.*?)\*\*', r'\1', t)
        t = re.sub(r'\*(.*?)\*', r'\1', t)
        # 3. Replace <blank> / [BLANK] with underscores
        t = re.sub(r'<(?:blank|BLANK)>|\[(?:blank|BLANK)\]', '___________', t)
        return t.strip()

    def optimize_word_bank_layout(self, doc, words: List[str], printable_width_pt: float) -> Tuple[int, List[List[str]], float, List[float]]:
        """
        Optimally arranges Word Bank items across columns and rows to produce the most
        compact, balanced, and aesthetically pleasing box width and height.
        Evaluates column-major alphabetical, length-balanced bin-packing, and row-major permutations.
        """
        N = len(words)
        if N == 0:
            return 1, [[]], 50.0, [0.0]

        font_name = getattr(self, "font_name", "Times New Roman")
        font_size = getattr(self, "font_size", 12.0)

        clean_words = [self.strip_markup_for_measurement(w) for w in words]
        item_widths_pt = [self.measure_text_width_pt(doc, cw, font_name, font_size, is_bold=True) * 1.09 for cw in clean_words]
        max_item_w_pt = max(item_widths_pt) if item_widths_pt else 45.0

        pad_horiz_pt = cm_to_pt(0.20)      # 2.0 mm padding
        extra_buffer_pt = cm_to_pt(0.20)   # 2.0 mm corner buffer
        gap_pt = cm_to_pt(0.50)            # 5.0 mm inter-column gap

        avg_len = sum(len(cw) for cw in clean_words) / len(clean_words) if clean_words else 0

        # If items are long sentences / dialogue options (A. ... | B. ...), use 1 column with clean tight width
        is_sentence_options = any(re.match(r'^[A-Z]\.\s+', cw) for cw in clean_words) or (max_item_w_pt >= (printable_width_pt * 0.55)) or (avg_len >= 38)
        if is_sentence_options:
            needed_w = max_item_w_pt + (2 * pad_horiz_pt) + extra_buffer_pt
            box_w = min(printable_width_pt, needed_w)
            return 1, [[w] for w in words], box_w, [0.0]

        items_with_w = list(zip(words, item_widths_pt))

        best_c = 1
        best_grid = [[w] for w in words]
        best_box_w = min(printable_width_pt, max(item_widths_pt) + (2 * pad_horiz_pt) + extra_buffer_pt)
        best_tabs = [0.0]
        best_score = float('inf')

        max_c = min(N, 6)
        for c in range(max_c, 0, -1):
            num_rows = math.ceil(N / c)

            arrangements = []

            # 1. Alphabetical Column-Major
            alpha_items = sorted(items_with_w, key=lambda x: self.strip_markup_for_measurement(x[0]).lower())
            grid_col_major = [[] for _ in range(num_rows)]
            for i, item in enumerate(alpha_items):
                col_idx = i // num_rows
                row_idx = i % num_rows
                if row_idx < num_rows and col_idx < c:
                    grid_col_major[row_idx].append(item)
            grid_col_major = [r for r in grid_col_major if r]
            arrangements.append(grid_col_major)

            # 2. Length-Balanced (Greedy Bin-Packing into lowest-width columns)
            by_len = sorted(items_with_w, key=lambda x: x[1], reverse=True)
            col_buckets = [[] for _ in range(c)]
            for it in by_len:
                valid_buckets = [b_idx for b_idx in range(c) if len(col_buckets[b_idx]) < num_rows]
                if not valid_buckets:
                    break
                chosen_b = min(valid_buckets, key=lambda b_idx: sum(x[1] for x in col_buckets[b_idx]))
                col_buckets[chosen_b].append(it)
            grid_balanced = [[] for _ in range(num_rows)]
            for b_idx in range(c):
                for r_idx, it in enumerate(col_buckets[b_idx]):
                    grid_balanced[r_idx].append(it)
            grid_balanced = [r for r in grid_balanced if r]
            arrangements.append(grid_balanced)

            # 3. Alphabetical Row-Major
            grid_row_major = []
            for r in range(num_rows):
                chunk = alpha_items[r*c : (r+1)*c]
                if chunk:
                    grid_row_major.append(chunk)
            arrangements.append(grid_row_major)

            # 4. Original input order
            grid_orig = []
            for r in range(num_rows):
                chunk = items_with_w[r*c : (r+1)*c]
                if chunk:
                    grid_orig.append(chunk)
            arrangements.append(grid_orig)

            for grid in arrangements:
                if not grid or not grid[0]:
                    continue
                actual_c = max(len(row) for row in grid)
                if actual_c == 0:
                    continue
                col_max_w = []
                for col_idx in range(actual_c):
                    col_items = [row[col_idx][1] for row in grid if col_idx < len(row)]
                    col_max_w.append(max(col_items) if col_items else 40.0)

                needed_w = sum(col_max_w) + ((actual_c - 1) * gap_pt) + (2 * pad_horiz_pt) + extra_buffer_pt
                if needed_w <= printable_width_pt:
                    score = num_rows * 1000 + needed_w
                    if score < best_score:
                        best_score = score
                        best_c = actual_c
                        best_grid = [[x[0] for x in row] for row in grid]

                        tabs = [0.0]
                        for ci in range(actual_c - 1):
                            tabs.append(tabs[-1] + col_max_w[ci] + gap_pt)
                        best_tabs = tabs
                        best_box_w = min(printable_width_pt, tabs[-1] + col_max_w[-1] + (2 * pad_horiz_pt) + extra_buffer_pt)

        return best_c, best_grid, best_box_w, best_tabs

    def render_box_shape(self, sel, doc, word, block: ULNBlock, printable_width_cm: float, idx_block: int = 0, blocks: List[ULNBlock] = None):
        """
        Renders Word Bank / Callout Box / Formula Box inside a MS Word Rounded Rectangle Shape TextFrame.
        - Sets KeepWithNext ONLY if immediately adjacent to an [INS] block.
        - Word Bank automatically optimizes item layout and column assignments for minimal height and balanced width.
        """
        printable_width_pt = cm_to_pt(printable_width_cm)
        raw_content = block.content.strip() if block.content else ""
        if not raw_content:
            return

        font_name = getattr(self, "font_name", "Times New Roman")
        font_size = getattr(self, "font_size", 12.0)

        tag_upper = (block.tag or "BOX").strip().upper()
        is_explicit_formula = (
            tag_upper == "FORMULA"
            or tag_upper.startswith("FORMULA:")
            or tag_upper in ("BOX:FORMULA", "BOX:ROUNDED", "BOX:ROUND")
        )
        is_word_bank = (not is_explicit_formula) and (
            ('|' in raw_content) or (tag_upper == "WORDBANK") or tag_upper.endswith(":BANK")
        )

        is_adjacent_to_ins = False
        if blocks and 0 <= idx_block < len(blocks):
            if idx_block > 0 and blocks[idx_block - 1].tag == "INS":
                is_adjacent_to_ins = True
            elif idx_block + 1 < len(blocks) and blocks[idx_block + 1].tag == "INS":
                is_adjacent_to_ins = True
        elif getattr(self, "last_rendered_tag", None) == "INS":
            is_adjacent_to_ins = True

        if not is_word_bank:
            # PATHWAY A: FORMULA / CALLOUT / DICTIONARY FRAME BOX
            lines = [l.strip() for l in raw_content.split('\n') if l.strip()]
            if not lines:
                return

            is_compact = bool(getattr(self, "compact", False))
            has_inline_markup = any(
                re.search(r'\*\*.*?\*\*|\*[^*]+?\*|\[[^\]]+\]\{[^\}]+\}', l) for l in lines
            )
            is_rich_frame = (
                (not is_explicit_formula)
                and len(lines) >= 2
                and has_inline_markup
            )

            if is_rich_frame:
                def _box_bullet_level(line_s: str) -> int:
                    if re.match(r'^(?:\+\)?|›|→)\s+', line_s):
                        return 2
                    if re.match(r'^[-•]\s+', line_s):
                        return 1
                    return 0

                box_fill = getattr(self, "box_shading", "F7F8FA")
                try:
                    lines_spans = [
                        (_box_bullet_level(l_txt), parse_inline_spans(l_txt))
                        for l_txt in lines
                    ]
                    ins_col = parse_color_to_rgb_int(getattr(self, "instruction_color", None))
                    q_col = parse_color_to_rgb_int(getattr(self, "question_color", None))
                    tbl_xml = build_rich_box_table_xml(
                        lines_spans, printable_width_pt, font_name, font_size,
                        allow_break=(len(lines) > 14),
                        instruction_color_bgr=ins_col, question_color_bgr=q_col,
                        box_fill=box_fill, compact=is_compact,
                    )
                    queued = hasattr(sel, "append_block_xml") and sel.append_block_xml(tbl_xml)
                    if not queued:
                        flush_sel(sel)
                        raw_sel = getattr(sel, "raw", sel)
                        raw_sel.InsertXML(wrap_flat_opc(tbl_xml))
                        end_pos = max(0, int(doc.Content.End) - 1)
                        doc.Range(end_pos, end_pos).Select()
                        invalidate_sel(sel)
                    pf_a = sel.ParagraphFormat
                    pf_a.LeftIndent = 0
                    pf_a.RightIndent = 0
                    pf_a.FirstLineIndent = 0
                    pf_a.SpaceBefore = 2 if is_compact else 4
                    pf_a.SpaceAfter = 2 if is_compact else 4
                    pf_a.Alignment = 0
                    self.last_rendered_tag = "BOX"
                    return
                except Exception as e:
                    print(f"[ULNRenderer] Warning creating rich frame box table via XML: {e}")
                p_anchor = doc.Range(sel.Range.Start, sel.Range.Start)
                try:
                    tbl = doc.Tables.Add(Range=p_anchor, NumRows=1, NumColumns=1)
                    tbl.AllowAutoFit = False
                    try:
                        tbl.Rows.Alignment = 1  # wdAlignRowCenter = 1
                    except Exception:
                        pass
                    try:
                        tbl.Borders.OutsideLineStyle = 1
                        tbl.Borders.OutsideLineWidth = 6  # 0.75 pt crisp border
                        tbl.Borders.OutsideColor = 0
                    except Exception:
                        pass
                    try:
                        tbl.PreferredWidthType = 3
                        tbl.PreferredWidth = printable_width_pt
                        tbl.Columns(1).Width = printable_width_pt
                    except Exception:
                        pass
                    try:
                        tbl.TopPadding = cm_to_pt(0.12 if is_compact else 0.16)
                        tbl.BottomPadding = cm_to_pt(0.12 if is_compact else 0.16)
                        tbl.LeftPadding = cm_to_pt(0.28)
                        tbl.RightPadding = cm_to_pt(0.28)
                        tbl.Rows(1).AllowBreakAcrossPages = (len(lines) > 14)
                        if box_fill:
                            fill_bgr = parse_color_to_rgb_int(f"#{str(box_fill).lstrip('#')}")
                            if fill_bgr is not None:
                                tbl.Cell(1, 1).Shading.BackgroundPatternColor = fill_bgr
                    except Exception:
                        pass

                    cell_range = tbl.Cell(1, 1).Range
                    try:
                        cell_range.ListFormat.RemoveNumbers()
                    except Exception:
                        pass
                    self.apply_font_family(cell_range.Font, font_name, font_size)
                    flush_sel(sel)
                    cell_range.Select()
                    invalidate_sel(sel)
                    cell_sel = sel

                    for l_idx, line_txt in enumerate(lines):
                        b_lvl = _box_bullet_level(line_txt)
                        if b_lvl >= 2:
                            cell_sel.ParagraphFormat.LeftIndent = cm_to_pt(1.15)
                            cell_sel.ParagraphFormat.FirstLineIndent = cm_to_pt(-0.35)
                        elif b_lvl == 1:
                            cell_sel.ParagraphFormat.LeftIndent = cm_to_pt(0.70)
                            cell_sel.ParagraphFormat.FirstLineIndent = cm_to_pt(-0.30)
                        else:
                            cell_sel.ParagraphFormat.LeftIndent = 0
                            cell_sel.ParagraphFormat.FirstLineIndent = 0
                        cell_sel.ParagraphFormat.SpaceBefore = 0.6 if is_compact else 1
                        cell_sel.ParagraphFormat.SpaceAfter = 0.6 if is_compact else 1
                        cell_sel.ParagraphFormat.LineSpacingRule = 0
                        cell_sel.ParagraphFormat.Alignment = 0
                        self.write_inline_spans(cell_sel, parse_inline_spans(line_txt))
                        if l_idx < len(lines) - 1:
                            cell_sel.TypeParagraph()

                    flush_sel(sel)
                    tbl_end = tbl.Range.End
                    rng_after = doc.Range(tbl_end, tbl_end)
                    rng_after.Select()
                    invalidate_sel(sel)
                    sel.ParagraphFormat.LeftIndent = 0
                    sel.ParagraphFormat.RightIndent = 0
                    sel.ParagraphFormat.FirstLineIndent = 0
                    sel.ParagraphFormat.SpaceBefore = 4
                    sel.ParagraphFormat.SpaceAfter = 4
                    sel.ParagraphFormat.Alignment = 0
                    self.last_rendered_tag = "BOX"
                    return
                except Exception as e:
                    print(f"[ULNRenderer] Warning creating rich frame box table: {e}")

            # Rounded-corner centered formula box (supports single-line [BOX] AND multi-line [FORMULA] / [BOX: formula])
            label_pat = re.compile(
                r'^(\*\*(?:\(\+\)|\(-\)|\(\?\)|[^*]{1,24}:)\*\*|\*\*(?:\(\+\)|\(-\)|\(\?\))\*\*:|\(\+\):?|\(-\):?|\(\?\):?)\s+(.+)$'
            )
            tab_stops_pt: Optional[List[float]] = None
            lines_spans: List[List[InlineSpan]] = []
            use_rich_spans = is_explicit_formula or has_inline_markup
            default_bold_formula = not has_inline_markup

            if len(lines) >= 2 and all(label_pat.match(l) for l in lines):
                parsed_pairs = []
                max_label_w = 0.0
                max_expr_w = 0.0
                for l_txt in lines:
                    m_lbl = label_pat.match(l_txt)
                    lbl_raw, expr_raw = m_lbl.group(1).strip(), m_lbl.group(2).strip()
                    lbl_clean = self.strip_markup_for_measurement(lbl_raw)
                    expr_clean = self.strip_markup_for_measurement(expr_raw)
                    lw = self.measure_text_width_pt(doc, lbl_clean, font_name, font_size, is_bold=True)
                    ew = self.measure_text_width_pt(doc, expr_clean, font_name, font_size, is_bold=True) * 1.07
                    max_label_w = max(max_label_w, lw)
                    max_expr_w = max(max_expr_w, ew)
                    parsed_pairs.append((lbl_raw, expr_raw))
                tab_pos_pt = max_label_w + 8.0
                tab_stops_pt = [0.0, tab_pos_pt]
                max_line_w_pt = tab_pos_pt + max_expr_w
                for lbl_raw, expr_raw in parsed_pairs:
                    sp_lbl = parse_inline_spans(lbl_raw, default_bold=default_bold_formula)
                    sp_expr = parse_inline_spans(expr_raw, default_bold=default_bold_formula)
                    lines_spans.append(sp_lbl + [InlineSpan(text="\t")] + sp_expr)
            else:
                clean_lines = [self.strip_markup_for_measurement(l) for l in lines]
                line_widths_pt = [
                    self.measure_text_width_pt(doc, cl, font_name, font_size, is_bold=True) * 1.06
                    for cl in clean_lines
                ]
                max_line_w_pt = max(line_widths_pt) if line_widths_pt else 50.0
                for l_txt in lines:
                    lines_spans.append(parse_inline_spans(l_txt, default_bold=default_bold_formula))

            pad_left_pt = cm_to_pt(0.30 if is_explicit_formula else 0.25)
            pad_right_pt = cm_to_pt(0.30 if is_explicit_formula else 0.25)
            pad_v_pt = 3.5 if is_explicit_formula else 2.5
            extra_buffer_pt = cm_to_pt(0.10 if is_explicit_formula else 0.20)
            total_pad_pt = pad_left_pt + pad_right_pt + extra_buffer_pt

            needed_w = max_line_w_pt + total_pad_pt
            box_width_pt = min(printable_width_pt, needed_w)

            num_lines = len(lines)
            inner_gap_dxa = 15 if (is_explicit_formula and num_lines >= 2) else 0
            if is_explicit_formula:
                line_h = font_size * (1.22 if num_lines >= 2 else 1.20)
                gap_pt = (inner_gap_dxa / 10.0) if num_lines >= 2 else 0.0
                box_height_pt = (num_lines * (line_h + gap_pt)) + (2.0 * pad_v_pt) + 1.5
            else:
                box_height_pt = (num_lines * (font_size * 1.25)) + (font_size * 0.40) + 2.0

            sp_before = 8.0 if is_explicit_formula else (4.0 if is_compact else 8.0)
            sp_after = 0.0 if is_explicit_formula else (2.0 if is_compact else 6.0)
            stroke_w = 0.85 if is_explicit_formula else 1.0
            corner_r = 5.5 if is_explicit_formula else None
            ins_col = parse_color_to_rgb_int(getattr(self, "instruction_color", None))
            q_col = parse_color_to_rgb_int(getattr(self, "question_color", None))

            # Fast zero-RPC XML path when lines fit without automatic multi-line wrapping
            if getattr(sel, "is_xml_batch", False) and needed_w <= printable_width_pt:
                sid = getattr(self, "_xml_box_seq", 0) + 1
                self._xml_box_seq = sid
                cleaned_out = [self.clean_box_item(l) for l in lines]
                box_p_xml = build_roundrect_box_para_xml(
                    cleaned_out, box_width_pt, box_height_pt,
                    pad_left_pt, pad_right_pt, font_name, font_size,
                    center_lines=(num_lines == 1),
                    tab_stops_pt=tab_stops_pt,
                    word_wrap=True,
                    keep_with_next=is_adjacent_to_ins,
                    shape_id=sid,
                    lines_spans=lines_spans if use_rich_spans else None,
                    default_bold=default_bold_formula,
                    pad_v_pt=pad_v_pt,
                    space_before_pt=sp_before,
                    space_after_pt=sp_after,
                    stroke_pt=stroke_w,
                    corner_radius_pt=corner_r,
                    inner_line_gap_dxa=inner_gap_dxa,
                    instruction_color_bgr=ins_col,
                    question_color_bgr=q_col,
                )
                if sel.append_block_xml(box_p_xml):
                    sel.ParagraphFormat.SpaceBefore = 0
                    sel.ParagraphFormat.SpaceAfter = 2 if is_compact else 4
                    sel.ParagraphFormat.Alignment = 0
                    self.last_rendered_tag = "BOX"
                    return

            try:
                flush_sel(sel)
                shape = doc.Shapes.AddShape(5, 0, 0, box_width_pt, box_height_pt)
                if corner_r is not None:
                    try:
                        min_dim = max(12.0, min(box_width_pt, box_height_pt))
                        shape.Adjustments[1] = min(0.28, max(0.08, corner_r / min_dim))
                    except Exception:
                        pass
                tf = shape.TextFrame
                tf.MarginTop = pad_v_pt
                tf.MarginBottom = pad_v_pt
                tf.MarginLeft = pad_left_pt
                tf.MarginRight = pad_right_pt
                try:
                    tf.VerticalAnchor = 3  # msoAnchorMiddle (Vertical Center)
                except Exception:
                    pass
                try:
                    tf.WordWrap = -1
                except Exception:
                    pass
                try:
                    tf.AutoSize = False
                except Exception:
                    pass

                try:
                    apf = sel.raw.ParagraphFormat
                    apf.SpaceBefore = sp_before
                    apf.SpaceAfter = sp_after
                    apf.Alignment = 1
                    apf.KeepWithNext = is_adjacent_to_ins
                except Exception:
                    pass
                shape.Fill.Visible = False
                ln_obj = shape.Line
                ln_obj.Weight = stroke_w
                ln_obj.ForeColor.RGB = 0

                tr = tf.TextRange
                tr_font = tr.Font
                self.apply_font_family(tr_font, font_name, font_size)
                tr_font.Bold = 1 if default_bold_formula else 0
                tr_font.Color = 0
                if use_rich_spans:
                    tr.Text = ""
                    tr.Select()
                    raw_sel = sel.raw
                    for l_i, sp_list in enumerate(lines_spans):
                        for sp in sp_list:
                            raw_sel.Font.Name = font_name
                            raw_sel.Font.Size = font_size
                            raw_sel.Font.Bold = 1 if (sp.bold or default_bold_formula) else 0
                            raw_sel.Font.Italic = 1 if sp.italic else 0
                            raw_sel.Font.Underline = 1 if sp.underline else 0
                            try:
                                raw_sel.Font.Subscript = 1 if getattr(sp, "subscript", False) else 0
                                raw_sel.Font.Superscript = 1 if getattr(sp, "superscript", False) else 0
                            except Exception:
                                pass
                            raw_sel.Font.Color = parse_color_to_rgb_int(sp.color) if sp.color else 0
                            raw_sel.TypeText(sp.text)
                        if l_i < len(lines_spans) - 1:
                            raw_sel.TypeParagraph()
                else:
                    tr.Text = "\n".join(self.clean_box_item(l) for l in lines)

                is_single_line = (num_lines == 1)
                tr_pf = tr.ParagraphFormat
                tr_pf.SpaceBefore = inner_gap_dxa / 20.0
                tr_pf.SpaceAfter = inner_gap_dxa / 20.0
                tr_pf.LineSpacingRule = 0
                tr_pf.Alignment = 1 if is_single_line else 0
                if tab_stops_pt and len(tab_stops_pt) > 1:
                    tr_ts = tr_pf.TabStops
                    tr_ts.ClearAll()
                    for t_pt in tab_stops_pt[1:]:
                        tr_ts.Add(Position=t_pt, Alignment=0)

                try:
                    actual_lines = tr.ComputeStatistics(1)
                except Exception:
                    actual_lines = num_lines

                actual_box_height_pt = (actual_lines * (font_size * 1.28 + (inner_gap_dxa / 10.0))) + (2.0 * pad_v_pt) + 3.0
                shape.Height = actual_box_height_pt

                try:
                    shape.ConvertToInlineShape()
                except Exception:
                    pass

            except Exception as e:
                print(f"[ULNRenderer] Warning creating Formula/Callout TextFrame box shape: {e}")

        else:
            # PATHWAY B: WORD BANK / PIPE-SEPARATED CHOICES (OPTIMAL COLUMN & ARRANGEMENT SIZING)
            words = [w.strip() for w in raw_content.split('|') if w.strip()]
            if not words:
                return

            cols, lines_bank, box_width_pt, tab_stops_pt = self.optimize_word_bank_layout(doc, words, printable_width_pt)
            pad_horiz_pt = cm_to_pt(0.20)
            extra_buffer_pt = cm_to_pt(0.25)
            left_offset_pt = max(0.0, (printable_width_pt - box_width_pt) / 2.0)

            num_rows = len(lines_bank)
            box_height_pt = (num_rows * (font_size * 1.25)) + (font_size * 0.40) + 2.0

            # Fast zero-RPC XML path for Word Bank boxes when lines fit without inner wrap
            lines_text_fast = ["\t".join(self.clean_box_item(it) for it in chunk) for chunk in lines_bank]
            fits_no_wrap = (cols > 1) or (box_width_pt < printable_width_pt - 0.5)
            if getattr(sel, "is_xml_batch", False) and fits_no_wrap:
                sid = getattr(self, "_xml_box_seq", 0) + 1
                self._xml_box_seq = sid
                box_p_xml = build_roundrect_box_para_xml(
                    lines_text_fast, box_width_pt, box_height_pt,
                    pad_horiz_pt, pad_horiz_pt, font_name, font_size,
                    center_lines=(cols == 1 and num_rows == 1),
                    tab_stops_pt=tab_stops_pt,
                    word_wrap=(cols == 1),
                    keep_with_next=is_adjacent_to_ins, shape_id=sid,
                )
                if sel.append_block_xml(box_p_xml):
                    sel.ParagraphFormat.SpaceBefore = 0
                    sel.ParagraphFormat.SpaceAfter = 4
                    sel.ParagraphFormat.Alignment = 0
                    self.last_rendered_tag = "BOX"
                    return

            try:
                flush_sel(sel)
                shape = doc.Shapes.AddShape(5, 0, 0, box_width_pt, box_height_pt)
                tf = shape.TextFrame
                tf.MarginTop = 0
                tf.MarginBottom = 0
                tf.MarginLeft = pad_horiz_pt
                tf.MarginRight = pad_horiz_pt
                try:
                    tf.VerticalAnchor = 3  # msoAnchorMiddle (Vertical Center)
                except Exception:
                    pass
                try:
                    tf.WordWrap = -1 if cols == 1 else 0
                except Exception:
                    pass
                try:
                    tf.AutoSize = False
                except Exception:
                    pass

                # Keep anchor spacing matching original p_anchor behavior
                try:
                    apf = sel.raw.ParagraphFormat
                    apf.SpaceBefore = 14.0
                    apf.SpaceAfter = 14.0
                    apf.KeepWithNext = is_adjacent_to_ins
                except Exception:
                    pass
                shape.Fill.Visible = False
                ln_obj = shape.Line
                ln_obj.Weight = 1.0
                ln_obj.ForeColor.RGB = 0

                lines_text = ["\t".join(self.clean_box_item(it) for it in chunk) for chunk in lines_bank]
                tr = tf.TextRange
                tr_font = tr.Font
                self.apply_font_family(tr_font, font_name, font_size)
                tr_font.Bold = 1
                tr_font.Color = 0
                tr.Text = "\n".join(lines_text)

                is_single_item = (cols == 1 and num_rows == 1)
                tr_pf = tr.ParagraphFormat
                tr_pf.SpaceBefore = 0
                tr_pf.SpaceAfter = 0
                tr_pf.LineSpacingRule = 0
                tr_pf.Alignment = 1 if is_single_item else 0
                if tab_stops_pt and len(tab_stops_pt) > 1:
                    tr_ts = tr_pf.TabStops
                    tr_ts.ClearAll()
                    for t_pt in tab_stops_pt[1:]:
                        tr_ts.Add(Position=t_pt, Alignment=0)

                try:
                    actual_lines = tr.ComputeStatistics(1)
                except Exception:
                    actual_lines = num_rows

                actual_box_height_pt = (actual_lines * (font_size * 1.25)) + (font_size * 0.40) + 2.0
                shape.Height = actual_box_height_pt

                try:
                    shape.ConvertToInlineShape()
                except Exception:
                    pass

            except Exception as e:
                print(f"[ULNRenderer] Warning creating Word Bank TextFrame box shape: {e}")

        # Common epilogue
        try:
            flush_sel(sel)
            end_range = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
            end_range.Select()
            invalidate_sel(sel)
            is_compact_ep = bool(getattr(self, "compact", False))
            ep_sp = 4.0 if (is_compact_ep or is_explicit_formula) else 8.0
            sel.ParagraphFormat.LeftIndent = 0
            sel.ParagraphFormat.RightIndent = 0
            sel.ParagraphFormat.Alignment = 1
            sel.ParagraphFormat.SpaceBefore = ep_sp
            sel.ParagraphFormat.SpaceAfter = ep_sp
            sel.TypeParagraph()
            sel.ParagraphFormat.SpaceBefore = 0
            sel.ParagraphFormat.SpaceAfter = 2 if is_compact_ep else 4
            sel.ParagraphFormat.Alignment = 0
        except Exception:
            pass

        self.last_rendered_tag = "BOX"
