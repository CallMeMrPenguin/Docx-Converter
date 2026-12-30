"""
renderers/common/ooxml_builder.py - Flat-OPC WordprocessingML builders for ultra-fast
single-RPC `Range.InsertXML()` insertion into MS Word via pywin32 COM.
"""

import re
from typing import List, Optional, Tuple
from core.models import InlineSpan, ULNTableData
from core.utils import uppercase_preserve_ipa
from renderers.common.units_and_colors import cm_to_pt, parse_color_to_rgb_int

_INLINE_TOKEN_PAT = re.compile(
    r'(\(\s*#?\d+\s*[\.\:\)]*\)|\[\s*#?\d+\s*[\.\:\)]*\]|'
    r'(?:^|(?<=\s))#\s*\d+[\.\:\)\/\-]*(?=\s|$)|'
    r'<(?:blank|BLANK)>|\[(?:blank|BLANK)\])'
)
_PAREN_NUM_PAT = re.compile(r'^\(\s*#?\d+\s*[\.\:\)]*\)$')
_BRACKET_NUM_PAT = re.compile(r'^\[\s*#?\d+\s*[\.\:\)]*\]$')
_HASH_NUM_PAT = re.compile(r'^#\s*\d+[\.\:\)\/\-]*$')
_BLANK_PAT = re.compile(r'^(?:<(?:blank|BLANK)>|\[(?:blank|BLANK)\])$', re.IGNORECASE)
_EXCESS_UNDER_PAT = re.compile(r'^_{30,}$')
_BLANK_ONLY_CELL_PAT = re.compile(r'^\s*(?:_{2,}|<blank>|\[BLANK\])\s*$', re.IGNORECASE)

_WML_HL_MAP = {
    "yellow": "yellow", "yl": "yellow", "y": "yellow",
    "green": "green", "brightgreen": "green", "lime": "green",
    "cyan": "cyan", "turquoise": "cyan", "aqua": "cyan",
    "pink": "magenta", "magenta": "magenta",
    "blue": "blue", "red": "red",
    "darkblue": "darkBlue", "teal": "darkCyan", "darkgreen": "darkGreen",
    "violet": "darkMagenta", "purple": "darkMagenta", "darkred": "darkRed",
    "darkyellow": "darkYellow", "gray": "lightGray", "grey": "lightGray",
    "lightgray": "lightGray", "lightgrey": "lightGray",
    "darkgray": "darkGray", "darkgrey": "darkGray", "black": "black",
}

# Authentic Microsoft Word Bullet Library Wingdings glyph mapping:
# Unicode bullet char -> (Word Symbol Font, Hex Char Code, Optical Scale vs body font)
WINGDINGS_BULLET_MAP = {
    "\u2756": ("Wingdings", "F076", 0.90),  # ❖ 4-diamond cluster
    "\u27a2": ("Wingdings", "F0D8", 0.92),  # ➢ 3D shaded arrowhead
    "\u2713": ("Wingdings", "F0FC", 1.00),  # ✓ crisp slanted checkmark
    "\u2714": ("Wingdings", "F0FC", 1.00),  # ✔ checkmark alias
}
_WINGDINGS_SPLIT_PAT = re.compile(r'([\u2756\u27a2\u2713\u2714])')

_FLAT_OPC_HEAD_PRE_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<?mso-application progid="Word.Document"?>'
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '</Relationships></pkg:xmlData></pkg:part>'
    '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
)
_FLAT_OPC_HEAD_POST_RELS = (
    '</Relationships></pkg:xmlData></pkg:part>'
    '<pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">'
    '<pkg:xmlData><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="3"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading5"><w:name w:val="heading 5"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="4"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading6"><w:name w:val="heading 6"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="5"/></w:pPr></w:style>'
    '</w:styles></pkg:xmlData></pkg:part>'
)
_FLAT_OPC_DOC_OPEN = (
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">'
    '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
    '<w:body>'
)
_FLAT_OPC_HEAD = _FLAT_OPC_HEAD_PRE_RELS + _FLAT_OPC_HEAD_POST_RELS + _FLAT_OPC_DOC_OPEN
_FLAT_OPC_TAIL = '</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>'
_NUM_ID_PAT = re.compile(r'<w:numId\s+w:val="(\d+)"\s*/>')


def xml_esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def pt_to_dxa(pt: float) -> int:
    return int(round(pt * 20.0))


def _bgr_int_to_hex(bgr: Optional[int]) -> str:
    if bgr is None or bgr <= 0:
        return "000000"
    r = bgr & 0xFF
    g = (bgr >> 8) & 0xFF
    b = (bgr >> 16) & 0xFF
    return f"{r:02X}{g:02X}{b:02X}"


def _hl_name(bg: Optional[str]) -> Optional[str]:
    if not bg:
        return None
    k = bg.strip().lower().lstrip("#")
    return _WML_HL_MAP.get(k, "yellow")


def make_run_xml(
    text: str,
    font_name: str,
    font_size_pt: float,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    color_hex: str = "000000",
    highlight: Optional[str] = None,
    subscript: bool = False,
    superscript: bool = False,
) -> str:
    if not text:
        return ""
    sz = int(round(font_size_pt * 2.0))
    fn_e = xml_esc(font_name)
    vert_xml = (
        '<w:vertAlign w:val="subscript"/>' if subscript
        else ('<w:vertAlign w:val="superscript"/>' if superscript else '')
    )
    rpr = [
        f'<w:rFonts w:ascii="{fn_e}" w:hAnsi="{fn_e}" w:cs="{fn_e}"/>',
        '<w:b/><w:bCs/>' if bold else '<w:b w:val="0"/><w:bCs w:val="0"/>',
        '<w:i/><w:iCs/>' if italic else '<w:i w:val="0"/><w:iCs w:val="0"/>',
        '<w:u w:val="single"/>' if underline else '',
        f'<w:color w:val="{color_hex}"/>',
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>',
        f'<w:highlight w:val="{highlight}"/>' if highlight else '',
        vert_xml,
    ]
    if _WINGDINGS_SPLIT_PAT.search(text):
        out_runs: List[str] = []
        for tok in _WINGDINGS_SPLIT_PAT.split(text):
            if not tok:
                continue
            if tok in WINGDINGS_BULLET_MAP:
                sym_font, sym_hex, sym_scale = WINGDINGS_BULLET_MAP[tok]
                sym_sz = max(16, int(round(font_size_pt * sym_scale * 2.0)))
                sym_rpr = (
                    f'<w:color w:val="{color_hex}"/>'
                    f'<w:sz w:val="{sym_sz}"/><w:szCs w:val="{sym_sz}"/>'
                    + (f'<w:highlight w:val="{highlight}"/>' if highlight else '')
                )
                out_runs.append(f'<w:r><w:rPr>{sym_rpr}</w:rPr><w:sym w:font="{sym_font}" w:char="{sym_hex}"/></w:r>')
            else:
                out_runs.append(make_run_xml(
                    tok, font_name, font_size_pt, bold=bold, italic=italic,
                    underline=underline, color_hex=color_hex, highlight=highlight,
                    subscript=subscript, superscript=superscript,
                ))
        return "".join(out_runs)

    inner = []
    segs = text.split("\t")
    for idx, seg in enumerate(segs):
        if idx > 0:
            inner.append("<w:tab/>")
        if seg:
            inner.append(f'<w:t xml:space="preserve">{xml_esc(seg)}</w:t>')
    return f'<w:r><w:rPr>{"".join(rpr)}</w:rPr>{"".join(inner)}</w:r>'


def spans_to_runs_xml(
    spans: List[InlineSpan],
    font_name: str,
    font_size_pt: float,
    default_bold: bool = False,
    default_italic: bool = False,
    default_uppercase: bool = False,
    force_color_bgr: Optional[int] = None,
    instruction_color_bgr: Optional[int] = None,
    question_color_bgr: Optional[int] = None,
    blank_str: str = "___________",
) -> str:
    out: List[str] = []
    q_hex = _bgr_int_to_hex(question_color_bgr)
    for sp in spans:
        txt = sp.text
        if not txt:
            continue
        b = bool(sp.bold or default_bold)
        it = bool(sp.italic or default_italic)
        u = bool(sp.underline)
        up = bool(sp.uppercase or default_uppercase)
        sub = bool(getattr(sp, "subscript", False))
        sup = bool(getattr(sp, "superscript", False))
        if force_color_bgr is not None:
            col_hex = _bgr_int_to_hex(force_color_bgr)
        elif sp.color:
            col_hex = _bgr_int_to_hex(parse_color_to_rgb_int(sp.color))
        elif sp.is_instruction and instruction_color_bgr is not None:
            col_hex = _bgr_int_to_hex(instruction_color_bgr)
        else:
            col_hex = "000000"
        hl = _hl_name(sp.bg_color)
        if _EXCESS_UNDER_PAT.match(txt):
            txt = "_" * 35
        if _INLINE_TOKEN_PAT.search(txt):
            for part in _INLINE_TOKEN_PAT.split(txt):
                if not part:
                    continue
                if _PAREN_NUM_PAT.match(part) or _BRACKET_NUM_PAT.match(part):
                    clean_p = re.sub(r'#|\s', '', part)
                    out.append(make_run_xml(clean_p, font_name, font_size_pt, bold=True, italic=it, underline=u, color_hex=q_hex, highlight=hl, subscript=sub, superscript=sup))
                elif _HASH_NUM_PAT.match(part):
                    clean_n = re.sub(r'^#\s*', '', part)
                    out.append(make_run_xml(clean_n, font_name, font_size_pt, bold=True, italic=it, underline=u, color_hex=q_hex, highlight=hl, subscript=sub, superscript=sup))
                elif _BLANK_PAT.match(part):
                    out.append(make_run_xml(blank_str, font_name, font_size_pt, bold=b, italic=it, underline=u, color_hex=col_hex, highlight=hl))
                else:
                    out.append(make_run_xml(uppercase_preserve_ipa(part) if up else part, font_name, font_size_pt, bold=b, italic=it, underline=u, color_hex=col_hex, highlight=hl, subscript=sub, superscript=sup))
        else:
            out.append(make_run_xml(uppercase_preserve_ipa(txt) if up else txt, font_name, font_size_pt, bold=b, italic=it, underline=u, color_hex=col_hex, highlight=hl, subscript=sub, superscript=sup))
    return "".join(out)


def wrap_flat_opc(body_inner_xml: str, font_name: str = "Times New Roman", font_size_pt: float = 11.0) -> str:
    num_ids = sorted({int(m) for m in _NUM_ID_PAT.findall(body_inner_xml)})
    if not num_ids:
        return f"{_FLAT_OPC_HEAD}{body_inner_xml}{_FLAT_OPC_TAIL}"
    fn_e = xml_esc(font_name)
    sz = int(round(font_size_pt * 2.0))
    # Give each table its own abstractNum (no lvlOverride/startOverride) so Word never restarts
    # auto-numbering to 1 mid-table when deleting rows in vertically merged tables.
    abs_xml = "".join(
        f'<w:abstractNum w:abstractNumId="{nid}">'
        '<w:multiLevelType w:val="singleLevel"/>'
        '<w:lvl w:ilvl="0">'
        '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/>'
        '<w:lvlJc w:val="center"/><w:suff w:val="nothing"/>'
        '<w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr>'
        f'<w:rPr><w:rFonts w:ascii="{fn_e}" w:hAnsi="{fn_e}" w:cs="{fn_e}"/>'
        f'<w:color w:val="000000"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
        '</w:lvl></w:abstractNum>'
        for nid in num_ids
    )
    nums_xml = "".join(
        f'<w:num w:numId="{nid}"><w:abstractNumId w:val="{nid}"/></w:num>'
        for nid in num_ids
    )
    numbering_part = (
        '<pkg:part pkg:name="/word/numbering.xml" '
        'pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml">'
        '<pkg:xmlData><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'{abs_xml}{nums_xml}</w:numbering></pkg:xmlData></pkg:part>'
    )
    rel_num = '<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
    return (
        f"{_FLAT_OPC_HEAD_PRE_RELS}{rel_num}{_FLAT_OPC_HEAD_POST_RELS}"
        f"{numbering_part}{_FLAT_OPC_DOC_OPEN}{body_inner_xml}{_FLAT_OPC_TAIL}"
    )


def _clean_fill_hex(val: Optional[str]) -> str:
    if not val:
        return ""
    h = str(val).strip().lstrip("#").upper()
    return h if re.match(r'^[0-9A-F]{6}$', h) else ""


def build_bordered_table_xml(
    tdata: ULNTableData,
    col_widths_pt: List[float],
    col_alignments: List[int],
    font_name: str,
    font_size_pt: float,
    instruction_color_bgr: Optional[int] = None,
    question_color_bgr: Optional[int] = None,
    border_sz: int = 8,
    pad_v_cm: float = 0.15,
    pad_h_cm: float = 0.20,
    row_height_cm: float = 0.68,
    header_fill: Optional[str] = "ECEFF4",
    line_twips: Optional[int] = None,
    bw_print: bool = False,
    header_font_size_pt: Optional[float] = None,
    autonum_id: Optional[int] = None,
) -> str:
    """Builds exact WordprocessingML matching TableRendererMixin.render_table down to single twips."""
    num_cols = len(col_widths_pt)
    col_dxa = [max(120, pt_to_dxa(w)) for w in col_widths_pt]
    total_dxa = sum(col_dxa)
    pv = pt_to_dxa(cm_to_pt(pad_v_cm))
    pv_sub = max(18, int(round(pv * 0.28)))
    ph = pt_to_dxa(cm_to_pt(pad_h_cm))
    rh = pt_to_dxa(cm_to_pt(row_height_cm)) if row_height_cm and row_height_cm > 0 else 0
    hdr_hex = "" if tdata.borderless else _clean_fill_hex(header_fill)
    line_attr = f' w:line="{line_twips}" w:lineRule="auto"' if line_twips else ''
    has_subrows = any(getattr(r, "is_subrow", False) for r in tdata.rows)
    total_rows = len(tdata.rows)

    outer_sz = 8 if (bw_print or has_subrows) else border_sz
    inner_h_sz = 6 if has_subrows else (4 if bw_print else border_sz)
    inner_v_sz = 4 if (bw_print or has_subrows) else border_sz
    border_col = "1F1F1F" if (bw_print or has_subrows) else "000000"
    inner_h_col = "262626" if has_subrows else ("4A4A4A" if bw_print else "000000")
    inner_v_col = "4A4A4A" if (bw_print or has_subrows) else "000000"

    if tdata.borderless:
        borders_xml = (
            '<w:tblBorders>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
            '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
            '</w:tblBorders>'
        )
    else:
        borders_xml = (
            '<w:tblBorders>'
            f'<w:top w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{border_col}"/>'
            f'<w:left w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{border_col}"/>'
            f'<w:bottom w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{border_col}"/>'
            f'<w:right w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{border_col}"/>'
            f'<w:insideH w:val="single" w:sz="{inner_h_sz}" w:space="0" w:color="{inner_h_col}"/>'
            f'<w:insideV w:val="single" w:sz="{inner_v_sz}" w:space="0" w:color="{inner_v_col}"/>'
            '</w:tblBorders>'
        )

    # Precompute vertical group span sizes for keepNext on small grouped entries (<= 6 rows)
    group_sizes = [1] * total_rows
    if has_subrows:
        i = 0
        while i < total_rows:
            if not getattr(tdata.rows[i], "is_header", False) and not getattr(tdata.rows[i], "is_subrow", False):
                j = i + 1
                while j < total_rows and getattr(tdata.rows[j], "is_subrow", False):
                    j += 1
                sz = j - i
                for k in range(i, j):
                    group_sizes[k] = sz
                i = j
            else:
                i += 1

    grid_xml = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_dxa)
    jc_str_map = {0: "left", 1: "center", 2: "right"}
    align_str_map = {"left": "left", "center": "center", "right": "right"}
    rows_xml: List[str] = []

    fn_e = xml_esc(font_name)
    num_sz_half = int(round(font_size_pt * 2.0))

    is_compact_keep_tbl = (not tdata.borderless) and (not has_subrows) and (2 <= total_rows <= 6)

    for r_idx, row_obj in enumerate(tdata.rows):
        is_sub = bool(getattr(row_obj, "is_subrow", False)) and r_idx > 0
        next_is_sub = (r_idx + 1 < total_rows) and bool(getattr(tdata.rows[r_idx + 1], "is_subrow", False))
        in_family = has_subrows and not row_obj.is_header and (is_sub or next_is_sub)
        tr_hdr = '<w:tblHeader/>' if (r_idx == 0 and row_obj.is_header) else ''
        eff_rh = (min(rh, 240) if in_family else rh) if rh > 0 else 0
        tr_h_xml = f'<w:trHeight w:val="{eff_rh}" w:hRule="atLeast"/>' if eff_rh > 0 else ''
        tr_pr = f'<w:trPr><w:cantSplit/>{tr_h_xml}{tr_hdr}</w:trPr>'
        should_keep_next = (
            (r_idx == 0 and row_obj.is_header and total_rows >= 2)
            or (is_compact_keep_tbl and r_idx < total_rows - 1)
            or (next_is_sub and not row_obj.is_header and group_sizes[r_idx] <= 6)
        )
        keep_next_xml = '<w:keepNext/>' if should_keep_next else ''
        tc_mar_xml = ''
        if in_family:
            ptop = pv_sub if is_sub else pv
            pbot = pv_sub if next_is_sub else pv
            tc_mar_xml = (
                f'<w:tcMar><w:top w:w="{ptop}" w:type="dxa"/><w:left w:w="{ph}" w:type="dxa"/>'
                f'<w:bottom w:w="{pbot}" w:type="dxa"/><w:right w:w="{ph}" w:type="dxa"/></w:tcMar>'
            )
        tcs: List[str] = []
        for c_idx in range(num_cols):
            w_dxa = col_dxa[c_idx]
            is_hdr_cell = False
            vmerge_xml = ''
            tc_borders_xml = ''
            if not tdata.borderless:
                if row_obj.is_header and (bw_print or has_subrows):
                    tc_borders_xml = f'<w:tcBorders><w:bottom w:val="single" w:sz="10" w:space="0" w:color="{border_col}"/></w:tcBorders>'
                elif in_family:
                    if c_idx == 0:
                        if is_sub:
                            vmerge_xml = '<w:vMerge/>'
                        elif next_is_sub:
                            vmerge_xml = '<w:vMerge w:val="restart"/>'
                    else:
                        b_parts = []
                        if is_sub:
                            b_parts.append('<w:top w:val="single" w:sz="2" w:space="0" w:color="C2C2C2"/>')
                        if next_is_sub:
                            b_parts.append('<w:bottom w:val="single" w:sz="2" w:space="0" w:color="C2C2C2"/>')
                        if b_parts:
                            tc_borders_xml = f'<w:tcBorders>{"".join(b_parts)}</w:tcBorders>'

            if autonum_id is not None and c_idx == 0 and not row_obj.is_header:
                if not is_sub:
                    p_xml = (
                        f'<w:p><w:pPr>{keep_next_xml}'
                        f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{autonum_id}"/></w:numPr>'
                        f'<w:spacing w:before="0" w:after="0"{line_attr}/>'
                        '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/>'
                        f'<w:rPr><w:rFonts w:ascii="{fn_e}" w:hAnsi="{fn_e}" w:cs="{fn_e}"/>'
                        f'<w:color w:val="000000"/><w:sz w:val="{num_sz_half}"/><w:szCs w:val="{num_sz_half}"/></w:rPr>'
                        '</w:pPr></w:p>'
                    )
                else:
                    p_xml = f'<w:p><w:pPr>{keep_next_xml}<w:spacing w:before="0" w:after="0"{line_attr}/><w:jc w:val="center"/></w:pPr></w:p>'
                tcs.append(
                    f'<w:tc><w:tcPr><w:tcW w:w="{w_dxa}" w:type="dxa"/>{vmerge_xml}{tc_borders_xml}{tc_mar_xml}<w:vAlign w:val="center"/></w:tcPr>{p_xml}</w:tc>'
                )
                continue

            if c_idx == 0 and is_sub and has_subrows and autonum_id is None:
                jc_val = jc_str_map.get(col_alignments[c_idx], "center")
                runs_xml = ""
            elif c_idx < len(row_obj.cells):
                cell_obj = row_obj.cells[c_idx]
                is_hdr_cell = bool(cell_obj.is_header)
                if cell_obj.align in align_str_map:
                    jc_val = align_str_map[cell_obj.align]
                elif cell_obj.is_header:
                    jc_val = "center"
                else:
                    jc_val = jc_str_map.get(col_alignments[c_idx], "left")
                cell_txt = cell_obj.content.strip()
                eff_sz = header_font_size_pt if (header_font_size_pt and (cell_obj.is_header or row_obj.is_header)) else font_size_pt
                if not cell_txt or _BLANK_ONLY_CELL_PAT.match(cell_txt):
                    runs_xml = ""
                elif cell_obj.spans:
                    runs_xml = spans_to_runs_xml(
                        cell_obj.spans,
                        font_name=font_name,
                        font_size_pt=eff_sz,
                        default_bold=cell_obj.is_header,
                        instruction_color_bgr=instruction_color_bgr,
                        question_color_bgr=question_color_bgr,
                    )
                else:
                    runs_xml = make_run_xml(cell_txt, font_name, eff_sz, bold=cell_obj.is_header)
            else:
                jc_val = jc_str_map.get(col_alignments[c_idx], "left")
                runs_xml = ""
            jc_xml = f'<w:jc w:val="{jc_val}"/>' if jc_val != "left" else ''
            shd_xml = f'<w:shd w:val="clear" w:color="auto" w:fill="{hdr_hex}"/>' if (hdr_hex and (is_hdr_cell or row_obj.is_header)) else ''
            p_xml = f'<w:p><w:pPr>{keep_next_xml}<w:spacing w:before="0" w:after="0"{line_attr}/>{jc_xml}</w:pPr>{runs_xml}</w:p>'
            tcs.append(
                f'<w:tc><w:tcPr><w:tcW w:w="{w_dxa}" w:type="dxa"/>{vmerge_xml}{tc_borders_xml}{shd_xml}{tc_mar_xml}<w:vAlign w:val="center"/></w:tcPr>{p_xml}</w:tc>'
            )
        rows_xml.append(f'<w:tr>{tr_pr}{"".join(tcs)}</w:tr>')

    tbl_xml = (
        '<w:tbl>'
        '<w:tblPr>'
        f'<w:tblW w:w="{total_dxa}" w:type="dxa"/>'
        '<w:jc w:val="center"/>'
        f'{borders_xml}'
        '<w:tblLayout w:type="fixed"/>'
        f'<w:tblCellMar><w:top w:w="{pv}" w:type="dxa"/><w:left w:w="{ph}" w:type="dxa"/>'
        f'<w:bottom w:w="{pv}" w:type="dxa"/><w:right w:w="{ph}" w:type="dxa"/></w:tblCellMar>'
        '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="0"/>'
        '</w:tblPr>'
        f'<w:tblGrid>{grid_xml}</w:tblGrid>'
        f'{"".join(rows_xml)}'
        '</w:tbl>'
    )
    return tbl_xml


def build_bordered_table_flat_opc(*args, **kwargs) -> str:
    return wrap_flat_opc(build_bordered_table_xml(*args, **kwargs))


def build_rich_box_table_xml(
    lines_spans: List[Tuple[int, List[InlineSpan]]],
    box_width_pt: float,
    font_name: str,
    font_size_pt: float,
    allow_break: bool = False,
    instruction_color_bgr: Optional[int] = None,
    question_color_bgr: Optional[int] = None,
    box_fill: Optional[str] = "F7F8FA",
    compact: bool = False,
) -> str:
    """Builds exact 1x1 bordered callout box matching BoxesRendererMixin rich frame pathway.
    Supports level-1 ('- ') and level-2 ('+ ') hanging indents and optional subtle fill shading."""
    w_dxa = max(200, pt_to_dxa(box_width_pt))
    pv = pt_to_dxa(cm_to_pt(0.12 if compact else 0.16))
    ph = pt_to_dxa(cm_to_pt(0.28))
    l1_left = pt_to_dxa(cm_to_pt(0.70))
    l1_hang = pt_to_dxa(cm_to_pt(0.30))
    l2_left = pt_to_dxa(cm_to_pt(1.15))
    l2_hang = pt_to_dxa(cm_to_pt(0.35))
    sp_v = 20
    line_attr = ' w:line="240" w:lineRule="auto"' if compact else ''
    fill_hex = _clean_fill_hex(box_fill)
    shd_xml = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill_hex}"/>' if fill_hex else ''
    ps: List[str] = []
    for bullet_lvl, sp_list in lines_spans:
        lvl = int(bullet_lvl)
        if lvl >= 2:
            ind_xml = f'<w:ind w:left="{l2_left}" w:hanging="{l2_hang}"/>'
        elif lvl == 1:
            ind_xml = f'<w:ind w:left="{l1_left}" w:hanging="{l1_hang}"/>'
        else:
            ind_xml = ''
        runs = spans_to_runs_xml(
            sp_list, font_name, font_size_pt,
            instruction_color_bgr=instruction_color_bgr,
            question_color_bgr=question_color_bgr,
        )
        ps.append(f'<w:p><w:pPr><w:spacing w:before="{sp_v}" w:after="{sp_v}"{line_attr}/>{ind_xml}</w:pPr>{runs}</w:p>')
    tr_pr = '' if allow_break else '<w:trPr><w:cantSplit/></w:trPr>'
    tbl_xml = (
        '<w:tbl><w:tblPr>'
        f'<w:tblW w:w="{w_dxa}" w:type="dxa"/>'
        '<w:jc w:val="center"/>'
        '<w:tblBorders>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '</w:tblBorders>'
        '<w:tblLayout w:type="fixed"/>'
        f'<w:tblCellMar><w:top w:w="{pv}" w:type="dxa"/><w:left w:w="{ph}" w:type="dxa"/>'
        f'<w:bottom w:w="{pv}" w:type="dxa"/><w:right w:w="{ph}" w:type="dxa"/></w:tblCellMar>'
        '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="0"/>'
        '</w:tblPr>'
        f'<w:tblGrid><w:gridCol w:w="{w_dxa}"/></w:tblGrid>'
        f'<w:tr>{tr_pr}<w:tc><w:tcPr><w:tcW w:w="{w_dxa}" w:type="dxa"/>{shd_xml}</w:tcPr>{"".join(ps)}</w:tc></w:tr>'
        '</w:tbl>'
    )
    return tbl_xml


def build_rich_box_table_flat_opc(*args, **kwargs) -> str:
    return wrap_flat_opc(build_rich_box_table_xml(*args, **kwargs))


def build_roundrect_box_para_xml(
    lines_text: List[str],
    box_width_pt: float,
    box_height_pt: float,
    pad_left_pt: float,
    pad_right_pt: float,
    font_name: str,
    font_size_pt: float,
    center_lines: bool = False,
    tab_stops_pt: Optional[List[float]] = None,
    word_wrap: bool = True,
    keep_with_next: bool = False,
    shape_id: int = 1,
    lines_spans: Optional[List[List[InlineSpan]]] = None,
    default_bold: bool = True,
    pad_v_pt: float = 0.0,
    space_before_pt: float = 14.0,
    space_after_pt: float = 14.0,
    stroke_pt: float = 1.0,
    fill_hex: str = "",
    corner_radius_pt: Optional[float] = None,
    inner_line_gap_dxa: int = 0,
    instruction_color_bgr: Optional[int] = None,
    question_color_bgr: Optional[int] = None,
) -> str:
    """Builds a centered paragraph holding an inline 4-rounded-corner Word shape matching
    BoxesRendererMixin's doc.Shapes.AddShape(5, ...).ConvertToInlineShape() with 0 COM calls."""
    tabs_xml = ""
    if tab_stops_pt and len(tab_stops_pt) > 1:
        t_items = "".join(
            f'<w:tab w:val="left" w:pos="{pt_to_dxa(tp)}"/>'
            for tp in tab_stops_pt[1:]
        )
        tabs_xml = f'<w:tabs>{t_items}</w:tabs>'
    jc_inner = '<w:jc w:val="center"/>' if center_lines else ''
    line_rule_val = 264 if inner_line_gap_dxa > 0 else 240
    inner_ps = []
    if lines_spans is not None:
        for sp_list in lines_spans:
            runs_xml = spans_to_runs_xml(
                sp_list,
                font_name=font_name,
                font_size_pt=font_size_pt,
                default_bold=default_bold,
                instruction_color_bgr=instruction_color_bgr,
                question_color_bgr=question_color_bgr,
            )
            inner_ps.append(
                f'<w:p><w:pPr>{tabs_xml}<w:spacing w:before="{inner_line_gap_dxa}" w:after="{inner_line_gap_dxa}" w:line="{line_rule_val}" w:lineRule="auto"/>{jc_inner}</w:pPr>{runs_xml}</w:p>'
            )
    else:
        for lt in lines_text:
            run_xml = make_run_xml(lt, font_name, font_size_pt, bold=default_bold, color_hex="000000")
            inner_ps.append(
                f'<w:p><w:pPr>{tabs_xml}<w:spacing w:before="{inner_line_gap_dxa}" w:after="{inner_line_gap_dxa}" w:line="{line_rule_val}" w:lineRule="auto"/>{jc_inner}</w:pPr>{run_xml}</w:p>'
            )
    num_l = len(lines_spans) if lines_spans is not None else len(lines_text)
    render_h_pt = box_height_pt + (2.0 if num_l >= 3 else 1.0)
    wrap_style = "square" if word_wrap else "none"
    kwn = '<w:keepNext/>' if keep_with_next else ''
    if corner_radius_pt is not None and corner_radius_pt > 0:
        min_dim = max(12.0, min(box_width_pt, render_h_pt))
        arc_frac = min(0.28, max(0.08, corner_radius_pt / min_dim))
        arcsize_attr = f'{int(round(arc_frac * 65536))}f'
    else:
        arcsize_attr = "10923f"
    clean_fill = _clean_fill_hex(fill_hex)
    fill_attr = f'filled="t" fillcolor="#{clean_fill}"' if clean_fill else 'filled="f"'
    sb_dxa = pt_to_dxa(space_before_pt)
    sa_dxa = pt_to_dxa(space_after_pt)
    pict_xml = (
        '<w:r><w:pict>'
        f'<v:roundrect id="ULN_RoundBox_{shape_id}" '
        f'style="width:{box_width_pt:.2f}pt;height:{render_h_pt:.2f}pt;visibility:visible;'
        f'mso-wrap-style:{wrap_style};v-text-anchor:middle" '
        f'arcsize="{arcsize_attr}" {fill_attr} stroked="t" strokecolor="#000000" strokeweight="{stroke_pt:.2f}pt">'
        f'<v:textbox style="mso-fit-shape-to-text:f" inset="{pad_left_pt:.2f}pt,{pad_v_pt:.2f}pt,{pad_right_pt:.2f}pt,{pad_v_pt:.2f}pt">'
        f'<w:txbxContent>{"".join(inner_ps)}</w:txbxContent>'
        '</v:textbox></v:roundrect>'
        '</w:pict></w:r>'
    )
    return (
        f'<w:p><w:pPr>{kwn}<w:spacing w:before="{sb_dxa}" w:after="{sa_dxa}"/><w:jc w:val="center"/></w:pPr>'
        f'{pict_xml}</w:p>'
    )


def build_hr_para_xml(
    space_before_pt: float = 4.0,
    space_after_pt: float = 4.0,
    color_hex: str = "BFBFBF",
    sz: int = 6,
    page_break_before: bool = False,
) -> str:
    """Builds a subtle full-width horizontal divider paragraph via bottom border (zero extra blank height)."""
    sb = pt_to_dxa(space_before_pt)
    sa = pt_to_dxa(space_after_pt)
    pb = '<w:pageBreakBefore/>' if page_break_before else ''
    col = _clean_fill_hex(color_hex) or "BFBFBF"
    return (
        f'<w:p><w:pPr>{pb}'
        f'<w:pBdr><w:bottom w:val="single" w:sz="{sz}" w:space="1" w:color="{col}"/></w:pBdr>'
        f'<w:spacing w:before="{sb}" w:after="{sa}" w:line="40" w:lineRule="exact"/>'
        '</w:pPr></w:p>'
    )


def build_banner_para_xml(
    spans: List[InlineSpan],
    font_name: str,
    font_size_pt: float,
    fill_hex: str = "F2F2F2",
    border_hex: str = "222222",
    space_before_pt: float = 8.0,
    space_after_pt: float = 4.0,
    keep_with_next: bool = True,
    page_break_before: bool = False,
    align: str = "left",
    instruction_color_bgr: Optional[int] = None,
    question_color_bgr: Optional[int] = None,
) -> str:
    """Builds a crisp left-accent tinted section/exercise banner paragraph (print-safe in B&W and color)."""
    sb = pt_to_dxa(space_before_pt)
    sa = pt_to_dxa(space_after_pt)
    kwn = '<w:keepNext/>' if keep_with_next else ''
    pb = '<w:pageBreakBefore/>' if page_break_before else ''
    f_hex = _clean_fill_hex(fill_hex) or "F2F2F2"
    b_hex = _clean_fill_hex(border_hex) or "222222"
    jc_map = {"left": "", "center": '<w:jc w:val="center"/>', "right": '<w:jc w:val="right"/>', "justify": '<w:jc w:val="both"/>'}
    jc_xml = jc_map.get((align or "left").lower(), "")
    runs = spans_to_runs_xml(
        spans,
        font_name=font_name,
        font_size_pt=font_size_pt,
        default_bold=True,
        instruction_color_bgr=instruction_color_bgr,
        question_color_bgr=question_color_bgr,
    )
    return (
        f'<w:p><w:pPr>{kwn}{pb}'
        f'<w:pBdr>'
        f'<w:left w:val="single" w:sz="24" w:space="6" w:color="{b_hex}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="3" w:color="E0E0E0"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="3" w:color="E0E0E0"/>'
        f'</w:pBdr>'
        f'<w:shd w:val="clear" w:color="auto" w:fill="{f_hex}"/>'
        f'<w:spacing w:before="{sb}" w:after="{sa}" w:line="240" w:lineRule="auto"/>'
        f'<w:ind w:left="140"/>{jc_xml}'
        f'</w:pPr>{runs}</w:p>'
    )


def build_section_h2_xml(
    spans: List[InlineSpan],
    font_name: str,
    font_size_pt: float,
    space_before_pt: float = 10.0,
    space_after_pt: float = 4.0,
    page_break_before: bool = False,
    border_hex: str = "404040",
) -> str:
    """Builds a Heading 2 section header with a crisp subtle bottom rule (PHẦN / PART dividers)."""
    sb = pt_to_dxa(space_before_pt)
    sa = pt_to_dxa(space_after_pt)
    pb = '<w:pageBreakBefore/>' if page_break_before else ''
    b_hex = _clean_fill_hex(border_hex) or "404040"
    runs = spans_to_runs_xml(
        spans,
        font_name=font_name,
        font_size_pt=font_size_pt,
        default_bold=True,
        default_uppercase=True,
        force_color_bgr=0,
    )
    return (
        f'<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:keepNext/>{pb}'
        f'<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="2" w:color="{b_hex}"/></w:pBdr>'
        f'<w:spacing w:before="{sb}" w:after="{sa}" w:line="240" w:lineRule="auto"/>'
        f'</w:pPr>{runs}</w:p>'
    )
