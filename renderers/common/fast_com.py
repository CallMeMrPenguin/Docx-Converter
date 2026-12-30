"""
renderers/common/fast_com.py - High-speed proxy layer for pywin32 MS Word Selection COM.

Two transparent modes, both preserving exact MS Word formatting:
  1. Cached COM mode (`xml_batch=False`, used for live visible Word typing):
     - Reuses live `Font`, `ParagraphFormat`, and `TabStops` COM proxies (eliminating thousands of
       out-of-process QueryInterface RPC calls).
     - Skips redundant identical property writes and identical TabStops ClearAll/Add sequences.
     - Coalesces adjacent TypeText() calls sharing identical font state.
     - Skips dead `sel.Range.ListFormat.RemoveNumbers()` when no Word list is active.
  2. Flat-OPC XML Batch mode (`xml_batch=True`, used for background / hidden builds):
     - Accumulates consecutive paragraphs (`<w:p>`) and tables (`<w:tbl>`) completely in memory
       with ZERO cross-process COM calls (~0.001 ms per paragraph).
     - Automatically flushes the entire buffered batch via a single `raw_sel.InsertXML(flat_opc)`
       call whenever an image, floating shape, `Range` read, or `Information()` query occurs.
"""

from typing import Any, Dict, List, Optional, Tuple
from renderers.common.ooxml_builder import (
    make_run_xml, pt_to_dxa, wrap_flat_opc, _bgr_int_to_hex, _hl_name,
    WINGDINGS_BULLET_MAP, _WINGDINGS_SPLIT_PAT,
)

_BOOL_FONT_PROPS = frozenset({"Bold", "Italic", "Underline", "Subscript", "Superscript"})
_FLOAT_FONT_PROPS = frozenset({"Size"})
_TRACKED_FONT_PROPS = frozenset({
    "Name", "NameAscii", "NameOther", "NameBi",
    "Size", "Bold", "Italic", "Underline", "Subscript", "Superscript", "Color",
})

_BOOL_PF_PROPS = frozenset({"KeepTogether", "KeepWithNext", "PageBreakBefore"})
_FLOAT_PF_PROPS = frozenset({
    "LeftIndent", "RightIndent", "FirstLineIndent",
    "SpaceBefore", "SpaceAfter", "LineSpacing",
})
_TRACKED_PF_PROPS = frozenset({
    "LeftIndent", "RightIndent", "FirstLineIndent",
    "SpaceBefore", "SpaceAfter", "LineSpacing", "LineSpacingRule",
    "Alignment", "KeepTogether", "KeepWithNext", "PageBreakBefore",
})

_ALIGN_MAP = {0: "", 1: "center", 2: "right", 3: "both"}
_TAB_ALIGN_MAP = {0: "left", 1: "center", 2: "right", 3: "decimal", 4: "bar"}
_TAB_LEADER_MAP = {0: "", 1: "dot", 2: "hyphen", 3: "underscore", 4: "heavy", 5: "middleDot"}

_STYLE_NAME_TO_ID = {
    "normal": "",
    "heading 1": "Heading1",
    "heading 2": "Heading2",
    "heading 3": "Heading3",
    "heading 4": "Heading4",
    "heading 5": "Heading5",
    "heading 6": "Heading6",
}


def _norm_font_val(name: str, val: Any) -> Any:
    if name in _BOOL_FONT_PROPS:
        if isinstance(val, bool):
            return 1 if val else 0
        if isinstance(val, int):
            return 0 if val == 0 else (1 if val in (1, -1) else val)
    elif name in _FLOAT_FONT_PROPS and isinstance(val, (int, float)):
        return round(float(val), 2)
    return val


def _norm_pf_val(name: str, val: Any) -> Any:
    if name in _BOOL_PF_PROPS:
        return bool(val)
    elif name in _FLOAT_PF_PROPS and isinstance(val, (int, float)):
        return round(float(val), 2)
    return val


def _resolve_style_id(style_obj: Any, style_id_lookup: Dict[int, str]) -> Optional[str]:
    if isinstance(style_obj, str):
        return _STYLE_NAME_TO_ID.get(style_obj.strip().lower())
    sid = style_id_lookup.get(id(style_obj))
    if sid is not None:
        return sid
    try:
        nm = str(style_obj.NameLocal).strip().lower()
        return _STYLE_NAME_TO_ID.get(nm)
    except Exception:
        return None


def _build_ppr_xml(pf_state: Dict[str, Any], tabs: Tuple[Tuple[float, int, int], ...], style_id: str) -> str:
    parts: List[str] = []
    if style_id:
        parts.append(f'<w:pStyle w:val="{style_id}"/>')
    if pf_state.get("KeepWithNext"):
        parts.append('<w:keepNext/>')
    if pf_state.get("KeepTogether"):
        parts.append('<w:keepLines/>')
    if pf_state.get("PageBreakBefore"):
        parts.append('<w:pageBreakBefore/>')
    if tabs:
        t_xml = []
        for pos, al, ldr in tabs:
            av = _TAB_ALIGN_MAP.get(al, "left")
            lv = _TAB_LEADER_MAP.get(ldr, "")
            l_attr = f' w:leader="{lv}"' if lv else ''
            t_xml.append(f'<w:tab w:val="{av}"{l_attr} w:pos="{pt_to_dxa(pos)}"/>')
        parts.append(f'<w:tabs>{"".join(t_xml)}</w:tabs>')

    sb = pf_state.get("SpaceBefore")
    sa = pf_state.get("SpaceAfter")
    ls = pf_state.get("LineSpacing")
    lsr = pf_state.get("LineSpacingRule")
    sp_attrs = []
    if sb is not None and sb != 0:
        sp_attrs.append(f'w:before="{pt_to_dxa(sb)}"')
    elif sb == 0:
        sp_attrs.append('w:before="0"')
    if sa is not None and sa != 0:
        sp_attrs.append(f'w:after="{pt_to_dxa(sa)}"')
    elif sa == 0:
        sp_attrs.append('w:after="0"')
    if ls is not None and ls > 0:
        rule = "auto"
        if lsr == 3:
            rule = "atLeast"
        elif lsr == 4:
            rule = "exact"
        sp_attrs.append(f'w:line="{pt_to_dxa(ls)}" w:lineRule="{rule}"')
    elif lsr == 1:
        sp_attrs.append('w:line="360" w:lineRule="auto"')
    elif lsr == 2:
        sp_attrs.append('w:line="480" w:lineRule="auto"')
    if sp_attrs:
        parts.append(f'<w:spacing {" ".join(sp_attrs)}/>')

    li = pf_state.get("LeftIndent", 0.0) or 0.0
    ri = pf_state.get("RightIndent", 0.0) or 0.0
    fi = pf_state.get("FirstLineIndent", 0.0) or 0.0
    ind_attrs = []
    if abs(li) > 0.01:
        ind_attrs.append(f'w:left="{pt_to_dxa(li)}"')
    if abs(ri) > 0.01:
        ind_attrs.append(f'w:right="{pt_to_dxa(ri)}"')
    if fi > 0.01:
        ind_attrs.append(f'w:firstLine="{pt_to_dxa(fi)}"')
    elif fi < -0.01:
        ind_attrs.append(f'w:hanging="{pt_to_dxa(abs(fi))}"')
    if ind_attrs:
        parts.append(f'<w:ind {" ".join(ind_attrs)}/>')

    al_val = _ALIGN_MAP.get(pf_state.get("Alignment", 0), "")
    if al_val:
        parts.append(f'<w:jc w:val="{al_val}"/>')

    return f'<w:pPr>{"".join(parts)}</w:pPr>' if parts else ''


class _NoOpListFormat:
    __slots__ = ("_sel",)

    def __init__(self, sel_proxy: "FastSelectionProxy"):
        self._sel = sel_proxy

    def RemoveNumbers(self, *args, **kwargs):
        if self._sel._has_list_formatting:
            self._sel.flush_all()
            self._sel._raw.Range.ListFormat.RemoveNumbers(*args, **kwargs)
            self._sel._pf.invalidate_com()

    def ApplyNumberDefault(self, *args, **kwargs):
        self._sel.flush_all()
        self._sel._has_list_formatting = True
        self._sel._raw.Range.ListFormat.ApplyNumberDefault(*args, **kwargs)
        self._sel.invalidate()

    def ApplyListTemplate(self, *args, **kwargs):
        self._sel.flush_all()
        self._sel._has_list_formatting = True
        self._sel._raw.Range.ListFormat.ApplyListTemplate(*args, **kwargs)
        self._sel.invalidate()

    def __getattr__(self, item: str):
        self._sel.flush_all()
        return getattr(self._sel._raw.Range.ListFormat, item)


class _FastRangeProxy:
    """Delays raw `sel.Range` COM fetch unless something other than no-op ListFormat is accessed."""
    __slots__ = ("_sel", "_raw_rng")

    def __init__(self, sel_proxy: "FastSelectionProxy"):
        self._sel = sel_proxy
        self._raw_rng = None

    @property
    def ListFormat(self):
        if not self._sel._has_list_formatting:
            return self._sel._noop_list_fmt
        self._sel.flush_all()
        return self._sel._raw.Range.ListFormat

    def _ensure_raw(self):
        if self._raw_rng is None:
            self._sel.flush_all()
            self._raw_rng = self._sel._raw.Range
        return self._raw_rng

    @property
    def _oleobj_(self):
        return self._ensure_raw()._oleobj_

    def __getattr__(self, item: str):
        return getattr(self._ensure_raw(), item)

    def __setattr__(self, key: str, value: Any):
        if key in ("_sel", "_raw_rng"):
            object.__setattr__(self, key, value)
        else:
            setattr(self._ensure_raw(), key, value)


class FastTabStopsProxy:
    __slots__ = ("_raw_pf", "_raw_ts", "_sel", "_applied", "_pending", "_dirty", "_xml_tabs")

    def __init__(self, raw_pf, sel_proxy: "FastSelectionProxy"):
        self._raw_pf = raw_pf
        self._raw_ts = None
        self._sel = sel_proxy
        self._applied: Optional[Tuple[Tuple[float, int, int], ...]] = None
        self._pending: Optional[List[Tuple[float, int, int]]] = None
        self._dirty: bool = False
        self._xml_tabs: List[Tuple[float, int, int]] = []

    def _ts(self):
        if self._raw_ts is None:
            self._raw_ts = self._raw_pf.TabStops
        return self._raw_ts

    def invalidate_com(self):
        self._applied = None
        self._pending = None
        self._dirty = False

    def invalidate(self):
        self.invalidate_com()
        self._xml_tabs = []

    def ClearAll(self):
        if self._sel._xml_batch:
            self._xml_tabs = []
            if self._sel._on_partial_com_line:
                self._ts().ClearAll()
                self._applied = ()
            return
        self._pending = []
        self._dirty = True

    def Add(self, Position: float, Alignment: int = 0, Leader: int = 0):
        item = (round(float(Position), 2), int(Alignment), int(Leader))
        if self._sel._xml_batch:
            self._xml_tabs.append(item)
            if self._sel._on_partial_com_line:
                if Leader:
                    self._ts().Add(Position=Position, Alignment=Alignment, Leader=Leader)
                else:
                    self._ts().Add(Position=Position, Alignment=Alignment)
                self._applied = tuple(self._xml_tabs)
            return
        if self._dirty and self._pending is not None:
            self._pending.append(item)
        else:
            self._sel.flush_text()
            self._ts().Add(Position=Position, Alignment=Alignment, Leader=Leader)
            if self._applied is not None:
                self._applied = self._applied + (item,)

    def flush(self):
        if self._sel._xml_batch or not self._dirty:
            return
        target = tuple(self._pending or ())
        self._dirty = False
        self._pending = None
        if self._applied is not None and target == self._applied:
            return
        ts = self._ts()
        ts.ClearAll()
        for pos, align, leader in target:
            if leader:
                ts.Add(Position=pos, Alignment=align, Leader=leader)
            else:
                ts.Add(Position=pos, Alignment=align)
        self._applied = target

    def apply_xml_tabs_to_com(self):
        target = tuple(self._xml_tabs)
        if not target and self._applied == ():
            return
        ts = self._ts()
        ts.ClearAll()
        for pos, align, leader in target:
            if leader:
                ts.Add(Position=pos, Alignment=align, Leader=leader)
            else:
                ts.Add(Position=pos, Alignment=align)
        self._applied = target

    def __getattr__(self, item: str):
        self._sel.flush_all()
        self.flush()
        return getattr(self._ts(), item)


class FastFontProxy:
    __slots__ = ("_raw", "_sel", "_cache", "_vstate")

    def __init__(self, raw_font, sel_proxy: "FastSelectionProxy", def_name: str, def_size: float):
        object.__setattr__(self, "_raw", raw_font)
        object.__setattr__(self, "_sel", sel_proxy)
        object.__setattr__(self, "_cache", {})
        object.__setattr__(self, "_vstate", {
            "Name": def_name, "Size": round(float(def_size), 2),
            "Bold": 0, "Italic": 0, "Underline": 0, "Subscript": 0, "Superscript": 0,
            "Color": 0, "Highlight": None,
        })

    def invalidate_com(self):
        self._cache.clear()

    def reset_vstate(self, def_name: str, def_size: float):
        vs = self._vstate
        vs["Name"] = def_name
        vs["Size"] = round(float(def_size), 2)
        vs["Bold"] = 0
        vs["Italic"] = 0
        vs["Underline"] = 0
        vs["Subscript"] = 0
        vs["Superscript"] = 0
        vs["Color"] = 0
        vs["Highlight"] = None

    def invalidate(self):
        self._cache.clear()
        self.reset_vstate(self._sel._def_font_name, self._sel._def_font_size)

    def __setattr__(self, key: str, value: Any):
        if key in _TRACKED_FONT_PROPS:
            norm = _norm_font_val(key, value)
            if self._sel._xml_batch:
                if key in ("Name", "NameAscii", "NameOther", "NameBi"):
                    self._vstate["Name"] = norm
                else:
                    self._vstate[key] = norm
                return
            cache = self._cache
            if key in cache and cache[key] == norm:
                return
            self._sel.flush_text()
            setattr(self._raw, key, value)
            cache[key] = norm
        elif key == "_xml_highlight":
            self._vstate["Highlight"] = _hl_name(value) if value else None
        elif key == "ColorIndex" and self._sel._xml_batch and value == 0:
            self._vstate["Color"] = 0
        else:
            self._sel.flush_all()
            setattr(self._raw, key, value)
            if key == "ColorIndex":
                self._cache.pop("Color", None)
                self._vstate["Color"] = 0

    def __getattr__(self, item: str):
        if self._sel._xml_batch and item in self._vstate:
            return self._vstate[item]
        if item in _TRACKED_FONT_PROPS and item in self._cache:
            return self._cache[item]
        return getattr(self._raw, item)


class FastParaFmtProxy:
    __slots__ = ("_raw", "_sel", "_cache", "_vstate", "_tabs")

    def __init__(self, raw_pf, sel_proxy: "FastSelectionProxy"):
        object.__setattr__(self, "_raw", raw_pf)
        object.__setattr__(self, "_sel", sel_proxy)
        object.__setattr__(self, "_cache", {})
        object.__setattr__(self, "_vstate", {})
        object.__setattr__(self, "_tabs", FastTabStopsProxy(raw_pf, sel_proxy))

    @property
    def TabStops(self) -> FastTabStopsProxy:
        return self._tabs

    def invalidate_com(self):
        self._cache.clear()
        self._tabs.invalidate_com()

    def invalidate(self):
        self._cache.clear()
        self._vstate.clear()
        self._tabs.invalidate()

    def apply_vstate_to_com(self):
        raw = self._raw
        for k, v in self._vstate.items():
            if k == "LineSpacingRule" and "LineSpacing" in self._vstate:
                continue
            try:
                setattr(raw, k, v)
                self._cache[k] = v
            except Exception:
                pass
        self._tabs.apply_xml_tabs_to_com()

    def __setattr__(self, key: str, value: Any):
        if key in _TRACKED_PF_PROPS:
            norm = _norm_pf_val(key, value)
            if self._sel._xml_batch:
                vs = self._vstate
                vs[key] = norm
                if key == "LineSpacing":
                    vs.pop("LineSpacingRule", None)
                elif key == "LineSpacingRule":
                    vs.pop("LineSpacing", None)
                return
            cache = self._cache
            if key in cache and cache[key] == norm:
                return
            setattr(self._raw, key, value)
            cache[key] = norm
            if key == "LineSpacing":
                cache.pop("LineSpacingRule", None)
            elif key == "LineSpacingRule":
                cache.pop("LineSpacing", None)
        else:
            self._sel.flush_all()
            setattr(self._raw, key, value)

    def __getattr__(self, item: str):
        if self._sel._xml_batch and item in self._vstate:
            return self._vstate[item]
        if item in _TRACKED_PF_PROPS and item in self._cache:
            return self._cache[item]
        return getattr(self._raw, item)


class FastSelectionProxy:
    """Drop-in cached / XML-batched wrapper around word.Selection."""
    __slots__ = (
        "_raw", "_doc", "_font", "_pf", "_text_buf", "_has_list_formatting",
        "_after_heading", "_noop_list_fmt",
        "_xml_batch", "_def_font_name", "_def_font_size",
        "_xml_blocks", "_cur_runs", "_cur_style_id", "_style_id_lookup",
        "_on_partial_com_line",
    )

    def __init__(
        self,
        raw_sel,
        doc=None,
        xml_batch: bool = False,
        font_name: str = "Times New Roman",
        font_size: float = 12.0,
        styles_cache: Optional[Dict[str, Any]] = None,
    ):
        object.__setattr__(self, "_raw", raw_sel)
        object.__setattr__(self, "_doc", doc)
        object.__setattr__(self, "_text_buf", [])
        object.__setattr__(self, "_has_list_formatting", False)
        object.__setattr__(self, "_after_heading", False)
        object.__setattr__(self, "_xml_batch", bool(xml_batch and doc is not None))
        object.__setattr__(self, "_def_font_name", font_name)
        object.__setattr__(self, "_def_font_size", float(font_size))
        object.__setattr__(self, "_xml_blocks", [])
        object.__setattr__(self, "_cur_runs", [])
        object.__setattr__(self, "_cur_style_id", "")
        object.__setattr__(self, "_on_partial_com_line", False)
        lookup: Dict[int, str] = {}
        if styles_cache:
            for k, obj in styles_cache.items():
                sid = _STYLE_NAME_TO_ID.get(k.strip().lower())
                if sid is not None:
                    lookup[id(obj)] = sid
        object.__setattr__(self, "_style_id_lookup", lookup)
        object.__setattr__(self, "_font", FastFontProxy(raw_sel.Font, self, font_name, font_size))
        object.__setattr__(self, "_pf", FastParaFmtProxy(raw_sel.ParagraphFormat, self))
        object.__setattr__(self, "_noop_list_fmt", _NoOpListFormat(self))

    @property
    def is_xml_batch(self) -> bool:
        return self._xml_batch

    @property
    def Font(self) -> FastFontProxy:
        return self._font

    @property
    def ParagraphFormat(self) -> FastParaFmtProxy:
        return self._pf

    @property
    def Range(self) -> _FastRangeProxy:
        return _FastRangeProxy(self)

    @property
    def InlineShapes(self):
        self.flush_all(keep_cursor_on_partial=True)
        self._font.invalidate_com()
        object.__setattr__(self, "_on_partial_com_line", True)
        return self._raw.InlineShapes

    @property
    def raw(self):
        self.flush_all()
        return self._raw

    def append_block_xml(self, block_xml: str) -> bool:
        """Directly queues a complete <w:tbl> or <w:p> inside the in-memory Flat-OPC batch."""
        if not self._xml_batch or self._on_partial_com_line or self._cur_runs:
            return False
        self._xml_blocks.append(block_xml)
        self._pf._vstate.clear()
        self._pf._tabs._xml_tabs = []
        self._font.reset_vstate(self._def_font_name, self._def_font_size)
        object.__setattr__(self, "_cur_style_id", "")
        object.__setattr__(self, "_after_heading", False)
        return True

    def _emit_com_text_with_symbols(self, raw, txt: str, base_sz: float):
        if not _WINGDINGS_SPLIT_PAT.search(txt):
            raw.TypeText(txt)
            return
        rf = raw.Font
        for tok in _WINGDINGS_SPLIT_PAT.split(txt):
            if not tok:
                continue
            if tok in WINGDINGS_BULLET_MAP:
                sym_font, sym_hex, sym_scale = WINGDINGS_BULLET_MAP[tok]
                old_sz = base_sz
                try:
                    rf.Size = round(base_sz * sym_scale * 2.0) / 2.0
                    raw.InsertSymbol(CharacterNumber=int(sym_hex, 16), Font=sym_font, Unicode=True)
                except Exception:
                    raw.TypeText(tok)
                finally:
                    try:
                        rf.Size = old_sz
                    except Exception:
                        pass
            else:
                raw.TypeText(tok)

    def flush_text(self):
        buf = self._text_buf
        if buf:
            txt = "".join(buf)
            buf.clear()
            if txt:
                cur_sz = float(self._font._vstate.get("Size", self._def_font_size))
                self._emit_com_text_with_symbols(self._raw, txt, cur_sz)

    def _replay_runs_to_com(self, runs: List[Tuple[str, str, float, int, int, int, int, int, int, Optional[str]]]):
        raw = self._raw
        rf = raw.Font
        prev = None
        for txt, fn, sz, b, it, u, sub, sup, col, hl in runs:
            key = (fn, sz, b, it, u, sub, sup, col)
            if key != prev:
                if prev is None or prev[0] != fn:
                    rf.Name = fn
                if prev is None or prev[1] != sz:
                    rf.Size = sz
                if prev is None or prev[2] != b:
                    rf.Bold = b
                if prev is None or prev[3] != it:
                    rf.Italic = it
                if prev is None or prev[4] != u:
                    rf.Underline = u
                if prev is None or prev[5] != sub:
                    rf.Subscript = sub
                if prev is None or prev[6] != sup:
                    rf.Superscript = sup
                if prev is None or prev[7] != col:
                    rf.Color = col
                prev = key
            self._emit_com_text_with_symbols(raw, txt, sz)
        self._font.invalidate_com()

    def flush_all(self, keep_cursor_on_partial: bool = False):
        if self._xml_batch:
            blocks = self._xml_blocks
            cur_runs = self._cur_runs
            if blocks:
                # Emit trailing empty paragraph carrying active tab/indent state so cursor matches direct COM exactly
                tail_ppr = _build_ppr_xml(self._pf._vstate, tuple(self._pf._tabs._xml_tabs), "")
                opc = wrap_flat_opc(
                    "".join(blocks) + f"<w:p>{tail_ppr}</w:p>",
                    font_name=self._def_font_name,
                    font_size_pt=self._def_font_size,
                )
                blocks.clear()
                self._raw.InsertXML(opc)
                try:
                    self._raw.EndKey(Unit=6)  # wdStory = 6 (1 COM RPC instead of 3!)
                except Exception:
                    end_pos = max(0, int(self._doc.Content.End) - 1)
                    self._doc.Range(end_pos, end_pos).Select()
                self._font.invalidate_com()
                self._pf.invalidate_com()
                object.__setattr__(self, "_on_partial_com_line", False)
            if cur_runs:
                saved = list(cur_runs)
                cur_runs.clear()
                if not self._on_partial_com_line:
                    self._pf.apply_vstate_to_com()
                self._replay_runs_to_com(saved)
                object.__setattr__(self, "_on_partial_com_line", True)
            elif keep_cursor_on_partial and not self._on_partial_com_line:
                self._pf.apply_vstate_to_com()
            return

        self._pf._tabs.flush()
        self.flush_text()

    def invalidate(self):
        """Call after external cursor jumps (e.g. rng.Select(), tbl.Select(), doc.Tables.Add())."""
        self._text_buf.clear()
        self._cur_runs.clear()
        self._xml_blocks.clear()
        object.__setattr__(self, "_cur_style_id", "")
        object.__setattr__(self, "_after_heading", False)
        object.__setattr__(self, "_on_partial_com_line", False)
        self._font.invalidate()
        self._pf.invalidate()

    def TypeText(self, text: str):
        if not text:
            return
        if self._xml_batch:
            vs = self._font._vstate
            item = (
                text,
                vs["Name"],
                vs["Size"],
                vs["Bold"],
                vs["Italic"],
                vs["Underline"],
                vs["Subscript"],
                vs["Superscript"],
                vs["Color"],
                vs["Highlight"],
            )
            if self._on_partial_com_line:
                # Currently mid-paragraph after an inline picture -> write directly to COM
                self._replay_runs_to_com([item])
                return
            cr = self._cur_runs
            if cr and cr[-1][1:] == item[1:]:
                prev = cr[-1]
                cr[-1] = (prev[0] + text,) + prev[1:]
            else:
                cr.append(item)
            return

        if self._pf._tabs._dirty:
            self._pf._tabs.flush()
        self._text_buf.append(text)

    def TypeParagraph(self):
        if self._xml_batch:
            if self._on_partial_com_line:
                self._raw.TypeParagraph()
                object.__setattr__(self, "_on_partial_com_line", False)
                if self._after_heading:
                    object.__setattr__(self, "_after_heading", False)
                    object.__setattr__(self, "_cur_style_id", "")
                    self._font.reset_vstate(self._def_font_name, self._def_font_size)
                    self._pf._vstate.clear()
                    self._pf._tabs._xml_tabs = []
                self._font.invalidate_com()
                self._pf.invalidate_com()
                return
            ppr = _build_ppr_xml(self._pf._vstate, tuple(self._pf._tabs._xml_tabs), self._cur_style_id)
            runs_xml = "".join(
                make_run_xml(
                    txt, fn, sz,
                    bold=bool(b), italic=bool(it), underline=bool(u),
                    color_hex=_bgr_int_to_hex(col), highlight=hl,
                    subscript=bool(sub), superscript=bool(sup),
                )
                for txt, fn, sz, b, it, u, sub, sup, col, hl in self._cur_runs
            )
            self._cur_runs.clear()
            self._xml_blocks.append(f'<w:p>{ppr}{runs_xml}</w:p>')
            if self._after_heading:
                object.__setattr__(self, "_after_heading", False)
                object.__setattr__(self, "_cur_style_id", "")
                self._font.reset_vstate(self._def_font_name, self._def_font_size)
                self._pf._vstate.clear()
                self._pf._tabs._xml_tabs = []
            return

        self._pf._tabs.flush()
        buf = self._text_buf
        if buf:
            txt = "".join(buf)
            buf.clear()
            if txt:
                self._raw.TypeText(txt)
        self._raw.TypeParagraph()
        if self._after_heading:
            object.__setattr__(self, "_after_heading", False)
            self._font.invalidate()
            self._pf.invalidate()

    def Collapse(self, *args, **kwargs):
        self.flush_all()
        res = self._raw.Collapse(*args, **kwargs)
        self.invalidate()
        return res

    def Information(self, code: int):
        self.flush_all()
        return self._raw.Information(code)

    def __setattr__(self, key: str, value: Any):
        if key == "Style":
            if self._xml_batch and not self._on_partial_com_line and not self._cur_runs:
                sid = _resolve_style_id(value, self._style_id_lookup)
                if sid is not None:
                    object.__setattr__(self, "_cur_style_id", sid)
                    object.__setattr__(self, "_after_heading", bool(sid))
                    self._pf._vstate.clear()
                    self._pf._tabs._xml_tabs = []
                    self._font.reset_vstate(self._def_font_name, self._def_font_size)
                    return
            self.flush_all()
            self._raw.Style = value
            object.__setattr__(self, "_after_heading", True)
            self._font.invalidate()
            self._pf.invalidate()
        elif key in self.__slots__:
            object.__setattr__(self, key, value)
        else:
            self.flush_all()
            setattr(self._raw, key, value)

    def __getattr__(self, item: str):
        self.flush_all()
        return getattr(self._raw, item)


def flush_sel(sel) -> None:
    fn = getattr(sel, "flush_all", None)
    if fn is not None:
        fn()


def invalidate_sel(sel) -> None:
    fn = getattr(sel, "invalidate", None)
    if fn is not None:
        fn()
