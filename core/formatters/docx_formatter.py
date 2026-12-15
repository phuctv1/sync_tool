"""Word (.docx) format synchronizer with structural, style, layout, table, and image parity."""

from collections import Counter
from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path
import re
from typing import Any, Optional
import uuid

from docx import Document
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from core.formatters.base import BaseFormatter
from core.models import SyncOptions


_REL_ATTRS = (
    qn("r:embed"),
    qn("r:id"),
    qn("r:link"),
)
_THEME_RELTYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
_NUMBERING_RELTYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"

_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

_WP_EXTENT = f"{{{_WP_NS}}}extent"
_WP_INLINE = f"{{{_WP_NS}}}inline"
_WP_ANCHOR = f"{{{_WP_NS}}}anchor"
_WP_POS_H = f"{{{_WP_NS}}}positionH"
_WP_POS_V = f"{{{_WP_NS}}}positionV"
_A_XFRM = f"{{{_A_NS}}}xfrm"
_A_EXT = f"{{{_A_NS}}}ext"
_A_BLIP = f"{{{_A_NS}}}blip"
_A_SRC_RECT = f"{{{_A_NS}}}srcRect"
_A_LN = f"{{{_A_NS}}}ln"
_A_EFFECT_LST = f"{{{_A_NS}}}effectLst"
_PIC_BLIP_FILL = f"{{{_PIC_NS}}}blipFill"
_PIC_SPPR = f"{{{_PIC_NS}}}spPr"

_PPR_SYNC_TAGS = (
    "w:pStyle",
    "w:jc",
    "w:spacing",
    "w:ind",
    "w:pBdr",
    "w:shd",
    "w:tabs",
    "w:keepNext",
    "w:keepLines",
    "w:contextualSpacing",
    "w:rPr",
)

_RPR_STYLE_TAGS = (
    "w:rFonts",
    "w:sz",
    "w:szCs",
    "w:color",
    "w:highlight",
    "w:shd",
)

_RPR_EMPHASIS_TAGS = (
    "w:b",
    "w:bCs",
    "w:i",
    "w:iCs",
    "w:u",
    "w:strike",
    "w:dstrike",
)

_LIST_PREFIX_RE = re.compile(r"^\s*(\d+[\.\)]|[a-zA-Z][\.\)]|[-•●▪◦])\s+")


@dataclass
class _ParaProfile:
    """Captured formatting profile of a template paragraph."""

    non_empty_idx: int
    role: str  # "drawing" | "heading" | "list" | "intro" | "body" | "empty"
    prefix: Optional[str]
    style_id: str
    ppr_el: Optional[Any]
    num_ind_el: Optional[Any]
    rep_rpr_el: Optional[Any]
    uniform_bold: Optional[bool]
    uniform_italic: Optional[bool]
    uniform_underline: Optional[bool]
    label_colon_bold: bool
    drawing_widths: list[int]
    drawing_count: int
    drawing_styles: list[dict[str, Any]]


class DocxFormatter(BaseFormatter):
    """Synchronizes layout, styles, themes, settings, headers/footers, paragraphs, runs, images, and tables."""

    extensions = (".docx",)
    display_name = "Microsoft Word (.docx)"

    def sync(
        self,
        template_path: Path,
        target_path: Path,
        output_path: Path,
        options: SyncOptions,
    ) -> str:
        opts = options.docx
        tpl_doc = Document(str(template_path))
        tgt_doc = Document(str(target_path))

        applied_parts: list[str] = []

        if opts.sync_styles_and_theme:
            self._sync_theme(tpl_doc, tgt_doc)
            self._sync_styles(tpl_doc, tgt_doc)
            self._sync_settings(tpl_doc, tgt_doc)
            self._sync_document_background(tpl_doc, tgt_doc)
            applied_parts.append("styles, theme & settings")

        if opts.sync_page_setup:
            self._sync_page_setup(tpl_doc, tgt_doc)
            applied_parts.append("lề & khổ giấy")

        if opts.sync_headers_footers:
            self._sync_headers_footers(tpl_doc, tgt_doc)
            applied_parts.append("header/footer")

        tpl_info = self._analyze_template_paragraphs(tpl_doc)

        if opts.sync_paragraphs_and_runs or opts.sync_image_sizes:
            self._sync_body_paragraphs(
                tpl_doc=tpl_doc,
                tgt_doc=tgt_doc,
                tpl_info=tpl_info,
                sync_text_format=opts.sync_paragraphs_and_runs,
                preserve_inline_emphasis=opts.preserve_inline_emphasis,
                sync_image_sizes=opts.sync_image_sizes,
            )
            if opts.sync_paragraphs_and_runs:
                applied_parts.append("đoạn văn, căn lề & font")
            if opts.sync_image_sizes:
                applied_parts.append("kích thước & bố cục ảnh")

        if opts.sync_tables:
            self._sync_tables(
                tpl_doc=tpl_doc,
                tgt_doc=tgt_doc,
                tpl_info=tpl_info,
                preserve_inline_emphasis=opts.preserve_inline_emphasis,
            )
            applied_parts.append("bảng biểu")

        output_path.parent.mkdir(parents=True, exist_ok=True)
        tgt_doc.save(str(output_path))
        return "Đã đồng bộ: " + ", ".join(applied_parts) if applied_parts else "Đã lưu (không chọn mục đồng bộ)"

    # ------------------------------------------------------------------
    # Theme, Styles, Settings & Document Background
    # ------------------------------------------------------------------
    @staticmethod
    def _sync_theme(tpl_doc: Document, tgt_doc: Document) -> None:
        tpl_theme_part = None
        for rel in tpl_doc.part.rels.values():
            if rel.reltype == _THEME_RELTYPE:
                tpl_theme_part = rel.target_part
                break
        if tpl_theme_part is None:
            return

        tgt_theme_part = None
        for rel in tgt_doc.part.rels.values():
            if rel.reltype == _THEME_RELTYPE:
                tgt_theme_part = rel.target_part
                break

        if tgt_theme_part is not None and hasattr(tgt_theme_part, "_blob"):
            tgt_theme_part._blob = tpl_theme_part.blob

    @staticmethod
    def _sync_styles(tpl_doc: Document, tgt_doc: Document) -> None:
        tpl_styles_el = tpl_doc.styles.element
        tgt_styles_el = tgt_doc.styles.element

        tpl_defaults = tpl_styles_el.find(qn("w:docDefaults"))
        if tpl_defaults is not None:
            tgt_defaults = tgt_styles_el.find(qn("w:docDefaults"))
            new_defaults = deepcopy(tpl_defaults)
            if tgt_defaults is not None:
                tgt_styles_el.replace(tgt_defaults, new_defaults)
            else:
                tgt_styles_el.insert(0, new_defaults)

        tgt_style_map: dict[tuple[Optional[str], Optional[str]], Any] = {}
        for child in tgt_styles_el.findall(qn("w:style")):
            key = (child.get(qn("w:type")), child.get(qn("w:styleId")))
            tgt_style_map[key] = child

        for tpl_style in tpl_styles_el.findall(qn("w:style")):
            key = (tpl_style.get(qn("w:type")), tpl_style.get(qn("w:styleId")))
            cloned = deepcopy(tpl_style)

            ppr = cloned.find(qn("w:pPr"))
            if ppr is not None:
                num_pr = ppr.find(qn("w:numPr"))
                if num_pr is not None:
                    ppr.remove(num_pr)

            existing = tgt_style_map.get(key)
            if existing is not None:
                old_ppr = existing.find(qn("w:pPr"))
                old_num_pr = old_ppr.find(qn("w:numPr")) if old_ppr is not None else None
                if old_num_pr is not None:
                    new_ppr = cloned.find(qn("w:pPr"))
                    if new_ppr is None:
                        new_ppr = OxmlElement("w:pPr")
                        cloned.append(new_ppr)
                    new_ppr.append(deepcopy(old_num_pr))
                tgt_styles_el.replace(existing, cloned)
            else:
                tgt_styles_el.append(cloned)

    @staticmethod
    def _sync_settings(tpl_doc: Document, tgt_doc: Document) -> None:
        tpl_el = tpl_doc.settings.element
        tgt_el = tgt_doc.settings.element
        for tag in ("w:defaultTabStop", "w:compat", "w:displayBackgroundShape"):
            src_node = tpl_el.find(qn(tag))
            dst_node = tgt_el.find(qn(tag))
            if src_node is not None:
                if dst_node is not None:
                    tgt_el.replace(dst_node, deepcopy(src_node))
                else:
                    tgt_el.append(deepcopy(src_node))

    @staticmethod
    def _sync_document_background(tpl_doc: Document, tgt_doc: Document) -> None:
        tpl_bg = tpl_doc.element.find(qn("w:background"))
        tgt_bg = tgt_doc.element.find(qn("w:background"))
        if tpl_bg is not None:
            if tgt_bg is not None:
                tgt_doc.element.replace(tgt_bg, deepcopy(tpl_bg))
            else:
                tgt_doc.element.insert(0, deepcopy(tpl_bg))
        elif tgt_bg is not None:
            tgt_doc.element.remove(tgt_bg)

    # ------------------------------------------------------------------
    # Page Setup & Section XML
    # ------------------------------------------------------------------
    @staticmethod
    def _sync_page_setup(tpl_doc: Document, tgt_doc: Document) -> None:
        if not tpl_doc.sections or not tgt_doc.sections:
            return

        tgt_doc.settings.odd_and_even_pages_header_footer = (
            tpl_doc.settings.odd_and_even_pages_header_footer
        )

        for idx, tgt_sec in enumerate(tgt_doc.sections):
            tpl_sec = tpl_doc.sections[min(idx, len(tpl_doc.sections) - 1)]
            tgt_sec.orientation = tpl_sec.orientation
            tgt_sec.page_width = tpl_sec.page_width
            tgt_sec.page_height = tpl_sec.page_height
            tgt_sec.top_margin = tpl_sec.top_margin
            tgt_sec.bottom_margin = tpl_sec.bottom_margin
            tgt_sec.left_margin = tpl_sec.left_margin
            tgt_sec.right_margin = tpl_sec.right_margin
            tgt_sec.header_distance = tpl_sec.header_distance
            tgt_sec.footer_distance = tpl_sec.footer_distance
            tgt_sec.gutter = tpl_sec.gutter
            tgt_sec.different_first_page_header_footer = tpl_sec.different_first_page_header_footer

            for tag in ("w:pgBorders", "w:cols", "w:docGrid"):
                src_node = tpl_sec._sectPr.find(qn(tag))
                dst_node = tgt_sec._sectPr.find(qn(tag))
                if src_node is not None:
                    if dst_node is not None:
                        tgt_sec._sectPr.replace(dst_node, deepcopy(src_node))
                    else:
                        tgt_sec._sectPr.append(deepcopy(src_node))

    # ------------------------------------------------------------------
    # Headers & Footers
    # ------------------------------------------------------------------
    def _sync_headers_footers(self, tpl_doc: Document, tgt_doc: Document) -> None:
        if not tpl_doc.sections or not tgt_doc.sections:
            return

        for idx, tgt_sec in enumerate(tgt_doc.sections):
            tpl_sec = tpl_doc.sections[min(idx, len(tpl_doc.sections) - 1)]
            if idx == 0 or not tgt_sec.header.is_linked_to_previous:
                self._copy_hf_part(tpl_sec.header, tgt_sec.header, tgt_doc)
            if idx == 0 or not tgt_sec.footer.is_linked_to_previous:
                self._copy_hf_part(tpl_sec.footer, tgt_sec.footer, tgt_doc)

            if tpl_sec.different_first_page_header_footer:
                tgt_sec.different_first_page_header_footer = True
                if idx == 0 or not tgt_sec.first_page_header.is_linked_to_previous:
                    self._copy_hf_part(tpl_sec.first_page_header, tgt_sec.first_page_header, tgt_doc)
                if idx == 0 or not tgt_sec.first_page_footer.is_linked_to_previous:
                    self._copy_hf_part(tpl_sec.first_page_footer, tgt_sec.first_page_footer, tgt_doc)

            if tpl_doc.settings.odd_and_even_pages_header_footer:
                if idx == 0 or not tgt_sec.even_page_header.is_linked_to_previous:
                    self._copy_hf_part(tpl_sec.even_page_header, tgt_sec.even_page_header, tgt_doc)
                if idx == 0 or not tgt_sec.even_page_footer.is_linked_to_previous:
                    self._copy_hf_part(tpl_sec.even_page_footer, tgt_sec.even_page_footer, tgt_doc)

    def _copy_hf_part(self, tpl_hf: Any, tgt_hf: Any, tgt_doc: Document) -> None:
        tpl_el = tpl_hf._element
        tgt_el = tgt_hf._element

        for child in list(tgt_el):
            tgt_el.remove(child)

        if len(tpl_el) == 0:
            tgt_el.append(OxmlElement("w:p"))
            return

        rid_cache: dict[str, str] = {}
        for child in tpl_el:
            cloned = deepcopy(child)
            self._remap_relationships(cloned, tpl_hf.part, tgt_hf.part, tgt_doc.part.package, rid_cache)
            tgt_el.append(cloned)

    @staticmethod
    def _remap_relationships(
        element: Any,
        src_part: Any,
        dst_part: Any,
        dst_package: Any,
        rid_cache: dict[str, str],
    ) -> None:
        for node in element.iter():
            for attr in _REL_ATTRS:
                old_rid = node.get(attr)
                if not old_rid:
                    continue
                if old_rid in rid_cache:
                    node.set(attr, rid_cache[old_rid])
                    continue

                rel = src_part.rels.get(old_rid)
                if rel is None:
                    continue

                if rel.is_external:
                    new_rid = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    src_target = rel.target_part
                    orig_name = Path(str(src_target.partname))
                    unique_partname = PackURI(
                        f"/word/media/synced_{uuid.uuid4().hex[:10]}{orig_name.suffix}"
                    )
                    cloned_part = Part(
                        unique_partname,
                        src_target.content_type,
                        src_target.blob,
                        dst_package,
                    )
                    new_rid = dst_part.relate_to(cloned_part, rel.reltype)

                rid_cache[old_rid] = new_rid
                node.set(attr, new_rid)

    # ------------------------------------------------------------------
    # Paragraph Profiling & Global Dominant Font/Size Extraction
    # ------------------------------------------------------------------
    @staticmethod
    def _extract_numbering_indents(doc: Document) -> dict[tuple[str, str], Any]:
        result: dict[tuple[str, str], Any] = {}
        num_part = None
        for rel in doc.part.rels.values():
            if rel.reltype == _NUMBERING_RELTYPE:
                num_part = rel.target_part
                break
        if num_part is None:
            return result

        try:
            root = num_part.element
        except Exception:
            return result

        abs_levels: dict[tuple[str, str], Any] = {}
        for abs_num in root.findall(qn("w:abstractNum")):
            abs_id = abs_num.get(qn("w:abstractNumId"))
            if not abs_id:
                continue
            for lvl in abs_num.findall(qn("w:lvl")):
                ilvl = lvl.get(qn("w:ilvl")) or "0"
                ppr = lvl.find(qn("w:pPr"))
                ind = ppr.find(qn("w:ind")) if ppr is not None else None
                if ind is not None:
                    abs_levels[(abs_id, ilvl)] = deepcopy(ind)

        for num in root.findall(qn("w:num")):
            num_id = num.get(qn("w:numId"))
            abs_ref = num.find(qn("w:abstractNumId"))
            if not num_id or abs_ref is None:
                continue
            abs_id = abs_ref.get(qn("w:val"))
            if not abs_id:
                continue
            for (a_id, ilvl), ind_el in abs_levels.items():
                if a_id == abs_id:
                    result[(num_id, ilvl)] = deepcopy(ind_el)
        return result

    @staticmethod
    def _get_drawing_widths(p_el: Any) -> list[int]:
        widths: list[int] = []
        for drawing in p_el.findall(".//" + qn("w:drawing")):
            ext = drawing.find(".//" + _WP_EXTENT)
            if ext is not None and ext.get("cx"):
                try:
                    widths.append(int(ext.get("cx")))
                except ValueError:
                    pass
        return widths

    @staticmethod
    def _extract_drawing_styles(p_el: Any) -> list[dict[str, Any]]:
        styles: list[dict[str, Any]] = []
        for drawing in p_el.findall(".//" + qn("w:drawing")):
            container = drawing.find(_WP_INLINE)
            if container is None:
                container = drawing.find(_WP_ANCHOR)

            dist_attrs: dict[str, str] = {}
            pos_h = None
            pos_v = None
            if container is not None:
                for attr in ("distT", "distB", "distL", "distR"):
                    val = container.get(attr)
                    if val is not None:
                        dist_attrs[attr] = val
                if container.tag == _WP_ANCHOR:
                    ph = container.find(_WP_POS_H)
                    pv = container.find(_WP_POS_V)
                    if ph is not None:
                        pos_h = deepcopy(ph)
                    if pv is not None:
                        pos_v = deepcopy(pv)

            blip_fill = drawing.find(".//" + _PIC_BLIP_FILL)
            src_rect = None
            if blip_fill is not None:
                sr = blip_fill.find(_A_SRC_RECT)
                if sr is not None:
                    src_rect = deepcopy(sr)

            sp_pr = drawing.find(".//" + _PIC_SPPR)
            ln_el = None
            eff_el = None
            if sp_pr is not None:
                ln = sp_pr.find(_A_LN)
                eff = sp_pr.find(_A_EFFECT_LST)
                if ln is not None:
                    ln_el = deepcopy(ln)
                if eff is not None:
                    eff_el = deepcopy(eff)

            styles.append(
                {
                    "dist_attrs": dist_attrs,
                    "pos_h": pos_h,
                    "pos_v": pos_v,
                    "src_rect": src_rect,
                    "ln": ln_el,
                    "effect_lst": eff_el,
                }
            )
        return styles

    @staticmethod
    def _extract_prefix(text: str) -> Optional[str]:
        stripped = text.strip()
        if ":" not in stripped:
            return None
        prefix = stripped.split(":", 1)[0].strip().lower()
        if 1 <= len(prefix) <= 45 and not _LIST_PREFIX_RE.match(prefix):
            return prefix
        return None

    @staticmethod
    def _run_flag(r_el: Any, tag_name: str) -> Optional[bool]:
        rpr = r_el.find(qn("w:rPr"))
        if rpr is None:
            return None
        el = rpr.find(qn(tag_name))
        if el is None:
            return None
        val = el.get(qn("w:val"))
        if val in ("0", "false", "False"):
            return False
        return True

    def _build_para_profile(
        self,
        p: Any,
        non_empty_idx: int,
        seen_list_or_drawing: bool,
        num_indents: dict[tuple[str, str], Any],
    ) -> _ParaProfile:
        p_el = p._p
        ppr = p_el.find(qn("w:pPr"))
        style_id = p.style.style_id if p.style is not None else "Normal"
        text = p.text or ""
        stripped = text.strip()

        drawing_widths = self._get_drawing_widths(p_el)
        drawing_styles = self._extract_drawing_styles(p_el)
        has_drawing = len(drawing_widths) > 0 or p_el.find(".//" + qn("w:pict")) is not None

        has_num_pr = ppr is not None and ppr.find(qn("w:numPr")) is not None
        is_list_text = bool(_LIST_PREFIX_RE.match(stripped))

        num_ind_el = None
        if has_num_pr and ppr is not None and ppr.find(qn("w:ind")) is None:
            num_pr = ppr.find(qn("w:numPr"))
            num_id_el = num_pr.find(qn("w:numId"))
            ilvl_el = num_pr.find(qn("w:ilvl"))
            if num_id_el is not None:
                n_id = num_id_el.get(qn("w:val"))
                ilvl = ilvl_el.get(qn("w:val")) if ilvl_el is not None else "0"
                if n_id:
                    num_ind_el = num_indents.get((n_id, ilvl or "0"))

        text_runs = [r for r in p.runs if (r.text or "").strip()]
        rep_rpr = None
        best_len = -1
        bold_vals: list[bool] = []
        italic_vals: list[bool] = []
        underline_vals: list[bool] = []

        for r in text_runs:
            r_len = len(r.text.strip())
            rpr = r._r.find(qn("w:rPr"))
            if r_len > best_len and rpr is not None:
                best_len = r_len
                rep_rpr = deepcopy(rpr)
            elif rep_rpr is None and rpr is not None:
                rep_rpr = deepcopy(rpr)

            bold_vals.append(bool(self._run_flag(r._r, "w:b")))
            italic_vals.append(bool(self._run_flag(r._r, "w:i")))
            u_el = rpr.find(qn("w:u")) if rpr is not None else None
            underline_vals.append(
                u_el is not None and u_el.get(qn("w:val"), "single") != "none"
            )

        uniform_bold = all(bold_vals) if bold_vals else None
        uniform_italic = all(italic_vals) if italic_vals else None
        uniform_underline = all(underline_vals) if underline_vals else None

        label_colon_bold = False
        if len(text_runs) >= 2 and ":" in text_runs[0].text and bold_vals and bold_vals[0] and not bold_vals[1]:
            label_colon_bold = True

        jc_el = ppr.find(qn("w:jc")) if ppr is not None else None
        is_centered = jc_el is not None and jc_el.get(qn("w:val")) == "center"
        is_heading_style = style_id.lower().startswith("heading") or style_id.lower() in ("title", "subtitle")

        if has_drawing and not stripped:
            role = "drawing"
        elif not stripped:
            role = "empty"
        elif has_num_pr or is_list_text:
            role = "list"
        elif is_heading_style or (is_centered and uniform_bold and not seen_list_or_drawing):
            role = "heading"
        elif not seen_list_or_drawing:
            role = "intro"
        else:
            role = "body"

        return _ParaProfile(
            non_empty_idx=non_empty_idx,
            role=role,
            prefix=self._extract_prefix(stripped),
            style_id=style_id,
            ppr_el=deepcopy(ppr) if ppr is not None else None,
            num_ind_el=deepcopy(num_ind_el) if num_ind_el is not None else None,
            rep_rpr_el=rep_rpr,
            uniform_bold=uniform_bold,
            uniform_italic=uniform_italic,
            uniform_underline=uniform_underline,
            label_colon_bold=label_colon_bold,
            drawing_widths=drawing_widths,
            drawing_count=len(drawing_widths),
            drawing_styles=drawing_styles,
        )

    @staticmethod
    def _extract_dominant_fallback_rpr(tpl_doc: Document) -> Optional[Any]:
        """Find the most common explicit font/size used across template body and table runs."""
        font_counter: Counter[tuple[str, Optional[str], Optional[str], Optional[str]]] = Counter()
        size_counter: Counter[str] = Counter()

        def scan_paras(paras: Any) -> None:
            for p in paras:
                sname = (p.style.name if p.style else "") or ""
                if sname.lower().startswith("heading") or sname.lower() in ("title", "subtitle"):
                    continue
                for r in p.runs:
                    txt = (r.text or "").strip()
                    if not txt:
                        continue
                    rpr = r._r.find(qn("w:rPr"))
                    if rpr is None:
                        continue
                    rf = rpr.find(qn("w:rFonts"))
                    if rf is not None:
                        key = (
                            rf.get(qn("w:ascii")) or "",
                            rf.get(qn("w:hAnsi")),
                            rf.get(qn("w:cs")),
                            rf.get(qn("w:eastAsia")),
                        )
                        if any(key):
                            font_counter[key] += len(txt)
                    sz = rpr.find(qn("w:sz"))
                    if sz is not None and sz.get(qn("w:val")):
                        size_counter[sz.get(qn("w:val"))] += len(txt)

        scan_paras(tpl_doc.paragraphs)
        for tbl in tpl_doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    scan_paras(cell.paragraphs)

        if not font_counter and not size_counter:
            return None

        rpr = OxmlElement("w:rPr")
        if font_counter:
            ascii_v, hansi_v, cs_v, ea_v = font_counter.most_common(1)[0][0]
            rf = OxmlElement("w:rFonts")
            if ascii_v:
                rf.set(qn("w:ascii"), ascii_v)
            if hansi_v:
                rf.set(qn("w:hAnsi"), hansi_v)
            if cs_v:
                rf.set(qn("w:cs"), cs_v)
            if ea_v:
                rf.set(qn("w:eastAsia"), ea_v)
            rpr.append(rf)
        if size_counter:
            sz_val = size_counter.most_common(1)[0][0]
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), sz_val)
            sz_cs = OxmlElement("w:szCs")
            sz_cs.set(qn("w:val"), sz_val)
            rpr.append(sz)
            rpr.append(sz_cs)
        return rpr

    def _analyze_template_paragraphs(self, tpl_doc: Document) -> dict[str, Any]:
        num_indents = self._extract_numbering_indents(tpl_doc)
        profiles: list[_ParaProfile] = []
        non_empty_counter = 0
        seen_list_or_drawing = False

        for p in tpl_doc.paragraphs:
            has_content = bool((p.text or "").strip()) or len(self._get_drawing_widths(p._p)) > 0
            idx = non_empty_counter if has_content else -1
            prof = self._build_para_profile(p, idx, seen_list_or_drawing, num_indents)
            profiles.append(prof)
            if has_content:
                non_empty_counter += 1
            if prof.role in ("list", "drawing"):
                seen_list_or_drawing = True

        by_prefix: dict[str, _ParaProfile] = {}
        by_style: dict[str, _ParaProfile] = {}
        by_non_empty_idx: dict[int, _ParaProfile] = {}
        drawing_profiles: list[_ParaProfile] = []
        list_profiles: list[_ParaProfile] = []
        body_profiles: list[_ParaProfile] = []
        intro_profiles: list[_ParaProfile] = []
        empty_profiles: list[_ParaProfile] = []

        all_widths: list[int] = []
        for prof in profiles:
            if prof.non_empty_idx >= 0:
                by_non_empty_idx[prof.non_empty_idx] = prof
            if prof.prefix and prof.prefix not in by_prefix:
                by_prefix[prof.prefix] = prof
            if prof.style_id not in by_style and prof.role != "empty":
                by_style[prof.style_id] = prof
            if prof.role == "drawing":
                drawing_profiles.append(prof)
            elif prof.role == "list":
                list_profiles.append(prof)
            elif prof.role == "intro":
                intro_profiles.append(prof)
            elif prof.role == "body":
                body_profiles.append(prof)
            elif prof.role == "empty":
                empty_profiles.append(prof)
            all_widths.extend(prof.drawing_widths)

        canonical_drawing_width = Counter(all_widths).most_common(1)[0][0] if all_widths else None
        max_drawing_width = max(all_widths) if all_widths else None
        canonical_body = (
            body_profiles[0]
            if body_profiles
            else (list_profiles[0] if list_profiles else (intro_profiles[0] if intro_profiles else None))
        )
        canonical_list = list_profiles[0] if list_profiles else canonical_body
        canonical_empty = empty_profiles[0] if empty_profiles else None
        dominant_fallback_rpr = self._extract_dominant_fallback_rpr(tpl_doc)

        return {
            "profiles": profiles,
            "by_prefix": by_prefix,
            "by_style": by_style,
            "by_non_empty_idx": by_non_empty_idx,
            "drawing_profiles": drawing_profiles,
            "list_profiles": list_profiles,
            "intro_profiles": intro_profiles,
            "body_profiles": body_profiles,
            "canonical_drawing_width": canonical_drawing_width,
            "max_drawing_width": max_drawing_width,
            "canonical_body": canonical_body,
            "canonical_list": canonical_list,
            "canonical_empty": canonical_empty,
            "dominant_fallback_rpr": dominant_fallback_rpr,
        }

    def _sync_body_paragraphs(
        self,
        tpl_doc: Document,
        tgt_doc: Document,
        tpl_info: dict[str, Any],
        sync_text_format: bool,
        preserve_inline_emphasis: bool,
        sync_image_sizes: bool,
    ) -> None:
        tpl_style_ids = {
            s.get(qn("w:styleId"))
            for s in tpl_doc.styles.element.findall(qn("w:style"))
            if s.get(qn("w:type")) == "paragraph"
        }

        tgt_num_indents = self._extract_numbering_indents(tgt_doc)
        tgt_paragraphs = list(tgt_doc.paragraphs)
        dominant_fallback_rpr = tpl_info["dominant_fallback_rpr"]

        non_empty_idx = 0
        drawing_idx = 0
        list_idx = 0
        seen_list_or_drawing = False

        max_printable_emu: Optional[int] = None
        if tgt_doc.sections:
            sec = tgt_doc.sections[0]
            if sec.page_width and sec.left_margin is not None and sec.right_margin is not None:
                max_printable_emu = int(sec.page_width) - int(sec.left_margin) - int(sec.right_margin)

        for p in tgt_paragraphs:
            has_content = bool((p.text or "").strip()) or len(self._get_drawing_widths(p._p)) > 0
            tgt_prof = self._build_para_profile(
                p,
                non_empty_idx if has_content else -1,
                seen_list_or_drawing,
                tgt_num_indents,
            )
            if has_content:
                non_empty_idx += 1
            if tgt_prof.role in ("list", "drawing"):
                seen_list_or_drawing = True

            matched = self._match_profile(
                tgt_prof=tgt_prof,
                tpl_info=tpl_info,
                drawing_idx=drawing_idx,
                list_idx=list_idx,
            )
            if tgt_prof.role == "drawing":
                drawing_idx += 1
            elif tgt_prof.role == "list":
                list_idx += 1

            if sync_text_format and matched is not None:
                self._apply_matched_paragraph_format(
                    p=p,
                    matched=matched,
                    tpl_style_ids=tpl_style_ids,
                    preserve_inline_emphasis=preserve_inline_emphasis,
                    fallback_rpr=dominant_fallback_rpr,
                )

            if sync_image_sizes and tgt_prof.drawing_count > 0:
                tpl_expects_single = (
                    matched is not None and matched.drawing_count <= 1
                ) or (
                    bool(tpl_info["drawing_profiles"])
                    and all(dp.drawing_count <= 1 for dp in tpl_info["drawing_profiles"])
                )
                tpl_ref_width = self._resolve_target_image_width(
                    matched=matched,
                    tpl_info=tpl_info,
                    max_printable_emu=max_printable_emu,
                )
                self._normalize_paragraph_drawings(
                    p=p,
                    matched=matched,
                    tpl_ref_cx=tpl_ref_width,
                    max_printable_emu=max_printable_emu,
                    split_multiple=tpl_expects_single,
                )

    @staticmethod
    def _match_profile(
        tgt_prof: _ParaProfile,
        tpl_info: dict[str, Any],
        drawing_idx: int,
        list_idx: int,
    ) -> Optional[_ParaProfile]:
        if tgt_prof.role == "empty":
            return tpl_info["canonical_empty"] or tpl_info["canonical_body"]

        if tgt_prof.role == "drawing":
            drawings = tpl_info["drawing_profiles"]
            if drawings:
                return drawings[min(drawing_idx, len(drawings) - 1)]
            return tpl_info["canonical_body"]

        if tgt_prof.prefix and tgt_prof.prefix in tpl_info["by_prefix"]:
            return tpl_info["by_prefix"][tgt_prof.prefix]

        pos_match = tpl_info["by_non_empty_idx"].get(tgt_prof.non_empty_idx)
        if pos_match is not None:
            if pos_match.role == tgt_prof.role or (
                tgt_prof.role in ("heading", "intro") and pos_match.role in ("heading", "intro")
            ):
                return pos_match

        if tgt_prof.role == "list":
            lists = tpl_info["list_profiles"]
            if lists:
                return lists[min(list_idx, len(lists) - 1)]
            return tpl_info["canonical_list"]

        if tgt_prof.style_id in tpl_info["by_style"] and tgt_prof.style_id != "Normal":
            return tpl_info["by_style"][tgt_prof.style_id]

        if tgt_prof.role == "heading":
            for prof in tpl_info["profiles"]:
                if prof.role == "heading":
                    return prof

        if tgt_prof.role == "intro" and tpl_info["intro_profiles"]:
            intros = tpl_info["intro_profiles"]
            return intros[min(tgt_prof.non_empty_idx, len(intros) - 1)]

        return tpl_info["canonical_body"]

    def _apply_matched_paragraph_format(
        self,
        p: Any,
        matched: _ParaProfile,
        tpl_style_ids: set[Optional[str]],
        preserve_inline_emphasis: bool,
        fallback_rpr: Optional[Any],
    ) -> None:
        p_el = p._p
        ppr = p_el.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            p_el.insert(0, ppr)

        tgt_num_pr = ppr.find(qn("w:numPr"))
        tgt_num_pr_copy = deepcopy(tgt_num_pr) if tgt_num_pr is not None else None

        for tag in _PPR_SYNC_TAGS:
            for existing in ppr.findall(qn(tag)):
                ppr.remove(existing)

        if matched.ppr_el is not None:
            for tag in _PPR_SYNC_TAGS:
                src_node = matched.ppr_el.find(qn(tag))
                if src_node is not None:
                    if tag == "w:pStyle":
                        style_val = src_node.get(qn("w:val"))
                        if style_val and style_val not in tpl_style_ids and "Normal" in tpl_style_ids:
                            cloned = deepcopy(src_node)
                            cloned.set(qn("w:val"), "Normal")
                            ppr.append(cloned)
                        else:
                            ppr.append(deepcopy(src_node))
                    else:
                        ppr.append(deepcopy(src_node))

        # Ensure empty paragraphs / paragraph marks keep template's dominant font & size (avoid Aptos 12 fallback)
        if fallback_rpr is not None and matched.role in ("empty", "body", "list", "intro"):
            p_rpr = ppr.find(qn("w:rPr"))
            if p_rpr is None:
                p_rpr = OxmlElement("w:rPr")
                ppr.append(p_rpr)
            for tag in ("w:rFonts", "w:sz", "w:szCs"):
                if p_rpr.find(qn(tag)) is None:
                    fb_node = fallback_rpr.find(qn(tag))
                    if fb_node is not None:
                        p_rpr.append(deepcopy(fb_node))

        if matched.num_ind_el is not None and ppr.find(qn("w:ind")) is None and tgt_num_pr_copy is not None:
            ppr.append(deepcopy(matched.num_ind_el))

        if tgt_num_pr_copy is not None and ppr.find(qn("w:numPr")) is None:
            ppr.append(tgt_num_pr_copy)

        if matched.label_colon_bold and len(p.runs) == 1 and ":" in p.runs[0].text:
            full_text = p.runs[0].text
            colon_idx = full_text.find(":")
            if 0 < colon_idx < 50 and not self._run_flag(p.runs[0]._r, "w:b"):
                prefix_txt = full_text[: colon_idx + 1]
                rest_txt = full_text[colon_idx + 1 :]
                p.runs[0].text = prefix_txt
                p.runs[0].bold = True
                new_run = p.add_run(rest_txt)
                new_run.bold = False

        for r in p.runs:
            if not (r.text or "") and r._r.find(".//" + qn("w:drawing")) is not None:
                continue
            self._apply_matched_run_format(
                r=r,
                matched=matched,
                preserve_inline_emphasis=preserve_inline_emphasis,
                fallback_rpr=fallback_rpr,
            )

    @staticmethod
    def _apply_matched_run_format(
        r: Any,
        matched: _ParaProfile,
        preserve_inline_emphasis: bool,
        fallback_rpr: Optional[Any],
    ) -> None:
        r_el = r._r
        rpr = r_el.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            r_el.insert(0, rpr)

        for tag in _RPR_STYLE_TAGS:
            for existing in rpr.findall(qn(tag)):
                rpr.remove(existing)

        if matched.rep_rpr_el is not None:
            for tag in _RPR_STYLE_TAGS:
                src_node = matched.rep_rpr_el.find(qn(tag))
                if src_node is not None:
                    rpr.append(deepcopy(src_node))

        # Fill missing font/size from template's dominant body format when template used direct run formatting
        if fallback_rpr is not None and matched.role in ("body", "list", "intro", "empty"):
            for tag in ("w:rFonts", "w:sz", "w:szCs"):
                if rpr.find(qn(tag)) is None:
                    fb_node = fallback_rpr.find(qn(tag))
                    if fb_node is not None:
                        rpr.append(deepcopy(fb_node))

        if matched.uniform_bold is True:
            for b_tag in ("w:b", "w:bCs"):
                existing_b = rpr.find(qn(b_tag))
                if existing_b is None:
                    rpr.append(OxmlElement(b_tag))
                else:
                    existing_b.attrib.pop(qn("w:val"), None)
        elif not preserve_inline_emphasis:
            for tag in _RPR_EMPHASIS_TAGS:
                for existing in rpr.findall(qn(tag)):
                    rpr.remove(existing)
            if matched.rep_rpr_el is not None:
                for tag in _RPR_EMPHASIS_TAGS:
                    src_node = matched.rep_rpr_el.find(qn(tag))
                    if src_node is not None:
                        rpr.append(deepcopy(src_node))

    # ------------------------------------------------------------------
    # Image Normalization (never shrinks valid full-width images unexpectedly)
    # ------------------------------------------------------------------
    @staticmethod
    def _resolve_target_image_width(
        matched: Optional[_ParaProfile],
        tpl_info: dict[str, Any],
        max_printable_emu: Optional[int],
    ) -> Optional[int]:
        cx = None
        if matched is not None and matched.drawing_widths:
            cx = matched.drawing_widths[0]
        elif tpl_info["max_drawing_width"] is not None:
            cx = tpl_info["max_drawing_width"]
        elif tpl_info["canonical_drawing_width"] is not None:
            cx = tpl_info["canonical_drawing_width"]

        if cx is not None and max_printable_emu is not None and cx > max_printable_emu:
            cx = max_printable_emu
        return cx

    @staticmethod
    def _visible_crop_ratios(src_rect_el: Optional[Any]) -> tuple[float, float]:
        if src_rect_el is None:
            return 1.0, 1.0
        def _pct(attr: str) -> float:
            try:
                return int(src_rect_el.get(attr) or 0) / 100000.0
            except ValueError:
                return 0.0
        vis_w = max(0.01, 1.0 - _pct("l") - _pct("r"))
        vis_h = max(0.01, 1.0 - _pct("t") - _pct("b"))
        return vis_w, vis_h

    @classmethod
    def _apply_drawing_crop_and_margins(
        cls,
        drawing_el: Any,
        tpl_style: Optional[dict[str, Any]],
    ) -> tuple[float, float, float, float]:
        """Apply crop (srcRect), distance margins, floating position, and border/effects.

        Returns ``(old_vis_w, old_vis_h, new_vis_w, new_vis_h)`` for distortion-free aspect math.
        """
        blip_fill = drawing_el.find(".//" + _PIC_BLIP_FILL)
        old_src_rect = blip_fill.find(_A_SRC_RECT) if blip_fill is not None else None
        old_vis_w, old_vis_h = cls._visible_crop_ratios(old_src_rect)
        new_vis_w, new_vis_h = old_vis_w, old_vis_h

        if tpl_style is None:
            return old_vis_w, old_vis_h, new_vis_w, new_vis_h

        # 1. Image margins (distT, distB, distL, distR) and floating anchor position
        container = drawing_el.find(_WP_INLINE)
        if container is None:
            container = drawing_el.find(_WP_ANCHOR)
        if container is not None:
            for attr, val in tpl_style.get("dist_attrs", {}).items():
                container.set(attr, val)
            if container.tag == _WP_ANCHOR:
                for pos_tag, key in ((_WP_POS_H, "pos_h"), (_WP_POS_V, "pos_v")):
                    tpl_pos = tpl_style.get(key)
                    cur_pos = container.find(pos_tag)
                    if tpl_pos is not None and cur_pos is not None:
                        container.replace(cur_pos, deepcopy(tpl_pos))

        # 2. Image crop (<a:srcRect l="..." t="..." r="..." b="..."/>)
        if blip_fill is not None:
            tpl_src_rect = tpl_style.get("src_rect")
            if old_src_rect is not None:
                blip_fill.remove(old_src_rect)
            if tpl_src_rect is not None:
                new_sr = deepcopy(tpl_src_rect)
                blip_node = blip_fill.find(_A_BLIP)
                if blip_node is not None:
                    blip_node.addnext(new_sr)
                else:
                    blip_fill.insert(0, new_sr)
                new_vis_w, new_vis_h = cls._visible_crop_ratios(new_sr)
            else:
                new_vis_w, new_vis_h = 1.0, 1.0

        # 3. Image outline (<a:ln>) and shadow/effect (<a:effectLst>)
        sp_pr = drawing_el.find(".//" + _PIC_SPPR)
        if sp_pr is not None:
            for tag, key in ((_A_LN, "ln"), (_A_EFFECT_LST, "effect_lst")):
                cur_el = sp_pr.find(tag)
                tpl_el = tpl_style.get(key)
                if cur_el is not None:
                    sp_pr.remove(cur_el)
                if tpl_el is not None:
                    sp_pr.append(deepcopy(tpl_el))

        return old_vis_w, old_vis_h, new_vis_w, new_vis_h

    @classmethod
    def _resize_drawing_element(
        cls,
        drawing_el: Any,
        tpl_ref_cx: Optional[int],
        max_printable_emu: Optional[int],
        force_expand: bool,
        crop_ratios: tuple[float, float, float, float] = (1.0, 1.0, 1.0, 1.0),
        has_new_crop: bool = False,
    ) -> None:
        wp_ext = drawing_el.find(".//" + _WP_EXTENT)
        if wp_ext is None:
            return
        try:
            orig_cx = int(wp_ext.get("cx") or 0)
            orig_cy = int(wp_ext.get("cy") or 0)
        except ValueError:
            return
        if orig_cx <= 0 or orig_cy <= 0:
            return

        old_vis_w, old_vis_h, new_vis_w, new_vis_h = crop_ratios
        target_cx = orig_cx
        if tpl_ref_cx is not None:
            if force_expand or has_new_crop or orig_cx < int(tpl_ref_cx * 0.88):
                target_cx = tpl_ref_cx
        elif has_new_crop and abs(new_vis_w - old_vis_w) > 1e-4:
            target_cx = max(1, round(orig_cx * (new_vis_w / old_vis_w)))

        if max_printable_emu is not None and target_cx > max_printable_emu:
            target_cx = max_printable_emu

        # Compute distortion-free height accounting for both display width change and crop ratio change
        aspect_scale = (new_vis_h / new_vis_w) / (old_vis_h / old_vis_w)
        target_cy = max(1, round(orig_cy * (target_cx / orig_cx) * aspect_scale))

        if target_cx == orig_cx and target_cy == orig_cy:
            return

        wp_ext.set("cx", str(target_cx))
        wp_ext.set("cy", str(target_cy))

        for sp_pr in drawing_el.findall(".//" + _PIC_SPPR):
            xfrm = sp_pr.find(_A_XFRM)
            if xfrm is not None:
                a_ext = xfrm.find(_A_EXT)
                if a_ext is not None:
                    a_ext.set("cx", str(target_cx))
                    a_ext.set("cy", str(target_cy))

    def _normalize_paragraph_drawings(
        self,
        p: Any,
        matched: Optional[_ParaProfile],
        tpl_ref_cx: Optional[int],
        max_printable_emu: Optional[int],
        split_multiple: bool,
    ) -> None:
        p_el = p._p
        drawings = p_el.findall(".//" + qn("w:drawing"))
        if not drawings:
            return

        tpl_styles = matched.drawing_styles if matched is not None else []
        was_multi = len(drawings) > 1
        for d_idx, d in enumerate(drawings):
            tpl_style = tpl_styles[min(d_idx, len(tpl_styles) - 1)] if tpl_styles else None
            crop_ratios = self._apply_drawing_crop_and_margins(d, tpl_style)
            has_new_crop = tpl_style is not None and tpl_style.get("src_rect") is not None
            self._resize_drawing_element(
                drawing_el=d,
                tpl_ref_cx=tpl_ref_cx,
                max_printable_emu=max_printable_emu,
                force_expand=was_multi,
                crop_ratios=crop_ratios,
                has_new_crop=has_new_crop,
            )

        if split_multiple and was_multi and not (p.text or "").strip():
            drawing_runs = [
                r_el
                for r_el in list(p_el.findall(qn("w:r")))
                if r_el.find(".//" + qn("w:drawing")) is not None
            ]
            if len(drawing_runs) > 1:
                ppr = p_el.find(qn("w:pPr"))
                anchor_el = p_el
                for extra_run in drawing_runs[1:]:
                    p_el.remove(extra_run)
                    new_p = OxmlElement("w:p")
                    if ppr is not None:
                        new_p.append(deepcopy(ppr))
                    new_p.append(extra_run)
                    anchor_el.addnext(new_p)
                    anchor_el = new_p

    # ------------------------------------------------------------------
    # Tables (per-table & per-cell profile matching)
    # ------------------------------------------------------------------
    def _sync_tables(
        self,
        tpl_doc: Document,
        tgt_doc: Document,
        tpl_info: dict[str, Any],
        preserve_inline_emphasis: bool,
    ) -> None:
        if not tgt_doc.tables:
            return

        tpl_style_ids = {
            s.get(qn("w:styleId"))
            for s in tpl_doc.styles.element.findall(qn("w:style"))
            if s.get(qn("w:type")) == "paragraph"
        }
        fallback_rpr = tpl_info["dominant_fallback_rpr"]

        for t_idx, table in enumerate(tgt_doc.tables):
            tpl_table = self._match_template_table(tpl_doc, table, t_idx)
            if tpl_table is None:
                continue

            if tpl_table.style is not None:
                try:
                    table.style = tpl_table.style.name
                except Exception:
                    pass

            tpl_tbl_pr = tpl_table._tbl.find(qn("w:tblPr"))
            if tpl_tbl_pr is not None:
                tgt_tbl_pr = table._tbl.find(qn("w:tblPr"))
                new_tbl_pr = deepcopy(tpl_tbl_pr)
                if tgt_tbl_pr is not None:
                    table._tbl.replace(tgt_tbl_pr, new_tbl_pr)
                else:
                    table._tbl.insert(0, new_tbl_pr)

            same_col_count = len(tpl_table.columns) == len(table.columns)
            if same_col_count:
                tpl_grid = tpl_table._tbl.find(qn("w:tblGrid"))
                tgt_grid = table._tbl.find(qn("w:tblGrid"))
                if tpl_grid is not None and tgt_grid is not None:
                    table._tbl.replace(tgt_grid, deepcopy(tpl_grid))

            for r_idx, row in enumerate(table.rows):
                tpl_row = tpl_table.rows[min(r_idx, len(tpl_table.rows) - 1)]

                # Sync row properties (row height, cantSplit so signature blocks stay intact on one page)
                tpl_tr_pr = tpl_row._tr.find(qn("w:trPr"))
                if tpl_tr_pr is not None:
                    tgt_tr_pr = row._tr.find(qn("w:trPr"))
                    new_tr_pr = deepcopy(tpl_tr_pr)
                    if tgt_tr_pr is not None:
                        row._tr.replace(tgt_tr_pr, new_tr_pr)
                    else:
                        row._tr.insert(0, new_tr_pr)

                for c_idx, cell in enumerate(row.cells):
                    tpl_cell = tpl_row.cells[min(c_idx, len(tpl_row.cells) - 1)]

                    # Copy cell properties (borders, shading, margins, vertical align, width if matching cols)
                    tpl_tc_pr = tpl_cell._tc.find(qn("w:tcPr"))
                    if tpl_tc_pr is not None:
                        tgt_tc_pr = cell._tc.find(qn("w:tcPr"))
                        new_tc_pr = deepcopy(tpl_tc_pr)
                        if not same_col_count:
                            tc_w = new_tc_pr.find(qn("w:tcW"))
                            if tc_w is not None and tgt_tc_pr is not None and tgt_tc_pr.find(qn("w:tcW")) is not None:
                                new_tc_pr.replace(tc_w, deepcopy(tgt_tc_pr.find(qn("w:tcW"))))
                        if tgt_tc_pr is not None:
                            cell._tc.replace(tgt_tc_pr, new_tc_pr)
                        else:
                            cell._tc.insert(0, new_tc_pr)

                    self._sync_cell_paragraphs(
                        tpl_cell=tpl_cell,
                        tgt_cell=cell,
                        tpl_style_ids=tpl_style_ids,
                        preserve_inline_emphasis=preserve_inline_emphasis,
                        fallback_rpr=fallback_rpr,
                    )

    def _sync_cell_paragraphs(
        self,
        tpl_cell: Any,
        tgt_cell: Any,
        tpl_style_ids: set[Optional[str]],
        preserve_inline_emphasis: bool,
        fallback_rpr: Optional[Any],
    ) -> None:
        tpl_paras = list(tpl_cell.paragraphs)
        if not tpl_paras:
            return

        def is_non_empty(p: Any) -> bool:
            return bool((p.text or "").strip()) or len(self._get_drawing_widths(p._p)) > 0

        tpl_ne = [i for i, p in enumerate(tpl_paras) if is_non_empty(p)]
        tpl_empty = [i for i, p in enumerate(tpl_paras) if not is_non_empty(p)]

        # 1. Normalize blank-line spacing count (e.g. 5 blank lines in signature block)
        tgt_paras = list(tgt_cell.paragraphs)
        tgt_ne = [i for i, p in enumerate(tgt_paras) if is_non_empty(p)]

        if len(tpl_ne) == 0 and len(tpl_paras) >= 2 and len(tgt_ne) == 0:
            # All-empty spacer cell (e.g. middle row of multi-row signature table)
            tc_el = tgt_cell._tc
            sample_ppr = tpl_paras[0]._p.find(qn("w:pPr"))
            while len(list(tgt_cell.paragraphs)) < len(tpl_paras):
                new_p = OxmlElement("w:p")
                if sample_ppr is not None:
                    new_p.append(deepcopy(sample_ppr))
                tc_el.append(new_p)
            while len(list(tgt_cell.paragraphs)) > len(tpl_paras):
                last_p = tgt_cell.paragraphs[-1]._p
                tc_el.remove(last_p)
        elif len(tpl_ne) >= 2 and len(tgt_ne) >= 2:
            # Find largest internal blank-line gap (>= 2 lines) in template cell
            best_gap = None  # (ne_idx, gap_len, sample_tpl_p_idx)
            for k in range(len(tpl_ne) - 1):
                gap_len = tpl_ne[k + 1] - tpl_ne[k] - 1
                if gap_len >= 2 and (best_gap is None or gap_len > best_gap[1]):
                    best_gap = (k, gap_len, tpl_ne[k] + 1)

            if best_gap is not None:
                g_ne_idx, target_gap_len, sample_idx = best_gap
                if len(tgt_ne) == len(tpl_ne):
                    tgt_anchor_ne = g_ne_idx
                else:
                    # Pick the largest existing empty gap or before the final signer line
                    tgt_anchor_ne = len(tgt_ne) - 2
                    max_existing = -1
                    for k in range(len(tgt_ne) - 1):
                        g = tgt_ne[k + 1] - tgt_ne[k] - 1
                        if g > max_existing:
                            max_existing = g
                            tgt_anchor_ne = k

                start_p_el = tgt_paras[tgt_ne[tgt_anchor_ne]]._p
                end_p_el = tgt_paras[tgt_ne[tgt_anchor_ne + 1]]._p
                tc_el = tgt_cell._tc

                # Collect existing empty <w:p> elements strictly between start_p_el and end_p_el
                between_els: list[Any] = []
                collecting = False
                for child in list(tc_el):
                    if child is start_p_el:
                        collecting = True
                        continue
                    if child is end_p_el:
                        break
                    if collecting and child.tag == qn("w:p"):
                        between_els.append(child)

                sample_ppr = tpl_paras[sample_idx]._p.find(qn("w:pPr"))
                while len(between_els) < target_gap_len:
                    new_p = OxmlElement("w:p")
                    if sample_ppr is not None:
                        new_p.append(deepcopy(sample_ppr))
                    anchor = between_els[-1] if between_els else start_p_el
                    anchor.addnext(new_p)
                    between_els.append(new_p)

                while len(between_els) > target_gap_len:
                    extra = between_els.pop()
                    tc_el.remove(extra)

        # 2. Apply exact formatting to every paragraph (matching non-empty -> non-empty, empty -> empty)
        final_tgt_paras = list(tgt_cell.paragraphs)
        ne_cursor = 0
        empty_cursor = 0
        for p_idx, p in enumerate(final_tgt_paras):
            if is_non_empty(p) and tpl_ne:
                tpl_idx = tpl_ne[min(ne_cursor, len(tpl_ne) - 1)]
                ne_cursor += 1
            elif not is_non_empty(p) and tpl_empty:
                tpl_idx = tpl_empty[min(empty_cursor, len(tpl_empty) - 1)]
                empty_cursor += 1
            else:
                tpl_idx = min(p_idx, len(tpl_paras) - 1)

            cell_prof = self._build_para_profile(tpl_paras[tpl_idx], p_idx, False, {})
            self._apply_matched_paragraph_format(
                p=p,
                matched=cell_prof,
                tpl_style_ids=tpl_style_ids,
                preserve_inline_emphasis=preserve_inline_emphasis,
                fallback_rpr=fallback_rpr,
            )

    @staticmethod
    def _match_template_table(tpl_doc: Document, tgt_table: Any, t_idx: int) -> Optional[Any]:
        if not tpl_doc.tables:
            return None
        tgt_cols = len(tgt_table.columns)
        # Prefer exact column-count match at nearest index (e.g. 2-col signature table -> 2-col signature table)
        if t_idx < len(tpl_doc.tables) and len(tpl_doc.tables[t_idx].columns) == tgt_cols:
            return tpl_doc.tables[t_idx]
        for candidate in reversed(tpl_doc.tables):
            if len(candidate.columns) == tgt_cols:
                return candidate
        return tpl_doc.tables[min(t_idx, len(tpl_doc.tables) - 1)]
