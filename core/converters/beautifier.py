"""Post-conversion format beautifier for Word (.docx) and Excel (.xlsx) outputs."""

from __future__ import annotations

import math 
from typing import Any, Optional

from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.fill import Blip, BlipFillProperties
from openpyxl.drawing.geometry import PresetGeometry2D
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.picture import PictureFrame
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

_WP_EXTENT = f"{{{_WP_NS}}}extent"
_A_XFRM = f"{{{_A_NS}}}xfrm"
_A_EXT = f"{{{_A_NS}}}ext"
_A_LN = f"{{{_A_NS}}}ln"
_A_SOLID_FILL = f"{{{_A_NS}}}solidFill"
_A_SRGB_CLR = f"{{{_A_NS}}}srgbClr"
_A_EFFECT_LST = f"{{{_A_NS}}}effectLst"
_PIC_SPPR = f"{{{_PIC_NS}}}spPr"

_NAVY_HEX = "1F4E79"
_SUBTLE_BORDER_HEX = "CBD5E1"
_OUTER_BORDER_HEX = "94A3B8"
_ZEBRA_HEX = "F8FAFC"
_IMG_BORDER_HEX = "D0D7DE"


# ======================================================================
# Word (.docx) Beautifier
# ======================================================================
def _is_borderless_word_table(table: Any) -> bool:
    tbl_pr = table._tbl.find(qn("w:tblPr"))
    if tbl_pr is None:
        return False
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        return False
    sides = [borders.find(qn(f"w:{s}")) for s in ("top", "left", "bottom", "right", "insideH", "insideV")]
    non_none = [el for el in sides if el is not None]
    if not non_none:
        return False
    return all(el.get(qn("w:val")) in ("none", "nil") for el in non_none)


def _set_word_table_borders_refined(table: Any) -> None:
    tbl_pr = table._tbl.tblPr
    old_b = tbl_pr.find(qn("w:tblBorders"))
    if old_b is not None:
        tbl_pr.remove(old_b)

    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        is_outer = side in ("top", "left", "bottom", "right")
        el.set(qn("w:sz"), "6" if is_outer else "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), _OUTER_BORDER_HEX if is_outer else _SUBTLE_BORDER_HEX)
        borders.append(el)
    tbl_pr.append(borders)


def _set_word_table_cell_padding(table: Any, top_dxa: int = 80, side_dxa: int = 120) -> None:
    tbl_pr = table._tbl.tblPr
    old_mar = tbl_pr.find(qn("w:tblCellMar"))
    if old_mar is not None:
        tbl_pr.remove(old_mar)

    mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", top_dxa), ("bottom", top_dxa), ("left", side_dxa), ("right", side_dxa)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tbl_pr.append(mar)


def _set_word_cell_shading(cell: Any, hex_rgb: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    old = tc_pr.find(qn("w:shd"))
    if old is not None:
        tc_pr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_rgb)
    tc_pr.append(shd)


def _get_word_cell_shading(cell: Any) -> Optional[str]:
    tc_pr = cell._tc.find(qn("w:tcPr"))
    if tc_pr is None:
        return None
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        return None
    val = shd.get(qn("w:fill"))
    return val.upper() if val and val.lower() not in ("auto", "clear", "ffffff") else None


def _add_word_image_frame(drawing_el: Any) -> None:
    sp_pr = drawing_el.find(".//" + _PIC_SPPR)
    if sp_pr is None:
        return
    if sp_pr.find(_A_LN) is not None:
        return
    ln = OxmlElement("a:ln")
    ln.set("w", "9525")  # 0.75 pt subtle hairline frame
    fill = OxmlElement("a:solidFill")
    clr = OxmlElement("a:srgbClr")
    clr.set("val", _IMG_BORDER_HEX)
    fill.append(clr)
    ln.append(fill)

    eff = sp_pr.find(_A_EFFECT_LST)
    if eff is not None:
        eff.addprevious(ln)
    else:
        sp_pr.append(ln)


def _snap_word_image_width(drawing_el: Any, target_cx: int) -> None:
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

    # Align wide images cleanly to full printable width without stretching tiny icons
    if orig_cx < int(target_cx * 0.65) or orig_cx == target_cx:
        return
    new_cy = max(1, round(orig_cy * (target_cx / orig_cx)))
    wp_ext.set("cx", str(target_cx))
    wp_ext.set("cy", str(new_cy))

    for sp_pr in drawing_el.findall(".//" + _PIC_SPPR):
        xfrm = sp_pr.find(_A_XFRM)
        if xfrm is not None:
            a_ext = xfrm.find(_A_EXT)
            if a_ext is not None:
                a_ext.set("cx", str(target_cx))
                a_ext.set("cy", str(new_cy))


def beautify_word_document(
    doc: Any,
    is_exact_layout: bool = False,
    fit_one_page_per_section: bool = True,
) -> None:
    """Polish spacing, typography, table borders/padding/headers, and image alignment in a Word doc."""
    if is_exact_layout:
        return

    # 1. Clean default Normal style line spacing
    try:
        normal_pf = doc.styles["Normal"].paragraph_format
        if normal_pf.line_spacing is None:
            normal_pf.line_spacing = 1.15
    except Exception:
        pass

    # Compute printable width from first section
    printable_emu = int(Inches(7.0))
    if doc.sections:
        sec = doc.sections[0]
        if sec.page_width and sec.left_margin is not None and sec.right_margin is not None:
            printable_emu = int(sec.page_width) - int(sec.left_margin) - int(sec.right_margin)

    # 2. Polish paragraphs & images
    for p in doc.paragraphs:
        drawings = p._p.findall(".//" + qn("w:drawing"))
        if drawings:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(5)
            for d in drawings:
                _add_word_image_frame(d)
                if not fit_one_page_per_section:
                    _snap_word_image_width(d, printable_emu)
            continue

        txt = (p.text or "").strip()
        if not txt:
            continue

        pf = p.paragraph_format
        if pf.line_spacing is None:
            pf.line_spacing = 1.15
        if pf.space_after is None:
            pf.space_after = Pt(4)

        # Polish title / heading-like paragraphs (bold/short or Heading style)
        sname = (p.style.name if p.style else "") or ""
        is_heading = sname.lower().startswith("heading") or sname.lower() in ("title", "subtitle")
        text_runs = [r for r in p.runs if (r.text or "").strip()]
        all_bold = bool(text_runs) and all(r.bold for r in text_runs)
        is_title_like = is_heading or (all_bold and len(txt) <= 120 and (p.alignment == WD_ALIGN_PARAGRAPH.CENTER or txt.isupper()))
        if is_title_like:
            pf.keep_with_next = True
            pf.space_before = Pt(6)
            pf.space_after = Pt(5)
            for r in text_runs:
                if r.font.color is None or r.font.color.rgb is None:
                    r.font.color.rgb = RGBColor.from_string(_NAVY_HEX)

    # 3. Polish tables (distinguishing borderless signature blocks from data tables)
    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        is_sig = _is_borderless_word_table(table)

        if is_sig:
            n_cols = len(table.columns) or 1
            col_w = Inches((printable_emu / 914400.0) / n_cols)
            for row in table.rows:
                tr_pr = row._tr.get_or_add_trPr()
                if tr_pr.find(qn("w:cantSplit")) is None:
                    tr_pr.append(OxmlElement("w:cantSplit"))
                for cell in row.cells:
                    cell.width = col_w
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                    for p in cell.paragraphs:
                        p.paragraph_format.line_spacing = 1.15
            continue

        # Data table polish
        _set_word_table_borders_refined(table)
        _set_word_table_cell_padding(table, top_dxa=75, side_dxa=110)

        for r_idx, row in enumerate(table.rows):
            tr_pr = row._tr.get_or_add_trPr()
            if tr_pr.find(qn("w:cantSplit")) is None:
                tr_pr.append(OxmlElement("w:cantSplit"))
            if r_idx == 0 and tr_pr.find(qn("w:tblHeader")) is None:
                tr_pr.append(OxmlElement("w:tblHeader"))

            row_has_custom_fill = any(_get_word_cell_shading(c) is not None for c in row.cells)

            for cell in row.cells:
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if r_idx == 0 and not row_has_custom_fill:
                    _set_word_cell_shading(cell, _NAVY_HEX)
                    for p in cell.paragraphs:
                        p.paragraph_format.space_before = Pt(1)
                        p.paragraph_format.space_after = Pt(1)
                        for run in p.runs:
                            run.bold = True
                            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                elif r_idx > 0 and not row_has_custom_fill and r_idx % 2 == 1:
                    _set_word_cell_shading(cell, _ZEBRA_HEX)


# ======================================================================
# Excel (.xlsx) Beautifier
# ======================================================================
def _has_any_border(cell: Any) -> bool:
    b = getattr(cell, "border", None)
    if b is None:
        return False
    return any(getattr(getattr(b, side), "style", None) for side in ("top", "bottom", "left", "right"))


def _has_custom_fill(cell: Any) -> bool:
    fill = getattr(cell, "fill", None)
    if fill is None or getattr(fill, "fill_type", None) != "solid":
        return False
    rgb = str(getattr(fill.fgColor, "rgb", "") or "")
    return bool(rgb) and not rgb.upper().endswith("FFFFFF") and rgb != "00000000"


def beautify_excel_workbook(wb: Any) -> None:
    """Polish column widths, row heights, table headers/borders/zebra striping, and image framing."""
    thin_gray = Side(border_style="thin", color=_SUBTLE_BORDER_HEX)
    med_navy = Side(border_style="medium", color=_NAVY_HEX)
    body_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    header_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=med_navy)

    header_fill = PatternFill("solid", fgColor=_NAVY_HEX)
    zebra_fill = PatternFill("solid", fgColor=_ZEBRA_HEX)

    for ws in wb.worksheets:
        if ws.views.sheetView:
            ws.views.sheetView[0].showGridLines = True

        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = 0.4
        ws.page_margins.right = 0.4
        ws.page_margins.top = 0.5
        ws.page_margins.bottom = 0.5

        # Group contiguous bordered rows into tables for clean header & zebra polish
        max_row = ws.max_row or 1
        max_col = ws.max_column or 1

        bordered_rows: set[int] = set()
        for r in range(1, max_row + 1):
            if any(_has_any_border(ws.cell(row=r, column=c)) for c in range(1, max_col + 1)):
                bordered_rows.add(r)

        # Identify start of each contiguous bordered table block
        table_header_rows: set[int] = set()
        table_row_index: dict[int, int] = {}
        block_idx = 0
        for r in range(1, max_row + 1):
            if r in bordered_rows:
                if (r - 1) not in bordered_rows:
                    table_header_rows.add(r)
                    block_idx = 0
                else:
                    block_idx += 1
                table_row_index[r] = block_idx

        # Polish cells & track column widths
        col_widths: dict[int, float] = {}
        for r in range(1, max_row + 1):
            is_tbl_row = r in bordered_rows
            is_tbl_hdr = r in table_header_rows
            tbl_custom_hdr = is_tbl_hdr and any(_has_custom_fill(ws.cell(row=r, column=c)) for c in range(1, max_col + 1))

            row_max_lines = 1
            row_max_font_pt = 11.0

            for c in range(1, max_col + 1):
                cell = ws.cell(row=r, column=c)
                val = cell.value

                cur_font = cell.font or Font()
                f_size = float(cur_font.size or 11)
                row_max_font_pt = max(row_max_font_pt, f_size)

                cur_align = cell.alignment or Alignment()
                h_align = cur_align.horizontal or "left"

                if is_tbl_row:
                    if is_tbl_hdr:
                        cell.border = header_border
                        if not tbl_custom_hdr:
                            cell.fill = header_fill
                            cell.font = Font(
                                name=cur_font.name or "Segoe UI",
                                size=max(f_size, 11),
                                bold=True,
                                color="FFFFFF",
                            )
                            h_align = "center"
                    else:
                        cell.border = body_border
                        if not _has_custom_fill(cell) and (table_row_index.get(r, 0) % 2 == 1):
                            cell.fill = zebra_fill
                    cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
                elif val is not None:
                    # Standalone heading / paragraph polish
                    if cur_font.bold and f_size >= 12:
                        color_rgb = str(getattr(cur_font.color, "rgb", "") or "")
                        if not color_rgb or color_rgb.endswith("000000"):
                            cell.font = Font(
                                name=cur_font.name or "Segoe UI",
                                size=f_size,
                                bold=True,
                                italic=bool(cur_font.italic),
                                color=_NAVY_HEX,
                            )
                    cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)

                if val is not None:
                    text = str(val)
                    longest_line = max((len(line) for line in text.splitlines()), default=0)
                    # Skip super-wide merged title cells when computing individual column width
                    is_merged_wide = any(
                        rng.min_row == r and rng.min_col == c and (rng.max_col - rng.min_col) >= 2
                        for rng in ws.merged_cells.ranges
                    )
                    if not is_merged_wide:
                        needed = min(48.0, max(12.0, longest_line + 4.0))
                        col_widths[c] = max(col_widths.get(c, 12.0), needed)

                    est_col_w = col_widths.get(c, 36.0) if not is_merged_wide else 80.0
                    wrapped = sum(max(1, math.ceil(len(line) / max(est_col_w - 2, 8))) for line in text.splitlines())
                    row_max_lines = max(row_max_lines, wrapped)

            if any(ws.cell(row=r, column=c).value is not None for c in range(1, max_col + 1)) or is_tbl_row:
                base_h = row_max_lines * (row_max_font_pt + 5.5) + 8.0
                if is_tbl_hdr:
                    base_h = max(base_h, 26.0)
                ws.row_dimensions[r].height = max(21.0, base_h)

        for c, width in col_widths.items():
            letter = get_column_letter(c)
            existing_w = ws.column_dimensions[letter].width or 0.0
            ws.column_dimensions[letter].width = max(existing_w, width)

        # Align & frame embedded images cleanly
        for idx, xl_img in enumerate(getattr(ws, "_images", []) or [], start=1):
            anchor = getattr(xl_img, "anchor", None)
            if isinstance(anchor, (OneCellAnchor, TwoCellAnchor)):
                if anchor._from.col == 0 and anchor._from.colOff == 0:
                    anchor._from.colOff = 95250  # 0.1" left margin breathing room
                if getattr(anchor, "pic", None) is None:
                    pic = PictureFrame(
                        blipFill=BlipFillProperties(blip=Blip(cstate="print")),
                        spPr=GraphicalProperties(),
                    )
                    pic.nvPicPr.cNvPr.id = idx
                    pic.nvPicPr.cNvPr.name = f"Image {idx}"
                    pic.spPr.prstGeom = PresetGeometry2D(prst="rect")
                    anchor.pic = pic
                if anchor.pic.spPr is None:
                    anchor.pic.spPr = GraphicalProperties()
                if anchor.pic.spPr.ln is None:
                    anchor.pic.spPr.ln = LineProperties(w=9525, solidFill=_IMG_BORDER_HEX)
