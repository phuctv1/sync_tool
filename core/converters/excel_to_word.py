"""Excel (.xlsx) to Word (.docx) converter supporting editable and exact-layout 1-page-per-sheet modes."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
import re
import tempfile
from typing import Any, Callable, Optional

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import load_workbook
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

from core.converters.beautifier import beautify_word_document
from core.exceptions import UnsupportedFormatError
from core.models import ConversionSummary, ExcelToWordOptions
from core.zipper import zip_folder


ConvertProgressCallback = Callable[[int, int, str], None]

_INVALID_FILENAME_RE = re.compile(r'[\\/:*?"<>|]+')

_H_ALIGN_MAP = {
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "centerContinuous": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
}

_V_ALIGN_MAP = {
    "center": WD_ALIGN_VERTICAL.CENTER,
    "bottom": WD_ALIGN_VERTICAL.BOTTOM,
    "top": WD_ALIGN_VERTICAL.TOP,
}


def _safe_filename(name: str) -> str:
    cleaned = _INVALID_FILENAME_RE.sub("_", name).strip()
    return cleaned or "Sheet"


def _hex_from_openpyxl_color(color_obj: Any) -> Optional[str]:
    if color_obj is None:
        return None
    if getattr(color_obj, "type", None) == "rgb" and color_obj.rgb:
        rgb = str(color_obj.rgb)
        if len(rgb) == 8:
            rgb = rgb[2:]
        if len(rgb) == 6 and rgb.upper() != "000000":
            return rgb.upper()
        if len(rgb) == 6:
            return rgb.upper()
    return None


def _format_cell_display(cell_val: Any, number_format: Optional[str]) -> str:
    if cell_val is None:
        return ""
    if isinstance(cell_val, (int, float)) and number_format and "," in number_format:
        if isinstance(cell_val, int) or float(cell_val).is_integer():
            return f"{int(cell_val):,}"
        return f"{cell_val:,.2f}"
    return str(cell_val)


def _apply_section_page_setup(section: Any, ws: Any) -> None:
    is_landscape = getattr(ws.page_setup, "orientation", None) == "landscape"
    if is_landscape:
        section.orientation = WD_ORIENT.LANDSCAPE
        if section.page_width < section.page_height:
            section.page_width, section.page_height = section.page_height, section.page_width
    else:
        section.orientation = WD_ORIENT.PORTRAIT
        if section.page_width > section.page_height:
            section.page_width, section.page_height = section.page_height, section.page_width

    section.top_margin = Inches(0.45)
    section.bottom_margin = Inches(0.45)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)


def _crop_excel_image(xl_img: Any) -> tuple[BytesIO, int, int]:
    raw_bytes = xl_img._data()
    pil_img = PILImage.open(BytesIO(raw_bytes))
    w_px, h_px = pil_img.size

    anchor = getattr(xl_img, "anchor", None)
    pic = getattr(anchor, "pic", None)
    blip_fill = getattr(pic, "blipFill", None) if pic is not None else None
    src_rect = getattr(blip_fill, "srcRect", None) if blip_fill is not None else None

    if src_rect is not None:
        l_pct = max(0.0, (src_rect.l or 0) / 100000.0)
        t_pct = max(0.0, (src_rect.t or 0) / 100000.0)
        r_pct = max(0.0, (src_rect.r or 0) / 100000.0)
        b_pct = max(0.0, (src_rect.b or 0) / 100000.0)
        left = round(w_px * l_pct)
        top = round(h_px * t_pct)
        right = round(w_px * max(l_pct + 0.01, 1.0 - r_pct))
        bottom = round(h_px * max(t_pct + 0.01, 1.0 - b_pct))
        pil_img = pil_img.crop((left, top, right, bottom))
        w_px, h_px = pil_img.size

    out_stream = BytesIO()
    if pil_img.mode not in ("RGB", "RGBA"):
        pil_img = pil_img.convert("RGBA")
    pil_img.save(out_stream, format="PNG")
    out_stream.seek(0)
    return out_stream, max(w_px, 1), max(h_px, 1)


def _estimate_excel_image_inches(
    xl_img: Any,
    ws: Any,
    w_px: int,
    h_px: int,
    max_w_in: float,
) -> tuple[float, float]:
    anchor = getattr(xl_img, "anchor", None)
    width_in: Optional[float] = None

    if isinstance(anchor, OneCellAnchor) and getattr(anchor, "ext", None) is not None:
        width_in = (anchor.ext.cx or 0) / 914400.0
    elif isinstance(anchor, TwoCellAnchor):
        total_chars = 0.0
        for c_idx in range(anchor._from.col + 1, anchor.to.col + 2):
            col_dim = ws.column_dimensions.get(get_column_letter(c_idx))
            total_chars += col_dim.width if (col_dim is not None and col_dim.width) else 8.43
        width_in = total_chars * 0.082

    if not width_in or width_in <= 0.1:
        width_in = min(max_w_in, w_px / 96.0)

    width_in = min(width_in, max_w_in)
    height_in = width_in * (h_px / w_px)
    return width_in, height_in


def _set_table_borders_none(table: Any) -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is not None:
        tbl_pr.remove(borders)
    new_borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        new_borders.append(el)
    tbl_pr.append(new_borders)


def _set_cell_shading(cell: Any, hex_rgb: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    old_shd = tc_pr.find(qn("w:shd"))
    if old_shd is not None:
        tc_pr.remove(old_shd)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_rgb)
    tc_pr.append(shd)


def _apply_cell_text_style(run: Any, paragraph: Any, cell_obj: Any, font_scale: float = 1.0) -> None:
    f = getattr(cell_obj, "font", None)
    if f is not None:
        if f.name:
            run.font.name = f.name
        if f.size:
            run.font.size = Pt(max(8.0, round(float(f.size) * font_scale, 1)))
        run.bold = bool(f.bold)
        run.italic = bool(f.italic)
        run.underline = bool(f.underline)
        rgb = _hex_from_openpyxl_color(f.color)
        if rgb and rgb != "000000":
            run.font.color.rgb = RGBColor.from_string(rgb)

    al = getattr(cell_obj, "alignment", None)
    if al is not None and al.horizontal in _H_ALIGN_MAP:
        paragraph.alignment = _H_ALIGN_MAP[al.horizontal]


def _render_sheet_editable(doc: Document, section: Any, ws_val: Any, ws_raw: Any, opts: ExcelToWordOptions) -> None:
    _apply_section_page_setup(section, ws_raw)
    max_w_in = (int(section.page_width) - int(section.left_margin) - int(section.right_margin)) / 914400.0
    max_h_in = (int(section.page_height) - int(section.top_margin) - int(section.bottom_margin)) / 914400.0

    # 1. Collect embedded images keyed by 1-based start row
    images_by_row: dict[int, list[tuple[BytesIO, float, float]]] = {}
    total_img_h = 0.0
    if opts.include_images:
        for xl_img in getattr(ws_raw, "_images", []) or []:
            anchor = getattr(xl_img, "anchor", None)
            row_1 = 1
            if isinstance(anchor, (OneCellAnchor, TwoCellAnchor)):
                row_1 = anchor._from.row + 1
            png_stream, w_px, h_px = _crop_excel_image(xl_img)
            w_in, h_in = _estimate_excel_image_inches(xl_img, ws_raw, w_px, h_px, max_w_in)
            images_by_row.setdefault(row_1, []).append((png_stream, w_in, h_in))
            total_img_h += h_in + 0.12

    # 2. Discover populated rows and merged cell lookup
    merged_tl: dict[tuple[int, int], tuple[int, int]] = {}
    merged_skip: set[tuple[int, int]] = set()
    for rng in ws_raw.merged_cells.ranges:
        merged_tl[(rng.min_row, rng.min_col)] = (rng.max_row, rng.max_col)
        for rr in range(rng.min_row, rng.max_row + 1):
            for cc in range(rng.min_col, rng.max_col + 1):
                if (rr, cc) != (rng.min_row, rng.min_col):
                    merged_skip.add((rr, cc))

    max_row = ws_raw.max_row or 1
    max_col = ws_raw.max_column or 1

    def row_entries(r: int) -> list[tuple[int, int, Any, Any]]:
        """Return [(min_c, max_c, display_val, style_cell)] for non-empty items in row r."""
        entries: list[tuple[int, int, Any, Any]] = []
        for c in range(1, max_col + 1):
            if (r, c) in merged_skip:
                continue
            raw_cell = ws_raw.cell(row=r, column=c)
            val_cell = ws_val.cell(row=r, column=c)
            val = val_cell.value if val_cell.value is not None else raw_cell.value
            if val is not None and str(val).strip() != "":
                _, end_c = merged_tl.get((r, c), (r, c))
                entries.append((c, end_c, val, raw_cell))
        return entries

    def row_has_borders(r: int) -> bool:
        for c in range(1, max_col + 1):
            b = ws_raw.cell(row=r, column=c).border
            if b and any(getattr(getattr(b, side), "style", None) for side in ("top", "bottom", "left", "right")):
                return True
        return False

    # Estimate text height to scale images cleanly so entire sheet fits 1 page when fit_one_page_per_sheet=True
    populated_rows = [r for r in range(1, max_row + 1) if row_entries(r)]
    est_text_h = len(populated_rows) * 0.24 + 0.35
    img_scale = 1.0
    if opts.fit_one_page_per_sheet and total_img_h > 0:
        avail_for_images = max(1.5, max_h_in - est_text_h - 0.3)
        if total_img_h > avail_for_images:
            img_scale = avail_for_images / total_img_h

    # 3. Walk rows sequentially, interleaving images and classifying text/table/signature blocks
    r = 1
    rendered_anything = False
    while r <= max_row:
        if r in images_by_row:
            for png_stream, w_in, h_in in images_by_row[r]:
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(0)
                p_img.paragraph_format.space_after = Pt(4)
                p_img.add_run().add_picture(
                    png_stream,
                    width=Inches(max(0.5, w_in * img_scale)),
                    height=Inches(max(0.3, h_in * img_scale)),
                )
                rendered_anything = True

        entries = row_entries(r)
        if not entries:
            r += 1
            continue

        # Detect sparse 2-group signature block (e.g. left group + >=2 empty cols + right group, no borders)
        is_two_group = (
            len(entries) == 2
            and not row_has_borders(r)
            and (entries[1][0] - entries[0][1]) >= 3
        )
        if is_two_group:
            sig_rows: list[tuple[Optional[tuple[Any, Any]], Optional[tuple[Any, Any]]]] = []
            curr_r = r
            empty_streak = 0
            while curr_r <= max_row:
                if curr_r != r and curr_r in images_by_row:
                    break
                cur_ent = row_entries(curr_r)
                if not cur_ent:
                    empty_streak += 1
                    if empty_streak > 8:
                        break
                    sig_rows.append((None, None))
                    curr_r += 1
                    continue
                if len(cur_ent) == 2 and not row_has_borders(curr_r) and (cur_ent[1][0] - cur_ent[0][1]) >= 3:
                    empty_streak = 0
                    left_item = (_format_cell_display(cur_ent[0][2], cur_ent[0][3].number_format), cur_ent[0][3])
                    right_item = (_format_cell_display(cur_ent[1][2], cur_ent[1][3].number_format), cur_ent[1][3])
                    sig_rows.append((left_item, right_item))
                    curr_r += 1
                else:
                    break

            # Trim trailing empty rows from signature block
            while sig_rows and sig_rows[-1] == (None, None):
                sig_rows.pop()

            tbl = doc.add_table(rows=1, cols=2)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            _set_table_borders_none(tbl)
            col_w = Inches(max_w_in / 2.0)
            for c_idx in (0, 1):
                cell = tbl.rows[0].cells[c_idx]
                cell.width = col_w
                first_para = True
                for left_item, right_item in sig_rows:
                    item = left_item if c_idx == 0 else right_item
                    p = cell.paragraphs[0] if first_para else cell.add_paragraph()
                    first_para = False
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(1)
                    if item is not None:
                        txt, style_cell = item
                        run = p.add_run(txt)
                        _apply_cell_text_style(run, p, style_cell)
            rendered_anything = True
            r = curr_r
            continue

        # Detect single title/text line (no borders and only 1 populated cell/merged span)
        if len(entries) == 1 and not row_has_borders(r):
            _, _, val, style_cell = entries[0]
            txt = _format_cell_display(val, style_cell.number_format)
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(txt)
            _apply_cell_text_style(run, p, style_cell)
            rendered_anything = True
            r += 1
            continue

        # Otherwise: contiguous structured table block
        tbl_start = r
        tbl_end = r
        min_c = min(e[0] for e in entries)
        max_c_block = max(e[1] for e in entries)
        curr_r = r + 1
        while curr_r <= max_row and curr_r not in images_by_row:
            cur_ent = row_entries(curr_r)
            if not cur_ent:
                break
            if len(cur_ent) == 1 and not row_has_borders(curr_r):
                break
            min_c = min(min_c, min(e[0] for e in cur_ent))
            max_c_block = max(max_c_block, max(e[1] for e in cur_ent))
            tbl_end = curr_r
            curr_r += 1

        n_rows = tbl_end - tbl_start + 1
        n_cols = max_c_block - min_c + 1
        tbl = doc.add_table(rows=n_rows, cols=n_cols)
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

        # Proportional column widths
        raw_widths = []
        for c_idx in range(min_c, max_c_block + 1):
            cd = ws_raw.column_dimensions.get(get_column_letter(c_idx))
            raw_widths.append(cd.width if (cd is not None and cd.width) else 10.0)
        total_w = sum(raw_widths) or 1.0

        for rr in range(tbl_start, tbl_end + 1):
            for cc in range(min_c, max_c_block + 1):
                w_cell = tbl.cell(rr - tbl_start, cc - min_c)
                w_cell.width = Inches(max_w_in * (raw_widths[cc - min_c] / total_w))

                if (rr, cc) in merged_skip:
                    continue
                raw_cell = ws_raw.cell(row=rr, column=cc)
                val_cell = ws_val.cell(row=rr, column=cc)
                val = val_cell.value if val_cell.value is not None else raw_cell.value

                p = w_cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                if val is not None:
                    run = p.add_run(_format_cell_display(val, raw_cell.number_format))
                    _apply_cell_text_style(run, p, raw_cell)

                fill = getattr(raw_cell, "fill", None)
                if fill is not None and getattr(fill, "fill_type", None) == "solid":
                    bg_hex = _hex_from_openpyxl_color(fill.fgColor)
                    if bg_hex and bg_hex != "FFFFFF":
                        _set_cell_shading(w_cell, bg_hex)

                al = getattr(raw_cell, "alignment", None)
                if al is not None and al.vertical in _V_ALIGN_MAP:
                    w_cell.vertical_alignment = _V_ALIGN_MAP[al.vertical]

        # Apply merges within table block
        for (m_r1, m_c1), (m_r2, m_c2) in merged_tl.items():
            if tbl_start <= m_r1 and m_r2 <= tbl_end and min_c <= m_c1 and m_c2 <= max_c_block:
                try:
                    c_start = tbl.cell(m_r1 - tbl_start, m_c1 - min_c)
                    c_end = tbl.cell(m_r2 - tbl_start, m_c2 - min_c)
                    c_start.merge(c_end)
                except Exception:
                    pass

        rendered_anything = True
        r = tbl_end + 1

    # Handle any images placed below the last populated text row
    for img_r in sorted(k for k in images_by_row if k > max_row):
        for png_stream, w_in, h_in in images_by_row[img_r]:
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.add_run().add_picture(
                png_stream,
                width=Inches(max(0.5, w_in * img_scale)),
                height=Inches(max(0.3, h_in * img_scale)),
            )
            rendered_anything = True

    if not rendered_anything:
        doc.add_paragraph("")


def _render_sheets_exact_layout(
    source_path: Path,
    sheet_names: list[str],
    output_dir: Path,
    options: ExcelToWordOptions,
    progress_callback: Optional[ConvertProgressCallback],
) -> list[Path]:
    """Export each Excel sheet to 1-page PDF via Excel COM and render crisp 300-DPI Word pages."""
    try:
        import pypdfium2 as pdfium
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            "Chế độ 'Khớp bố cục trang in 100%' yêu cầu thư viện pywin32 và pypdfium2 trên Windows."
        ) from exc

    pythoncom.CoInitialize()
    excel_app = None
    workbook = None
    output_files: list[Path] = []
    temp_dir = tempfile.TemporaryDirectory()

    try:
        try:
            excel_app = win32com.client.DispatchEx("Excel.Application")
        except Exception as exc:
            raise RuntimeError(
                "Không thể khởi động Microsoft Excel COM để xuất bố cục trang in. "
                "Vui lòng cài đặt Microsoft Excel hoặc chọn chế độ 'Chỉnh sửa được'."
            ) from exc

        excel_app.Visible = False
        excel_app.DisplayAlerts = False
        excel_app.ScreenUpdating = False

        workbook = excel_app.Workbooks.Open(str(source_path.resolve()), ReadOnly=True)
        total = len(sheet_names)

        combined_doc = Document() if options.split_mode == "single_document" else None

        for idx, sname in enumerate(sheet_names, start=1):
            ws_com = workbook.Worksheets(sname)
            ws_com.PageSetup.Zoom = False
            ws_com.PageSetup.FitToPagesWide = 1
            ws_com.PageSetup.FitToPagesTall = 1

            pdf_path = Path(temp_dir.name) / f"sheet_{idx}.pdf"
            ws_com.ExportAsFixedFormat(0, str(pdf_path))

            pdf_doc = pdfium.PdfDocument(str(pdf_path))
            try:
                page = pdf_doc[0]
                pil_img = page.render(scale=300 / 72).to_pil()
                png_stream = BytesIO()
                pil_img.save(png_stream, format="PNG")
                png_stream.seek(0)
                img_w, img_h = pil_img.size
            finally:
                pdf_doc.close()

            target_doc = combined_doc if combined_doc is not None else Document()
            if combined_doc is not None and idx > 1:
                section = target_doc.add_section(WD_SECTION.NEW_PAGE)
            else:
                section = target_doc.sections[0]

            if img_w > img_h:
                section.orientation = WD_ORIENT.LANDSCAPE
                if section.page_width < section.page_height:
                    section.page_width, section.page_height = section.page_height, section.page_width
            else:
                section.orientation = WD_ORIENT.PORTRAIT
                if section.page_width > section.page_height:
                    section.page_width, section.page_height = section.page_height, section.page_width

            section.top_margin = Inches(0.1)
            section.bottom_margin = Inches(0.1)
            section.left_margin = Inches(0.1)
            section.right_margin = Inches(0.1)

            avail_w = (int(section.page_width) - int(section.left_margin) - int(section.right_margin)) / 914400.0
            avail_h = max(
                1.0,
                (int(section.page_height) - int(section.top_margin) - int(section.bottom_margin)) / 914400.0 - 0.15,
            )
            scale = min(avail_w / img_w, avail_h / img_h)
            disp_w = img_w * scale
            disp_h = img_h * scale

            p = target_doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.add_run().add_picture(png_stream, width=Inches(disp_w), height=Inches(disp_h))

            if combined_doc is None:
                out_file = output_dir / f"{source_path.stem} - {_safe_filename(sname)}.docx"
                target_doc.save(str(out_file))
                output_files.append(out_file)

            if progress_callback:
                progress_callback(idx, total, sname)

        if combined_doc is not None:
            out_file = output_dir / f"{source_path.stem}.docx"
            combined_doc.save(str(out_file))
            output_files.append(out_file)

        return output_files
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel_app is not None:
            try:
                excel_app.Quit()
            except Exception:
                pass
        temp_dir.cleanup()
        pythoncom.CoUninitialize()


def convert_excel_to_word(
    source_path: str | Path,
    sheet_names: Optional[list[str]],
    output_dir: str | Path,
    options: Optional[ExcelToWordOptions] = None,
    progress_callback: Optional[ConvertProgressCallback] = None,
) -> ConversionSummary:
    """Convert an Excel ``.xlsx`` workbook (N sheets) into N 1-page Word files or 1 N-page Word file."""
    src = Path(source_path).resolve()
    if src.suffix.lower() != ".xlsx":
        raise UnsupportedFormatError(
            f"Chuyển đổi Excel → Word chỉ hỗ trợ file .xlsx (nhận được '{src.suffix or 'không có đuôi'}')."
        )
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Không tìm thấy file Excel: {src}")

    opts = options or ExcelToWordOptions()
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    wb_raw = load_workbook(str(src), data_only=False)
    wb_val = load_workbook(str(src), data_only=True)
    try:
        available = list(wb_raw.sheetnames)
        selected_sheets = [s for s in (sheet_names or available) if s in wb_raw.sheetnames]
        if not selected_sheets:
            raise ValueError("Không có sheet hợp lệ nào được chọn để chuyển đổi.")

        if opts.render_mode == "exact_layout":
            wb_raw.close()
            wb_val.close()
            output_files = _render_sheets_exact_layout(
                source_path=src,
                sheet_names=selected_sheets,
                output_dir=out_dir,
                options=opts,
                progress_callback=progress_callback,
            )
        else:
            output_files: list[Path] = []
            combined_doc = Document() if opts.split_mode == "single_document" else None
            total = len(selected_sheets)

            for idx, sname in enumerate(selected_sheets, start=1):
                ws_raw = wb_raw[sname]
                ws_val = wb_val[sname]

                target_doc = combined_doc if combined_doc is not None else Document()
                if combined_doc is not None and idx > 1:
                    section = target_doc.add_section(WD_SECTION.NEW_PAGE)
                else:
                    section = target_doc.sections[0]

                _render_sheet_editable(
                    doc=target_doc,
                    section=section,
                    ws_val=ws_val,
                    ws_raw=ws_raw,
                    opts=opts,
                )

                if combined_doc is None:
                    if opts.beautify_format:
                        beautify_word_document(
                            target_doc,
                            is_exact_layout=False,
                            fit_one_page_per_section=opts.fit_one_page_per_sheet,
                        )
                    out_file = out_dir / f"{src.stem} - {_safe_filename(sname)}.docx"
                    target_doc.save(str(out_file))
                    output_files.append(out_file)

                if progress_callback:
                    progress_callback(idx, total, sname)

            if combined_doc is not None:
                if opts.beautify_format:
                    beautify_word_document(
                        combined_doc,
                        is_exact_layout=False,
                        fit_one_page_per_section=opts.fit_one_page_per_sheet,
                    )
                out_file = out_dir / f"{src.stem}.docx"
                combined_doc.save(str(out_file))
                output_files.append(out_file)
    finally:
        try:
            wb_raw.close()
        except Exception:
            pass
        try:
            wb_val.close()
        except Exception:
            pass

    zip_path: Optional[Path] = None
    if opts.auto_zip and output_files:
        zip_path = zip_folder(source_dir=out_dir, zip_path=opts.zip_output_path, include_root_dir=True)

    return ConversionSummary(
        source_path=src,
        output_dir=out_dir,
        output_files=output_files,
        item_count=len(selected_sheets),
        zip_path=zip_path,
    )
