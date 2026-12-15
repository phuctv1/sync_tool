"""Word (.docx) to Excel (.xlsx) converter preserving text, styles, tables, merges, and cropped images."""

from __future__ import annotations

from io import BytesIO
import math
from pathlib import Path
import re
from typing import Any, Callable, Optional

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

from core.converters.beautifier import beautify_excel_workbook
from core.exceptions import UnsupportedFormatError
from core.models import ConversionSummary, WordToExcelOptions
from core.zipper import zip_folder


ConvertProgressCallback = Callable[[int, int, str], None]

_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

_WP_EXTENT = f"{{{_WP_NS}}}extent"
_A_SRC_RECT = f"{{{_A_NS}}}srcRect"
_PIC_BLIP_FILL = f"{{{_PIC_NS}}}blipFill"

_INVALID_SHEET_CHARS_RE = re.compile(r"[\\/*?:\[\]]+")

_WD_TO_XL_ALIGN = {
    WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.RIGHT: "right",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    WD_ALIGN_PARAGRAPH.LEFT: "left",
}


def _safe_sheet_name(raw_name: str, existing: set[str]) -> str:
    cleaned = _INVALID_SHEET_CHARS_RE.sub(" ", raw_name).strip() or "Sheet"
    base = cleaned[:31]
    candidate = base
    counter = 1
    while candidate.lower() in existing:
        suffix = f" ({counter})"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        counter += 1
    existing.add(candidate.lower())
    return candidate


def _extract_docx_run_style(p: Paragraph) -> tuple[Optional[str], Optional[float], bool, bool, Optional[str]]:
    font_name = None
    font_size = None
    bold = False
    italic = False
    color_hex = None

    for r in p.runs:
        if not (r.text or "").strip():
            continue
        if r.font.name:
            font_name = r.font.name
        if r.font.size is not None:
            font_size = float(r.font.size.pt)
        if r.bold:
            bold = True
        if r.italic:
            italic = True
        if r.font.color is not None and r.font.color.rgb is not None:
            color_hex = str(r.font.color.rgb)
        break

    if font_name is None and p.style and p.style.font and p.style.font.name:
        font_name = p.style.font.name
    if font_size is None and p.style and p.style.font and p.style.font.size is not None:
        font_size = float(p.style.font.size.pt)
    if not bold and p.style and p.style.font and p.style.font.bold:
        bold = True

    return font_name, font_size, bold, italic, color_hex


def _extract_cropped_docx_image(drawing_el: Any, doc: Document) -> Optional[tuple[BytesIO, int, int]]:
    blip = drawing_el.find(".//" + f"{{{_A_NS}}}blip")
    if blip is None:
        return None
    rid = blip.get(qn("r:embed"))
    if not rid or rid not in doc.part.rels:
        return None

    rel = doc.part.rels[rid]
    if rel.is_external:
        return None
    raw_bytes = rel.target_part.blob

    pil_img = PILImage.open(BytesIO(raw_bytes))
    w_px, h_px = pil_img.size

    blip_fill = drawing_el.find(".//" + _PIC_BLIP_FILL)
    src_rect = blip_fill.find(_A_SRC_RECT) if blip_fill is not None else None
    if src_rect is not None:
        def _pct(attr: str) -> float:
            try:
                return max(0.0, int(src_rect.get(attr) or 0) / 100000.0)
            except ValueError:
                return 0.0

        l_p, t_p, r_p, b_p = _pct("l"), _pct("t"), _pct("r"), _pct("b")
        left = round(w_px * l_p)
        top = round(h_px * t_p)
        right = round(w_px * max(l_p + 0.01, 1.0 - r_p))
        bottom = round(h_px * max(t_p + 0.01, 1.0 - b_p))
        pil_img = pil_img.crop((left, top, right, bottom))
        w_px, h_px = pil_img.size

    wp_ext = drawing_el.find(".//" + _WP_EXTENT)
    if wp_ext is not None and wp_ext.get("cx") and wp_ext.get("cy"):
        try:
            cx_emu = int(wp_ext.get("cx"))
            cy_emu = int(wp_ext.get("cy"))
        except ValueError:
            cx_emu = w_px * 9525
            cy_emu = h_px * 9525
    else:
        cx_emu = w_px * 9525
        cy_emu = h_px * 9525

    out = BytesIO()
    if pil_img.mode not in ("RGB", "RGBA"):
        pil_img = pil_img.convert("RGBA")
    pil_img.save(out, format="PNG")
    out.seek(0)
    return out, max(cx_emu, 91440), max(cy_emu, 91440)


def _write_paragraph_to_sheet(
    ws: Any,
    row_cursor: int,
    p: Paragraph,
    doc: Document,
    include_images: bool,
    col_span: int = 8,
) -> int:
    text = (p.text or "").strip()
    if text:
        cell = ws.cell(row=row_cursor, column=1, value=text)
        font_name, font_size, bold, italic, color_hex = _extract_docx_run_style(p)
        cell.font = Font(
            name=font_name or "Calibri",
            size=font_size or 11,
            bold=bold,
            italic=italic,
            color=color_hex or "000000",
        )
        h_align = _WD_TO_XL_ALIGN.get(p.alignment, "left")
        cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)

        if h_align == "center" and col_span > 1:
            ws.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=col_span)

        lines = max(1, math.ceil(len(text) / 85))
        ws.row_dimensions[row_cursor].height = max(20.0, lines * ((font_size or 11) + 6))
        row_cursor += 1

    if include_images:
        for drawing in p._p.findall(".//" + qn("w:drawing")):
            extracted = _extract_cropped_docx_image(drawing, doc)
            if extracted is None:
                continue
            png_stream, cx_emu, cy_emu = extracted
            xl_img = XLImage(png_stream)
            xl_img.anchor = OneCellAnchor(
                _from=AnchorMarker(col=0, colOff=0, row=row_cursor - 1, rowOff=0),
                ext=XDRPositiveSize2D(cx=cx_emu, cy=cy_emu),
            )
            ws.add_image(xl_img)
            rows_occupied = max(2, math.ceil((cy_emu / 12700.0) / 15.0) + 1)
            row_cursor += rows_occupied

    return row_cursor


def _write_table_to_sheet(ws: Any, row_cursor: int, table: Table) -> int:
    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    n_rows = len(table.rows)
    n_cols = len(table.columns) if table.rows else 0
    if n_rows == 0 or n_cols == 0:
        return row_cursor

    rows_cells = [row.cells for row in table.rows]
    seen_tcs: set[Any] = set()
    for r_idx, row_cells in enumerate(rows_cells):
        excel_r = row_cursor + r_idx
        max_lines = 1
        for c_idx, tc_cell in enumerate(row_cells):
            excel_c = c_idx + 1
            tc_el = tc_cell._tc
            xl_cell = ws.cell(row=excel_r, column=excel_c)
            xl_cell.border = border

            if tc_el in seen_tcs:
                continue
            seen_tcs.add(tc_el)

            cell_text = "\n".join(p.text for p in tc_cell.paragraphs).strip()
            xl_cell.value = cell_text if cell_text else None
            if cell_text:
                max_lines = max(max_lines, cell_text.count("\n") + 1)

            # Font & alignment from first non-empty paragraph
            sample_p = next((p for p in tc_cell.paragraphs if p.text.strip()), tc_cell.paragraphs[0] if tc_cell.paragraphs else None)
            if sample_p is not None:
                font_name, font_size, bold, italic, color_hex = _extract_docx_run_style(sample_p)
                xl_cell.font = Font(
                    name=font_name or "Calibri",
                    size=font_size or 11,
                    bold=bold,
                    italic=italic,
                    color=color_hex or "000000",
                )
                h_align = _WD_TO_XL_ALIGN.get(sample_p.alignment, "left")
                xl_cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)

            # Cell shading
            tc_pr = tc_cell._tc.find(qn("w:tcPr"))
            if tc_pr is not None:
                shd = tc_pr.find(qn("w:shd"))
                if shd is not None:
                    fill_hex = shd.get(qn("w:fill"))
                    if fill_hex and fill_hex.lower() not in ("auto", "clear", "ffffff"):
                        xl_cell.fill = PatternFill("solid", fgColor=fill_hex.upper())

            # Adjust column width based on content length
            col_letter = get_column_letter(excel_c)
            cur_w = ws.column_dimensions[col_letter].width or 14.0
            needed_w = min(45.0, max(cur_w, len(cell_text.split("\n")[0]) + 4 if cell_text else 14.0))
            ws.column_dimensions[col_letter].width = needed_w

        ws.row_dimensions[excel_r].height = max(20.0, max_lines * 16.0)

    # Apply horizontal / vertical merges matching python-docx cell XML elements
    merged_groups: dict[Any, tuple[int, int, int, int]] = {}
    for r_idx, row_cells in enumerate(rows_cells):
        for c_idx, tc_cell in enumerate(row_cells):
            tc_el = tc_cell._tc
            if tc_el not in merged_groups:
                merged_groups[tc_el] = (r_idx, c_idx, r_idx, c_idx)
            else:
                r1, c1, r2, c2 = merged_groups[tc_el]
                merged_groups[tc_el] = (min(r1, r_idx), min(c1, c_idx), max(r2, r_idx), max(c2, c_idx))

    for r1, c1, r2, c2 in merged_groups.values():
        if r1 != r2 or c1 != c2:
            ws.merge_cells(
                start_row=row_cursor + r1,
                start_column=c1 + 1,
                end_row=row_cursor + r2,
                end_column=c2 + 1,
            )

    return row_cursor + n_rows + 1


def convert_word_to_excel(
    source_path: str | Path,
    output_dir: str | Path,
    options: Optional[WordToExcelOptions] = None,
    progress_callback: Optional[ConvertProgressCallback] = None,
) -> ConversionSummary:
    """Convert a Word ``.docx`` file into an Excel ``.xlsx`` workbook (1 sheet or split sheets)."""
    src = Path(source_path).resolve()
    if src.suffix.lower() != ".docx":
        raise UnsupportedFormatError(
            f"Chuyển đổi Word → Excel chỉ hỗ trợ file .docx (nhận được '{src.suffix or 'không có đuôi'}')."
        )
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"Không tìm thấy file Word: {src}")

    opts = options or WordToExcelOptions()
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = Document(str(src))
    wb = Workbook()
    used_sheet_names: set[str] = set()

    # Collect body blocks (paragraphs and tables) in document order
    body_blocks: list[Paragraph | Table] = []
    for child in doc.element.body:
        if child.tag == qn("w:p"):
            body_blocks.append(Paragraph(child, doc))
        elif child.tag == qn("w:tbl"):
            body_blocks.append(Table(child, doc))

    total = max(len(body_blocks), 1)
    has_headings = any(
        isinstance(b, Paragraph)
        and b.style is not None
        and (b.style.name or "").lower().startswith("heading 1")
        for b in body_blocks
    )

    if opts.sheet_mode == "single_sheet":
        ws = wb.active
        ws.title = _safe_sheet_name("NoiDung", used_sheet_names)
        for c_idx in range(1, 9):
            ws.column_dimensions[get_column_letter(c_idx)].width = 14.0
        row_cursor = 1
        for idx, block in enumerate(body_blocks, start=1):
            if isinstance(block, Paragraph):
                row_cursor = _write_paragraph_to_sheet(
                    ws, row_cursor, block, doc, include_images=opts.include_images
                )
            else:
                row_cursor = _write_table_to_sheet(ws, row_cursor, block)
            if progress_callback:
                progress_callback(idx, total, ws.title)
    else:
        # Split sheets mode: split by Heading 1 if headings exist, else narrative + per-table sheets
        first_sheet_used = False
        current_ws = wb.active

        def new_sheet(name_hint: str) -> Any:
            nonlocal first_sheet_used, current_ws
            safe = _safe_sheet_name(name_hint, used_sheet_names)
            if not first_sheet_used:
                current_ws.title = safe
                first_sheet_used = True
                ws_obj = current_ws
            else:
                ws_obj = wb.create_sheet(title=safe)
            for c_idx in range(1, 9):
                ws_obj.column_dimensions[get_column_letter(c_idx)].width = 14.0
            return ws_obj

        if has_headings:
            ws = new_sheet("MoDau")
            row_cursor = 1
            for idx, block in enumerate(body_blocks, start=1):
                if (
                    isinstance(block, Paragraph)
                    and block.style is not None
                    and (block.style.name or "").lower().startswith("heading 1")
                    and block.text.strip()
                ):
                    if row_cursor > 1:
                        ws = new_sheet(block.text.strip())
                        row_cursor = 1
                    else:
                        # Rename initial empty sheet to this heading
                        used_sheet_names.discard(ws.title.lower())
                        ws.title = _safe_sheet_name(block.text.strip(), used_sheet_names)
                if isinstance(block, Paragraph):
                    row_cursor = _write_paragraph_to_sheet(
                        ws, row_cursor, block, doc, include_images=opts.include_images
                    )
                else:
                    row_cursor = _write_table_to_sheet(ws, row_cursor, block)
                if progress_callback:
                    progress_callback(idx, total, ws.title)
        else:
            ws_text = new_sheet("NoiDung")
            text_cursor = 1
            table_idx = 0
            for idx, block in enumerate(body_blocks, start=1):
                if isinstance(block, Paragraph):
                    text_cursor = _write_paragraph_to_sheet(
                        ws_text, text_cursor, block, doc, include_images=opts.include_images
                    )
                    if progress_callback:
                        progress_callback(idx, total, ws_text.title)
                else:
                    table_idx += 1
                    ws_tbl = new_sheet(f"Bang_{table_idx}")
                    _write_table_to_sheet(ws_tbl, 1, block)
                    if progress_callback:
                        progress_callback(idx, total, ws_tbl.title)

    if opts.beautify_format:
        beautify_excel_workbook(wb)

    out_xlsx = out_dir / f"{src.stem}.xlsx"
    wb.save(str(out_xlsx))
    sheet_count = len(wb.sheetnames)
    wb.close()

    zip_path: Optional[Path] = None
    if opts.auto_zip:
        zip_path = zip_folder(source_dir=out_dir, zip_path=opts.zip_output_path, include_root_dir=True)

    return ConversionSummary(
        source_path=src,
        output_dir=out_dir,
        output_files=[out_xlsx],
        item_count=sheet_count,
        zip_path=zip_path,
    )
