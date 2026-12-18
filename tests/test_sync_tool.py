"""Automated tests for Format Sync Tool."""

import os
from pathlib import Path
import sys
import tempfile
import unittest
import zipfile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.fill import Blip, BlipFillProperties, RelativeRect
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.picture import PictureFrame
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core.converters import convert_excel_to_word, convert_word_to_excel
from core.engine import list_excel_sheets, run_batch_sync, sync_excel_sheets, validate_same_format
from core.exceptions import FormatMismatchError, UnsupportedFormatError
from core.models import (
    DocxSyncOptions,
    ExcelToWordOptions,
    SyncOptions,
    WordToExcelOptions,
    XlsxSyncOptions,
)
from core.zipper import zip_folder


def _set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


class TestFormatSyncTool(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _create_template_docx(self, path: Path) -> None:
        doc = Document()
        sec = doc.sections[0]
        sec.page_width = Inches(8.27)
        sec.page_height = Inches(11.69)
        sec.top_margin = Inches(0.8)
        sec.bottom_margin = Inches(0.8)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(0.75)

        sec.header.paragraphs[0].text = "TIEU DE CHUAN CONG TY"
        sec.footer.paragraphs[0].text = "Trang chan chuan"

        normal = doc.styles["Normal"]
        normal.font.name = "Arial"
        normal.font.size = Pt(11)

        h1 = doc.styles["Heading 1"]
        h1.font.name = "Arial"
        h1.font.size = Pt(16)
        h1.font.bold = True
        h1.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

        doc.add_heading("Muc 1", level=1)
        doc.add_paragraph("Noi dung mau chuan.")

        tbl = doc.add_table(rows=2, cols=2)
        tbl.style = "Table Grid"
        _set_cell_shading(tbl.rows[0].cells[0], "1F4E79")
        _set_cell_shading(tbl.rows[0].cells[1], "1F4E79")
        r0 = tbl.rows[0].cells[0].paragraphs[0].add_run("Cot A")
        r0.bold = True
        r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        tbl.rows[0].cells[1].paragraphs[0].text = "Cot B"
        tbl.rows[1].cells[0].paragraphs[0].text = "Data 1"
        tbl.rows[1].cells[1].paragraphs[0].text = "Data 2"

        doc.save(str(path))

    def _create_target_docx(self, path: Path, title_text: str = "Tieu de target") -> None:
        doc = Document()
        sec = doc.sections[0]
        sec.top_margin = Inches(2.0)
        sec.left_margin = Inches(2.0)
        sec.header.paragraphs[0].text = "Header cu"

        doc.add_heading(title_text, level=1)
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(24)
        r1 = p.add_run("Doan van ban ")
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(14)
        r1.font.color.rgb = RGBColor(0xAA, 0x00, 0x00)

        r2 = p.add_run("nhan manh")
        r2.bold = True
        r2.font.name = "Courier New"
        r2.font.size = Pt(15)

        tbl = doc.add_table(rows=2, cols=2)
        tbl.rows[0].cells[0].paragraphs[0].text = "Ten"
        tbl.rows[0].cells[1].paragraphs[0].text = "Gia tri"
        tbl.rows[1].cells[0].paragraphs[0].text = "Muc A"
        tbl.rows[1].cells[1].paragraphs[0].text = "100"

        doc.save(str(path))

    def _create_template_xlsx(self, path: Path) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "MauChuan"
        ws.freeze_panes = "A2"
        ws.page_setup.orientation = "landscape"
        ws.oddHeader.center.text = "Bao cao chuan"

        ws.column_dimensions["A"].width = 25
        ws.column_dimensions["B"].width = 18
        ws.row_dimensions[1].height = 28
        ws.row_dimensions[2].height = 20
        ws.row_dimensions[3].height = 20

        thin = Side(border_style="thin", color="CCCCCC")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        even_fill = PatternFill("solid", fgColor="FFFFFF")
        odd_fill = PatternFill("solid", fgColor="F2F4F8")
        data_font = Font(name="Calibri", size=11, color="111111")

        ws["A1"] = "San pham"
        ws["B1"] = "Doanh thu"
        for col in ("A", "B"):
            c = ws[f"{col}1"]
            c.fill = hdr_fill
            c.font = hdr_font
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")

        for row_idx, fill in ((2, even_fill), (3, odd_fill)):
            ws[f"A{row_idx}"] = f"Mau {row_idx}"
            ws[f"B{row_idx}"] = 1000 * row_idx
            ws[f"A{row_idx}"].fill = fill
            ws[f"A{row_idx}"].font = data_font
            ws[f"A{row_idx}"].border = border
            ws[f"B{row_idx}"].fill = fill
            ws[f"B{row_idx}"].font = data_font
            ws[f"B{row_idx}"].border = border
            ws[f"B{row_idx}"].number_format = "#,##0"

        wb.save(str(path))

    def _create_target_xlsx(self, path: Path, rows: int = 8) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "DoanhThu"
        ws["A1"] = "Hang hoa"
        ws["B1"] = "So tien"
        for i in range(2, rows + 2):
            c_a = ws.cell(row=i, column=1, value=f"Item {i - 1}")
            c_b = ws.cell(row=i, column=2, value=(i - 1) * 2500)
            c_a.font = Font(name="Times New Roman", size=14)
            c_b.font = Font(name="Times New Roman", size=14)
        wb.save(str(path))

    def test_strict_same_format_validation(self) -> None:
        tpl_docx = self.root / "template.docx"
        tgt_xlsx = self.root / "other.xlsx"
        bad_txt = self.root / "note.txt"
        self._create_template_docx(tpl_docx)
        self._create_target_xlsx(tgt_xlsx)
        bad_txt.write_text("hello", encoding="utf-8")

        with self.assertRaises(FormatMismatchError):
            validate_same_format(tpl_docx, [tgt_xlsx])

        with self.assertRaises(UnsupportedFormatError):
            validate_same_format(bad_txt, [tpl_docx])

    def test_docx_sync_preserves_content_and_applies_format(self) -> None:
        tpl = self.root / "tpl.docx"
        tgt = self.root / "doc1.docx"
        out_dir = self.root / "out_docx"
        self._create_template_docx(tpl)
        self._create_target_docx(tgt, title_text="Bao cao Q4")

        summary = run_batch_sync(
            template_path=tpl,
            target_paths=[tgt],
            output_dir=out_dir,
            options=SyncOptions(docx=DocxSyncOptions(preserve_inline_emphasis=True)),
        )
        self.assertEqual(summary.succeeded, 1)
        self.assertEqual(summary.failed, 0)

        out_doc = Document(str(out_dir / "doc1.docx"))
        self.assertAlmostEqual(out_doc.sections[0].top_margin.inches, 0.8, places=2)
        self.assertAlmostEqual(out_doc.sections[0].left_margin.inches, 1.0, places=2)
        self.assertEqual(out_doc.sections[0].header.paragraphs[0].text, "TIEU DE CHUAN CONG TY")
        self.assertEqual(out_doc.sections[0].footer.paragraphs[0].text, "Trang chan chuan")
        self.assertEqual(out_doc.styles["Normal"].font.name, "Arial")
        self.assertEqual(out_doc.styles["Normal"].font.size, Pt(11))

        # Check target text preserved & direct font/size overrides stripped while inline bold kept
        body_para = out_doc.paragraphs[1]
        self.assertEqual(body_para.text, "Doan van ban nhan manh")
        self.assertIsNone(body_para.runs[0].font.name)  # Inherits Arial from Normal
        self.assertIsNone(body_para.runs[0].font.size)  # Inherits 11pt from Normal
        self.assertTrue(body_para.runs[1].bold)  # Inline emphasis preserved

        # Check table header shading synced and table text preserved
        tbl = out_doc.tables[0]
        self.assertEqual(tbl.rows[0].cells[0].text, "Ten")
        self.assertEqual(tbl.rows[1].cells[1].text, "100")
        shd = tbl.rows[0].cells[0]._tc.find(qn("w:tcPr")).find(qn("w:shd"))
        self.assertEqual(shd.get(qn("w:fill")), "1F4E79")

    def test_xlsx_sync_with_zebra_extension_and_1to1_mode(self) -> None:
        tpl = self.root / "tpl.xlsx"
        tgt = self.root / "sales.xlsx"
        out_dir = self.root / "out_xlsx"
        self._create_template_xlsx(tpl)
        self._create_target_xlsx(tgt, rows=8)

        summary = run_batch_sync(
            template_path=tpl,
            target_paths=[tgt],
            output_dir=out_dir,
            options=SyncOptions(xlsx=XlsxSyncOptions(extend_data_row_style=True)),
        )
        self.assertEqual(summary.succeeded, 1)

        wb = load_workbook(str(out_dir / "sales.xlsx"))
        ws = wb["DoanhThu"]
        self.assertEqual(ws.freeze_panes, "A2")
        self.assertEqual(ws.page_setup.orientation, "landscape")
        self.assertEqual(ws.oddHeader.center.text, "Bao cao chuan")
        self.assertEqual(ws.column_dimensions["A"].width, 25)
        self.assertEqual(ws.column_dimensions["B"].width, 18)

        # Data values preserved
        self.assertEqual(ws["A1"].value, "Hang hoa")
        self.assertEqual(ws["A9"].value, "Item 8")
        self.assertEqual(ws["B9"].value, 20000)

        # Header & zebra pattern extended across all 9 rows
        self.assertTrue(ws["A1"].fill.fgColor.rgb.endswith("1F4E79"))
        self.assertTrue(ws["A2"].fill.fgColor.rgb.endswith("FFFFFF"))
        self.assertTrue(ws["A3"].fill.fgColor.rgb.endswith("F2F4F8"))
        self.assertTrue(ws["A4"].fill.fgColor.rgb.endswith("FFFFFF"))
        self.assertTrue(ws["A5"].fill.fgColor.rgb.endswith("F2F4F8"))
        self.assertEqual(ws["B9"].number_format, "#,##0")
        wb.close()

    def test_xlsx_exact_1to1_mode_leaves_extra_rows_untouched(self) -> None:
        tpl = self.root / "tpl.xlsx"
        tgt = self.root / "sales_1to1.xlsx"
        out_dir = self.root / "out_xlsx_1to1"
        self._create_template_xlsx(tpl)
        self._create_target_xlsx(tgt, rows=8)

        summary = run_batch_sync(
            template_path=tpl,
            target_paths=[tgt],
            output_dir=out_dir,
            options=SyncOptions(xlsx=XlsxSyncOptions(extend_data_row_style=False)),
        )
        self.assertEqual(summary.succeeded, 1)

        wb = load_workbook(str(out_dir / "sales_1to1.xlsx"))
        ws = wb["DoanhThu"]
        self.assertTrue(ws["A1"].fill.fgColor.rgb.endswith("1F4E79"))
        self.assertEqual(ws["A5"].font.name, "Times New Roman")
        wb.close()

    def test_docx_dominant_direct_formatting_fallback(self) -> None:
        tpl = self.root / "tpl_direct.docx"
        doc_tpl = Document()
        p = doc_tpl.add_paragraph()
        r = p.add_run("Van ban truc tiep")
        r.font.name = "Verdana"
        r.font.size = Pt(10)
        doc_tpl.save(str(tpl))

        tgt = self.root / "tgt_direct.docx"
        self._create_target_docx(tgt)

        out_dir = self.root / "out_direct"
        summary = run_batch_sync(
            template_path=tpl,
            target_paths=[tgt],
            output_dir=out_dir,
            options=SyncOptions(docx=DocxSyncOptions(preserve_inline_emphasis=False)),
        )
        self.assertEqual(summary.succeeded, 1)

        out_doc = Document(str(out_dir / "tgt_direct.docx"))
        body_p = out_doc.paragraphs[1]
        self.assertEqual(body_p.runs[0].font.name, "Verdana")
        self.assertEqual(body_p.runs[0].font.size, Pt(10))
        self.assertIsNone(body_p.runs[1].bold)

    def test_docx_report_exact_visual_parity_title_center_color_and_images(self) -> None:
        img1 = self.root / "chart1.png"
        img2 = self.root / "chart2.png"
        Image.new("RGB", (600, 200), color="green").save(str(img1))
        Image.new("RGB", (600, 200), color="blue").save(str(img2))

        # Template: Title (16pt, Bold, Blue, Centered), Metadata (13pt, Centered, bold label), 1 wide image (6.2")
        tpl = self.root / "report_tpl.docx"
        doc_tpl = Document()
        doc_tpl.sections[0].left_margin = Inches(1.0)
        doc_tpl.sections[0].right_margin = Inches(1.0)
        p0 = doc_tpl.add_paragraph()
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = p0.add_run("BAO CAO KIEM TRA HANG NGAY")
        r0.bold = True
        r0.font.name = "Times New Roman"
        r0.font.size = Pt(16)
        r0.font.color.rgb = RGBColor(0x2F, 0x55, 0x97)

        p1 = doc_tpl.add_paragraph()
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1a = p1.add_run("Ngay thuc hien: ")
        r1a.bold = True
        r1a.font.name = "Times New Roman"
        r1a.font.size = Pt(13)
        r1b = p1.add_run("02/11/2026")
        r1b.font.name = "Times New Roman"
        r1b.font.size = Pt(13)

        p2 = doc_tpl.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.add_run().add_picture(str(img1), width=Inches(6.2))
        doc_tpl.save(str(tpl))

        # Target: Left-aligned 13pt white title, left-aligned metadata, 2 narrow side-by-side images (3.0")
        tgt = self.root / "report_tgt.docx"
        doc_tgt = Document()
        tp0 = doc_tgt.add_paragraph()
        tp0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        tr0 = tp0.add_run("BAO CAO KIEM TRA HANG NGAY")
        tr0.bold = True
        tr0.font.name = "Times New Roman"
        tr0.font.size = Pt(13)

        tp1 = doc_tgt.add_paragraph()
        tp1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        tr1a = tp1.add_run("Ngay thuc hien: ")
        tr1a.bold = True
        tr1a.font.name = "Times New Roman"
        tr1a.font.size = Pt(13)
        tr1b = tp1.add_run("03/11/2026")
        tr1b.font.name = "Times New Roman"
        tr1b.font.size = Pt(13)

        tp2 = doc_tgt.add_paragraph()
        tp2.alignment = WD_ALIGN_PARAGRAPH.LEFT
        tp2.add_run().add_picture(str(img1), width=Inches(3.0))
        tp2.add_run().add_picture(str(img2), width=Inches(3.0))
        doc_tgt.save(str(tgt))

        out_dir = self.root / "out_report"
        summary = run_batch_sync(template_path=tpl, target_paths=[tgt], output_dir=out_dir)
        self.assertEqual(summary.succeeded, 1)

        out_doc = Document(str(out_dir / "report_tgt.docx"))
        # Title: centered, 16pt, bold, blue #2F5597
        op0 = out_doc.paragraphs[0]
        self.assertEqual(op0.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(op0.runs[0].font.size, Pt(16))
        self.assertEqual(op0.runs[0].font.color.rgb, RGBColor(0x2F, 0x55, 0x97))
        self.assertTrue(op0.runs[0].bold)

        # Metadata: centered, bold label preserved, text preserved
        op1 = out_doc.paragraphs[1]
        self.assertEqual(op1.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(op1.text, "Ngay thuc hien: 03/11/2026")
        self.assertTrue(op1.runs[0].bold)

        # Images: split into 2 centered paragraphs, each resized to 6.2 inches
        self.assertEqual(len(out_doc.paragraphs), 4)
        wp_ext_ns = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"
        for img_para in (out_doc.paragraphs[2], out_doc.paragraphs[3]):
            self.assertEqual(img_para.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            exts = img_para._p.findall(f".//{wp_ext_ns}")
            self.assertEqual(len(exts), 1)
            self.assertAlmostEqual(int(exts[0].get("cx")) / 914400, 6.2, places=2)

    def test_xlsx_merged_header_sync(self) -> None:
        tpl = self.root / "tpl_merge.xlsx"
        wb_tpl = Workbook()
        ws_tpl = wb_tpl.active
        ws_tpl["A1"] = "BANG TONG HOP"
        ws_tpl.merge_cells("A1:C1")
        ws_tpl["A1"].alignment = Alignment(horizontal="center")
        ws_tpl["A2"] = "Ten"
        ws_tpl["B2"] = "SL"
        ws_tpl["C2"] = "Tien"
        wb_tpl.save(str(tpl))

        tgt = self.root / "tgt_merge.xlsx"
        wb_tgt = Workbook()
        ws_tgt = wb_tgt.active
        ws_tgt["A1"] = "BAO CAO THANG"
        ws_tgt["A2"] = "Item"
        ws_tgt["B2"] = 1
        ws_tgt["C2"] = 100
        wb_tgt.save(str(tgt))

        out_dir = self.root / "out_merge"
        summary = run_batch_sync(template_path=tpl, target_paths=[tgt], output_dir=out_dir)
        self.assertEqual(summary.succeeded, 1)

        out_wb = load_workbook(str(out_dir / "tgt_merge.xlsx"))
        out_ws = out_wb.active
        self.assertIn("A1:C1", [str(r) for r in out_ws.merged_cells.ranges])
        self.assertEqual(out_ws["A1"].value, "BAO CAO THANG")
        self.assertEqual(out_ws["A1"].alignment.horizontal, "center")
        out_wb.close()

    def test_docx_signature_table_and_no_unwanted_image_shrink(self) -> None:
        img = self.root / "terminal.png"
        Image.new("RGB", (800, 300), color="black").save(str(img))

        # Template: Normal = Aptos 12, body & signature table formatted directly as Times New Roman 13
        tpl = self.root / "tpl_sig.docx"
        doc_tpl = Document()
        doc_tpl.sections[0].left_margin = Inches(1.0)
        doc_tpl.sections[0].right_margin = Inches(1.0)
        doc_tpl.styles["Normal"].font.name = "Aptos"
        doc_tpl.styles["Normal"].font.size = Pt(12)

        p_body = doc_tpl.add_paragraph()
        r_body = p_body.add_run("1. Kiem tra backup.")
        r_body.font.name = "Times New Roman"
        r_body.font.size = Pt(13)

        p_img = doc_tpl.add_paragraph()
        p_img.add_run().add_picture(str(img), width=Inches(5.0))

        sig_tbl = doc_tpl.add_table(rows=1, cols=2)
        for c_idx, person in enumerate(("Le Viet Ha", "Vu Xuan Hoan")):
            cell = sig_tbl.rows[0].cells[c_idx]
            cp0 = cell.paragraphs[0]
            cp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cp0.paragraph_format.space_after = Pt(6)
            cr0 = cp0.add_run("Phong Phan mem ETC")
            cr0.font.name = "Times New Roman"
            cr0.font.size = Pt(13)

            cp_blank = cell.add_paragraph()
            cp_blank.alignment = WD_ALIGN_PARAGRAPH.CENTER

            cp_name = cell.add_paragraph()
            cp_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cr_name = cp_name.add_run(person)
            cr_name.font.name = "Times New Roman"
            cr_name.font.size = Pt(13)
        doc_tpl.save(str(tpl))

        # Target: already has 5.9" terminal screenshot & signature table at Times New Roman 13
        tgt = self.root / "tgt_sig.docx"
        doc_tgt = Document()
        doc_tgt.sections[0].left_margin = Inches(1.0)
        doc_tgt.sections[0].right_margin = Inches(1.0)
        tp_body = doc_tgt.add_paragraph()
        tr_body = tp_body.add_run("1. Kiem tra backup ngay 30.")
        tr_body.font.name = "Times New Roman"
        tr_body.font.size = Pt(13)

        tp_img = doc_tgt.add_paragraph()
        tp_img.add_run().add_picture(str(img), width=Inches(5.9))

        tsig_tbl = doc_tgt.add_table(rows=1, cols=2)
        for c_idx, person in enumerate(("Le Viet Ha", "Vu Xuan Hoan")):
            cell = tsig_tbl.rows[0].cells[c_idx]
            cp0 = cell.paragraphs[0]
            cp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cr0 = cp0.add_run("Phong Phan mem ETC")
            cr0.font.name = "Times New Roman"
            cr0.font.size = Pt(13)

            cell.add_paragraph()  # blank spacer

            cp_name = cell.add_paragraph()
            cp_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cr_name = cp_name.add_run(person)
            cr_name.font.name = "Times New Roman"
            cr_name.font.size = Pt(13)
        doc_tgt.save(str(tgt))

        out_dir = self.root / "out_sig"
        summary = run_batch_sync(template_path=tpl, target_paths=[tgt], output_dir=out_dir)
        self.assertEqual(summary.succeeded, 1)

        out_doc = Document(str(out_dir / "tgt_sig.docx"))
        # 5.9" terminal screenshot must NOT shrink to 5.0"
        wp_ext_ns = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"
        ext = out_doc.paragraphs[1]._p.find(f".//{wp_ext_ns}")
        self.assertAlmostEqual(int(ext.get("cx")) / 914400, 5.9, places=2)

        # Signature table must keep Times New Roman 13 & centered & spacing (no Aptos 12 fallback)
        out_tbl = out_doc.tables[0]
        cell0 = out_tbl.rows[0].cells[0]
        self.assertEqual(cell0.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(cell0.paragraphs[0].paragraph_format.space_after, Pt(6))
        self.assertEqual(cell0.paragraphs[0].runs[0].font.name, "Times New Roman")
        self.assertEqual(cell0.paragraphs[0].runs[0].font.size, Pt(13))
        self.assertEqual(cell0.paragraphs[2].runs[0].font.name, "Times New Roman")
        self.assertEqual(cell0.paragraphs[2].runs[0].font.size, Pt(13))

        # Blank spacer paragraph mark must also carry Times New Roman 13pt (sz=26), not Aptos 12
        blank_p_rpr = cell0.paragraphs[1]._p.find(qn("w:pPr")).find(qn("w:rPr"))
        self.assertEqual(blank_p_rpr.find(qn("w:rFonts")).get(qn("w:ascii")), "Times New Roman")
        self.assertEqual(blank_p_rpr.find(qn("w:sz")).get(qn("w:val")), "26")

    def test_docx_signature_block_normalizes_exact_5_blank_lines(self) -> None:
        tpl = self.root / "tpl_sig5.docx"
        doc_tpl = Document()
        tbl = doc_tpl.add_table(rows=1, cols=2)
        tr_pr = tbl.rows[0]._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))

        for c_idx, (role_lbl, signer) in enumerate(
            (("Nguoi thuc hien", "Le Viet Ha"), ("Nguoi xac nhan", "Vu Xuan Hoan"))
        ):
            cell = tbl.rows[0].cells[c_idx]
            p0 = cell.paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r0 = p0.add_run("Phong Phan mem ETC")
            r0.font.name = "Times New Roman"
            r0.font.size = Pt(12)

            p1 = cell.add_paragraph()
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r1 = p1.add_run(role_lbl)
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(12)

            for _ in range(5):
                pe = cell.add_paragraph()
                pe.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pe.paragraph_format.space_after = Pt(0)

            p_sign = cell.add_paragraph()
            p_sign.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rs = p_sign.add_run(signer)
            rs.font.name = "Times New Roman"
            rs.font.size = Pt(12)
        doc_tpl.save(str(tpl))

        # Test target variants: 0 blank lines, 2 blank lines, and 8 blank lines
        targets: list[Path] = []
        for gap_count in (0, 2, 8):
            tgt_p = self.root / f"tgt_gap_{gap_count}.docx"
            d = Document()
            t = d.add_table(rows=1, cols=2)
            for c_idx, (role_lbl, signer) in enumerate(
                (("Nguoi thuc hien", "Nguyen Van A"), ("Nguoi xac nhan", "Tran Van B"))
            ):
                cell = t.rows[0].cells[c_idx]
                cell.paragraphs[0].add_run("Phong Phan mem ETC")
                cell.add_paragraph().add_run(role_lbl)
                for _ in range(gap_count):
                    cell.add_paragraph()
                cell.add_paragraph().add_run(signer)
            d.save(str(tgt_p))
            targets.append(tgt_p)

        out_dir = self.root / "out_sig5"
        summary = run_batch_sync(template_path=tpl, target_paths=targets, output_dir=out_dir)
        self.assertEqual(summary.succeeded, 3)

        for gap_count in (0, 2, 8):
            out_doc = Document(str(out_dir / f"tgt_gap_{gap_count}.docx"))
            out_tbl = out_doc.tables[0]
            self.assertIsNotNone(out_tbl.rows[0]._tr.find(qn("w:trPr")).find(qn("w:cantSplit")))
            for c_idx, signer in enumerate(("Nguyen Van A", "Tran Van B")):
                paras = out_tbl.rows[0].cells[c_idx].paragraphs
                # Total paragraphs: 3 non-empty + 5 blank lines = 8
                self.assertEqual(len(paras), 8)
                self.assertEqual(paras[0].text, "Phong Phan mem ETC")
                self.assertEqual(paras[7].text, signer)
                self.assertEqual(paras[7].alignment, WD_ALIGN_PARAGRAPH.CENTER)
                self.assertEqual(paras[7].runs[0].font.name, "Times New Roman")
                self.assertEqual(paras[7].runs[0].font.size, Pt(12))
                for blank_idx in range(2, 7):
                    self.assertEqual(paras[blank_idx].text, "")
                    self.assertEqual(paras[blank_idx].alignment, WD_ALIGN_PARAGRAPH.CENTER)

    def test_unlimited_batch_duplicate_names_and_zip(self) -> None:
        tpl = self.root / "tpl.docx"
        self._create_template_docx(tpl)

        sub1 = self.root / "batch" / "sub1"
        sub2 = self.root / "batch" / "sub2"
        sub1.mkdir(parents=True)
        sub2.mkdir(parents=True)

        targets: list[Path] = []
        for i in range(15):
            p = sub1 / f"report_{i:02d}.docx"
            self._create_target_docx(p, title_text=f"Report {i}")
            targets.append(p)
        # Add 10 more including colliding names
        for i in range(10):
            p = sub2 / f"report_{i:02d}.docx"
            self._create_target_docx(p, title_text=f"Sub2 Report {i}")
            targets.append(p)

        out_dir = self.root / "synced_batch"
        zip_out = self.root / "synced_batch.zip"
        summary = run_batch_sync(
            template_path=tpl,
            target_paths=targets,
            output_dir=out_dir,
            options=SyncOptions(auto_zip=True, zip_output_path=zip_out),
        )

        self.assertEqual(summary.total, 25)
        self.assertEqual(summary.succeeded, 25)
        self.assertEqual(summary.failed, 0)
        self.assertIsNotNone(summary.zip_path)
        self.assertTrue(zip_out.exists())

        output_files = list(out_dir.glob("*.docx"))
        self.assertEqual(len(output_files), 25)
        self.assertTrue((out_dir / "report_00.docx").exists())
        self.assertTrue((out_dir / "report_00 (1).docx").exists())

        with zipfile.ZipFile(zip_out, "r") as zf:
            self.assertIsNone(zf.testzip())
            names = [n for n in zf.namelist() if n.endswith(".docx")]
            self.assertEqual(len(names), 25)

    def test_standalone_zip_folder(self) -> None:
        folder = self.root / "my_folder"
        (folder / "nested").mkdir(parents=True)
        (folder / "a.txt").write_text("alpha", encoding="utf-8")
        (folder / "nested" / "b.txt").write_text("beta", encoding="utf-8")

        created = zip_folder(folder)
        self.assertTrue(created.exists())
        with zipfile.ZipFile(created, "r") as zf:
            self.assertIsNone(zf.testzip())
            self.assertIn("my_folder/a.txt", zf.namelist())
            self.assertIn("my_folder/nested/b.txt", zf.namelist())

    def test_gui_smoke(self) -> None:
        from gui.app import FormatSyncApp

        app = FormatSyncApp()
        try:
            app.update_idletasks()
            tpl = self.root / "tpl.docx"
            tgt = self.root / "tgt.docx"
            self._create_template_docx(tpl)
            self._create_target_docx(tgt)

            app._set_template(tpl)
            self.assertEqual(app._locked_ext, ".docx")

            app._ingest_paths([tgt])
            self.assertEqual(len(app._target_paths), 1)

            # Test Tab 2: load multi-sheet Excel workbook
            wb_path = self.root / "multi_sheet_gui.xlsx"
            wb = Workbook()
            ws1 = wb.active
            ws1.title = "MauChuan"
            ws1["A1"] = "Header"
            ws2 = wb.create_sheet("Thang1")
            ws2["A1"] = "Data1"
            ws3 = wb.create_sheet("Thang2")
            ws3["A1"] = "Data2"
            wb.save(str(wb_path))

            app._load_sheet_excel_file(wb_path)
            self.assertEqual(app._var_sheet_template.get(), "MauChuan")
            self.assertEqual(set(app._sheet_target_vars.keys()), {"Thang1", "Thang2"})

            # Test Tab 3: Converter tab loading Excel and Word
            app._load_conv_source_file(wb_path)
            self.assertEqual(set(app._conv_sheet_vars.keys()), {"MauChuan", "Thang1", "Thang2"})
            app._load_conv_source_file(tpl)
            self.assertTrue(app._var_conv_direction.get().startswith("Word"))
        finally:
            app.destroy()

    def test_excel_sync_sheets_within_workbook_and_zip(self) -> None:
        src = self.root / "workbook_multi.xlsx"
        wb = Workbook()

        # Sheet 1 (unformatted)
        ws1 = wb.active
        ws1.title = "Thang_01"
        ws1["A1"] = "San pham"
        ws1["B1"] = "Doanh thu"
        for i in range(2, 6):
            ws1.cell(row=i, column=1, value=f"SP T1 {i - 1}")
            ws1.cell(row=i, column=2, value=10000 * i)

        # Sheet 2 (reference template sheet!)
        ws_tpl = wb.create_sheet("Mau_Chuan")
        ws_tpl.freeze_panes = "A2"
        ws_tpl.page_setup.orientation = "landscape"
        ws_tpl.column_dimensions["A"].width = 24
        ws_tpl.column_dimensions["B"].width = 18
        ws_tpl.row_dimensions[1].height = 28
        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        even_fill = PatternFill("solid", fgColor="FFFFFF")
        odd_fill = PatternFill("solid", fgColor="E9EDF4")

        ws_tpl["A1"] = "Ten"
        ws_tpl["B1"] = "Gia tri"
        for col in ("A", "B"):
            ws_tpl[f"{col}1"].fill = hdr_fill
            ws_tpl[f"{col}1"].font = hdr_font
        for r_idx, fill in ((2, even_fill), (3, odd_fill)):
            ws_tpl[f"A{r_idx}"] = f"Sample {r_idx}"
            ws_tpl[f"B{r_idx}"] = 5000
            ws_tpl[f"A{r_idx}"].fill = fill
            ws_tpl[f"B{r_idx}"].fill = fill
            ws_tpl[f"B{r_idx}"].number_format = "#,##0"

        # Sheet 3 (unformatted)
        ws3 = wb.create_sheet("Thang_02")
        ws3["A1"] = "San pham"
        ws3["B1"] = "Doanh thu"
        ws3["A2"] = "SP T2 1"
        ws3["B2"] = 99000
        wb.save(str(src))

        sheets = list_excel_sheets(src)
        self.assertEqual([s[0] for s in sheets], ["Thang_01", "Mau_Chuan", "Thang_02"])

        out_dir = self.root / "out_sheets"
        out_xlsx = out_dir / "workbook_multi_synced.xlsx"
        saved_path, synced_names, zip_path = sync_excel_sheets(
            source_path=src,
            template_sheet_name="Mau_Chuan",
            target_sheet_names=None,
            output_path=out_xlsx,
            options=SyncOptions(auto_zip=True),
        )

        self.assertEqual(saved_path, out_xlsx.resolve())
        self.assertEqual(synced_names, ["Thang_01", "Thang_02"])
        self.assertIsNotNone(zip_path)
        self.assertTrue(zip_path.exists())

        res_wb = load_workbook(str(out_xlsx))
        for sname in ("Thang_01", "Thang_02"):
            ws = res_wb[sname]
            self.assertEqual(ws.freeze_panes, "A2")
            self.assertEqual(ws.page_setup.orientation, "landscape")
            self.assertEqual(ws.column_dimensions["A"].width, 24)
            self.assertEqual(ws.column_dimensions["B"].width, 18)
            self.assertTrue(ws["A1"].fill.fgColor.rgb.endswith("1F4E79"))
            self.assertEqual(ws["B2"].number_format, "#,##0")

        # Values preserved on target sheets & zebra extended on Thang_01
        self.assertEqual(res_wb["Thang_01"]["A5"].value, "SP T1 4")
        self.assertTrue(res_wb["Thang_01"]["A4"].fill.fgColor.rgb.endswith("FFFFFF"))
        self.assertTrue(res_wb["Thang_01"]["A5"].fill.fgColor.rgb.endswith("E9EDF4"))
        self.assertEqual(res_wb["Thang_02"]["B2"].value, 99000)
        res_wb.close()

    def test_docx_image_crop_and_margins_sync(self) -> None:
        img_p = self.root / "shot.png"
        Image.new("RGB", (800, 400), color="teal").save(str(img_p))

        tpl = self.root / "tpl_crop.docx"
        d_tpl = Document()
        d_tpl.sections[0].left_margin = Inches(1.0)
        d_tpl.sections[0].right_margin = Inches(1.0)
        p_tpl = d_tpl.add_paragraph()
        p_tpl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_tpl.add_run().add_picture(str(img_p), width=Inches(5.0))

        # Inject crop <a:srcRect r="20000" b="10000"/> and margins distT/distL on template drawing
        wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        pic_ns = "http://schemas.openxmlformats.org/drawingml/2006/picture"
        a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        inline_el = p_tpl._p.find(f".//{{{wp_ns}}}inline")
        inline_el.set("distT", "57150")
        inline_el.set("distL", "114300")
        blip_fill = inline_el.find(f".//{{{pic_ns}}}blipFill")
        sr = OxmlElement("a:srcRect")
        sr.set("r", "20000")
        sr.set("b", "10000")
        blip_fill.find(f"{{{a_ns}}}blip").addnext(sr)
        d_tpl.save(str(tpl))

        tgt = self.root / "tgt_uncropped.docx"
        d_tgt = Document()
        d_tgt.sections[0].left_margin = Inches(1.0)
        d_tgt.sections[0].right_margin = Inches(1.0)
        p_tgt = d_tgt.add_paragraph()
        p_tgt.add_run().add_picture(str(img_p), width=Inches(6.0))
        d_tgt.save(str(tgt))

        out_dir = self.root / "out_docx_crop"
        summary = run_batch_sync(template_path=tpl, target_paths=[tgt], output_dir=out_dir)
        self.assertEqual(summary.succeeded, 1)

        out_doc = Document(str(out_dir / "tgt_uncropped.docx"))
        out_inline = out_doc.paragraphs[0]._p.find(f".//{{{wp_ns}}}inline")
        self.assertEqual(out_inline.get("distT"), "57150")
        self.assertEqual(out_inline.get("distL"), "114300")
        out_sr = out_inline.find(f".//{{{pic_ns}}}blipFill/{{{a_ns}}}srcRect")
        self.assertIsNotNone(out_sr)
        self.assertEqual(out_sr.get("r"), "20000")
        self.assertEqual(out_sr.get("b"), "10000")

        # Width matched to 5.0", height scaled cleanly without crop distortion
        ext = out_inline.find(f"{{{wp_ns}}}extent")
        self.assertAlmostEqual(int(ext.get("cx")) / 914400, 5.0, places=2)
        expected_cy_in = 5.0 * (400 / 800) * (0.9 / 0.8)
        self.assertAlmostEqual(int(ext.get("cy")) / 914400, expected_cy_in, places=2)

    def test_xlsx_image_crop_and_margins_sync_across_sheets_and_files(self) -> None:
        img_p = self.root / "dashboard.png"
        Image.new("RGB", (1000, 400), color="navy").save(str(img_p))

        # Build workbook with 2 sheets:
        # - Sheet "MauChuan": 2 images cropped on right (r=12500) & aligned to cols A..L (0..11) with colOff=95250
        # - Sheet "NgayMoi": 2 uncropped images misaligned at col B..O (1..14)
        src_xlsx = self.root / "dash_sheets.xlsx"
        wb = Workbook()
        ws_tpl = wb.active
        ws_tpl.title = "MauChuan"
        for idx, start_row in enumerate((1, 22), start=1):
            im = XLImage(str(img_p))
            anchor = TwoCellAnchor(
                _from=AnchorMarker(col=0, colOff=95250, row=start_row, rowOff=45720),
                to=AnchorMarker(col=11, colOff=0, row=start_row + 16, rowOff=0),
                editAs="oneCell",
            )
            anchor.pic = PictureFrame(
                blipFill=BlipFillProperties(
                    blip=Blip(),
                    srcRect=RelativeRect(l=0, t=0, r=12500, b=0),
                )
            )
            anchor.pic.nvPicPr.cNvPr.id = idx
            anchor.pic.nvPicPr.cNvPr.name = f"Pic {idx}"
            im.anchor = anchor
            ws_tpl.add_image(im)

        ws_tgt = wb.create_sheet("NgayMoi")
        for idx, start_row in enumerate((2, 16), start=1):
            im = XLImage(str(img_p))
            anchor = TwoCellAnchor(
                _from=AnchorMarker(col=1, colOff=0, row=start_row, rowOff=0),
                to=AnchorMarker(col=14, colOff=0, row=start_row + 11, rowOff=0),
                editAs="oneCell",
            )
            anchor.pic = PictureFrame(
                blipFill=BlipFillProperties(blip=Blip(), srcRect=None)
            )
            anchor.pic.nvPicPr.cNvPr.id = idx
            anchor.pic.nvPicPr.cNvPr.name = f"Raw {idx}"
            im.anchor = anchor
            ws_tgt.add_image(im)

        wb.save(str(src_xlsx))

        out_xlsx = self.root / "out_dash" / "dash_synced.xlsx"
        _, synced_names, _ = sync_excel_sheets(
            source_path=src_xlsx,
            template_sheet_name="MauChuan",
            target_sheet_names=["NgayMoi"],
            output_path=out_xlsx,
        )
        self.assertEqual(synced_names, ["NgayMoi"])

        res_wb = load_workbook(str(out_xlsx))
        res_ws = res_wb["NgayMoi"]
        self.assertEqual(len(res_ws._images), 2)
        for img_idx, expected_start_row in enumerate((1, 22)):
            anc = res_ws._images[img_idx].anchor
            self.assertIsInstance(anc, TwoCellAnchor)
            # Exact row, col, offsets, crop & non-stretched aspect ratio matched to template
            self.assertEqual(anc._from.row, expected_start_row)
            self.assertEqual(anc._from.col, 0)
            self.assertEqual(anc._from.colOff, 95250)
            self.assertEqual(anc._from.rowOff, 45720)
            self.assertEqual(anc.to.col, 11)
            self.assertGreater(anc.to.row, expected_start_row + 10)
            # Crop synced!
            self.assertIsNotNone(anc.pic.blipFill.srcRect)
            self.assertEqual(anc.pic.blipFill.srcRect.r, 12500)
        res_wb.close()

    def test_xlsx_image_does_not_double_crop_or_stretch_different_aspect(self) -> None:
        # Template image: tall 1000x800 cropped 50% off top (t=50000) -> visible 1000x400
        # Target image: already cropped externally to 1000x400 (no srcRect) -> must NOT get double-cropped or stretched!
        tpl_img_p = self.root / "tpl_tall.png"
        tgt_img_p = self.root / "tgt_precropped.png"
        Image.new("RGB", (1000, 800), color="navy").save(str(tpl_img_p))
        Image.new("RGB", (1000, 400), color="green").save(str(tgt_img_p))

        src_xlsx = self.root / "nocrop_stretch.xlsx"
        wb = Workbook()
        ws_tpl = wb.active
        ws_tpl.title = "01"
        im1 = XLImage(str(tpl_img_p))
        anc1 = TwoCellAnchor(
            _from=AnchorMarker(col=1, colOff=0, row=2, rowOff=0),
            to=AnchorMarker(col=12, colOff=0, row=19, rowOff=0),
            editAs="oneCell",
        )
        anc1.pic = PictureFrame(
            blipFill=BlipFillProperties(blip=Blip(), srcRect=RelativeRect(t=50000))
        )
        im1.anchor = anc1
        ws_tpl.add_image(im1)

        ws_tgt = wb.create_sheet("27")
        im2 = XLImage(str(tgt_img_p))
        anc2 = TwoCellAnchor(
            _from=AnchorMarker(col=2, colOff=0, row=3, rowOff=0),
            to=AnchorMarker(col=15, colOff=0, row=30, rowOff=0),
            editAs="oneCell",
        )
        anc2.pic = PictureFrame(blipFill=BlipFillProperties(blip=Blip(), srcRect=None))
        im2.anchor = anc2
        ws_tgt.add_image(im2)
        wb.save(str(src_xlsx))

        out_xlsx = self.root / "out_nocrop" / "synced.xlsx"
        sync_excel_sheets(src_xlsx, "01", ["27"], out_xlsx)

        res_wb = load_workbook(str(out_xlsx))
        res_anc = res_wb["27"]._images[0].anchor
        # Left & right margins snapped to col 1..12, start row snapped to 2
        self.assertEqual(res_anc._from.col, 1)
        self.assertEqual(res_anc.to.col, 12)
        self.assertEqual(res_anc._from.row, 2)
        # Pre-cropped 1000x400 image must NOT get double-cropped by t=50000!
        self.assertIsNone(res_anc.pic.blipFill.srcRect)
        # Aspect ratio locked (~15-17 rows tall at 11 cols wide, NOT stretched to 30 rows!)
        self.assertTrue(12 <= (res_anc.to.row - res_anc._from.row) <= 19)
        res_wb.close()

    def test_xlsx_exact_signature_position_and_merge_center_sync(self) -> None:
        src_xlsx = self.root / "report_pos_merge.xlsx"
        wb = Workbook()

        # Sheet "01" (Template): Signature merged & centered at C41:G41, P41:T41 (col R), C42:G42, P42:T42, C48:G48, P48:T48
        ws01 = wb.active
        ws01.title = "01"
        ws01.views.sheetView[0].view = None
        center_align = Alignment(horizontal="center", vertical="center")
        sig_font = Font(name="Times New Roman", size=12)

        tpl_entries = [
            ("C41:G41", "C41", "Phong phan mem ETC"),
            ("P41:T41", "P41", "Phong phan mem ETC"),
            ("C42:G42", "C42", "Nguoi thuc hien"),
            ("P42:T42", "P42", "Nguoi xac nhan"),
            ("C48:G48", "C48", "Le Viet Ha"),
            ("P48:T48", "P48", "Vu Xuan Hoan"),
        ]
        for merge_rng, tl_coord, text in tpl_entries:
            ws01[tl_coord] = text
            ws01[tl_coord].font = sig_font
            ws01[tl_coord].alignment = center_align
            ws01.merge_cells(merge_rng)

        # Sheet "02" (Target): Shifted down 2 rows & right 4 cols (col V instead of col R), wrong merges, pageBreakPreview
        ws02 = wb.create_sheet("02")
        ws02.views.sheetView[0].view = "pageBreakPreview"
        ws02["C43"] = "Phong phan mem ETC"
        ws02.merge_cells("C43:G43")
        ws02["T43"] = "Phong phan mem ETC"
        ws02.merge_cells("T43:X43")
        ws02["D44"] = "Nguoi thuc hien"
        ws02["V44"] = "Nguoi xac nhan"
        ws02["D50"] = "Le Viet Ha"
        ws02["V50"] = "Vu Xuan Hoan"

        wb.save(str(src_xlsx))

        out_xlsx = self.root / "out_pos" / "report_synced.xlsx"
        _, synced_names, _ = sync_excel_sheets(
            source_path=src_xlsx,
            template_sheet_name="01",
            target_sheet_names=["02"],
            output_path=out_xlsx,
        )
        self.assertEqual(synced_names, ["02"])

        res_wb = load_workbook(str(out_xlsx))
        res_ws = res_wb["02"]

        # View restored to template view (no stale pageBreakPreview)
        self.assertIsNone(res_ws.views.sheetView[0].view)

        # Old wrong merges removed; exact template Merge & Center ranges applied
        merges = {str(r) for r in res_ws.merged_cells.ranges}
        self.assertEqual(
            merges,
            {"C41:G41", "P41:T41", "C42:G42", "P42:T42", "C48:G48", "P48:T48"},
        )

        # Every signature cell moved to exact Row 41/42/48 & Col C/P with centered Times New Roman 12
        for _, tl_coord, expected_text in tpl_entries:
            self.assertEqual(res_ws[tl_coord].value, expected_text)
            self.assertEqual(res_ws[tl_coord].alignment.horizontal, "center")
            self.assertEqual(res_ws[tl_coord].font.name, "Times New Roman")
            self.assertEqual(res_ws[tl_coord].font.size, 12)

        # Old shifted positions cleared
        for stale_coord in ("C43", "T43", "D44", "V44", "D50", "V50"):
            self.assertIsNone(res_ws[stale_coord].value)
        res_wb.close()

    def test_excel_to_word_single_and_separate_modes(self) -> None:
        img_p = self.root / "chart_conv.png"
        Image.new("RGB", (800, 300), color="teal").save(str(img_p))

        src_xlsx = self.root / "baocao_3sheet.xlsx"
        wb = Workbook()
        for idx, sname in enumerate(("01", "02", "03"), start=1):
            ws = wb.active if idx == 1 else wb.create_sheet(sname)
            ws.title = sname
            ws["A1"] = f"Bao cao ngay {sname}"
            ws["A1"].font = Font(name="Times New Roman", size=14, bold=True)
            ws.merge_cells("A1:H1")

            im = XLImage(str(img_p))
            anc = TwoCellAnchor(
                _from=AnchorMarker(col=0, colOff=0, row=2, rowOff=0),
                to=AnchorMarker(col=7, colOff=0, row=12, rowOff=0),
                editAs="oneCell",
            )
            anc.pic = PictureFrame(
                blipFill=BlipFillProperties(blip=Blip(), srcRect=RelativeRect(r=25000))
            )
            anc.pic.nvPicPr.cNvPr.id = idx
            anc.pic.nvPicPr.cNvPr.name = f"Pic{idx}"
            im.anchor = anc
            ws.add_image(im)

            ws["A15"] = "Phong phan mem ETC"
            ws.merge_cells("A15:C15")
            ws["F15"] = "Phong phan mem ETC"
            ws.merge_cells("F15:H15")
            ws["A16"] = "Nguoi thuc hien"
            ws["F16"] = "Nguoi xac nhan"
            ws["A20"] = "Le Viet Ha"
            ws["F20"] = "Vu Xuan Hoan"
        wb.save(str(src_xlsx))

        # Mode A: 1 Word file with 3 pages (sections)
        out_single = self.root / "conv_single"
        res_single = convert_excel_to_word(
            source_path=src_xlsx,
            sheet_names=None,
            output_dir=out_single,
            options=ExcelToWordOptions(split_mode="single_document", render_mode="editable"),
        )
        self.assertEqual(len(res_single.output_files), 1)
        self.assertEqual(res_single.item_count, 3)
        doc_single = Document(str(res_single.output_files[0]))
        self.assertEqual(len(doc_single.sections), 3)
        self.assertEqual(len(doc_single.tables), 3)  # 1 signature table per sheet
        self.assertIn("Bao cao ngay 01", "\n".join(p.text for p in doc_single.paragraphs))
        self.assertIn("Bao cao ngay 03", "\n".join(p.text for p in doc_single.paragraphs))

        # Verify embedded cropped image in Word (800 * 0.75 = 600px width)
        first_rel = next(
            r for r in doc_single.part.rels.values() if "image" in r.reltype
        )
        from io import BytesIO
        cropped_pil = Image.open(BytesIO(first_rel.target_part.blob))
        self.assertEqual(cropped_pil.size, (600, 300))

        # Mode B: 3 separate Word files + auto_zip
        out_sep = self.root / "conv_sep"
        res_sep = convert_excel_to_word(
            source_path=src_xlsx,
            sheet_names=["01", "02", "03"],
            output_dir=out_sep,
            options=ExcelToWordOptions(split_mode="separate_files", render_mode="editable", auto_zip=True),
        )
        self.assertEqual(len(res_sep.output_files), 3)
        self.assertIsNotNone(res_sep.zip_path)
        self.assertTrue(res_sep.zip_path.exists())
        for fp in res_sep.output_files:
            d = Document(str(fp))
            self.assertEqual(len(d.sections), 1)

    def test_word_to_excel_single_and_split_sheets(self) -> None:
        img_p = self.root / "w2e.png"
        Image.new("RGB", (400, 200), color="purple").save(str(img_p))

        src_docx = self.root / "doc_source.docx"
        doc = Document()
        doc.add_heading("Phan 1 Tong Quan", level=1)
        p = doc.add_paragraph("Noi dung chi tiet phan 1.")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        p_img = doc.add_paragraph()
        p_img.add_run().add_picture(str(img_p), width=Inches(3.0))

        doc.add_heading("Phan 2 Bang So Lieu", level=1)
        tbl = doc.add_table(rows=3, cols=2)
        tbl.cell(0, 0).merge(tbl.cell(0, 1))
        tbl.cell(0, 0).text = "Bang Doanh Thu"
        tbl.cell(1, 0).text = "Thang"
        tbl.cell(1, 1).text = "Gia tri"
        tbl.cell(2, 0).text = "01/2026"
        tbl.cell(2, 1).text = "1000"
        doc.save(str(src_docx))

        # Split sheets mode
        out_dir = self.root / "w2e_out"
        res = convert_word_to_excel(
            source_path=src_docx,
            output_dir=out_dir,
            options=WordToExcelOptions(sheet_mode="split_sheets", include_images=True),
        )
        self.assertEqual(len(res.output_files), 1)
        self.assertEqual(res.item_count, 2)

        wb = load_workbook(str(res.output_files[0]))
        self.assertEqual(wb.sheetnames, ["Phan 1 Tong Quan", "Phan 2 Bang So Lieu"])
        ws1 = wb["Phan 1 Tong Quan"]
        self.assertEqual(len(ws1._images), 1)
        ws2 = wb["Phan 2 Bang So Lieu"]
        self.assertTrue(len(ws2.merged_cells.ranges) >= 1)
        vals = [ws2.cell(row=r, column=1).value for r in range(1, 6)]
        self.assertIn("Bang Doanh Thu", vals)
        self.assertIn("01/2026", vals)
        wb.close()

    def test_beautify_format_for_excel_to_word_and_word_to_excel(self) -> None:
        img_p = self.root / "beauty.png"
        Image.new("RGB", (600, 250), color="white").save(str(img_p))

        # 1. Excel -> Word with data table + image + signature block + beautify_format=True
        src_xlsx = self.root / "beauty_src.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "BaoCao"
        ws["A1"] = "BAO CAO TONG HOP"
        ws["A1"].font = Font(name="Calibri", size=14, bold=True)
        ws.merge_cells("A1:D1")

        thin = Side(border_style="thin", color="000000")
        b = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws["A3"], ws["B3"], ws["C3"], ws["D3"] = "STT", "Hang muc", "Trang thai", "Ghi chu"
        ws["A4"], ws["B4"], ws["C4"], ws["D4"] = 1, "Database", "UP", "On dinh"
        ws["A5"], ws["B5"], ws["C5"], ws["D5"] = 2, "Backend", "UP", "Binh thuong"
        for rr in (3, 4, 5):
            for cc in range(1, 5):
                ws.cell(row=rr, column=cc).border = b

        im = XLImage(str(img_p))
        ws.add_image(im, "A7")

        ws["A18"] = "Phong phan mem ETC"
        ws["D18"] = "Phong phan mem ETC"
        ws["A22"] = "Le Viet Ha"
        ws["D22"] = "Vu Xuan Hoan"
        wb.save(str(src_xlsx))

        e2w_out = self.root / "beauty_e2w"
        res_e2w = convert_excel_to_word(
            source_path=src_xlsx,
            sheet_names=["BaoCao"],
            output_dir=e2w_out,
            options=ExcelToWordOptions(beautify_format=True, split_mode="single_document"),
        )
        out_doc = Document(str(res_e2w.output_files[0]))
        self.assertEqual(len(out_doc.tables), 2)
        data_tbl, sig_tbl = out_doc.tables[0], out_doc.tables[1]

        # Data table polished: header cell shaded 1F4E79, padding tblCellMar set, zebra row 1 shaded F8FAFC
        self.assertIsNotNone(data_tbl._tbl.tblPr.find(qn("w:tblCellMar")))
        hdr_shd = data_tbl.rows[0].cells[0]._tc.find(qn("w:tcPr")).find(qn("w:shd"))
        self.assertEqual(hdr_shd.get(qn("w:fill")), "1F4E79")
        zebra_shd = data_tbl.rows[1].cells[0]._tc.find(qn("w:tcPr")).find(qn("w:shd"))
        self.assertEqual(zebra_shd.get(qn("w:fill")), "F8FAFC")

        # Signature table stays borderless & cantSplit
        sig_borders = sig_tbl._tbl.tblPr.find(qn("w:tblBorders"))
        self.assertEqual(sig_borders.find(qn("w:top")).get(qn("w:val")), "none")
        self.assertIsNotNone(sig_tbl.rows[0]._tr.find(qn("w:trPr")).find(qn("w:cantSplit")))

        # Image got subtle frame <a:ln>
        a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        pic_ns = "http://schemas.openxmlformats.org/drawingml/2006/picture"
        img_p_el = next(p._p for p in out_doc.paragraphs if p._p.findall(".//" + qn("w:drawing")))
        self.assertIsNotNone(img_p_el.find(f".//{{{pic_ns}}}spPr/{{{a_ns}}}ln"))

        # 2. Word -> Excel with beautify_format=True
        w2e_out = self.root / "beauty_w2e"
        res_w2e = convert_word_to_excel(
            source_path=res_e2w.output_files[0],
            output_dir=w2e_out,
            options=WordToExcelOptions(sheet_mode="single_sheet", beautify_format=True),
        )
        out_wb = load_workbook(str(res_w2e.output_files[0]))
        out_ws = out_wb.active
        self.assertTrue(out_ws.sheet_properties.pageSetUpPr.fitToPage)
        self.assertTrue(len(out_ws._images) >= 1)
        self.assertEqual(out_ws._images[0].anchor._from.colOff, 95250)
        self.assertIsNotNone(out_ws._images[0].anchor.pic.spPr.ln)
        # Check table header got navy 1F4E79 fill
        has_navy_hdr = any(
            str(getattr(out_ws.cell(row=r, column=1).fill.fgColor, "rgb", "") or "").endswith("1F4E79")
            for r in range(1, out_ws.max_row + 1)
        )
        self.assertTrue(has_navy_hdr)
        out_wb.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
