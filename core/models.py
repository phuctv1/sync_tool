"""Data models and configuration options for Format Sync Tool."""

from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal, Optional


@dataclass
class DocxSyncOptions:
    """Options controlling Word (.docx) format synchronization."""

    sync_page_setup: bool = True
    sync_styles_and_theme: bool = True
    sync_headers_footers: bool = True
    sync_paragraphs_and_runs: bool = True
    preserve_inline_emphasis: bool = True  # Giữ in đậm/nghiêng/gạch chân cục bộ trên từng từ
    sync_tables: bool = True
    sync_image_sizes: bool = True


@dataclass
class XlsxSyncOptions:
    """Options controlling Excel (.xlsx) format synchronization."""

    sync_page_setup: bool = True
    sync_headers_footers: bool = True
    sync_freeze_panes_and_view: bool = True
    sync_column_widths: bool = True
    sync_row_heights: bool = True
    sync_cell_styles: bool = True
    extend_data_row_style: bool = True  # Tự động lặp style dòng dữ liệu cho các dòng mở rộng
    match_sheet_by_name_first: bool = True
    sync_merged_cells: bool = True
    sync_images: bool = True


@dataclass
class SyncOptions:
    """Top-level synchronization options for a batch run."""

    docx: DocxSyncOptions = field(default_factory=DocxSyncOptions)
    xlsx: XlsxSyncOptions = field(default_factory=XlsxSyncOptions)
    auto_zip: bool = False
    zip_output_path: Optional[Path] = None


@dataclass
class FileTaskResult:
    """Result for a single target file synchronization."""

    source_path: Path
    output_path: Optional[Path]
    status: Literal["success", "error", "skipped"]
    message: str = ""
    details: str = ""


@dataclass
class BatchSummary:
    """Summary of a full synchronization batch run."""

    template_path: Path
    output_dir: Path
    total: int
    succeeded: int
    failed: int
    skipped: int
    cancelled: bool = False
    zip_path: Optional[Path] = None
    results: list[FileTaskResult] = field(default_factory=list)


@dataclass
class ExcelToWordOptions:
    """Options controlling Excel (.xlsx) -> Word (.docx) conversion."""

    split_mode: Literal["single_document", "separate_files"] = "single_document"
    render_mode: Literal["editable", "exact_layout"] = "editable"
    fit_one_page_per_sheet: bool = True
    include_images: bool = True
    beautify_format: bool = True
    auto_zip: bool = False
    zip_output_path: Optional[Path] = None


@dataclass
class WordToExcelOptions:
    """Options controlling Word (.docx) -> Excel (.xlsx) conversion."""

    sheet_mode: Literal["single_sheet", "split_sheets"] = "single_sheet"
    include_images: bool = True
    beautify_format: bool = True
    auto_zip: bool = False
    zip_output_path: Optional[Path] = None


@dataclass
class ConversionSummary:
    """Summary of a Word <-> Excel conversion job."""

    source_path: Path
    output_dir: Path
    output_files: list[Path]
    item_count: int
    zip_path: Optional[Path] = None
