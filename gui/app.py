"""CustomTkinter GUI for Format Sync Tool."""

from __future__ import annotations

from datetime import datetime
import os
from pathlib import Path
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Optional

import customtkinter as ctk

try:
    import windnd
except Exception:  # pragma: no cover - optional Windows drag & drop
    windnd = None

from core.converters import convert_excel_to_word, convert_word_to_excel
from core.engine import (
    DEFAULT_REGISTRY,
    list_excel_sheets,
    run_batch_sync,
    sync_excel_sheets,
    validate_same_format,
)
from core.exceptions import FormatMismatchError, UnsupportedFormatError
from core.models import (
    BatchSummary,
    ConversionSummary,
    DocxSyncOptions,
    ExcelToWordOptions,
    FileTaskResult,
    SyncOptions,
    WordToExcelOptions,
    XlsxSyncOptions,
)
from core.zipper import zip_folder


def _format_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def _decode_drop_path(raw: str | bytes) -> Path:
    if isinstance(raw, bytes):
        for enc in ("mbcs", "utf-8", "cp1258", "latin-1"):
            try:
                return Path(raw.decode(enc))
            except UnicodeDecodeError:
                continue
        return Path(raw.decode("utf-8", errors="replace"))
    return Path(raw)


class FormatSyncApp(ctk.CTk):
    """Main application window for batch format synchronization and folder zipping."""

    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        self.title("Format Sync Tool — Đồng bộ định dạng file hàng loạt")
        self.geometry("1120x800")
        self.minsize(960, 680)

        # State
        self._template_path: Optional[Path] = None
        self._locked_ext: Optional[str] = None
        self._target_paths: list[Path] = []
        self._target_set: set[str] = set()  # normalized lowercase path strings
        self._item_id_by_path: dict[str, str] = {}

        self._worker_thread: Optional[threading.Thread] = None
        self._cancel_event = threading.Event()
        self._ui_queue: queue.Queue[tuple] = queue.Queue()
        self._is_running = False

        # Variables
        self._var_template = tk.StringVar(value="")
        self._var_output_dir = tk.StringVar(value="")
        self._var_recursive_scan = tk.BooleanVar(value=True)
        self._var_auto_zip = tk.BooleanVar(value=False)
        self._var_status = tk.StringVar(value="Sẵn sàng. Hãy chọn file format chuẩn ở Bước 1.")

        # DOCX option vars
        self._var_docx_styles = tk.BooleanVar(value=True)
        self._var_docx_page = tk.BooleanVar(value=True)
        self._var_docx_hf = tk.BooleanVar(value=True)
        self._var_docx_para = tk.BooleanVar(value=True)
        self._var_docx_preserve_inline = tk.BooleanVar(value=True)
        self._var_docx_tables = tk.BooleanVar(value=True)
        self._var_docx_images = tk.BooleanVar(value=True)

        # XLSX option vars
        self._var_xlsx_styles = tk.BooleanVar(value=True)
        self._var_xlsx_extend_rows = tk.BooleanVar(value=True)
        self._var_xlsx_col_width = tk.BooleanVar(value=True)
        self._var_xlsx_row_height = tk.BooleanVar(value=True)
        self._var_xlsx_page = tk.BooleanVar(value=True)
        self._var_xlsx_hf = tk.BooleanVar(value=True)
        self._var_xlsx_view = tk.BooleanVar(value=True)
        self._var_xlsx_match_name = tk.BooleanVar(value=True)
        self._var_xlsx_merged = tk.BooleanVar(value=True)
        self._var_xlsx_images = tk.BooleanVar(value=True)

        # Sheet-sync tab state & variables
        self._sheet_xlsx_path: Optional[Path] = None
        self._sheet_infos: list[tuple[str, int, int]] = []
        self._sheet_target_vars: dict[str, tk.BooleanVar] = {}
        self._var_sheet_file = tk.StringVar(value="")
        self._var_sheet_template = tk.StringVar(value="")
        self._var_sheet_output_dir = tk.StringVar(value="")
        self._var_sheet_auto_zip = tk.BooleanVar(value=False)
        self._var_sheet_status = tk.StringVar(
            value="Sẵn sàng. Hãy chọn 1 file Excel (.xlsx) có nhiều sheet."
        )

        # Converter tab state & variables
        self._conv_source_path: Optional[Path] = None
        self._conv_sheet_infos: list[tuple[str, int, int]] = []
        self._conv_sheet_vars: dict[str, tk.BooleanVar] = {}
        self._var_conv_direction = tk.StringVar(value="Excel (.xlsx) → Word (.docx)")
        self._var_conv_source = tk.StringVar(value="")
        self._var_conv_output_dir = tk.StringVar(value="")
        self._var_conv_auto_zip = tk.BooleanVar(value=False)
        self._var_conv_split_mode = tk.StringVar(value="single_document")
        self._var_conv_render_mode = tk.StringVar(value="editable")
        self._var_conv_fit_page = tk.BooleanVar(value=True)
        self._var_conv_include_images = tk.BooleanVar(value=True)
        self._var_conv_beautify = tk.BooleanVar(value=True)
        self._var_conv_w2e_mode = tk.StringVar(value="single_sheet")
        self._var_conv_status = tk.StringVar(
            value="Sẵn sàng. Hãy chọn file Excel (.xlsx) hoặc Word (.docx) để chuyển đổi."
        )

        self._build_ui()
        self._apply_treeview_style()
        self._setup_drag_and_drop()
        self.after(100, self._poll_queue)

    # ------------------------------------------------------------------
    # UI Construction
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # Header
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 4))
        header.grid_columnconfigure(0, weight=1)

        title_lbl = ctk.CTkLabel(
            header,
            text="Format Sync Tool — Đồng bộ định dạng Word & Excel",
            font=ctk.CTkFont(size=20, weight="bold"),
        )
        title_lbl.grid(row=0, column=0, sticky="w")

        sub_lbl = ctk.CTkLabel(
            header,
            text="Đồng bộ nhiều file cùng định dạng • Đồng bộ các Sheet trong 1 file Excel • Nén thư mục ZIP",
            font=ctk.CTkFont(size=12),
            text_color=("gray40", "gray70"),
        )
        sub_lbl.grid(row=1, column=0, sticky="w")

        self._btn_theme = ctk.CTkSegmentedButton(
            header,
            values=["Tối", "Sáng"],
            command=self._on_theme_change,
            width=120,
        )
        self._btn_theme.set("Tối")
        self._btn_theme.grid(row=0, column=1, rowspan=2, sticky="e")

        self._tabview = ctk.CTkTabview(self)
        self._tabview.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))

        tab_multi = self._tabview.add("Đồng bộ nhiều file (.docx / .xlsx)")
        tab_sheets = self._tabview.add("Đồng bộ Sheet Excel (.xlsx)")
        tab_convert = self._tabview.add("Chuyển đổi Word ⇄ Excel")

        self._build_multi_file_tab(tab_multi)
        self._build_excel_sheets_tab(tab_sheets)
        self._build_converter_tab(tab_convert)

    def _build_multi_file_tab(self, parent: ctk.CTkFrame) -> None:
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(1, weight=3)
        parent.grid_rowconfigure(3, weight=1)

        # Step 1: Template File Card
        tpl_card = ctk.CTkFrame(parent, corner_radius=10)
        tpl_card.grid(row=0, column=0, sticky="ew", padx=6, pady=(6, 6))
        tpl_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            tpl_card,
            text="1. File Format Chuẩn:",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, padx=(14, 10), pady=10, sticky="w")

        self._entry_template = ctk.CTkEntry(
            tpl_card,
            textvariable=self._var_template,
            placeholder_text="Chọn hoặc kéo thả file chuẩn (.docx, .xlsx) vào đây...",
            state="readonly",
        )
        self._entry_template.grid(row=0, column=1, padx=6, pady=10, sticky="ew")

        self._btn_pick_template = ctk.CTkButton(
            tpl_card,
            text="Chọn file chuẩn...",
            width=140,
            command=self._choose_template_file,
        )
        self._btn_pick_template.grid(row=0, column=2, padx=(6, 14), pady=10)

        self._lbl_format_badge = ctk.CTkLabel(
            tpl_card,
            text="Chưa khóa định dạng (Hỗ trợ: .docx, .xlsx)",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=("gray45", "gray70"),
        )
        self._lbl_format_badge.grid(row=1, column=0, columnspan=3, padx=14, pady=(0, 8), sticky="w")

        # Step 2: Target Files Card
        tgt_card = ctk.CTkFrame(parent, corner_radius=10)
        tgt_card.grid(row=1, column=0, sticky="nsew", padx=6, pady=6)
        tgt_card.grid_columnconfigure(0, weight=1)
        tgt_card.grid_rowconfigure(1, weight=1)

        toolbar = ctk.CTkFrame(tgt_card, fg_color="transparent")
        toolbar.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        toolbar.grid_columnconfigure(6, weight=1)

        ctk.CTkLabel(
            toolbar,
            text="2. Các file cần đồng bộ:",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, padx=(2, 10), sticky="w")

        self._btn_add_files = ctk.CTkButton(
            toolbar,
            text="+ Thêm file...",
            width=115,
            command=self._add_target_files,
        )
        self._btn_add_files.grid(row=0, column=1, padx=4)

        self._btn_add_folder = ctk.CTkButton(
            toolbar,
            text="+ Thêm thư mục...",
            width=130,
            command=self._add_target_folder,
        )
        self._btn_add_folder.grid(row=0, column=2, padx=4)

        ctk.CTkCheckBox(
            toolbar,
            text="Quét thư mục con",
            variable=self._var_recursive_scan,
            font=ctk.CTkFont(size=12),
        ).grid(row=0, column=3, padx=(8, 12))

        self._btn_remove_selected = ctk.CTkButton(
            toolbar,
            text="Xóa mục chọn",
            width=110,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=self._remove_selected_targets,
        )
        self._btn_remove_selected.grid(row=0, column=4, padx=4)

        self._btn_clear_targets = ctk.CTkButton(
            toolbar,
            text="Xóa tất cả",
            width=95,
            fg_color=("#D9534F", "#8B2626"),
            hover_color=("#C9302C", "#A83232"),
            command=self._clear_all_targets,
        )
        self._btn_clear_targets.grid(row=0, column=5, padx=4)

        self._lbl_count = ctk.CTkLabel(
            toolbar,
            text="Đã chọn: 0 file",
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self._lbl_count.grid(row=0, column=6, padx=6, sticky="e")

        # Treeview container (fast for unlimited files)
        tree_frame = ctk.CTkFrame(tgt_card, corner_radius=6)
        tree_frame.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 10))
        tree_frame.grid_columnconfigure(0, weight=1)
        tree_frame.grid_rowconfigure(0, weight=1)

        columns = ("idx", "name", "ext", "size", "status", "path")
        self._tree = ttk.Treeview(
            tree_frame,
            columns=columns,
            show="headings",
            selectmode="extended",
        )
        self._tree.heading("idx", text="#")
        self._tree.heading("name", text="Tên file")
        self._tree.heading("ext", text="Định dạng")
        self._tree.heading("size", text="Kích thước")
        self._tree.heading("status", text="Trạng thái")
        self._tree.heading("path", text="Đường dẫn")

        self._tree.column("idx", width=48, minwidth=40, anchor="center", stretch=False)
        self._tree.column("name", width=230, minwidth=140, anchor="w")
        self._tree.column("ext", width=80, minwidth=70, anchor="center", stretch=False)
        self._tree.column("size", width=95, minwidth=80, anchor="e", stretch=False)
        self._tree.column("status", width=155, minwidth=110, anchor="w")
        self._tree.column("path", width=430, minwidth=200, anchor="w")

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self._tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self._tree.xview)
        self._tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self._tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        self._tree.bind("<Delete>", lambda _e: self._remove_selected_targets())
        self._tree.bind("<Control-a>", self._select_all_tree)

        # Step 3: Split Options & Output/ZIP
        mid_frame = ctk.CTkFrame(parent, fg_color="transparent")
        mid_frame.grid(row=2, column=0, sticky="ew", padx=6, pady=6)
        mid_frame.grid_columnconfigure(0, weight=1)
        mid_frame.grid_columnconfigure(1, weight=1)

        # Left: Format Options Card
        self._opts_card = ctk.CTkFrame(mid_frame, corner_radius=10)
        self._opts_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        self._opts_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            self._opts_card,
            text="3. Tùy chọn đồng bộ format",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, padx=14, pady=(10, 6), sticky="w")

        self._opts_container = ctk.CTkFrame(self._opts_card, fg_color="transparent")
        self._opts_container.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 10))
        self._render_format_options()

        # Right: Output & ZIP Card
        out_card = ctk.CTkFrame(mid_frame, corner_radius=10)
        out_card.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        out_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            out_card,
            text="4. Xuất file & Nén thư mục ZIP",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, columnspan=3, padx=14, pady=(10, 6), sticky="w")

        ctk.CTkLabel(out_card, text="Thư mục xuất:").grid(row=1, column=0, padx=(14, 6), pady=6, sticky="w")
        self._entry_output = ctk.CTkEntry(
            out_card,
            textvariable=self._var_output_dir,
            placeholder_text="Chọn thư mục chứa các file sau khi đồng bộ...",
        )
        self._entry_output.grid(row=1, column=1, padx=4, pady=6, sticky="ew")
        ctk.CTkButton(
            out_card,
            text="Chọn...",
            width=80,
            command=self._choose_output_dir,
        ).grid(row=1, column=2, padx=(4, 14), pady=6)

        ctk.CTkCheckBox(
            out_card,
            text="Tự động nén thư mục xuất thành file .zip sau khi đồng bộ",
            variable=self._var_auto_zip,
            font=ctk.CTkFont(size=12),
        ).grid(row=2, column=0, columnspan=3, padx=14, pady=(4, 8), sticky="w")

        zip_btn_row = ctk.CTkFrame(out_card, fg_color="transparent")
        zip_btn_row.grid(row=3, column=0, columnspan=3, sticky="ew", padx=14, pady=(2, 12))

        self._btn_zip_output = ctk.CTkButton(
            zip_btn_row,
            text="Nén thư mục kết quả (.zip)",
            width=190,
            fg_color=("#2E7D32", "#256D29"),
            hover_color=("#256428", "#2E8B34"),
            command=self._zip_output_folder,
        )
        self._btn_zip_output.pack(side="left", padx=(0, 8))

        self._btn_zip_any = ctk.CTkButton(
            zip_btn_row,
            text="Nén thư mục bất kỳ...",
            width=155,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=self._zip_any_folder,
        )
        self._btn_zip_any.pack(side="left", padx=(0, 8))

        self._btn_open_out = ctk.CTkButton(
            zip_btn_row,
            text="Mở thư mục",
            width=105,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=self._open_output_dir,
        )
        self._btn_open_out.pack(side="left")

        # Step 5: Controls, Progress & Log
        bottom_card = ctk.CTkFrame(parent, corner_radius=10)
        bottom_card.grid(row=3, column=0, sticky="nsew", padx=6, pady=(6, 6))
        bottom_card.grid_columnconfigure(0, weight=1)
        bottom_card.grid_rowconfigure(2, weight=1)

        ctrl_row = ctk.CTkFrame(bottom_card, fg_color="transparent")
        ctrl_row.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        ctrl_row.grid_columnconfigure(0, weight=1)

        self._lbl_status = ctk.CTkLabel(
            ctrl_row,
            textvariable=self._var_status,
            font=ctk.CTkFont(size=12, weight="bold"),
            anchor="w",
        )
        self._lbl_status.grid(row=0, column=0, sticky="ew", padx=(2, 10))

        self._btn_cancel = ctk.CTkButton(
            ctrl_row,
            text="Dừng",
            width=90,
            state="disabled",
            fg_color=("#D9534F", "#8B2626"),
            hover_color=("#C9302C", "#A83232"),
            command=self._cancel_batch,
        )
        self._btn_cancel.grid(row=0, column=1, padx=(0, 8))

        self._btn_start = ctk.CTkButton(
            ctrl_row,
            text="Bắt đầu đồng bộ",
            width=170,
            height=36,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._start_batch,
        )
        self._btn_start.grid(row=0, column=2)

        self._progress = ctk.CTkProgressBar(bottom_card)
        self._progress.set(0)
        self._progress.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 8))

        self._log_box = ctk.CTkTextbox(bottom_card, height=100, font=ctk.CTkFont(family="Consolas", size=12))
        self._log_box.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 10))
        self._log_box.configure(state="disabled")

    def _build_excel_sheets_tab(self, parent: ctk.CTkFrame) -> None:
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(1, weight=3)
        parent.grid_rowconfigure(3, weight=1)

        # Step 1: Select Multi-Sheet Excel File & Reference Sheet
        top_card = ctk.CTkFrame(parent, corner_radius=10)
        top_card.grid(row=0, column=0, sticky="ew", padx=6, pady=6)
        top_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            top_card,
            text="1. File Excel nhiều Sheet (.xlsx):",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, padx=(14, 10), pady=10, sticky="w")

        self._entry_sheet_file = ctk.CTkEntry(
            top_card,
            textvariable=self._var_sheet_file,
            placeholder_text="Chọn hoặc kéo thả 1 file Excel (.xlsx) có nhiều sheet vào đây...",
            state="readonly",
        )
        self._entry_sheet_file.grid(row=0, column=1, padx=6, pady=10, sticky="ew")

        self._btn_pick_sheet_file = ctk.CTkButton(
            top_card,
            text="Chọn file Excel...",
            width=140,
            command=self._choose_sheet_excel_file,
        )
        self._btn_pick_sheet_file.grid(row=0, column=2, padx=(6, 14), pady=10)

        ctk.CTkLabel(
            top_card,
            text="2. Chọn Sheet format chuẩn:",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=1, column=0, padx=(14, 10), pady=(0, 12), sticky="w")

        self._opt_sheet_template = ctk.CTkOptionMenu(
            top_card,
            values=["(Chưa tải file Excel)"],
            variable=self._var_sheet_template,
            command=self._on_template_sheet_changed,
            state="disabled",
            width=280,
        )
        self._opt_sheet_template.grid(row=1, column=1, padx=6, pady=(0, 12), sticky="w")

        self._lbl_sheet_summary = ctk.CTkLabel(
            top_card,
            text="Chưa có dữ liệu sheet",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=("gray45", "gray70"),
        )
        self._lbl_sheet_summary.grid(row=1, column=2, padx=(6, 14), pady=(0, 12), sticky="e")

        # Step 3: Remaining Target Sheets Checklist
        sheets_card = ctk.CTkFrame(parent, corner_radius=10)
        sheets_card.grid(row=1, column=0, sticky="nsew", padx=6, pady=6)
        sheets_card.grid_columnconfigure(0, weight=1)
        sheets_card.grid_rowconfigure(1, weight=1)

        s_toolbar = ctk.CTkFrame(sheets_card, fg_color="transparent")
        s_toolbar.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        s_toolbar.grid_columnconfigure(3, weight=1)

        ctk.CTkLabel(
            s_toolbar,
            text="3. Các Sheet còn lại sẽ được đồng bộ theo Sheet chuẩn:",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, padx=(2, 12), sticky="w")

        ctk.CTkButton(
            s_toolbar,
            text="Chọn tất cả",
            width=105,
            command=lambda: self._toggle_all_target_sheets(True),
        ).grid(row=0, column=1, padx=4)

        ctk.CTkButton(
            s_toolbar,
            text="Bỏ chọn tất cả",
            width=115,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=lambda: self._toggle_all_target_sheets(False),
        ).grid(row=0, column=2, padx=4)

        self._lbl_sheet_count = ctk.CTkLabel(
            s_toolbar,
            text="Đã chọn: 0 sheet",
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self._lbl_sheet_count.grid(row=0, column=3, padx=6, sticky="e")

        self._sheet_list_frame = ctk.CTkScrollableFrame(sheets_card, corner_radius=6)
        self._sheet_list_frame.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 10))
        self._sheet_list_frame.grid_columnconfigure(0, weight=1)

        # Step 4: Excel Options & Output / ZIP
        mid_s = ctk.CTkFrame(parent, fg_color="transparent")
        mid_s.grid(row=2, column=0, sticky="ew", padx=6, pady=6)
        mid_s.grid_columnconfigure(0, weight=1)
        mid_s.grid_columnconfigure(1, weight=1)

        opts_s_card = ctk.CTkFrame(mid_s, corner_radius=10)
        opts_s_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        opts_s_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            opts_s_card,
            text="4. Tùy chọn đồng bộ Sheet Excel",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, padx=14, pady=(10, 6), sticky="w")

        opts_s_inner = ctk.CTkFrame(opts_s_card, fg_color="transparent")
        opts_s_inner.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 10))
        sheet_opts = [
            ("Style ô (font, màu nền, viền, căn lề, số)", self._var_xlsx_styles),
            ("Mở rộng style dòng dữ liệu nhiều dòng", self._var_xlsx_extend_rows),
            ("Đồng bộ độ rộng cột", self._var_xlsx_col_width),
            ("Đồng bộ chiều cao dòng", self._var_xlsx_row_height),
            ("Trang in, lề trang & Header/Footer/Freeze", self._var_xlsx_page),
            ("Đồng bộ vị trí ô & Merge Center", self._var_xlsx_merged),
            ("Đồng bộ ảnh (crop, kích thước & lề ảnh)", self._var_xlsx_images),
        ]
        for idx, (label, var) in enumerate(sheet_opts):
            ctk.CTkCheckBox(
                opts_s_inner,
                text=label,
                variable=var,
                font=ctk.CTkFont(size=12),
            ).grid(row=idx // 2, column=idx % 2, sticky="w", padx=(0, 14), pady=4)

        out_s_card = ctk.CTkFrame(mid_s, corner_radius=10)
        out_s_card.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        out_s_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            out_s_card,
            text="5. Xuất kết quả & Nén ZIP",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, columnspan=3, padx=14, pady=(10, 6), sticky="w")

        ctk.CTkLabel(out_s_card, text="Thư mục xuất:").grid(row=1, column=0, padx=(14, 6), pady=6, sticky="w")
        ctk.CTkEntry(
            out_s_card,
            textvariable=self._var_sheet_output_dir,
            placeholder_text="Thư mục lưu file Excel sau khi đồng bộ các Sheet...",
        ).grid(row=1, column=1, padx=4, pady=6, sticky="ew")
        ctk.CTkButton(
            out_s_card,
            text="Chọn...",
            width=80,
            command=self._choose_sheet_output_dir,
        ).grid(row=1, column=2, padx=(4, 14), pady=6)

        ctk.CTkCheckBox(
            out_s_card,
            text="Tự động nén thư mục xuất thành file .zip sau khi đồng bộ",
            variable=self._var_sheet_auto_zip,
            font=ctk.CTkFont(size=12),
        ).grid(row=2, column=0, columnspan=3, padx=14, pady=(4, 8), sticky="w")

        s_zip_row = ctk.CTkFrame(out_s_card, fg_color="transparent")
        s_zip_row.grid(row=3, column=0, columnspan=3, sticky="ew", padx=14, pady=(2, 12))

        self._btn_sheet_zip = ctk.CTkButton(
            s_zip_row,
            text="Nén thư mục kết quả (.zip)",
            width=190,
            fg_color=("#2E7D32", "#256D29"),
            hover_color=("#256428", "#2E8B34"),
            command=self._zip_sheet_output_folder,
        )
        self._btn_sheet_zip.pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            s_zip_row,
            text="Mở thư mục",
            width=110,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=self._open_sheet_output_dir,
        ).pack(side="left")

        # Bottom: Progress, Start & Log for Sheet Sync
        bottom_s = ctk.CTkFrame(parent, corner_radius=10)
        bottom_s.grid(row=3, column=0, sticky="nsew", padx=6, pady=6)
        bottom_s.grid_columnconfigure(0, weight=1)
        bottom_s.grid_rowconfigure(2, weight=1)

        s_ctrl = ctk.CTkFrame(bottom_s, fg_color="transparent")
        s_ctrl.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        s_ctrl.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            s_ctrl,
            textvariable=self._var_sheet_status,
            font=ctk.CTkFont(size=12, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=(2, 10))

        self._btn_start_sheets = ctk.CTkButton(
            s_ctrl,
            text="Đồng bộ các Sheet",
            width=180,
            height=36,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._start_sheet_sync,
        )
        self._btn_start_sheets.grid(row=0, column=1)

        self._sheet_progress = ctk.CTkProgressBar(bottom_s)
        self._sheet_progress.set(0)
        self._sheet_progress.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 8))

        self._sheet_log_box = ctk.CTkTextbox(bottom_s, height=100, font=ctk.CTkFont(family="Consolas", size=12))
        self._sheet_log_box.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 10))
        self._sheet_log_box.configure(state="disabled")

    def _build_converter_tab(self, parent: ctk.CTkFrame) -> None:
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(1, weight=2)
        parent.grid_rowconfigure(3, weight=1)

        # Top Card: Direction + Source file
        top_c = ctk.CTkFrame(parent, corner_radius=10)
        top_c.grid(row=0, column=0, sticky="ew", padx=6, pady=6)
        top_c.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            top_c,
            text="1. Chiều chuyển đổi:",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, padx=(14, 10), pady=(10, 6), sticky="w")

        self._seg_conv_dir = ctk.CTkSegmentedButton(
            top_c,
            values=["Excel (.xlsx) → Word (.docx)", "Word (.docx) → Excel (.xlsx)"],
            variable=self._var_conv_direction,
            command=self._on_conv_direction_change,
        )
        self._seg_conv_dir.grid(row=0, column=1, columnspan=2, padx=6, pady=(10, 6), sticky="w")

        ctk.CTkLabel(
            top_c,
            text="2. File nguồn:",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=1, column=0, padx=(14, 10), pady=(4, 12), sticky="w")

        self._entry_conv_source = ctk.CTkEntry(
            top_c,
            textvariable=self._var_conv_source,
            placeholder_text="Chọn hoặc kéo thả file Excel (.xlsx) hoặc Word (.docx) vào đây...",
            state="readonly",
        )
        self._entry_conv_source.grid(row=1, column=1, padx=6, pady=(4, 12), sticky="ew")

        self._btn_pick_conv_file = ctk.CTkButton(
            top_c,
            text="Chọn file...",
            width=140,
            command=self._choose_conv_source_file,
        )
        self._btn_pick_conv_file.grid(row=1, column=2, padx=(6, 14), pady=(4, 12))

        # Middle Top Card: Sheet Checklist (for Excel -> Word) or Info Card (for Word -> Excel)
        self._conv_sheets_card = ctk.CTkFrame(parent, corner_radius=10)
        self._conv_sheets_card.grid(row=1, column=0, sticky="nsew", padx=6, pady=6)
        self._conv_sheets_card.grid_columnconfigure(0, weight=1)
        self._conv_sheets_card.grid_rowconfigure(1, weight=1)

        c_toolbar = ctk.CTkFrame(self._conv_sheets_card, fg_color="transparent")
        c_toolbar.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        c_toolbar.grid_columnconfigure(3, weight=1)

        self._lbl_conv_list_title = ctk.CTkLabel(
            c_toolbar,
            text="3. Danh sách Sheet cần chuyển sang Word:",
            font=ctk.CTkFont(size=14, weight="bold"),
        )
        self._lbl_conv_list_title.grid(row=0, column=0, padx=(2, 12), sticky="w")

        self._btn_conv_sel_all = ctk.CTkButton(
            c_toolbar,
            text="Chọn tất cả",
            width=105,
            command=lambda: self._toggle_all_conv_sheets(True),
        )
        self._btn_conv_sel_all.grid(row=0, column=1, padx=4)

        self._btn_conv_desel_all = ctk.CTkButton(
            c_toolbar,
            text="Bỏ chọn tất cả",
            width=115,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=lambda: self._toggle_all_conv_sheets(False),
        )
        self._btn_conv_desel_all.grid(row=0, column=2, padx=4)

        self._lbl_conv_sheet_count = ctk.CTkLabel(
            c_toolbar,
            text="Đã chọn: 0 sheet",
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self._lbl_conv_sheet_count.grid(row=0, column=3, padx=6, sticky="e")

        self._conv_sheet_list_frame = ctk.CTkScrollableFrame(self._conv_sheets_card, corner_radius=6)
        self._conv_sheet_list_frame.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 10))
        self._conv_sheet_list_frame.grid_columnconfigure(0, weight=1)

        # Middle Bottom: Options + Output / ZIP
        mid_c = ctk.CTkFrame(parent, fg_color="transparent")
        mid_c.grid(row=2, column=0, sticky="ew", padx=6, pady=6)
        mid_c.grid_columnconfigure(0, weight=1)
        mid_c.grid_columnconfigure(1, weight=1)

        self._conv_opts_card = ctk.CTkFrame(mid_c, corner_radius=10)
        self._conv_opts_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        self._conv_opts_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            self._conv_opts_card,
            text="4. Tùy chọn chuyển đổi",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, padx=14, pady=(10, 6), sticky="w")

        self._conv_opts_inner = ctk.CTkFrame(self._conv_opts_card, fg_color="transparent")
        self._conv_opts_inner.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 10))
        self._render_converter_options()

        out_c_card = ctk.CTkFrame(mid_c, corner_radius=10)
        out_c_card.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        out_c_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            out_c_card,
            text="5. Xuất file & Nén ZIP",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, columnspan=3, padx=14, pady=(10, 6), sticky="w")

        ctk.CTkLabel(out_c_card, text="Thư mục xuất:").grid(row=1, column=0, padx=(14, 6), pady=6, sticky="w")
        ctk.CTkEntry(
            out_c_card,
            textvariable=self._var_conv_output_dir,
            placeholder_text="Thư mục lưu file sau khi chuyển đổi...",
        ).grid(row=1, column=1, padx=4, pady=6, sticky="ew")
        ctk.CTkButton(
            out_c_card,
            text="Chọn...",
            width=80,
            command=self._choose_conv_output_dir,
        ).grid(row=1, column=2, padx=(4, 14), pady=6)

        ctk.CTkCheckBox(
            out_c_card,
            text="Tự động nén thư mục xuất thành file .zip sau khi chuyển đổi",
            variable=self._var_conv_auto_zip,
            font=ctk.CTkFont(size=12),
        ).grid(row=2, column=0, columnspan=3, padx=14, pady=(4, 8), sticky="w")

        c_zip_row = ctk.CTkFrame(out_c_card, fg_color="transparent")
        c_zip_row.grid(row=3, column=0, columnspan=3, sticky="ew", padx=14, pady=(2, 12))

        self._btn_conv_zip = ctk.CTkButton(
            c_zip_row,
            text="Nén thư mục kết quả (.zip)",
            width=190,
            fg_color=("#2E7D32", "#256D29"),
            hover_color=("#256428", "#2E8B34"),
            command=self._zip_conv_output_folder,
        )
        self._btn_conv_zip.pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            c_zip_row,
            text="Mở thư mục",
            width=110,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=self._open_conv_output_dir,
        ).pack(side="left")

        # Bottom: Progress, Start & Log
        bottom_c = ctk.CTkFrame(parent, corner_radius=10)
        bottom_c.grid(row=3, column=0, sticky="nsew", padx=6, pady=6)
        bottom_c.grid_columnconfigure(0, weight=1)
        bottom_c.grid_rowconfigure(2, weight=1)

        c_ctrl = ctk.CTkFrame(bottom_c, fg_color="transparent")
        c_ctrl.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        c_ctrl.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            c_ctrl,
            textvariable=self._var_conv_status,
            font=ctk.CTkFont(size=12, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=(2, 10))

        self._btn_start_conv = ctk.CTkButton(
            c_ctrl,
            text="Bắt đầu chuyển đổi",
            width=180,
            height=36,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._start_conversion,
        )
        self._btn_start_conv.grid(row=0, column=1)

        self._conv_progress = ctk.CTkProgressBar(bottom_c)
        self._conv_progress.set(0)
        self._conv_progress.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 8))

        self._conv_log_box = ctk.CTkTextbox(bottom_c, height=100, font=ctk.CTkFont(family="Consolas", size=12))
        self._conv_log_box.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 10))
        self._conv_log_box.configure(state="disabled")

    def _render_converter_options(self) -> None:
        for child in self._conv_opts_inner.winfo_children():
            child.destroy()

        is_e2w = self._var_conv_direction.get().startswith("Excel")
        if is_e2w:
            ctk.CTkLabel(
                self._conv_opts_inner,
                text="Kiểu xuất file Word:",
                font=ctk.CTkFont(size=12, weight="bold"),
            ).grid(row=0, column=0, sticky="w", pady=(0, 2))
            ctk.CTkRadioButton(
                self._conv_opts_inner,
                text="1 file Word có N trang (mỗi trang = 1 sheet)",
                variable=self._var_conv_split_mode,
                value="single_document",
                font=ctk.CTkFont(size=12),
            ).grid(row=1, column=0, sticky="w", pady=2)
            ctk.CTkRadioButton(
                self._conv_opts_inner,
                text="N file Word riêng (mỗi file 1 trang = 1 sheet)",
                variable=self._var_conv_split_mode,
                value="separate_files",
                font=ctk.CTkFont(size=12),
            ).grid(row=2, column=0, sticky="w", pady=2)

            ctk.CTkLabel(
                self._conv_opts_inner,
                text="Chế độ dựng nội dung:",
                font=ctk.CTkFont(size=12, weight="bold"),
            ).grid(row=0, column=1, sticky="w", padx=(18, 0), pady=(0, 2))
            ctk.CTkRadioButton(
                self._conv_opts_inner,
                text="Chỉnh sửa được (Bảng, chữ, ô gộp, ảnh)",
                variable=self._var_conv_render_mode,
                value="editable",
                font=ctk.CTkFont(size=12),
            ).grid(row=1, column=1, sticky="w", padx=(18, 0), pady=2)
            ctk.CTkRadioButton(
                self._conv_opts_inner,
                text="Khớp bố cục trang in 100% (1 trang/sheet qua Excel)",
                variable=self._var_conv_render_mode,
                value="exact_layout",
                font=ctk.CTkFont(size=12),
            ).grid(row=2, column=1, sticky="w", padx=(18, 0), pady=2)

            ctk.CTkCheckBox(
                self._conv_opts_inner,
                text="Tự động căn vừa 1 trang cho mỗi sheet",
                variable=self._var_conv_fit_page,
                font=ctk.CTkFont(size=12),
            ).grid(row=3, column=0, sticky="w", pady=(6, 0))
            ctk.CTkCheckBox(
                self._conv_opts_inner,
                text="Bao gồm hình ảnh (giữ nguyên phần crop)",
                variable=self._var_conv_include_images,
                font=ctk.CTkFont(size=12),
            ).grid(row=3, column=1, sticky="w", padx=(18, 0), pady=(6, 0))
            ctk.CTkCheckBox(
                self._conv_opts_inner,
                text="Làm đẹp format (căn chỉnh gọn đẹp, viền/padding/màu)",
                variable=self._var_conv_beautify,
                font=ctk.CTkFont(size=12, weight="bold"),
            ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 0))
        else:
            ctk.CTkLabel(
                self._conv_opts_inner,
                text="Kiểu chia Sheet trong Excel:",
                font=ctk.CTkFont(size=12, weight="bold"),
            ).grid(row=0, column=0, sticky="w", pady=(0, 4))
            ctk.CTkRadioButton(
                self._conv_opts_inner,
                text="Gộp toàn bộ nội dung & bảng vào 1 Sheet",
                variable=self._var_conv_w2e_mode,
                value="single_sheet",
                font=ctk.CTkFont(size=12),
            ).grid(row=1, column=0, sticky="w", pady=3)
            ctk.CTkRadioButton(
                self._conv_opts_inner,
                text="Tách các phần (Heading) / Bảng thành nhiều Sheet",
                variable=self._var_conv_w2e_mode,
                value="split_sheets",
                font=ctk.CTkFont(size=12),
            ).grid(row=2, column=0, sticky="w", pady=3)
            ctk.CTkCheckBox(
                self._conv_opts_inner,
                text="Bao gồm hình ảnh (giữ nguyên phần crop)",
                variable=self._var_conv_include_images,
                font=ctk.CTkFont(size=12),
            ).grid(row=3, column=0, sticky="w", pady=(6, 0))
            ctk.CTkCheckBox(
                self._conv_opts_inner,
                text="Làm đẹp format (căn cột/hàng, viền/header/zebra)",
                variable=self._var_conv_beautify,
                font=ctk.CTkFont(size=12, weight="bold"),
            ).grid(row=4, column=0, sticky="w", pady=(6, 0))

    def _render_format_options(self) -> None:
        for child in self._opts_container.winfo_children():
            child.destroy()

        if self._locked_ext == ".xlsx":
            items = [
                ("Style ô (font, màu nền, viền, căn lề, định dạng số)", self._var_xlsx_styles),
                ("Mở rộng style dòng dữ liệu cho bảng nhiều dòng", self._var_xlsx_extend_rows),
                ("Đồng bộ độ rộng cột", self._var_xlsx_col_width),
                ("Đồng bộ chiều cao dòng", self._var_xlsx_row_height),
                ("Thiết lập trang in & lề trang", self._var_xlsx_page),
                ("Header / Footer in ấn & Freeze Panes / Gridlines", self._var_xlsx_hf),
                ("Khớp sheet theo tên trước (khác tên khớp thứ tự)", self._var_xlsx_match_name),
                ("Đồng bộ vị trí ô & Merge Center", self._var_xlsx_merged),
                ("Đồng bộ ảnh (crop, kích thước & lề ảnh)", self._var_xlsx_images),
            ]
            for idx, (label, var) in enumerate(items):
                ctk.CTkCheckBox(
                    self._opts_container,
                    text=label,
                    variable=var,
                    font=ctk.CTkFont(size=12),
                ).grid(row=idx // 2, column=idx % 2, sticky="w", padx=(0, 14), pady=3)
        else:
            # Default / .docx options
            items = [
                ("Styles, Theme & Settings (Font, cỡ chữ, màu, Heading)", self._var_docx_styles),
                ("Khổ giấy, lề trang & hướng trang", self._var_docx_page),
                ("Header & Footer (bao gồm ảnh/logo)", self._var_docx_hf),
                ("Đoạn văn, căn lề, khoảng cách & màu chữ", self._var_docx_para),
                ("Giữ in đậm / nghiêng / gạch chân cục bộ", self._var_docx_preserve_inline),
                ("Đồng bộ bảng biểu (viền, màu tiêu đề, style)", self._var_docx_tables),
                ("Đồng bộ ảnh (kích thước, crop & lề ảnh)", self._var_docx_images),
            ]
            for idx, (label, var) in enumerate(items):
                ctk.CTkCheckBox(
                    self._opts_container,
                    text=label,
                    variable=var,
                    font=ctk.CTkFont(size=12),
                ).grid(row=idx // 2, column=idx % 2, sticky="w", padx=(0, 14), pady=4)

    def _apply_treeview_style(self) -> None:
        mode = ctk.get_appearance_mode().lower()
        style = ttk.Style()
        style.theme_use("clam")

        if mode == "dark":
            bg = "#23262B"
            fg = "#EAECEE"
            head_bg = "#2F343C"
            head_fg = "#FFFFFF"
            sel_bg = "#1F6AA5"
            border = "#383D45"
        else:
            bg = "#FFFFFF"
            fg = "#1C1E21"
            head_bg = "#E5E7EB"
            head_fg = "#111827"
            sel_bg = "#2563EB"
            border = "#D1D5DB"

        style.configure(
            "Treeview",
            background=bg,
            foreground=fg,
            fieldbackground=bg,
            bordercolor=border,
            rowheight=26,
            font=("Segoe UI", 10),
        )
        style.configure(
            "Treeview.Heading",
            background=head_bg,
            foreground=head_fg,
            relief="flat",
            font=("Segoe UI", 10, "bold"),
        )
        style.map("Treeview", background=[("selected", sel_bg)], foreground=[("selected", "#FFFFFF")])
        style.map("Treeview.Heading", background=[("active", sel_bg)])

    def _on_theme_change(self, choice: str) -> None:
        ctk.set_appearance_mode("Dark" if choice == "Tối" else "Light")
        self._apply_treeview_style()

    def _setup_drag_and_drop(self) -> None:
        if windnd is None:
            return
        try:
            windnd.hook_dropfiles(self._entry_template, func=self._on_drop_template)
            windnd.hook_dropfiles(self._tree, func=self._on_drop_targets)
            windnd.hook_dropfiles(self._entry_sheet_file, func=self._on_drop_sheet_file)
            windnd.hook_dropfiles(self._entry_conv_source, func=self._on_drop_conv_file)
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Logging & Helpers
    # ------------------------------------------------------------------
    def _log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self._log_box.configure(state="normal")
        self._log_box.insert("end", f"[{ts}] {msg}\n")
        self._log_box.see("end")
        self._log_box.configure(state="disabled")

    def _select_all_tree(self, _event: tk.Event) -> str:
        self._tree.selection_set(self._tree.get_children())
        return "break"

    def _refresh_counter(self) -> None:
        self._lbl_count.configure(text=f"Đã chọn: {len(self._target_paths)} file")

    def _build_options(self) -> SyncOptions:
        return SyncOptions(
            docx=DocxSyncOptions(
                sync_styles_and_theme=self._var_docx_styles.get(),
                sync_page_setup=self._var_docx_page.get(),
                sync_headers_footers=self._var_docx_hf.get(),
                sync_paragraphs_and_runs=self._var_docx_para.get(),
                preserve_inline_emphasis=self._var_docx_preserve_inline.get(),
                sync_tables=self._var_docx_tables.get(),
                sync_image_sizes=self._var_docx_images.get(),
            ),
            xlsx=XlsxSyncOptions(
                sync_cell_styles=self._var_xlsx_styles.get(),
                extend_data_row_style=self._var_xlsx_extend_rows.get(),
                sync_column_widths=self._var_xlsx_col_width.get(),
                sync_row_heights=self._var_xlsx_row_height.get(),
                sync_page_setup=self._var_xlsx_page.get(),
                sync_headers_footers=self._var_xlsx_hf.get(),
                sync_freeze_panes_and_view=self._var_xlsx_hf.get(),
                match_sheet_by_name_first=self._var_xlsx_match_name.get(),
                sync_merged_cells=self._var_xlsx_merged.get(),
                sync_images=self._var_xlsx_images.get(),
            ),
            auto_zip=self._var_auto_zip.get(),
        )

    # ------------------------------------------------------------------
    # Template Selection & Format Locking
    # ------------------------------------------------------------------
    def _choose_template_file(self) -> None:
        supported = DEFAULT_REGISTRY.get_supported_extensions()
        patterns = " ".join(f"*{ext}" for ext in supported)
        file_path = filedialog.askopenfilename(
            title="Chọn file format chuẩn",
            filetypes=[
                ("File hỗ trợ (*.docx, *.xlsx)", patterns),
                ("Word Document (*.docx)", "*.docx"),
                ("Excel Workbook (*.xlsx)", "*.xlsx"),
            ],
        )
        if file_path:
            self._set_template(Path(file_path))

    def _on_drop_template(self, files: list) -> None:
        if not files or self._is_running:
            return
        first = _decode_drop_path(files[0])
        self.after(10, lambda p=first: self._handle_dropped_template(p))

    def _handle_dropped_template(self, first: Path) -> None:
        if first.is_file():
            self._set_template(first)
        else:
            messagebox.showwarning("Không hợp lệ", "Vui lòng kéo thả một file (không phải thư mục) làm file chuẩn.")

    def _set_template(self, path: Path) -> None:
        try:
            formatter = DEFAULT_REGISTRY.get_formatter(path)
        except UnsupportedFormatError as exc:
            messagebox.showerror("Định dạng chưa hỗ trợ", str(exc))
            self._log(f"Từ chối file chuẩn '{path.name}': {exc}")
            return

        new_ext = path.suffix.lower()

        # Check if existing target files conflict with the new template format
        if self._target_paths and self._locked_ext and self._locked_ext != new_ext:
            keep = messagebox.askyesno(
                "Đổi định dạng file chuẩn",
                f"File chuẩn mới có định dạng '{new_ext}', khác với danh sách hiện tại ('{self._locked_ext}').\n"
                "Hệ thống bắt buộc file chuẩn và các file đích phải cùng định dạng.\n\n"
                "Bạn có muốn xóa các file khác định dạng trong danh sách hiện tại không?",
            )
            if not keep:
                return
            self._clear_all_targets()

        # Remove template itself from targets if it happens to be in the list
        tpl_resolved = str(path.resolve()).lower()
        if tpl_resolved in self._target_set:
            self._remove_paths([path.resolve()])

        self._template_path = path.resolve()
        self._locked_ext = new_ext
        self._var_template.set(str(self._template_path))
        self._lbl_format_badge.configure(
            text=f"✓ Đã khóa định dạng chuẩn: {new_ext.upper()} — {formatter.display_name}",
            text_color=("#1B7A3E", "#4ADE80"),
        )
        self._render_format_options()

        if not self._var_output_dir.get().strip():
            suggested_out = self._template_path.parent / "output_synced"
            self._var_output_dir.set(str(suggested_out))

        self._var_status.set(f"Đã chọn file chuẩn ({new_ext}). Hãy thêm các file {new_ext} cần đồng bộ.")
        self._log(f"Đã đặt file format chuẩn: {self._template_path} ({formatter.display_name})")

    # ------------------------------------------------------------------
    # Target File Management (Strict Same-Format Enforcement)
    # ------------------------------------------------------------------
    def _require_template(self) -> bool:
        if self._template_path is None or self._locked_ext is None:
            messagebox.showwarning(
                "Chưa có file chuẩn",
                "Vui lòng chọn 'File Format Chuẩn' ở Bước 1 trước.\n"
                "Các file thêm vào sau đó bắt buộc phải cùng định dạng với file chuẩn.",
            )
            return False
        return True

    def _add_target_files(self) -> None:
        if not self._require_template():
            return
        assert self._locked_ext is not None
        ext = self._locked_ext
        paths = filedialog.askopenfilenames(
            title=f"Chọn các file {ext} cần đồng bộ (không giới hạn số lượng)",
            filetypes=[(f"File chuẩn ({ext})", f"*{ext}"), ("Tất cả file", "*.*")],
        )
        if paths:
            self._ingest_paths([Path(p) for p in paths])

    def _add_target_folder(self) -> None:
        if not self._require_template():
            return
        folder = filedialog.askdirectory(title="Chọn thư mục chứa các file cần đồng bộ")
        if not folder:
            return
        self._ingest_paths([Path(folder)])

    def _on_drop_targets(self, files: list) -> None:
        if self._is_running:
            return
        decoded = [_decode_drop_path(item) for item in files]
        self.after(10, lambda paths=decoded: self._handle_dropped_targets(paths))

    def _handle_dropped_targets(self, decoded: list[Path]) -> None:
        if not self._require_template():
            return
        self._ingest_paths(decoded)

    def _ingest_paths(self, incoming: list[Path]) -> None:
        assert self._template_path is not None and self._locked_ext is not None
        expected_ext = self._locked_ext
        tpl_norm = str(self._template_path.resolve()).lower()

        candidates: list[Path] = []
        recursive = self._var_recursive_scan.get()

        for p in incoming:
            if p.is_dir():
                walker = os.walk(p) if recursive else [(str(p), [], os.listdir(p))]
                for root, _, filenames in walker:
                    for fname in sorted(filenames):
                        if fname.startswith("~$"):  # Skip Office temp lock files
                            continue
                        fp = Path(root) / fname
                        if fp.suffix.lower() == expected_ext:
                            candidates.append(fp)
            elif p.is_file():
                candidates.append(p)

        added = 0
        skipped_dup = 0
        skipped_self = 0
        mismatched: list[str] = []

        for fp in candidates:
            resolved = fp.resolve()
            norm = str(resolved).lower()

            if resolved.suffix.lower() != expected_ext:
                mismatched.append(f"{resolved.name} ({resolved.suffix.lower() or 'không có đuôi'})")
                continue

            if norm == tpl_norm:
                skipped_self += 1
                continue

            if norm in self._target_set:
                skipped_dup += 1
                continue

            self._target_set.add(norm)
            self._target_paths.append(resolved)
            idx = len(self._target_paths)
            try:
                size_str = _format_size(resolved.stat().st_size)
            except OSError:
                size_str = "-"

            item_id = self._tree.insert(
                "",
                "end",
                values=(idx, resolved.name, resolved.suffix.lower(), size_str, "Chờ xử lý", str(resolved)),
            )
            self._item_id_by_path[norm] = item_id
            added += 1

        self._refresh_counter()
        self._log(
            f"Đã thêm {added} file {expected_ext}"
            + (f" (bỏ qua {skipped_dup} file trùng" if skipped_dup else "")
            + (f", {skipped_self} file trùng file chuẩn" if skipped_self else "")
            + (")" if (skipped_dup or skipped_self) else "")
            + "."
        )

        if mismatched:
            preview = "\n".join(f"• {m}" for m in mismatched[:10])
            more = f"\n... và {len(mismatched) - 10} file khác." if len(mismatched) > 10 else ""
            messagebox.showwarning(
                "Sai định dạng file",
                f"Đã từ chối {len(mismatched)} file vì KHÔNG cùng định dạng '{expected_ext}' với file chuẩn:\n\n"
                f"{preview}{more}",
            )
            self._log(f"Từ chối {len(mismatched)} file sai định dạng (yêu cầu {expected_ext}).")

    def _remove_selected_targets(self) -> None:
        selected = self._tree.selection()
        if not selected or self._is_running:
            return
        selected_set = set(selected)
        paths_to_remove: list[Path] = []
        for item_id in selected_set:
            vals = self._tree.item(item_id, "values")
            if vals and len(vals) >= 6:
                paths_to_remove.append(Path(vals[5]))
        self._remove_paths(paths_to_remove)

    def _remove_paths(self, paths: list[Path]) -> None:
        remove_norms = {str(p.resolve()).lower() for p in paths}
        self._target_paths = [p for p in self._target_paths if str(p).lower() not in remove_norms]
        self._target_set -= remove_norms
        self._rebuild_tree()

    def _clear_all_targets(self) -> None:
        if self._is_running:
            return
        self._target_paths.clear()
        self._target_set.clear()
        self._item_id_by_path.clear()
        for item in self._tree.get_children():
            self._tree.delete(item)
        self._refresh_counter()

    def _rebuild_tree(self) -> None:
        for item in self._tree.get_children():
            self._tree.delete(item)
        self._item_id_by_path.clear()
        for idx, resolved in enumerate(self._target_paths, start=1):
            norm = str(resolved).lower()
            try:
                size_str = _format_size(resolved.stat().st_size)
            except OSError:
                size_str = "-"
            item_id = self._tree.insert(
                "",
                "end",
                values=(idx, resolved.name, resolved.suffix.lower(), size_str, "Chờ xử lý", str(resolved)),
            )
            self._item_id_by_path[norm] = item_id
        self._refresh_counter()

    # ------------------------------------------------------------------
    # Output Directory & ZIP Operations
    # ------------------------------------------------------------------
    def _choose_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục xuất file sau đồng bộ")
        if folder:
            self._var_output_dir.set(folder)

    def _open_output_dir(self) -> None:
        out_str = self._var_output_dir.get().strip()
        if not out_str:
            messagebox.showinfo("Thông báo", "Chưa chọn thư mục xuất.")
            return
        out_path = Path(out_str)
        if not out_path.exists():
            messagebox.showinfo("Thông báo", f"Thư mục chưa tồn tại:\n{out_path}")
            return
        os.startfile(str(out_path))  # Windows Explorer

    def _zip_output_folder(self) -> None:
        out_str = self._var_output_dir.get().strip()
        if not out_str:
            messagebox.showwarning("Thiếu thư mục", "Vui lòng chọn thư mục xuất kết quả trước.")
            return
        out_dir = Path(out_str)
        if not out_dir.exists() or not any(out_dir.rglob("*")):
            messagebox.showwarning(
                "Thư mục trống",
                f"Thư mục '{out_dir}' chưa tồn tại hoặc không có file nào để nén.",
            )
            return
        self._prompt_and_zip_folder(out_dir)

    def _zip_any_folder(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục muốn nén thành .zip")
        if not folder:
            return
        self._prompt_and_zip_folder(Path(folder))

    def _prompt_and_zip_folder(self, source_dir: Path) -> None:
        default_zip = source_dir.with_suffix(".zip")
        zip_dest = filedialog.asksaveasfilename(
            title="Lưu file nén .zip",
            initialdir=str(default_zip.parent),
            initialfile=default_zip.name,
            defaultextension=".zip",
            filetypes=[("ZIP Archive (*.zip)", "*.zip")],
        )
        if not zip_dest:
            return

        try:
            created = zip_folder(source_dir=source_dir, zip_path=zip_dest, include_root_dir=True)
            size_str = _format_size(created.stat().st_size)
            self._log(f"Đã nén thư mục '{source_dir.name}' → {created} ({size_str})")
            messagebox.showinfo("Nén ZIP thành công", f"Đã tạo file nén:\n{created}\nDung lượng: {size_str}")
        except Exception as exc:
            self._log(f"Lỗi nén ZIP: {exc}")
            messagebox.showerror("Lỗi nén ZIP", str(exc))

    # ------------------------------------------------------------------
    # Batch Execution & Threading
    # ------------------------------------------------------------------
    def _set_running_state(self, running: bool) -> None:
        self._is_running = running
        state_normal = "disabled" if running else "normal"
        self._btn_start.configure(state=state_normal)
        self._btn_pick_template.configure(state=state_normal)
        self._btn_add_files.configure(state=state_normal)
        self._btn_add_folder.configure(state=state_normal)
        self._btn_remove_selected.configure(state=state_normal)
        self._btn_clear_targets.configure(state=state_normal)
        self._btn_zip_output.configure(state=state_normal)
        self._btn_zip_any.configure(state=state_normal)
        self._btn_pick_sheet_file.configure(state=state_normal)
        self._btn_start_sheets.configure(state=state_normal)
        self._btn_sheet_zip.configure(state=state_normal)
        self._btn_pick_conv_file.configure(state=state_normal)
        self._btn_start_conv.configure(state=state_normal)
        self._btn_conv_zip.configure(state=state_normal)
        self._btn_cancel.configure(state="normal" if running else "disabled")

    def _start_batch(self) -> None:
        if self._is_running:
            return
        if not self._require_template():
            return
        if not self._target_paths:
            messagebox.showwarning("Danh sách trống", "Vui lòng thêm ít nhất 1 file cần đồng bộ format.")
            return

        out_str = self._var_output_dir.get().strip()
        if not out_str:
            assert self._template_path is not None
            out_dir = self._template_path.parent / "output_synced"
            self._var_output_dir.set(str(out_dir))
        else:
            out_dir = Path(out_str)

        assert self._template_path is not None
        try:
            validate_same_format(self._template_path, self._target_paths)
        except (FormatMismatchError, UnsupportedFormatError, FileNotFoundError) as exc:
            messagebox.showerror("Không hợp lệ", str(exc))
            return

        # Reset statuses in Treeview
        for item_id in self._tree.get_children():
            vals = list(self._tree.item(item_id, "values"))
            vals[4] = "Đang chờ..."
            self._tree.item(item_id, values=vals)

        self._progress.set(0)
        self._cancel_event.clear()
        self._set_running_state(True)

        options = self._build_options()
        targets_snapshot = list(self._target_paths)
        tpl_snapshot = self._template_path

        self._var_status.set(f"Đang đồng bộ 0 / {len(targets_snapshot)} file...")
        self._log(
            f"Bắt đầu đồng bộ {len(targets_snapshot)} file theo mẫu '{tpl_snapshot.name}' → {out_dir}"
        )

        self._worker_thread = threading.Thread(
            target=self._worker_run,
            args=(tpl_snapshot, targets_snapshot, out_dir, options),
            daemon=True,
        )
        self._worker_thread.start()

    def _worker_run(
        self,
        tpl_path: Path,
        targets: list[Path],
        out_dir: Path,
        options: SyncOptions,
    ) -> None:
        def on_progress(idx: int, total: int, current_file: Path, result: FileTaskResult) -> None:
            self._ui_queue.put(("progress", idx, total, current_file, result))

        try:
            summary = run_batch_sync(
                template_path=tpl_path,
                target_paths=targets,
                output_dir=out_dir,
                options=options,
                progress_callback=on_progress,
                cancel_event=self._cancel_event,
            )
            self._ui_queue.put(("done", summary))
        except Exception as exc:
            self._ui_queue.put(("fatal", str(exc)))

    def _cancel_batch(self) -> None:
        if self._is_running:
            self._cancel_event.set()
            self._var_status.set("Đang dừng sau file hiện tại...")
            self._log("Người dùng đã yêu cầu dừng tiến trình.")

    def _poll_queue(self) -> None:
        try:
            while True:
                event = self._ui_queue.get_nowait()
                kind = event[0]
                if kind == "progress":
                    _, idx, total, current_file, result = event
                    self._handle_progress(idx, total, current_file, result)
                elif kind == "done":
                    _, summary = event
                    self._handle_done(summary)
                elif kind == "fatal":
                    _, err_msg = event
                    self._handle_fatal(err_msg)
                elif kind == "sheet_progress":
                    _, idx, total, sheet_name = event
                    self._handle_sheet_progress(idx, total, sheet_name)
                elif kind == "sheet_done":
                    _, out_file, synced_names, zip_path = event
                    self._handle_sheet_done(out_file, synced_names, zip_path)
                elif kind == "sheet_fatal":
                    _, err_msg = event
                    self._handle_sheet_fatal(err_msg)
                elif kind == "conv_progress":
                    _, idx, total, item_name = event
                    self._handle_conv_progress(idx, total, item_name)
                elif kind == "conv_done":
                    _, summary = event
                    self._handle_conv_done(summary)
                elif kind == "conv_fatal":
                    _, err_msg = event
                    self._handle_conv_fatal(err_msg)
        except queue.Empty:
            pass
        finally:
            self.after(80, self._poll_queue)

    def _handle_progress(
        self,
        idx: int,
        total: int,
        current_file: Path,
        result: FileTaskResult,
    ) -> None:
        self._progress.set(idx / max(total, 1))
        self._var_status.set(f"Đang xử lý {idx} / {total}: {current_file.name}")

        norm = str(result.source_path.resolve()).lower()
        item_id = self._item_id_by_path.get(norm)
        if item_id:
            vals = list(self._tree.item(item_id, "values"))
            vals[4] = "✓ Hoàn thành" if result.status == "success" else f"✗ {result.message}"
            self._tree.item(item_id, values=vals)
            self._tree.see(item_id)

        if result.status == "success":
            self._log(f"[{idx}/{total}] ✓ {current_file.name} → {result.output_path.name if result.output_path else ''}")
        else:
            self._log(f"[{idx}/{total}] ✗ {current_file.name}: {result.message}")

    def _handle_done(self, summary: BatchSummary) -> None:
        self._set_running_state(False)
        if summary.cancelled:
            status_text = (
                f"Đã dừng: {summary.succeeded}/{summary.total} thành công, {summary.failed} lỗi."
            )
        else:
            status_text = (
                f"Hoàn tất: {summary.succeeded}/{summary.total} thành công, {summary.failed} lỗi."
            )
            if summary.zip_path:
                status_text += f" Đã nén: {summary.zip_path.name}"

        self._var_status.set(status_text)
        self._log(status_text)
        if summary.zip_path:
            self._log(f"File ZIP kết quả: {summary.zip_path}")

        msg = (
            f"Tổng số file: {summary.total}\n"
            f"Thành công: {summary.succeeded}\n"
            f"Lỗi: {summary.failed}\n"
            f"Thư mục xuất: {summary.output_dir}"
        )
        if summary.zip_path:
            msg += f"\nFile ZIP: {summary.zip_path}"
        messagebox.showinfo("Kết quả đồng bộ" if not summary.cancelled else "Đã dừng đồng bộ", msg)

    def _handle_fatal(self, err_msg: str) -> None:
        self._set_running_state(False)
        self._var_status.set(f"Lỗi nghiêm trọng: {err_msg}")
        self._log(f"LỖI: {err_msg}")
        messagebox.showerror("Lỗi đồng bộ", err_msg)

    # ------------------------------------------------------------------
    # Tab 2: Intra-Workbook Excel Sheet Synchronization
    # ------------------------------------------------------------------
    def _sheet_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self._sheet_log_box.configure(state="normal")
        self._sheet_log_box.insert("end", f"[{ts}] {msg}\n")
        self._sheet_log_box.see("end")
        self._sheet_log_box.configure(state="disabled")

    def _choose_sheet_excel_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Chọn file Excel (.xlsx) có nhiều sheet",
            filetypes=[("Excel Workbook (*.xlsx)", "*.xlsx")],
        )
        if file_path:
            self._load_sheet_excel_file(Path(file_path))

    def _on_drop_sheet_file(self, files: list) -> None:
        if not files or self._is_running:
            return
        first = _decode_drop_path(files[0])
        self.after(10, lambda p=first: self._handle_dropped_sheet_file(p))

    def _handle_dropped_sheet_file(self, path: Path) -> None:
        if not path.is_file():
            messagebox.showwarning("Không hợp lệ", "Vui lòng kéo thả 1 file Excel (.xlsx).")
            return
        self._load_sheet_excel_file(path)

    def _load_sheet_excel_file(self, path: Path) -> None:
        try:
            sheet_infos = list_excel_sheets(path)
        except UnsupportedFormatError as exc:
            messagebox.showerror("Sai định dạng", str(exc))
            self._sheet_log(f"Từ chối file '{path.name}': {exc}")
            return
        except Exception as exc:
            messagebox.showerror("Lỗi đọc file Excel", str(exc))
            self._sheet_log(f"Lỗi đọc '{path.name}': {exc}")
            return

        if len(sheet_infos) < 2:
            messagebox.showwarning(
                "Không đủ Sheet",
                f"File '{path.name}' chỉ có {len(sheet_infos)} sheet.\n"
                "Cần ít nhất 2 sheet để chọn 1 sheet làm chuẩn và đồng bộ các sheet còn lại.",
            )
            self._sheet_log(f"File '{path.name}' chỉ có {len(sheet_infos)} sheet.")
            return

        self._sheet_xlsx_path = path.resolve()
        self._sheet_infos = sheet_infos
        self._var_sheet_file.set(str(self._sheet_xlsx_path))

        sheet_names = [name for name, _, _ in sheet_infos]
        self._opt_sheet_template.configure(values=sheet_names, state="normal")
        self._var_sheet_template.set(sheet_names[0])
        self._lbl_sheet_summary.configure(
            text=f"✓ Tìm thấy {len(sheet_names)} sheet",
            text_color=("#1B7A3E", "#4ADE80"),
        )

        if not self._var_sheet_output_dir.get().strip():
            self._var_sheet_output_dir.set(str(self._sheet_xlsx_path.parent / "output_synced"))

        self._render_target_sheet_checklist()
        self._var_sheet_status.set(
            f"Đã tải '{self._sheet_xlsx_path.name}' ({len(sheet_names)} sheet). Chọn Sheet chuẩn và nhấn Đồng bộ."
        )
        self._sheet_log(f"Đã tải file Excel: {self._sheet_xlsx_path} ({len(sheet_names)} sheet)")

    def _on_template_sheet_changed(self, _selected: str) -> None:
        self._render_target_sheet_checklist()

    def _render_target_sheet_checklist(self) -> None:
        for child in self._sheet_list_frame.winfo_children():
            child.destroy()
        self._sheet_target_vars.clear()

        tpl_name = self._var_sheet_template.get()
        row_idx = 0
        for name, max_r, max_c in self._sheet_infos:
            if name == tpl_name:
                continue
            var = tk.BooleanVar(value=True)
            self._sheet_target_vars[name] = var

            row_frame = ctk.CTkFrame(self._sheet_list_frame, fg_color="transparent")
            row_frame.grid(row=row_idx, column=0, sticky="ew", padx=4, pady=2)
            row_frame.grid_columnconfigure(1, weight=1)

            cb = ctk.CTkCheckBox(
                row_frame,
                text=name,
                variable=var,
                command=self._update_sheet_count,
                font=ctk.CTkFont(size=13, weight="bold"),
            )
            cb.grid(row=0, column=0, sticky="w", padx=(4, 12))

            dim_lbl = ctk.CTkLabel(
                row_frame,
                text=f"({max_r} dòng × {max_c} cột)",
                font=ctk.CTkFont(size=12),
                text_color=("gray45", "gray70"),
            )
            dim_lbl.grid(row=0, column=1, sticky="w")
            row_idx += 1

        self._update_sheet_count()

    def _toggle_all_target_sheets(self, checked: bool) -> None:
        for var in self._sheet_target_vars.values():
            var.set(checked)
        self._update_sheet_count()

    def _update_sheet_count(self) -> None:
        total = len(self._sheet_target_vars)
        selected = sum(1 for v in self._sheet_target_vars.values() if v.get())
        self._lbl_sheet_count.configure(text=f"Đã chọn: {selected} / {total} sheet")

    def _choose_sheet_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục lưu file Excel sau đồng bộ")
        if folder:
            self._var_sheet_output_dir.set(folder)

    def _open_sheet_output_dir(self) -> None:
        out_str = self._var_sheet_output_dir.get().strip()
        if not out_str:
            messagebox.showinfo("Thông báo", "Chưa chọn thư mục xuất.")
            return
        out_path = Path(out_str)
        if not out_path.exists():
            messagebox.showinfo("Thông báo", f"Thư mục chưa tồn tại:\n{out_path}")
            return
        os.startfile(str(out_path))

    def _zip_sheet_output_folder(self) -> None:
        out_str = self._var_sheet_output_dir.get().strip()
        if not out_str:
            messagebox.showwarning("Thiếu thư mục", "Vui lòng chọn thư mục xuất kết quả trước.")
            return
        out_dir = Path(out_str)
        if not out_dir.exists() or not any(out_dir.rglob("*")):
            messagebox.showwarning(
                "Thư mục trống",
                f"Thư mục '{out_dir}' chưa tồn tại hoặc không có file nào để nén.",
            )
            return
        self._prompt_and_zip_folder(out_dir)

    def _start_sheet_sync(self) -> None:
        if self._is_running:
            return
        if self._sheet_xlsx_path is None:
            messagebox.showwarning("Chưa chọn file", "Vui lòng chọn 1 file Excel (.xlsx) có nhiều sheet trước.")
            return

        tpl_sheet = self._var_sheet_template.get().strip()
        if not tpl_sheet:
            messagebox.showwarning("Chưa chọn Sheet chuẩn", "Vui lòng chọn 1 Sheet làm Sheet format chuẩn.")
            return

        target_sheets = [name for name, var in self._sheet_target_vars.items() if var.get()]
        if not target_sheets:
            messagebox.showwarning("Chưa chọn Sheet đích", "Vui lòng chọn ít nhất 1 sheet cần đồng bộ format.")
            return

        out_str = self._var_sheet_output_dir.get().strip()
        if not out_str:
            out_dir = self._sheet_xlsx_path.parent / "output_synced"
            self._var_sheet_output_dir.set(str(out_dir))
        else:
            out_dir = Path(out_str)

        out_file = out_dir / f"{self._sheet_xlsx_path.stem}_synced.xlsx"
        opts = SyncOptions(
            xlsx=XlsxSyncOptions(
                sync_cell_styles=self._var_xlsx_styles.get(),
                extend_data_row_style=self._var_xlsx_extend_rows.get(),
                sync_column_widths=self._var_xlsx_col_width.get(),
                sync_row_heights=self._var_xlsx_row_height.get(),
                sync_page_setup=self._var_xlsx_page.get(),
                sync_headers_footers=self._var_xlsx_page.get(),
                sync_freeze_panes_and_view=self._var_xlsx_page.get(),
                sync_merged_cells=self._var_xlsx_merged.get(),
                sync_images=self._var_xlsx_images.get(),
            ),
            auto_zip=self._var_sheet_auto_zip.get(),
        )

        self._sheet_progress.set(0)
        self._set_running_state(True)
        self._var_sheet_status.set(f"Đang đồng bộ {len(target_sheets)} sheet theo '{tpl_sheet}'...")
        self._sheet_log(
            f"Bắt đầu đồng bộ {len(target_sheets)} sheet theo sheet chuẩn '{tpl_sheet}' → {out_file}"
        )

        self._worker_thread = threading.Thread(
            target=self._worker_run_sheets,
            args=(self._sheet_xlsx_path, tpl_sheet, target_sheets, out_file, opts),
            daemon=True,
        )
        self._worker_thread.start()

    def _worker_run_sheets(
        self,
        src_path: Path,
        tpl_sheet: str,
        target_sheets: list[str],
        out_file: Path,
        opts: SyncOptions,
    ) -> None:
        def on_progress(idx: int, total: int, sheet_name: str) -> None:
            self._ui_queue.put(("sheet_progress", idx, total, sheet_name))

        try:
            saved_file, synced_names, zip_path = sync_excel_sheets(
                source_path=src_path,
                template_sheet_name=tpl_sheet,
                target_sheet_names=target_sheets,
                output_path=out_file,
                options=opts,
                progress_callback=on_progress,
            )
            self._ui_queue.put(("sheet_done", saved_file, synced_names, zip_path))
        except Exception as exc:
            self._ui_queue.put(("sheet_fatal", str(exc)))

    def _handle_sheet_progress(self, idx: int, total: int, sheet_name: str) -> None:
        self._sheet_progress.set(idx / max(total, 1))
        self._var_sheet_status.set(f"Đang đồng bộ sheet {idx} / {total}: {sheet_name}")
        self._sheet_log(f"[{idx}/{total}] ✓ Đã đồng bộ sheet '{sheet_name}'")

    def _handle_sheet_done(
        self,
        out_file: Path,
        synced_names: list[str],
        zip_path: Optional[Path],
    ) -> None:
        self._set_running_state(False)
        status_text = f"Hoàn tất: Đã đồng bộ {len(synced_names)} sheet → {out_file.name}"
        if zip_path:
            status_text += f" | Đã nén: {zip_path.name}"
        self._var_sheet_status.set(status_text)
        self._sheet_log(status_text)
        if zip_path:
            self._sheet_log(f"File ZIP kết quả: {zip_path}")

        msg = (
            f"Đã đồng bộ thành công {len(synced_names)} sheet theo sheet chuẩn '{self._var_sheet_template.get()}'.\n"
            f"File kết quả: {out_file}"
        )
        if zip_path:
            msg += f"\nFile ZIP: {zip_path}"
        messagebox.showinfo("Hoàn tất đồng bộ Sheet", msg)

    def _handle_sheet_fatal(self, err_msg: str) -> None:
        self._set_running_state(False)
        self._var_sheet_status.set(f"Lỗi: {err_msg}")
        self._sheet_log(f"LỖI: {err_msg}")
        messagebox.showerror("Lỗi đồng bộ Sheet", err_msg)

    # ------------------------------------------------------------------
    # Tab 3: Word <-> Excel Bidirectional Converter
    # ------------------------------------------------------------------
    def _conv_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self._conv_log_box.configure(state="normal")
        self._conv_log_box.insert("end", f"[{ts}] {msg}\n")
        self._conv_log_box.see("end")
        self._conv_log_box.configure(state="disabled")

    def _on_conv_direction_change(self, _value: str) -> None:
        is_e2w = self._var_conv_direction.get().startswith("Excel")
        self._render_converter_options()
        self._conv_source_path = None
        self._conv_sheet_infos.clear()
        self._var_conv_source.set("")
        self._render_conv_sheet_checklist()

        if is_e2w:
            self._lbl_conv_list_title.configure(text="3. Danh sách Sheet cần chuyển sang Word:")
            self._btn_conv_sel_all.configure(state="normal")
            self._btn_conv_desel_all.configure(state="normal")
            self._var_conv_status.set("Sẵn sàng. Hãy chọn file Excel (.xlsx) cần chuyển sang Word.")
        else:
            self._lbl_conv_list_title.configure(text="3. Thông tin file Word (.docx):")
            self._btn_conv_sel_all.configure(state="disabled")
            self._btn_conv_desel_all.configure(state="disabled")
            self._lbl_conv_sheet_count.configure(text="Chế độ Word → Excel")
            self._var_conv_status.set("Sẵn sàng. Hãy chọn file Word (.docx) cần chuyển sang Excel.")

    def _choose_conv_source_file(self) -> None:
        is_e2w = self._var_conv_direction.get().startswith("Excel")
        if is_e2w:
            file_path = filedialog.askopenfilename(
                title="Chọn file Excel (.xlsx) cần chuyển sang Word",
                filetypes=[("Excel Workbook (*.xlsx)", "*.xlsx")],
            )
        else:
            file_path = filedialog.askopenfilename(
                title="Chọn file Word (.docx) cần chuyển sang Excel",
                filetypes=[("Word Document (*.docx)", "*.docx")],
            )
        if file_path:
            self._load_conv_source_file(Path(file_path))

    def _on_drop_conv_file(self, files: list) -> None:
        if not files or self._is_running:
            return
        first = _decode_drop_path(files[0])
        self.after(10, lambda p=first: self._handle_dropped_conv_file(p))

    def _handle_dropped_conv_file(self, path: Path) -> None:
        if not path.is_file():
            messagebox.showwarning("Không hợp lệ", "Vui lòng kéo thả 1 file (.xlsx hoặc .docx).")
            return
        self._load_conv_source_file(path)

    def _load_conv_source_file(self, path: Path) -> None:
        ext = path.suffix.lower()
        if ext not in (".xlsx", ".docx"):
            messagebox.showerror("Định dạng chưa hỗ trợ", f"Chỉ hỗ trợ .xlsx hoặc .docx (nhận được '{ext}').")
            return

        # Automatically switch direction to match dropped/selected file
        if ext == ".xlsx" and not self._var_conv_direction.get().startswith("Excel"):
            self._var_conv_direction.set("Excel (.xlsx) → Word (.docx)")
            self._on_conv_direction_change(self._var_conv_direction.get())
        elif ext == ".docx" and not self._var_conv_direction.get().startswith("Word"):
            self._var_conv_direction.set("Word (.docx) → Excel (.xlsx)")
            self._on_conv_direction_change(self._var_conv_direction.get())

        self._conv_source_path = path.resolve()
        self._var_conv_source.set(str(self._conv_source_path))
        if not self._var_conv_output_dir.get().strip():
            self._var_conv_output_dir.set(str(self._conv_source_path.parent / "output_converted"))

        if ext == ".xlsx":
            try:
                self._conv_sheet_infos = list_excel_sheets(self._conv_source_path)
            except Exception as exc:
                messagebox.showerror("Lỗi đọc file Excel", str(exc))
                return
            self._render_conv_sheet_checklist()
            self._var_conv_status.set(
                f"Đã tải '{self._conv_source_path.name}' ({len(self._conv_sheet_infos)} sheet)."
            )
            self._conv_log(
                f"Đã tải Excel '{self._conv_source_path.name}' ({len(self._conv_sheet_infos)} sheet)."
            )
        else:
            for child in self._conv_sheet_list_frame.winfo_children():
                child.destroy()
            self._conv_sheet_vars.clear()
            info_lbl = ctk.CTkLabel(
                self._conv_sheet_list_frame,
                text=(
                    f"File Word: {self._conv_source_path.name}\n"
                    f"Kích thước: {_format_size(self._conv_source_path.stat().st_size)}\n"
                    "Công cụ sẽ chuyển toàn bộ đoạn văn, bảng biểu (kể cả ô gộp) và hình ảnh sang Excel (.xlsx)."
                ),
                justify="left",
                font=ctk.CTkFont(size=12),
            )
            info_lbl.grid(row=0, column=0, padx=10, pady=10, sticky="w")
            self._var_conv_status.set(f"Đã tải '{self._conv_source_path.name}'. Nhấn 'Bắt đầu chuyển đổi'.")
            self._conv_log(f"Đã tải Word '{self._conv_source_path.name}'.")

    def _render_conv_sheet_checklist(self) -> None:
        for child in self._conv_sheet_list_frame.winfo_children():
            child.destroy()
        self._conv_sheet_vars.clear()

        for row_idx, (name, max_r, max_c) in enumerate(self._conv_sheet_infos):
            var = tk.BooleanVar(value=True)
            self._conv_sheet_vars[name] = var

            row_frame = ctk.CTkFrame(self._conv_sheet_list_frame, fg_color="transparent")
            row_frame.grid(row=row_idx, column=0, sticky="ew", padx=4, pady=2)
            row_frame.grid_columnconfigure(1, weight=1)

            ctk.CTkCheckBox(
                row_frame,
                text=name,
                variable=var,
                command=self._update_conv_sheet_count,
                font=ctk.CTkFont(size=13, weight="bold"),
            ).grid(row=0, column=0, sticky="w", padx=(4, 12))

            ctk.CTkLabel(
                row_frame,
                text=f"({max_r} dòng × {max_c} cột)",
                font=ctk.CTkFont(size=12),
                text_color=("gray45", "gray70"),
            ).grid(row=0, column=1, sticky="w")

        self._update_conv_sheet_count()

    def _toggle_all_conv_sheets(self, checked: bool) -> None:
        for var in self._conv_sheet_vars.values():
            var.set(checked)
        self._update_conv_sheet_count()

    def _update_conv_sheet_count(self) -> None:
        total = len(self._conv_sheet_vars)
        selected = sum(1 for v in self._conv_sheet_vars.values() if v.get())
        self._lbl_conv_sheet_count.configure(text=f"Đã chọn: {selected} / {total} sheet")

    def _choose_conv_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục xuất file chuyển đổi")
        if folder:
            self._var_conv_output_dir.set(folder)

    def _open_conv_output_dir(self) -> None:
        out_str = self._var_conv_output_dir.get().strip()
        if not out_str:
            messagebox.showinfo("Thông báo", "Chưa chọn thư mục xuất.")
            return
        out_path = Path(out_str)
        if not out_path.exists():
            messagebox.showinfo("Thông báo", f"Thư mục chưa tồn tại:\n{out_path}")
            return
        os.startfile(str(out_path))

    def _zip_conv_output_folder(self) -> None:
        out_str = self._var_conv_output_dir.get().strip()
        if not out_str:
            messagebox.showwarning("Thiếu thư mục", "Vui lòng chọn thư mục xuất kết quả trước.")
            return
        out_dir = Path(out_str)
        if not out_dir.exists() or not any(out_dir.rglob("*")):
            messagebox.showwarning(
                "Thư mục trống",
                f"Thư mục '{out_dir}' chưa tồn tại hoặc không có file nào để nén.",
            )
            return
        self._prompt_and_zip_folder(out_dir)

    def _start_conversion(self) -> None:
        if self._is_running:
            return
        if self._conv_source_path is None:
            messagebox.showwarning("Chưa chọn file", "Vui lòng chọn file Excel (.xlsx) hoặc Word (.docx).")
            return

        is_e2w = self._var_conv_direction.get().startswith("Excel")
        out_str = self._var_conv_output_dir.get().strip()
        if not out_str:
            out_dir = self._conv_source_path.parent / "output_converted"
            self._var_conv_output_dir.set(str(out_dir))
        else:
            out_dir = Path(out_str)

        if is_e2w:
            selected_sheets = [name for name, var in self._conv_sheet_vars.items() if var.get()]
            if not selected_sheets:
                messagebox.showwarning("Chưa chọn Sheet", "Vui lòng chọn ít nhất 1 sheet để chuyển sang Word.")
                return
            opts = ExcelToWordOptions(
                split_mode=self._var_conv_split_mode.get(),  # type: ignore[arg-type]
                render_mode=self._var_conv_render_mode.get(),  # type: ignore[arg-type]
                fit_one_page_per_sheet=self._var_conv_fit_page.get(),
                include_images=self._var_conv_include_images.get(),
                beautify_format=self._var_conv_beautify.get(),
                auto_zip=self._var_conv_auto_zip.get(),
            )
            self._conv_progress.set(0)
            self._set_running_state(True)
            self._var_conv_status.set(f"Đang chuyển {len(selected_sheets)} sheet sang Word...")
            self._conv_log(f"Bắt đầu chuyển {len(selected_sheets)} sheet từ '{self._conv_source_path.name}' → Word")
            self._worker_thread = threading.Thread(
                target=self._worker_run_conv_e2w,
                args=(self._conv_source_path, selected_sheets, out_dir, opts),
                daemon=True,
            )
            self._worker_thread.start()
        else:
            opts_w2e = WordToExcelOptions(
                sheet_mode=self._var_conv_w2e_mode.get(),  # type: ignore[arg-type]
                include_images=self._var_conv_include_images.get(),
                beautify_format=self._var_conv_beautify.get(),
                auto_zip=self._var_conv_auto_zip.get(),
            )
            self._conv_progress.set(0)
            self._set_running_state(True)
            self._var_conv_status.set(f"Đang chuyển '{self._conv_source_path.name}' sang Excel...")
            self._conv_log(f"Bắt đầu chuyển Word '{self._conv_source_path.name}' → Excel")
            self._worker_thread = threading.Thread(
                target=self._worker_run_conv_w2e,
                args=(self._conv_source_path, out_dir, opts_w2e),
                daemon=True,
            )
            self._worker_thread.start()

    def _worker_run_conv_e2w(
        self,
        src_path: Path,
        selected_sheets: list[str],
        out_dir: Path,
        opts: ExcelToWordOptions,
    ) -> None:
        def on_progress(idx: int, total: int, sheet_name: str) -> None:
            self._ui_queue.put(("conv_progress", idx, total, sheet_name))

        try:
            summary = convert_excel_to_word(
                source_path=src_path,
                sheet_names=selected_sheets,
                output_dir=out_dir,
                options=opts,
                progress_callback=on_progress,
            )
            self._ui_queue.put(("conv_done", summary))
        except Exception as exc:
            self._ui_queue.put(("conv_fatal", str(exc)))

    def _worker_run_conv_w2e(
        self,
        src_path: Path,
        out_dir: Path,
        opts: WordToExcelOptions,
    ) -> None:
        def on_progress(idx: int, total: int, sheet_name: str) -> None:
            self._ui_queue.put(("conv_progress", idx, total, sheet_name))

        try:
            summary = convert_word_to_excel(
                source_path=src_path,
                output_dir=out_dir,
                options=opts,
                progress_callback=on_progress,
            )
            self._ui_queue.put(("conv_done", summary))
        except Exception as exc:
            self._ui_queue.put(("conv_fatal", str(exc)))

    def _handle_conv_progress(self, idx: int, total: int, item_name: str) -> None:
        self._conv_progress.set(idx / max(total, 1))
        self._var_conv_status.set(f"Đang chuyển đổi ({idx}/{total}): {item_name}")
        self._conv_log(f"[{idx}/{total}] ✓ Đã xử lý '{item_name}'")

    def _handle_conv_done(self, summary: ConversionSummary) -> None:
        self._set_running_state(False)
        status_text = (
            f"Hoàn tất: Đã tạo {len(summary.output_files)} file ({summary.item_count} trang/sheet)."
        )
        if summary.zip_path:
            status_text += f" | Đã nén: {summary.zip_path.name}"
        self._var_conv_status.set(status_text)
        self._conv_log(status_text)
        for fp in summary.output_files[:10]:
            self._conv_log(f"  → {fp.name}")
        if len(summary.output_files) > 10:
            self._conv_log(f"  ... và {len(summary.output_files) - 10} file khác.")
        if summary.zip_path:
            self._conv_log(f"File ZIP kết quả: {summary.zip_path}")

        msg = (
            f"Đã tạo {len(summary.output_files)} file tại:\n{summary.output_dir}"
            f"\nSố trang/sheet đã chuyển: {summary.item_count}"
        )
        if summary.zip_path:
            msg += f"\nFile ZIP: {summary.zip_path}"
        messagebox.showinfo("Chuyển đổi thành công", msg)

    def _handle_conv_fatal(self, err_msg: str) -> None:
        self._set_running_state(False)
        self._var_conv_status.set(f"Lỗi: {err_msg}")
        self._conv_log(f"LỖI: {err_msg}")
        messagebox.showerror("Lỗi chuyển đổi", err_msg)


def launch_gui() -> None:
    """Start the CustomTkinter GUI event loop."""
    app = FormatSyncApp()
    app.mainloop()
