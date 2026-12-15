"""Batch synchronization engine and format registry."""

from pathlib import Path
from threading import Event
from typing import Callable, Optional

from openpyxl import load_workbook

from core.exceptions import FormatMismatchError, UnsupportedFormatError
from core.formatters import BaseFormatter, DocxFormatter, XlsxFormatter
from core.formatters.xlsx_formatter import SheetProgressCallback
from core.models import BatchSummary, FileTaskResult, SyncOptions
from core.zipper import zip_folder


BatchProgressCallback = Callable[[int, int, Path, FileTaskResult], None]


class FormatRegistry:
    """Registry mapping file extensions to formatter instances."""

    def __init__(self) -> None:
        self._formatters: list[BaseFormatter] = [
            DocxFormatter(),
            XlsxFormatter(),
        ]

    def register(self, formatter: BaseFormatter) -> None:
        """Register an additional formatter plugin."""
        self._formatters.append(formatter)

    def get_supported_extensions(self) -> tuple[str, ...]:
        """Return all supported lowercase file extensions."""
        exts: list[str] = []
        for fmt in self._formatters:
            exts.extend(fmt.extensions)
        return tuple(exts)

    def get_formatter(self, file_path: str | Path) -> BaseFormatter:
        """Return the formatter supporting ``file_path``, or raise ``UnsupportedFormatError``."""
        path = Path(file_path)
        ext = path.suffix.lower()
        for fmt in self._formatters:
            if fmt.supports_extension(ext):
                return fmt

        supported = ", ".join(self.get_supported_extensions())
        raise UnsupportedFormatError(
            f"Định dạng '{ext or '(không có đuôi file)'}' chưa được hỗ trợ. "
            f"Các định dạng đang hỗ trợ: {supported}"
        )


DEFAULT_REGISTRY = FormatRegistry()


def validate_same_format(
    template_path: str | Path,
    target_paths: list[str | Path],
    registry: FormatRegistry = DEFAULT_REGISTRY,
) -> tuple[BaseFormatter, str]:
    """Ensure template is supported and every target shares the exact same file extension.

    Returns:
        ``(formatter, template_ext)``
    """
    tpl = Path(template_path)
    if not tpl.exists() or not tpl.is_file():
        raise FileNotFoundError(f"Không tìm thấy file format chuẩn: {tpl}")

    formatter = registry.get_formatter(tpl)
    expected_ext = tpl.suffix.lower()

    mismatched: list[str] = []
    for raw_target in target_paths:
        target = Path(raw_target)
        if target.suffix.lower() != expected_ext:
            mismatched.append(f"{target.name} ({target.suffix.lower() or 'không có đuôi'})")

    if mismatched:
        raise FormatMismatchError(expected_ext=expected_ext, mismatched_files=mismatched)

    return formatter, expected_ext


def resolve_unique_output_path(output_dir: Path, source_path: Path, used_names: set[str]) -> Path:
    """Compute a collision-free output path inside ``output_dir`` preserving original name when possible."""
    stem = source_path.stem
    suffix = source_path.suffix
    candidate_name = f"{stem}{suffix}"
    counter = 1
    while candidate_name.lower() in used_names:
        candidate_name = f"{stem} ({counter}){suffix}"
        counter += 1
    used_names.add(candidate_name.lower())
    return output_dir / candidate_name


def run_batch_sync(
    template_path: str | Path,
    target_paths: list[str | Path],
    output_dir: str | Path,
    options: Optional[SyncOptions] = None,
    progress_callback: Optional[BatchProgressCallback] = None,
    cancel_event: Optional[Event] = None,
    registry: FormatRegistry = DEFAULT_REGISTRY,
) -> BatchSummary:
    """Validate and synchronize an unlimited number of target files against ``template_path``.

    Args:
        template_path: Reference file whose format is treated as the standard.
        target_paths: List of target files to synchronize (must match template format).
        output_dir: Directory where synchronized files are written.
        options: Format & zip options.
        progress_callback: Optional callback invoked after each file finishes.
        cancel_event: Optional threading.Event to stop cleanly between files.
        registry: Formatter registry.

    Returns:
        ``BatchSummary`` containing per-file results and optional zip archive path.
    """
    opts = options or SyncOptions()
    tpl = Path(template_path).resolve()
    out_dir = Path(output_dir).resolve()

    if not target_paths:
        raise ValueError("Danh sách file cần đồng bộ format đang trống.")

    targets = [Path(p).resolve() for p in target_paths]
    formatter, _ = validate_same_format(tpl, targets, registry=registry)

    out_dir.mkdir(parents=True, exist_ok=True)
    used_names: set[str] = set()

    results: list[FileTaskResult] = []
    succeeded = 0
    failed = 0
    skipped = 0
    cancelled = False

    total = len(targets)
    for idx, target in enumerate(targets, start=1):
        if cancel_event is not None and cancel_event.is_set():
            cancelled = True
            break

        if not target.exists() or not target.is_file():
            res = FileTaskResult(
                source_path=target,
                output_path=None,
                status="error",
                message="Không tìm thấy file nguồn",
            )
            failed += 1
            results.append(res)
            if progress_callback:
                progress_callback(idx, total, target, res)
            continue

        out_path = resolve_unique_output_path(out_dir, target, used_names)
        try:
            details = formatter.sync(
                template_path=tpl,
                target_path=target,
                output_path=out_path,
                options=opts,
            )
            res = FileTaskResult(
                source_path=target,
                output_path=out_path,
                status="success",
                message="Thành công",
                details=details,
            )
            succeeded += 1
        except Exception as exc:
            res = FileTaskResult(
                source_path=target,
                output_path=None,
                status="error",
                message=f"Lỗi: {exc}",
            )
            failed += 1

        results.append(res)
        if progress_callback:
            progress_callback(idx, total, target, res)

    zip_path: Optional[Path] = None
    if opts.auto_zip and succeeded > 0 and not cancelled:
        zip_path = zip_folder(
            source_dir=out_dir,
            zip_path=opts.zip_output_path,
            include_root_dir=True,
        )

    return BatchSummary(
        template_path=tpl,
        output_dir=out_dir,
        total=total,
        succeeded=succeeded,
        failed=failed,
        skipped=skipped,
        cancelled=cancelled,
        zip_path=zip_path,
        results=results,
    )


def list_excel_sheets(xlsx_path: str | Path) -> list[tuple[str, int, int]]:
    """Return ``(sheet_name, max_row, max_column)`` for every sheet in an ``.xlsx`` workbook."""
    path = Path(xlsx_path).resolve()
    if path.suffix.lower() != ".xlsx":
        raise UnsupportedFormatError(
            f"Chỉ hỗ trợ đọc danh sách sheet cho file .xlsx (nhận được '{path.suffix or 'không có đuôi'}')."
        )
    if not path.exists() or not path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file Excel: {path}")

    wb = load_workbook(str(path), read_only=True, data_only=True)
    try:
        info: list[tuple[str, int, int]] = []
        for ws in wb.worksheets:
            info.append((ws.title, ws.max_row or 0, ws.max_column or 0))
        return info
    finally:
        wb.close()


def sync_excel_sheets(
    source_path: str | Path,
    template_sheet_name: str,
    target_sheet_names: Optional[list[str]],
    output_path: str | Path,
    options: Optional[SyncOptions] = None,
    progress_callback: Optional[SheetProgressCallback] = None,
) -> tuple[Path, list[str], Optional[Path]]:
    """Synchronize format from ``template_sheet_name`` to selected sheets inside one ``.xlsx`` file.

    Returns:
        ``(saved_xlsx_path, synced_sheet_names, optional_zip_path)``
    """
    opts = options or SyncOptions()
    out_file = Path(output_path).resolve()
    formatter = XlsxFormatter()
    _, synced_names = formatter.sync_sheets_within_workbook(
        source_path=Path(source_path),
        template_sheet_name=template_sheet_name,
        target_sheet_names=target_sheet_names,
        output_path=out_file,
        options=opts,
        progress_callback=progress_callback,
    )

    zip_path: Optional[Path] = None
    if opts.auto_zip:
        zip_path = zip_folder(
            source_dir=out_file.parent,
            zip_path=opts.zip_output_path,
            include_root_dir=True,
        )

    return out_file, synced_names, zip_path
