"""Custom exceptions for Format Sync Tool."""


class SyncToolError(Exception):
    """Base exception for format synchronization errors."""


class UnsupportedFormatError(SyncToolError):
    """Raised when a file format is not supported by any registered formatter."""


class FormatMismatchError(SyncToolError):
    """Raised when one or more target files do not match the template file format."""

    def __init__(self, expected_ext: str, mismatched_files: list[str]) -> None:
        self.expected_ext = expected_ext
        self.mismatched_files = mismatched_files
        preview = ", ".join(mismatched_files[:5])
        suffix = f" (+{len(mismatched_files) - 5} khác)" if len(mismatched_files) > 5 else ""
        super().__init__(
            f"File cần đồng bộ phải có cùng định dạng '{expected_ext}' với file chuẩn. "
            f"File không hợp lệ: {preview}{suffix}"
        )


class SyncExecutionError(SyncToolError):
    """Raised when synchronizing a specific file fails."""
