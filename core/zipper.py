"""Folder compression utilities for Format Sync Tool."""

import os
import zipfile
from pathlib import Path
from typing import Callable, Optional


ProgressCallback = Callable[[int, int, str], None]


def zip_folder(
    source_dir: str | Path,
    zip_path: Optional[str | Path] = None,
    include_root_dir: bool = True,
    progress_callback: Optional[ProgressCallback] = None,
) -> Path:
    """Compress all files inside ``source_dir`` into a ``.zip`` archive.

    Args:
        source_dir: Folder containing synced files (or any folder to compress).
        zip_path: Destination ``.zip`` file path. Defaults to ``<source_dir>.zip``.
        include_root_dir: If True, archive entries start with ``source_dir.name/``.
        progress_callback: Optional ``(current_index, total_files, relative_name)`` callback.

    Returns:
        Resolved ``Path`` of the created ``.zip`` file.
    """
    src = Path(source_dir).resolve()
    if not src.exists() or not src.is_dir():
        raise FileNotFoundError(f"Thư mục nguồn không tồn tại: {src}")

    if zip_path is None:
        dest = src.with_suffix(".zip")
    else:
        dest = Path(zip_path).resolve()
        if dest.suffix.lower() != ".zip":
            dest = dest.with_suffix(".zip")

    dest.parent.mkdir(parents=True, exist_ok=True)

    # Collect all files first, excluding the destination zip itself if placed inside src
    files_to_zip: list[Path] = []
    for root, _, filenames in os.walk(src):
        root_path = Path(root)
        for filename in sorted(filenames):
            file_path = (root_path / filename).resolve()
            if file_path == dest:
                continue
            files_to_zip.append(file_path)

    if not files_to_zip:
        raise ValueError(f"Thư mục '{src}' không có file nào để nén.")

    total = len(files_to_zip)
    base_dir = src.parent if include_root_dir else src

    with zipfile.ZipFile(dest, mode="w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for idx, file_path in enumerate(files_to_zip, start=1):
            arcname = file_path.relative_to(base_dir).as_posix()
            zf.write(file_path, arcname=arcname)
            if progress_callback:
                progress_callback(idx, total, arcname)

    return dest
