"""Excel (.xlsx) format synchronizer."""

from collections import Counter
from copy import copy, deepcopy
import math
from pathlib import Path
from typing import Any, Callable, Optional

from openpyxl import load_workbook
from openpyxl.drawing.spreadsheet_drawing import (
    AbsoluteAnchor,
    AnchorMarker,
    OneCellAnchor,
    TwoCellAnchor,
)
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string

from core.exceptions import UnsupportedFormatError
from core.formatters.base import BaseFormatter
from core.models import SyncOptions, XlsxSyncOptions


SheetProgressCallback = Callable[[int, int, str], None]


class XlsxFormatter(BaseFormatter):
    """Synchronizes page setup, headers/footers, dimensions, view settings, and cell styles for .xlsx files."""

    extensions = (".xlsx",)
    display_name = "Microsoft Excel (.xlsx)"

    def sync(
        self,
        template_path: Path,
        target_path: Path,
        output_path: Path,
        options: SyncOptions,
    ) -> str:
        opts = options.xlsx
        tpl_wb = load_workbook(str(template_path), data_only=False)
        tgt_wb = load_workbook(str(target_path), data_only=False)

        if not tpl_wb.worksheets:
            tpl_wb.close()
            tgt_wb.close()
            raise ValueError("File Excel chuẩn không có sheet nào.")

        if opts.sync_cell_styles and getattr(tpl_wb, "loaded_theme", None) is not None:
            tgt_wb.loaded_theme = tpl_wb.loaded_theme

        for idx, tgt_ws in enumerate(tgt_wb.worksheets):
            tpl_ws = self._resolve_template_sheet(
                tpl_wb=tpl_wb,
                tgt_sheet_name=tgt_ws.title,
                tgt_idx=idx,
                match_by_name_first=opts.match_sheet_by_name_first,
            )
            self._sync_single_sheet(tpl_ws=tpl_ws, tgt_ws=tgt_ws, opts=opts)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        tgt_wb.save(str(output_path))
        tpl_wb.close()
        tgt_wb.close()

        applied_parts = self._describe_applied_parts(opts)
        return "Đã đồng bộ: " + ", ".join(applied_parts) if applied_parts else "Đã lưu (không chọn mục đồng bộ)"

    def sync_sheets_within_workbook(
        self,
        source_path: Path,
        template_sheet_name: str,
        target_sheet_names: Optional[list[str]],
        output_path: Path,
        options: Optional[SyncOptions] = None,
        progress_callback: Optional[SheetProgressCallback] = None,
    ) -> tuple[int, list[str]]:
        """Synchronize format from one reference sheet to other sheets inside the same .xlsx workbook."""
        src = Path(source_path).resolve()
        if src.suffix.lower() != ".xlsx":
            raise UnsupportedFormatError(
                f"Chức năng đồng bộ theo sheet chỉ hỗ trợ file .xlsx (nhận được '{src.suffix or 'không có đuôi'}')."
            )
        if not src.exists() or not src.is_file():
            raise FileNotFoundError(f"Không tìm thấy file Excel: {src}")

        opts = (options or SyncOptions()).xlsx
        wb = load_workbook(str(src), data_only=False)
        try:
            if len(wb.sheetnames) < 2:
                raise ValueError("File Excel cần có ít nhất 2 sheet để đồng bộ format giữa các sheet.")
            if template_sheet_name not in wb.sheetnames:
                raise ValueError(f"Không tìm thấy sheet chuẩn '{template_sheet_name}' trong file.")

            if target_sheet_names is None:
                resolved_targets = [name for name in wb.sheetnames if name != template_sheet_name]
            else:
                resolved_targets = [
                    name
                    for name in target_sheet_names
                    if name in wb.sheetnames and name != template_sheet_name
                ]

            if not resolved_targets:
                raise ValueError("Không có sheet đích hợp lệ nào được chọn để đồng bộ.")

            tpl_ws = wb[template_sheet_name]
            total = len(resolved_targets)
            for idx, sheet_name in enumerate(resolved_targets, start=1):
                tgt_ws = wb[sheet_name]
                self._sync_single_sheet(tpl_ws=tpl_ws, tgt_ws=tgt_ws, opts=opts)
                if progress_callback:
                    progress_callback(idx, total, sheet_name)

            output_path.parent.mkdir(parents=True, exist_ok=True)
            wb.save(str(output_path))
        finally:
            wb.close()

        return len(resolved_targets), resolved_targets

    def _sync_single_sheet(self, tpl_ws: Any, tgt_ws: Any, opts: XlsxSyncOptions) -> None:
        self._sync_sheet_format_and_tab(tpl_ws, tgt_ws)

        if opts.sync_page_setup:
            self._sync_page_setup(tpl_ws, tgt_ws)

        if opts.sync_headers_footers:
            self._sync_headers_footers(tpl_ws, tgt_ws)

        if opts.sync_freeze_panes_and_view:
            self._sync_view_and_freeze(tpl_ws, tgt_ws)

        eff_max_row, eff_max_col = self._effective_bounds(tpl_ws)

        if opts.sync_column_widths:
            self._sync_column_widths(tpl_ws, tgt_ws, eff_max_col, opts.extend_data_row_style)

        if opts.sync_row_heights:
            self._sync_row_heights(tpl_ws, tgt_ws, eff_max_row, opts.extend_data_row_style)

        if opts.sync_merged_cells:
            self._align_positions_and_sync_merged_cells(tpl_ws, tgt_ws, eff_max_row, eff_max_col)

        if opts.sync_cell_styles:
            self._sync_cell_styles(
                tpl_ws=tpl_ws,
                tgt_ws=tgt_ws,
                eff_max_row=eff_max_row,
                eff_max_col=eff_max_col,
                extend_data_row_style=opts.extend_data_row_style,
            )

        if opts.sync_images:
            self._sync_images(tpl_ws, tgt_ws)

    @staticmethod
    def _describe_applied_parts(opts: XlsxSyncOptions) -> list[str]:
        applied_parts: list[str] = []
        if opts.sync_page_setup:
            applied_parts.append("trang in")
        if opts.sync_headers_footers:
            applied_parts.append("header/footer")
        if opts.sync_freeze_panes_and_view:
            applied_parts.append("khung nhìn & freeze panes")
        if opts.sync_column_widths:
            applied_parts.append("độ rộng cột")
        if opts.sync_row_heights:
            applied_parts.append("chiều cao dòng")
        if opts.sync_cell_styles:
            applied_parts.append("style ô & bảng")
        if opts.sync_merged_cells:
            applied_parts.append("vị trí ô & merge center")
        if opts.sync_images:
            applied_parts.append("crop & lề ảnh")
        return applied_parts

    # ------------------------------------------------------------------
    # Sheet Matching & Effective Bounds
    # ------------------------------------------------------------------
    @staticmethod
    def _resolve_template_sheet(
        tpl_wb: Any,
        tgt_sheet_name: str,
        tgt_idx: int,
        match_by_name_first: bool,
    ) -> Any:
        if match_by_name_first and tgt_sheet_name in tpl_wb.sheetnames:
            return tpl_wb[tgt_sheet_name]
        safe_idx = min(tgt_idx, len(tpl_wb.worksheets) - 1)
        return tpl_wb.worksheets[safe_idx]

    @staticmethod
    def _effective_bounds(ws: Any) -> tuple[int, int]:
        max_r = 1
        max_c = 1
        for (r, c), cell in ws._cells.items():
            if cell.value is not None or cell.has_style:
                if r > max_r:
                    max_r = r
                if c > max_c:
                    max_c = c
        for rng in ws.merged_cells.ranges:
            if rng.max_row > max_r:
                max_r = rng.max_row
            if rng.max_col > max_c:
                max_c = rng.max_col
        return max_r, max_c

    @staticmethod
    def _sync_sheet_format_and_tab(tpl_ws: Any, tgt_ws: Any) -> None:
        tgt_ws.sheet_format.defaultRowHeight = tpl_ws.sheet_format.defaultRowHeight
        tgt_ws.sheet_format.customHeight = tpl_ws.sheet_format.customHeight
        tgt_ws.sheet_format.defaultColWidth = tpl_ws.sheet_format.defaultColWidth
        tgt_ws.sheet_format.baseColWidth = tpl_ws.sheet_format.baseColWidth
        if tpl_ws.sheet_properties.tabColor is not None:
            tgt_ws.sheet_properties.tabColor = copy(tpl_ws.sheet_properties.tabColor)

    @staticmethod
    def _norm_label(value: Any) -> Optional[str]:
        if not isinstance(value, str):
            return None
        cleaned = " ".join(value.split()).casefold()
        return cleaned if cleaned else None

    @classmethod
    def _align_positions_and_sync_merged_cells(
        cls,
        tpl_ws: Any,
        tgt_ws: Any,
        eff_max_row: int,
        eff_max_col: int,
    ) -> None:
        # 1. Remove stale/mismatched merged ranges in target so content can move freely
        tpl_merge_strs = {str(r) for r in tpl_ws.merged_cells.ranges if r.max_row <= eff_max_row}
        for existing_range in list(tgt_ws.merged_cells.ranges):
            if str(existing_range) not in tpl_merge_strs:
                try:
                    tl = tgt_ws.cell(row=existing_range.min_row, column=existing_range.min_col)
                    if tl.value is None:
                        for rr in range(existing_range.min_row, existing_range.max_row + 1):
                            for cc in range(existing_range.min_col, existing_range.max_col + 1):
                                c_obj = tgt_ws._cells.get((rr, cc))
                                if c_obj is not None and c_obj.value is not None:
                                    tl.value = c_obj.value
                                    c_obj.value = None
                                    break
                            if tl.value is not None:
                                break
                    tgt_ws.unmerge_cells(str(existing_range))
                except Exception:
                    pass

        # 2. Index template text anchors (merged top-left cells and non-empty string cells)
        tpl_text_slots: dict[str, list[tuple[int, int]]] = {}
        tpl_non_empty_coords: set[tuple[int, int]] = set()
        for (r, c), cell in tpl_ws._cells.items():
            if cell.value is not None:
                tpl_non_empty_coords.add((r, c))
                norm = cls._norm_label(cell.value)
                if norm is not None:
                    tpl_text_slots.setdefault(norm, []).append((r, c))

        for coords in tpl_text_slots.values():
            coords.sort(key=lambda rc: (rc[0], rc[1]))

        # Map each template anchor coordinate to its merge column span (for unmerged centered matches)
        tpl_merge_by_tl: dict[tuple[int, int], tuple[int, int]] = {}
        for rng in tpl_ws.merged_cells.ranges:
            tpl_merge_by_tl[(rng.min_row, rng.min_col)] = (rng.min_col, rng.max_col)

        # 3. Move misplaced matching labels in target to their exact template coordinates
        scan_max_r = max(eff_max_row + 15, tgt_ws.max_row or 1)
        scan_max_c = max(eff_max_col + 15, tgt_ws.max_column or 1)
        tgt_text_coords: dict[str, list[tuple[int, int]]] = {}
        for (r, c), cell in list(tgt_ws._cells.items()):
            if r > scan_max_r or c > scan_max_c:
                continue
            norm = cls._norm_label(cell.value)
            if norm is not None:
                tgt_text_coords.setdefault(norm, []).append((r, c))

        observed_shifts: list[tuple[int, int]] = []
        moved_from: set[tuple[int, int]] = set()

        for norm, tpl_coords in tpl_text_slots.items():
            tpl_coord_set = set(tpl_coords)
            missing_slots = [rc for rc in tpl_coords if tgt_ws.cell(row=rc[0], column=rc[1]).value is None]
            if not missing_slots:
                continue

            # Candidate source cells in target with same text not already sitting in a template slot
            candidates = sorted(
                (
                    rc
                    for rc in tgt_text_coords.get(norm, [])
                    if rc not in tpl_coord_set and rc not in moved_from
                ),
                key=lambda rc: (rc[0], rc[1]),
            )
            if not candidates:
                continue

            # Pair missing slots with closest misplaced target cells (preserving left-to-right order)
            used_cands: set[tuple[int, int]] = set()
            for tpl_r, tpl_c in missing_slots:
                best_cand = None
                best_dist = 999999
                for cand_r, cand_c in candidates:
                    if (cand_r, cand_c) in used_cands:
                        continue
                    dist = abs(cand_r - tpl_r) + abs(cand_c - tpl_c)
                    if dist <= 25 and dist < best_dist:
                        best_dist = dist
                        best_cand = (cand_r, cand_c)
                if best_cand is not None:
                    cand_r, cand_c = best_cand
                    used_cands.add(best_cand)
                    moved_from.add(best_cand)
                    src_cell = tgt_ws.cell(row=cand_r, column=cand_c)
                    tgt_ws.cell(row=tpl_r, column=tpl_c).value = src_cell.value
                    src_cell.value = None
                    # Record exact cell shift (and merge-center shift if target text sat in center col)
                    dr = cand_r - tpl_r
                    dc = cand_c - tpl_c
                    observed_shifts.append((dr, dc))
                    if (tpl_r, tpl_c) in tpl_merge_by_tl:
                        m_min_c, m_max_c = tpl_merge_by_tl[(tpl_r, tpl_c)]
                        mid_c = (m_min_c + m_max_c) // 2
                        if cand_c != tpl_c:
                            observed_shifts.append((dr, cand_c - mid_c))

        # 4. Also align remaining template-anchored slots (e.g. different signer names) using observed shifts
        if observed_shifts:
            unique_shifts = [s for s, _ in Counter(observed_shifts).most_common()] if observed_shifts else []
            for (tpl_r, tpl_c) in sorted(tpl_merge_by_tl.keys()):
                if tgt_ws.cell(row=tpl_r, column=tpl_c).value is not None:
                    continue
                m_min_c, m_max_c = tpl_merge_by_tl[(tpl_r, tpl_c)]
                mid_c = (m_min_c + m_max_c) // 2
                moved = False
                for dr, dc in unique_shifts:
                    for probe_c in (tpl_c + dc, mid_c + dc):
                        probe_r = tpl_r + dr
                        if probe_r < 1 or probe_c < 1:
                            continue
                        if (probe_r, probe_c) in tpl_non_empty_coords:
                            continue
                        probe_cell = tgt_ws._cells.get((probe_r, probe_c))
                        if probe_cell is not None and probe_cell.value is not None:
                            tgt_ws.cell(row=tpl_r, column=tpl_c).value = probe_cell.value
                            probe_cell.value = None
                            moved_from.add((probe_r, probe_c))
                            moved = True
                            break
                    if moved:
                        break

        # Clear leftover formatting on cells we moved content out of
        for r, c in moved_from:
            cell = tgt_ws._cells.get((r, c))
            if cell is not None and cell.value is None:
                tgt_ws._cells.pop((r, c), None)

        # 5. Apply template Merge & Center ranges (lifting single non-top-left value to top-left cleanly)
        existing_ranges = {str(r) for r in tgt_ws.merged_cells.ranges}
        for cell_range in tpl_ws.merged_cells.ranges:
            if cell_range.max_row > eff_max_row:
                continue
            range_str = str(cell_range)
            if range_str in existing_ranges:
                continue

            top_left = tgt_ws.cell(row=cell_range.min_row, column=cell_range.min_col)
            non_tl_values: list[tuple[int, int, Any]] = []
            for r in range(cell_range.min_row, cell_range.max_row + 1):
                for c in range(cell_range.min_col, cell_range.max_col + 1):
                    if r == cell_range.min_row and c == cell_range.min_col:
                        continue
                    v = tgt_ws.cell(row=r, column=c).value
                    if v is not None:
                        non_tl_values.append((r, c, v))

            if top_left.value is None and len(non_tl_values) == 1:
                r_v, c_v, val = non_tl_values[0]
                top_left.value = val
                tgt_ws.cell(row=r_v, column=c_v).value = None
                non_tl_values.clear()

            if not non_tl_values:
                try:
                    tgt_ws.merge_cells(range_str)
                except Exception:
                    pass

    # ------------------------------------------------------------------
    # Images (Smart Crop srcRect, Margins/Anchor Position, Aspect-Locked Size)
    # ------------------------------------------------------------------
    @staticmethod
    def _extract_row_placement(anchor: Any) -> tuple[int, int]:
        if isinstance(anchor, str):
            try:
                _, row_1based = coordinate_from_string(anchor)
                return max(0, row_1based - 1), 0
            except Exception:
                return 0, 0
        if isinstance(anchor, (OneCellAnchor, TwoCellAnchor)):
            return anchor._from.row, anchor._from.rowOff
        return 0, 0

    @staticmethod
    def _col_width_emu(ws: Any, col_idx_0based: int) -> int:
        col_dim = ws.column_dimensions.get(get_column_letter(col_idx_0based + 1))
        w = col_dim.width if (col_dim is not None and col_dim.width is not None) else 8.43
        px = max(8.0, math.floor(float(w) * 7.0 + 5.0))
        return int(px * 9525)

    @staticmethod
    def _row_height_emu(ws: Any, row_idx_0based: int) -> int:
        row_dim = ws.row_dimensions.get(row_idx_0based + 1)
        default_pt = getattr(ws.sheet_format, "defaultRowHeight", None) or 15.0
        h_pt = row_dim.height if (row_dim is not None and row_dim.height is not None) else float(default_pt)
        return max(12700, int(float(h_pt) * 12700))

    @classmethod
    def _anchor_width_emu(cls, anchor: Any, ws: Any) -> int:
        if isinstance(anchor, (OneCellAnchor, AbsoluteAnchor)) and getattr(anchor, "ext", None) is not None:
            return max(91440, int(anchor.ext.cx or 91440))
        if isinstance(anchor, TwoCellAnchor):
            c1, c2 = anchor._from.col, anchor.to.col
            if c2 <= c1:
                return max(91440, int(anchor.to.colOff - anchor._from.colOff))
            total = cls._col_width_emu(ws, c1) - int(anchor._from.colOff)
            for c in range(c1 + 1, c2):
                total += cls._col_width_emu(ws, c)
            total += int(anchor.to.colOff)
            return max(91440, total)
        return 3810000

    @classmethod
    def _place_bottom_by_height(
        cls,
        ws: Any,
        start_row: int,
        start_row_off: int,
        target_height_emu: int,
    ) -> tuple[int, int]:
        remaining = max(12700, int(target_height_emu)) + max(0, int(start_row_off))
        r = start_row
        while r < 20000:
            rh = cls._row_height_emu(ws, r)
            if remaining <= rh:
                return r, max(0, int(remaining))
            remaining -= rh
            r += 1
        return start_row + 1, 0

    @staticmethod
    def _crop_fractions(src_rect: Any) -> tuple[float, float, float, float]:
        if src_rect is None:
            return 0.0, 0.0, 0.0, 0.0
        l = max(0.0, (src_rect.l or 0) / 100000.0)
        t = max(0.0, (src_rect.t or 0) / 100000.0)
        r = max(0.0, (src_rect.r or 0) / 100000.0)
        b = max(0.0, (src_rect.b or 0) / 100000.0)
        return l, t, r, b

    @classmethod
    def _select_compatible_crop(cls, tpl_img: Any, tgt_img: Any, tpl_src_rect: Any, tgt_src_rect: Any) -> Any:
        """Copy template crop only when target bitmap matches template's raw aspect ratio.

        Prevents double-cropping or chopping headers off screenshots that were pre-cropped
        differently before insertion.
        """
        if tpl_src_rect is None:
            return None

        tpl_w = max(getattr(tpl_img, "width", 1) or 1, 1)
        tpl_h = max(getattr(tpl_img, "height", 1) or 1, 1)
        tgt_w = max(getattr(tgt_img, "width", 1) or 1, 1)
        tgt_h = max(getattr(tgt_img, "height", 1) or 1, 1)

        tpl_raw_aspect = tpl_w / tpl_h
        tgt_raw_aspect = tgt_w / tgt_h

        l, t, r, b = cls._crop_fractions(tpl_src_rect)
        tpl_vis_w = tpl_w * max(0.05, 1.0 - l - r)
        tpl_vis_h = tpl_h * max(0.05, 1.0 - t - b)
        tpl_vis_aspect = tpl_vis_w / tpl_vis_h

        raw_diff = abs(tgt_raw_aspect - tpl_raw_aspect) / tpl_raw_aspect
        vis_diff = abs(tgt_raw_aspect - tpl_vis_aspect) / tpl_vis_aspect

        # Target already matches the template's cropped visible aspect ratio (pre-cropped externally)
        if raw_diff > 0.12 and vis_diff < raw_diff * 0.75:
            return deepcopy(tgt_src_rect) if tgt_src_rect is not None else None

        # Target has an unrelated aspect ratio (e.g. different height screenshot) -> don't chop headers
        if raw_diff > 0.15:
            return deepcopy(tgt_src_rect) if tgt_src_rect is not None else None

        return deepcopy(tpl_src_rect)

    @classmethod
    def _sync_images(cls, tpl_ws: Any, tgt_ws: Any) -> None:
        tpl_images = getattr(tpl_ws, "_images", None) or []
        tgt_images = getattr(tgt_ws, "_images", None) or []
        if not tpl_images or not tgt_images:
            return

        min_next_row = 0
        for idx, tgt_img in enumerate(tgt_images):
            tpl_img = tpl_images[min(idx, len(tpl_images) - 1)]
            tpl_anchor = tpl_img.anchor
            if isinstance(tpl_anchor, str):
                col_str, row_1based = coordinate_from_string(tpl_anchor)
                col_idx = column_index_from_string(col_str) - 1
                tgt_row, tgt_row_off = cls._extract_row_placement(tgt_img.anchor)
                new_anchor = OneCellAnchor(
                    _from=AnchorMarker(col=col_idx, colOff=0, row=tgt_row, rowOff=tgt_row_off),
                )
                if getattr(tgt_img, "anchor", None) and getattr(tgt_img.anchor, "ext", None) is not None:
                    new_anchor.ext = copy(tgt_img.anchor.ext)
                tgt_img.anchor = new_anchor
                continue

            tgt_row, _ = cls._extract_row_placement(tgt_img.anchor)
            tgt_pic = getattr(tgt_img.anchor, "pic", None)
            tgt_src_rect = tgt_pic.blipFill.srcRect if (tgt_pic is not None and tgt_pic.blipFill is not None) else None
            tpl_pic = getattr(tpl_anchor, "pic", None)
            tpl_src_rect = tpl_pic.blipFill.srcRect if (tpl_pic is not None and tpl_pic.blipFill is not None) else None

            chosen_src_rect = cls._select_compatible_crop(tpl_img, tgt_img, tpl_src_rect, tgt_src_rect)

            # Compute undistorted height matching target image's visible pixels & template's width
            disp_w_emu = cls._anchor_width_emu(tpl_anchor, tgt_ws)
            tgt_w_px = max(getattr(tgt_img, "width", 1) or 1, 1)
            tgt_h_px = max(getattr(tgt_img, "height", 1) or 1, 1)
            fl, ft, fr, fb = cls._crop_fractions(chosen_src_rect)
            vis_w_px = tgt_w_px * max(0.05, 1.0 - fl - fr)
            vis_h_px = tgt_h_px * max(0.05, 1.0 - ft - fb)
            disp_h_emu = max(91440, round(disp_w_emu * (vis_h_px / vis_w_px)))

            new_anchor = deepcopy(tpl_anchor)
            if isinstance(new_anchor, TwoCellAnchor):
                start_row = max(tpl_anchor._from.row, min_next_row) if idx < len(tpl_images) else max(tgt_row, min_next_row)
                new_anchor._from.row = start_row
                end_row, end_row_off = cls._place_bottom_by_height(
                    tgt_ws, start_row, new_anchor._from.rowOff, disp_h_emu
                )
                new_anchor.to.row = end_row
                new_anchor.to.rowOff = end_row_off
                new_anchor.editAs = "oneCell"
                min_next_row = end_row + 1
            elif isinstance(new_anchor, OneCellAnchor):
                start_row = max(tpl_anchor._from.row, min_next_row) if idx < len(tpl_images) else max(tgt_row, min_next_row)
                new_anchor._from.row = start_row
                new_anchor.ext = XDRPositiveSize2D(cx=disp_w_emu, cy=disp_h_emu)
                end_row, _ = cls._place_bottom_by_height(
                    tgt_ws, start_row, new_anchor._from.rowOff, disp_h_emu
                )
                min_next_row = end_row + 1
            elif isinstance(new_anchor, AbsoluteAnchor):
                new_anchor.ext = XDRPositiveSize2D(cx=disp_w_emu, cy=disp_h_emu)
                if idx >= len(tpl_images) and isinstance(tgt_img.anchor, AbsoluteAnchor):
                    new_anchor.pos.y = tgt_img.anchor.pos.y

            if getattr(new_anchor, "pic", None) is not None:
                if new_anchor.pic.nvPicPr is not None and new_anchor.pic.nvPicPr.cNvPr is not None:
                    new_anchor.pic.nvPicPr.cNvPr.id = idx + 1
                    new_anchor.pic.nvPicPr.cNvPr.name = f"Picture {idx + 1}"
                if new_anchor.pic.blipFill is not None:
                    new_anchor.pic.blipFill.srcRect = chosen_src_rect
                if new_anchor.pic.spPr is not None and new_anchor.pic.spPr.xfrm is not None:
                    new_anchor.pic.spPr.xfrm.ext = XDRPositiveSize2D(cx=disp_w_emu, cy=disp_h_emu)
            elif tgt_pic is not None:
                cloned_pic = deepcopy(tgt_pic)
                if cloned_pic.blipFill is not None:
                    cloned_pic.blipFill.srcRect = chosen_src_rect
                new_anchor.pic = cloned_pic

            tgt_img.anchor = new_anchor

    # ------------------------------------------------------------------
    # Page Setup, Headers/Footers, View
    # ------------------------------------------------------------------
    @staticmethod
    def _sync_page_setup(tpl_ws: Any, tgt_ws: Any) -> None:
        tgt_ws.page_setup.orientation = tpl_ws.page_setup.orientation
        tgt_ws.page_setup.paperSize = tpl_ws.page_setup.paperSize
        tgt_ws.page_setup.fitToWidth = tpl_ws.page_setup.fitToWidth
        tgt_ws.page_setup.fitToHeight = tpl_ws.page_setup.fitToHeight
        tgt_ws.page_setup.scale = tpl_ws.page_setup.scale

        tgt_ws.sheet_properties.pageSetUpPr.fitToPage = (
            tpl_ws.sheet_properties.pageSetUpPr.fitToPage
        )

        tgt_ws.page_margins.left = tpl_ws.page_margins.left
        tgt_ws.page_margins.right = tpl_ws.page_margins.right
        tgt_ws.page_margins.top = tpl_ws.page_margins.top
        tgt_ws.page_margins.bottom = tpl_ws.page_margins.bottom
        tgt_ws.page_margins.header = tpl_ws.page_margins.header
        tgt_ws.page_margins.footer = tpl_ws.page_margins.footer

        tgt_ws.print_title_rows = tpl_ws.print_title_rows
        tgt_ws.print_title_cols = tpl_ws.print_title_cols
        if tpl_ws.print_area:
            tgt_ws.print_area = tpl_ws.print_area
        tgt_ws.row_breaks = deepcopy(tpl_ws.row_breaks)
        tgt_ws.col_breaks = deepcopy(tpl_ws.col_breaks)

    @staticmethod
    def _sync_headers_footers(tpl_ws: Any, tgt_ws: Any) -> None:
        for attr in (
            "oddHeader",
            "oddFooter",
            "evenHeader",
            "evenFooter",
            "firstHeader",
            "firstFooter",
        ):
            src_hf = getattr(tpl_ws, attr, None)
            dst_hf = getattr(tgt_ws, attr, None)
            if src_hf is None or dst_hf is None:
                continue
            for side in ("left", "center", "right"):
                src_side = getattr(src_hf, side, None)
                dst_side = getattr(dst_hf, side, None)
                if src_side is None or dst_side is None:
                    continue
                dst_side.text = src_side.text
                dst_side.size = src_side.size
                dst_side.font = src_side.font
                dst_side.color = src_side.color

        tgt_ws.HeaderFooter.differentOddEven = tpl_ws.HeaderFooter.differentOddEven
        tgt_ws.HeaderFooter.differentFirst = tpl_ws.HeaderFooter.differentFirst

    @staticmethod
    def _sync_view_and_freeze(tpl_ws: Any, tgt_ws: Any) -> None:
        tgt_ws.freeze_panes = tpl_ws.freeze_panes
        if tpl_ws.views.sheetView and tgt_ws.views.sheetView:
            src_view = tpl_ws.views.sheetView[0]
            dst_view = tgt_ws.views.sheetView[0]
            dst_view.showGridLines = src_view.showGridLines
            dst_view.zoomScale = src_view.zoomScale
            dst_view.view = src_view.view

    # ------------------------------------------------------------------
    # Dimensions
    # ------------------------------------------------------------------
    @staticmethod
    def _sync_column_widths(
        tpl_ws: Any,
        tgt_ws: Any,
        eff_max_col: int,
        extend_data_row_style: bool,
    ) -> None:
        tpl_widths: dict[int, float] = {}
        last_known_width = None
        for col_dim in tpl_ws.column_dimensions.values():
            if col_dim.width is None:
                continue
            start_col = col_dim.min or 1
            end_col = min(col_dim.max or start_col, max(eff_max_col, tgt_ws.max_column, start_col))
            for col_idx in range(start_col, end_col + 1):
                tpl_widths[col_idx] = col_dim.width
                last_known_width = col_dim.width

        max_col = max(eff_max_col, tgt_ws.max_column or 1)
        for col_idx in range(1, max_col + 1):
            col_letter = get_column_letter(col_idx)
            if col_idx in tpl_widths:
                tgt_ws.column_dimensions[col_letter].width = tpl_widths[col_idx]
            elif col_idx <= eff_max_col:
                tgt_ws.column_dimensions.pop(col_letter, None)
            elif extend_data_row_style and last_known_width is not None:
                if col_letter not in tgt_ws.column_dimensions:
                    tgt_ws.column_dimensions[col_letter].width = last_known_width

    @staticmethod
    def _sync_row_heights(
        tpl_ws: Any,
        tgt_ws: Any,
        eff_max_row: int,
        extend_data_row_style: bool,
    ) -> None:
        for r in range(1, eff_max_row + 1):
            row_dim = tpl_ws.row_dimensions.get(r)
            if row_dim is not None and row_dim.height is not None:
                tgt_ws.row_dimensions[r].height = row_dim.height
            elif r in tgt_ws.row_dimensions:
                tgt_ws.row_dimensions.pop(r, None)

        if extend_data_row_style and eff_max_row >= 2 and tgt_ws.max_row > eff_max_row:
            data_row_dim = tpl_ws.row_dimensions.get(eff_max_row)
            if data_row_dim is not None and data_row_dim.height is not None:
                for r in range(eff_max_row + 1, tgt_ws.max_row + 1):
                    tgt_ws.row_dimensions[r].height = data_row_dim.height

    # ------------------------------------------------------------------
    # Cell Styles
    # ------------------------------------------------------------------
    @staticmethod
    def _copy_cell_style(src_cell: Any, dst_cell: Any) -> None:
        if not src_cell.has_style:
            return
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)

    @staticmethod
    def _has_zebra_pattern(tpl_ws: Any, eff_max_row: int) -> bool:
        """Detect whether the last two rows of the template form an alternating row fill pattern."""
        if eff_max_row < 3:
            return False
        c_prev = tpl_ws.cell(row=eff_max_row - 1, column=1)
        c_last = tpl_ws.cell(row=eff_max_row, column=1)
        prev_fill = (c_prev.fill.fill_type, getattr(c_prev.fill.fgColor, "rgb", None))
        last_fill = (c_last.fill.fill_type, getattr(c_last.fill.fgColor, "rgb", None))
        return prev_fill != last_fill

    def _sync_cell_styles(
        self,
        tpl_ws: Any,
        tgt_ws: Any,
        eff_max_row: int,
        eff_max_col: int,
        extend_data_row_style: bool,
    ) -> None:
        target_max_row = max(
            (r for (r, _), cell in tgt_ws._cells.items() if cell.value is not None),
            default=1,
        )
        target_max_col = max(
            (c for (_, c), cell in tgt_ws._cells.items() if cell.value is not None),
            default=1,
        )

        if not extend_data_row_style:
            for r in range(1, eff_max_row + 1):
                for c in range(1, eff_max_col + 1):
                    self._copy_cell_style(tpl_ws.cell(row=r, column=c), tgt_ws.cell(row=r, column=c))
            return

        # Extend mode: copy 1..eff_max_row directly, and repeat data row style(s) for extra rows
        zebra = self._has_zebra_pattern(tpl_ws, eff_max_row)
        max_row = max(target_max_row, eff_max_row)
        max_col = max(target_max_col, eff_max_col)

        for r in range(1, max_row + 1):
            if r <= eff_max_row:
                src_row = r
            elif eff_max_row >= 2:
                if zebra:
                    offset = r - eff_max_row
                    src_row = eff_max_row - 1 if (offset % 2 == 1) else eff_max_row
                else:
                    src_row = eff_max_row
            else:
                # Template only has 1 row (header); do not overwrite data rows with header style
                continue

            for c in range(1, max_col + 1):
                src_col = c if c <= eff_max_col else eff_max_col
                self._copy_cell_style(
                    tpl_ws.cell(row=src_row, column=src_col),
                    tgt_ws.cell(row=r, column=c),
                )
