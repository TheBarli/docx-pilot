"""LibreOffice PyUNO table grid formatting mixin."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

from docx_pilot.core.table_helpers import col_widths_to_relative_separators, validate_col_widths
from docx_pilot.live_lo.indexer import _build_visible_map
from docx_pilot.live_lo.tools_format import _hex_to_rgb, _pt_to_100mm
from docx_pilot.live_lo.undo import live_call
from docx_pilot.live_lo.worker import uno_worker


def _set_cell_formatting(cell: Any, font_name: Optional[str], font_size_pt: Optional[float]) -> None:
    """Apply font family and size to a UNO table cell text range."""
    if not font_name and not font_size_pt:
        return
    try:
        cur = cell.getText().createTextCursor()
        cur.gotoStart(False)
        cur.gotoEnd(True)
        if font_name:
            cur.setPropertyValue("CharFontName", str(font_name))
        if font_size_pt:
            cur.setPropertyValue("CharHeight", float(font_size_pt))
    except Exception:
        pass


class TableTools:
    """Mixin providing format_table_grid for LiveLibreOfficeEngine."""

    @staticmethod
    def format_table_grid(
        doc: Any,
        file_path: Union[str, Path],
        table_indices: Optional[List[int]] = None,
        border_sz: int = 4,
        border_color: str = "000000",
        header_shading: Optional[str] = "F2F2F2",
        cant_split: bool = True,
        repeat_header: bool = True,
        font_name: Optional[str] = "Times New Roman",
        font_size_pt: Optional[float] = 11.0,
        cell_alignment: Optional[Literal["left", "center", "right", "justify", "both"]] = None,
        col_widths: Optional[List[float]] = None,
    ) -> Dict[str, Any]:
        """Normalize borders, header shading, pagination, font, and optional col_widths (cm) for UNO TextTables."""
        def _format() -> Dict[str, Any]:
            from com.sun.star.style.ParagraphAdjust import BLOCK, CENTER, LEFT, RIGHT  # type: ignore
            from com.sun.star.table import BorderLine2  # type: ignore

            align_map = {"left": LEFT, "center": CENTER, "right": RIGHT, "justify": BLOCK, "both": BLOCK}
            target_align = align_map.get(cell_alignment.lower()) if cell_alignment else None

            path = Path(file_path)
            vmap = _build_visible_map(doc)
            tables = vmap["tables"]
            total_tables = len(tables)
            target_indices = table_indices if table_indices is not None else list(range(total_tables))

            validated_widths: Optional[List[float]] = None
            if col_widths is not None:
                counts = [
                    (idx, int(tables[idx].getColumns().getCount()))
                    for idx in target_indices
                    if 0 <= idx < total_tables
                ]
                validated_widths = validate_col_widths(col_widths, counts)

            formatted_count = 0

            rgb_border = _hex_to_rgb(border_color) or 0
            rgb_shading = _hex_to_rgb(header_shading) if header_shading else None
            border_width_100mm = max(1, _pt_to_100mm(border_sz / 8.0))

            border_line = BorderLine2()
            border_line.Color = rgb_border
            border_line.LineStyle = 0  # SOLID
            border_line.LineWidth = border_width_100mm
            border_line.OuterLineWidth = border_width_100mm

            with live_call(doc, "format_table_grid", f"{len(target_indices)} tables"):
                for idx in target_indices:
                    if idx < 0 or idx >= total_tables:
                        continue
                    tbl = tables[idx]
                    formatted_count += 1

                    try:
                        tbl_border = tbl.TableBorder2
                        tbl_border.TopLine = border_line
                        tbl_border.BottomLine = border_line
                        tbl_border.LeftLine = border_line
                        tbl_border.RightLine = border_line
                        tbl_border.HorizontalLine = border_line
                        tbl_border.VerticalLine = border_line
                        tbl_border.IsTopLineValid = True
                        tbl_border.IsBottomLineValid = True
                        tbl_border.IsLeftLineValid = True
                        tbl_border.IsRightLineValid = True
                        tbl_border.IsHorizontalLineValid = True
                        tbl_border.IsVerticalLineValid = True
                        tbl.TableBorder2 = tbl_border
                    except Exception:
                        pass

                    try:
                        tbl.RepeatHeadline = bool(repeat_header)
                        tbl.HeaderRowCount = 1 if repeat_header else 0
                    except Exception:
                        pass

                    if validated_widths:
                        seps = list(tbl.TableColumnSeparators)
                        if len(seps) != len(validated_widths) - 1:
                            raise ValueError(
                                f"Table [table:{idx}] has {len(seps)} column separators (likely merged cells); "
                                f"cannot apply {len(validated_widths)} col_widths."
                            )
                        tbl.IsWidthRelative = False
                        tbl.Width = int(round(sum(validated_widths) * 1000.0))
                        rel_sum = int(tbl.TableColumnRelativeSum)
                        positions = col_widths_to_relative_separators(validated_widths, rel_sum)
                        for s_i, pos in enumerate(positions):
                            seps[s_i].Position = pos
                        tbl.TableColumnSeparators = tuple(seps)

                    rows = tbl.getRows()
                    row_count = int(rows.getCount())
                    col_count = int(tbl.getColumns().getCount())

                    for r_idx in range(row_count):
                        row = rows.getByIndex(r_idx)
                        if cant_split:
                            try:
                                row.IsSplitAllowed = False
                            except Exception:
                                pass
                        if r_idx == 0 and rgb_shading is not None:
                            try:
                                row.BackColor = rgb_shading
                            except Exception:
                                pass
                        elif rgb_shading is not None:
                            try:
                                row.BackColor = -1  # transparent/default
                            except Exception:
                                pass

                        for c_idx in range(col_count):
                            try:
                                cell = tbl.getCellByPosition(c_idx, r_idx)
                                _set_cell_formatting(cell, font_name, font_size_pt)
                                if target_align is not None:
                                    c_cur = cell.getText().createTextCursor()
                                    c_cur.gotoStart(False)
                                    c_cur.gotoEnd(True)
                                    c_cur.setPropertyValue("ParaAdjust", target_align)
                                for attr in ("TopBorder", "BottomBorder"):
                                    cell.setPropertyValue(attr, border_line)
                                for attr in ("LeftBorder", "RightBorder"):
                                    cell.setPropertyValue(attr, border_line)
                                cell.setPropertyValue("TopBorderDistance", 176)     # ~5pt
                                cell.setPropertyValue("BottomBorderDistance", 176)
                                cell.setPropertyValue("LeftBorderDistance", 265)    # ~7.5pt
                                cell.setPropertyValue("RightBorderDistance", 265)
                            except Exception:
                                continue

            return {
                "status": "success",
                "file_path": str(path),
                "tables_formatted": formatted_count,
                "total_tables": total_tables,
            }

        return uno_worker.run(_format)
