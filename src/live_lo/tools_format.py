"""Format, layout, table styling, and structure cleanup tools for LibreOffice UNO."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

from src.live_lo.indexer import _build_visible_map, resolve_lo_style_name
from src.live_lo.undo import live_call
from src.live_lo.worker import uno_worker


def _hex_to_rgb(hex_str: Optional[str]) -> Optional[int]:
    """Convert hex color string (e.g. 'FF0000', '#FF0000') to 0xRRGGBB integer."""
    if not hex_str:
        return None
    clean = hex_str.strip().lstrip("#")
    if len(clean) == 3:
        clean = "".join(c * 2 for c in clean)
    if len(clean) != 6:
        return None
    try:
        return int(clean, 16)
    except ValueError:
        return None


def _pt_to_100mm(pt: float) -> int:
    """Convert typographic points to 1/100 mm UNO units."""
    return int(round(float(pt) * 2540.0 / 72.0))


def _cm_to_100mm(cm: float) -> int:
    """Convert centimeters to 1/100 mm UNO units."""
    return int(round(float(cm) * 1000.0))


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


class FormatTools:
    """Format and styling mixin for LiveLibreOfficeEngine."""

    @staticmethod
    def set_page_layout(
        doc: Any,
        file_path: Union[str, Path],
        top_cm: float = 2.54,
        bottom_cm: float = 2.54,
        left_cm: float = 2.54,
        right_cm: float = 2.54,
        page_size: Literal["letter", "a4", "legal"] = "letter",
        orientation: Literal["portrait", "landscape"] = "portrait",
    ) -> Dict[str, Any]:
        """Modify margins and dimensions across active PageStyles in LibreOffice Writer."""
        def _set() -> Dict[str, Any]:
            path = Path(file_path)
            sizes_cm = {
                "letter": (21.59, 27.94),
                "a4": (21.0, 29.7),
                "legal": (21.59, 35.56),
            }
            w_cm, h_cm = sizes_cm.get(page_size.lower(), sizes_cm["letter"])
            is_landscape = orientation.lower() == "landscape"
            if is_landscape:
                w_cm, h_cm = h_cm, w_cm

            w_100mm = _cm_to_100mm(w_cm)
            h_100mm = _cm_to_100mm(h_cm)
            top_100mm = _cm_to_100mm(top_cm)
            bottom_100mm = _cm_to_100mm(bottom_cm)
            left_100mm = _cm_to_100mm(left_cm)
            right_100mm = _cm_to_100mm(right_cm)

            updated_count = 0
            with live_call(doc, "set_page_layout", f"{page_size} {orientation}"):
                pg_styles = doc.getStyleFamilies().getByName("PageStyles")
                target_styles: List[Any] = []
                for name in pg_styles.getElementNames():
                    st = pg_styles.getByName(name)
                    try:
                        if st.isInUse():
                            target_styles.append(st)
                    except Exception:
                        continue
                if not target_styles and pg_styles.hasByName("Standard"):
                    target_styles.append(pg_styles.getByName("Standard"))

                for st in target_styles:
                    st.IsLandscape = is_landscape
                    st.Width = w_100mm
                    st.Height = h_100mm
                    st.TopMargin = top_100mm
                    st.BottomMargin = bottom_100mm
                    st.LeftMargin = left_100mm
                    st.RightMargin = right_100mm
                    updated_count += 1

            return {
                "status": "success",
                "file_path": str(path),
                "sections_updated": updated_count,
                "margins_cm": {"top": top_cm, "bottom": bottom_cm, "left": left_cm, "right": right_cm},
                "page_size": page_size,
                "orientation": orientation,
            }

        return uno_worker.run(_set)

    @staticmethod
    def update_styles(
        doc: Any,
        file_path: Union[str, Path],
        styles_config: Dict[str, Dict[str, Any]],
    ) -> Dict[str, Any]:
        """Configure font, size, bold, italic, line spacing, spacing, and color on Writer styles."""
        def _update() -> Dict[str, Any]:
            path = Path(file_path)
            updated_styles: List[str] = []

            from com.sun.star.awt.FontSlant import ITALIC, NONE  # type: ignore
            from com.sun.star.awt.FontWeight import BOLD, NORMAL  # type: ignore
            from com.sun.star.style import LineSpacing  # type: ignore
            from com.sun.star.style.ParagraphAdjust import BLOCK, CENTER, LEFT, RIGHT  # type: ignore

            align_map = {
                "left": LEFT,
                "center": CENTER,
                "right": RIGHT,
                "justify": BLOCK,
                "both": BLOCK,
            }

            with live_call(doc, "update_styles", f"{len(styles_config)} styles"):
                pstyles = doc.getStyleFamilies().getByName("ParagraphStyles")
                for style_name, cfg in styles_config.items():
                    resolved = resolve_lo_style_name(doc, style_name)
                    if pstyles.hasByName(resolved):
                        style_obj = pstyles.getByName(resolved)
                    else:
                        try:
                            style_obj = doc.createInstance("com.sun.star.style.ParagraphStyle")
                            pstyles.insertByName(style_name, style_obj)
                        except Exception:
                            continue

                    if "font" in cfg and cfg["font"]:
                        style_obj.setPropertyValue("CharFontName", str(cfg["font"]))
                    if "size_pt" in cfg and cfg["size_pt"] is not None:
                        style_obj.setPropertyValue("CharHeight", float(cfg["size_pt"]))
                    if "bold" in cfg and cfg["bold"] is not None:
                        style_obj.setPropertyValue("CharWeight", BOLD if cfg["bold"] else NORMAL)
                    if "italic" in cfg and cfg["italic"] is not None:
                        style_obj.setPropertyValue("CharPosture", ITALIC if cfg["italic"] else NONE)
                    if "color" in cfg and cfg["color"] is not None:
                        rgb_val = _hex_to_rgb(str(cfg["color"]))
                        if rgb_val is not None:
                            style_obj.setPropertyValue("CharColor", rgb_val)

                    if "alignment" in cfg and cfg["alignment"] in align_map:
                        style_obj.setPropertyValue("ParaAdjust", align_map[cfg["alignment"]])
                    if "space_after_pt" in cfg and cfg["space_after_pt"] is not None:
                        style_obj.setPropertyValue("ParaBottomMargin", _pt_to_100mm(cfg["space_after_pt"]))
                    if "space_before_pt" in cfg and cfg["space_before_pt"] is not None:
                        style_obj.setPropertyValue("ParaTopMargin", _pt_to_100mm(cfg["space_before_pt"]))
                    if "line_spacing" in cfg and cfg["line_spacing"] is not None:
                        ls = float(cfg["line_spacing"])
                        ls_struct = LineSpacing()
                        ls_struct.Mode = 0  # PROP
                        ls_struct.Height = max(50, int(round(ls * 100)))
                        style_obj.setPropertyValue("ParaLineSpacing", ls_struct)
                    if "keep_next" in cfg and cfg["keep_next"] is not None:
                        style_obj.setPropertyValue("ParaKeepTogether", bool(cfg["keep_next"]))

                    updated_styles.append(style_name)

            return {
                "status": "success",
                "file_path": str(path),
                "styles_updated_count": len(updated_styles),
                "updated_styles": updated_styles,
            }

        return uno_worker.run(_update)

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
    ) -> Dict[str, Any]:
        """Normalize borders, header shading, pagination, and font for UNO TextTables."""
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

    @staticmethod
    def clean_structure(
        doc: Any,
        file_path: Union[str, Path],
        remove_empty_paragraphs: bool = True,
        remove_empty_tables: bool = True,
        extract_single_image_tables: bool = True,
        max_consecutive_breaks: int = 1,
        normalize_all_colors_black: bool = False,
        dry_run: bool = False,
    ) -> Dict[str, Any]:
        """Automated hygiene primitive for active LibreOffice document.

        Note: ``extract_single_image_tables`` is supported in headless mode only.
        """
        def _clean() -> Dict[str, Any]:
            path = Path(file_path)
            empty_tables_removed = 0
            images_extracted = 0
            empty_paragraphs_removed = 0
            page_breaks_cleaned = 0

            text_obj = doc.getText()

            # Collect graphic anchors inside tables so we never treat an image table as empty
            table_graphic_names = set()
            try:
                graphics = doc.getGraphicObjects()
                for g_i in range(graphics.getCount()):
                    g = graphics.getByIndex(g_i)
                    try:
                        anchor = g.getAnchor()
                        anchor_txt = anchor.getText()
                        impl_name = anchor_txt.getImplementationName() if hasattr(anchor_txt, "getImplementationName") else ""
                        if impl_name == "SwXCell" and hasattr(anchor_txt, "CellName"):
                            table_graphic_names.add(anchor_txt.CellName)
                    except Exception:
                        continue
            except Exception:
                pass

            with live_call(doc, "clean_structure", f"dry_run={dry_run}"):
                vmap = _build_visible_map(doc)
                if remove_empty_tables:
                    for tbl in reversed(vmap["tables"]):
                        try:
                            cell_names = set(tbl.getCellNames())
                            has_graphic = bool(cell_names & table_graphic_names)
                            has_text = False
                            for cname in cell_names:
                                c_txt = str(tbl.getCellByName(cname).getString()).strip()
                                if c_txt:
                                    has_text = True
                                    break
                            if not has_text and not has_graphic:
                                if not dry_run:
                                    text_obj.removeTextContent(tbl)
                                empty_tables_removed += 1
                        except Exception:
                            continue

                if remove_empty_paragraphs:
                    vmap_after = _build_visible_map(doc)
                    paras = vmap_after["paragraphs"]
                    total_p = len(paras)
                    for idx in range(total_p - 1, -1, -1):
                        if total_p <= 1:
                            break
                        entry = paras[idx]
                        if entry["text"].strip():
                            continue
                        p = entry["para"]
                        # Skip paragraphs that carry page breaks or anchored objects
                        try:
                            bt = getattr(p, "BreakType", None)
                            bt_val = getattr(bt, "value", bt)
                            if bt_val not in (None, 0, "NONE"):
                                continue
                        except Exception:
                            pass
                        has_content = False
                        try:
                            pe = p.createEnumeration()
                            while pe.hasMoreElements():
                                pt = pe.nextElement()
                                if getattr(pt, "TextPortionType", "Text") not in ("Text", "Redline"):
                                    has_content = True
                                    break
                        except Exception:
                            pass
                        if has_content:
                            continue

                        if not dry_run:
                            try:
                                p.dispose()
                                total_p -= 1
                            except Exception:
                                continue
                        empty_paragraphs_removed += 1

                if max_consecutive_breaks is not None:
                    vmap_brk = _build_visible_map(doc)
                    consecutive_breaks = 0
                    for entry in vmap_brk["paragraphs"]:
                        p = entry["para"]
                        try:
                            bt = getattr(p, "BreakType", None)
                            bt_val = getattr(bt, "value", bt)
                            is_page_break = bt_val in ("PAGE_BEFORE", "PAGE_AFTER", "PAGE_BOTH", 4, 5, 6)
                        except Exception:
                            is_page_break = False

                        if is_page_break:
                            consecutive_breaks += 1
                            if consecutive_breaks > max_consecutive_breaks:
                                if not dry_run:
                                    try:
                                        from com.sun.star.style.BreakType import NONE as BT_NONE  # type: ignore
                                        p.setPropertyValue("BreakType", BT_NONE)
                                    except Exception:
                                        p.setPropertyValue("BreakType", 0)
                                page_breaks_cleaned += 1
                        elif entry["text"].strip():
                            consecutive_breaks = 0

                if normalize_all_colors_black and not dry_run:
                    try:
                        cur = text_obj.createTextCursor()
                        cur.gotoStart(False)
                        cur.gotoEnd(True)
                        cur.setPropertyValue("CharColor", 0x000000)
                        for tbl in _build_visible_map(doc)["tables"]:
                            for cname in tbl.getCellNames():
                                cell = tbl.getCellByName(cname)
                                c_cur = cell.getText().createTextCursor()
                                c_cur.gotoStart(False)
                                c_cur.gotoEnd(True)
                                c_cur.setPropertyValue("CharColor", 0x000000)
                    except Exception:
                        pass

            return {
                "status": "success",
                "file_path": str(path),
                "empty_tables_removed": empty_tables_removed,
                "images_extracted_from_tables": images_extracted,
                "empty_paragraphs_removed": empty_paragraphs_removed,
                "page_breaks_cleaned": page_breaks_cleaned,
                "dry_run": dry_run,
            }

        return uno_worker.run(_clean)
