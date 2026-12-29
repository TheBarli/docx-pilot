"""Page layout and style updating mixin for LibreOffice Writer PyUNO."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

from docx_pilot.live_lo.indexer import resolve_lo_style_name
from docx_pilot.live_lo.undo import live_call
from docx_pilot.live_lo.worker import uno_worker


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


def _cm_to_100mm(cm: float) -> int:
    """Convert centimeters to 1/100 mm UNO units."""
    return int(round(float(cm) * 1000.0))


def _pt_to_100mm(pt: float) -> int:
    """Convert typographic points to 1/100 mm UNO units."""
    return int(round(float(pt) * 2540.0 / 72.0))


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
