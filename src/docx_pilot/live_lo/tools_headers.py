"""Live LibreOffice PyUNO header, footer, and page numbering mixin.

Note: LibreOffice Writer attaches headers/footers to Page Styles rather than Word sections.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

from docx_pilot.live_lo.undo import live_call
from docx_pilot.live_lo.worker import uno_worker


def _append_uno_page_fields(doc: Any, text_obj: Any, include_total: bool, align_enum: Any) -> None:
    cur = text_obj.createTextCursor()
    cur.gotoEnd(False)
    if text_obj.getString():
        text_obj.insertControlCharacter(cur, 0, False)  # PARAGRAPH_BREAK
    try:
        cur.setPropertyValue("ParaAdjust", align_enum)
    except Exception:
        pass
    pn_field = doc.createInstance("com.sun.star.text.textfield.PageNumber")
    try:
        pn_field.setPropertyValue("NumberingType", 4)  # ARABIC
        pn_field.setPropertyValue("SubType", 1)        # CURRENT
    except Exception:
        pass
    text_obj.insertTextContent(cur, pn_field, False)
    if include_total:
        text_obj.insertString(cur, " / ", False)
        pc_field = doc.createInstance("com.sun.star.text.textfield.PageCount")
        try:
            pc_field.setPropertyValue("NumberingType", 4)
        except Exception:
            pass
        text_obj.insertTextContent(cur, pc_field, False)


class HeaderFooterTools:
    """Mixin providing set_header_footer for LiveLibreOfficeEngine."""

    @staticmethod
    def set_header_footer(
        doc: Any,
        file_path: Union[str, Path],
        header_text: Optional[str] = None,
        footer_text: Optional[str] = None,
        page_numbers: Optional[Literal["none", "bottom_center", "bottom_right", "top_right"]] = None,
        include_total_pages: bool = False,
        different_first_page: Optional[bool] = None,
        section_index: Optional[int] = None,
        link_to_previous: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """Configure active LibreOffice PageStyle headers, footers, and PAGE/NUMPAGES fields."""
        def _apply() -> Dict[str, Any]:
            from com.sun.star.style.ParagraphAdjust import CENTER, RIGHT  # type: ignore

            path = Path(file_path)
            pg_styles = doc.getStyleFamilies().getByName("PageStyles")
            in_use: List[str] = []
            for name in pg_styles.getElementNames():
                st = pg_styles.getByName(name)
                try:
                    if st.isInUse():
                        in_use.append(name)
                except Exception:
                    continue
            if not in_use:
                in_use = ["Standard"]

            if section_index is not None:
                if len(in_use) == 1 and section_index > 0:
                    raise ValueError(
                        "LibreOffice attaches headers/footers to Page Styles rather than Word sections. "
                        f"Only one PageStyle ({in_use[0]!r}) is active; cannot target section_index={section_index}. "
                        "Use section_index=None or run in headless mode for per-section headers/footers."
                    )
                if section_index < 0 or section_index >= len(in_use):
                    raise IndexError(f"section_index {section_index} is out of range for active PageStyles ({len(in_use)}).")
                target_styles = [in_use[section_index]]
            else:
                target_styles = in_use

            align_map = {"bottom_center": CENTER, "bottom_right": RIGHT, "top_right": RIGHT}
            with live_call(doc, "set_header_footer", f"styles={target_styles}"):
                for st_name in target_styles:
                    st = pg_styles.getByName(st_name)
                    if different_first_page is not None:
                        try:
                            st.setPropertyValue("FirstIsShared", not bool(different_first_page))
                        except Exception:
                            pass

                    if header_text is not None or page_numbers == "top_right":
                        st.setPropertyValue("HeaderIsOn", True)
                        h_txt = st.getPropertyValue("HeaderText")
                        if header_text is not None:
                            h_txt.setString(header_text)
                        if page_numbers == "top_right":
                            _append_uno_page_fields(doc, h_txt, include_total_pages, align_map["top_right"])

                    if footer_text is not None or page_numbers in ("bottom_center", "bottom_right"):
                        st.setPropertyValue("FooterIsOn", True)
                        f_txt = st.getPropertyValue("FooterText")
                        if footer_text is not None:
                            f_txt.setString(footer_text)
                        if page_numbers in ("bottom_center", "bottom_right"):
                            _append_uno_page_fields(doc, f_txt, include_total_pages, align_map[page_numbers])

            return {
                "status": "success",
                "file_path": str(path),
                "page_styles_updated": target_styles,
                "total_page_styles": len(in_use),
            }

        return uno_worker.run(_apply)
