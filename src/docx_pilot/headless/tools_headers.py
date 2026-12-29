"""Headless header, footer, and dynamic PAGE/NUMPAGES field mixin for DocxEngine."""

from __future__ import annotations

from typing import Any, Dict, Literal, Optional

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_pilot.headless.xml_helpers import get_or_create_document


def _append_ooxml_field(paragraph: Any, field_name: str) -> None:
    """Append a real OOXML field (e.g. ``PAGE`` or ``NUMPAGES``) to ``paragraph``."""
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), f" {field_name} ")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    paragraph._p.append(fld)


def _populate_page_number(paragraph: Any, include_total: bool, alignment: WD_ALIGN_PARAGRAPH) -> None:
    paragraph.alignment = alignment
    _append_ooxml_field(paragraph, "PAGE")
    if include_total:
        paragraph.add_run(" / ")
        _append_ooxml_field(paragraph, "NUMPAGES")


class HeaderFooterTools:
    """Mixin providing set_header_footer for DocxEngine."""

    @staticmethod
    def set_header_footer(
        file_path: str,
        header_text: Optional[str] = None,
        footer_text: Optional[str] = None,
        page_numbers: Optional[Literal["none", "bottom_center", "bottom_right", "top_right"]] = None,
        include_total_pages: bool = False,
        different_first_page: Optional[bool] = None,
        section_index: Optional[int] = None,
        link_to_previous: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """Configure headers, footers, and dynamic PAGE/NUMPAGES fields on headless .docx sections."""
        doc, path = get_or_create_document(file_path, create_if_missing=False)
        sections = doc.sections
        if section_index is not None:
            if section_index < 0 or section_index >= len(sections):
                raise IndexError(
                    f"section_index {section_index} is out of range. Document has {len(sections)} sections."
                )
            targets = [(section_index, sections[section_index])]
        else:
            targets = list(enumerate(sections))

        updated_sections = []
        pn_align_map = {
            "bottom_center": WD_ALIGN_PARAGRAPH.CENTER,
            "bottom_right": WD_ALIGN_PARAGRAPH.RIGHT,
            "top_right": WD_ALIGN_PARAGRAPH.RIGHT,
        }

        for s_idx, sec in targets:
            if different_first_page is not None:
                sec.different_first_page_header_footer = bool(different_first_page)

            if header_text is not None or page_numbers == "top_right" or link_to_previous is not None:
                if link_to_previous is not None:
                    sec.header.is_linked_to_previous = bool(link_to_previous)
                elif s_idx > 0 and (header_text is not None or page_numbers == "top_right"):
                    sec.header.is_linked_to_previous = False

            if footer_text is not None or page_numbers in ("bottom_center", "bottom_right") or link_to_previous is not None:
                if link_to_previous is not None:
                    sec.footer.is_linked_to_previous = bool(link_to_previous)
                elif s_idx > 0 and (footer_text is not None or page_numbers in ("bottom_center", "bottom_right")):
                    sec.footer.is_linked_to_previous = False

            if header_text is not None:
                hp = sec.header.paragraphs[0]
                hp.text = header_text
            if footer_text is not None:
                fp = sec.footer.paragraphs[0]
                fp.text = footer_text

            if page_numbers and page_numbers != "none":
                align = pn_align_map[page_numbers]
                if page_numbers == "top_right":
                    p_target = sec.header.paragraphs[0]
                    if p_target.text:
                        p_target = sec.header.add_paragraph()
                    _populate_page_number(p_target, include_total_pages, align)
                else:
                    p_target = sec.footer.paragraphs[0]
                    if p_target.text:
                        p_target = sec.footer.add_paragraph()
                    _populate_page_number(p_target, include_total_pages, align)
            updated_sections.append(s_idx)

        doc.save(str(path))
        return {
            "status": "success",
            "file_path": str(path),
            "sections_updated": updated_sections,
            "total_sections": len(sections),
        }
