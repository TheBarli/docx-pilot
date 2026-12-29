"""Live Microsoft Word COM header, footer, and page numbering mixin."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Literal, Optional, Union

from docx_pilot.live.undo import live_call
from docx_pilot.live.worker import com_worker

WD_HEADER_FOOTER_PRIMARY = 1
WD_FIELD_PAGE = 33
WD_FIELD_NUM_PAGES = 26


class HeaderFooterTools:
    """Mixin providing set_header_footer for LiveWordEngine."""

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
        """Configure headers, footers, LinkToPrevious, and PAGE/NUMPAGES fields via Word COM."""
        def _apply() -> Dict[str, Any]:
            path = Path(file_path)
            sec_count = int(doc.Sections.Count)
            if section_index is not None:
                if section_index < 0 or section_index >= sec_count:
                    raise IndexError(
                        f"section_index {section_index} is out of range. Document has {sec_count} sections."
                    )
                target_indices = [section_index]
            else:
                target_indices = list(range(sec_count))

            align_map = {"bottom_center": 1, "bottom_right": 2, "top_right": 2}
            with live_call(doc, "set_header_footer", f"{len(target_indices)} sections"):
                for s_idx in target_indices:
                    sec = doc.Sections.Item(s_idx + 1)
                    if different_first_page is not None:
                        sec.PageSetup.DifferentFirstPageHeaderFooter = -1 if different_first_page else 0

                    hdr = sec.Headers.Item(WD_HEADER_FOOTER_PRIMARY)
                    ftr = sec.Footers.Item(WD_HEADER_FOOTER_PRIMARY)

                    if link_to_previous is not None:
                        if header_text is not None or page_numbers == "top_right":
                            hdr.LinkToPrevious = bool(link_to_previous)
                        if footer_text is not None or page_numbers in ("bottom_center", "bottom_right"):
                            ftr.LinkToPrevious = bool(link_to_previous)
                    elif s_idx > 0:
                        if header_text is not None or page_numbers == "top_right":
                            hdr.LinkToPrevious = False
                        if footer_text is not None or page_numbers in ("bottom_center", "bottom_right"):
                            ftr.LinkToPrevious = False

                    if header_text is not None:
                        hdr.Range.Text = header_text
                    if footer_text is not None:
                        ftr.Range.Text = footer_text

                    if page_numbers and page_numbers != "none":
                        target_hf = hdr if page_numbers == "top_right" else ftr
                        base_text = (header_text if page_numbers == "top_right" else footer_text)
                        rng = target_hf.Range
                        if base_text:
                            rng.Collapse(0)  # wdCollapseEnd
                            rng.InsertParagraphAfter()
                            rng.Collapse(0)
                        else:
                            rng.Text = ""
                            rng.Collapse(1)
                        try:
                            rng.ParagraphFormat.Alignment = align_map[page_numbers]
                        except Exception:
                            pass
                        doc.Fields.Add(Range=rng, Type=WD_FIELD_PAGE)
                        if include_total_pages:
                            end_rng = target_hf.Range
                            end_rng.Collapse(0)
                            end_rng.Text = " / "
                            end_rng.Collapse(0)
                            doc.Fields.Add(Range=end_rng, Type=WD_FIELD_NUM_PAGES)

            return {
                "status": "success",
                "file_path": str(path),
                "sections_updated": target_indices,
                "total_sections": sec_count,
            }

        return com_worker.run(_apply)
