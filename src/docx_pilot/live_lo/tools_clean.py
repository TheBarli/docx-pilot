"""LibreOffice PyUNO structure hygiene mixin."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Union

from docx_pilot.live_lo.indexer import _build_visible_map
from docx_pilot.live_lo.links import normalize_uno_text_keep_links
from docx_pilot.live_lo.undo import live_call
from docx_pilot.live_lo.worker import uno_worker


class CleanTools:
    """Mixin providing clean_structure for LiveLibreOfficeEngine."""

    @staticmethod
    def clean_structure(
        doc: Any,
        file_path: Union[str, Path],
        remove_empty_paragraphs: bool = True,
        remove_empty_tables: bool = True,
        extract_single_image_tables: bool = False,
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
                        normalize_uno_text_keep_links(text_obj)
                        for tbl in _build_visible_map(doc)["tables"]:
                            for cname in tbl.getCellNames():
                                normalize_uno_text_keep_links(tbl.getCellByName(cname).getText())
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
