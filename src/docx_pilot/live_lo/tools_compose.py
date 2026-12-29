"""Batch composition and formatting helpers for Live LibreOffice Writer PyUNO."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional, Union

from docx_pilot.core.links import has_inline_links
from docx_pilot.live_lo.indexer import _build_visible_map, resolve_lo_style_name
from docx_pilot.live_lo.links import populate_uno_paragraph_text
from docx_pilot.live_lo.tools_media import insert_uno_image_at_cursor
from docx_pilot.live_lo.undo import live_call
from docx_pilot.live_lo.worker import uno_worker

PARAGRAPH_BREAK = 0  # com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK


def apply_char_formatting(cursor: Any, bold: Optional[bool] = None, italic: Optional[bool] = None) -> None:
    """Apply bold/italic UNO character weights/posture on a text cursor."""
    if bold is not None:
        try:
            from com.sun.star.awt.FontWeight import BOLD, NORMAL  # type: ignore
            cursor.setPropertyValue("CharWeight", BOLD if bold else NORMAL)
        except Exception:
            cursor.setPropertyValue("CharWeight", 150.0 if bold else 100.0)
    if italic is not None:
        try:
            from com.sun.star.awt.FontSlant import ITALIC, NONE  # type: ignore
            cursor.setPropertyValue("CharPosture", ITALIC if italic else NONE)
        except Exception:
            cursor.setPropertyValue("CharPosture", 2 if italic else 0)


def set_cursor_style(doc: Any, cursor: Any, style_name: str) -> None:
    """Assign paragraph style name safely on a UNO cursor."""
    resolved = resolve_lo_style_name(doc, style_name)
    try:
        cursor.setPropertyValue("ParaStyleName", resolved)
    except Exception:
        pass


def populate_uno_table(
    doc: Any,
    cursor: Any,
    content: Dict[str, Any],
    *,
    after_element: Any = None,
) -> Any:
    """Create and insert a UNO TextTable at ``cursor`` or directly after ``after_element``."""
    headers = content.get("headers", []) or []
    rows = content.get("rows", []) or []
    num_rows = max(1, len(rows) + (1 if headers else 0))
    num_cols = max(1, len(headers) if headers else (len(rows[0]) if rows else 1))

    tbl = doc.createInstance("com.sun.star.text.TextTable")
    tbl.initialize(num_rows, num_cols)
    if after_element is not None:
        doc.getText().insertTextContentAfter(tbl, after_element)
    else:
        doc.getText().insertTextContent(cursor, tbl, False)

    curr_r = 0
    if headers:
        for c_i, h in enumerate(headers):
            if c_i < num_cols:
                cell = tbl.getCellByPosition(c_i, 0)
                cell.setString(str(h))
                cell_cur = cell.getText().createTextCursor()
                cell_cur.gotoStart(False)
                cell_cur.gotoEnd(True)
                apply_char_formatting(cell_cur, bold=True)
        curr_r = 1

    for r_vals in rows:
        if curr_r >= num_rows:
            break
        for c_i, val in enumerate(r_vals):
            if c_i < num_cols:
                tbl.getCellByPosition(c_i, curr_r).setString(str(val))
        curr_r += 1

    return tbl


class ComposeTools:
    """Mixin providing compose_document for LiveLibreOfficeEngine."""

    @staticmethod
    def compose_document(
        doc: Any,
        file_path: Union[str, Path],
        actions: List[Dict[str, Any]],
        create_if_missing: bool = True,
    ) -> Dict[str, Any]:
        """Append a batch of formatted elements to the active LibreOffice document."""
        def _compose() -> Dict[str, Any]:
            path = Path(file_path)
            executed: List[str] = []
            text_obj = doc.getText()

            with live_call(doc, "compose_document", f"{len(actions)} actions"):
                vmap = _build_visible_map(doc)
                reuse_initial_empty = (
                    len(vmap["paragraphs"]) == 1
                    and len(vmap["tables"]) == 0
                    and vmap["paragraphs"][0]["text"] == ""
                )
                last_el = None
                if vmap["elements"]:
                    last_kind, last_idx = vmap["elements"][-1]
                    last_el = (
                        vmap["paragraphs"][last_idx]["para"]
                        if last_kind == "p"
                        else vmap["tables"][last_idx]
                    )

                def _last_body_element() -> Any:
                    enum = text_obj.createEnumeration()
                    el = None
                    while enum.hasMoreElements():
                        el = enum.nextElement()
                    return el

                def _append_paragraph() -> Any:
                    nonlocal last_el, reuse_initial_empty
                    if reuse_initial_empty:
                        reuse_initial_empty = False
                        p_obj = vmap["paragraphs"][0]["para"]
                        last_el = p_obj
                        return p_obj
                    if last_el is not None and hasattr(last_el, "supportsService") and last_el.supportsService("com.sun.star.text.TextTable"):
                        text_obj.insertTextContentAfter(doc.createInstance("com.sun.star.text.Paragraph"), last_el)
                        p_obj = _last_body_element()
                    elif last_el is not None:
                        end_cur = text_obj.createTextCursorByRange(last_el.getEnd())
                        text_obj.insertControlCharacter(end_cur, PARAGRAPH_BREAK, False)
                        p_obj = _last_body_element()
                    else:
                        end_cur = text_obj.createTextCursor()
                        end_cur.gotoEnd(False)
                        text_obj.insertControlCharacter(end_cur, PARAGRAPH_BREAK, False)
                        p_obj = _last_body_element()
                    last_el = p_obj
                    return p_obj

                for idx, act in enumerate(actions):
                    act_type = str(act.get("type", "")).lower()

                    if act_type in ("heading", "paragraph", "list_item", "hyperlink"):
                        if act_type == "heading":
                            text, level = str(act.get("text", "")), int(act.get("level", 1))
                            style, label = f"Heading {level}", f"#{idx} Added Heading (level {level}): \"{text[:40]}\""
                        elif act_type == "hyperlink":
                            text = f"[{act.get('text', act.get('url', ''))}]({act['url']})"
                            style, label = str(act.get("style", "Normal")), f"#{idx} Added Hyperlink: \"{str(act.get('text', ''))[:40]}\""
                        else:
                            text = str(act.get("text", ""))
                            style = str(act.get("style", "List Bullet" if act_type == "list_item" else "Normal"))
                            label = f"#{idx} Added Paragraph: \"{text[:40]}\""
                        target_el = _append_paragraph()
                        if has_inline_links(text):
                            populate_uno_paragraph_text(text_obj, target_el, text, bold=act.get("bold"), italic=act.get("italic"), apply_char_formatting=apply_char_formatting)
                        else:
                            target_el.setString(text)
                            if act.get("bold") is not None or act.get("italic") is not None:
                                apply_char_formatting(target_el, bold=act.get("bold"), italic=act.get("italic"))
                        set_cursor_style(doc, target_el, style)
                        executed.append(label)

                    elif act_type == "table":
                        if reuse_initial_empty:
                            first_p = vmap["paragraphs"][0]["para"]
                            tbl = populate_uno_table(doc, first_p.getStart(), act)
                            reuse_initial_empty = False
                            last_el = tbl
                        elif last_el is not None:
                            tbl = populate_uno_table(doc, None, act, after_element=last_el)
                            last_el = tbl
                        else:
                            end_cur = text_obj.createTextCursor()
                            end_cur.gotoEnd(False)
                            tbl = populate_uno_table(doc, end_cur, act)
                            last_el = tbl
                        headers = act.get("headers", []) or []
                        rows = act.get("rows", []) or []
                        num_rows = max(1, len(rows) + (1 if headers else 0))
                        num_cols = max(1, len(headers) if headers else (len(rows[0]) if rows else 1))
                        executed.append(f"#{idx} Added Table ({num_rows}x{num_cols})")

                    elif act_type == "image":
                        img_path = act.get("image_path") or act.get("path")
                        if not img_path:
                            raise ValueError(f"Image action at index {idx} requires 'image_path'")
                        target_el = _append_paragraph()
                        target_el.setString("")
                        insert_uno_image_at_cursor(
                            doc,
                            text_obj,
                            target_el,
                            img_path,
                            width_inches=act.get("width_inches", 6.0),
                            align=act.get("align", "center"),
                        )
                        executed.append(f"#{idx} Added Image: {Path(img_path).name}")

                    elif act_type == "page_break":
                        target_el = _append_paragraph()
                        try:
                            from com.sun.star.style.BreakType import PAGE_BEFORE  # type: ignore
                            target_el.setPropertyValue("BreakType", PAGE_BEFORE)
                        except Exception:
                            target_el.setPropertyValue("BreakType", 4)
                        executed.append(f"#{idx} Added Page Break")

                    else:
                        raise ValueError(f"Unknown action type '{act_type}' at index {idx}")

            after_map = _build_visible_map(doc)
            return {
                "status": "success",
                "file_path": str(path),
                "total_actions": len(actions),
                "actions_executed": executed,
                "paragraphs_count": len(after_map["paragraphs"]),
                "tables_count": len(after_map["tables"]),
            }

        return uno_worker.run(_compose)
