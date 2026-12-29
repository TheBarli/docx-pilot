"""Edit and mutation tools for Live LibreOffice UNO backend."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

from src.core.exceptions import LiveWordError
from src.core.links import has_inline_links
from src.live_lo.indexer import _build_visible_map, _get_local_outline, _get_para_entry, resolve_lo_style_name
from src.live_lo.links import populate_uno_paragraph_text
from src.live_lo.tools_media import apply_uno_image_mutation, insert_uno_image_at_cursor
from src.live_lo.undo import live_call
from src.live_lo.worker import uno_worker

PARAGRAPH_BREAK = 0  # com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK


def _apply_char_formatting(cursor: Any, bold: Optional[bool] = None, italic: Optional[bool] = None) -> None:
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


def _set_cursor_style(doc: Any, cursor: Any, style_name: str) -> None:
    """Assign paragraph style name safely on a UNO cursor."""
    resolved = resolve_lo_style_name(doc, style_name)
    try:
        cursor.setPropertyValue("ParaStyleName", resolved)
    except Exception:
        pass


def _populate_uno_table(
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
                _apply_char_formatting(cell_cur, bold=True)
        curr_r = 1

    for r_vals in rows:
        if curr_r >= num_rows:
            break
        for c_i, val in enumerate(r_vals):
            if c_i < num_cols:
                tbl.getCellByPosition(c_i, curr_r).setString(str(val))
        curr_r += 1

    return tbl


def _is_range_in_deleted_redline(range_obj: Any) -> bool:
    """Check whether a UNO text range lies inside a Delete redline."""
    try:
        enum = range_obj.createEnumeration()
        while enum.hasMoreElements():
            el = enum.nextElement()
            if not hasattr(el, "createEnumeration"):
                continue
            pe = el.createEnumeration()
            depth = 0
            while pe.hasMoreElements():
                pt = pe.nextElement()
                if getattr(pt, "TextPortionType", None) == "Redline" and getattr(pt, "RedlineType", None) == "Delete":
                    depth += 1 if getattr(pt, "IsStart", False) else -1
            if depth > 0:
                return True
    except Exception:
        pass
    return False


def _iter_header_footer_texts(doc: Any) -> List[Any]:
    """Collect active header and footer Text objects from document PageStyles."""
    texts: List[Any] = []
    try:
        pg_styles = doc.getStyleFamilies().getByName("PageStyles")
        for name in pg_styles.getElementNames():
            st = pg_styles.getByName(name)
            try:
                if not st.isInUse():
                    continue
            except Exception:
                pass
            if getattr(st, "HeaderIsOn", False):
                for attr in ("HeaderText", "HeaderTextLeft", "HeaderTextRight", "HeaderTextFirst"):
                    t = getattr(st, attr, None)
                    if t is not None:
                        texts.append(t)
            if getattr(st, "FooterIsOn", False):
                for attr in ("FooterText", "FooterTextLeft", "FooterTextRight", "FooterTextFirst"):
                    t = getattr(st, attr, None)
                    if t is not None:
                        texts.append(t)
    except Exception:
        pass
    return texts


class EditTools:
    """Edit and mutation mixin for LiveLibreOfficeEngine."""

    @staticmethod
    def mutate_element(
        doc: Any,
        file_path: Union[str, Path],
        target_index: int,
        action: Literal["insert_before", "insert_after", "delete", "replace"],
        content: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """Perform surgical UNO mutation at target 0-based paragraph index with Track Changes."""
        def _mutate() -> Dict[str, Any]:
            vmap, entry = _get_para_entry(doc, target_index)
            paragraphs = vmap["paragraphs"]
            p = entry["para"]
            text_obj = doc.getText()
            path = Path(file_path)

            with live_call(doc, "mutate_element", f"[p:{target_index}] {action}", track=True):
                if action == "delete":
                    elements = vmap["elements"]
                    pos_in_elements = next(
                        (i for i, (k, idx_val) in enumerate(elements) if k == "p" and idx_val == target_index),
                        None,
                    )
                    next_is_para = (
                        pos_in_elements is not None
                        and pos_in_elements + 1 < len(elements)
                        and elements[pos_in_elements + 1][0] == "p"
                    )
                    prev_is_para = (
                        pos_in_elements is not None
                        and pos_in_elements > 0
                        and elements[pos_in_elements - 1][0] == "p"
                    )

                    if next_is_para:
                        next_p = paragraphs[target_index + 1]["para"]
                        cur = text_obj.createTextCursorByRange(p.getStart())
                        cur.gotoRange(next_p.getStart(), True)
                        cur.setString("")
                    elif prev_is_para:
                        prev_p = paragraphs[target_index - 1]["para"]
                        cur = text_obj.createTextCursorByRange(prev_p.getEnd())
                        cur.gotoRange(p.getEnd(), True)
                        cur.setString("")
                    elif len(paragraphs) > 1 or len(vmap["tables"]) > 0:
                        p.dispose()
                    else:
                        cur = text_obj.createTextCursorByRange(p.getStart())
                        cur.gotoRange(p.getEnd(), True)
                        cur.setString("")

                    fresh_outline = _get_local_outline(doc, min(target_index, max(0, len(paragraphs) - 2)))
                    return {
                        "status": "success",
                        "action": "delete",
                        "target_index": target_index,
                        "file_path": str(path),
                        "local_outline": fresh_outline,
                    }

                if action == "replace":
                    c = content or {}
                    c_type = str(c.get("type", "paragraph")).lower()
                    if c_type == "image":
                        img_p = apply_uno_image_mutation(doc, text_obj, p, "replace", c)
                        return {"status": "success", "action": "replace", "target_index": target_index, "file_path": str(path), "image_path": str(img_p), "local_outline": _get_local_outline(doc, target_index)}
                    new_text = f"[{c.get('text', c.get('url', ''))}]({c['url']})" if c_type == "hyperlink" else str(c.get("text", ""))
                    if has_inline_links(new_text):
                        populate_uno_paragraph_text(text_obj, p, new_text, bold=c.get("bold"), italic=c.get("italic"), apply_char_formatting=_apply_char_formatting)
                        if "style" in c:
                            _set_cursor_style(doc, p, str(c["style"]))
                    else:
                        cur = text_obj.createTextCursorByRange(p.getStart())
                        cur.gotoRange(p.getEnd(), True)
                        cur.setString(new_text)
                        if "style" in c:
                            _set_cursor_style(doc, cur, str(c["style"]))
                        if c.get("bold") is not None or c.get("italic") is not None:
                            _apply_char_formatting(cur, bold=c.get("bold"), italic=c.get("italic"))

                    fresh_outline = _get_local_outline(doc, target_index)
                    return {
                        "status": "success",
                        "action": "replace",
                        "target_index": target_index,
                        "file_path": str(path),
                        "updated_text": new_text,
                        "local_outline": fresh_outline,
                    }

                if action in ("insert_before", "insert_after"):
                    c = content or {}
                    c_type = str(c.get("type", "paragraph")).lower()

                    if c_type == "table":
                        if action == "insert_before":
                            cur = text_obj.createTextCursorByRange(p.getStart())
                        else:
                            cur = text_obj.createTextCursorByRange(p.getEnd())
                            text_obj.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
                        _populate_uno_table(doc, cur, c)
                    elif c_type == "image":
                        apply_uno_image_mutation(doc, text_obj, p, action, c)
                    else:
                        new_text = f"[{c.get('text', c.get('url', ''))}]({c['url']})" if c_type == "hyperlink" else str(c.get("text", ""))
                        if c_type == "heading":
                            style = f"Heading {int(c.get('level', 1))}"
                        else:
                            style = str(c.get("style", "List Bullet" if c_type == "list_item" else "Normal"))

                        if action == "insert_before":
                            cur = text_obj.createTextCursorByRange(p.getStart())
                            text_obj.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
                            cur = text_obj.createTextCursorByRange(p.getStart())
                            cur.goLeft(1, False)
                        else:
                            cur = text_obj.createTextCursorByRange(p.getEnd())
                            text_obj.insertControlCharacter(cur, PARAGRAPH_BREAK, False)

                        if has_inline_links(new_text):
                            populate_uno_paragraph_text(text_obj, cur, new_text, bold=c.get("bold"), italic=c.get("italic"), clear=False, apply_char_formatting=_apply_char_formatting)
                        else:
                            text_obj.insertString(cur, new_text, False)
                        fmt_cur = text_obj.createTextCursorByRange(cur)
                        fmt_cur.gotoStartOfParagraph(True)
                        _set_cursor_style(doc, fmt_cur, style)
                        if not has_inline_links(new_text) and (c.get("bold") is not None or c.get("italic") is not None):
                            _apply_char_formatting(fmt_cur, bold=c.get("bold"), italic=c.get("italic"))

                    fresh_outline = _get_local_outline(doc, target_index)
                    return {
                        "status": "success",
                        "action": action,
                        "target_index": target_index,
                        "file_path": str(path),
                        "local_outline": fresh_outline,
                    }

            raise ValueError(f"Unknown action: {action}")

        return uno_worker.run(_mutate)

    @staticmethod
    def find_and_replace(
        doc: Any,
        file_path: Union[str, Path],
        find_text: str,
        replace_text: str,
        match_case: bool = True,
        scope: Literal["all", "body", "tables", "headers_footers"] = "body",
    ) -> Dict[str, Any]:
        """Find and replace text across body, tables, or headers/footers with Track Changes."""
        if not find_text:
            raise ValueError("find_text cannot be empty.")
        if len(find_text) > 255:
            raise ValueError("find_text exceeds Word 255 character limit.")

        def _fnr() -> Dict[str, Any]:
            path = Path(file_path)
            count = 0
            with live_call(doc, "find_and_replace", f"'{find_text[:20]}'", track=True):
                sd = doc.createSearchDescriptor()
                sd.SearchString = find_text
                sd.SearchCaseSensitive = bool(match_case)

                if scope in ("all", "body", "tables"):
                    found_all = doc.findAll(sd)
                    matches: List[Any] = [found_all.getByIndex(i) for i in range(found_all.getCount())]

                    for m in matches:
                        if _is_range_in_deleted_redline(m):
                            continue
                        m_text_obj = m.getText()
                        impl_name = m_text_obj.getImplementationName() if hasattr(m_text_obj, "getImplementationName") else ""
                        in_cell = (impl_name == "SwXCell")
                        in_body = (impl_name == "SwXBodyText")
                        if scope == "tables" and not in_cell:
                            continue
                        if scope in ("all", "body") and not (in_body or in_cell):
                            continue
                        m.setString(replace_text)
                        count += 1

                if scope in ("all", "headers_footers"):
                    seen_texts = set()
                    for hf_text in _iter_header_footer_texts(doc):
                        tid = id(hf_text)
                        if tid in seen_texts:
                            continue
                        seen_texts.add(tid)
                        cur = hf_text.createTextCursor()
                        cur.gotoStart(False)
                        raw = hf_text.getString()
                        if not raw:
                            continue
                        if match_case:
                            occurrences = raw.count(find_text)
                            if occurrences:
                                hf_text.setString(raw.replace(find_text, replace_text))
                                count += occurrences
                        else:
                            import re
                            pattern = re.compile(re.escape(find_text), re.IGNORECASE)
                            new_raw, occurrences = pattern.subn(lambda _: replace_text, raw)
                            if occurrences:
                                hf_text.setString(new_raw)
                                count += occurrences

            return {
                "status": "success",
                "file_path": str(path),
                "matches_replaced": count,
                "find_text": find_text,
                "replace_text": replace_text,
            }

        return uno_worker.run(_fnr)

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
                            populate_uno_paragraph_text(text_obj, target_el, text, bold=act.get("bold"), italic=act.get("italic"), apply_char_formatting=_apply_char_formatting)
                        else:
                            target_el.setString(text)
                            if act.get("bold") is not None or act.get("italic") is not None:
                                _apply_char_formatting(target_el, bold=act.get("bold"), italic=act.get("italic"))
                        _set_cursor_style(doc, target_el, style)
                        executed.append(label)

                    elif act_type == "table":
                        if reuse_initial_empty:
                            first_p = vmap["paragraphs"][0]["para"]
                            tbl = _populate_uno_table(doc, first_p.getStart(), act)
                            reuse_initial_empty = False
                            last_el = tbl
                        elif last_el is not None:
                            tbl = _populate_uno_table(doc, None, act, after_element=last_el)
                            last_el = tbl
                        else:
                            end_cur = text_obj.createTextCursor()
                            end_cur.gotoEnd(False)
                            tbl = _populate_uno_table(doc, end_cur, act)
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
