"""Edit and mutation tools for Live LibreOffice UNO backend."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

from docx_pilot.core.links import has_inline_links
from docx_pilot.live_lo.indexer import _get_local_outline, _get_para_entry
from docx_pilot.live_lo.links import populate_uno_paragraph_text
from docx_pilot.live_lo.tools_compose import (
    PARAGRAPH_BREAK,
    apply_char_formatting as _apply_char_formatting,
    populate_uno_table as _populate_uno_table,
    set_cursor_style as _set_cursor_style,
)
from docx_pilot.live_lo.tools_media import apply_uno_image_mutation
from docx_pilot.live_lo.undo import live_call
from docx_pilot.live_lo.worker import uno_worker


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
