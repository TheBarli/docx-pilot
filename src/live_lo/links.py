"""Hyperlink insertion helper for Live LibreOffice Writer PyUNO."""

from __future__ import annotations

from typing import Any, Callable, Optional

from src.core.links import parse_inline_links


def populate_uno_paragraph_text(
    text_obj: Any,
    para_el: Any,
    text: str,
    *,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    clear: bool = True,
    apply_char_formatting: Optional[Callable[..., None]] = None,
) -> None:
    """Populate a UNO paragraph or cursor with plain text and ``HyperLinkURL`` segments."""
    segments = parse_inline_links(text)
    if clear:
        para_el.setString("")
    if not segments:
        return

    cur = text_obj.createTextCursorByRange(para_el.getStart())
    for seg_text, url in segments:
        text_obj.insertString(cur, seg_text, False)
        seg_cur = text_obj.createTextCursorByRange(cur)
        seg_cur.goLeft(len(seg_text), True)
        if url:
            try:
                seg_cur.setPropertyValue("HyperLinkURL", url)
                seg_cur.setPropertyValue("CharColor", 0x0563C1)
                seg_cur.setPropertyValue("CharUnderline", 1)
            except Exception:
                pass
        if apply_char_formatting is not None and (bold is not None or italic is not None):
            apply_char_formatting(seg_cur, bold=bold, italic=italic)
