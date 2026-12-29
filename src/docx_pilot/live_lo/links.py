"""Hyperlink insertion helper for Live LibreOffice Writer PyUNO."""

from __future__ import annotations

from typing import Any, Callable, Optional

from docx_pilot.core.links import parse_inline_links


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


def normalize_uno_text_keep_links(container: Any) -> None:
    """Set text color to black inside a UNO text container while preserving hyperlink colors."""
    saved_links = []
    try:
        pe_l = container.createEnumeration()
        while pe_l.hasMoreElements():
            el_l = pe_l.nextElement()
            if not el_l.supportsService("com.sun.star.text.Paragraph"):
                continue
            te = el_l.createEnumeration()
            while te.hasMoreElements():
                pt = te.nextElement()
                try:
                    hl_url = pt.getPropertyValue("HyperLinkURL")
                except Exception:
                    hl_url = ""
                if hl_url:
                    try:
                        orig_c = pt.getPropertyValue("CharColor")
                    except Exception:
                        orig_c = None
                    saved_links.append((container.createTextCursorByRange(pt), orig_c))
    except Exception:
        pass

    cur = container.createTextCursor()
    cur.gotoStart(False)
    cur.gotoEnd(True)
    cur.setPropertyValue("CharColor", 0x000000)

    for hl_cur, orig_c in saved_links:
        try:
            if isinstance(orig_c, int) and orig_c >= 0:
                hl_cur.setPropertyValue("CharColor", orig_c)
            else:
                hl_cur.setPropertyToDefault("CharColor")
        except Exception:
            try:
                hl_cur.setPropertyValue("CharColor", 0x0563C1)
            except Exception:
                pass
