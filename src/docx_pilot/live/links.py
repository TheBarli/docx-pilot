"""Hyperlink insertion helper for Live Microsoft Word COM."""

from __future__ import annotations

from typing import Any, Optional

from docx_pilot.core.links import parse_inline_links


def populate_word_paragraph_text(
    doc: Any,
    para_obj: Any,
    text: str,
    *,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
) -> None:
    """Populate a Word COM paragraph with plain text and native ``Hyperlinks.Add`` links."""
    segments = parse_inline_links(text)
    rng = para_obj.Range
    if rng.End > rng.Start:
        rng.End = rng.End - 1
    rng.Text = ""
    if not segments:
        return

    for seg_text, url in segments:
        insert_pos = para_obj.Range.End - 1
        seg_rng = doc.Range(insert_pos, insert_pos)
        seg_rng.Text = seg_text
        seg_end = para_obj.Range.End - 1
        seg_rng = doc.Range(insert_pos, seg_end)
        if url:
            hl = doc.Hyperlinks.Add(Anchor=seg_rng, Address=url, TextToDisplay=seg_text)
            fmt_rng = hl.Range
        else:
            fmt_rng = seg_rng
        if bold is not None or italic is not None:
            if bold is not None:
                fmt_rng.Font.Bold = bool(bold)
            if italic is not None:
                fmt_rng.Font.Italic = bool(italic)
