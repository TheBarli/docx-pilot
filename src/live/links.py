"""Hyperlink insertion helper for Live Microsoft Word COM."""

from __future__ import annotations

from typing import Any, Optional

from src.core.links import parse_inline_links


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

    pos = rng.Start
    for seg_text, url in segments:
        seg_rng = doc.Range(pos, pos)
        if url:
            doc.Hyperlinks.Add(Anchor=seg_rng, Address=url, TextToDisplay=seg_text)
        else:
            seg_rng.Text = seg_text
        seg_end = pos + len(seg_text)
        if bold is not None or italic is not None:
            fmt_rng = doc.Range(pos, seg_end)
            if bold is not None:
                fmt_rng.Font.Bold = bool(bold)
            if italic is not None:
                fmt_rng.Font.Italic = bool(italic)
        pos = seg_end
