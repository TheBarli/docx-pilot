"""Shared inline Markdown hyperlink parser for all document backends."""

from __future__ import annotations

import re
from typing import List, Optional, Tuple

# Matches [label](http://...) or [label](https://...) only so literal brackets like
# [p:0] or [Tempel tangkapan layar] remain plain text.
_INLINE_LINK_RE = re.compile(r"\[([^\]\r\n]+)\]\((https?://[^\s\)]+)\)")


def has_inline_links(text: str) -> bool:
    """Return True if ``text`` contains at least one inline http(s) markdown link."""
    return bool(text and _INLINE_LINK_RE.search(text))


def parse_inline_links(text: str) -> List[Tuple[str, Optional[str]]]:
    """Split text into ``(segment_text, url_or_None)`` tuples preserving order."""
    if not text:
        return []

    segments: List[Tuple[str, Optional[str]]] = []
    pos = 0
    for match in _INLINE_LINK_RE.finditer(text):
        start, end = match.span()
        if start > pos:
            segments.append((text[pos:start], None))
        segments.append((match.group(1), match.group(2)))
        pos = end
    if pos < len(text):
        segments.append((text[pos:], None))
    return segments
