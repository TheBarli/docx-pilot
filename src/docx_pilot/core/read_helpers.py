"""Shared pagination and search formatting helpers for read_document across backends."""

from __future__ import annotations

from typing import List, Optional, Sequence, Tuple


def resolve_slice_bounds(
    total_paragraphs: int,
    start_index: Optional[int],
    end_index: Optional[int],
) -> Tuple[int, int, bool]:
    """Validate and resolve inclusive 0-based paragraph slice bounds."""
    if start_index is not None and start_index < 0:
        raise ValueError("start_index must be >= 0")
    if end_index is not None and end_index < 0:
        raise ValueError("end_index must be >= 0")
    if start_index is not None and end_index is not None and start_index > end_index:
        raise ValueError(f"start_index ({start_index}) cannot exceed end_index ({end_index})")

    if total_paragraphs == 0:
        if start_index is not None and start_index > 0:
            raise IndexError(f"start_index {start_index} is out of range for empty document")
        return 0, -1, False

    s = 0 if start_index is None else start_index
    if s >= total_paragraphs:
        raise IndexError(
            f"start_index {s} is out of range. Document has {total_paragraphs} paragraphs (0 to {total_paragraphs - 1})."
        )
    e = total_paragraphs - 1 if end_index is None else min(end_index, total_paragraphs - 1)
    has_more = (e + 1) < total_paragraphs
    return s, e, has_more


def slice_elements_by_paragraph_range(
    elements: Sequence[Tuple[str, int]],
    total_paragraphs: int,
    start_index: Optional[int],
    end_index: Optional[int],
) -> Tuple[List[Tuple[str, int]], int, int, bool]:
    """Slice ``(kind, idx)`` elements keeping tables tied to the preceding paragraph inside ``[s, e]``."""
    s, e, has_more = resolve_slice_bounds(total_paragraphs, start_index, end_index)
    if start_index is None and end_index is None:
        return list(elements), s, e, False

    selected: List[Tuple[str, int]] = []
    last_p: Optional[int] = None
    for kind, idx in elements:
        if kind == "p":
            last_p = idx
            if s <= idx <= e:
                selected.append((kind, idx))
        else:
            if (last_p is None and s == 0) or (last_p is not None and s <= last_p <= e):
                selected.append((kind, idx))
    return selected, s, e, has_more


def format_full_header(
    doc_name: str,
    total_paragraphs: int,
    start_idx: int,
    end_idx: int,
    has_more: bool,
    paginated: bool,
) -> List[str]:
    """Build Markdown header lines for ``read_document(mode='full')``."""
    if not paginated:
        return [f"# Document Content: {doc_name}", ""]
    range_str = f"[p:{start_idx}] to [p:{end_idx}]" if end_idx >= start_idx else "empty"
    lines = [
        f"# Document Content: {doc_name}",
        f"- **Total Paragraphs**: {total_paragraphs}",
        f"- **Showing**: {range_str}",
        f"- **Has More**: {'true (next start_index=' + str(end_idx + 1) + ')' if has_more else 'false'}",
        "",
    ]
    return lines


def format_search_results(
    doc_name: str,
    matches: Sequence[Tuple[int, str, str]],
    query: str,
    total_paragraphs: int,
) -> str:
    """Format paragraph search hits as concise Markdown."""
    lines = [
        f"# Search Results: {doc_name}",
        f"- **Query**: \"{query}\"",
        f"- **Matches**: {len(matches)} (scanned {total_paragraphs} paragraphs)",
        "",
    ]
    if not matches:
        lines.append("_No matching paragraphs found._")
        return "\n".join(lines)
    for p_idx, style_name, text in matches:
        snippet = (text[:160] + "...") if len(text) > 160 else text
        lines.append(f"- `[p:{p_idx}]` ({style_name}): {snippet}")
    return "\n".join(lines)
