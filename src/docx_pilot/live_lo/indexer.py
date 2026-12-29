"""Paragraph index mapping, redline visibility filtering, and outline helpers for LibreOffice UNO."""

from __future__ import annotations

from typing import Any, Dict, List, Tuple

from docx_pilot.core.exceptions import ERROR_MESSAGES, LiveWordError


_DISPLAY_STYLE_MAP = {
    "Standard": "Normal",
    "List 1": "List Bullet",
}


def normalize_display_style(style_name: str) -> str:
    """Map LibreOffice internal style names back to DOCX display conventions."""
    if not style_name:
        return "Normal"
    return _DISPLAY_STYLE_MAP.get(style_name, style_name)


def resolve_lo_style_name(doc: Any, style_name: str) -> str:
    """Resolve a DOCX style name (e.g. 'Normal', 'List Bullet') to an existing Writer style."""
    try:
        pstyles = doc.getStyleFamilies().getByName("ParagraphStyles")
    except Exception:
        return style_name

    if pstyles.hasByName(style_name):
        return style_name

    candidates: List[str] = []
    if style_name == "Normal":
        candidates.extend(["Standard", "Default Paragraph Style"])
    elif style_name == "List Bullet":
        candidates.extend(["List 1", "List Paragraph", "List"])
    elif style_name == "List Number":
        candidates.extend(["Numbering 1", "List 1", "List Paragraph"])

    for cand in candidates:
        if pstyles.hasByName(cand):
            return cand

    # Fallback: match against DisplayName
    target_lower = style_name.lower()
    try:
        for name in pstyles.getElementNames():
            st = pstyles.getByName(name)
            disp = str(getattr(st, "DisplayName", "")).lower()
            if disp == target_lower or name.lower() == target_lower:
                return name
    except Exception:
        pass
    return style_name


def _scan_paragraph_visibility(para: Any, delete_depth: int) -> Tuple[str, bool, int]:
    """Scan TextPortions of a paragraph to strip tracked deletions and detect full deletion.

    Returns:
        (visible_text, is_fully_deleted, updated_delete_depth)
    """
    visible_parts: List[str] = []
    started_in_delete = delete_depth > 0
    saw_delete_start = False
    saw_visible_portion = False

    try:
        portions = para.createEnumeration()
        while portions.hasMoreElements():
            portion = portions.nextElement()
            ptype = getattr(portion, "TextPortionType", "Text")
            if ptype == "Redline":
                if getattr(portion, "RedlineType", None) == "Delete":
                    if getattr(portion, "IsStart", False):
                        delete_depth += 1
                        saw_delete_start = True
                    else:
                        delete_depth = max(0, delete_depth - 1)
                continue

            if ptype == "Text":
                txt = portion.getString()
                if delete_depth == 0:
                    visible_parts.append(txt)
                    if txt:
                        saw_visible_portion = True
    except Exception:
        txt = para.getString() if hasattr(para, "getString") else ""
        return txt, False, delete_depth

    visible_text = "".join(visible_parts)
    # A paragraph whose break is covered by an active Delete redline and has no remaining
    # visible text is treated as fully deleted (matches Word/headless [p:N] parity).
    is_fully_deleted = (
        not saw_visible_portion
        and visible_text == ""
        and delete_depth > 0
        and (started_in_delete or saw_delete_start)
    )
    return visible_text, is_fully_deleted, delete_depth


def _build_visible_map(doc: Any) -> Dict[str, Any]:
    """Enumerate body paragraphs and tables in document order, excluding tracked deletions."""
    text = doc.getText()
    enum = text.createEnumeration()

    has_redlines = False
    try:
        has_redlines = doc.getRedlines().getCount() > 0
    except Exception:
        has_redlines = True

    paragraphs: List[Dict[str, Any]] = []
    tables: List[Any] = []
    elements: List[Tuple[str, int]] = []
    delete_depth = 0

    while enum.hasMoreElements():
        el = enum.nextElement()
        try:
            if el.supportsService("com.sun.star.text.Paragraph"):
                if has_redlines:
                    visible_text, is_deleted, delete_depth = _scan_paragraph_visibility(el, delete_depth)
                    if is_deleted:
                        continue
                else:
                    visible_text = el.getString()

                try:
                    raw_style_val, outline_val = el.getPropertyValues(("ParaStyleName", "OutlineLevel"))
                    raw_style = str(raw_style_val or "Standard")
                    outline_level = int(outline_val or 0)
                except Exception:
                    raw_style = str(getattr(el, "ParaStyleName", "Standard") or "Standard")
                    outline_level = int(getattr(el, "OutlineLevel", 0) or 0)

                style_name = normalize_display_style(raw_style)
                is_heading = (
                    outline_level > 0
                    or style_name.lower().startswith("heading")
                    or style_name.lower() == "title"
                )
                p_idx = len(paragraphs)
                paragraphs.append(
                    {
                        "para": el,
                        "text": visible_text,
                        "style": style_name,
                        "raw_style": raw_style,
                        "outline_level": outline_level,
                        "is_heading": is_heading,
                    }
                )
                elements.append(("p", p_idx))
            elif el.supportsService("com.sun.star.text.TextTable"):
                t_idx = len(tables)
                tables.append(el)
                elements.append(("tbl", t_idx))
        except Exception:
            continue

    return {
        "paragraphs": paragraphs,
        "tables": tables,
        "elements": elements,
    }


def _get_para_entry(doc: Any, target_index: int) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Validate 0-based paragraph index and return (vmap, paragraph_entry)."""
    vmap = _build_visible_map(doc)
    paragraphs = vmap["paragraphs"]
    if target_index < 0 or target_index >= len(paragraphs):
        valid = f"0..{len(paragraphs) - 1}" if paragraphs else "empty"
        raise LiveWordError(
            ERROR_MESSAGES["index_out_of_range"].format(target_index=target_index, valid_range=valid)
        )
    return vmap, paragraphs[target_index]


def _get_local_outline(doc: Any, target_idx: int, window: int = 2) -> List[str]:
    """Extract local outline around target_idx with fresh 0-based indices."""
    vmap = _build_visible_map(doc)
    paragraphs = vmap["paragraphs"]
    total = len(paragraphs)
    if total == 0:
        return []

    start = max(0, target_idx - window)
    end = min(total, target_idx + window + 1)
    lines: List[str] = []
    for zero_idx in range(start, end):
        entry = paragraphs[zero_idx]
        txt = entry["text"]
        snippet = txt[:60] + "..." if len(txt) > 60 else txt
        lines.append(f"`[p:{zero_idx}]` ({entry['style']}): {snippet}")
    return lines
