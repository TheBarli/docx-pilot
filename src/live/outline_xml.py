"""Fast single-call Flat OPC (WordOpenXML) outline extractor for Live Word COM."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from lxml import etree

from src.core.constants import OUTLINE_LINE_LIMIT, W_NS

PKG_NS = "http://schemas.microsoft.com/office/2006/xmlPackage"
W_PREFIX = f"{{{W_NS}}}"
PKG_PREFIX = f"{{{PKG_NS}}}"
_SKIP_SUBTREES = {f"{W_PREFIX}del", f"{W_PREFIX}moveFrom", f"{W_PREFIX}pPr", f"{W_PREFIX}rPr"}


def _normalize_heading_style_name(name: str) -> str:
    """Match python-docx babel_name normalization ('heading 1' -> 'Heading 1')."""
    if name.lower().startswith("heading "):
        suffix = name[8:].strip()
        if suffix.isdigit():
            return f"Heading {suffix}"
    return name


def _parse_styles_map(root: etree._Element) -> Tuple[Dict[str, str], Set[str]]:
    """Build styleId -> display name map and set of heading styleIds from WordOpenXML."""
    styles_el = root.find(f".//{PKG_PREFIX}part[@pkg:name='/word/styles.xml']//{W_PREFIX}styles", namespaces={"pkg": PKG_NS})
    if styles_el is None:
        styles_el = root.find(f".//{W_PREFIX}styles")

    id_to_name: Dict[str, str] = {}
    based_on: Dict[str, str] = {}
    outline_lvl: Dict[str, int] = {}

    if styles_el is not None:
        for st in styles_el.findall(f"{W_PREFIX}style"):
            if st.get(f"{W_PREFIX}type", "paragraph") != "paragraph":
                continue
            sid = st.get(f"{W_PREFIX}styleId")
            if not sid:
                continue
            name_el = st.find(f"{W_PREFIX}name")
            raw_name = name_el.get(f"{W_PREFIX}val") if name_el is not None else sid
            id_to_name[sid] = _normalize_heading_style_name(raw_name or sid)

            bo_el = st.find(f"{W_PREFIX}basedOn")
            if bo_el is not None and bo_el.get(f"{W_PREFIX}val"):
                based_on[sid] = bo_el.get(f"{W_PREFIX}val", "")

            ol_el = st.find(f"./{W_PREFIX}pPr/{W_PREFIX}outlineLvl")
            if ol_el is not None and ol_el.get(f"{W_PREFIX}val") is not None:
                try:
                    outline_lvl[sid] = int(ol_el.get(f"{W_PREFIX}val", "9"))
                except ValueError:
                    pass

    heading_ids: Set[str] = set()
    for sid, disp_name in id_to_name.items():
        lower_name = disp_name.lower()
        if lower_name.startswith("heading") or lower_name == "title":
            heading_ids.add(sid)
            continue
        curr: Optional[str] = sid
        for _ in range(10):
            if curr is None:
                break
            if curr in outline_lvl:
                if 0 <= outline_lvl[curr] <= 8:
                    heading_ids.add(sid)
                break
            curr = based_on.get(curr)

    return id_to_name, heading_ids


def _extract_visible_text(el: etree._Element) -> str:
    """Extract visible text under an XML element, skipping tracked deletions."""
    parts: List[str] = []

    def _walk(node: etree._Element) -> None:
        tag = node.tag
        if tag in _SKIP_SUBTREES:
            return
        if tag == f"{W_PREFIX}t" and node.text:
            parts.append(node.text)
        elif tag == f"{W_PREFIX}tab":
            parts.append("\t")
        elif tag == f"{W_PREFIX}br":
            parts.append("\n")
        for child in node:
            _walk(child)

    _walk(el)
    return "".join(parts)


def _is_fully_tracked_deleted_para(p_el: etree._Element, visible_text: str) -> bool:
    """Return True if the paragraph mark itself is tracked-deleted and no visible content remains."""
    if visible_text:
        return False
    if p_el.find(f"./{W_PREFIX}pPr/{W_PREFIX}rPr/{W_PREFIX}del") is None:
        return False
    has_media = (
        p_el.find(f".//{W_PREFIX}drawing") is not None
        or p_el.find(f".//{W_PREFIX}pict") is not None
    )
    return not has_media


def try_build_outline_from_word_openxml(doc: Any, file_path: Path) -> Optional[str]:
    """Extract document outline via a single doc.Content.WordOpenXML COM property read.

    Returns formatted outline string matching DocxEngine parity, or None if
    WordOpenXML is unavailable or unparseable (triggering COM fallback).
    """
    try:
        xml_str = doc.Content.WordOpenXML
    except Exception:
        return None

    if not isinstance(xml_str, str) or "<" not in xml_str:
        return None

    try:
        root = etree.fromstring(xml_str.encode("utf-8"))
    except Exception:
        return None

    body_el = root.find(f".//{PKG_PREFIX}part[@pkg:name='/word/document.xml']//{W_PREFIX}body", namespaces={"pkg": PKG_NS})
    if body_el is None:
        body_el = root.find(f".//{W_PREFIX}body")
    if body_el is None:
        return None

    id_to_name, heading_ids = _parse_styles_map(root)

    header_lines_count = 5
    body_lines: List[str] = []
    p_idx = 0
    tbl_idx = 0

    for child in body_el:
        if child.tag == f"{W_PREFIX}p":
            visible_text = _extract_visible_text(child)
            if _is_fully_tracked_deleted_para(child, visible_text):
                continue

            pstyle_el = child.find(f"./{W_PREFIX}pPr/{W_PREFIX}pStyle")
            sid = pstyle_el.get(f"{W_PREFIX}val") if pstyle_el is not None else None
            style_name = id_to_name.get(sid, _normalize_heading_style_name(sid)) if sid else "Normal"

            p_ol_el = child.find(f"./{W_PREFIX}pPr/{W_PREFIX}outlineLvl")
            has_para_outline = False
            if p_ol_el is not None and p_ol_el.get(f"{W_PREFIX}val") is not None:
                try:
                    has_para_outline = 0 <= int(p_ol_el.get(f"{W_PREFIX}val", "9")) <= 8
                except ValueError:
                    pass

            is_heading = (
                (sid in heading_ids if sid else False)
                or has_para_outline
                or style_name.lower().startswith("heading")
                or style_name.lower() == "title"
            )
            text_snippet = visible_text.strip()
            total_lines_so_far = header_lines_count + len(body_lines)
            if is_heading or (total_lines_so_far < OUTLINE_LINE_LIMIT and text_snippet):
                preview = (text_snippet[:80] + "...") if len(text_snippet) > 80 else text_snippet
                preview_text = f': "{preview}"' if preview else " (empty)"
                body_lines.append(f"- `[p:{p_idx}]` **({style_name})**{preview_text}")
            p_idx += 1

        elif child.tag == f"{W_PREFIX}tbl":
            trs = child.findall(f"{W_PREFIX}tr")
            row_cnt = len(trs)
            grid_cols = child.findall(f"./{W_PREFIX}tblGrid/{W_PREFIX}gridCol")
            if grid_cols:
                col_cnt = len(grid_cols)
            elif row_cnt > 0:
                col_cnt = len(trs[0].findall(f"{W_PREFIX}tc"))
            else:
                col_cnt = 0

            header_preview: List[str] = []
            if row_cnt > 0:
                for tc in trs[0].findall(f"{W_PREFIX}tc")[:4]:
                    tc_paras = [_extract_visible_text(p).strip() for p in tc.findall(f"{W_PREFIX}p")]
                    header_preview.append("\n".join(tc_paras).strip())
            header_str = " | ".join(header_preview)
            body_lines.append(f"- `[table:{tbl_idx}]` **Table ({row_cnt} rows x {col_cnt} cols)**: [{header_str}]")
            tbl_idx += 1

    header = [
        f"# Outline: {file_path.name}",
        f"- **Total Paragraphs**: {p_idx} (indices: [p:0] to [p:{max(0, p_idx - 1)}])",
        f"- **Total Tables**: {tbl_idx}",
        "",
        "### Structural Elements (0-based indices):",
    ]
    return "\n".join(header + body_lines)
