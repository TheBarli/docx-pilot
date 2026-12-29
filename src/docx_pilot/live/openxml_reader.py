"""Single-call Flat OPC (WordOpenXML) reader for Live Word COM (outline, full, table)."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from lxml import etree

from docx_pilot.core.constants import OUTLINE_LINE_LIMIT, W_NS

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
    styles_el = root.find(
        f".//{PKG_PREFIX}part[@pkg:name='/word/styles.xml']//{W_PREFIX}styles",
        namespaces={"pkg": PKG_NS},
    )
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


def _load_flat_opc(doc: Any) -> Optional[Tuple[etree._Element, etree._Element]]:
    """Fetch and parse ``doc.Content.WordOpenXML``, returning ``(root, body_el)`` or None."""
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
    body_el = root.find(
        f".//{PKG_PREFIX}part[@pkg:name='/word/document.xml']//{W_PREFIX}body",
        namespaces={"pkg": PKG_NS},
    )
    if body_el is None:
        body_el = root.find(f".//{W_PREFIX}body")
    if body_el is None:
        return None
    return root, body_el


def _extract_table_matrix_xml(tbl_el: etree._Element) -> Tuple[int, int, List[List[str]]]:
    """Extract row count, column count, and visible text matrix from a ``<w:tbl>`` element."""
    trs = tbl_el.findall(f"{W_PREFIX}tr")
    row_cnt = len(trs)
    grid_cols = tbl_el.findall(f"./{W_PREFIX}tblGrid/{W_PREFIX}gridCol")
    if grid_cols:
        col_cnt = len(grid_cols)
    elif row_cnt > 0:
        col_cnt = len(trs[0].findall(f"{W_PREFIX}tc"))
    else:
        col_cnt = 0

    matrix: List[List[str]] = []
    for tr in trs:
        row_vals: List[str] = []
        for tc in tr.findall(f"{W_PREFIX}tc"):
            tc_paras = [_extract_visible_text(p).strip() for p in tc.findall(f"{W_PREFIX}p")]
            row_vals.append("\n".join(tc_paras).strip().replace("\n", " "))
        matrix.append(row_vals)
    return row_cnt, col_cnt, matrix


def _resolve_para_style(
    p_el: etree._Element,
    id_to_name: Dict[str, str],
    heading_ids: Set[str],
) -> Tuple[str, bool]:
    """Return ``(display_style_name, is_heading)`` for a ``<w:p>`` element."""
    pstyle_el = p_el.find(f"./{W_PREFIX}pPr/{W_PREFIX}pStyle")
    sid = pstyle_el.get(f"{W_PREFIX}val") if pstyle_el is not None else None
    style_name = id_to_name.get(sid, _normalize_heading_style_name(sid)) if sid else "Normal"

    p_ol_el = p_el.find(f"./{W_PREFIX}pPr/{W_PREFIX}outlineLvl")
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
    return style_name, is_heading


def try_build_outline_from_word_openxml(doc: Any, file_path: Path) -> Optional[str]:
    """Extract document outline via a single ``doc.Content.WordOpenXML`` COM read."""
    loaded = _load_flat_opc(doc)
    if loaded is None:
        return None
    root, body_el = loaded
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
            style_name, is_heading = _resolve_para_style(child, id_to_name, heading_ids)
            text_snippet = visible_text.strip()
            total_lines_so_far = header_lines_count + len(body_lines)
            if is_heading or (total_lines_so_far < OUTLINE_LINE_LIMIT and text_snippet):
                preview = (text_snippet[:80] + "...") if len(text_snippet) > 80 else text_snippet
                preview_text = f': "{preview}"' if preview else " (empty)"
                body_lines.append(f"- `[p:{p_idx}]` **({style_name})**{preview_text}")
            p_idx += 1
        elif child.tag == f"{W_PREFIX}tbl":
            row_cnt, col_cnt, matrix = _extract_table_matrix_xml(child)
            header_preview = matrix[0][:4] if matrix else []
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


def try_read_full_from_word_openxml(
    doc: Any,
    file_path: Path,
    *,
    start_index: Optional[int] = None,
    end_index: Optional[int] = None,
) -> Optional[str]:
    """Extract full (or sliced) document dump via a single ``doc.Content.WordOpenXML`` COM read."""
    from docx_pilot.core.read_helpers import format_full_header, slice_elements_by_paragraph_range

    loaded = _load_flat_opc(doc)
    if loaded is None:
        return None
    root, body_el = loaded
    id_to_name, heading_ids = _parse_styles_map(root)

    paragraphs: List[Tuple[str, str]] = []
    tables_xml: List[etree._Element] = []
    elements: List[Tuple[str, int]] = []
    for child in body_el:
        if child.tag == f"{W_PREFIX}p":
            visible_text = _extract_visible_text(child)
            if _is_fully_tracked_deleted_para(child, visible_text):
                continue
            style_name, _ = _resolve_para_style(child, id_to_name, heading_ids)
            elements.append(("p", len(paragraphs)))
            paragraphs.append((style_name, visible_text))
        elif child.tag == f"{W_PREFIX}tbl":
            elements.append(("tbl", len(tables_xml)))
            tables_xml.append(child)

    paginated = start_index is not None or end_index is not None
    selected, s_idx, e_idx, has_more = slice_elements_by_paragraph_range(
        elements, len(paragraphs), start_index, end_index
    )
    lines = format_full_header(file_path.name, len(paragraphs), s_idx, e_idx, has_more, paginated)
    for kind, idx in selected:
        if kind == "p":
            style_name, visible_text = paragraphs[idx]
            lines.append(f"`[p:{idx}]` ({style_name}): {visible_text}")
        else:
            row_cnt, col_cnt, matrix = _extract_table_matrix_xml(tables_xml[idx])
            lines.append(f"\n`[table:{idx}]` Table ({row_cnt}x{col_cnt}):")
            for r_idx, row_vals in enumerate(matrix):
                lines.append(f"  row {r_idx}: | " + " | ".join(row_vals) + " |")
            lines.append("")
    return "\n".join(lines)


def try_read_table_from_word_openxml(doc: Any, table_index: int) -> Optional[Dict[str, Any]]:
    """Extract a specific 0-based table via a single ``doc.Content.WordOpenXML`` COM read."""
    loaded = _load_flat_opc(doc)
    if loaded is None:
        return None
    _, body_el = loaded
    tables = body_el.findall(f"{W_PREFIX}tbl")
    num_tables = len(tables)
    if table_index < 0 or table_index >= num_tables:
        raise IndexError(
            f"Table index {table_index} is out of range. Document has {num_tables} tables (indices 0 to {num_tables - 1})."
        )
    rows_count, cols_count, matrix = _extract_table_matrix_xml(tables[table_index])
    md_lines = [f"### Table `[table:{table_index}]` ({rows_count} rows x {cols_count} cols)", ""]
    if matrix:
        header = matrix[0]
        md_lines.append("| " + " | ".join(header) + " |")
        md_lines.append("| " + " | ".join(["---"] * len(header)) + " |")
        for row in matrix[1:]:
            md_lines.append("| " + " | ".join(row) + " |")
    return {
        "table_index": table_index,
        "rows_count": rows_count,
        "columns_count": cols_count,
        "matrix": matrix,
        "markdown": "\n".join(md_lines),
    }
