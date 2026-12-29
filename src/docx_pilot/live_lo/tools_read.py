"""Read and inspection tools for Live LibreOffice UNO backend."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

from docx_pilot.core.constants import OUTLINE_LINE_LIMIT
from docx_pilot.core.read_helpers import (
    format_full_header,
    format_search_results,
    slice_elements_by_paragraph_range,
)
from docx_pilot.live_lo.indexer import _build_visible_map, _scan_paragraph_visibility
from docx_pilot.live_lo.worker import uno_worker


def _cell_visible_text(cell: Any, has_redlines: bool) -> str:
    """Extract visible text from a UNO table cell, stripping tracked deletions."""
    if not has_redlines:
        return str(cell.getString()).replace("\r", "").replace("\n", " ").strip()

    parts: List[str] = []
    delete_depth = 0
    try:
        enum = cell.createEnumeration()
        while enum.hasMoreElements():
            el = enum.nextElement()
            if hasattr(el, "createEnumeration"):
                vis, is_del, delete_depth = _scan_paragraph_visibility(el, delete_depth)
                if not is_del and vis:
                    parts.append(vis)
    except Exception:
        return str(cell.getString()).replace("\r", "").replace("\n", " ").strip()
    return " ".join(parts).replace("\r", "").replace("\n", " ").strip()


def _extract_table_matrix(tbl: Any, has_redlines: bool = False) -> tuple[int, int, List[List[str]]]:
    """Extract row/col counts and cell text matrix from a UNO TextTable."""
    rows_count = int(tbl.getRows().getCount())
    cols_count = int(tbl.getColumns().getCount())
    matrix: List[List[str]] = []
    for r in range(rows_count):
        row_vals: List[str] = []
        for c in range(cols_count):
            try:
                cell = tbl.getCellByPosition(c, r)
                val = _cell_visible_text(cell, has_redlines)
            except Exception:
                val = ""
            row_vals.append(val)
        matrix.append(row_vals)
    return rows_count, cols_count, matrix


class ReadTools:
    """Read and inspection mixin for LiveLibreOfficeEngine."""

    @staticmethod
    def read_document(
        doc: Any,
        file_path: Union[str, Path],
        mode: Literal["outline", "full", "table", "metadata", "search", "comments"] = "full",
        table_index: Optional[int] = None,
        start_index: Optional[int] = None,
        end_index: Optional[int] = None,
        query: Optional[str] = None,
        match_case: bool = False,
    ) -> Union[str, Dict[str, Any]]:
        """Read and inspect open LibreOffice Writer document structure and content."""
        def _read() -> Union[str, Dict[str, Any]]:
            path = Path(file_path)
            vmap = _build_visible_map(doc)
            paragraphs = vmap["paragraphs"]
            tables = vmap["tables"]
            elements = vmap["elements"]
            num_paragraphs = len(paragraphs)
            num_tables = len(tables)
            has_redlines = False
            try:
                has_redlines = doc.getRedlines().getCount() > 0
            except Exception:
                has_redlines = True

            if mode == "metadata":
                def _fmt_dt(dt: Any) -> str:
                    if dt is None:
                        return ""
                    year = int(getattr(dt, "Year", 0) or 0)
                    if year <= 0:
                        return ""
                    return (
                        f"{year:04d}-{int(getattr(dt, 'Month', 1)):02d}-{int(getattr(dt, 'Day', 1)):02d} "
                        f"{int(getattr(dt, 'Hours', 0)):02d}:{int(getattr(dt, 'Minutes', 0)):02d}:{int(getattr(dt, 'Seconds', 0)):02d}"
                    )

                meta: Dict[str, Any] = {
                    "file_path": str(path),
                    "title": "",
                    "author": "",
                    "subject": "",
                    "keywords": "",
                    "category": "",
                    "comments": "",
                    "created": "",
                    "modified": "",
                    "last_modified_by": "",
                    "revision": 0,
                    "total_paragraphs": num_paragraphs,
                    "total_tables": num_tables,
                }
                try:
                    dp = doc.getDocumentProperties()
                    meta["title"] = str(getattr(dp, "Title", "") or "")
                    meta["author"] = str(getattr(dp, "Author", "") or "")
                    meta["subject"] = str(getattr(dp, "Subject", "") or "")
                    kw = getattr(dp, "Keywords", ()) or ()
                    meta["keywords"] = ", ".join(str(k) for k in kw) if not isinstance(kw, str) else kw
                    meta["comments"] = str(getattr(dp, "Description", "") or "")
                    meta["created"] = _fmt_dt(getattr(dp, "CreationDate", None))
                    meta["modified"] = _fmt_dt(getattr(dp, "ModificationDate", None))
                    meta["last_modified_by"] = str(getattr(dp, "ModifiedBy", "") or "")
                    meta["revision"] = int(getattr(dp, "EditingCycles", 0) or 0)
                except Exception:
                    pass
                return meta

            if mode == "table":
                if table_index is None:
                    raise ValueError("table_index (0-based) is required when mode='table'")
                if table_index < 0 or table_index >= num_tables:
                    raise IndexError(
                        f"Table index {table_index} is out of range. Document has {num_tables} tables (indices 0 to {num_tables - 1})."
                    )
                tbl = tables[table_index]
                rows_count, cols_count, matrix = _extract_table_matrix(tbl, has_redlines=has_redlines)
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

            if mode == "outline":
                lines = [
                    f"# Outline: {path.name}",
                    f"- **Total Paragraphs**: {num_paragraphs} (indices: [p:0] to [p:{max(0, num_paragraphs - 1)}])",
                    f"- **Total Tables**: {num_tables}",
                    "",
                    "### Structural Elements (0-based indices):",
                ]

                for kind, idx in elements:
                    if kind == "tbl":
                        tbl = tables[idx]
                        row_cnt, col_cnt, matrix = _extract_table_matrix(tbl, has_redlines=has_redlines)
                        header_preview = matrix[0][:4] if matrix else []
                        header_str = " | ".join(header_preview)
                        lines.append(f"- `[table:{idx}]` **Table ({row_cnt} rows x {col_cnt} cols)**: [{header_str}]")
                    else:
                        entry = paragraphs[idx]
                        text_snippet = entry["text"].strip()
                        style_name = entry["style"]
                        is_heading = entry["is_heading"]
                        if is_heading or (len(lines) < OUTLINE_LINE_LIMIT and text_snippet):
                            preview = (text_snippet[:80] + "...") if len(text_snippet) > 80 else text_snippet
                            preview_text = f": \"{preview}\"" if preview else " (empty)"
                            lines.append(f"- `[p:{idx}]` **({style_name})**{preview_text}")

                return "\n".join(lines)

            if mode == "comments":
                comments = []
                try:
                    fields = doc.getTextFields()
                    fe = fields.createEnumeration()
                    c_idx = 1
                    while fe.hasMoreElements():
                        tf = fe.nextElement()
                        if hasattr(tf, "supportsService") and tf.supportsService("com.sun.star.text.textfield.Annotation"):
                            dt = getattr(tf, "DateTimeValue", None)
                            date_str = ""
                            if dt is not None and int(getattr(dt, "Year", 0) or 0) > 0:
                                date_str = (
                                    f"{int(dt.Year):04d}-{int(dt.Month):02d}-{int(dt.Day):02d} "
                                    f"{int(dt.Hours):02d}:{int(dt.Minutes):02d}:{int(dt.Seconds):02d}"
                                )
                            snippet = ""
                            try:
                                anchor = tf.getAnchor()
                                snippet = str(anchor.getString()).strip()[:120]
                            except Exception:
                                pass
                            comments.append({
                                "id": str(c_idx),
                                "author": str(getattr(tf, "Author", "") or ""),
                                "date": date_str,
                                "text": str(getattr(tf, "Content", "") or "").strip(),
                                "target_snippet": snippet,
                            })
                            c_idx += 1
                except Exception:
                    pass
                return {
                    "file_path": str(path),
                    "total_comments": len(comments),
                    "comments": comments,
                }

            if mode == "search":
                if not query:
                    raise ValueError("query is required when mode='search'")
                needle = query if match_case else query.lower()
                matches = []
                for idx, entry in enumerate(paragraphs):
                    txt = entry["text"]
                    hay = txt if match_case else txt.lower()
                    if needle in hay:
                        matches.append((idx, entry["style"], txt))
                return format_search_results(path.name, matches, query, num_paragraphs)

            # Default: "full"
            paginated = start_index is not None or end_index is not None
            selected, s_idx, e_idx, has_more = slice_elements_by_paragraph_range(
                elements, num_paragraphs, start_index, end_index
            )
            lines = format_full_header(path.name, num_paragraphs, s_idx, e_idx, has_more, paginated)
            for kind, idx in selected:
                if kind == "tbl":
                    tbl = tables[idx]
                    row_cnt, col_cnt, matrix = _extract_table_matrix(tbl, has_redlines=has_redlines)
                    lines.append(f"\n`[table:{idx}]` Table ({row_cnt}x{col_cnt}):")
                    for r_idx, row_vals in enumerate(matrix):
                        lines.append(f"  row {r_idx}: | " + " | ".join(row_vals) + " |")
                    lines.append("")
                else:
                    entry = paragraphs[idx]
                    lines.append(f"`[p:{idx}]` ({entry['style']}): {entry['text']}")

            return "\n".join(lines)

        return uno_worker.run(_read)
