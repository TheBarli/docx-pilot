"""Headless batch composition and document debloating mixin for DocxEngine."""

from __future__ import annotations

import os
from pathlib import Path
import shutil
import tempfile
from typing import Any, Dict, List
import xml.etree.ElementTree as ET
import zipfile

import docx

from docx_pilot.core.paths import normalize_path
from docx_pilot.headless.xml_helpers import (
    append_hyperlink,
    get_or_create_document,
    populate_paragraph_text,
    populate_paragraph_with_image,
)


class ComposeTools:
    """Mixin providing compose_document and debloat_document for DocxEngine."""

    @staticmethod
    def compose_document(
        file_path: str,
        actions: List[Dict[str, Any]],
        create_if_missing: bool = True,
    ) -> Dict[str, Any]:
        """Execute a batch of content creation actions sequentially.

        Action format examples:
            {"type": "heading", "text": "Section 1", "level": 1}
            {"type": "paragraph", "text": "Paragraph text", "style": "Normal", "bold": False, "italic": False}
            {"type": "list_item", "text": "Item text", "style": "List Bullet"}
            {"type": "hyperlink", "text": "Docs", "url": "https://example.com"}
            {"type": "table", "headers": ["Col 0", "Col 1"], "rows": [["val0", "val1"]]}
            {"type": "image", "image_path": "path/to/img.png", "width_inches": 6.0, "align": "center"}
            {"type": "page_break"}
        """
        doc, path = get_or_create_document(file_path, create_if_missing=create_if_missing)
        executed: List[str] = []

        for idx, act in enumerate(actions):
            act_type = act.get("type", "").lower()

            if act_type == "heading":
                text = act.get("text", "")
                level = int(act.get("level", 1))
                doc.add_heading(text, level=level)
                executed.append(f"#{idx} Added Heading (level {level}): \"{text[:40]}\"")

            elif act_type == "paragraph":
                text, style = act.get("text", ""), act.get("style", "Normal")
                p = doc.add_paragraph(style=style)
                populate_paragraph_text(p, text, bold=act.get("bold"), italic=act.get("italic"))
                executed.append(f"#{idx} Added Paragraph ({style}): \"{text[:40]}\"")

            elif act_type == "list_item":
                text, style = act.get("text", ""), act.get("style", "List Bullet")
                p = doc.add_paragraph(style=style)
                populate_paragraph_text(p, text, bold=act.get("bold"), italic=act.get("italic"))
                executed.append(f"#{idx} Added List Item ({style}): \"{text[:40]}\"")

            elif act_type == "hyperlink":
                p = doc.add_paragraph(style=act.get("style", "Normal"))
                append_hyperlink(p, str(act.get("text", act.get("url", ""))), str(act["url"]), bold=act.get("bold"), italic=act.get("italic"))
                executed.append(f"#{idx} Added Hyperlink: \"{str(act.get('text', ''))[:40]}\"")

            elif act_type == "table":
                headers: List[str] = act.get("headers", [])
                rows: List[List[str]] = act.get("rows", [])
                style = act.get("style", "Table Grid")

                total_rows = len(rows) + (1 if headers else 0)
                total_cols = len(headers) if headers else (len(rows[0]) if rows else 0)

                table = doc.add_table(rows=total_rows, cols=total_cols)
                table.style = style

                current_row = 0
                if headers:
                    hdr_cells = table.rows[0].cells
                    for c_idx, h_text in enumerate(headers):
                        hdr_cells[c_idx].text = str(h_text)
                        for run in hdr_cells[c_idx].paragraphs[0].runs:
                            run.font.bold = True
                    current_row = 1

                for row_data in rows:
                    row_cells = table.rows[current_row].cells
                    for c_idx, val in enumerate(row_data):
                        if c_idx < len(row_cells):
                            row_cells[c_idx].text = str(val)
                    current_row += 1

                executed.append(f"#{idx} Added Table ({total_rows}x{total_cols})")

            elif act_type == "image":
                img_path = act.get("image_path") or act.get("path")
                if not img_path:
                    raise ValueError(f"Image action at index {idx} requires 'image_path'")
                p = doc.add_paragraph()
                populate_paragraph_with_image(
                    p,
                    img_path,
                    width_inches=act.get("width_inches", 6.0),
                    align=act.get("align", "center"),
                )
                executed.append(f"#{idx} Added Image: {Path(img_path).name}")

            elif act_type == "page_break":
                doc.add_page_break()
                executed.append(f"#{idx} Added Page Break")
            else:
                raise ValueError(f"Unknown action type '{act_type}' at index {idx}")

        doc.save(str(path))
        return {
            "status": "success",
            "file_path": str(path),
            "actions_executed": len(executed),
            "log": executed,
            "total_paragraphs": len(doc.paragraphs),
            "total_tables": len(doc.tables),
        }

    @staticmethod
    def debloat_document(file_path: str) -> Dict[str, Any]:
        """Strip embedded font bloat, remove font embedding flags, and recompress media.

        Matches lean academic document standards by removing unneeded embedded system
        fonts (which can add 15-25MB of bloat) and enforcing ZIP_DEFLATED on all entries.
        """
        path = normalize_path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"File not found: {path}")

        size_before = os.path.getsize(path)

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
            tmp_path = Path(tmp.name)

        try:
            with zipfile.ZipFile(str(path), "r") as zin, zipfile.ZipFile(
                str(tmp_path), "w", compression=zipfile.ZIP_DEFLATED
            ) as zout:
                for item in zin.infolist():
                    if item.filename.startswith("word/fonts/") or item.filename == "word/_rels/fontTable.xml.rels":
                        continue

                    content = zin.read(item.filename)

                    if item.filename == "word/settings.xml":
                        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                        ET.register_namespace("w", ns["w"])
                        root = ET.fromstring(content)
                        for tag in ["w:embedTrueTypeFonts", "w:doNotEmbedSystemFonts", "w:saveSubsetFonts"]:
                            el = root.find(tag, ns)
                            if el is not None:
                                root.remove(el)
                        content = ET.tostring(root, xml_declaration=True, encoding="utf-8")

                    if item.filename == "word/fontTable.xml":
                        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                        ET.register_namespace("w", ns["w"])
                        root = ET.fromstring(content)
                        for font in root.findall("w:font", ns):
                            for embed_tag in ["w:embedRegular", "w:embedBold", "w:embedItalic", "w:embedBoldItalic"]:
                                em = font.find(embed_tag, ns)
                                if em is not None:
                                    font.remove(em)
                        content = ET.tostring(root, xml_declaration=True, encoding="utf-8")

                    new_item = zipfile.ZipInfo(item.filename)
                    new_item.compress_type = zipfile.ZIP_DEFLATED
                    new_item.external_attr = item.external_attr
                    zout.writestr(new_item, content)

            # Integrity check
            test_doc = docx.Document(str(tmp_path))
            p_count = len(test_doc.paragraphs)
            t_count = len(test_doc.tables)

            shutil.move(str(tmp_path), str(path))
            size_after = os.path.getsize(path)
            saved = size_before - size_after

            return {
                "status": "success",
                "file_path": str(path),
                "size_before_bytes": size_before,
                "size_after_bytes": size_after,
                "space_saved_bytes": saved,
                "space_saved_mb": round(saved / (1024 * 1024), 2),
                "paragraphs_count": p_count,
                "tables_count": t_count,
            }
        finally:
            if tmp_path.exists():
                tmp_path.unlink()
