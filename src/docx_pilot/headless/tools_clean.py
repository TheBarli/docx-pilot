"""Headless structure hygiene mixin for DocxEngine."""

from __future__ import annotations

import io
import os
from typing import Any, Dict
import zipfile

from lxml import etree

from docx_pilot.core.constants import W_NS
from docx_pilot.core.paths import normalize_path
from docx_pilot.headless.xml_helpers import (
    extract_single_image_from_table_xml,
    is_empty_paragraph_xml,
    is_empty_table_xml,
    is_inside_hyperlink,
)


class CleanTools:
    """Mixin providing clean_structure for DocxEngine."""

    @staticmethod
    def clean_structure(
        file_path: str,
        remove_empty_paragraphs: bool = True,
        remove_empty_tables: bool = True,
        extract_single_image_tables: bool = False,
        max_consecutive_breaks: int = 1,
        normalize_all_colors_black: bool = False,
        dry_run: bool = False,
    ) -> Dict[str, Any]:
        """Automated hygiene primitive that strips trailing empty <w:p> nodes, removes empty tables with 0 text/drawings, and purges rogue page breaks."""
        path = normalize_path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"File not found: {path}")

        with open(path, "rb") as f:
            src_bytes = io.BytesIO(f.read())

        with zipfile.ZipFile(src_bytes, "r") as zin:
            namelist = zin.namelist()
            doc_xml = etree.fromstring(zin.read("word/document.xml"))
            body = doc_xml.find("w:body", namespaces={"w": W_NS})

            empty_tables_removed = 0
            images_extracted = 0
            empty_paragraphs_removed = 0
            page_breaks_cleaned = 0

            # 1. Table hygiene
            if remove_empty_tables or extract_single_image_tables:
                for tbl in list(body.findall("w:tbl", namespaces={"w": W_NS})):
                    if remove_empty_tables and is_empty_table_xml(tbl):
                        if not dry_run:
                            body.remove(tbl)
                        empty_tables_removed += 1
                        continue

                    if extract_single_image_tables and extract_single_image_from_table_xml(tbl, dry_run=dry_run):
                        images_extracted += 1

            # 2. Page breaks hygiene
            if max_consecutive_breaks is not None:
                for p in body.findall(".//w:p", namespaces={"w": W_NS}):
                    brs = p.findall(".//w:br[@w:type='page']", namespaces={"w": W_NS})
                    if len(brs) > max_consecutive_breaks:
                        for br in brs[max_consecutive_breaks:]:
                            if not dry_run:
                                br.getparent().remove(br)
                            page_breaks_cleaned += 1

            # 3. Empty paragraphs cleanup
            if remove_empty_paragraphs:
                for child in list(body):
                    if child.tag.endswith("p") and is_empty_paragraph_xml(child):
                        if not dry_run:
                            body.remove(child)
                        empty_paragraphs_removed += 1

            # 4. Color normalization (preserve hyperlink colors)
            if normalize_all_colors_black and not dry_run:
                for c in doc_xml.findall(".//w:color", namespaces={"w": W_NS}):
                    if is_inside_hyperlink(c):
                        continue
                    c.attrib[f"{{{W_NS}}}val"] = "000000"

            if dry_run:
                return {
                    "status": "success",
                    "file_path": str(path),
                    "empty_tables_removed": empty_tables_removed,
                    "images_extracted_from_tables": images_extracted,
                    "empty_paragraphs_removed": empty_paragraphs_removed,
                    "page_breaks_cleaned": page_breaks_cleaned,
                    "dry_run": True,
                }

            tmp_path = path.with_suffix(".tmp")
            with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for item in namelist:
                    if item == "word/document.xml":
                        zout.writestr(item, etree.tostring(doc_xml, xml_declaration=True, encoding="utf-8", standalone=True))
                    else:
                        zout.writestr(item, zin.read(item))

        if path.exists():
            os.remove(path)
        os.rename(tmp_path, path)

        return {
            "status": "success",
            "file_path": str(path),
            "empty_tables_removed": empty_tables_removed,
            "images_extracted_from_tables": images_extracted,
            "empty_paragraphs_removed": empty_paragraphs_removed,
            "page_breaks_cleaned": page_breaks_cleaned,
            "dry_run": False,
        }
