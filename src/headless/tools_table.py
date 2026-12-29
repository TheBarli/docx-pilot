"""Headless table formatting mixin for DocxEngine."""

from __future__ import annotations

import io
import os
from typing import Any, Dict, List, Literal, Optional
import zipfile

from lxml import etree

from src.core.constants import W_NS
from src.core.paths import normalize_path
from src.headless.xml_helpers import apply_cell_alignment


class TableTools:
    """Mixin providing format_table_grid for DocxEngine."""

    @staticmethod
    def format_table_grid(
        file_path: str,
        table_indices: Optional[List[int]] = None,
        border_sz: int = 4,
        border_color: str = "000000",
        header_shading: Optional[str] = "F2F2F2",
        cant_split: bool = True,
        repeat_header: bool = True,
        font_name: Optional[str] = "Times New Roman",
        font_size_pt: Optional[float] = 11.0,
        cell_alignment: Optional[Literal["left", "center", "right", "justify", "both"]] = None,
    ) -> Dict[str, Any]:
        """Normalize table borders, row pagination properties, header shading, and cell padding."""
        path = normalize_path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"File not found: {path}")

        with open(path, "rb") as f:
            src_bytes = io.BytesIO(f.read())

        with zipfile.ZipFile(src_bytes, "r") as zin:
            namelist = zin.namelist()
            doc_xml = etree.fromstring(zin.read("word/document.xml"))
            body = doc_xml.find("w:body", namespaces={"w": W_NS})
            tables = body.findall("w:tbl", namespaces={"w": W_NS}) if body is not None else []

            target_indices = table_indices if table_indices is not None else list(range(len(tables)))
            formatted_count = 0

            for idx in target_indices:
                if idx < 0 or idx >= len(tables):
                    continue
                tbl = tables[idx]
                formatted_count += 1
                tblPr = tbl.find("w:tblPr", namespaces={"w": W_NS})
                if tblPr is None:
                    tblPr = etree.Element(f"{{{W_NS}}}tblPr")
                    tbl.insert(0, tblPr)

                for old_s in tblPr.findall("w:tblStyle", namespaces={"w": W_NS}):
                    tblPr.remove(old_s)
                tblStyle = etree.Element(f"{{{W_NS}}}tblStyle")
                tblStyle.attrib[f"{{{W_NS}}}val"] = "TableGrid"
                tblPr.insert(0, tblStyle)

                for old_b in tblPr.findall("w:tblBorders", namespaces={"w": W_NS}):
                    tblPr.remove(old_b)
                borders = etree.SubElement(tblPr, f"{{{W_NS}}}tblBorders")
                for b_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
                    b_el = etree.SubElement(borders, f"{{{W_NS}}}{b_name}")
                    b_el.attrib[f"{{{W_NS}}}val"] = "single"
                    b_el.attrib[f"{{{W_NS}}}sz"] = str(border_sz)
                    b_el.attrib[f"{{{W_NS}}}space"] = "0"
                    b_el.attrib[f"{{{W_NS}}}color"] = str(border_color).replace("#", "")

                for old_m in tblPr.findall("w:tblCellMar", namespaces={"w": W_NS}):
                    tblPr.remove(old_m)
                cellMar = etree.SubElement(tblPr, f"{{{W_NS}}}tblCellMar")
                for m_name, m_val in [("top", "100"), ("bottom", "100"), ("left", "150"), ("right", "150")]:
                    m_el = etree.SubElement(cellMar, f"{{{W_NS}}}{m_name}")
                    m_el.attrib[f"{{{W_NS}}}w"] = m_val
                    m_el.attrib[f"{{{W_NS}}}type"] = "dxa"

                rows = tbl.findall("w:tr", namespaces={"w": W_NS})
                for r_idx, row in enumerate(rows):
                    trPr = row.find("w:trPr", namespaces={"w": W_NS})
                    if trPr is None:
                        trPr = etree.Element(f"{{{W_NS}}}trPr")
                        row.insert(0, trPr)

                    if cant_split and trPr.find("w:cantSplit", namespaces={"w": W_NS}) is None:
                        etree.SubElement(trPr, f"{{{W_NS}}}cantSplit")

                    if r_idx == 0 and repeat_header:
                        if trPr.find("w:tblHeader", namespaces={"w": W_NS}) is None:
                            etree.SubElement(trPr, f"{{{W_NS}}}tblHeader")

                    for cell in row.findall("w:tc", namespaces={"w": W_NS}):
                        tcPr = cell.find("w:tcPr", namespaces={"w": W_NS})
                        if tcPr is None:
                            tcPr = etree.Element(f"{{{W_NS}}}tcPr")
                            cell.insert(0, tcPr)

                        shd = tcPr.find("w:shd", namespaces={"w": W_NS})
                        if shd is None:
                            shd = etree.SubElement(tcPr, f"{{{W_NS}}}shd")
                        shd.attrib[f"{{{W_NS}}}val"] = "clear"
                        shd.attrib[f"{{{W_NS}}}color"] = "auto"
                        if r_idx == 0 and header_shading:
                            shd.attrib[f"{{{W_NS}}}fill"] = str(header_shading).replace("#", "")
                        else:
                            shd.attrib[f"{{{W_NS}}}fill"] = "FFFFFF"

                        apply_cell_alignment(cell, cell_alignment)

                        if font_name or font_size_pt:
                            for cp in cell.findall(".//w:p", namespaces={"w": W_NS}):
                                for cr in cp.findall(".//w:r", namespaces={"w": W_NS}):
                                    crPr = cr.find("w:rPr", namespaces={"w": W_NS})
                                    if crPr is None:
                                        crPr = etree.SubElement(cr, f"{{{W_NS}}}rPr")
                                    if font_name:
                                        crf = crPr.find("w:rFonts", namespaces={"w": W_NS})
                                        if crf is None:
                                            crf = etree.SubElement(crPr, f"{{{W_NS}}}rFonts")
                                        crf.attrib[f"{{{W_NS}}}ascii"] = font_name
                                        crf.attrib[f"{{{W_NS}}}hAnsi"] = font_name
                                    if font_size_pt:
                                        sz_v = str(int(round(font_size_pt * 2)))
                                        for sz_tag in ["sz", "szCs"]:
                                            csz = crPr.find(f"w:{sz_tag}", namespaces={"w": W_NS})
                                            if csz is None:
                                                csz = etree.SubElement(crPr, f"{{{W_NS}}}{sz_tag}")
                                            csz.attrib[f"{{{W_NS}}}val"] = sz_v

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
            "tables_formatted": formatted_count,
            "total_tables": len(tables),
        }
