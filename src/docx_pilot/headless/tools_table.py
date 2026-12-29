"""Headless table formatting mixin for DocxEngine."""

from __future__ import annotations

import io
import os
from typing import Any, Dict, List, Literal, Optional
import zipfile

from lxml import etree

from docx_pilot.core.constants import W_NS
from docx_pilot.core.paths import normalize_path
from docx_pilot.core.table_helpers import cm_to_twips, validate_col_widths
from docx_pilot.headless.xml_helpers import apply_cell_alignment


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
        col_widths: Optional[List[float]] = None,
    ) -> Dict[str, Any]:
        """Normalize table borders, row pagination properties, header shading, cell padding, and optional col_widths (cm)."""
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
            validated_widths: Optional[List[float]] = None
            twip_widths: List[int] = []
            if col_widths is not None:
                counts = []
                for idx in target_indices:
                    if 0 <= idx < len(tables):
                        t_el = tables[idx]
                        grid_el = t_el.find("w:tblGrid", namespaces={"w": W_NS})
                        grid_cols = grid_el.findall("w:gridCol", namespaces={"w": W_NS}) if grid_el is not None else []
                        if grid_cols:
                            col_cnt = len(grid_cols)
                        else:
                            col_cnt = 0
                            for r_el in t_el.findall("w:tr", namespaces={"w": W_NS}):
                                r_span = 0
                                for c_el in r_el.findall("w:tc", namespaces={"w": W_NS}):
                                    gs = c_el.find("w:tcPr/w:gridSpan", namespaces={"w": W_NS})
                                    r_span += int(gs.attrib.get(f"{{{W_NS}}}val", "1")) if gs is not None else 1
                                col_cnt = max(col_cnt, r_span)
                        counts.append((idx, col_cnt))
                validated_widths = validate_col_widths(col_widths, counts)
                twip_widths = [cm_to_twips(w) for w in validated_widths]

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

                if twip_widths:
                    for old_w in tblPr.findall("w:tblW", namespaces={"w": W_NS}):
                        tblPr.remove(old_w)
                    tbl_w = etree.SubElement(tblPr, f"{{{W_NS}}}tblW")
                    tbl_w.attrib[f"{{{W_NS}}}w"] = str(sum(twip_widths))
                    tbl_w.attrib[f"{{{W_NS}}}type"] = "dxa"
                    for old_l in tblPr.findall("w:tblLayout", namespaces={"w": W_NS}):
                        tblPr.remove(old_l)
                    tbl_layout = etree.SubElement(tblPr, f"{{{W_NS}}}tblLayout")
                    tbl_layout.attrib[f"{{{W_NS}}}type"] = "fixed"

                    old_grid = tbl.find("w:tblGrid", namespaces={"w": W_NS})
                    if old_grid is not None:
                        tbl.remove(old_grid)
                    new_grid = etree.Element(f"{{{W_NS}}}tblGrid")
                    for tw in twip_widths:
                        gc = etree.SubElement(new_grid, f"{{{W_NS}}}gridCol")
                        gc.attrib[f"{{{W_NS}}}w"] = str(tw)
                    tblPr.addnext(new_grid)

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

                    col_cursor = 0
                    for cell in row.findall("w:tc", namespaces={"w": W_NS}):
                        tcPr = cell.find("w:tcPr", namespaces={"w": W_NS})
                        if tcPr is None:
                            tcPr = etree.Element(f"{{{W_NS}}}tcPr")
                            cell.insert(0, tcPr)

                        if twip_widths:
                            gs = tcPr.find("w:gridSpan", namespaces={"w": W_NS})
                            span = int(gs.attrib.get(f"{{{W_NS}}}val", "1")) if gs is not None else 1
                            span_tw = sum(twip_widths[col_cursor : col_cursor + span])
                            col_cursor += span
                            if span_tw > 0:
                                tcw = tcPr.find("w:tcW", namespaces={"w": W_NS})
                                if tcw is None:
                                    tcw = etree.SubElement(tcPr, f"{{{W_NS}}}tcW")
                                tcw.attrib[f"{{{W_NS}}}w"] = str(span_tw)
                                tcw.attrib[f"{{{W_NS}}}type"] = "dxa"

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
