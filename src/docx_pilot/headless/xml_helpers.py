"""XML element ordering, hyperlink, image, and document loading helpers for headless Word."""

from pathlib import Path
from typing import List, Optional, Tuple, Union

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from docx.text.paragraph import Paragraph
from lxml import etree

from docx_pilot.core.constants import M_NS, MC_NS, PPR_ORDER, W_NS
from docx_pilot.core.links import parse_inline_links
from docx_pilot.core.paths import normalize_path


_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

_OOXML_JC_MAP = {
    "left": "left",
    "center": "center",
    "right": "right",
    "justify": "both",
    "both": "both",
}


def append_hyperlink(
    paragraph: Paragraph,
    text: str,
    url: str,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
) -> None:
    """Append an ECMA-376 external ``<w:hyperlink>`` relationship to ``paragraph``."""
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rPr.append(underline)
    if bold:
        rPr.append(OxmlElement("w:b"))
    if italic:
        rPr.append(OxmlElement("w:i"))
    run.append(rPr)

    t_el = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" "):
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_el.text = text
    run.append(t_el)

    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def populate_paragraph_text(
    paragraph: Paragraph,
    text: str,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
) -> None:
    """Populate a paragraph with plain runs and inline ``[label](https://...)`` hyperlinks."""
    segments = parse_inline_links(text)
    if not segments:
        return
    for seg_text, url in segments:
        if url:
            append_hyperlink(paragraph, seg_text, url, bold=bold, italic=italic)
        else:
            run = paragraph.add_run(seg_text)
            if bold is not None:
                run.bold = bool(bold)
            if italic is not None:
                run.italic = bool(italic)


def apply_cell_alignment(cell: etree._Element, alignment: Optional[str]) -> None:
    """Set ``<w:pPr>/<w:jc>`` on all paragraphs inside a ``<w:tc>`` cell element."""
    if not alignment:
        return
    jc_val = _OOXML_JC_MAP.get(alignment.lower())
    if not jc_val:
        return
    for cp in cell.findall(".//w:p", namespaces={"w": W_NS}):
        pPr = cp.find("w:pPr", namespaces={"w": W_NS})
        if pPr is None:
            pPr = etree.Element(f"{{{W_NS}}}pPr")
            cp.insert(0, pPr)
        jc = pPr.find("w:jc", namespaces={"w": W_NS})
        if jc is None:
            jc = etree.SubElement(pPr, f"{{{W_NS}}}jc")
        jc.attrib[f"{{{W_NS}}}val"] = jc_val
        reorder_children(pPr, PPR_ORDER)


def populate_paragraph_with_image(
    paragraph: Paragraph,
    image_path: Union[str, Path],
    width_inches: Optional[float] = 6.0,
    align: Optional[str] = "center",
) -> Path:
    """Clear a paragraph and insert an inline image scaled to ``width_inches``."""
    img_p = Path(image_path).expanduser().resolve()
    if not img_p.is_file():
        raise FileNotFoundError(f"Image file not found: {img_p}")

    paragraph.text = ""
    if align and align.lower() in _ALIGN_MAP:
        paragraph.alignment = _ALIGN_MAP[align.lower()]
    run = paragraph.add_run()
    if width_inches is not None:
        run.add_picture(str(img_p), width=Inches(float(width_inches)))
    else:
        run.add_picture(str(img_p))
    return img_p


def reorder_children(parent: etree._Element, order_list: List[str]) -> None:
    """Sort children of an XML element according to ECMA-376 sequence specification."""
    order_map = {tag: i for i, tag in enumerate(order_list)}
    children = list(parent)
    children.sort(key=lambda el: order_map.get(el.tag.split("}")[-1] if "}" in el.tag else el.tag, 999))
    for c in list(parent):
        parent.remove(c)
    for c in children:
        parent.append(c)


_NON_EMPTY_TABLE_TAGS = frozenset({
    f"{{{W_NS}}}drawing",
    f"{{{W_NS}}}pict",
    f"{{{W_NS}}}object",
    f"{{{W_NS}}}fldChar",
    f"{{{W_NS}}}fldSimple",
    f"{{{W_NS}}}instrText",
    f"{{{W_NS}}}bookmarkStart",
    f"{{{W_NS}}}bookmarkEnd",
    f"{{{W_NS}}}hyperlink",
    f"{{{W_NS}}}footnoteReference",
    f"{{{W_NS}}}endnoteReference",
    f"{{{W_NS}}}commentRangeStart",
    f"{{{W_NS}}}commentRangeEnd",
    f"{{{M_NS}}}oMath",
    f"{{{M_NS}}}oMathPara",
    f"{{{MC_NS}}}AlternateContent",
})

_NON_EMPTY_PARA_TAGS = _NON_EMPTY_TABLE_TAGS | frozenset({
    f"{{{W_NS}}}br",
    f"{{{W_NS}}}sectPr",
})


def _element_has_text(el: etree._Element) -> bool:
    for t_tag in (f"{{{W_NS}}}t", f"{{{W_NS}}}delText", f"{{{M_NS}}}t"):
        for t in el.iter(t_tag):
            if t.text and t.text.strip():
                return True
    return False


def is_empty_paragraph_xml(p_el: etree._Element) -> bool:
    """Return True only when a ``<w:p>`` has no text, math, OLE objects, media, fields, bookmarks, or breaks."""
    if _element_has_text(p_el):
        return False
    return not any(child.tag in _NON_EMPTY_PARA_TAGS for child in p_el.iter())


def is_empty_table_xml(tbl_el: etree._Element) -> bool:
    """Return True only when a ``<w:tbl>`` has no text, math, OLE objects, media, fields, or bookmarks."""
    if _element_has_text(tbl_el):
        return False
    return not any(child.tag in _NON_EMPTY_TABLE_TAGS for child in tbl_el.iter())


def extract_single_image_from_table_xml(tbl_el: etree._Element, dry_run: bool = False) -> bool:
    """Unwrap a 1x1 container table holding exactly one image (``w:drawing`` or ``w:pict``) and no text."""
    rows = tbl_el.findall("w:tr", namespaces={"w": W_NS})
    if len(rows) != 1:
        return False
    cells = rows[0].findall("w:tc", namespaces={"w": W_NS})
    if len(cells) != 1:
        return False
    if tbl_el.findall(".//w:tbl", namespaces={"w": W_NS}):
        return False
    if _element_has_text(tbl_el):
        return False

    media_nodes = tbl_el.findall(".//w:drawing", namespaces={"w": W_NS}) + tbl_el.findall(".//w:pict", namespaces={"w": W_NS})
    if len(media_nodes) != 1:
        return False
    disallowed = _NON_EMPTY_TABLE_TAGS - {f"{{{W_NS}}}drawing", f"{{{W_NS}}}pict"}
    if any(child.tag in disallowed for child in tbl_el.iter()):
        return False

    if not dry_run:
        media = media_nodes[0]
        tbl_parent = tbl_el.getparent()
        if tbl_parent is None:
            return False
        tbl_pos = tbl_parent.index(tbl_el)
        p_new = etree.Element(f"{{{W_NS}}}p")
        pPr_new = etree.SubElement(p_new, f"{{{W_NS}}}pPr")
        jc_new = etree.SubElement(pPr_new, f"{{{W_NS}}}jc")
        jc_new.attrib[f"{{{W_NS}}}val"] = "center"
        etree.SubElement(pPr_new, f"{{{W_NS}}}keepNext")
        r_new = etree.SubElement(p_new, f"{{{W_NS}}}r")
        media_parent = media.getparent()
        if media_parent is not None:
            media_parent.remove(media)
        r_new.append(media)
        tbl_parent.insert(tbl_pos, p_new)
        tbl_parent.remove(tbl_el)
    return True


def is_inside_hyperlink(el: etree._Element) -> bool:
    """Return True if ``el`` is nested inside a ``<w:hyperlink>`` element."""
    hl_tag = f"{{{W_NS}}}hyperlink"
    parent = el.getparent()
    while parent is not None:
        if parent.tag == hl_tag:
            return True
        parent = parent.getparent()
    return False


def get_or_create_document(file_path: str, create_if_missing: bool = False) -> Tuple[Document, Path]:
    """Load existing document or create a new one if permitted.

    Returns tuple of (Document, resolved_Path).
    """
    path = normalize_path(file_path)
    if not path.exists():
        if create_if_missing:
            path.parent.mkdir(parents=True, exist_ok=True)
            doc = Document()
            doc.save(str(path))
            return doc, path
        raise FileNotFoundError(f"File not found: {path}")
    return Document(str(path)), path
