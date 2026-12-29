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

from src.core.constants import PPR_ORDER, W_NS
from src.core.links import parse_inline_links
from src.core.paths import normalize_path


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
