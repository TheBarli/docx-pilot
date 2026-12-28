"""XML element ordering and document loading helpers for headless Word operations."""

from pathlib import Path
from typing import List, Optional, Tuple, Union

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches
from docx.text.paragraph import Paragraph
from lxml import etree

from src.core.paths import normalize_path


_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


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
