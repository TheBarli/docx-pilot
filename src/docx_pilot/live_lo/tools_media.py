"""Image insertion and live PDF export mixin for LibreOffice PyUNO."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

from docx_pilot.core.media import render_pdf_pages
from docx_pilot.core.paths import normalize_path
from docx_pilot.core.worker import get_export_timeout
from docx_pilot.live_lo.indexer import _build_visible_map, _get_local_outline, _get_para_entry
from docx_pilot.live_lo.router import get_remote_context
from docx_pilot.live_lo.undo import live_call
from docx_pilot.live_lo.worker import uno_worker

PARAGRAPH_BREAK = 0  # com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK


def insert_uno_image_at_cursor(
    doc: Any,
    text_obj: Any,
    cursor: Any,
    image_path: Union[str, Path],
    width_inches: Optional[float] = 6.0,
    align: Optional[str] = "center",
) -> Path:
    """Embed an inline TextGraphicObject at ``cursor`` scaled to ``width_inches``."""
    from com.sun.star.beans import PropertyValue  # type: ignore
    from com.sun.star.style.ParagraphAdjust import BLOCK, CENTER, LEFT, RIGHT  # type: ignore
    from com.sun.star.text.TextContentAnchorType import AS_CHARACTER  # type: ignore

    img_p = Path(image_path).expanduser().resolve()
    if not img_p.is_file():
        raise FileNotFoundError(f"Image file not found: {img_p}")

    ctx = get_remote_context()
    if ctx is None:
        import uno  # type: ignore
        ctx = uno.getComponentContext()

    gp = ctx.ServiceManager.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
    pv = PropertyValue()
    pv.Name = "URL"
    pv.Value = img_p.as_uri()
    graphic = gp.queryGraphic((pv,))
    if graphic is None:
        raise RuntimeError(f"LibreOffice failed to load image: {img_p}")

    px_w = float(getattr(graphic.SizePixel, "Width", 0) or 0)
    px_h = float(getattr(graphic.SizePixel, "Height", 0) or 0)
    mm_w = float(getattr(graphic.Size100thMM, "Width", 0) or 0)
    mm_h = float(getattr(graphic.Size100thMM, "Height", 0) or 0)

    if width_inches is not None:
        target_w = int(round(float(width_inches) * 2540.0))
    elif mm_w > 0:
        target_w = int(round(mm_w))
    elif px_w > 0:
        target_w = int(round((px_w / 96.0) * 2540.0))
    else:
        target_w = int(round(6.0 * 2540.0))

    if px_w > 0 and px_h > 0:
        target_h = int(round(target_w * (px_h / px_w)))
    elif mm_w > 0 and mm_h > 0:
        target_h = int(round(target_w * (mm_h / mm_w)))
    else:
        target_h = target_w

    align_map = {
        "left": LEFT,
        "center": CENTER,
        "right": RIGHT,
        "justify": BLOCK,
        "both": BLOCK,
    }
    if align and align.lower() in align_map:
        try:
            cursor.setPropertyValue("ParaAdjust", align_map[align.lower()])
        except Exception:
            pass

    go = doc.createInstance("com.sun.star.text.TextGraphicObject")
    go.Graphic = graphic
    go.AnchorType = AS_CHARACTER
    go.Width = max(100, target_w)
    go.Height = max(100, target_h)
    text_obj.insertTextContent(cursor, go, False)
    return img_p


def apply_uno_image_mutation(
    doc: Any,
    text_obj: Any,
    para: Any,
    action: str,
    content: Dict[str, Any],
) -> Path:
    """Apply an image ``replace``/``insert_before``/``insert_after`` mutation on a UNO paragraph."""
    img_path = content.get("image_path") or content.get("path")
    if not img_path:
        raise ValueError("Image content requires 'image_path'")
    if action == "replace":
        cur = text_obj.createTextCursorByRange(para.getStart())
        cur.gotoRange(para.getEnd(), True)
        cur.setString("")
    else:
        cur = text_obj.createTextCursorByRange(para.getStart() if action == "insert_before" else para.getEnd())
        text_obj.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
        if action == "insert_before":
            cur = text_obj.createTextCursorByRange(para.getStart())
            cur.goLeft(1, False)
    return insert_uno_image_at_cursor(
        doc, text_obj, cur, img_path,
        width_inches=content.get("width_inches", 6.0),
        align=content.get("align", "center"),
    )


class MediaTools:
    """Media insertion and live PDF export mixin for LiveLibreOfficeEngine."""

    @staticmethod
    def insert_image(
        doc: Any,
        file_path: Union[str, Path],
        target_index: int = 0,
        image_path: str = "",
        width_inches: Optional[float] = 6.0,
        mode: Literal["replace", "insert_before", "insert_after"] = "replace",
        align: Optional[str] = "center",
        table_index: Optional[int] = None,
        row_index: int = 0,
        col_index: int = 0,
    ) -> Dict[str, Any]:
        """Insert or replace a paragraph or table cell with an embedded image in LibreOffice."""
        def _insert() -> Dict[str, Any]:
            path = Path(file_path)
            vmap = _build_visible_map(doc)

            with live_call(doc, "insert_image", Path(image_path).name if image_path else "image", track=True):
                if table_index is not None:
                    tables = vmap["tables"]
                    if table_index < 0 or table_index >= len(tables):
                        raise IndexError(
                            f"Target table index {table_index} is out of range (0 to {max(0, len(tables) - 1)})."
                        )
                    tbl = tables[table_index]
                    cell = tbl.getCellByPosition(col_index, row_index)
                    cell_txt = cell.getText()
                    cell.setString("")
                    cur = cell_txt.createTextCursor()
                    cur.gotoStart(False)
                    img_p = insert_uno_image_at_cursor(
                        doc,
                        cell_txt,
                        cur,
                        image_path,
                        width_inches=width_inches,
                        align=align,
                    )
                    return {
                        "status": "success",
                        "action": "replace_table_cell",
                        "table_index": table_index,
                        "row_index": row_index,
                        "col_index": col_index,
                        "file_path": str(path),
                        "image_path": str(img_p),
                    }

                _, entry = _get_para_entry(doc, target_index)
                p = entry["para"]
                text_obj = doc.getText()

                if mode == "replace":
                    cur = text_obj.createTextCursorByRange(p.getStart())
                    cur.gotoRange(p.getEnd(), True)
                    cur.setString("")
                    img_p = insert_uno_image_at_cursor(
                        doc,
                        text_obj,
                        cur,
                        image_path,
                        width_inches=width_inches,
                        align=align,
                    )
                elif mode == "insert_before":
                    cur = text_obj.createTextCursorByRange(p.getStart())
                    text_obj.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
                    cur = text_obj.createTextCursorByRange(p.getStart())
                    cur.goLeft(1, False)
                    img_p = insert_uno_image_at_cursor(
                        doc,
                        text_obj,
                        cur,
                        image_path,
                        width_inches=width_inches,
                        align=align,
                    )
                elif mode == "insert_after":
                    cur = text_obj.createTextCursorByRange(p.getEnd())
                    text_obj.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
                    img_p = insert_uno_image_at_cursor(
                        doc,
                        text_obj,
                        cur,
                        image_path,
                        width_inches=width_inches,
                        align=align,
                    )
                else:
                    raise ValueError(f"Unknown mode: {mode}")

                return {
                    "status": "success",
                    "action": mode,
                    "target_index": target_index,
                    "file_path": str(path),
                    "image_path": str(img_p),
                    "local_outline": _get_local_outline(doc, target_index),
                }

        return uno_worker.run(_insert)

    @staticmethod
    def export_pdf(
        doc: Any,
        file_path: Union[str, Path],
        output_dir: Optional[str] = None,
        render_pngs: bool = False,
        dpi: int = 150,
    ) -> Dict[str, Any]:
        """Export the active live LibreOffice document buffer directly to PDF via storeToURL."""
        src_path = normalize_path(str(file_path))
        out_dir = normalize_path(output_dir) if output_dir else src_path.parent
        out_dir.mkdir(parents=True, exist_ok=True)
        pdf_path = out_dir / f"{src_path.stem}.pdf"

        def _export() -> None:
            from com.sun.star.beans import PropertyValue  # type: ignore

            pv = PropertyValue()
            pv.Name = "FilterName"
            pv.Value = "writer_pdf_Export"
            doc.storeToURL(pdf_path.resolve().as_uri(), (pv,))

        uno_worker.run(_export, timeout=get_export_timeout())

        if not pdf_path.is_file():
            raise RuntimeError(f"LibreOffice UNO did not produce expected PDF: {pdf_path}")

        rendered_pages: List[str] = (
            render_pdf_pages(pdf_path, out_dir, src_path.stem, dpi=dpi) if render_pngs else []
        )

        return {
            "status": "success",
            "file_path": str(src_path),
            "pdf_path": str(pdf_path),
            "rendered_pages": rendered_pages,
        }
