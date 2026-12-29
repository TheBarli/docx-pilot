"""Image insertion mixin for Live Microsoft Word COM backend."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Literal, Optional, Union

from docx_pilot.core.exceptions import ERROR_MESSAGES, LiveWordError
from docx_pilot.core.media import render_pdf_pages
from docx_pilot.core.paths import normalize_path
from docx_pilot.core.worker import get_export_timeout
from docx_pilot.live.indexer import _build_visible_map, _get_local_outline
from docx_pilot.live.undo import live_call
from docx_pilot.live.worker import com_worker


_WORD_ALIGN_MAP = {
    "left": 0,      # wdAlignParagraphLeft
    "center": 1,    # wdAlignParagraphCenter
    "right": 2,     # wdAlignParagraphRight
    "justify": 3,   # wdAlignParagraphJustify
    "both": 3,      # wdAlignParagraphJustify
}


def insert_word_image_at_range(
    doc: Any,
    rng: Any,
    image_path: Union[str, Path],
    width_inches: Optional[float] = 6.0,
    align: Optional[str] = "center",
    para: Optional[Any] = None,
) -> Path:
    """Embed an inline picture at ``rng`` scaled to ``width_inches`` via Word COM."""
    img_p = Path(image_path).expanduser().resolve()
    if not img_p.is_file():
        raise FileNotFoundError(f"Image file not found: {img_p}")

    if align and align.lower() in _WORD_ALIGN_MAP:
        try:
            if para is not None:
                para.Alignment = _WORD_ALIGN_MAP[align.lower()]
            else:
                rng.ParagraphFormat.Alignment = _WORD_ALIGN_MAP[align.lower()]
        except Exception:
            pass

    shape = doc.InlineShapes.AddPicture(
        FileName=str(img_p),
        LinkToFile=False,
        SaveWithDocument=True,
        Range=rng,
    )
    try:
        shape.LockAspectRatio = -1  # msoTrue
    except Exception:
        pass
    if width_inches is not None:
        shape.Width = float(width_inches) * 72.0
    return img_p


class MediaTools:
    """Media insertion mixin for LiveWordEngine."""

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
        """Insert or replace a paragraph or table cell with an embedded image via Word COM."""
        def _insert() -> Dict[str, Any]:
            img_p = Path(image_path).expanduser().resolve()
            if not img_p.is_file():
                raise FileNotFoundError(f"Image file not found: {img_p}")

            path = Path(file_path)

            def _add_picture_at_range(rng: Any, para: Optional[Any] = None) -> None:
                insert_word_image_at_range(doc, rng, img_p, width_inches=width_inches, align=align, para=para)

            with live_call(doc, "insert_image", img_p.name, track=True):
                if table_index is not None:
                    total_tables = doc.Tables.Count
                    if table_index < 0 or table_index >= total_tables:
                        raise IndexError(
                            f"Target table index {table_index} is out of range (0 to {max(0, total_tables - 1)})."
                        )
                    tbl = doc.Tables.Item(table_index + 1)
                    cell = tbl.Cell(row_index + 1, col_index + 1)
                    cell_rng = cell.Range
                    if cell_rng.End > cell_rng.Start:
                        cell_rng.End = cell_rng.End - 1
                    cell_rng.Text = ""
                    cell_rng.Collapse(1)  # wdCollapseStart
                    _add_picture_at_range(cell_rng)
                    return {
                        "status": "success",
                        "action": "replace_table_cell",
                        "table_index": table_index,
                        "row_index": row_index,
                        "col_index": col_index,
                        "file_path": str(path),
                        "image_path": str(img_p),
                    }

                vmap = _build_visible_map(doc)
                body_indices = vmap["indices"]
                if target_index < 0 or target_index >= len(body_indices):
                    valid = f"0..{len(body_indices) - 1}" if body_indices else "empty"
                    raise LiveWordError(
                        ERROR_MESSAGES["index_out_of_range"].format(target_index=target_index, valid_range=valid)
                    )

                p = doc.Paragraphs.Item(body_indices[target_index])
                if mode == "replace":
                    rng = p.Range
                    if rng.End > rng.Start:
                        rng.End = rng.End - 1
                    rng.Text = ""
                    rng.Collapse(1)  # wdCollapseStart
                    _add_picture_at_range(rng, para=p)
                elif mode in ("insert_before", "insert_after"):
                    if mode == "insert_before":
                        new_p = doc.Paragraphs.Add(p.Range)
                    else:
                        rng = p.Range
                        collapse_rng = doc.Range(rng.End, rng.End)
                        new_p = doc.Paragraphs.Add(collapse_rng)
                    rng_new = new_p.Range
                    if rng_new.End > rng_new.Start:
                        rng_new.End = rng_new.End - 1
                    rng_new.Text = ""
                    rng_new.Collapse(1)  # wdCollapseStart
                    _add_picture_at_range(rng_new, para=new_p)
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

        return com_worker.run(_insert)

    @staticmethod
    def export_pdf(
        doc: Any,
        file_path: Union[str, Path],
        output_dir: Optional[str] = None,
        render_pngs: bool = False,
        dpi: int = 150,
    ) -> Dict[str, Any]:
        """Export the active Microsoft Word document buffer to PDF via ExportAsFixedFormat."""
        src_path = normalize_path(str(file_path))
        out_dir = normalize_path(output_dir) if output_dir else src_path.parent
        out_dir.mkdir(parents=True, exist_ok=True)
        pdf_path = out_dir / f"{src_path.stem}.pdf"

        def _export() -> None:
            doc.ExportAsFixedFormat(
                OutputFileName=str(pdf_path.resolve()),
                ExportFormat=17,  # wdExportFormatPDF
            )

        com_worker.run(_export, timeout=get_export_timeout())

        if not pdf_path.is_file():
            raise RuntimeError(f"Microsoft Word did not produce expected PDF: {pdf_path}")

        rendered_pages = (
            render_pdf_pages(pdf_path, out_dir, src_path.stem, dpi=dpi) if render_pngs else []
        )

        return {
            "status": "success",
            "file_path": str(src_path),
            "pdf_path": str(pdf_path),
            "rendered_pages": rendered_pages,
        }
