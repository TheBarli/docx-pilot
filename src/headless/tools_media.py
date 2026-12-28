"""Image insertion and LibreOffice PDF export mixin for headless Word operations."""

from __future__ import annotations

import shutil
import subprocess
from typing import Any, Dict, List, Literal, Optional

from src.core.paths import normalize_path
from src.headless.xml_helpers import get_or_create_document, populate_paragraph_with_image


class MediaTools:
    """Mixin providing insert_image and export_pdf for DocxEngine."""

    @classmethod
    def insert_image(
        cls,
        file_path: str,
        target_index: int = 0,
        image_path: str = "",
        width_inches: Optional[float] = 6.0,
        mode: Literal["replace", "insert_before", "insert_after"] = "replace",
        align: Optional[str] = "center",
        table_index: Optional[int] = None,
        row_index: int = 0,
        col_index: int = 0,
    ) -> Dict[str, Any]:
        """Insert or replace a body paragraph or table cell with an embedded image."""
        if table_index is not None:
            doc, path = get_or_create_document(file_path, create_if_missing=False)
            if table_index < 0 or table_index >= len(doc.tables):
                raise IndexError(
                    f"Target table index {table_index} is out of range (0 to {max(0, len(doc.tables) - 1)})."
                )
            tbl = doc.tables[table_index]
            cell = tbl.cell(row_index, col_index)
            target_p = cell.paragraphs[0]
            for extra_p in cell.paragraphs[1:]:
                extra_p._p.getparent().remove(extra_p._p)
            img_p = populate_paragraph_with_image(
                target_p,
                image_path,
                width_inches=width_inches,
                align=align,
            )
            doc.save(str(path))
            return {
                "status": "success",
                "action": "replace_table_cell",
                "table_index": table_index,
                "row_index": row_index,
                "col_index": col_index,
                "file_path": str(path),
                "image_path": str(img_p),
            }

        return cls.mutate_element(
            file_path=file_path,
            target_index=target_index,
            action=mode,
            content={
                "type": "image",
                "image_path": image_path,
                "width_inches": width_inches,
                "align": align,
            },
        )

    @staticmethod
    def export_pdf(
        file_path: str,
        output_dir: Optional[str] = None,
        render_pngs: bool = False,
        dpi: int = 150,
    ) -> Dict[str, Any]:
        """Export a DOCX to PDF using LibreOffice headless and optionally render PNG pages."""
        src_path = normalize_path(file_path)
        if not src_path.is_file():
            raise FileNotFoundError(f"Document does not exist: {src_path}")

        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise RuntimeError(
                "LibreOffice ('soffice' or 'libreoffice') is required on PATH to export PDF."
            )

        out_dir = normalize_path(output_dir) if output_dir else src_path.parent
        out_dir.mkdir(parents=True, exist_ok=True)

        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(src_path)],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        pdf_path = out_dir / f"{src_path.stem}.pdf"
        if not pdf_path.is_file():
            raise RuntimeError(f"LibreOffice did not produce expected PDF: {pdf_path}")

        rendered_pages: List[str] = []
        if render_pngs:
            pdftoppm = shutil.which("pdftoppm")
            if not pdftoppm:
                raise RuntimeError("pdftoppm is required on PATH when render_pngs=True.")
            prefix = out_dir / f"{src_path.stem}_page"
            subprocess.run(
                [pdftoppm, "-png", "-r", str(int(dpi)), str(pdf_path), str(prefix)],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
            )
            rendered_pages = sorted(str(p) for p in out_dir.glob(f"{src_path.stem}_page-*.png"))

        return {
            "status": "success",
            "file_path": str(src_path),
            "pdf_path": str(pdf_path),
            "rendered_pages": rendered_pages,
        }
