"""Shared PDF-to-PNG rendering helper used by headless and live LibreOffice media tools."""

from __future__ import annotations

import shutil
import subprocess
from pathlib import Path
from typing import List


def render_pdf_pages(pdf_path: Path, out_dir: Path, stem: str, dpi: int = 150) -> List[str]:
    """Render every page of ``pdf_path`` to PNG files in ``out_dir`` via ``pdftoppm``."""
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        raise RuntimeError("pdftoppm is required on PATH when render_pngs=True.")
    prefix = out_dir / f"{stem}_page"
    subprocess.run(
        [pdftoppm, "-png", "-r", str(int(dpi)), str(pdf_path), str(prefix)],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    return sorted(str(p) for p in out_dir.glob(f"{stem}_page-*.png"))
