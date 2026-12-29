"""Tests for Linux compatibility features: LibreOffice lock detection, image embedding, and PDF export."""

from __future__ import annotations

import shutil
import struct
import zlib
from pathlib import Path

import docx
import pytest

from docx_pilot import server
from docx_pilot.live_engine import LiveWordError, has_word_lock_file, pick_backend
from docx_pilot.oxml_engine import DocxEngine


def _write_tiny_png(path: Path, width: int = 8, height: int = 8) -> None:
    """Create a valid minimal RGB PNG file without extra runtime dependencies."""
    def _chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    raw_rows = b"".join(b"\x00" + (b"\x20\x80\xe0" * width) for _ in range(height))
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(raw_rows)) + _chunk(b"IEND", b"")
    path.write_bytes(png)


def test_libreoffice_lock_file_blocks_mutation(tmp_path: Path):
    doc_path = tmp_path / "sample.docx"
    DocxEngine.compose_document(str(doc_path), [{"type": "paragraph", "text": "Hello"}])
    assert has_word_lock_file(doc_path) is False

    lock_path = tmp_path / ".~lock.sample.docx#"
    lock_path.write_text("levine,host,14.12.2026 05:40,file:///tmp/sample.docx;")
    assert has_word_lock_file(doc_path) is True

    backend, com_doc = pick_backend(doc_path, tool_name="read_document", is_mutation=False)
    assert backend == "headless"
    assert com_doc is None

    with pytest.raises(LiveWordError):
        pick_backend(doc_path, tool_name="insert_image", is_mutation=True)


def test_insert_image_replaces_placeholder(tmp_path: Path):
    doc_path = tmp_path / "report.docx"
    img_path = tmp_path / "capture.png"
    _write_tiny_png(img_path)

    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "paragraph", "text": "[Tempel tangkapan layar]"},
            {"type": "paragraph", "text": "Gambar 1.1 Caption"},
        ],
    )
    res = DocxEngine.insert_image(str(doc_path), target_index=0, image_path=str(img_path), width_inches=4.0)
    assert res["status"] == "success"

    loaded = docx.Document(str(doc_path))
    assert len(loaded.inline_shapes) == 1
    assert loaded.paragraphs[0].text == ""
    assert loaded.paragraphs[1].text == "Gambar 1.1 Caption"


def test_insert_image_replaces_table_placeholder(tmp_path: Path):
    doc_path = tmp_path / "table_report.docx"
    img_path = tmp_path / "capture.png"
    _write_tiny_png(img_path)

    DocxEngine.compose_document(
        str(doc_path),
        [{"type": "table", "headers": [], "rows": [["[Tempel tangkapan layar]"]]}],
    )
    res = DocxEngine.insert_image(str(doc_path), table_index=0, image_path=str(img_path), width_inches=4.0)
    assert res["status"] == "success"

    loaded = docx.Document(str(doc_path))
    assert len(loaded.inline_shapes) == 1
    assert loaded.tables[0].cell(0, 0).text.strip() == ""


def test_server_export_pdf_rejects_word_live_and_insert_image_dispatches_live(tmp_path: Path, monkeypatch):
    doc_path = tmp_path / "open_in_word.docx"
    img_path = tmp_path / "capture.png"
    _write_tiny_png(img_path)
    DocxEngine.compose_document(str(doc_path), [{"type": "paragraph", "text": "Placeholder"}])

    monkeypatch.setattr(server, "pick_backend", lambda *args, **kwargs: ("live", object()))
    monkeypatch.setattr(
        server.LiveWordEngine,
        "insert_image",
        staticmethod(lambda *args, **kwargs: {"status": "success", "action": "replace"}),
    )

    res = server.insert_image(file_path=str(doc_path), target_index=0, image_path=str(img_path))
    assert res["backend"] == "live"
    assert res["live_engine"] == "word"

    monkeypatch.setattr(
        server.LiveWordEngine,
        "export_pdf",
        staticmethod(lambda *args, **kwargs: {"status": "success", "pdf_path": "out.pdf", "rendered_pages": []}),
    )
    pdf_res = server.export_pdf(file_path=str(doc_path))
    assert pdf_res["backend"] == "live"
    assert pdf_res["live_engine"] == "word"


def test_export_pdf_with_libreoffice(tmp_path: Path):
    if not (shutil.which("soffice") or shutil.which("libreoffice")):
        pytest.skip("LibreOffice ('soffice' or 'libreoffice') is not installed on PATH.")
    if not shutil.which("pdftoppm"):
        pytest.skip("pdftoppm is not installed on PATH.")

    doc_path = tmp_path / "export_test.docx"
    DocxEngine.compose_document(str(doc_path), [{"type": "paragraph", "text": "Linux PDF export test"}])

    res = DocxEngine.export_pdf(str(doc_path), output_dir=str(tmp_path), render_pngs=True, dpi=100)
    assert res["status"] == "success"
    assert Path(res["pdf_path"]).is_file()
    assert len(res["rendered_pages"]) >= 1
    assert Path(res["rendered_pages"][0]).is_file()
