"""Integration and parity tests for Live LibreOffice Writer PyUNO backend."""

from __future__ import annotations

import shutil
import socket
import statistics
import struct
import subprocess
import tempfile
import time
import zlib
from pathlib import Path
from typing import Any, Generator

import docx
import pytest
import yaml

from src.live.router import pick_backend
from src.live_lo import HAS_UNO, LiveLibreOfficeEngine, uno_worker
from src.live_lo.router import get_remote_context
from src.oxml_engine import DocxEngine
from src.server import (
    clean_structure,
    compose_document,
    export_pdf,
    format_table_grid,
    insert_image,
    mutate_element,
    read_document,
    set_page_layout,
    update_styles,
)


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def _write_tiny_png(path: Path, width: int = 120, height: int = 60) -> None:
    def _chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    raw_rows = b"".join(b"\x00" + (b"\x20\x80\xe0" * width) for _ in range(height))
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(raw_rows)) + _chunk(b"IEND", b"")
    path.write_bytes(png)


def _clean_lines(text: str) -> list[str]:
    return [line.rstrip() for line in text.splitlines() if not line.startswith("[backend:")]


@pytest.fixture(scope="module")
def uno_session(tmp_path_factory: pytest.TempPathFactory) -> Generator[dict[str, Any], None, None]:
    """Start an isolated headless LibreOffice UNO listener for integration tests."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not HAS_UNO or not soffice:
        pytest.skip("LibreOffice and PyUNO are required for live LibreOffice integration tests.")

    profile_dir = tmp_path_factory.mktemp("lo_uno_profile")
    port = _find_free_port()
    proc = subprocess.Popen(
        [
            soffice,
            "--headless",
            "--norestore",
            "--nolockcheck",
            f"-env:UserInstallation=file://{profile_dir}",
            f"--accept=socket,host=127.0.0.1,port={port};urp;StarOffice.ServiceManager",
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    mp = pytest.MonkeyPatch()
    mp.setenv("LO_UNO_HOST", "127.0.0.1")
    mp.setenv("LO_UNO_PORT", str(port))
    mp.delenv("LO_UNO_URL", raising=False)

    ready = False
    for _ in range(80):
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.2):
                if get_remote_context() is not None:
                    ready = True
                    break
        except OSError:
            time.sleep(0.1)

    if not ready:
        mp.undo()
        proc.terminate()
        proc.wait(timeout=5)
        pytest.skip("Failed to start isolated LibreOffice UNO listener.")

    try:
        yield {"port": port}
    finally:
        mp.undo()
        try:
            proc.terminate()
            proc.wait(timeout=5)
        except Exception:
            proc.kill()


def _open_in_uno(file_path: Path) -> Any:
    def _open():
        ctx = get_remote_context()
        assert ctx is not None
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        return desktop.loadComponentFromURL(file_path.resolve().as_uri(), "_blank", 0, ())

    return uno_worker.run(_open)


def _close_in_uno(doc: Any) -> None:
    def _close():
        doc.close(True)

    uno_worker.run(_close)


def _save_uno_as_docx(doc: Any) -> None:
    def _save():
        from com.sun.star.beans import PropertyValue  # type: ignore

        pv = PropertyValue()
        pv.Name = "FilterName"
        pv.Value = "MS Word 2007 XML"
        doc.store()

    uno_worker.run(_save)


def test_uno_routing_and_mcp_server_dispatch(uno_session, tmp_path: Path):
    doc_path = (tmp_path / "dispatch.docx").resolve()
    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "heading", "text": "Intro", "level": 1},
            {"type": "paragraph", "text": "Original body paragraph."},
        ],
    )
    uno_doc = _open_in_uno(doc_path)
    try:
        backend, attached = pick_backend(doc_path, tool_name="read_document", is_mutation=False)
        assert backend == "live_lo"
        assert attached is not None

        out = read_document(str(doc_path), mode="full")
        assert isinstance(out, str)
        assert out.startswith("[backend: live]\n")
        assert "[p:0]" in out
        assert "Original body paragraph." in out

        mut = mutate_element(
            str(doc_path),
            target_index=1,
            action="replace",
            content={"text": "Updated live via UNO"},
        )
        assert mut["backend"] == "live"
        assert mut["live_engine"] == "libreoffice"
        assert mut["updated_text"] == "Updated live via UNO"
    finally:
        _close_in_uno(uno_doc)


def test_uno_mutations_undo_and_tracked_deletion_parity(uno_session, tmp_path: Path):
    doc_path = (tmp_path / "edit_undo.docx").resolve()
    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "heading", "text": "Title", "level": 1},
            {"type": "paragraph", "text": "Keep me 1"},
            {"type": "paragraph", "text": "Delete me under track changes"},
            {"type": "paragraph", "text": "Keep me 2"},
        ],
    )
    uno_doc = _open_in_uno(doc_path)
    try:
        # Insert after [p:1]
        ins = LiveLibreOfficeEngine.mutate_element(
            uno_doc,
            doc_path,
            target_index=1,
            action="insert_after",
            content={"type": "paragraph", "text": "Inserted paragraph"},
        )
        assert ins["status"] == "success"
        full_after_ins = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="full")
        assert "Inserted paragraph" in full_after_ins

        # Single-step Undo rolls back insertion cleanly
        uno_worker.run(lambda: uno_doc.getUndoManager().undo())
        full_after_undo = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="full")
        assert "Inserted paragraph" not in full_after_undo

        # Tracked deletion excludes paragraph from [p:N] numbering
        LiveLibreOfficeEngine.mutate_element(uno_doc, doc_path, target_index=2, action="delete")
        outline = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="outline")
        assert "Delete me under track changes" not in outline
        assert "Keep me 2" in outline
        assert "[p:2]" in outline
    finally:
        _close_in_uno(uno_doc)


def test_uno_find_and_replace_and_compose(uno_session, tmp_path: Path):
    doc_path = (tmp_path / "fnr_compose.docx").resolve()
    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "paragraph", "text": "Hello Alpha world."},
            {"type": "table", "headers": ["Name", "Tag"], "rows": [["Item", "Alpha"]]},
        ],
    )
    uno_doc = _open_in_uno(doc_path)
    try:
        comp = LiveLibreOfficeEngine.compose_document(
            uno_doc,
            doc_path,
            actions=[
                {"type": "heading", "text": "Appended Section", "level": 2},
                {"type": "paragraph", "text": "Appended Alpha paragraph."},
            ],
        )
        assert comp["status"] == "success"
        assert comp["paragraphs_count"] >= 3

        fnr = LiveLibreOfficeEngine.find_and_replace(
            uno_doc,
            doc_path,
            find_text="Alpha",
            replace_text="Beta",
            match_case=True,
            scope="all",
        )
        assert fnr["matches_replaced"] == 3

        full = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="full")
        assert "Alpha" not in full
        assert full.count("Beta") == 3
    finally:
        _close_in_uno(uno_doc)


def test_uno_insert_image_paragraph_and_table(uno_session, tmp_path: Path):
    doc_path = (tmp_path / "img_live.docx").resolve()
    img_path = (tmp_path / "capture.png").resolve()
    _write_tiny_png(img_path, width=160, height=80)

    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "paragraph", "text": "[Image placeholder]"},
            {"type": "table", "headers": ["Col"], "rows": [["[Cell placeholder]"]]},
        ],
    )
    uno_doc = _open_in_uno(doc_path)
    try:
        res_p = insert_image(str(doc_path), target_index=0, image_path=str(img_path), width_inches=4.0, mode="replace")
        assert res_p["backend"] == "live"
        assert res_p["live_engine"] == "libreoffice"

        res_t = insert_image(str(doc_path), image_path=str(img_path), width_inches=2.0, table_index=0, row_index=1, col_index=0)
        assert res_t["backend"] == "live"
        assert res_t["action"] == "replace_table_cell"

        _save_uno_as_docx(uno_doc)
    finally:
        _close_in_uno(uno_doc)

    loaded = docx.Document(str(doc_path))
    assert len(loaded.inline_shapes) == 2
    assert loaded.inline_shapes[0].width.inches == pytest.approx(4.0, abs=0.05)
    assert loaded.inline_shapes[0].height.inches == pytest.approx(2.0, abs=0.05)


def test_uno_outline_parity_short_and_large(uno_session, tmp_path: Path):
    for label, actions in [
        (
            "short",
            [
                {"type": "heading", "text": "Executive Summary", "level": 1},
                {"type": "paragraph", "text": "Intro paragraph 1."},
                {"type": "heading", "text": "Specs", "level": 2},
                {"type": "table", "headers": ["Param", "Value"], "rows": [["RAM", "16GB"]]},
                {"type": "paragraph", "text": "Closing paragraph."},
            ],
        ),
        (
            "large",
            [
                item
                for sec in range(1, 15)
                for item in (
                    [{"type": "heading", "text": f"Chapter {sec}", "level": 1}]
                    + [{"type": "paragraph", "text": f"Chapter {sec} body {p}."} for p in range(1, 4)]
                )
            ],
        ),
    ]:
        doc_path = (tmp_path / f"outline_{label}.docx").resolve()
        DocxEngine.compose_document(str(doc_path), actions, create_if_missing=True)
        headless_out = DocxEngine.read_document(str(doc_path), mode="outline")

        uno_doc = _open_in_uno(doc_path)
        try:
            live_out = LiveLibreOfficeEngine.read_document(uno_doc, str(doc_path), mode="outline")
        finally:
            _close_in_uno(uno_doc)

        assert _clean_lines(headless_out) == _clean_lines(live_out), f"Outline mismatch on {label}"


def test_uno_gate_2_academic_id_parity(uno_session, tmp_path: Path):
    preset_path = Path(".").resolve() / ".agents" / "presets" / "academic-id.yaml"
    if not preset_path.exists():
        pytest.skip("academic-id.yaml preset not found")
    preset = yaml.safe_load(preset_path.read_text(encoding="utf-8"))

    actions = [
        {"type": "heading", "text": "BAB I PENDAHULUAN", "level": 1},
        {"type": "paragraph", "text": "Paragraf isi pertama dokumen uji."},
        {"type": "paragraph", "text": ""},
        {"type": "table", "headers": ["No", "Uraian"], "rows": [["1", "Data"]]},
        {"type": "paragraph", "text": "Paragraf penutup."},
        {"type": "table", "headers": ["", ""], "rows": [["", ""]]},
    ]
    h_doc = (tmp_path / "headless.docx").resolve()
    l_doc = (tmp_path / "live_lo.docx").resolve()
    DocxEngine.compose_document(str(h_doc), actions, create_if_missing=True)
    DocxEngine.compose_document(str(l_doc), actions, create_if_missing=True)

    # Run headless pipeline
    pl = preset.get("layout", {})
    DocxEngine.set_page_layout(str(h_doc), **pl)
    DocxEngine.update_styles(str(h_doc), styles_config=preset.get("styles", {}))
    DocxEngine.format_table_grid(str(h_doc), **preset.get("table", {}))
    h_clean = DocxEngine.clean_structure(str(h_doc), **preset.get("hygiene", {}))

    # Run live LibreOffice pipeline via MCP server tools
    uno_doc = _open_in_uno(l_doc)
    try:
        res_pl = set_page_layout(str(l_doc), **pl)
        res_st = update_styles(str(l_doc), styles_config=preset.get("styles", {}))
        res_tb = format_table_grid(str(l_doc), **preset.get("table", {}))
        l_clean = clean_structure(str(l_doc), **preset.get("hygiene", {}))
        assert res_pl["backend"] == "live"
        assert res_st["backend"] == "live"
        assert res_tb["backend"] == "live"
        assert l_clean["backend"] == "live"
        _save_uno_as_docx(uno_doc)
    finally:
        _close_in_uno(uno_doc)

    assert h_clean["empty_tables_removed"] == l_clean["empty_tables_removed"]
    assert h_clean["empty_paragraphs_removed"] == l_clean["empty_paragraphs_removed"]

    hd = docx.Document(str(h_doc))
    ld = docx.Document(str(l_doc))
    assert round(hd.sections[0].page_width.cm, 1) == round(ld.sections[0].page_width.cm, 1)
    assert round(hd.sections[0].left_margin.cm, 1) == round(ld.sections[0].left_margin.cm, 1)
    assert len(hd.tables) == len(ld.tables)


def test_uno_outline_performance_1000_paragraphs(uno_session, tmp_path: Path):
    doc_path = (tmp_path / "perf_1000.docx").resolve()
    actions = []
    for h_i in range(1, 21):
        actions.append({"type": "heading", "text": f"Section {h_i}", "level": 1})
        for p_i in range(1, 50):
            actions.append({"type": "paragraph", "text": f"Body paragraph {p_i} in section {h_i}."})
    DocxEngine.compose_document(str(doc_path), actions, create_if_missing=True)

    uno_doc = _open_in_uno(doc_path)
    try:
        timings = []
        outline = ""
        for _ in range(3):
            t0 = time.perf_counter()
            outline = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="outline")
            timings.append(time.perf_counter() - t0)
        med = statistics.median(timings)
        assert med < 2.0, f"LibreOffice outline median {med:.3f}s exceeded 2.0s budget: {timings}"
        assert "Section 1" in outline
        assert "Section 20" in outline
    finally:
        _close_in_uno(uno_doc)


def test_uno_live_export_pdf_from_unsaved_buffer(uno_session, tmp_path: Path):
    doc_path = (tmp_path / "live_export.docx").resolve()
    out_dir = tmp_path / "pdf_out"
    DocxEngine.compose_document(str(doc_path), [{"type": "paragraph", "text": "Initial disk text."}])

    uno_doc = _open_in_uno(doc_path)
    try:
        # Mutate live without saving to disk; export_pdf should export the live buffer directly
        mutate_element(str(doc_path), target_index=0, action="replace", content={"text": "Unsaved live edit."})
        res = export_pdf(
            str(doc_path),
            output_dir=str(out_dir),
            render_pngs=bool(shutil.which("pdftoppm")),
            dpi=100,
        )
        assert res["status"] == "success"
        assert res["backend"] == "live"
        assert res["live_engine"] == "libreoffice"
        assert Path(res["pdf_path"]).is_file()
        if shutil.which("pdftoppm"):
            assert len(res["rendered_pages"]) >= 1
            assert Path(res["rendered_pages"][0]).is_file()
    finally:
        _close_in_uno(uno_doc)
