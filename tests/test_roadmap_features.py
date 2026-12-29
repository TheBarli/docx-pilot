"""Tests for Phase 1-5 roadmap features: backups, export_pdf, pagination, col_widths, headers/footers, comments, and packaging."""

from __future__ import annotations

import io
import shutil
import socket
import subprocess
import time
import warnings
import zipfile
from pathlib import Path
from unittest.mock import MagicMock

import pytest
from docx import Document
from lxml import etree

import docx_pilot
from docx_pilot import server
from docx_pilot.core.backups import BACKUP_KEEP, create_backup
from docx_pilot.core.constants import W_NS
from docx_pilot.core.worker import get_export_timeout
from docx_pilot.live.engine import LiveWordEngine
from docx_pilot.live_lo.engine import LiveLibreOfficeEngine
from docx_pilot.live_lo.router import get_remote_context
from docx_pilot.live_lo.worker import HAS_UNO, uno_worker
from docx_pilot.oxml_engine import DocxEngine


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def test_backup_isolation_outside_documents_and_central_dir(tmp_path: Path, monkeypatch):
    monkeypatch.delenv("DOCX_PILOT_BACKUP_DIR", raising=False)
    dir_a = tmp_path / "alpha"
    dir_b = tmp_path / "beta"
    dir_a.mkdir()
    dir_b.mkdir()
    fa = dir_a / "report.docx"
    fb = dir_b / "report.docx"
    fa.write_bytes(b"a")
    fb.write_bytes(b"b")

    ba = create_backup(fa)
    bb = create_backup(fb)
    assert ba is not None and ba.parent == dir_a / ".docx-pilot-backups"
    assert bb is not None and bb.parent == dir_b / ".docx-pilot-backups"

    central = tmp_path / "central_backups"
    monkeypatch.setenv("DOCX_PILOT_BACKUP_DIR", str(central))
    bc_a = create_backup(fa)
    bc_b = create_backup(fb)
    assert bc_a is not None and bc_b is not None
    assert bc_a.parent == central.resolve()
    assert bc_b.parent == central.resolve()
    assert bc_a.name.split("_")[1] != bc_b.name.split("_")[1]
    assert BACKUP_KEEP == 20


def test_export_timeout_and_word_com_export_pdf_mocked(tmp_path: Path, monkeypatch):
    monkeypatch.delenv("LIVE_EXPORT_TIMEOUT", raising=False)
    assert get_export_timeout() == 120.0
    monkeypatch.setenv("LIVE_EXPORT_TIMEOUT", "180")
    assert get_export_timeout() == 180.0
    monkeypatch.setenv("LIVE_EXPORT_TIMEOUT", "invalid")
    assert get_export_timeout() == 120.0

    doc_path = tmp_path / "sample.docx"
    doc_path.write_bytes(b"docx")
    pdf_out = tmp_path / "sample.pdf"

    fake_doc = MagicMock()
    fake_doc.ExportAsFixedFormat.side_effect = lambda **kw: Path(kw["OutputFileName"]).write_bytes(b"%PDF-1.4")

    res = LiveWordEngine.export_pdf(fake_doc, doc_path, output_dir=str(tmp_path), render_pngs=False)
    assert res["status"] == "success"
    assert Path(res["pdf_path"]) == pdf_out.resolve()
    assert pdf_out.is_file()
    fake_doc.ExportAsFixedFormat.assert_called_once()


def test_read_document_pagination_table_boundaries_and_search(tmp_path: Path):
    p = tmp_path / "paged.docx"
    DocxEngine.compose_document(
        str(p),
        [
            {"type": "table", "headers": ["T0"], "rows": [["before"]]},
            {"type": "paragraph", "text": "Para Zero Alpha"},
            {"type": "paragraph", "text": "Para One Beta"},
            {"type": "table", "headers": ["T1"], "rows": [["middle"]]},
            {"type": "paragraph", "text": "Para Two Gamma"},
            {"type": "paragraph", "text": "Para Three alpha"},
        ],
    )

    # Slice [0..0] includes table before [p:0]
    s0 = DocxEngine.read_document(str(p), mode="full", start_index=0, end_index=0)
    assert "[table:0]" in s0
    assert "[p:0]" in s0
    assert "[p:1]" not in s0
    assert "[table:1]" not in s0
    assert "Total Paragraphs**: 4" in s0
    assert "next start_index=1" in s0

    # Slice [1..1] excludes T0, includes T1 tied to [p:1]
    s1 = DocxEngine.read_document(str(p), mode="full", start_index=1, end_index=1)
    assert "[table:0]" not in s1
    assert "[p:1]" in s1
    assert "[table:1]" in s1
    assert "[p:2]" not in s1

    # Slice [2..3] excludes T1, has_more=false
    s2 = DocxEngine.read_document(str(p), mode="full", start_index=2, end_index=3)
    assert "[table:1]" not in s2
    assert "[p:2]" in s2 and "[p:3]" in s2
    assert "Has More**: false" in s2

    # Invalid bounds
    with pytest.raises(ValueError):
        DocxEngine.read_document(str(p), mode="full", start_index=3, end_index=1)
    with pytest.raises(IndexError):
        DocxEngine.read_document(str(p), mode="full", start_index=99)

    # Search mode
    hit_ci = DocxEngine.read_document(str(p), mode="search", query="alpha", match_case=False)
    assert "[p:0]" in hit_ci and "[p:3]" in hit_ci
    hit_cs = DocxEngine.read_document(str(p), mode="search", query="Alpha", match_case=True)
    assert "[p:0]" in hit_cs and "[p:3]" not in hit_cs


def test_format_table_grid_col_widths_gridspan_and_atomicity(tmp_path: Path):
    p = tmp_path / "widths.docx"
    DocxEngine.compose_document(
        str(p),
        [
            {"type": "table", "headers": ["No", "Desc"], "rows": [["1", "One"]]},
            {"type": "paragraph", "text": "Gap"},
            {"type": "table", "headers": ["A", "B", "C"], "rows": [["1", "2", "3"]]},
        ],
    )

    # Fail-fast atomic validation when column counts differ
    with pytest.raises(ValueError, match="No tables were modified"):
        DocxEngine.format_table_grid(str(p), table_indices=[0, 1], col_widths=[2.0, 10.0])

    # Apply to table 0 only
    res = DocxEngine.format_table_grid(str(p), table_indices=[0], col_widths=[2.0, 10.0])
    assert res["tables_formatted"] == 1
    with zipfile.ZipFile(p, "r") as zf:
        xml = etree.fromstring(zf.read("word/document.xml"))
    t0 = xml.find("w:body", namespaces={"w": W_NS}).findall("w:tbl", namespaces={"w": W_NS})[0]
    assert t0.find("w:tblPr/w:tblLayout", namespaces={"w": W_NS}).attrib[f"{{{W_NS}}}type"] == "fixed"
    grid_vals = [int(gc.attrib[f"{{{W_NS}}}w"]) for gc in t0.findall("w:tblGrid/w:gridCol", namespaces={"w": W_NS})]
    assert len(grid_vals) == 2 and grid_vals[1] > grid_vals[0] * 4

    # Test horizontal gridSpan merging on headless
    pm = tmp_path / "merged.docx"
    doc = Document()
    tbl = doc.add_table(rows=2, cols=3)
    tbl.cell(0, 0).merge(tbl.cell(0, 1))
    doc.save(str(pm))
    DocxEngine.format_table_grid(str(pm), table_indices=[0], col_widths=[2.0, 3.0, 5.0])
    with zipfile.ZipFile(pm, "r") as zf:
        xml_m = etree.fromstring(zf.read("word/document.xml"))
    tm = xml_m.find("w:body/w:tbl", namespaces={"w": W_NS})
    m_grid = [int(gc.attrib[f"{{{W_NS}}}w"]) for gc in tm.findall("w:tblGrid/w:gridCol", namespaces={"w": W_NS})]
    first_tcw = int(tm.findall("w:tr", namespaces={"w": W_NS})[0].findall("w:tc", namespaces={"w": W_NS})[0].find("w:tcPr/w:tcW", namespaces={"w": W_NS}).attrib[f"{{{W_NS}}}w"])
    assert first_tcw == m_grid[0] + m_grid[1]

    # Word COM mocked col_widths + non-uniform guard
    fake_doc = MagicMock()
    t_uni = MagicMock()
    t_uni.Uniform = True
    t_uni.Columns.Count = 2
    t_uni.Rows.Count = 1
    fake_doc.Tables.Count = 1
    fake_doc.Tables.Item.return_value = t_uni
    LiveWordEngine.format_table_grid(fake_doc, tmp_path / "w.docx", col_widths=[2.0, 8.0])
    assert t_uni.Columns.Item.call_count == 2

    t_uni.Uniform = False
    with pytest.raises(ValueError, match="merged cells"):
        LiveWordEngine.format_table_grid(fake_doc, tmp_path / "w.docx", col_widths=[2.0, 8.0])


def test_metadata_schema_parity_headless_and_word_mocked(tmp_path: Path):
    p = tmp_path / "meta.docx"
    DocxEngine.compose_document(str(p), [{"type": "paragraph", "text": "Hello"}])
    h_meta = DocxEngine.read_document(str(p), mode="metadata")

    fake_doc = MagicMock()
    fake_doc.Tables.Count = 0
    fake_doc.Paragraphs.Count = 1
    fake_doc.Content.End = 6
    fake_doc.BuiltInDocumentProperties.Item.return_value.Value = "TestVal"
    w_meta = LiveWordEngine.read_document(fake_doc, p, mode="metadata")
    assert set(h_meta.keys()) == set(w_meta.keys())


def test_headless_set_header_footer_and_read_comments(tmp_path: Path):
    p = tmp_path / "hf.docx"
    doc = Document()
    doc.add_paragraph("Cover page")
    doc.add_section()
    doc.add_paragraph("Body page")
    doc.save(str(p))

    res = DocxEngine.set_header_footer(
        str(p),
        header_text="My Header",
        footer_text="My Footer",
        page_numbers="bottom_center",
        include_total_pages=True,
        different_first_page=True,
        section_index=1,
    )
    assert res["sections_updated"] == [1]

    reloaded = Document(str(p))
    assert reloaded.sections[1].different_first_page_header_footer is True
    assert reloaded.sections[1].header.is_linked_to_previous is False
    assert "My Header" in reloaded.sections[1].header.paragraphs[0].text
    ftr_xml = etree.tostring(reloaded.sections[1].footer._element, encoding="unicode")
    assert "PAGE" in ftr_xml and "NUMPAGES" in ftr_xml

    # Inject synthetic word/comments.xml and anchor in document.xml
    with zipfile.ZipFile(p, "r") as zin:
        buf = {name: zin.read(name) for name in zin.namelist()}
    doc_xml = etree.fromstring(buf["word/document.xml"])
    body = doc_xml.find("w:body", namespaces={"w": W_NS})
    p0 = body.find("w:p", namespaces={"w": W_NS})
    p0.insert(0, etree.fromstring(f'<w:commentRangeStart xmlns:w="{W_NS}" w:id="1"/>'))
    p0.append(etree.fromstring(f'<w:commentRangeEnd xmlns:w="{W_NS}" w:id="1"/>'))
    buf["word/document.xml"] = etree.tostring(doc_xml, xml_declaration=True, encoding="utf-8", standalone=True)
    buf["word/comments.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<w:comments xmlns:w="{W_NS}">'
        f'<w:comment w:id="1" w:author="Reviewer" w:date="2026-12-29T10:00:00Z">'
        f'<w:p><w:r><w:t>Tighten this intro.</w:t></w:r></w:p>'
        f'</w:comment></w:comments>'
    ).encode("utf-8")
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in buf.items():
            zout.writestr(name, data)
    p.write_bytes(out.getvalue())

    c_res = DocxEngine.read_document(str(p), mode="comments")
    assert c_res["total_comments"] == 1
    assert c_res["comments"][0]["author"] == "Reviewer"
    assert c_res["comments"][0]["text"] == "Tighten this intro."
    assert "Cover page" in c_res["comments"][0]["target_snippet"]


def test_package_metadata_and_compat_shims():
    assert docx_pilot.__version__ == "0.1.0"
    assert callable(server.main)
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        import importlib
        import sys
        for mod_name in ("src.oxml_engine", "src.live_engine", "src.server"):
            sys.modules.pop(mod_name, None)
        shim_oxml = importlib.import_module("src.oxml_engine")
        assert shim_oxml.DocxEngine is DocxEngine
        assert any(issubclass(w.category, DeprecationWarning) for w in caught)


def test_uno_roadmap_features(tmp_path_factory: pytest.TempPathFactory, tmp_path: Path):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not HAS_UNO or not soffice:
        pytest.skip("LibreOffice and PyUNO required.")

    profile_dir = tmp_path_factory.mktemp("lo_roadmap_profile")
    port = _find_free_port()
    proc = subprocess.Popen(
        [
            soffice, "--headless", "--norestore", "--nolockcheck",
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

    try:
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
            pytest.skip("Could not connect to LibreOffice UNO listener.")

        doc_path = (tmp_path / "lo_roadmap.docx").resolve()
        DocxEngine.compose_document(
            str(doc_path),
            [
                {"type": "paragraph", "text": "First paragraph"},
                {"type": "table", "headers": ["No", "Description"], "rows": [["1", "Item"]]},
                {"type": "paragraph", "text": "Second alpha paragraph"},
            ],
        )

        def _load():
            ctx = get_remote_context()
            desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            return desktop.loadComponentFromURL(doc_path.as_uri(), "_blank", 0, ())

        uno_doc = uno_worker.run(_load)
        try:
            # 1. Pagination & search
            sliced = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="full", start_index=0, end_index=0)
            assert "[p:0]" in sliced and "[p:1]" not in sliced and "[table:0]" in sliced
            found = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="search", query="alpha")
            assert "[p:1]" in found

            # 2. Flat metadata schema parity
            h_meta = DocxEngine.read_document(str(doc_path), mode="metadata")
            l_meta = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="metadata")
            assert set(h_meta.keys()) == set(l_meta.keys())

            # 3. col_widths relative separator check
            LiveLibreOfficeEngine.format_table_grid(uno_doc, doc_path, col_widths=[3.0, 9.0])

            def _check_ratio():
                tbl = uno_doc.getTextTables().getByIndex(0)
                rel_sum = int(tbl.TableColumnRelativeSum)
                pos0 = int(tbl.TableColumnSeparators[0].Position)
                assert abs((pos0 / rel_sum) - 0.25) < 0.03

            uno_worker.run(_check_ratio)

            # 4. set_header_footer & section_index guard
            with pytest.raises(ValueError, match="Page Styles"):
                LiveLibreOfficeEngine.set_header_footer(uno_doc, doc_path, header_text="Bad", section_index=1)
            hf_res = LiveLibreOfficeEngine.set_header_footer(
                uno_doc,
                doc_path,
                header_text="LO Header",
                footer_text="LO Footer",
                page_numbers="bottom_center",
                include_total_pages=True,
                different_first_page=True,
            )
            assert hf_res["status"] == "success"

            # 5. read comments mode
            c_res = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="comments")
            assert c_res["total_comments"] == 0 and c_res["comments"] == []
            uno_worker.run(lambda: uno_doc.store())
        finally:
            uno_worker.run(lambda: uno_doc.close(True))
    finally:
        mp.undo()
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()
