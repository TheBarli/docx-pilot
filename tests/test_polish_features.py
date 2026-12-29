"""Tests for hyperlinks, optional cell_alignment, live break cleanup, and WordOpenXML full/table modes."""

from __future__ import annotations

import shutil
import socket
import subprocess
import time
import zipfile
from pathlib import Path
from unittest.mock import MagicMock

import docx
import pytest
from lxml import etree

from docx_pilot.core.constants import W_NS
from docx_pilot.core.links import has_inline_links, parse_inline_links
from docx_pilot.core.media import render_pdf_pages
from docx_pilot.live.engine import LiveWordEngine
from docx_pilot.live_lo import HAS_UNO, LiveLibreOfficeEngine, uno_worker
from docx_pilot.live_lo.router import get_remote_context
from docx_pilot.oxml_engine import DocxEngine


def _docx_to_flat_opc(docx_path: Path) -> str:
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        styles_xml = zf.read("word/styles.xml").decode("utf-8")

    def _strip_decl(xml_text: str) -> str:
        if xml_text.startswith("<?xml"):
            return xml_text.split("?>", 1)[1].lstrip()
        return xml_text

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">\n'
        '  <pkg:part pkg:name="/word/document.xml">\n'
        f"    <pkg:xmlData>{_strip_decl(doc_xml)}</pkg:xmlData>\n"
        "  </pkg:part>\n"
        '  <pkg:part pkg:name="/word/styles.xml">\n'
        f"    <pkg:xmlData>{_strip_decl(styles_xml)}</pkg:xmlData>\n"
        "  </pkg:part>\n"
        "</pkg:package>"
    )


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def test_parse_inline_links_is_conservative():
    assert has_inline_links("See [p:0] and [Tempel tangkapan layar]") is False
    assert has_inline_links("Relative [doc](local.md) ignored") is False
    assert has_inline_links("Docs: [Python](https://python.org)!") is True
    assert parse_inline_links("See [p:0] and [Docs](https://example.com/a).") == [
        ("See [p:0] and ", None),
        ("Docs", "https://example.com/a"),
        (".", None),
    ]


def test_headless_hyperlinks_create_real_relationships(tmp_path: Path):
    doc_path = tmp_path / "links.docx"
    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "paragraph", "text": "Reference: [Python Docs](https://docs.python.org/3/) and [p:0]."},
            {"type": "hyperlink", "text": "ECMA-376", "url": "https://ecma-international.org/"},
        ],
    )
    DocxEngine.mutate_element(
        str(doc_path),
        target_index=0,
        action="insert_after",
        content={"type": "paragraph", "text": "Added [LO](https://www.libreoffice.org/)."},
    )

    with zipfile.ZipFile(doc_path, "r") as zf:
        doc_xml = etree.fromstring(zf.read("word/document.xml"))
        rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")

    links = doc_xml.findall(f".//{{{W_NS}}}hyperlink")
    assert len(links) == 3
    assert "https://docs.python.org/3/" in rels_xml
    assert "https://ecma-international.org/" in rels_xml
    assert "https://www.libreoffice.org/" in rels_xml
    loaded = docx.Document(str(doc_path))
    assert "[p:0]" in loaded.paragraphs[0].text


def test_headless_format_table_grid_cell_alignment_opt_in(tmp_path: Path):
    doc_path = tmp_path / "tbl_align.docx"
    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "table", "headers": ["Col A", "Col B"], "rows": [["One", "Two"]]},
        ],
    )

    # Default cell_alignment=None must not inject <w:jc>
    DocxEngine.format_table_grid(str(doc_path))
    with zipfile.ZipFile(doc_path, "r") as zf:
        xml_default = etree.fromstring(zf.read("word/document.xml"))
    assert xml_default.findall(f".//{{{W_NS}}}tbl//{{{W_NS}}}jc") == []

    # Explicit cell_alignment="left" injects <w:jc w:val="left"/>
    DocxEngine.format_table_grid(str(doc_path), cell_alignment="left")
    with zipfile.ZipFile(doc_path, "r") as zf:
        xml_left = etree.fromstring(zf.read("word/document.xml"))
    jc_vals = [el.get(f"{{{W_NS}}}val") for el in xml_left.findall(f".//{{{W_NS}}}tbl//{{{W_NS}}}jc")]
    assert jc_vals and all(v == "left" for v in jc_vals)


def test_word_openxml_full_and_table_exact_parity(tmp_path: Path):
    doc_path = tmp_path / "full_tbl.docx"
    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "heading", "text": "Title", "level": 1},
            {"type": "paragraph", "text": "Body paragraph with text."},
            {"type": "table", "headers": ["Metric", "Value"], "rows": [["RAM", "16GB"], ["CPU", "8 cores"]]},
            {"type": "paragraph", "text": "After table."},
        ],
    )
    fake_doc = MagicMock()
    fake_doc.Content.WordOpenXML = _docx_to_flat_opc(doc_path)

    h_full = DocxEngine.read_document(str(doc_path), mode="full")
    l_full = LiveWordEngine.read_document(fake_doc, str(doc_path), mode="full")
    assert l_full == h_full

    h_tbl = DocxEngine.read_document(str(doc_path), mode="table", table_index=0)
    l_tbl = LiveWordEngine.read_document(fake_doc, str(doc_path), mode="table", table_index=0)
    assert l_tbl == h_tbl

    with pytest.raises(IndexError):
        LiveWordEngine.read_document(fake_doc, str(doc_path), mode="table", table_index=5)


def test_word_com_hyperlink_and_clean_breaks_mocked(tmp_path: Path, monkeypatch):
    fake_doc = MagicMock()
    fake_doc.TrackRevisions = False
    para_rng = MagicMock(Start=0, End=1)
    fake_para = MagicMock(Range=para_rng)
    fake_doc.Paragraphs.Add.return_value = fake_para
    fake_doc.Range.side_effect = lambda s, e: MagicMock(Start=s, End=e)
    fake_doc.Content.End = 10

    LiveWordEngine.compose_document(
        fake_doc,
        tmp_path / "w_links.docx",
        actions=[{"type": "hyperlink", "text": "Docs", "url": "https://example.com"}],
    )
    assert fake_doc.Hyperlinks.Add.called

    # Test max_consecutive_breaks cleanup in LiveWordEngine.clean_structure
    b1 = MagicMock()
    b1.Range.Information.return_value = False
    b1.Range.Text = "\x0c\r"
    b2 = MagicMock()
    b2.Range.Information.return_value = False
    b2.Range.Text = "\x0c\r"
    body_p = MagicMock()
    body_p.Range.Information.return_value = False
    body_p.Range.Text = "Text\r"
    paras = {1: b1, 2: b2, 3: body_p}

    fake_doc2 = MagicMock()
    fake_doc2.Tables.Count = 0
    fake_doc2.Paragraphs.Count = 3
    fake_doc2.Paragraphs.Item.side_effect = lambda i: paras[i]
    res = LiveWordEngine.clean_structure(
        fake_doc2,
        tmp_path / "w_breaks.docx",
        remove_empty_paragraphs=False,
        remove_empty_tables=False,
        max_consecutive_breaks=1,
    )
    assert res["page_breaks_cleaned"] == 1
    b2.Range.Delete.assert_called_once()


def test_word_clean_structure_preserves_page_breaks(tmp_path: Path):
    def _make_para(text: str, start: int, end: int) -> MagicMock:
        p = MagicMock()
        p.Range.Information.return_value = False
        p.Range.Text = text
        p.Range.Start = start
        p.Range.End = end
        p.Range.InlineShapes.Count = 0
        p.Range.ShapeRange.Count = 0
        return p

    b1 = _make_para("\x0c\r", 0, 2)
    b2 = _make_para("\x0c\r", 2, 4)
    empty_p = _make_para("\r", 4, 5)
    body_p = _make_para("Text\r", 5, 10)
    paras = {1: b1, 2: b2, 3: empty_p, 4: body_p}

    fake_doc = MagicMock()
    fake_doc.Tables.Count = 0
    fake_doc.Content.End = 10
    fake_doc.Paragraphs.Count = 4
    fake_doc.Paragraphs.Item.side_effect = lambda i: paras[i]

    res = LiveWordEngine.clean_structure(
        fake_doc,
        tmp_path / "w_preserve_breaks.docx",
        remove_empty_paragraphs=True,
        remove_empty_tables=False,
        max_consecutive_breaks=1,
    )
    assert res["empty_paragraphs_removed"] == 1
    assert res["page_breaks_cleaned"] == 1
    b1.Range.Delete.assert_not_called()
    b2.Range.Delete.assert_called_once()
    empty_p.Range.Delete.assert_called_once()
    body_p.Range.Delete.assert_not_called()


def test_render_pdf_pages_missing_pdftoppm(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(shutil, "which", lambda cmd: None)
    with pytest.raises(RuntimeError, match="pdftoppm"):
        render_pdf_pages(tmp_path / "a.pdf", tmp_path, "a", dpi=100)


def test_uno_hyperlinks_cell_alignment_and_break_cleanup(tmp_path_factory: pytest.TempPathFactory, tmp_path: Path):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not HAS_UNO or not soffice:
        pytest.skip("LibreOffice and PyUNO required.")

    profile_dir = tmp_path_factory.mktemp("lo_polish_profile")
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

        doc_path = (tmp_path / "lo_polish.docx").resolve()
        DocxEngine.compose_document(
            str(doc_path),
            [{"type": "table", "headers": ["A", "B"], "rows": [["1", "2"]]}],
        )

        def _run():
            ctx = get_remote_context()
            desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            return desktop.loadComponentFromURL(doc_path.as_uri(), "_blank", 0, ())

        uno_doc = uno_worker.run(_run)
        try:
            LiveLibreOfficeEngine.compose_document(
                uno_doc,
                doc_path,
                actions=[
                    {"type": "hyperlink", "text": "LibreOffice", "url": "https://www.libreoffice.org/"},
                    {"type": "page_break"},
                    {"type": "page_break"},
                    {"type": "paragraph", "text": "After breaks."},
                ],
            )
            LiveLibreOfficeEngine.format_table_grid(uno_doc, doc_path, cell_alignment="left")
            clean_res = LiveLibreOfficeEngine.clean_structure(
                uno_doc,
                doc_path,
                remove_empty_paragraphs=False,
                remove_empty_tables=False,
                max_consecutive_breaks=1,
            )
            assert clean_res["page_breaks_cleaned"] >= 1
            uno_worker.run(lambda: uno_doc.store())
        finally:
            uno_worker.run(lambda: uno_doc.close(True))

        with zipfile.ZipFile(doc_path, "r") as zf:
            rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")
            doc_xml = etree.fromstring(zf.read("word/document.xml"))
        assert "https://www.libreoffice.org/" in rels_xml
        jc_vals = [el.get(f"{{{W_NS}}}val") for el in doc_xml.findall(f".//{{{W_NS}}}tbl//{{{W_NS}}}jc")]
        assert jc_vals and all(v in ("left", "start") for v in jc_vals)
    finally:
        mp.undo()
        proc.terminate()
        proc.wait(timeout=5)
