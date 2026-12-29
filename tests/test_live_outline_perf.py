"""Tests for fast single-call WordOpenXML outline extraction and COM fallback."""

from __future__ import annotations

import time
import zipfile
from pathlib import Path
from unittest.mock import MagicMock

from lxml import etree

from docx_pilot.core.constants import W_NS
from docx_pilot.live.engine import LiveWordEngine
from docx_pilot.oxml_engine import DocxEngine


def _docx_to_flat_opc(docx_path: Path) -> str:
    """Pack word/document.xml and word/styles.xml from a .docx into Word Flat OPC XML."""
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        styles_xml = zf.read("word/styles.xml").decode("utf-8")

    # Strip XML declaration from embedded parts
    def _strip_decl(xml_text: str) -> str:
        if xml_text.startswith("<?xml"):
            return xml_text.split("?>", 1)[1].lstrip()
        return xml_text

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">\n'
        '  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">\n'
        f"    <pkg:xmlData>{_strip_decl(doc_xml)}</pkg:xmlData>\n"
        "  </pkg:part>\n"
        '  <pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">\n'
        f"    <pkg:xmlData>{_strip_decl(styles_xml)}</pkg:xmlData>\n"
        "  </pkg:part>\n"
        "</pkg:package>"
    )


def _clean_lines(text: str) -> list[str]:
    return [line.rstrip() for line in text.splitlines() if not line.startswith("[backend:")]


def test_word_openxml_outline_exact_parity_short_and_large(tmp_path: Path):
    short_doc = tmp_path / "short.docx"
    DocxEngine.compose_document(
        str(short_doc),
        [
            {"type": "heading", "text": "Executive Summary", "level": 1},
            {"type": "paragraph", "text": "Intro paragraph."},
            {"type": "paragraph", "text": ""},
            {"type": "heading", "text": "Technical Specs", "level": 2},
            {"type": "table", "headers": ["Param", "Value"], "rows": [["RAM", "16GB"]]},
            {"type": "paragraph", "text": "Closing remarks."},
        ],
    )

    large_doc = tmp_path / "large.docx"
    large_actions = []
    for sec in range(1, 15):
        large_actions.append({"type": "heading", "text": f"Chapter {sec}: Architecture", "level": 1})
        for p_i in range(1, 4):
            large_actions.append({"type": "paragraph", "text": f"Chapter {sec} body {p_i}."})
        if sec % 3 == 0:
            large_actions.append({"type": "table", "headers": ["Col1", "Col2"], "rows": [["A", "B"]]})
    DocxEngine.compose_document(str(large_doc), large_actions)

    for doc_path in (short_doc, large_doc):
        headless_out = DocxEngine.read_document(str(doc_path), mode="outline")
        fake_doc = MagicMock()
        fake_doc.Content.WordOpenXML = _docx_to_flat_opc(doc_path)
        live_out = LiveWordEngine.read_document(fake_doc, str(doc_path), mode="outline")
        assert _clean_lines(live_out) == _clean_lines(headless_out)


def test_word_openxml_outline_skips_tracked_deleted_paragraphs(tmp_path: Path):
    doc_path = tmp_path / "tracked_del.docx"
    DocxEngine.compose_document(
        str(doc_path),
        [
            {"type": "heading", "text": "Doc Title", "level": 1},
            {"type": "paragraph", "text": "Keep paragraph 1."},
            {"type": "paragraph", "text": "Delete me completely."},
            {"type": "paragraph", "text": "Keep paragraph 2 with inline deletion."},
        ],
    )
    flat_opc = _docx_to_flat_opc(doc_path)
    root = etree.fromstring(flat_opc.encode("utf-8"))
    w = f"{{{W_NS}}}"
    body = root.find(f".//{w}body")
    paras = body.findall(f"{w}p")

    # Convert p[2] into a fully tracked-deleted paragraph (<w:pPr><w:rPr><w:del/></w:rPr></w:pPr> + <w:del>)
    p2 = paras[2]
    for child in list(p2):
        p2.remove(child)
    ppr = etree.SubElement(p2, f"{w}pPr")
    rpr = etree.SubElement(ppr, f"{w}rPr")
    etree.SubElement(rpr, f"{w}del")
    del_el = etree.SubElement(p2, f"{w}del")
    r_del = etree.SubElement(del_el, f"{w}r")
    dt = etree.SubElement(r_del, f"{w}delText")
    dt.text = "Delete me completely."

    # Add an inline <w:del> to p[3] while keeping its visible text
    p3 = paras[3]
    del_inline = etree.SubElement(p3, f"{w}del")
    r_in = etree.SubElement(del_inline, f"{w}r")
    dt_in = etree.SubElement(r_in, f"{w}delText")
    dt_in.text = " REMOVED_SPAN"

    fake_doc = MagicMock()
    fake_doc.Content.WordOpenXML = etree.tostring(root, encoding="unicode")
    out = LiveWordEngine.read_document(fake_doc, str(doc_path), mode="outline")

    assert "Delete me completely" not in out
    assert "REMOVED_SPAN" not in out
    assert "- **Total Paragraphs**: 3 (indices: [p:0] to [p:2])" in out
    assert "`[p:0]` **(Heading 1)**: \"Doc Title\"" in out
    assert "`[p:1]` **(Normal)**: \"Keep paragraph 1.\"" in out
    assert "`[p:2]` **(Normal)**: \"Keep paragraph 2 with inline deletion.\"" in out


def test_word_openxml_outline_1000_paragraphs_single_com_call(tmp_path: Path):
    doc_path = tmp_path / "perf_1000.docx"
    actions = []
    for h_i in range(1, 21):
        actions.append({"type": "heading", "text": f"Major Section {h_i}", "level": 1})
        for p_i in range(1, 50):
            actions.append({"type": "paragraph", "text": f"Body paragraph {p_i} in section {h_i}."})
        if h_i % 5 == 0:
            actions.append({"type": "table", "headers": ["Metric", "Value"], "rows": [["QPS", "1000"]]})
    DocxEngine.compose_document(str(doc_path), actions)
    flat_xml = _docx_to_flat_opc(doc_path)

    com_calls = 0

    class SlowContent:
        @property
        def WordOpenXML(self) -> str:
            nonlocal com_calls
            com_calls += 1
            time.sleep(0.01)  # simulate realistic Word COM IPC round-trip
            return flat_xml

    class FakeDoc:
        Content = SlowContent()

        @property
        def Paragraphs(self):
            raise AssertionError("Slow COM Paragraphs traversal should not be called when WordOpenXML succeeds")

    t0 = time.perf_counter()
    out = LiveWordEngine.read_document(FakeDoc(), str(doc_path), mode="outline")
    elapsed = time.perf_counter() - t0

    assert com_calls == 1
    assert elapsed < 0.5
    assert "Major Section 1" in out
    assert "Major Section 20" in out
    assert "[table:0]" in out
    assert "[table:3]" in out


def test_word_outline_falls_back_to_com_when_openxml_unavailable(tmp_path: Path):
    class BrokenContent:
        @property
        def WordOpenXML(self):
            raise RuntimeError("WordOpenXML unsupported")

    p1 = MagicMock()
    p1.Style.NameLocal = "Heading 1"
    p1.Range.Text = "Fallback Heading\r"

    p2 = MagicMock()
    p2.Style.NameLocal = "Normal"
    p2.Range.Text = "Fallback body.\r"

    fake_doc = MagicMock()
    fake_doc.Content = BrokenContent()
    fake_doc.Paragraphs.Count = 2
    fake_doc.Paragraphs.Item.side_effect = lambda idx: p1 if idx == 1 else p2
    fake_doc.Tables.Count = 0
    fake_doc.Revisions.Count = 0
    fake_doc.GetCrossReferenceItems.return_value = ()

    out = LiveWordEngine.read_document(fake_doc, str(tmp_path / "fallback.docx"), mode="outline")
    assert "`[p:0]` **(Heading 1)**: \"Fallback Heading\"" in out
    assert "`[p:1]` **(Normal)**: \"Fallback body.\"" in out
