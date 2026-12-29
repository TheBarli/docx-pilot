"""Regression tests for data-safety P0 fixes, table indexing, backups, and backend parity."""

from __future__ import annotations

import inspect
import io
import os
import shutil
import socket
import subprocess
import time
import zipfile
from pathlib import Path
from unittest.mock import MagicMock

import pytest
from docx import Document
from lxml import etree

from docx_pilot.core.constants import M_NS, W_NS
from docx_pilot.live.engine import LiveWordEngine
from docx_pilot.live_lo.engine import LiveLibreOfficeEngine
from docx_pilot.live_lo.router import get_remote_context
from docx_pilot.live_lo.worker import HAS_UNO, uno_worker
from docx_pilot.oxml_engine import DocxEngine
from docx_pilot import server

# Minimal valid 1x1 PNG bytes
_TINY_PNG = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
    b"\x00\x00\x03\x01\x01\x00\x18\xdd\x8d\xb0\x00\x00\x00\x00IEND\xaeB`\x82"
)


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def _write_body_xml(docx_path: Path, body_inner_xml: str) -> None:
    """Replace word/document.xml body children with custom OpenXML fragments."""
    with open(docx_path, "rb") as fh:
        src = io.BytesIO(fh.read())
    with zipfile.ZipFile(src, "r") as zin:
        names = zin.namelist()
        doc_xml = etree.fromstring(zin.read("word/document.xml"))
        body = doc_xml.find("w:body", namespaces={"w": W_NS})
        sect_pr = body.find("w:sectPr", namespaces={"w": W_NS})
        for child in list(body):
            body.remove(child)
        frag = etree.fromstring(
            f'<w:body xmlns:w="{W_NS}" xmlns:m="{M_NS}">{body_inner_xml}</w:body>'
        )
        for child in list(frag):
            body.append(child)
        if sect_pr is not None:
            body.append(sect_pr)
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in names:
                if item == "word/document.xml":
                    zout.writestr(item, etree.tostring(doc_xml, xml_declaration=True, encoding="utf-8", standalone=True))
                else:
                    zout.writestr(item, zin.read(item))
    docx_path.write_bytes(out.getvalue())


def _read_doc_xml(docx_path: Path) -> etree._Element:
    with zipfile.ZipFile(docx_path, "r") as zf:
        return etree.fromstring(zf.read("word/document.xml"))


def _make_base_docx(tmp_path: Path, name: str = "base.docx") -> Path:
    p = tmp_path / name
    Document().save(str(p))
    return p


def test_clean_structure_preserves_math_ole_fields_bookmarks_and_breaks(tmp_path: Path):
    p = _make_base_docx(tmp_path, "preserve_nodes.docx")
    _write_body_xml(
        p,
        """
        <w:p><m:oMathPara><m:oMath><m:r><m:t>E=mc2</m:t></m:r></m:oMath></m:oMathPara></w:p>
        <w:p><w:r><w:object/></w:r></w:p>
        <w:p><w:fldSimple w:instr="PAGE"/></w:p>
        <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>
        <w:p><w:bookmarkStart w:id="1" w:name="bm1"/><w:bookmarkEnd w:id="1"/></w:p>
        <w:p><w:r><w:br w:type="column"/></w:r></w:p>
        <w:p><w:r><w:br/></w:r></w:p>
        <w:p><w:r><w:t>   </w:t></w:r></w:p>
        <w:p/>
        <w:tbl><w:tr><w:tc><w:p><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p></w:tc></w:tr></w:tbl>
        <w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
        """,
    )

    res = DocxEngine.clean_structure(str(p))
    assert res["empty_paragraphs_removed"] == 2
    assert res["empty_tables_removed"] == 1

    doc_xml = _read_doc_xml(p)
    body = doc_xml.find("w:body", namespaces={"w": W_NS})
    assert len(body.findall("w:p", namespaces={"w": W_NS})) == 7
    assert len(body.findall("w:tbl", namespaces={"w": W_NS})) == 1
    assert doc_xml.findall(f".//{{{M_NS}}}oMathPara")
    assert doc_xml.findall(".//w:object", namespaces={"w": W_NS})
    assert doc_xml.findall(".//w:fldSimple", namespaces={"w": W_NS})
    assert doc_xml.findall(".//w:bookmarkStart", namespaces={"w": W_NS})


def test_clean_structure_image_table_rules_and_pict_support(tmp_path: Path):
    # 1. Default False leaves 2x2 image grid + short captions intact
    grid_p = _make_base_docx(tmp_path, "grid.docx")
    grid_xml = """
        <w:tbl>
          <w:tr>
            <w:tc><w:p><w:r><w:drawing/></w:r></w:p><w:p><w:r><w:t>(a) A</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:drawing/></w:r></w:p><w:p><w:r><w:t>(b) B</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>c</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>d</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
    """
    _write_body_xml(grid_p, grid_xml)
    res_default = DocxEngine.clean_structure(str(grid_p))
    assert res_default["images_extracted_from_tables"] == 0
    res_opt_in = DocxEngine.clean_structure(str(grid_p), extract_single_image_tables=True)
    assert res_opt_in["images_extracted_from_tables"] == 0
    xml_after = _read_doc_xml(grid_p)
    assert len(xml_after.findall(".//w:tbl", namespaces={"w": W_NS})) == 1
    assert "(a) A" in etree.tostring(xml_after, encoding="unicode")
    assert "(b) B" in etree.tostring(xml_after, encoding="unicode")

    # 2. 1x1 table with drawing + text is NOT extracted even when opt-in
    cap_p = _make_base_docx(tmp_path, "cap1x1.docx")
    _write_body_xml(
        cap_p,
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:drawing/></w:r></w:p><w:p><w:r><w:t>Fig 1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
    )
    assert DocxEngine.clean_structure(str(cap_p), extract_single_image_tables=True)["images_extracted_from_tables"] == 0

    # 3. 1x1 table with exactly one w:pict and NO text IS unwrapped with image preserved
    pict_p = _make_base_docx(tmp_path, "pict1x1.docx")
    _write_body_xml(
        pict_p,
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:pict/></w:r></w:p></w:tc></w:tr></w:tbl>',
    )
    res_pict = DocxEngine.clean_structure(str(pict_p), extract_single_image_tables=True)
    assert res_pict["images_extracted_from_tables"] == 1
    pict_xml = _read_doc_xml(pict_p)
    assert len(pict_xml.findall(".//w:tbl", namespaces={"w": W_NS})) == 0
    assert len(pict_xml.findall(".//w:pict", namespaces={"w": W_NS})) == 1


def test_format_table_grid_matches_top_level_index_with_nested_table(tmp_path: Path):
    p = _make_base_docx(tmp_path, "nested_tbl.docx")
    _write_body_xml(
        p,
        """
        <w:tbl>
          <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
          <w:tr><w:tc>
            <w:p><w:r><w:t>OUTER</w:t></w:r></w:p>
            <w:tbl>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:p><w:r><w:t>NESTED</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
          </w:tc></w:tr>
        </w:tbl>
        <w:p><w:r><w:t>Gap</w:t></w:r></w:p>
        <w:tbl>
          <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
          <w:tr><w:tc><w:p><w:r><w:t>SECOND</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>
        """,
    )

    read_res = DocxEngine.read_document(str(p), mode="table", table_index=1)
    assert read_res["matrix"][0][0] == "SECOND"

    fmt_res = DocxEngine.format_table_grid(str(p), table_indices=[1], header_shading="AABBCC")
    assert fmt_res["total_tables"] == 2
    assert fmt_res["tables_formatted"] == 1

    doc_xml = _read_doc_xml(p)
    body = doc_xml.find("w:body", namespaces={"w": W_NS})
    top_tables = body.findall("w:tbl", namespaces={"w": W_NS})
    nested_tbl = top_tables[0].find(".//w:tbl", namespaces={"w": W_NS})
    nested_shd = nested_tbl.findall(".//w:shd", namespaces={"w": W_NS})
    second_shd = top_tables[1].findall(".//w:shd", namespaces={"w": W_NS})
    assert all(s.attrib.get(f"{{{W_NS}}}fill") != "AABBCC" for s in nested_shd)
    assert any(s.attrib.get(f"{{{W_NS}}}fill") == "AABBCC" for s in second_shd)


def test_create_backup_does_not_delete_prefix_sibling_backups(tmp_path: Path):
    docs_dir = tmp_path / "documents"
    backup_dir = docs_dir / ".backups"
    backup_dir.mkdir(parents=True)

    target = docs_dir / "laporan.docx"
    target.write_bytes(b"main")
    sibling = docs_dir / "laporan_revisi.docx"
    sibling.write_bytes(b"rev")

    for i in range(5):
        f = backup_dir / f"laporan_revisi_20260101_00000{i}_000000.docx"
        f.write_bytes(b"sib")
        os.utime(f, (100 + i, 100 + i))

    for i in range(server.BACKUP_KEEP + 3):
        f = backup_dir / f"laporan_20260101_0001{i:02d}_000000.docx"
        f.write_bytes(b"old")
        os.utime(f, (200 + i, 200 + i))

    created = server.create_backup(target)
    assert created is not None and created.exists()

    remaining_siblings = sorted(backup_dir.glob("laporan_revisi_*.docx"))
    remaining_main = sorted(
        p for p in backup_dir.glob("laporan_*.docx") if not p.name.startswith("laporan_revisi_")
    )
    assert len(remaining_siblings) == 5
    assert len(remaining_main) == server.BACKUP_KEEP


def test_headless_normalize_all_colors_black_preserves_hyperlinks(tmp_path: Path):
    p = tmp_path / "hl_colors.docx"
    DocxEngine.compose_document(
        str(p),
        [
            {"type": "paragraph", "text": "Plain text with [Docs](https://example.com) link."},
        ],
        create_if_missing=True,
    )
    # Give plain run an explicit red color
    doc_xml = _read_doc_xml(p)
    for r in doc_xml.findall(".//w:body/w:p/w:r", namespaces={"w": W_NS}):
        rPr = etree.SubElement(r, f"{{{W_NS}}}rPr")
        c = etree.SubElement(rPr, f"{{{W_NS}}}color")
        c.attrib[f"{{{W_NS}}}val"] = "FF0000"
    with zipfile.ZipFile(p, "r") as zin:
        buf = {name: zin.read(name) for name in zin.namelist()}
    buf["word/document.xml"] = etree.tostring(doc_xml, xml_declaration=True, encoding="utf-8", standalone=True)
    with zipfile.ZipFile(p, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in buf.items():
            zout.writestr(name, data)

    DocxEngine.clean_structure(str(p), normalize_all_colors_black=True, remove_empty_paragraphs=False)
    after = _read_doc_xml(p)
    body_colors = [c.attrib.get(f"{{{W_NS}}}val") for c in after.findall(".//w:body/w:p/w:r/w:rPr/w:color", namespaces={"w": W_NS})]
    hl_colors = [c.attrib.get(f"{{{W_NS}}}val") for c in after.findall(".//w:hyperlink//w:color", namespaces={"w": W_NS})]
    assert body_colors and all(v == "000000" for v in body_colors)
    assert hl_colors and all(v == "0563C1" for v in hl_colors)


def test_word_com_image_actions_and_hyperlink_color_preserve_mocked(tmp_path: Path):
    img = tmp_path / "pixel.png"
    img.write_bytes(_TINY_PNG)

    fake_doc = MagicMock()
    fake_doc.Tables.Count = 0
    fake_doc.Paragraphs.Count = 1
    fake_doc.Content.End = 10
    hl_rng = MagicMock()
    hl_rng.Font.Color = 0xC16305
    fake_doc.Hyperlinks.Count = 1
    fake_doc.Hyperlinks.Item.return_value.Range = hl_rng

    LiveWordEngine.clean_structure(
        fake_doc,
        tmp_path / "w_hl.docx",
        remove_empty_paragraphs=False,
        remove_empty_tables=False,
        max_consecutive_breaks=None,
        normalize_all_colors_black=True,
    )
    assert fake_doc.Content.Font.Color == 0
    assert hl_rng.Font.Color == 0xC16305

    # compose_document type: image
    p_mock = MagicMock()
    p_mock.Range.Start = 0
    p_mock.Range.End = 1
    fake_doc.Paragraphs.Add.return_value = p_mock
    fake_doc.Paragraphs.Item.return_value = p_mock
    res_c = LiveWordEngine.compose_document(
        fake_doc,
        tmp_path / "w_img.docx",
        actions=[{"type": "image", "image_path": str(img), "width_inches": 2.0, "align": "center"}],
    )
    assert "Added Image" in res_c["actions_executed"][0]
    assert fake_doc.InlineShapes.AddPicture.called

    # mutate_element replace / insert_after with type: image
    fake_doc.InlineShapes.AddPicture.reset_mock()
    for act in ("replace", "insert_before", "insert_after"):
        res_m = LiveWordEngine.mutate_element(
            fake_doc,
            tmp_path / "w_img.docx",
            target_index=0,
            action=act,
            content={"type": "image", "image_path": str(img), "width_inches": 1.5},
        )
        assert res_m["status"] == "success"
    assert fake_doc.InlineShapes.AddPicture.call_count == 3


def test_server_docstrings_and_defaults():
    compose_doc = server.compose_document.__doc__ or ""
    mutate_doc = server.mutate_element.__doc__ or ""
    assert '"image"' in compose_doc and '"hyperlink"' in compose_doc
    assert '"image"' in mutate_doc and '"hyperlink"' in mutate_doc
    sig = inspect.signature(server.clean_structure)
    assert sig.parameters["extract_single_image_tables"].default is False


def test_uno_full_order_hyperlink_color_and_image_mutate(tmp_path_factory: pytest.TempPathFactory, tmp_path: Path):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not HAS_UNO or not soffice:
        pytest.skip("LibreOffice and PyUNO required.")

    img = tmp_path / "pixel.png"
    img.write_bytes(_TINY_PNG)
    profile_dir = tmp_path_factory.mktemp("lo_safety_profile")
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

        doc_path = (tmp_path / "lo_safety.docx").resolve()
        DocxEngine.compose_document(
            str(doc_path),
            [
                {"type": "paragraph", "text": "Intro paragraph."},
                {"type": "table", "headers": ["H1"], "rows": [["V1"]]},
                {"type": "paragraph", "text": "After table with [Example](https://example.com) link."},
            ],
        )

        def _load():
            ctx = get_remote_context()
            desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            return desktop.loadComponentFromURL(doc_path.as_uri(), "_blank", 0, ())

        uno_doc = uno_worker.run(_load)
        try:
            # 1. mode="full" preserves document order
            full_md = LiveLibreOfficeEngine.read_document(uno_doc, doc_path, mode="full")
            assert full_md.index("Intro paragraph.") < full_md.index("[table:0]") < full_md.index("After table")

            # 2. normalize_all_colors_black preserves hyperlink color
            def _make_intro_red():
                pe = uno_doc.getText().createEnumeration()
                p0 = pe.nextElement()
                cur = uno_doc.getText().createTextCursorByRange(p0.getStart())
                cur.gotoRange(p0.getEnd(), True)
                cur.setPropertyValue("CharColor", 0xFF0000)

            uno_worker.run(_make_intro_red)
            LiveLibreOfficeEngine.clean_structure(
                uno_doc,
                doc_path,
                remove_empty_paragraphs=False,
                remove_empty_tables=False,
                max_consecutive_breaks=None,
                normalize_all_colors_black=True,
            )

            def _check_colors():
                found_hl = False
                intro_color = None
                pe = uno_doc.getText().createEnumeration()
                while pe.hasMoreElements():
                    el = pe.nextElement()
                    if not el.supportsService("com.sun.star.text.Paragraph"):
                        continue
                    s = el.getString()
                    te = el.createEnumeration()
                    while te.hasMoreElements():
                        pt = te.nextElement()
                        if "Intro paragraph." in s and intro_color is None:
                            intro_color = pt.getPropertyValue("CharColor")
                        if pt.getPropertyValue("HyperLinkURL"):
                            found_hl = True
                            hl_color = pt.getPropertyValue("CharColor")
                            assert hl_color != 0x000000
                assert intro_color == 0x000000
                assert found_hl

            uno_worker.run(_check_colors)

            # 3. mutate_element with type: image (replace & insert_after)
            res_img = LiveLibreOfficeEngine.mutate_element(
                uno_doc, doc_path, target_index=0, action="insert_after",
                content={"type": "image", "image_path": str(img), "width_inches": 1.0},
            )
            assert res_img["status"] == "success"
            res_rep = LiveLibreOfficeEngine.mutate_element(
                uno_doc, doc_path, target_index=0, action="replace",
                content={"type": "image", "image_path": str(img), "width_inches": 1.5},
            )
            assert res_rep["status"] == "success"
            uno_worker.run(lambda: uno_doc.store())
        finally:
            uno_worker.run(lambda: uno_doc.close(True))

        with zipfile.ZipFile(doc_path, "r") as zf:
            media = [n for n in zf.namelist() if n.startswith("word/media/")]
        assert len(media) >= 1
    finally:
        mp.undo()
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()
