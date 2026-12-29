"""Unit tests for LibreOffice UNO worker, routing utilities, and mocked COM insert_image."""

from __future__ import annotations

import struct
import time
import zlib
from pathlib import Path
from unittest.mock import MagicMock

import pytest

from docx_pilot.core.exceptions import LiveWordError
from docx_pilot.core.paths import has_word_lock_file, uno_url_to_path
from docx_pilot.live.engine import LiveWordEngine
from docx_pilot.live.router import pick_backend
from docx_pilot.live_lo.router import get_lo_uno_url
from docx_pilot.live_lo.worker import UnoWorker


def _write_tiny_png(path: Path, width: int = 8, height: int = 8) -> None:
    def _chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    raw_rows = b"".join(b"\x00" + (b"\x20\x80\xe0" * width) for _ in range(height))
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(raw_rows)) + _chunk(b"IEND", b"")
    path.write_bytes(png)


class TestUnoWorker:
    def test_basic_execution(self):
        worker = UnoWorker()
        try:
            assert worker.run(lambda x, y: x + y, 7, 8, timeout=2.0) == 15
        finally:
            worker.stop()

    def test_timeout_poisoned_and_recovery(self):
        worker = UnoWorker()
        try:
            def slow():
                time.sleep(0.4)
                return "ok"

            with pytest.raises(LiveWordError, match="LibreOffice Writer may be waiting on a modal dialog"):
                worker.run(slow, timeout=0.05)

            assert worker.is_poisoned() is True
            with pytest.raises(LiveWordError, match="earlier LibreOffice operation has not returned"):
                worker.run(lambda: "fast", timeout=1.0)

            time.sleep(0.5)
            assert worker.is_poisoned() is False
            assert worker.run(lambda: "recovered", timeout=1.0) == "recovered"
        finally:
            worker.stop()

    def test_single_thread_preserved(self):
        worker = UnoWorker()
        try:
            tid1 = worker.run(lambda: worker._thread.ident if worker._thread else None, timeout=1.0)
            tid2 = worker.run(lambda: worker._thread.ident if worker._thread else None, timeout=1.0)
            assert tid1 is not None
            assert tid1 == tid2
        finally:
            worker.stop()


class TestUnoPathAndRouting:
    def test_uno_url_to_path(self, tmp_path: Path):
        sample = tmp_path / "my doc.docx"
        sample.write_text("x")
        converted = uno_url_to_path(sample.as_uri())
        assert converted is not None
        assert Path(converted) == sample

    def test_get_lo_uno_url_env(self, monkeypatch):
        monkeypatch.delenv("LO_UNO_URL", raising=False)
        monkeypatch.setenv("LO_UNO_HOST", "127.0.0.1")
        monkeypatch.setenv("LO_UNO_PORT", "2100")
        assert get_lo_uno_url() == "uno:socket,host=127.0.0.1,port=2100;urp;StarOffice.ComponentContext"

        monkeypatch.setenv("LO_UNO_URL", "socket,host=localhost,port=2222;urp;StarOffice.ComponentContext")
        assert get_lo_uno_url().startswith("uno:socket,host=localhost,port=2222")

    def test_lo_lock_file_blocks_mutation_without_listener(self, tmp_path: Path, monkeypatch):
        monkeypatch.setenv("LO_UNO_PORT", "39999")
        doc = tmp_path / "draft.docx"
        doc.write_text("x")
        (tmp_path / ".~lock.draft.docx#").write_text("lock")
        assert has_word_lock_file(doc) is True

        with pytest.raises(LiveWordError, match="lock file found"):
            pick_backend(doc, tool_name="mutate_element", is_mutation=True)


class TestLiveWordInsertImageMocked:
    def test_word_com_insert_image_paragraph_and_table(self, tmp_path: Path, monkeypatch):
        img = tmp_path / "shot.png"
        _write_tiny_png(img)
        doc_path = tmp_path / "win_test.docx"

        # Build minimal COM Document mock
        fake_shape = MagicMock()
        fake_doc = MagicMock()
        fake_doc.TrackRevisions = False
        fake_doc.InlineShapes.AddPicture.return_value = fake_shape
        fake_doc.Tables.Count = 1
        fake_doc.Paragraphs.Count = 1

        para_rng = MagicMock(Start=0, End=5)
        fake_para = MagicMock(Range=para_rng)
        fake_doc.Paragraphs.Item.return_value = fake_para
        fake_doc.Revisions.Count = 0

        cell_rng = MagicMock(Start=10, End=18)
        fake_cell = MagicMock(Range=cell_rng)
        fake_tbl = MagicMock()
        fake_tbl.Cell.return_value = fake_cell
        fake_tbl.Range.Start = 10
        fake_tbl.Range.Paragraphs.Count = 0
        fake_doc.Tables.Item.return_value = fake_tbl
        fake_doc.Range.return_value.Paragraphs.Count = 0

        monkeypatch.setattr("docx_pilot.live.tools_media._build_visible_map", lambda d: {"indices": [1], "deleted_spans": {}})
        monkeypatch.setattr("docx_pilot.live.tools_media._get_local_outline", lambda d, idx: ["`[p:0]` (Normal): "])

        res_p = LiveWordEngine.insert_image(
            fake_doc,
            doc_path,
            target_index=0,
            image_path=str(img),
            width_inches=4.0,
            mode="replace",
            align="center",
        )
        assert res_p["status"] == "success"
        assert res_p["action"] == "replace"
        assert fake_shape.Width == pytest.approx(288.0)

        res_t = LiveWordEngine.insert_image(
            fake_doc,
            doc_path,
            image_path=str(img),
            width_inches=3.0,
            table_index=0,
            row_index=0,
            col_index=0,
        )
        assert res_t["status"] == "success"
        assert res_t["action"] == "replace_table_cell"
        fake_tbl.Cell.assert_called_with(1, 1)
        assert fake_shape.Width == pytest.approx(216.0)
