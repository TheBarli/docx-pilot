"""Undo context and Track Changes wrappers for live LibreOffice Writer calls."""

from __future__ import annotations

from typing import Any, Optional


class tracking:
    """Temporarily toggle RecordChanges for a sub-step inside an undo context."""

    def __init__(self, doc: Any, on: bool):
        self.doc = doc
        self.on = bool(on)
        self.prev_track: Optional[bool] = None

    def __enter__(self) -> "tracking":
        try:
            self.prev_track = bool(self.doc.getPropertyValue("RecordChanges"))
            self.doc.setPropertyValue("RecordChanges", self.on)
        except Exception:
            self.prev_track = None
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> bool:
        if self.prev_track is not None:
            try:
                self.doc.setPropertyValue("RecordChanges", self.prev_track)
            except Exception:
                pass
        return False


class live_call:
    """Wrap mutating UNO operations into a single UndoManager record and optional Track Changes."""

    def __init__(
        self,
        doc: Any,
        tool_name: str,
        target_desc: str,
        *,
        track: Optional[bool] = None,
    ):
        self.doc = doc
        self.tool_name = tool_name
        self.target_desc = target_desc
        self.track = track
        self.undo_mgr: Any = None
        self.entered_undo = False
        self.prev_track: Optional[bool] = None

    def __enter__(self) -> "live_call":
        try:
            self.undo_mgr = self.doc.getUndoManager()
            self.undo_mgr.enterUndoContext(f"Agent: {self.tool_name} {self.target_desc}")
            self.entered_undo = True
        except Exception:
            self.undo_mgr = None

        try:
            self.prev_track = bool(self.doc.getPropertyValue("RecordChanges"))
            if self.track is True:
                self.doc.setPropertyValue("RecordChanges", True)
            elif self.track is False:
                self.doc.setPropertyValue("RecordChanges", False)
        except Exception:
            self.prev_track = None
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> bool:
        if self.prev_track is not None:
            try:
                self.doc.setPropertyValue("RecordChanges", self.prev_track)
            except Exception:
                pass
        if self.entered_undo and self.undo_mgr is not None:
            try:
                self.undo_mgr.leaveUndoContext()
            except Exception:
                pass
        return False
