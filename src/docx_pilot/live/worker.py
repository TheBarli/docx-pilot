"""Dedicated single worker thread for COM operations with timeout & poisoned state."""

from __future__ import annotations

import sys

from docx_pilot.core.worker import SingleThreadWorker

# ---------------------------------------------------------------------------
# Guarded COM Imports (C2: pywin32 is optional)
# ---------------------------------------------------------------------------
HAS_COM = False
try:
    if sys.platform == "win32":
        import pythoncom
        import win32api  # noqa: F401
        import win32com.client  # noqa: F401
        HAS_COM = True
except ImportError:
    HAS_COM = False


class ComWorker(SingleThreadWorker):
    """Dedicated single worker thread for COM operations with timeout & poisoned state."""

    def __init__(self, default_timeout: float = 20.0):
        super().__init__(
            default_timeout=default_timeout,
            thread_name="LiveWordCOMWorker",
            timeout_error_key="modal_dialog_or_timeout",
            poisoned_error_key="worker_poisoned",
        )

    def _on_thread_start(self) -> None:
        if HAS_COM and sys.platform == "win32":
            try:
                import win32service
                import win32con
                h_default = win32service.OpenDesktop("Default", 0, False, win32con.MAXIMUM_ALLOWED)
                h_default.SetThreadDesktop()
            except Exception:
                pass
            try:
                pythoncom.CoInitialize()
            except Exception:
                pass

    def _on_thread_exit(self) -> None:
        if HAS_COM:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


# Global singleton COM worker instance
com_worker = ComWorker()
