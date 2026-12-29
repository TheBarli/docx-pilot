"""Dedicated single worker thread for LibreOffice PyUNO operations."""

from __future__ import annotations

import os
import sys
from pathlib import Path

from docx_pilot.core.worker import SingleThreadWorker


def _scope_uno_import(uno_mod) -> None:
    """Restrict uno._uno_import strictly to com.sun.star.* namespaces.

    uno.py replaces builtins.__import__ globally and rewrites ModuleNotFoundError into
    plain ImportError, which breaks third-party libraries (e.g. uvicorn/fastmcp) that
    catch ModuleNotFoundError for optional dependencies.
    """
    import builtins

    uno_hook = builtins.__import__
    orig_import = getattr(uno_mod, "_builtin_import", None)
    if callable(orig_import) and uno_hook is getattr(uno_mod, "_uno_import", None):
        def _scoped_uno_import(name, *args, **kwargs):
            if name == "com" or name.startswith("com.sun.star"):
                return uno_hook(name, *args, **kwargs)
            return orig_import(name, *args, **kwargs)

        builtins.__import__ = _scoped_uno_import


def _import_uno():
    """Import LibreOffice PyUNO, probing common system paths if needed."""
    try:
        import uno  # type: ignore
        _scope_uno_import(uno)
        return uno
    except ImportError:
        pass

    ver = f"python{sys.version_info.major}.{sys.version_info.minor}"
    candidates = [
        f"/usr/lib64/{ver}/site-packages",
        f"/usr/lib/{ver}/site-packages",
        "/usr/lib/python3/dist-packages",
        "/usr/lib64/libreoffice/program",
        "/usr/lib/libreoffice/program",
    ]
    env_uno_path = os.getenv("LO_UNO_PYTHONPATH")
    if env_uno_path:
        candidates.insert(0, env_uno_path)

    for candidate in candidates:
        if Path(candidate).is_dir() and candidate not in sys.path:
            sys.path.append(candidate)

    try:
        import uno  # type: ignore
        _scope_uno_import(uno)
        return uno
    except ImportError:
        return None


uno = _import_uno()
HAS_UNO = uno is not None


class UnoWorker(SingleThreadWorker):
    """Dedicated single worker thread for LibreOffice UNO calls."""

    def __init__(self, default_timeout: float = 20.0):
        super().__init__(
            default_timeout=default_timeout,
            thread_name="LiveLibreOfficeUNOWorker",
            timeout_error_key="lo_modal_dialog_or_timeout",
            poisoned_error_key="lo_worker_poisoned",
        )


uno_worker = UnoWorker()
