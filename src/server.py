"""Compatibility shim for 0.1.x callers pointing to ``python src/server.py``.

Deprecated: migrate to ``docx-pilot`` or ``python -m docx_pilot.server``.
Scheduled for removal in 0.2.0.
"""

from __future__ import annotations

from pathlib import Path
import sys
import warnings

_SRC_DIR = str(Path(__file__).resolve().parent)
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

warnings.warn(
    "src/server.py is a deprecated 0.1.x compatibility shim and will be removed in 0.2.0; "
    "use the 'docx-pilot' command or 'docx_pilot.server' instead.",
    DeprecationWarning,
    stacklevel=2,
)

from docx_pilot.server import *  # noqa: E402, F403
from docx_pilot.server import main  # noqa: E402, F401

if __name__ == "__main__":
    main()
