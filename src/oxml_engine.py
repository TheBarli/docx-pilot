"""Compatibility shim for 0.1.x callers importing ``src.oxml_engine``.

Deprecated: import from ``docx_pilot.oxml_engine``. Scheduled for removal in 0.2.0.
"""

from __future__ import annotations

from pathlib import Path
import sys
import warnings

_SRC_DIR = str(Path(__file__).resolve().parent)
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

warnings.warn(
    "src.oxml_engine is a deprecated 0.1.x compatibility shim and will be removed in 0.2.0; "
    "import from docx_pilot.oxml_engine instead.",
    DeprecationWarning,
    stacklevel=2,
)

from docx_pilot.oxml_engine import *  # noqa: E402, F403
from docx_pilot.oxml_engine import __all__  # noqa: E402, F401
