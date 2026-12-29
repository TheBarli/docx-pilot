"""Path normalization and matching utilities for Word document paths."""

import os
import sys
from pathlib import Path
from typing import Optional, Union
from urllib.parse import urlparse
from urllib.request import url2pathname

HAS_COM = False
try:
    if sys.platform == "win32":
        import win32api
        HAS_COM = True
except ImportError:
    HAS_COM = False


def _norm(file_path: Union[str, Path]) -> str:
    """Normalize path: realpath, normcase, and expand 8.3 short names if on Windows."""
    p_str = str(file_path)
    try:
        real_p = os.path.realpath(p_str)
    except Exception:
        real_p = p_str

    norm_p = os.path.normcase(real_p)
    if HAS_COM and sys.platform == "win32" and os.path.exists(norm_p):
        try:
            expanded = win32api.GetLongPathName(norm_p)
            norm_p = os.path.normcase(expanded)
        except Exception:
            pass
    return norm_p


def paths_match(path1: Union[str, Path], path2: Union[str, Path]) -> bool:
    """Compare two paths accurately across case, short names, and mapped drives."""
    n1 = _norm(path1)
    n2 = _norm(path2)
    if n1 == n2:
        return True

    s1 = str(path1)
    s2 = str(path2)
    if os.path.exists(s1) and os.path.exists(s2):
        try:
            return os.path.samefile(s1, s2)
        except Exception:
            pass
    return False


def has_word_lock_file(file_path: Union[str, Path]) -> bool:
    """Check if Word (~$...) or LibreOffice (.~lock...#) has generated a lock file."""
    try:
        p = Path(file_path).resolve()
        parent = p.parent
        if not parent.exists():
            return False
        name = p.name
        candidates = [f"~${name}", f".~lock.{name}#"]
        if len(name) > 2:
            candidates.append(f"~${name[2:]}")
        if len(name) > 1:
            candidates.append(f"~${name[1:]}")
        for c in candidates:
            if (parent / c).exists():
                return True
    except Exception:
        pass
    return False


def uno_url_to_path(url: str) -> Optional[str]:
    """Convert a LibreOffice file:// URL to a local filesystem path."""
    if not url:
        return None
    try:
        import uno  # type: ignore
        return uno.fileUrlToSystemPath(url)
    except Exception:
        pass
    parsed = urlparse(url)
    if parsed.scheme != "file":
        return None
    if parsed.netloc and parsed.netloc.lower() != "localhost":
        return url2pathname(f"//{parsed.netloc}{parsed.path}")
    return url2pathname(parsed.path)


def normalize_path(file_path: str) -> Path:
    """Normalize ``file_path`` to an absolute ``Path``.

    Absolute paths are accepted directly. Relative paths are resolved ONLY against
    ``DOCX_PILOT_WORKSPACE``; if unset, a ``ValueError`` is raised so MCP servers
    never resolve files against an unpredictable client working directory.
    """
    p = Path(file_path).expanduser()
    if p.is_absolute():
        return p.resolve()

    workspace = os.getenv("DOCX_PILOT_WORKSPACE", "").strip()
    if not workspace:
        raise ValueError(
            "Relative paths require DOCX_PILOT_WORKSPACE to be set; "
            f"pass an absolute path instead (got {file_path!r})."
        )
    return (Path(workspace).expanduser().resolve() / p).resolve()
