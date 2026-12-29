"""LibreOffice UNO connection and open document detection."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any, Optional, Tuple, Union

from docx_pilot.core.exceptions import ERROR_MESSAGES, LiveWordError
from docx_pilot.core.paths import paths_match, uno_url_to_path
from docx_pilot.live_lo.worker import HAS_UNO, uno, uno_worker


def get_lo_uno_url() -> str:
    """Build the UNO connection URL for attaching to an active LibreOffice session."""
    explicit = os.getenv("LO_UNO_URL", "").strip()
    if explicit:
        if explicit.startswith("uno:"):
            return explicit
        return f"uno:{explicit}"
    host = os.getenv("LO_UNO_HOST", "127.0.0.1").strip() or "127.0.0.1"
    port = os.getenv("LO_UNO_PORT", "2002").strip() or "2002"
    return f"uno:socket,host={host},port={port};urp;StarOffice.ComponentContext"


def get_remote_context(uno_url: Optional[str] = None) -> Optional[Any]:
    """Attach to an already running LibreOffice UNO context; never launches LibreOffice."""
    if not HAS_UNO or uno is None:
        return None
    url = uno_url or get_lo_uno_url()
    try:
        local_ctx = uno.getComponentContext()
        resolver = local_ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local_ctx
        )
        return resolver.resolve(url)
    except Exception:
        return None


def _connect_desktop(uno_url: Optional[str] = None) -> Optional[Any]:
    """Attach to an already running LibreOffice UNO Desktop; never launches LibreOffice."""
    remote_ctx = get_remote_context(uno_url)
    if remote_ctx is None:
        return None
    try:
        return remote_ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", remote_ctx
        )
    except Exception:
        return None


def inspect_libreoffice(file_path: Union[str, Path]) -> Tuple[Optional[str], Optional[Any]]:
    """Inspect active LibreOffice desktop for a matching open TextDocument."""
    if not HAS_UNO:
        return None, None

    target_path = Path(file_path)
    file_name = target_path.name

    def _query() -> Tuple[Optional[str], Optional[Any]]:
        desktop = _connect_desktop()
        if desktop is None:
            return None, None
        try:
            enum = desktop.getComponents().createEnumeration()
            while enum.hasMoreElements():
                comp = enum.nextElement()
                try:
                    if not hasattr(comp, "supportsService") or not comp.supportsService("com.sun.star.text.TextDocument"):
                        continue
                    url = comp.getURL() if hasattr(comp, "getURL") else ""
                    if not url:
                        continue
                    sys_path = uno_url_to_path(url)
                    if not sys_path:
                        continue
                    if paths_match(target_path, sys_path):
                        if hasattr(comp, "isReadonly") and comp.isReadonly():
                            raise LiveWordError(ERROR_MESSAGES["lo_read_only"].format(file_name=file_name))
                        return "live_lo", comp
                except LiveWordError:
                    raise
                except Exception:
                    continue
        except LiveWordError:
            raise
        except Exception:
            pass
        return None, None

    return uno_worker.run(_query, timeout=5.0)


def find_open_lo_document(file_path: Union[str, Path]) -> Optional[Any]:
    """Return the active LibreOffice TextDocument matching ``file_path``, or None."""
    status, doc = inspect_libreoffice(file_path)
    return doc if status == "live_lo" else None
