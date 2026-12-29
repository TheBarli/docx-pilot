"""Pre-mutation timestamped backup management for .docx files."""

from __future__ import annotations

import datetime
import hashlib
import os
from pathlib import Path
import re
import shutil
from typing import Optional, Union

from docx_pilot.core.paths import normalize_path

BACKUP_KEEP = 20


def _resolve_backup_dir_and_tag(p: Path) -> tuple[Path, str]:
    """Return isolated backup directory and filename tag for ``p``."""
    resolved = p.resolve()
    env_dir = os.getenv("DOCX_PILOT_BACKUP_DIR", "").strip()
    if p.parent.name == "documents":
        return p.parent / ".backups", ""
    if env_dir:
        digest = hashlib.sha256(str(resolved).encode("utf-8")).hexdigest()[:8]
        return Path(env_dir).expanduser().resolve(), f"_{digest}"
    return p.parent / ".docx-pilot-backups", ""


def create_backup(file_path: Union[str, Path]) -> Optional[Path]:
    """Create timestamped copy of document before mutation.

    - Files inside a ``documents/`` directory back up to ``documents/.backups/``.
    - Files outside ``documents/`` back up to ``<parent>/.docx-pilot-backups/``,
      or to ``DOCX_PILOT_BACKUP_DIR`` with an 8-char path hash to prevent
      collisions between identically named files from different directories.

    Keeps only the most recent ``BACKUP_KEEP`` backups per file.
    """
    p = Path(file_path)
    if not p.is_absolute():
        try:
            p = normalize_path(str(p))
        except ValueError:
            return None
    if not p.exists() or not p.is_file():
        return None

    backup_dir, tag = _resolve_backup_dir_and_tag(p)
    try:
        backup_dir.mkdir(parents=True, exist_ok=True)
    except Exception:
        return None

    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup_name = f"{p.stem}{tag}_{timestamp}{p.suffix}"
    backup_path = backup_dir / backup_name

    try:
        shutil.copy2(str(p), str(backup_path))
    except Exception:
        return None

    try:
        stem_re = re.compile(
            rf"^{re.escape(p.stem)}{re.escape(tag)}_\d{{8}}_\d{{6}}_\d{{6}}{re.escape(p.suffix)}$"
        )
        existing = sorted(
            (x for x in backup_dir.iterdir() if x.is_file() and stem_re.match(x.name)),
            key=lambda x: x.stat().st_mtime,
        )
        if len(existing) > BACKUP_KEEP:
            for old in existing[:-BACKUP_KEEP]:
                try:
                    old.unlink()
                except Exception:
                    pass
    except Exception:
        pass

    return backup_path
