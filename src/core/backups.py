"""Pre-mutation timestamped backup management for .docx files."""

from __future__ import annotations

import datetime
from pathlib import Path
import re
import shutil
from typing import Optional, Union

BACKUP_KEEP = 20


def create_backup(file_path: Union[str, Path]) -> Optional[Path]:
    """Create timestamped copy of document in documents/.backups/ before mutation.

    Keeps only the most recent BACKUP_KEEP backups per file stem.
    """
    p = Path(file_path)
    if not p.exists() or not p.is_file():
        return None

    backup_dir = p.parent / ".backups" if p.parent.name == "documents" else Path("documents/.backups")
    try:
        backup_dir.mkdir(parents=True, exist_ok=True)
    except Exception:
        return None

    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup_name = f"{p.stem}_{timestamp}{p.suffix}"
    backup_path = backup_dir / backup_name

    try:
        shutil.copy2(str(p), str(backup_path))
    except Exception:
        return None

    try:
        stem_re = re.compile(rf"^{re.escape(p.stem)}_\d{{8}}_\d{{6}}_\d{{6}}{re.escape(p.suffix)}$")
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
