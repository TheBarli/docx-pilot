"""Enforce maximum line count per Python module under src/."""

from __future__ import annotations

from pathlib import Path
import sys

MAX_LINES = 500


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    src_dir = root / "src"
    offenders = []
    for py_file in sorted(src_dir.rglob("*.py")):
        line_count = sum(1 for _ in py_file.open("r", encoding="utf-8"))
        if line_count > MAX_LINES:
            offenders.append((py_file.relative_to(root), line_count))

    if offenders:
        print(f"ERROR: Modules exceeding {MAX_LINES} lines:", file=sys.stderr)
        for rel_path, count in offenders:
            print(f"  {count:4d}  {rel_path}", file=sys.stderr)
        return 1

    print(f"OK: All modules under src/ are <= {MAX_LINES} lines.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
