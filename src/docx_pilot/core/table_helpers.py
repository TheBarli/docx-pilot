"""Shared column-width validation and unit conversion helpers for tables."""

from __future__ import annotations

from typing import List, Sequence, Tuple

TWIPS_PER_CM = 566.9291338583
POINTS_PER_CM = 28.3464566929


def cm_to_twips(cm: float) -> int:
    """Convert centimeters to OOXML twips (1/20 pt)."""
    return max(1, int(round(float(cm) * TWIPS_PER_CM)))


def cm_to_points(cm: float) -> float:
    """Convert centimeters to typographic points."""
    return float(cm) * POINTS_PER_CM


def validate_col_widths(
    col_widths: Sequence[float],
    table_col_counts: Sequence[Tuple[int, int]],
) -> List[float]:
    """Validate ``col_widths`` atomically against every targeted ``(table_index, col_count)``.

    Raises ``ValueError`` before any mutation occurs if widths are empty, non-positive,
    or do not match a targeted table's logical column count.
    """
    widths = [float(w) for w in col_widths]
    if not widths:
        raise ValueError("col_widths cannot be empty.")
    if any(w <= 0 for w in widths):
        raise ValueError("All col_widths values must be > 0 cm.")

    for tbl_idx, col_count in table_col_counts:
        if col_count != len(widths):
            raise ValueError(
                f"col_widths length ({len(widths)}) does not match table [table:{tbl_idx}] "
                f"column count ({col_count}). No tables were modified."
            )
    return widths


def col_widths_to_relative_separators(col_widths: Sequence[float], rel_sum: int) -> List[int]:
    """Convert cm column widths to cumulative LibreOffice TableColumnSeparators positions."""
    total = float(sum(col_widths))
    if total <= 0 or rel_sum <= 0:
        raise ValueError("Column width sum and TableColumnRelativeSum must be positive.")
    running = 0.0
    positions: List[int] = []
    for w in col_widths[:-1]:
        running += float(w)
        positions.append(int(round((running / total) * rel_sum)))
    return positions
