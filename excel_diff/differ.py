"""Diff engine for two tabular files.

Two comparison modes:

* **keyed** (``key="id"``) — rows are matched on a key column, so reordered rows
  are not treated as changes.
* **positional** (``key=None``) — rows are matched by position (row 1 vs row 1).

The result is a :class:`DiffResult`; :func:`diff_files` renders it into a
highlighted workbook. Depends only on ``pandas`` and ``openpyxl`` — see the guides
at https://python-excel-automation.com.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill

_ADDED_FILL = PatternFill("solid", fgColor="C8E6C9")    # green
_REMOVED_FILL = PatternFill("solid", fgColor="FFCDD2")  # red
_CHANGED_FILL = PatternFill("solid", fgColor="FFE0B2")  # amber
_HEADER_FONT = Font(bold=True)


@dataclass
class DiffResult:
    """Everything that differs between two frames."""

    key: str | None
    added: pd.DataFrame
    removed: pd.DataFrame
    changed: list[dict]
    columns_added: list[str] = field(default_factory=list)
    columns_removed: list[str] = field(default_factory=list)

    @property
    def summary(self) -> dict[str, int]:
        return {
            "rows_added": len(self.added),
            "rows_removed": len(self.removed),
            "cells_changed": len(self.changed),
            "columns_added": len(self.columns_added),
            "columns_removed": len(self.columns_removed),
        }

    @property
    def has_changes(self) -> bool:
        return any(self.summary.values())


def _equal(a, b) -> bool:
    """Value equality that treats NaN == NaN as equal."""
    a_na = pd.isna(a)
    b_na = pd.isna(b)
    if a_na or b_na:
        return bool(a_na and b_na)
    return a == b


def _native(value):
    """Convert a NumPy/pandas scalar to a plain Python value (NaN -> None)."""
    if pd.isna(value):
        return None
    return value.item() if hasattr(value, "item") else value


def _changed_record(row_label, column, old_value, new_value) -> dict:
    return {
        "row": _native(row_label),
        "column": column,
        "old": _native(old_value),
        "new": _native(new_value),
    }


def diff_frames(
    old: pd.DataFrame, new: pd.DataFrame, key: str | None = None
) -> DiffResult:
    """Compute the difference between ``old`` and ``new``."""
    columns_added = [c for c in new.columns if c not in old.columns]
    columns_removed = [c for c in old.columns if c not in new.columns]
    common_cols = [c for c in new.columns if c in old.columns]

    if key is not None:
        return _diff_keyed(old, new, key, common_cols, columns_added, columns_removed)
    return _diff_positional(old, new, common_cols, columns_added, columns_removed)


def _diff_keyed(old, new, key, common_cols, columns_added, columns_removed) -> DiffResult:
    for name, frame in (("old", old), ("new", new)):
        if key not in frame.columns:
            raise ValueError(f"Key column {key!r} is not present in the {name} file.")
        if frame[key].duplicated().any():
            raise ValueError(
                f"Key column {key!r} has duplicate values in the {name} file; "
                "use positional mode (no --key) instead."
            )

    old_idx = old.set_index(key)
    new_idx = new.set_index(key)
    added_keys = new_idx.index.difference(old_idx.index)
    removed_keys = old_idx.index.difference(new_idx.index)
    common_keys = old_idx.index.intersection(new_idx.index)

    compare_cols = [c for c in common_cols if c != key]
    changed: list[dict] = []
    for k in common_keys:
        o_row = old_idx.loc[k]
        n_row = new_idx.loc[k]
        for col in compare_cols:
            if not _equal(o_row[col], n_row[col]):
                changed.append(_changed_record(k, col, o_row[col], n_row[col]))

    return DiffResult(
        key=key,
        added=new[new[key].isin(added_keys)].copy(),
        removed=old[old[key].isin(removed_keys)].copy(),
        changed=changed,
        columns_added=columns_added,
        columns_removed=columns_removed,
    )


def _diff_positional(old, new, common_cols, columns_added, columns_removed) -> DiffResult:
    overlap = min(len(old), len(new))
    changed: list[dict] = []
    for i in range(overlap):
        for col in common_cols:
            if not _equal(old.iloc[i][col], new.iloc[i][col]):
                changed.append(_changed_record(i + 1, col, old.iloc[i][col], new.iloc[i][col]))

    added = new.iloc[overlap:].copy() if len(new) > overlap else new.iloc[0:0].copy()
    removed = old.iloc[overlap:].copy() if len(old) > overlap else old.iloc[0:0].copy()

    return DiffResult(
        key=None,
        added=added,
        removed=removed,
        changed=changed,
        columns_added=columns_added,
        columns_removed=columns_removed,
    )


def _read(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in {".csv", ".txt"}:
        return pd.read_csv(path)
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(path)
    raise ValueError(
        f"Unsupported file type {suffix!r} for {path.name}. "
        "Supported: .csv, .txt, .xlsx, .xlsm, .xls"
    )


def _style_header(ws, ncols: int, fill: PatternFill | None = None) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = _HEADER_FONT
        if fill is not None:
            cell.fill = fill


def _write_diff_workbook(result: DiffResult, output: Path) -> None:
    summary = pd.DataFrame(
        [
            {"Metric": "Rows added", "Count": result.summary["rows_added"]},
            {"Metric": "Rows removed", "Count": result.summary["rows_removed"]},
            {"Metric": "Cells changed", "Count": result.summary["cells_changed"]},
            {"Metric": "Columns added", "Count": result.summary["columns_added"]},
            {"Metric": "Columns removed", "Count": result.summary["columns_removed"]},
        ]
    )
    changed_df = pd.DataFrame(result.changed, columns=["row", "column", "old", "new"])
    if result.key:
        changed_df = changed_df.rename(columns={"row": result.key})

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        _style_header(writer.sheets["Summary"], len(summary.columns))

        result.added.to_excel(writer, sheet_name="Added", index=False)
        _style_header(writer.sheets["Added"], max(len(result.added.columns), 1), _ADDED_FILL)

        result.removed.to_excel(writer, sheet_name="Removed", index=False)
        _style_header(writer.sheets["Removed"], max(len(result.removed.columns), 1), _REMOVED_FILL)

        changed_df.to_excel(writer, sheet_name="Changed", index=False)
        _style_header(writer.sheets["Changed"], max(len(changed_df.columns), 1), _CHANGED_FILL)


def diff_files(
    old_path: str | Path,
    new_path: str | Path,
    output: str | Path | None = None,
    key: str | None = None,
) -> DiffResult:
    """Diff two files; optionally write a highlighted ``.xlsx`` report."""
    old_path, new_path = Path(old_path), Path(new_path)
    for p in (old_path, new_path):
        if not p.is_file():
            raise FileNotFoundError(f"Input file not found: {p}")

    result = diff_frames(_read(old_path), _read(new_path), key=key)

    if output is not None:
        output = Path(output)
        if output.parent and not output.parent.exists():
            output.parent.mkdir(parents=True, exist_ok=True)
        _write_diff_workbook(result, output)
    return result
