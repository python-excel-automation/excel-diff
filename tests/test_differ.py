"""Tests for excel_diff. Run with: python -m pytest"""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from excel_diff.differ import diff_files, diff_frames


def _old():
    return pd.DataFrame({"id": [1, 2, 3], "name": ["Ann", "Bob", "Cara"], "spend": [10, 20, 30]})


def test_positional_detects_changed_cell():
    old = _old()
    new = old.copy()
    new.loc[1, "spend"] = 25
    result = diff_frames(old, new)
    assert result.summary["cells_changed"] == 1
    assert result.changed[0]["column"] == "spend"
    assert result.changed[0]["old"] == 20 and result.changed[0]["new"] == 25
    assert result.has_changes


def test_positional_added_and_removed_rows():
    old = _old()
    new = pd.concat([old, pd.DataFrame({"id": [4], "name": ["Dan"], "spend": [40]})], ignore_index=True)
    assert diff_frames(old, new).summary["rows_added"] == 1
    assert diff_frames(new, old).summary["rows_removed"] == 1


def test_keyed_ignores_row_reordering():
    old = _old()
    new = old.iloc[::-1].reset_index(drop=True)  # same data, reversed order
    assert diff_frames(old, new, key="id").has_changes is False
    # ...but positional mode sees the reordering as changes
    assert diff_frames(old, new).has_changes is True


def test_keyed_add_remove_change():
    old = _old()
    new = pd.DataFrame({"id": [2, 3, 4], "name": ["Bob", "Cara", "Dan"], "spend": [22, 30, 40]})
    result = diff_frames(old, new, key="id")
    assert result.summary["rows_added"] == 1     # id 4
    assert result.summary["rows_removed"] == 1    # id 1
    assert result.summary["cells_changed"] == 1   # id 2 spend 20 -> 22


def test_keyed_missing_key_raises():
    with pytest.raises(ValueError):
        diff_frames(_old(), _old(), key="nope")


def test_keyed_duplicate_key_raises():
    dup = pd.DataFrame({"id": [1, 1], "v": ["a", "b"]})
    with pytest.raises(ValueError):
        diff_frames(dup, dup, key="id")


def test_column_add_remove_detected():
    old = _old()
    new = old.drop(columns=["spend"]).assign(city=["X", "Y", "Z"])
    result = diff_frames(old, new)
    assert result.columns_added == ["city"]
    assert result.columns_removed == ["spend"]


def test_nan_equality_is_not_a_change():
    old = pd.DataFrame({"id": [1], "v": [None]})
    new = pd.DataFrame({"id": [1], "v": [None]})
    assert diff_frames(old, new, key="id").has_changes is False


def test_diff_files_writes_workbook(tmp_path: Path):
    old_p, new_p, out_p = tmp_path / "old.csv", tmp_path / "new.csv", tmp_path / "diff.xlsx"
    _old().to_csv(old_p, index=False)
    new = _old()
    new.loc[0, "name"] = "Anna"
    new.to_csv(new_p, index=False)

    result = diff_files(old_p, new_p, output=out_p, key="id")
    assert out_p.is_file()
    assert result.summary["cells_changed"] == 1
    wb = load_workbook(out_p)
    assert wb.sheetnames == ["Summary", "Added", "Removed", "Changed"]


def test_diff_files_missing_input(tmp_path: Path):
    with pytest.raises(FileNotFoundError):
        diff_files(tmp_path / "a.csv", tmp_path / "b.csv")
