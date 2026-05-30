# excel-diff

Compare two versions of a **CSV / Excel** file and get a clear, highlighted **diff
workbook** — what was added, removed, and changed, cell by cell.

"Which rows changed between last month's export and this one?" is a question spreadsheets
make surprisingly hard to answer. `excel-diff` answers it in one command.

```bash
python -m excel_diff employees_v1.csv employees_v2.csv --key id -o changes.xlsx
```

```
Δ 1 added, 1 removed, 3 cell(s) changed
  • row 1 · salary: 95000 → 99000
  • row 4 · department: 'Engineering' → 'Platform'
  • row 4 · salary: 88000 → 91000
Wrote changes.xlsx
```

> 📚 Built to go with the step-by-step guides at
> **[python-excel-automation.com](https://python-excel-automation.com)** — practical
> Python + Excel tutorials covering pandas, openpyxl, data cleaning and reporting.

## What you get

A workbook with four sheets:

- 📊 **Summary** — counts of rows added/removed, cells changed, and columns added/removed.
- 🟢 **Added** — rows present in the new file but not the old.
- 🔴 **Removed** — rows present in the old file but not the new.
- 🟠 **Changed** — one row per changed cell: the key/row, the column, and `old → new`.

### Two ways to match rows

- **By key** (`--key id`) — rows are matched on a column, so simply **reordering** rows
  isn't reported as a change. Keys must be unique.
- **By position** (default) — row 1 is compared to row 1, and so on. Good for files
  without a natural ID.

`NaN`/blank cells are treated as equal to each other, so empty-vs-empty never shows up as
a false change.

## Setup

Runs straight from a clone of the repository — there's nothing to install from a package
index.

```bash
git clone https://github.com/python-excel-automation/excel-diff.git
cd excel-diff
```

It needs **Python 3.9+** and two libraries — **pandas** and **openpyxl** (listed in
`requirements.txt`). Make them available in your Python environment using whatever package
manager you use, then run the tool from the repo folder.

## Usage

```bash
# Keyed diff, write a highlighted workbook
python -m excel_diff old.xlsx new.xlsx --key id -o changes.xlsx

# Positional diff, just print a summary to the terminal
python -m excel_diff old.csv new.csv

# Use in CI: exit non-zero if anything changed
python -m excel_diff baseline.csv current.csv --exit-code
```

### Options

| Flag | Description |
| --- | --- |
| `-o`, `--output` | Write a highlighted diff workbook to this `.xlsx` path. |
| `-k`, `--key` | Match rows on this column instead of by position. |
| `--exit-code` | Exit with status `1` when there are differences (handy in CI). |

## Use it from Python

```python
from excel_diff import diff_files

result = diff_files("old.csv", "new.csv", output="changes.xlsx", key="id")
print(result.summary)        # {'rows_added': 1, 'rows_removed': 1, 'cells_changed': 2, ...}
for change in result.changed:
    print(change)            # {'row': 1, 'column': 'salary', 'old': 95000, 'new': 99000}
```

## Try it

```bash
python -m excel_diff examples/employees_v1.csv examples/employees_v2.csv --key id -o demo.xlsx
```

## Develop

With the dependencies and `pytest` available, run the tests from the repo folder:

```bash
python -m pytest
```

## License

[MIT](LICENSE)
