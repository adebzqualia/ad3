# POPS Integrity Checker

A small, deterministic Python tool that compares each returned POPS `.xlsx`
workbook with the exact original sent to that country. It produces one visual
HTML report per country and a global dashboard.

The V1 rule is intentionally conservative:

- Country input is allowed only on the detected KPI sheet, below a recognized
  period header, on a row whose KPI identity is unchanged.
- The original cell must be a placeholder: blank, whitespace, `-`, numeric
  zero, or a textual zero/zero percentage such as `0.0%`.
- A returned formula or Excel error in such a cell is invalid input.
- All other populated-cell changes are protected-content deviations.

Repeated deviations are aggregated by category, worksheet, period, and spatial
region. The HTML shows counts and representative samples inside expandable
sections rather than rendering one card per changed cell.

## Installation

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -e .
```

## Compare one country

```powershell
pops-integrity pair original.xlsx returned.xlsx --country France --output reports
```

## Compare a directory batch

Files are paired by identical filename stem:

```powershell
pops-integrity batch --directories originals returned --output reports
```

For different filenames, use a UTF-8 CSV. Paths are relative to the CSV file:

```csv
country,original,returned
France,originals/France_original.xlsx,returned/France_returned.xlsx
Belgium,originals/Belgium_original.xlsx,returned/Belgium_returned.xlsx
```

```powershell
pops-integrity batch --pairs-csv pairs.csv --output reports
```

Open `reports/index.html` for the global dashboard. Detailed machine-readable
evidence is written under `reports/data/`.

Exit codes are `0` when all countries pass, `1` when at least one fails, and `2`
when nothing fails but at least one result is indeterminate.

## V1 coverage

Compared:

- Worksheet names, order, visibility, and populated cell content.
- Stored formula definitions (not cached calculated values).
- KPI header/row structure and authorized placeholder changes.
- Merged ranges, data validation, Excel tables, user-defined names, and external
  workbook-link targets.

Not yet compared:

- Cell formatting, charts, shapes/images, comments, conditional formatting,
  print/view state, Pivot internals, Power Query, and the Excel data model.
- Mandatory/optional KPI completeness, because those business rules have not
  yet been supplied.

The source workbooks are never saved or recalculated.

