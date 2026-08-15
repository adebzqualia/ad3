# POPS Integrity Checker

A small, deterministic Python tool that compares each received POPS `.xlsx`
workbook with the exact matching workbook in `data/sent`. It produces one visual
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

## Expected folders

Place identically named country files in these folders:

```text
data/
  sent/
    France.xlsx
    Belgium.xlsx
  received/
    France.xlsx
    Belgium.xlsx
```

The filename is the pairing key and, by default, the country label.

## Run the default batch

From the project directory, either command reads `data/sent` and
`data/received` and writes the reports under `reports/`:

```powershell
pops-integrity
pops-integrity batch
```

## Compare one country explicitly

```powershell
pops-integrity pair data/sent/France.xlsx data/received/France.xlsx --country France --output reports
```

## Override the default data location

Use another root that contains its own `sent/` and `received/` folders:

```powershell
pops-integrity batch --data-dir another-data-folder --output reports
```

You can also provide the two directories directly:

```powershell
pops-integrity batch --directories another-sent-folder another-received-folder --output reports
```

For files that cannot share the same name, use a UTF-8 CSV. Paths are relative
to the CSV file:

```csv
country,sent,received
France,sent-files/France_original.xlsx,received-files/France_returned.xlsx
Belgium,sent-files/Belgium_original.xlsx,received-files/Belgium_returned.xlsx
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
