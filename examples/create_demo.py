"""Create a small synthetic batch for trying the HTML reports."""

from __future__ import annotations

import shutil
from pathlib import Path

from openpyxl import Workbook, load_workbook


HEADERS = [
    "KPI",
    "Source",
    "Unit",
    "Annual Reference calculation",
    "Actual\n2025",
    "FORECAST 2\njanv-26",
    "FORECAST 2\nfévr-26",
    "BUDGET\n2027",
]


def baseline(path: Path) -> None:
    workbook = Workbook()
    intro = workbook.active
    intro.title = "Instructions"
    intro["B3"] = "Synthetic POPS example — country editing is limited to KPI inputs."

    kpi = workbook.create_sheet("KPI Data")
    for column, header in enumerate(HEADERS, 1):
        kpi.cell(4, column, header)
    for row, values in enumerate(
        [
            ["REV_001", "ERP", "EUR", "Reference", None, 0, "-", 100],
            ["VOL_002", "CRM", "Units", "Reference", "-", None, 0, 250],
            ["MIX_003", "Survey", "%", "Reference", 0, "0%", None, 0.35],
        ],
        5,
    ):
        for column, value in enumerate(values, 1):
            kpi.cell(row, column, value)

    calculation = workbook.create_sheet("Calculation")
    calculation["A1"] = "Protected model"
    for row in range(2, 302):
        calculation.cell(row, 1, f"Metric {row - 1}")
        calculation.cell(row, 2, f"='KPI Data'!E5*{row}")
    workbook.save(path)


def main() -> None:
    root = Path(__file__).resolve().parents[1] / "demo"
    originals = root / "originals"
    returned = root / "returned"
    originals.mkdir(parents=True, exist_ok=True)
    returned.mkdir(parents=True, exist_ok=True)

    for country in ("France", "Belgium", "Spain"):
        baseline(originals / f"{country}.xlsx")

    shutil.copyfile(originals / "France.xlsx", returned / "France.xlsx")
    france = load_workbook(returned / "France.xlsx")
    france["KPI Data"]["E5"] = 125
    france["KPI Data"]["F6"] = 90
    france["KPI Data"]["G7"] = 0.42
    france.save(returned / "France.xlsx")
    france.close()

    shutil.copyfile(originals / "Belgium.xlsx", returned / "Belgium.xlsx")
    belgium = load_workbook(returned / "Belgium.xlsx")
    belgium["KPI Data"]["E5"] = "=40+2"
    belgium["KPI Data"]["H5"] = 999
    belgium["KPI Data"]["A6"] = "VOL_999"
    for row in range(2, 302):
        belgium["Calculation"].cell(row, 2, f"='KPI Data'!E5*{row + 1}")
    belgium.create_sheet("Unexpected notes")["A1"] = "Added worksheet"
    belgium.save(returned / "Belgium.xlsx")
    belgium.close()

    print(f"Created demo inputs under {root}")


if __name__ == "__main__":
    main()

