from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from pops_integrity.comparator import compare_country, detect_kpi_sheet, is_placeholder


HEADERS = [
    "KPI",
    "Source",
    "Unit",
    "Annual Reference calculation",
    "Actual\n2025",
    "BUDGET\njanv-26",
    "FORECAST 3\naoût-26",
]


def make_original(path: Path, *, with_calc: bool = True) -> None:
    workbook = Workbook()
    intro = workbook.active
    intro.title = "Read me"
    intro["B4"] = "Unstructured introduction"
    intro["G17"] = "Do not edit"

    kpi = workbook.create_sheet("Country KPI")
    for column, value in enumerate(HEADERS, start=1):
        kpi.cell(row=3, column=column, value=value)
    kpi.append([])
    rows = [
        ["REV_001", "ERP", "EUR", "Reference", None, 0, "-"],
        ["CST_002", "ERP", "%", "Reference", 100, None, 0],
    ]
    for row_index, values in enumerate(rows, start=4):
        for column, value in enumerate(values, start=1):
            kpi.cell(row=row_index, column=column, value=value)
    kpi["F4"].number_format = "0.0%"

    if with_calc:
        calc = workbook.create_sheet("Calculation")
        calc["A1"] = "Result"
        calc["B1"] = "='Country KPI'!E4*2"
        calc["A20"] = "Protected tail"
    workbook.save(path)


class PlaceholderTests(unittest.TestCase):
    def test_placeholder_semantics(self) -> None:
        for value in (None, "", "  ", "-", "–", 0, 0.0, -0.0, "0", "0.0", "0,0%", "0.00 %"):
            with self.subTest(value=value):
                self.assertTrue(is_placeholder(value))
        for value in (False, True, "0 EUR", "0001", "N/A", 1, "=0"):
            with self.subTest(value=value):
                self.assertFalse(is_placeholder(value))


class ComparatorTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tempdir = tempfile.TemporaryDirectory()
        self.root = Path(self.tempdir.name)
        self.original = self.root / "original.xlsx"
        self.returned = self.root / "returned.xlsx"
        make_original(self.original)

    def tearDown(self) -> None:
        self.tempdir.cleanup()

    def test_detects_multiline_french_period_headers(self) -> None:
        workbook = load_workbook(self.original, data_only=False)
        try:
            info = detect_kpi_sheet(workbook)
            self.assertIsNotNone(info)
            assert info is not None
            self.assertEqual(info.sheet, "Country KPI")
            self.assertEqual(info.header_row, 3)
            self.assertEqual(info.kpi_column, 1)
            self.assertEqual(info.input_columns, (5, 6, 7))
        finally:
            workbook.close()

    def test_exact_copy_passes(self) -> None:
        shutil.copyfile(self.original, self.returned)
        report = compare_country(self.original, self.returned, country="France")
        self.assertEqual(report["status"], "PASS")
        self.assertEqual(report["summary"]["primary_deviations"], 0)
        self.assertEqual(report["summary"]["valid_changes"], 0)

    def test_authorized_invalid_and_protected_changes_are_separated(self) -> None:
        shutil.copyfile(self.original, self.returned)
        workbook = load_workbook(self.returned, data_only=False)
        kpi = workbook["Country KPI"]
        kpi["E4"] = 42  # blank baseline: valid
        kpi["F4"] = "=1+1"  # zero baseline: formula is invalid input
        kpi["E5"] = 200  # nonzero baseline: protected
        workbook["Calculation"]["B1"] = "='Country KPI'!E4*3"
        workbook.save(self.returned)
        workbook.close()

        report = compare_country(self.original, self.returned, country="France")
        self.assertEqual(report["status"], "FAIL")
        self.assertEqual(report["integrity_status"], "FAIL")
        self.assertEqual(report["input_status"], "INVALID")
        self.assertEqual(report["summary"]["valid_changes"], 1)
        self.assertEqual(report["summary"]["invalid_inputs"], 1)
        codes = {group["code"] for group in report["groups"]}
        invalid_codes = {group["code"] for group in report["invalid_input_groups"]}
        self.assertIn("invalid_kpi_formula", invalid_codes)
        self.assertIn("protected_value_changed", codes)
        self.assertIn("formula_changed", codes)

    def test_placeholder_change_alone_is_allowed(self) -> None:
        shutil.copyfile(self.original, self.returned)
        workbook = load_workbook(self.returned, data_only=False)
        workbook["Country KPI"]["G4"] = 25
        workbook.save(self.returned)
        workbook.close()

        report = compare_country(self.original, self.returned, country="France")
        self.assertEqual(report["status"], "PASS")
        self.assertEqual(report["summary"]["valid_changes"], 1)

    def test_changed_kpi_identity_revokes_input_permission(self) -> None:
        shutil.copyfile(self.original, self.returned)
        workbook = load_workbook(self.returned, data_only=False)
        workbook["Country KPI"]["A4"] = "REV_999"
        workbook["Country KPI"]["E4"] = 42
        workbook.save(self.returned)
        workbook.close()

        report = compare_country(self.original, self.returned, country="France")
        self.assertEqual(report["integrity_status"], "FAIL")
        self.assertEqual(report["summary"]["valid_changes"], 0)
        codes = {group["code"] for group in report["groups"]}
        self.assertIn("kpi_identifier_changed", codes)
        self.assertIn("protected_content_added", codes)

    def test_missing_sheet_is_one_structural_finding_not_cell_flood(self) -> None:
        shutil.copyfile(self.original, self.returned)
        workbook = load_workbook(self.returned, data_only=False)
        del workbook["Calculation"]
        workbook.save(self.returned)
        workbook.close()

        report = compare_country(self.original, self.returned, country="France")
        codes = [group["code"] for group in report["groups"]]
        self.assertEqual(codes.count("sheet_missing"), 1)
        self.assertNotIn("protected_content_deleted", codes)

    def test_styled_far_cell_does_not_expand_logical_comparison(self) -> None:
        workbook = load_workbook(self.original)
        workbook["Read me"]["XFD1048576"].number_format = "0.00"
        workbook.save(self.original)
        workbook.close()
        shutil.copyfile(self.original, self.returned)

        report = compare_country(self.original, self.returned, country="France")
        self.assertEqual(report["status"], "PASS")


if __name__ == "__main__":
    unittest.main()
