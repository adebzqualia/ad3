from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from pops_integrity.grouping import group_findings
from pops_integrity.html_report import write_country_report, write_global_report


def minimal_report() -> dict:
    return {
        "country": "Test & <Country>",
        "status": "FAIL",
        "integrity_status": "FAIL",
        "input_status": "INVALID",
        "original_file": "original.xlsx",
        "returned_file": "returned.xlsx",
        "original_sha256": "abc",
        "returned_sha256": "def",
        "kpi_sheet": "KPI <main>",
        "kpi_header_row": 3,
        "summary": {"primary_deviations": 1, "invalid_inputs": 1},
        "groups": [
            {
                "category": "protected_content",
                "code": "formula_changed",
                "title": "Formula <changed>",
                "severity": "high",
                "count": 1,
                "sheet": "Calculation",
                "range": "B2",
                "summary": "One protected formula changed.",
                "samples": [
                    {
                        "cell": "B2",
                        "kpi": "",
                        "period": "",
                        "expected": "=1+1",
                        "actual": "<script>alert(1)</script>",
                        "detail": "Evidence",
                    }
                ],
                "omitted_count": 0,
            }
        ],
        "invalid_input_groups": [],
        "valid_change_groups": [],
        "symptom_groups": [],
        "coverage_notes": ["Synthetic test"],
        "report_file": "countries/test.html",
    }


class GroupingTests(unittest.TestCase):
    def test_large_formula_cascade_becomes_one_bounded_group(self) -> None:
        findings = [
            {
                "category": "protected_content",
                "code": "formula_changed",
                "title": "Protected formula changed",
                "severity": "high",
                "sheet": "Calculation",
                "cell": f"B{row}",
                "row": row,
                "column": 2,
                "expected": f"=A{row}",
                "actual": f"=A{row}+1",
            }
            for row in range(1, 5001)
        ]
        groups = group_findings(findings, sample_limit=20)
        self.assertEqual(len(groups), 1)
        self.assertEqual(groups[0]["count"], 5000)
        self.assertEqual(groups[0]["range"], "B1:B5000")
        self.assertEqual(len(groups[0]["samples"]), 20)
        self.assertEqual(groups[0]["omitted_count"], 4980)


class HtmlReportTests(unittest.TestCase):
    def test_reports_are_self_contained_and_escape_workbook_values(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            report = minimal_report()
            country_path = root / "countries" / "test.html"
            global_path = root / "index.html"
            write_country_report(report, country_path, global_filename="../index.html")
            write_global_report([report], global_path)

            country_html = country_path.read_text(encoding="utf-8")
            global_html = global_path.read_text(encoding="utf-8")
            self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", country_html)
            self.assertNotIn("<script>alert(1)</script>", country_html)
            self.assertIn("Template integrity deviations", country_html)
            self.assertIn("countries/test.html", global_html)
            self.assertNotIn("https://", country_html)


if __name__ == "__main__":
    unittest.main()

