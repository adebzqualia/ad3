from __future__ import annotations

import io
import os
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from pops_integrity.cli import _same_filename_pairs, main


def make_minimal_pops(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "KPI Data"
    headers = [
        "KPI",
        "Source",
        "Unit",
        "Annual Reference calculation",
        "Actual\n2025",
    ]
    for column, header in enumerate(headers, start=1):
        sheet.cell(2, column, header)
    sheet["A3"] = "REV_001"
    sheet["B3"] = "ERP"
    sheet["C3"] = "EUR"
    sheet["D3"] = "Reference"
    workbook.save(path)
    workbook.close()


class DefaultFolderCliTests(unittest.TestCase):
    def test_bare_invocation_uses_data_sent_and_received(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            sent = root / "data" / "sent"
            received = root / "data" / "received"
            sent.mkdir(parents=True)
            received.mkdir(parents=True)
            make_minimal_pops(sent / "France.xlsx")
            shutil.copyfile(sent / "France.xlsx", received / "France.xlsx")

            previous = Path.cwd()
            try:
                os.chdir(root)
                with patch("sys.stdout", new=io.StringIO()):
                    with self.assertRaises(SystemExit) as result:
                        main([])
            finally:
                os.chdir(previous)

            self.assertEqual(result.exception.code, 0)
            self.assertTrue((root / "reports" / "index.html").is_file())
            self.assertTrue((root / "reports" / "countries" / "france.html").is_file())

    def test_only_identical_filenames_are_paired(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            sent = root / "sent"
            received = root / "received"
            sent.mkdir()
            received.mkdir()
            make_minimal_pops(sent / "France.xlsx")
            make_minimal_pops(received / "France returned.xlsx")

            pairs = _same_filename_pairs(sent, received)
            self.assertEqual(len(pairs), 2)
            self.assertTrue(any(sent_file is None for _, sent_file, _ in pairs))
            self.assertTrue(any(received_file is None for _, _, received_file in pairs))


if __name__ == "__main__":
    unittest.main()

