"""Regression coverage for skipping leading CSV records (#241)."""

import io
import pathlib
import sys
import unittest

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1]))
from xlsx2csv import Xlsx2csv, XlsxValueError


TEST_DIR = pathlib.Path(__file__).parent


class SkipRowsTests(unittest.TestCase):
    def convert(self, filename, **options):
        output = io.StringIO()
        Xlsx2csv(TEST_DIR / filename, **options).convert(output)
        return output.getvalue()

    def test_skiprows_counts_blank_leading_rows(self):
        original = self.convert("empty_row.xlsx")
        self.assertTrue(original.startswith(",,,,,"))
        self.assertEqual(
            self.convert("empty_row.xlsx", skiprows=2),
            "".join(original.splitlines(keepends=True)[2:]),
        )

    def test_skiprows_counts_only_emitted_rows_with_ignoreempty(self):
        original = self.convert("empty_row.xlsx", skip_empty_lines=True)
        self.assertEqual(
            self.convert("empty_row.xlsx", skip_empty_lines=True, skiprows=1),
            "".join(original.splitlines(keepends=True)[1:]),
        )

    def test_skiprows_rejects_invalid_values(self):
        for value in (-1, 1.5, True):
            with self.subTest(value=value), self.assertRaises(XlsxValueError):
                Xlsx2csv(TEST_DIR / "empty_row.xlsx", skiprows=value)


if __name__ == "__main__":
    unittest.main()
