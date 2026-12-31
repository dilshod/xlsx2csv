"""Custom text for empty CSV fields (#229)."""

import csv
import io
import subprocess
import sys
import unittest
from pathlib import Path

TEST_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(TEST_DIR.parent))
from xlsx2csv import Xlsx2csv


class EmptyValueTests(unittest.TestCase):
    def rows(self, filename, **options):
        output = io.StringIO()
        with Xlsx2csv(TEST_DIR / filename, **options) as converter:
            converter.convert(output)
        output.seek(0)
        return list(csv.reader(output))

    def test_cli_replaces_empty_cell_but_keeps_zero(self):
        output = subprocess.check_output([
            sys.executable, str(TEST_DIR.parent / 'xlsx2csv.py'),
            '--empty-value', r'\N', str(TEST_DIR / 'float_formatting.xlsx'),
        ])
        self.assertEqual(output.decode('utf-8').splitlines(),
                         ['colx,coly', '1.5,a', r'-2,\N', '0,c'])

    def test_missing_cells_use_normal_csv_quoting(self):
        marker = 'missing, "unknown"'
        rows = self.rows('xlsx2csv-test-file.xlsx', empty_value=marker)
        self.assertEqual(rows[1], [marker, 'MSP', marker])

    def test_empty_rows_are_filtered_before_replacement(self):
        self.assertEqual(self.rows('input-weird.xlsx')[0], [''] * 4)
        rows = self.rows('input-weird.xlsx', empty_value='NULL')
        self.assertEqual(rows[0], ['NULL'] * 4)
        self.assertEqual(self.rows('input-weird.xlsx', empty_value='NULL',
                                   skip_empty_lines=True),
                         [['Some data', 'NULL', 'NULL', 'NULL']])

    def test_skipped_trailing_columns_stay_omitted(self):
        self.assertEqual(self.rows('shared_string_oob.xlsx', empty_value='NULL',
                                   skip_trailing_columns=True), [['only']])


if __name__ == '__main__':
    unittest.main()
