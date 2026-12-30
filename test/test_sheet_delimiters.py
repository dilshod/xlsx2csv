import os
import subprocess
import sys
import unittest
from pathlib import Path


class SheetDelimiterTests(unittest.TestCase):
    def run_converter(self, delimiter):
        root = Path(__file__).resolve().parent.parent
        result = subprocess.run(
            [sys.executable, str(root / 'xlsx2csv.py'), '-a',
             '--sheetdelimiter=' + delimiter, str(root / 'test' / 'sheets_order.xlsx')],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            env=dict(os.environ, PYTHONIOENCODING='utf-8'))
        self.assertEqual(result.returncode, 0, result.stderr.decode('utf-8'))
        return result.stdout.decode('utf-8').replace('\r', '')

    def test_literal_delimiters(self):
        root = Path(__file__).resolve().parent
        expected = (root / 'sheets_order.csv').read_text(encoding='utf-8')
        for delimiter in ('=', '=== next sheet ===', 'xlsx', 'x', 'x0c', '\u5206\u9694'):
            with self.subTest(delimiter=delimiter):
                self.assertEqual(self.run_converter(delimiter),
                                 expected.replace('--------', delimiter))

    def test_existing_delimiter_forms(self):
        root = Path(__file__).resolve().parent
        expected = (root / 'sheets_order.csv').read_text(encoding='utf-8')
        for argument, delimiter in (('--------', '--------'), ('x07', '\x07'),
                                    ('x12', '\f'), ('x33', '!'), ('\\f', '\f')):
            with self.subTest(argument=argument):
                self.assertEqual(self.run_converter(argument),
                                 expected.replace('--------', delimiter))

    def test_help_lists_form_feed_delimiters(self):
        root = Path(__file__).resolve().parent.parent
        help_text = subprocess.check_output([sys.executable, str(root / 'xlsx2csv.py'), '--help'])
        self.assertIn(b"'x12'", help_text)
        self.assertIn(b"'\\f'", help_text)

    def test_empty_delimiter_omits_sheet_headers(self):
        expected = (Path(__file__).parent / 'sheets_order.csv').read_text(encoding='utf-8')
        expected = ''.join(line for line in expected.splitlines(True)
                           if not line.startswith('--------'))
        self.assertEqual(self.run_converter(''), expected)


if __name__ == '__main__':
    unittest.main()
