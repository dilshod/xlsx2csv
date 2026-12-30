import csv
import io
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree


class ListSheetsTests(unittest.TestCase):
    root = Path(__file__).resolve().parent.parent
    expected = [['1', 'b'], ['2', 'e'], ['3', 'd'], ['4', 'a']]

    def run_cli(self, arguments, stdin=None):
        return subprocess.run(
            [sys.executable, str(self.root / 'xlsx2csv.py')] + arguments,
            stdin=stdin, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            env=dict(os.environ, PYTHONIOENCODING='utf-8'))

    def rows(self, result):
        self.assertEqual(result.returncode, 0, result.stderr.decode('utf-8'))
        self.assertEqual(result.stderr, b'')
        return list(csv.reader(io.StringIO(result.stdout.decode('utf-8').replace('\r', '')),
                               delimiter='\t'))

    def test_lists_indices_in_workbook_order(self):
        source = self.root / 'test' / 'sheets_order.xlsx'
        result = self.run_cli(['--list-sheets', str(source)])
        self.assertEqual(self.rows(result), self.expected)

    def test_accepts_stdin(self):
        with (self.root / 'test' / 'sheets_order.xlsx').open('rb') as source:
            result = self.run_cli(['--list-sheets', '-'], stdin=source)
        self.assertEqual(self.rows(result), self.expected)

    def test_includes_hidden_and_unicode_names_without_reading_cells(self):
        source = self.root / 'test' / 'sheets_order.xlsx'
        namespace = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / 'names.xlsx'
            with zipfile.ZipFile(str(source)) as src, zipfile.ZipFile(str(target), 'w') as dst:
                for name in src.namelist():
                    data = src.read(name)
                    if name == 'xl/workbook.xml':
                        root = ElementTree.fromstring(data)
                        sheets = root.find(namespace + 'sheets')
                        sheets[1].set('state', 'hidden')
                        sheets[1].set('name', 'two words')
                        sheets[2].set('state', 'veryHidden')
                        sheets[2].set('name', 'R\u00e9sum\u00e9 \u8868')
                        sheets[3].set('name', 'tab\tname')
                        data = ElementTree.tostring(root, encoding='utf-8')
                    elif name.startswith('xl/worksheets/') and name.endswith('.xml'):
                        data = b'<invalid worksheet XML'
                    dst.writestr(name, data)
            result = self.run_cli(['--list-sheets', str(target)])
            self.assertEqual(self.rows(result), [['1', 'b'], ['2', 'two words'],
                                                ['3', 'R\u00e9sum\u00e9 \u8868'], ['4', 'tab\tname']])

    def test_output_path_is_rejected_without_overwriting(self):
        source = self.root / 'test' / 'sheets_order.xlsx'
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / 'existing.csv'
            output.write_bytes(b'keep existing output')
            result = self.run_cli(['--list-sheets', str(source), str(output)])
            self.assertNotEqual(result.returncode, 0)
            self.assertIn('writes to stdout', result.stderr.decode('utf-8'))
            self.assertEqual(output.read_bytes(), b'keep existing output')

    def test_directory_input_is_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            result = self.run_cli(['--list-sheets', directory])
            self.assertNotEqual(result.returncode, 0)
            self.assertIn('requires a single workbook', result.stderr.decode('utf-8'))
            self.assertEqual(list(Path(directory).iterdir()), [])


if __name__ == '__main__':
    unittest.main()
