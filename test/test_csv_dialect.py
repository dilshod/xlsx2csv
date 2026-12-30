import csv
import io
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Xlsx2csv


class CsvDialectTests(unittest.TestCase):
    fields = ['plain', 'a|b', 'say "hi"', "it's quoted", 'back\\slash',
              'line\nbreak', 'comma,value']

    def workbook(self):
        cells = ''.join('<c r="%s1" t="inlineStr"><is><t>%s</t></is></c>' %
                        (chr(ord('A') + index), escape(value))
                        for index, value in enumerate(self.fields))
        sheet = ('''<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1">%s</row></sheetData></worksheet>''' % cells).encode('utf-8')
        source = Path(__file__).parent / 'formatted_inline_string.xlsx'
        workbook = io.BytesIO()
        with zipfile.ZipFile(str(source)) as src, zipfile.ZipFile(workbook, 'w') as dst:
            for name in src.namelist():
                dst.writestr(name, sheet if name == 'xl/worksheets/sheet1.xml' else src.read(name))
        return workbook

    def convert(self, **options):
        output = io.StringIO(newline='')
        with Xlsx2csv(self.workbook(), **options) as converter:
            converter.convert(output)
        return output.getvalue()

    def test_custom_quote_character(self):
        output = self.convert(delimiter='|', quotechar="'")
        self.assertIn("'a|b'", output)
        self.assertIn("'it''s quoted'", output)
        self.assertEqual(list(csv.reader(io.StringIO(output), delimiter='|', quotechar="'")),
                         [self.fields])

    def test_escape_character_with_no_quoting(self):
        output = self.convert(delimiter='|', quoting=csv.QUOTE_NONE, escapechar='\\')
        self.assertIn('a\\|b', output)
        self.assertIn('back\\\\slash', output)
        self.assertEqual(list(csv.reader(io.StringIO(output), delimiter='|',
                                        quoting=csv.QUOTE_NONE, escapechar='\\')), [self.fields])

    def test_python_can_disable_quote_character(self):
        output = self.convert(delimiter='|', quotechar=None,
                              quoting=csv.QUOTE_NONE, escapechar='\\')
        self.assertIn('say "hi"', output)
        self.assertEqual(list(csv.reader(io.StringIO(output), delimiter='|', quotechar=None,
                                        quoting=csv.QUOTE_NONE, escapechar='\\')), [self.fields])

    def run_cli(self, arguments, output_file=False):
        root = Path(__file__).resolve().parent.parent
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'input.xlsx'
            source.write_bytes(self.workbook().getvalue())
            target = Path(directory) / 'output.csv'
            command = [sys.executable, str(root / 'xlsx2csv.py')] + arguments + [str(source)]
            if output_file:
                command.append(str(target))
            result = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                    env=dict(os.environ, PYTHONIOENCODING='utf-8'))
            return result, target.exists()

    def test_cli_quote_character(self):
        result, _ = self.run_cli(['-d', '|', '--quotechar', "'"])
        self.assertEqual(result.returncode, 0, result.stderr.decode('utf-8'))
        output = result.stdout.decode('utf-8').replace('\r', '')
        self.assertIn("'a|b'", output)
        self.assertEqual(list(csv.reader(io.StringIO(output), delimiter='|', quotechar="'")),
                         [self.fields])

    def test_cli_escape_character(self):
        result, _ = self.run_cli(['-d', '|', '-q', 'none', '--escapechar', '\\'])
        self.assertEqual(result.returncode, 0, result.stderr.decode('utf-8'))
        output = result.stdout.decode('utf-8').replace('\r', '')
        self.assertEqual(list(csv.reader(io.StringIO(output), delimiter='|',
                                        quoting=csv.QUOTE_NONE, escapechar='\\')), [self.fields])

    def test_invalid_characters_are_rejected_before_opening_output(self):
        for option in ('quotechar', 'escapechar'):
            for value in ('', 'ab'):
                with self.subTest(option=option, value=value):
                    result, output_exists = self.run_cli(['--%s=%s' % (option, value)], True)
                    self.assertNotEqual(result.returncode, 0)
                    self.assertIn('must be one character', result.stderr.decode('utf-8'))
                    self.assertFalse(output_exists)


if __name__ == '__main__':
    unittest.main()
