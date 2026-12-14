import csv
import io
import os
import sys
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Xlsx2csv


class EscapeStringsTests(unittest.TestCase):
    def convert(self, **options):
        # This workbook stores its text in the worksheet, without sharedStrings.xml.
        source = os.path.join(os.path.dirname(__file__), 'formatted_inline_string.xlsx')
        xml = b'''<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1">
<c r="A1" t="inlineStr"><is><r><t>&#9;first</t></r><r><t>&#10;last&#13;</t></r></is></c>
<c r="B1" t="str"><v>one&#10;&#10;two&#9;</v></c>
<c r="C1"><v>42</v></c>
</row></sheetData></worksheet>'''
        workbook = io.BytesIO()
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(workbook, 'w') as dst:
            for name in src.namelist():
                dst.writestr(name, xml if name == 'xl/worksheets/sheet1.xml' else src.read(name))
        output = io.StringIO(newline='')
        with Xlsx2csv(workbook, **options) as converter:
            converter.convert(output)
        output.seek(0)
        return list(csv.reader(output))

    def test_escape_worksheet_strings(self):
        expected = [[r'\tfirst\nlast\r', r'one\n\ntwo\t', '42']]
        for merge in (False, True):
            with self.subTest(merge=merge):
                self.assertEqual(self.convert(escape_strings=True, merge_cells=merge), expected)

    def test_without_escape(self):
        self.assertEqual(self.convert(), [['\tfirst\nlast\r', 'one\n\ntwo\t', '42']])
        self.assertEqual(self.convert(no_line_breaks=True), [[' first last ', 'one  two ', '42']])


if __name__ == '__main__':
    unittest.main()
