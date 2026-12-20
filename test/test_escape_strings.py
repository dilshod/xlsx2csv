import csv
import io
import os
import sys
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Xlsx2csv


class EscapeStringsTests(unittest.TestCase):
    def convert(self, xml=None, **options):
        # This workbook stores its text in the worksheet, without sharedStrings.xml.
        source = os.path.join(os.path.dirname(__file__), 'formatted_inline_string.xlsx')
        xml = xml or b'''<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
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
        self.assertTrue(output.getvalue().endswith(options.get("lineterminator", "\n")))
        output.seek(0)
        return list(csv.reader(output))

    def test_encoded_carriage_returns(self):
        source = os.path.join(os.path.dirname(__file__), 'utf8.xlsx')
        strings = b"""<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<si><t>first_x000D_second_x000D_&#10;last</t></si>
<si><r><t>ID_x00</t></r><r><t>0D_end</t></r></si></sst>"""
        sheet = b"""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1">
<c r="A1" t="s"><v>0</v></c>
<c r="B1" t="inlineStr"><is><r><t>first_x000D_second_x000D_</t></r><r><t>&#10;last</t></r></is></c>
<c r="C1" t="str"><v>first_x000D_second_x000D_&#10;last</v></c>
<c r="D1" t="inlineStr"><is><t>_x005F_x000D_&#10;end</t></is></c>
<c r="E1" t="s"><v>1</v></c>
<c r="F1" t="inlineStr"><is><r><t>ID_x00</t></r><r><t>0D_end</t></r></is></c>
</row></sheetData></worksheet>"""
        parts = {'xl/sharedStrings.xml': strings, 'xl/worksheets/sheet1.xml': sheet}
        workbook = io.BytesIO()
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(workbook, 'w') as dst:
            for name in src.namelist():
                dst.writestr(name, parts[name] if name in parts else src.read(name))

        for options, sep in (({}, '\n'), ({'escape_strings': True}, r'\n'), ({'no_line_breaks': True}, ' ')):
            with self.subTest(options=options):
                output = io.StringIO(newline='')
                with Xlsx2csv(workbook, **options) as converter:
                    converter.convert(output)
                output.seek(0)
                text = sep.join(['first', 'second', 'last'])
                self.assertEqual(list(csv.reader(output)), [[text, text, text, '_x000D_' + sep + 'end',
                                                           'ID_x000D_end', 'ID_x000D_end']])

    def test_encoded_cr_with_cr_row_terminator(self):
        xml = b'''<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1">
<c r="A1" t="inlineStr"><is><t>A_x000D_B</t></is></c>
<c r="B1"><v>42</v></c>
</row></sheetData></worksheet>'''
        self.assertEqual(self.convert(xml, lineterminator='\r'), [['A\nB', '42']])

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
