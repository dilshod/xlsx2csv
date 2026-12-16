import csv
import io
import os
import sys
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Xlsx2csv


class ScientificDateTests(unittest.TestCase):
    def convert(self, value, style=1, cell_type=None, **options):
        styles = b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2">
<numFmt numFmtId="164" formatCode="[$-F400]h:mm:ss AM/PM"/>
<numFmt numFmtId="165" formatCode="yyyy/mm/dd hh:mm:ss"/>
</numFmts>
<cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="164"/>
<xf numFmtId="165"/><xf numFmtId="21"/></cellXfs>
</styleSheet>'''
        content = '<v>%s</v>' % value
        if cell_type == 'inlineStr':
            content = '<is><t>%s</t></is>' % value
        cell_type = ' t="%s"' % cell_type if cell_type else ''
        sheet = '''<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" s="%s"%s>%s</c></row></sheetData>
</worksheet>''' % (style, cell_type, content)
        source = os.path.join(os.path.dirname(__file__), 'formatted_inline_string.xlsx')
        workbook = io.BytesIO()
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(workbook, 'w') as dst:
            for name in src.namelist():
                if name == 'xl/styles.xml':
                    data = styles
                elif name == 'xl/worksheets/sheet1.xml':
                    data = sheet.encode('utf-8')
                else:
                    data = src.read(name)
                dst.writestr(name, data)
        options.setdefault('timeformat', '%H:%M:%S')
        output = io.StringIO()
        with Xlsx2csv(workbook, **options) as converter:
            converter.convert(output)
        return next(csv.reader(io.StringIO(output.getvalue())))[0]

    def test_scientific_custom_time_values(self):
        for value in ('0.010417', '1.0416999999999999E-2', '1.0417e-2',
                      '0.0010417E+1', '0.0010417e1'):
            for cell_type in (None, 'n'):
                with self.subTest(value=value, cell_type=cell_type):
                    self.assertEqual(self.convert(value, cell_type=cell_type), '00:15:00')

    def test_scientific_custom_date_values(self):
        for value in ('45000.5', '4.50005E+4', '4.50005e4'):
            with self.subTest(value=value):
                self.assertEqual(self.convert(value, style=2), '2023/03/15 12:00:00')
                self.assertEqual(self.convert(value, style=2, dateformat='%Y-%m-%dT%H:%M:%S'),
                                 '2023-03-15T12:00:00')

    def test_builtin_time_format(self):
        self.assertEqual(self.convert('1.0417E-2', style=3), '00:15:00')

    def test_ignore_formats_preserves_serial(self):
        self.assertEqual(self.convert('1.0417E-2', ignore_formats=['time']), '1.0417E-2')
        self.assertEqual(self.convert('4.50005E+4', style=2, ignore_formats=['date']),
                         '4.50005E+4')
        self.assertEqual(self.convert('4.50005E+4', style=2, dateformat='float'), '45000.5')

    def test_strings_are_not_interpreted_as_serials(self):
        for cell_type in ('str', 'inlineStr'):
            with self.subTest(cell_type=cell_type):
                self.assertEqual(self.convert('1.0417E-2', cell_type=cell_type), '1.0417E-2')


if __name__ == '__main__':
    unittest.main()
