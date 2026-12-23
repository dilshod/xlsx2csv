import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Sheet, SharedStrings, Styles, Workbook, XlsxValueError


class StylesTests(unittest.TestCase):
    def test_error_cells_preserve_their_values_regardless_of_number_format(self):
        styles = Styles()
        styles.parse(io.BytesIO(b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellXfs count="2"><xf numFmtId="14"/><xf numFmtId="10"/></cellXfs>
</styleSheet>'''))
        xml = b'''<worksheet><sheetData><row r="1">
<c r="A1"><v>1</v></c>
<c r="B1" t="e" s="0"><v>#GETTING_DATA</v></c>
<c r="C1" t="e" s="1"><v>#NV</v></c>
<c r="D1" t="n" s="1"><v>0.25</v></c>
</row></sheetData></worksheet>'''
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        self.assertEqual(output.getvalue(), '1,#GETTING_DATA,#NV,25.00%\n')

    def test_unformattable_value_raises_or_is_ignored(self):
        styles = Styles()
        styles.parse(io.BytesIO(b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellXfs count="1"><xf numFmtId="14"/></cellXfs>
</styleSheet>'''))
        xml = b'<worksheet><sheetData><row r="1"><c r="A1" s="0"><v>abc</v></c><c r="B1"><v>5</v></c></row></sheetData></worksheet>'
        sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
        with self.assertRaises(XlsxValueError):
            sheet.to_csv(csv.writer(io.StringIO()))

        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
        sheet.set_ignore_invalid_char_data(True)
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        self.assertEqual(output.getvalue(), ',5\n')

    def test_unknown_numfmt_with_and_without_apply_number_format(self):
        # numFmtId 5 (built-in currency) is not in STANDARD_FORMATS
        xml = b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellXfs count="2"><xf numFmtId="5" applyNumberFormat="1"/><xf numFmtId="5"/></cellXfs>
</styleSheet>'''
        styles = Styles()
        styles.parse(io.BytesIO(xml))
        self.assertEqual(styles.cellXfs, [1, 0])

    def test_halves_are_rounded_up(self):
        cases = [
            ('0.00', '0.125', '0.13'),
            ('0.00', '-0.125', '-0.13'),
            ('0.00', '1.005', '1.01'),
            ('0.00', '2.6749999999999998', '2.68'),  # how Excel saves 2.675
            ('0.00', '1.0049', '1.00'),
            ('0.0', '1.25', '1.3'),
            ('0.0', '-0.04', '0.0'),
            ('0%', '2.6749999999999998', '268%'),
            ('0%', '-0.004', '0%'),
            ('0.00%', '0.12345', '12.35%'),
        ]
        for code, value, expected in cases:
            with self.subTest(code=code, value=value):
                styles = Styles()
                styles.parse(io.BytesIO(('''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="%s"/></numFmts>
<cellXfs count="1"><xf numFmtId="164"/></cellXfs>
</styleSheet>''' % code).encode('utf-8')))
                xml = '<worksheet><sheetData><row r="1"><c r="A1" s="0"><v>%s</v></c></row></sheetData></worksheet>' % value
                output = io.StringIO()
                sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml.encode('utf-8')))
                sheet.to_csv(csv.writer(output, lineterminator='\n'))
                self.assertEqual(output.getvalue(), expected + '\n')


if __name__ == '__main__':
    unittest.main()
