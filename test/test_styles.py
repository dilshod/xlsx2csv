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

    def test_mmmmm_format_is_first_letter_of_month(self):
        # Excel: mmmmm displays the month as a single letter (J to D),
        # unlike mmmm (full name) followed by m (month number).
        styles = Styles()
        styles.parse(io.BytesIO(b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="mmmmm yyyy"/><numFmt numFmtId="165" formatCode="dd mmmmm"/></numFmts>
<cellXfs count="2"><xf numFmtId="164"/><xf numFmtId="165"/></cellXfs>
</styleSheet>'''))
        # 45306 = 2024-01-15, 45550 = 2024-09-15, 45641 = 2024-12-15
        xml = b'''<worksheet><sheetData><row r="1">
<c r="A1" s="0"><v>45306</v></c><c r="B1" s="0"><v>45550</v></c><c r="C1" s="1"><v>45641</v></c>
</row></sheetData></worksheet>'''
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        self.assertEqual(output.getvalue(), 'J 2024,S 2024,15 D\n')


if __name__ == '__main__':
    unittest.main()
