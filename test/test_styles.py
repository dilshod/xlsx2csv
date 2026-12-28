import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Sheet, SharedStrings, Styles, Workbook, XlsxValueError


class StylesTests(unittest.TestCase):
    def test_ignore_percentage_keeps_small_and_high_precision_values(self):
        styles = Styles()
        styles.parse(io.BytesIO(b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellXfs count="2"><xf numFmtId="9"/><xf numFmtId="10"/></cellXfs>
</styleSheet>'''))
        xml = b'''<worksheet><sheetData><row r="1">
<c r="A1" s="0"><v>0.123456789012345</v></c>
<c r="B1" s="1"><v>1E-7</v></c>
<c r="C1" s="0"><v>-0.00000049</v></c>
<c r="D1" s="1"><v>10.0000</v></c>
<c r="E1" s="0"><v>0</v></c>
<c r="F1" s="0"><v>0.28999999999999998</v></c>
</row></sheetData></worksheet>'''
        for ignore, expected in [
            (True, '0.123456789012345,0.0000001,-0.00000049,10,0,0.29'),
            (False, '12%,0.00%,-0%,1000.00%,0%,29%'),
        ]:
            sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
            sheet.set_ignore_percentage(ignore)
            output = io.StringIO()
            sheet.to_csv(csv.writer(output, lineterminator='\n'))
            self.assertEqual(output.getvalue(), expected + '\n')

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

    def test_timeformat_keeps_fractional_seconds_only_when_requested(self):
        styles = Styles()
        styles.parse(io.BytesIO(b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellXfs count="1"><xf numFmtId="21"/></cellXfs>
</styleSheet>'''))
        xml = b'''<worksheet><sheetData><row r="1">
<c r="A1" s="0"><v>0.5000069444444445</v></c>
<c r="B1" s="0"><v>0.9999953703703703</v></c>
<c r="C1" s="0"><v>2.000001428888889</v></c>
</row></sheetData></worksheet>'''
        for fmt, expected in [
            ('%H:%M:%S.%f', '12:00:00.600000,23:59:59.600000,00:00:00.123456'),
            ('%H:%M:%S', '12:00:01,00:00:00,00:00:00'),
            ('%S %%f', '01 %f,00 %f,00 %f'),
        ]:
            sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
            sheet.set_timeformat(fmt)
            output = io.StringIO()
            sheet.to_csv(csv.writer(output, lineterminator='\n'))
            self.assertEqual(output.getvalue(), expected + '\n')

    def test_unknown_numfmt_with_and_without_apply_number_format(self):
        # numFmtId 5 (built-in currency) is not in STANDARD_FORMATS
        xml = b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellXfs count="2"><xf numFmtId="5" applyNumberFormat="1"/><xf numFmtId="5"/></cellXfs>
</styleSheet>'''
        styles = Styles()
        styles.parse(io.BytesIO(xml))
        self.assertEqual(styles.cellXfs, [1, 0])


if __name__ == '__main__':
    unittest.main()
