import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import SharedStrings, Sheet, Styles, Workbook


class ScientificNumbersTest(unittest.TestCase):
    """Excel stores numbers below 0.0001 and very large ones as 4E-4 or 1E+20,
    whatever the cell format is."""

    def convert(self, format_code, values, scifloat=False, floatformat=None):
        styles = Styles()
        styles.numFmts = {164: format_code.lower()}
        styles.numFmtCodes = {164: format_code}
        styles.cellXfs = [164]
        cells = ''.join('<c r="%s1" s="0"><v>%s</v></c>' % (chr(65 + i), value) for i, value in enumerate(values))
        xml = '<worksheet><sheetData><row r="1">%s</row></sheetData></worksheet>' % cells
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml.encode('utf-8')))
        sheet.set_scifloat(scifloat)
        sheet.set_floatformat(floatformat)
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        return output.getvalue().rstrip('\n').split(',')

    def test_small_general_numbers_keep_their_digits(self):
        values = ['1.5E-7', '-1.5E-7', '1.23456789E-5', '4.0000000000000002E-4', '1.0000000000000001E-5']
        expected = ['0.00000015', '-0.00000015', '0.0000123456789', '0.0004', '0.00001']
        for format_code in ('General', '@', '0.00E+00'):
            with self.subTest(format_code=format_code):
                self.assertEqual(self.convert(format_code, values), expected)

    def test_other_general_numbers_do_not_change(self):
        self.assertEqual(self.convert('General', ['0.123456789', '18374.150000000001', '0', '1E+20']),
                         ['0.123457', '18374.15', '0', '100000000000000000000'])

    def test_decimal_formats_apply_to_scientific_notation(self):
        # both numbers are in the same column, only the way they are stored differs
        values = ['1.5E-3', '1.5000000000000001E-4', '0.0015', '-2.0000000000000001E-9']
        self.assertEqual(self.convert('0.0000', values), ['0.0015', '0.0002', '0.0015', '0.0000'])
        self.assertEqual(self.convert('0.00', values), ['0.00', '0.00', '0.00', '0.00'])
        self.assertEqual(self.convert('0.0000', values, floatformat='%.5f'),
                         ['0.00150', '0.00015', '0.00150', '-0.00000'])

    def test_invalid_numbers_do_not_stop_the_conversion(self):
        # no spreadsheet program writes these, but other tools may
        self.assertEqual(self.convert('0.0000', ['1E5E5', '1E+400', '1.5E-3']), ['1E5E5', 'inf', '0.0015'])
        self.assertEqual(self.convert('0.00', ['1E+400', '-1E+400', '1.5E-3']), ['inf', '-inf', '0.00'])

    def test_sci_float_reads_a_plus_sign_in_the_exponent(self):
        values = ['3.108207129E9', '3.108207129E+9', '9.810070626E+019', '4.0000000000000002E-4']
        format_code = '(###) ###-####'
        self.assertEqual(self.convert(format_code, values, scifloat=True),
                         ['3108207129', '3108207129', '98100706260000000000', '0.0004'])
        self.assertEqual(self.convert(format_code, values), values)


if __name__ == '__main__':
    unittest.main()
