import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import SharedStrings, Sheet, Styles, Workbook


class FloatFormatNegativeTest(unittest.TestCase):
    def convert(self, values, floatformat=None):
        # cells without t and s attributes, as Excel writes plain numbers
        cells = ''.join('<c r="%s1"><v>%s</v></c>' % (chr(65 + i), value) for i, value in enumerate(values))
        xml = '<worksheet><sheetData><row r="1">%s</row></sheetData></worksheet>' % cells
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml.encode('utf-8')))
        sheet.set_floatformat(floatformat)
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        return output.getvalue().rstrip('\n').split(',')

    def test_negative_numbers_are_formatted_like_positive_ones(self):
        for floatformat, expected in [
            ('%.2f', ['4493.90', '-4493.90', '2.50', '-2.50', '3.00', '-3.00']),
            ('%.0f', ['4494', '-4494', '2', '-2', '3', '-3']),
            ('%f', ['4493.9', '-4493.9', '2.5', '-2.5', '3', '-3']),
        ]:
            with self.subTest(floatformat=floatformat):
                values = ['4493.8999999999996', '-4493.8999999999996', '2.5', '-2.5', '3', '-3']
                self.assertEqual(self.convert(values, floatformat), expected)

    def test_without_floatformat_negative_numbers_keep_their_digits(self):
        self.assertEqual(self.convert(['-1.23456789', '-3E-09', '-3']), ['-1.23456789', '-3E-09', '-3'])


if __name__ == '__main__':
    unittest.main()
