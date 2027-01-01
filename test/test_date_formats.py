import csv
import datetime
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Sheet, SharedStrings, Styles, Workbook, date_strftime_format


class SingleHourFormatTests(unittest.TestCase):
    def test_single_h_without_am_pm_is_a_24_hour_clock(self):
        # Excel's h is a 24-hour hour unless the format has AM/PM or A/P,
        # the same rule hh already followed.
        for format_str in ("m/d/yy h:mm", "yyyy-mm-dd h:mm:ss"):
            strftime_format = date_strftime_format(format_str, format_str, 13)
            rendered = datetime.datetime(2019, 9, 1, 13, 5, 6).strftime(strftime_format)
            self.assertIn("13:05", rendered)

    def test_single_h_with_am_pm_stays_a_12_hour_clock(self):
        format_str = "h:mm am/pm"
        strftime_format = date_strftime_format(format_str, "h:mm AM/PM", 13)
        rendered = datetime.datetime(2019, 9, 1, 13, 5).strftime(strftime_format)
        self.assertEqual(rendered, "01:05 PM")

    def test_builtin_format_22_keeps_afternoon_hours(self):
        # Built-in format 22 is m/d/yy h:mm; 43709.541666666664 is
        # 2019-09-01 13:00 in the 1900 date system.
        styles = Styles()
        styles.parse(io.BytesIO(b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellXfs count="1"><xf numFmtId="22"/></cellXfs>
</styleSheet>'''))
        xml = b'''<worksheet><sheetData><row r="1">
<c r="A1" s="0"><v>43709.541666666664</v></c>
</row></sheetData></worksheet>'''
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        self.assertEqual(output.getvalue(), '09/01/19 13:00\n')


class DateFormatFractionalSecondsTests(unittest.TestCase):
    def test_dateformat_keeps_fractional_seconds_only_when_requested(self):
        styles = Styles()
        styles.parse(io.BytesIO(b'''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellXfs count="1"><xf numFmtId="22"/></cellXfs>
</styleSheet>'''))
        xml = b'''<worksheet><sheetData><row r="1">
<c r="A1" s="0"><v>45000.500006944444444</v></c>
<c r="B1" s="0"><v>45000.99999537037037</v></c>
<c r="C1" s="0"><v>45000.50000462962963</v></c>
</row></sheetData></worksheet>'''
        for fmt, expected in [
            ('%Y-%m-%d %H:%M:%S %%f',
             '2023-03-15 12:00:01 %f,2023-03-16 00:00:00 %f,2023-03-15 12:00:00 %f'),
            ('%Y-%m-%d %H:%M:%S %%%%f',
             '2023-03-15 12:00:01 %%f,2023-03-16 00:00:00 %%f,2023-03-15 12:00:00 %%f'),
            ('%Y-%m-%d %H:%M:%S',
             '2023-03-15 12:00:01,2023-03-16 00:00:00,2023-03-15 12:00:00'),
            ('%Y-%m-%d %H:%M:%S.%f',
             '2023-03-15 12:00:00.600000,2023-03-15 23:59:59.600000,2023-03-15 12:00:00.400000'),
            ('%Y-%m-%d %H:%M:%S %%%f',
             '2023-03-15 12:00:00 %600000,2023-03-15 23:59:59 %600000,2023-03-15 12:00:00 %400000'),
        ]:
            with self.subTest(fmt=fmt):
                sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
                sheet.set_dateformat(fmt)
                output = io.StringIO()
                sheet.to_csv(csv.writer(output, lineterminator='\n'))
                self.assertEqual(output.getvalue(), expected + '\n')


if __name__ == '__main__':
    unittest.main()
