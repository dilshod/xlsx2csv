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
            (False, '12%,0.00%,0%,1000.00%,0%,29%'),
        ]:
            sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
            sheet.set_ignore_percentage(ignore)
            output = io.StringIO()
            sheet.to_csv(csv.writer(output, lineterminator='\n'))
            self.assertEqual(output.getvalue(), expected + '\n')

    def test_percentage_formats(self):
        # format code, stored value, output, output with --ignore-percentage
        cases = [
            ('0.0%', '0.1234', '12.3%', '0.1234'),
            ('0.0%', '0.28999999999999998', '29.0%', '0.29'),
            ('0.0%', '5.0000000000000001E-4', '0.1%', '0.0005'),
            ('0.0%', '-0.1234', '-12.3%', '-0.1234'),
            ('0.0%', '1', '100.0%', '1'),
            ('0.000%', '0.1234', '12.340%', '0.1234'),
            ('0.##%', '0.1234', '12.34%', '0.1234'),
            ('0.##%', '0.5', '50%', '0.5'),
            ('0.0#%', '0.5', '50.0%', '0.5'),
            ('#,##0%', '0.1234', '12%', '0.1234'),
            ('#,##0.00%', '0.1234', '12.34%', '0.1234'),
            ('0.00\\ %', '0.1234', '12.34%', '0.1234'),
            ('0.00%;[Red]-0.00%', '-0.1234', '-12.34%', '-0.1234'),
            ('[Blue]0.0%_);[Red](0.0%)', '0.1234', '12.3%', '0.1234'),
            ('+0.0%;-0.0%', '-0.1234', '-12.3%', '-0.1234'),
            ('0\\\\%', '0.1234', '12%', '0.1234'),
            # not percentages
            ('0.0\\%', '0.1234', '0.1', '0.1'),
            ('0\\%', '0.1234', '0.1234', '0.1234'),
            ('0,%', '0.1234', '0.1234', '0.1234'),
            ('0.0%', '1E400', 'inf', 'inf'),
            ('0.' + '#' * 500 + '%', '0.1234', '0.1234', '0.1234'),
            ('0.0"%"', '0.1234', '0.1', '0.1'),
            ('0.00', '0.1234', '0.12', '0.12'),
        ]
        for code, value, expected, ignored in cases:
            for ignore, result in [(False, expected), (True, ignored)]:
                with self.subTest(code=code, value=value, ignore=ignore):
                    styles = Styles()
                    styles.parse(io.BytesIO(('''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="%s"/></numFmts>
<cellXfs count="1"><xf numFmtId="164"/></cellXfs>
</styleSheet>''' % code.replace('"', '&quot;')).encode('utf-8')))
                    xml = '<worksheet><sheetData><row r="1"><c r="A1" s="0"><v>%s</v></c></row></sheetData></worksheet>' % value
                    sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml.encode('utf-8')))
                    sheet.set_ignore_percentage(ignore)
                    sheet.set_scifloat(False)
                    output = io.StringIO()
                    sheet.to_csv(csv.writer(output, lineterminator='\n'))
                    self.assertEqual(output.getvalue(), result + '\n')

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

    def test_literal_text_in_formats(self):
        # 45000.75 is 2023-03-15 18:00
        cases = [
            ('d" de "mmmm" de "yyyy', '15 de March de 2023'),
            ('[$-416]d\\ "de"\\ mmmm;@', '15 de March'),
            ('yyyy-mm-dd\\Thh:mm:ss"Z"', '2023-03-15T18:00:00Z'),
            ('hh"h"mm"min"', '18h00min'),
            ('"Day: "dd/mm/yyyy', 'Day: 15/03/2023'),
            ('d "100%d"', '15 100%d'),
            ('yyyy\\-mm\\-dd', '2023-03-15'),
            ('0.00\\d', '45000.75'),
            ('0\\m', '45000.75'),
        ]
        for code, expected in cases:
            with self.subTest(code=code):
                styles = Styles()
                styles.parse(io.BytesIO(('''<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="%s"/></numFmts>
<cellXfs count="1"><xf numFmtId="164"/></cellXfs>
</styleSheet>''' % code.replace('"', '&quot;')).encode('utf-8')))
                xml = b'<worksheet><sheetData><row r="1"><c r="A1" s="0"><v>45000.75</v></c></row></sheetData></worksheet>'
                output = io.StringIO()
                sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
                sheet.to_csv(csv.writer(output, lineterminator='\n'))
                self.assertEqual(output.getvalue(), expected + '\n')

    def test_locale_names_in_date_formats(self):
        # 45000.75 is 2023-03-15 18:00
        cases = [
            ('[$-409]mmmm d, yyyy;@', '"March 15, 2023"'),
            ('[$-en-US]mmmm d, yyyy;@', '"March 15, 2023"'),
            ('[$-en-US]m/d/yy h:mm AM/PM;@', '03/15/23 06:00 PM'),
            ('[$-en-GB]dd/mm/yyyy', '15/03/2023'),
            ('[$-fr-FR]dd/mm/yyyy', '15/03/2023'),
            ('[$-en-US,101]dd-mm-yyyy', '15-03-2023'),
            ('[$-x-sysdate]dddd, mmmm dd, yyyy', '"Wednesday, March 15, 2023"'),
            ('[$-x-systime]h:mm:ss AM/PM', '06:00:00 PM'),
            ('[$-en-US]#,##0.00', '45000.75'),
            ('[$$-en-US]#,##0.00', '45000.75'),
        ]
        for code, expected in cases:
            styles = Styles()
            styles.parse(io.BytesIO(('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                                     '<numFmts count="1"><numFmt numFmtId="164" formatCode="%s"/></numFmts>'
                                     '<cellXfs count="1"><xf numFmtId="164"/></cellXfs>'
                                     '</styleSheet>' % code).encode('utf-8')))
            xml = b'<worksheet><sheetData><row r="1"><c r="A1" s="0"><v>45000.75</v></c></row></sheetData></worksheet>'
            output = io.StringIO()
            sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml))
            sheet.to_csv(csv.writer(output, lineterminator='\n'))
            with self.subTest(code=code):
                self.assertEqual(output.getvalue(), expected + '\n')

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
            ('%H:%M:%S.%f', '12:00:00.600000,23:59:59.600000,00:00:00.123000'),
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
