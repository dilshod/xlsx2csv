import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Sheet, SharedStrings, Styles, Workbook


class InlineStringWithValueTests(unittest.TestCase):
    def test_inline_string_is_used_instead_of_the_value(self):
        for prefix in ('', 'x:'):
            with self.subTest(prefix=prefix):
                xml = '''<worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1">
<c r="A1" t="inlineStr"><v>1.0</v><is><r><t>1.</t></r><r><t>2</t></r></is></c>
<c r="B1" t="inlineStr"><v>only a value</v></c>
<c r="C1"><v>42</v></c>
</row></sheetData></worksheet>'''
                for tag in ('sheetData', 'row', 'c', 'v', 'is', 'r', 't') if prefix else ():
                    for end in (' ', '>'):
                        xml = xml.replace('<' + tag + end, '<' + prefix + tag + end)
                    xml = xml.replace('</' + tag + '>', '</' + prefix + tag + '>')
                output = io.StringIO()
                sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml.encode('utf-8')))
                sheet.to_csv(csv.writer(output, lineterminator='\n'))
                self.assertEqual(output.getvalue(), '1.2,only a value,42\n')


if __name__ == '__main__':
    unittest.main()
