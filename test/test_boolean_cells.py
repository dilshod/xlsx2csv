import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Sheet, SharedStrings, Styles, Workbook


class BooleanCellTests(unittest.TestCase):
    def test_text_and_numeric_boolean_values(self):
        xml = b'''<worksheet><sheetData><row r="1">
<c r="A1" t="b"><v>true</v></c>
<c r="B1" t="b"><v>false</v></c>
<c r="C1" t="b"><v>1</v></c>
<c r="D1" t="b"><v>0</v></c>
<c r="E1" t="inlineStr"><is><t>true</t></is></c>
</row></sheetData></worksheet>'''
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml))
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        self.assertEqual(output.getvalue(), 'TRUE,FALSE,TRUE,FALSE,true\n')


if __name__ == '__main__':
    unittest.main()
