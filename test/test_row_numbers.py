import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Sheet, SharedStrings, Styles, Workbook


class RowNumberTests(unittest.TestCase):
    def test_implicit_row_after_a_gap(self):
        xml = b'''<worksheet><sheetData>
<row r="9"><c r="A9"><v>1</v></c></row>
<row><c r="A10"><v>2</v></c></row>
<row r="11"><c r="A11"><v>3</v></c></row>
</sheetData></worksheet>'''
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml))
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        self.assertEqual(output.getvalue(), '\n' * 8 + '1\n2\n3\n')

    def test_hidden_row_still_counts_for_the_next_cell_reference(self):
        xml = b'''<worksheet><sheetData>
<row r="9" hidden="1"><c r="A9"><v>1</v></c></row>
<row><c r="A10"><v>2</v></c></row>
</sheetData></worksheet>'''
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml))
        sheet.set_skip_hidden_rows(True)
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        self.assertEqual(output.getvalue(), '\n' * 8 + '2\n')
