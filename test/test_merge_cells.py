import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Sheet, SharedStrings, Styles, Workbook


def convert(rows, merged, skip_hidden_rows=True):
    xml = '<worksheet><sheetData>%s</sheetData><mergeCells count="1"><mergeCell ref="%s"/></mergeCells></worksheet>' % (rows, merged)
    output = io.StringIO()
    sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml.encode('utf-8')))
    sheet.set_skip_hidden_rows(skip_hidden_rows)
    sheet.set_merge_cells(True)
    sheet.to_csv(csv.writer(output, lineterminator='\n'))
    return output.getvalue()


class MergeCellsTests(unittest.TestCase):
    HIDDEN = ('<row r="1" hidden="1"><c r="A1"><v>7</v></c><c r="B1"><v>1</v></c></row>'
              '<row r="2"><c r="A2"/><c r="B2"><v>2</v></c></row>'
              '<row r="3"><c r="A3"/><c r="B3"><v>3</v></c></row>')

    def test_range_starting_in_a_hidden_row_keeps_its_value(self):
        self.assertEqual(convert(self.HIDDEN, 'A1:A3'), '7,2\n7,3\n')

    def test_range_starting_in_a_hidden_row_that_is_not_skipped(self):
        self.assertEqual(convert(self.HIDDEN, 'A1:A3', skip_hidden_rows=False), '7,1\n7,2\n7,3\n')

    def test_range_without_a_top_left_cell_is_empty(self):
        rows = '<row r="1"><c r="B1"><v>1</v></c></row><row r="2"><c r="A2"/><c r="B2"><v>2</v></c></row>'
        self.assertEqual(convert(rows, 'A1:A2'), ',1\n,2\n')


if __name__ == '__main__':
    unittest.main()
