import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Sheet, SharedStrings, Styles, Workbook, XlsxValueError


def convert(rows, merged, skip_hidden_rows=True):
    xml = '<worksheet><sheetData>%s</sheetData><mergeCells count="1"><mergeCell ref="%s"/></mergeCells></worksheet>' % (rows, merged)
    output = io.StringIO()
    styles = Styles()
    styles.cellXfs = [0, 14]  # s="1" is a date
    sheet = Sheet(Workbook(), SharedStrings(), styles, io.BytesIO(xml.encode('utf-8')))
    sheet.set_skip_hidden_rows(skip_hidden_rows)
    sheet.set_merge_cells(True)
    sheet.to_csv(csv.writer(output, lineterminator='\n'))
    return output.getvalue()


class MergeCellsTests(unittest.TestCase):
    HIDDEN = ('<row r="1" hidden="1"><c r="A1"><v>7</v></c><c r="B1"><v>1</v></c></row>'
              '<row r="2"><c r="A2"/><c r="B2"><v>2</v></c></row>'
              '<row r="3"><c r="A3"/><c r="B3"><v>3</v></c></row>')

    def test_merged_cells_without_placeholder_elements(self):
        rows = ('<row r="1"><c r="A1"><v>7</v></c><c r="C1"><v>1</v></c></row>'
                '<row r="2"><c r="C2"><v>2</v></c></row>')
        self.assertEqual(convert(rows, 'A1:B2'), '7,7,1\n7,7,2\n')

    def test_range_starting_in_a_hidden_row_keeps_its_value(self):
        self.assertEqual(convert(self.HIDDEN, 'A1:A3'), '7,2\n7,3\n')

    def test_range_starting_in_a_hidden_row_that_is_not_skipped(self):
        self.assertEqual(convert(self.HIDDEN, 'A1:A3', skip_hidden_rows=False), '7,1\n7,2\n7,3\n')

    def test_range_without_a_top_left_cell_is_empty(self):
        rows = '<row r="1"><c r="B1"><v>1</v></c></row><row r="2"><c r="A2"/><c r="B2"><v>2</v></c></row>'
        self.assertEqual(convert(rows, 'A1:A2'), ',1\n,2\n')

    def test_invalid_date_in_a_hidden_row_matters_only_to_a_visible_row(self):
        rows = ('<row r="1" hidden="1"><c r="A1" s="1"><v>99999999</v></c><c r="B1"/></row>'
                '<row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c></row>')
        self.assertEqual(convert(rows, 'A1:B1'), '1,2\n')
        with self.assertRaises(XlsxValueError):
            convert(rows, 'A1:A2')

    def test_cells_without_a_reference_in_a_hidden_row_are_not_read(self):
        rows = '<row r="1" hidden="1"><c s="1"><v>99999999</v></c></row><row r="2"><c><v>1</v></c></row>'
        self.assertEqual(convert(rows, 'A2:B2'), '1\n')


if __name__ == '__main__':
    unittest.main()
