"""Regression coverage for --skipemptycolumns keeping every column with data."""

import io
import pathlib
import sys
import unittest
import zipfile
from xml.sax.saxutils import escape

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1]))
from xlsx2csv import Xlsx2csv


TEST_DIR = pathlib.Path(__file__).parent


def workbook(*rows):
    """A workbook with the given rows. None is a cell that has no value."""
    sheet = ""
    for number, row in enumerate(rows, 1):
        cells = ""
        for column, value in zip("ABCDEF", row):
            if value is None:
                cells += '<c r="%s%d"/>' % (column, number)
            else:
                cells += '<c r="%s%d" t="inlineStr"><is><t>%s</t></is></c>' % (
                    column, number, escape(value))
        sheet += '<row r="%d">%s</row>' % (number, cells)
    source = io.BytesIO()
    with zipfile.ZipFile(TEST_DIR / "sheets.xlsx") as original, \
            zipfile.ZipFile(source, "w") as copy:
        for name in original.namelist():
            data = original.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = (
                    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    '<dimension ref="A1:F%d"/><sheetData>%s</sheetData></worksheet>'
                    % (len(rows), sheet))
            copy.writestr(name, data)
    source.seek(0)
    return source


class SkipTrailingColumnsTests(unittest.TestCase):
    def convert(self, *rows, **options):
        output = io.StringIO()
        Xlsx2csv(workbook(*rows), skip_trailing_columns=True, **options).convert(output)
        return output.getvalue().splitlines()

    def test_short_title_row_does_not_cut_the_table(self):
        self.assertEqual(
            self.convert(["Sales"], ["Region", "Q1", "Q2"], ["North", "10", "20"]),
            ["Sales,,", "Region,Q1,Q2", "North,10,20"],
        )

    def test_values_below_an_empty_header_are_kept(self):
        self.assertEqual(
            self.convert(["Name", "Email", None], ["Ann", "a@x", "vip"]),
            ["Name,Email,", "Ann,a@x,vip"],
        )

    def test_columns_empty_in_all_rows_are_removed(self):
        self.assertEqual(
            self.convert([None, None, None], ["a", None, "b", None], ["c"]),
            [",,", "a,,b", "c,,"],
        )

    def test_rows_stay_in_order_when_the_width_grows(self):
        self.assertEqual(
            self.convert(["1", None], ["2", "b"], ["3", None], ["4", None, "d"], ["5"]),
            ["1,,", "2,b,", "3,,", "4,,d", "5,,"],
        )

    def test_rows_skipped_by_skiprows_do_not_count(self):
        self.assertEqual(
            self.convert(["x", "y", "a wide note"], ["a", "b"], skiprows=1),
            ["a,b"],
        )

    def test_each_sheet_has_its_own_width(self):
        output = io.StringIO()
        with Xlsx2csv(workbook(["a", "b", None]), skip_trailing_columns=True) as xlsx2csv:
            xlsx2csv.convert(output, sheetid=0)
        self.assertEqual(output.getvalue().splitlines()[1], "a,b")


if __name__ == "__main__":
    unittest.main()
