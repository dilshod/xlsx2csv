import io
import os
import sys
import unittest
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Xlsx2csv


def convert(source, **kwargs):
    output = io.StringIO()
    convert_kwargs = kwargs.pop("convert_kwargs", {})
    with Xlsx2csv(str(source), **kwargs) as converter:
        converter.convert(output, **convert_kwargs)
    return output.getvalue()


class ConstructorSheetSelectionTests(unittest.TestCase):
    # https://github.com/dilshod/xlsx2csv/issues/216
    # https://github.com/dilshod/xlsx2csv/issues/239
    def setUp(self):
        self.source = Path(__file__).parent / 'escape.xlsx'
        self.first_sheet = convert(self.source, convert_kwargs={"sheetid": 1})
        self.second_sheet = convert(self.source, convert_kwargs={"sheetid": 2})
        self.assertNotEqual(self.first_sheet, self.second_sheet)

    def test_constructor_sheetid_is_used_by_convert(self):
        self.assertEqual(convert(self.source, sheetid=2), self.second_sheet)

    def test_constructor_sheetname_is_used_by_convert(self):
        self.assertEqual(convert(self.source, sheetname="Sheet2"), self.second_sheet)

    def test_convert_arguments_override_constructor_options(self):
        self.assertEqual(
            convert(self.source, sheetid=2, convert_kwargs={"sheetid": 1}),
            self.first_sheet,
        )
        self.assertEqual(
            convert(self.source, sheetname="Sheet2", convert_kwargs={"sheetname": "Austin"}),
            self.first_sheet,
        )

    def test_default_still_converts_first_sheet(self):
        self.assertEqual(convert(self.source), self.first_sheet)


if __name__ == '__main__':
    unittest.main()
