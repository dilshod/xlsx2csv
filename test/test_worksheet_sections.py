import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Relationships, Sheet, SharedStrings, Styles, Workbook

MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PLAIN = ('<worksheet xmlns="%s" xmlns:r="%s"><sheetData>'
         '<row r="1"><c r="A1"><v>7</v></c><c r="B1"/></row>'
         '<row r="2"><c r="A2"/><c r="B2"><v>5</v></c></row></sheetData>'
         '<mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells>'
         '<hyperlinks><hyperlink ref="B2" r:id="h1"/></hyperlinks></worksheet>') % (MAIN, RELS)
PREFIXED = PLAIN.replace('</', '</x:').replace('<', '<x:').replace('<x:/x:', '</x:').replace('xmlns=', 'xmlns:x=')


def convert(xml):
    output = io.StringIO()
    sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml.encode('utf-8')))
    sheet.relationships = Relationships()
    sheet.relationships.relationships['h1'] = {'type': None, 'target': 'https://example.com/'}
    sheet.set_merge_cells(True)
    sheet.set_include_hyperlinks(True)
    sheet.to_csv(csv.writer(output, lineterminator='\n'))
    return output.getvalue()


class WorksheetSectionsTests(unittest.TestCase):
    EXPECTED = "7,\n7,<a href='https://example.com/'>5</a>\n"

    def test_plain_tags(self):
        self.assertEqual(convert(PLAIN), self.EXPECTED)

    def test_prefixed_tags(self):
        self.assertIn('<x:mergeCells ', PREFIXED)
        self.assertEqual(convert(PREFIXED), self.EXPECTED)

    def test_single_quoted_attributes(self):
        # the apostrophe and double quotes together made the old lookup escape them
        self.assertEqual(convert(PLAIN.replace('"', "'").replace("r='1'", 'r="1"')), self.EXPECTED)

    def test_line_break_in_the_worksheet_tag(self):
        self.assertEqual(convert(PLAIN.replace(' xmlns:r', '\n xmlns:r')), self.EXPECTED)

    def test_empty_sections(self):
        xml = PLAIN[:PLAIN.index('<mergeCells')] + '<mergeCells/><hyperlinks/></worksheet>'
        self.assertEqual(convert(xml), '7,\n,5\n')


if __name__ == '__main__':
    unittest.main()
