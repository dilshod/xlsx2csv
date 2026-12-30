import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Relationships, Sheet, SharedStrings, Styles, Workbook


class HyperlinkLocationTests(unittest.TestCase):
    def convert(self, relationship, hyperlinks):
        relationships = Relationships()
        relationships.parse(io.BytesIO(b'''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" ''' + relationship + b''' TargetMode="External"/>
</Relationships>'''))
        xml = b'''<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetData><row r="1"><c r="A1" t="str"><v>one</v></c><c r="B1" t="str"><v>two</v></c></row></sheetData>
<hyperlinks>''' + hyperlinks + b'''</hyperlinks></worksheet>'''
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml))
        sheet.relationships = relationships
        sheet.set_include_hyperlinks(True)
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        return output.getvalue()

    def test_location_is_added_to_the_target(self):
        # Excel saves https://example.com/page#part as a target and a location.
        self.assertEqual(
            self.convert(b'Target="https://example.com/page"',
                         b'<hyperlink ref="A1" r:id="rId1" location="part"/><hyperlink ref="B1" r:id="rId1"/>'),
            "<a href='https://example.com/page#part'>one</a>,<a href='https://example.com/page'>two</a>\n")

    def test_quotes_in_the_location_are_escaped(self):
        self.assertEqual(
            self.convert(b'Target="book.xlsx"',
                         b'''<hyperlink ref="A1" r:id="rId1" location="'My Sheet'!A1"/>'''),
            "<a href='book.xlsx#%27My Sheet%27!A1'>one</a>,two\n")

    def test_location_with_other_letters(self):
        self.assertEqual(
            self.convert(b'Target="book.xlsx"', u'<hyperlink ref="A1" r:id="rId1" location="\u00dcbersicht!A1"/>'.encode('utf-8')),
            u"<a href='book.xlsx#\u00dcbersicht!A1'>one</a>,two\n")

    def test_target_with_a_fragment_is_kept(self):
        self.assertEqual(
            self.convert(b'Target="http://e/#p"', b'<hyperlink ref="A1" r:id="rId1" location="p"/>'),
            "<a href='http://e/#p'>one</a>,two\n")

    def test_empty_location_adds_nothing(self):
        self.assertEqual(
            self.convert(b'Target="http://e/"', b'<hyperlink ref="A1" r:id="rId1" location=""/>'),
            "<a href='http://e/'>one</a>,two\n")

    def test_link_without_a_target_is_skipped(self):
        self.assertEqual(
            self.convert(b'', b'<hyperlink ref="A1" r:id="rId1" location="part"/>'), "one,two\n")


if __name__ == '__main__':
    unittest.main()
