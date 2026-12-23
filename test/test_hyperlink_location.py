import csv
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Relationships, Sheet, SharedStrings, Styles, Workbook


class HyperlinkLocationTests(unittest.TestCase):
    def test_location_is_added_to_the_target(self):
        # Excel saves https://example.com/page#part as a target and a location.
        relationships = Relationships()
        relationships.parse(io.BytesIO(b'''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Target="https://example.com/page" TargetMode="External"/>
</Relationships>'''))
        xml = b'''<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetData><row r="1"><c r="A1" t="str"><v>one</v></c><c r="B1" t="str"><v>two</v></c></row></sheetData>
<hyperlinks><hyperlink ref="A1" r:id="rId1" location="part"/><hyperlink ref="B1" r:id="rId1"/></hyperlinks></worksheet>'''
        output = io.StringIO()
        sheet = Sheet(Workbook(), SharedStrings(), Styles(), io.BytesIO(xml))
        sheet.relationships = relationships
        sheet.set_include_hyperlinks(True)
        sheet.to_csv(csv.writer(output, lineterminator='\n'))
        self.assertEqual(output.getvalue(), "<a href='https://example.com/page#part'>one</a>,"
                                            "<a href='https://example.com/page'>two</a>\n")


if __name__ == '__main__':
    unittest.main()
