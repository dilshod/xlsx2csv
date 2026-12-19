import os
import sys
import tempfile
import unittest
import zipfile
from xml.sax.saxutils import quoteattr

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Xlsx2csv


def write_workbook(path, sheet_names):
    sheets = range(1, len(sheet_names) + 1)
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('[Content_Types].xml',
                   '<?xml version="1.0" encoding="UTF-8"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   + ''.join('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i for i in sheets)
                   + '</Types>')
        z.writestr('_rels/.rels',
                   '<?xml version="1.0" encoding="UTF-8"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                   '</Relationships>')
        z.writestr('xl/workbook.xml',
                   '<?xml version="1.0" encoding="UTF-8"?>'
                   '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                   + ''.join('<sheet name=%s sheetId="%d" r:id="rId%d"/>' % (quoteattr(name), i, i) for i, name in zip(sheets, sheet_names))
                   + '</sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels',
                   '<?xml version="1.0" encoding="UTF-8"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + ''.join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, i) for i in sheets)
                   + '</Relationships>')
        for i in sheets:
            z.writestr('xl/worksheets/sheet%d.xml' % i,
                       '<?xml version="1.0" encoding="UTF-8"?>'
                       '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
                       '<row r="1"><c r="A1" t="inlineStr"><is><t>sheet %d</t></is></c></row>'
                       '</sheetData></worksheet>' % i)


class SheetOutputPathTests(unittest.TestCase):
    def test_sheet_names_stay_inside_output_directory(self):
        with tempfile.TemporaryDirectory() as directory:
            outside = os.path.join(directory, 'outside')
            target = os.path.join(directory, 'absolute')
            names = ['Normal', '../outside', target, 'a\\b', 'c:d', '..']
            source = os.path.join(directory, 'book.xlsx')
            write_workbook(source, names)
            outdir = os.path.join(directory, 'out')
            with Xlsx2csv(source) as converter:
                converter.convert(outdir, sheetid=0)

            self.assertFalse(os.path.exists(outside + '.csv'))
            self.assertFalse(os.path.exists(target + '.csv'))
            self.assertEqual(sorted(os.listdir(directory)), ['book.xlsx', 'out'])
            expected = ['Normal.csv', '.._outside.csv', target.replace('/', '_').replace('\\', '_').replace(':', '_') + '.csv',
                        'a_b.csv', 'c_d.csv', '...csv']
            self.assertEqual(sorted(os.listdir(outdir)), sorted(expected))
            with open(os.path.join(outdir, '.._outside.csv')) as f:
                self.assertEqual(f.read().strip(), 'sheet 2')


if __name__ == '__main__':
    unittest.main()
