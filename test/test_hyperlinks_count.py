import io
import os
import sys
import tempfile
import unittest
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from xlsx2csv import Xlsx2csv

SOURCE = os.path.join(ROOT, 'test', 'hyperlinks.xlsm')


class HyperlinksCountTests(unittest.TestCase):
    def convert(self, path):
        out = io.StringIO()
        with Xlsx2csv(path, hyperlinks=True) as converter:
            converter.convert(out)
        return out.getvalue()

    def test_links_follow_cells_with_omitted_references(self):
        # Infer A1 and B1 at the start, then D1 and E1 after explicit C1.
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'book.xlsm')
            with zipfile.ZipFile(SOURCE) as src, zipfile.ZipFile(path, 'w') as dst:
                for item in src.infolist():
                    data = src.read(item.filename)
                    if item.filename == 'xl/worksheets/sheet1.xml':
                        for ref in (b'A1', b'B1', b'D1', b'E1'):
                            cell = b'<c r="' + ref + b'"'
                            self.assertIn(cell, data)
                            data = data.replace(cell, b'<c', 1)
                    dst.writestr(item, data)
            self.assertEqual(self.convert(path), self.convert(SOURCE))

    def test_hyperlinks_element_with_count_attribute(self):
        # CT_Hyperlinks allows a count attribute, e.g.
        # <hyperlinks count="5">; the links must still be included.
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'book.xlsm')
            with zipfile.ZipFile(SOURCE) as src, \
                    zipfile.ZipFile(path, 'w') as dst:
                for item in src.infolist():
                    data = src.read(item.filename)
                    if item.filename == 'xl/worksheets/sheet1.xml':
                        patched = data.replace(
                            b'<hyperlinks>', b'<hyperlinks count="5">', 1)
                        assert patched != data
                        data = patched
                    dst.writestr(item, data)
            self.assertEqual(self.convert(path), self.convert(SOURCE))
            self.assertIn('https://www.google.com/', self.convert(path))


if __name__ == '__main__':
    unittest.main()
