import io
import os
import sys
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Xlsx2csv


def insert_before_root(source, part, node):
    data = io.BytesIO()
    with zipfile.ZipFile(data, 'w') as target:
        for name in source.namelist():
            content = source.read(name)
            if name == part:
                # Keep any XML declaration first.
                pos = content.index(b'?>') + 2 if content.startswith(b'<?xml ') else 0
                content = content[:pos] + node + content[pos:]
            target.writestr(name, content)
    data.seek(0)
    return data


class XmlPrologTests(unittest.TestCase):
    def test_nodes_before_document_element(self):
        folder = os.path.dirname(__file__)
        with open(os.path.join(folder, 'percentage.csv'), encoding='utf-8') as f:
            expected = f.read()
        with zipfile.ZipFile(os.path.join(folder, 'percentage.xlsx')) as source:
            for part in ('[Content_Types].xml', 'xl/workbook.xml', 'xl/styles.xml'):
                for node in (b'<!-- exported workbook -->', b'<?generator test?>'):
                    with self.subTest(part=part, node=node):
                        data = insert_before_root(source, part, node)
                        output = io.StringIO()
                        with Xlsx2csv(data) as converter:
                            converter.convert(output)
                        self.assertEqual(output.getvalue(), expected)


if __name__ == '__main__':
    unittest.main()
