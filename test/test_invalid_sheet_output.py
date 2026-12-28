import io
import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path, PurePath

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import SheetNotFoundException, Xlsx2csv, XlsxValueError


class InvalidSheetOutputTests(unittest.TestCase):
    def test_sheet_order_with_another_relationship_prefix(self):
        source = Path(__file__).parent / 'sheets_order.xlsx'
        book = io.BytesIO()
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(book, 'w') as dst:
            for name in src.namelist():
                data = src.read(name)
                if name == 'xl/workbook.xml':
                    data = data.replace(b'xmlns:r=', b'xmlns:rel=').replace(b'r:id=', b'rel:id=')
                dst.writestr(name, data)

        out = io.StringIO()
        with Xlsx2csv(book) as converter:
            converter.convert(out, sheetid=0)
        self.assertEqual(out.getvalue(), source.with_suffix('.csv').read_text(encoding='utf-8'))

    def test_single_sheet_path_matches_string(self):
        source = Path(__file__).parent / 'sheets_order.xlsx'
        with tempfile.TemporaryDirectory() as directory:
            reference = Path(directory) / 'reference.csv'
            target = Path(directory) / 'sheet.csv'
            with Xlsx2csv(str(source)) as converter:
                converter.convert(str(reference))
                converter.convert(PurePath(target))
            self.assertEqual(target.read_bytes(), reference.read_bytes())

            class BytesPath:
                def __fspath__(self):
                    return os.fsencode(str(Path(directory) / 'bytes.csv'))
            with Xlsx2csv(str(source)) as converter:
                converter.convert(BytesPath())
            self.assertEqual((Path(directory) / 'bytes.csv').read_bytes(), reference.read_bytes())

    def test_all_sheets_path_directory_matches_string(self):
        source = Path(__file__).parent / 'sheets_order.xlsx'
        with tempfile.TemporaryDirectory() as directory:
            reference = Path(directory) / 'reference'
            with Xlsx2csv(str(source)) as converter:
                converter.convert(str(reference), sheetid=0)
            expected = {f.name: f.read_bytes() for f in reference.glob('*.csv')}
            self.assertGreater(len(expected), 1)
            for existing in (False, True):
                target = Path(directory) / ('existing' if existing else 'new')
                if existing:
                    target.mkdir()
                with Xlsx2csv(str(source)) as converter:
                    converter.convert(target, sheetid=0)
                self.assertTrue(target.is_dir())
                self.assertEqual({f.name: f.read_bytes() for f in target.glob('*.csv')}, expected)

    def test_invalid_sheet_preserves_output(self):
        source = Path(__file__).parent / 'sheets.xlsx'
        with tempfile.TemporaryDirectory() as directory:
            for as_path in (False, True):
                existing = Path(directory) / 'existing.csv'
                existing.write_text('keep existing report', encoding='utf-8')
                missing = Path(directory) / 'missing.csv'
                for target in (existing, missing):
                    with Xlsx2csv(str(source)) as converter:
                        with self.assertRaises(XlsxValueError):
                            converter.convert(target if as_path else str(target), sheetid=9999)
                self.assertEqual(existing.read_text(encoding='utf-8'), 'keep existing report')
                self.assertFalse(missing.exists())

    def test_missing_worksheet_part_preserves_output(self):
        source = Path(__file__).parent / 'sheets.xlsx'
        with tempfile.TemporaryDirectory() as directory:
            broken = Path(directory) / 'broken.xlsx'
            with zipfile.ZipFile(str(source)) as src, zipfile.ZipFile(str(broken), 'w') as dst:
                for item in src.infolist():
                    if item.filename != 'xl/worksheets/sheet2.xml':
                        dst.writestr(item, src.read(item.filename))
            existing = Path(directory) / 'existing.csv'
            existing.write_text('keep existing report', encoding='utf-8')
            missing = Path(directory) / 'missing.csv'
            for target in (existing, missing):
                with Xlsx2csv(str(broken)) as converter:
                    with self.assertRaises(SheetNotFoundException):
                        converter.convert(str(target), sheetid=2)
            self.assertEqual(existing.read_text(encoding='utf-8'), 'keep existing report')
            self.assertFalse(missing.exists())


if __name__ == '__main__':
    unittest.main()
