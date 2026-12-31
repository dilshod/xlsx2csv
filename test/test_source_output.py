import io
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import OutFileAlreadyExistsException, Xlsx2csv


class SourceOutputTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)
        self.source = self.directory / 'input.xlsx'
        self.original = (Path(__file__).parent / 'sheets.xlsx').read_bytes()
        self.source.write_bytes(self.original)

    def test_cli_does_not_truncate_input(self):
        result = subprocess.run([sys.executable, './xlsx2csv.py', str(self.source), str(self.source)],
                                capture_output=True)
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(self.source.read_bytes(), self.original)
        self.assertIn(b'input workbook', result.stderr)

    def test_path_api_does_not_truncate_input(self):
        with Xlsx2csv(self.source) as converter:
            with self.assertRaises(OutFileAlreadyExistsException):
                converter.convert(self.source)
        self.assertEqual(self.source.read_bytes(), self.original)

    def test_hardlink_output_does_not_truncate_input(self):
        alias = self.directory / 'alias.csv'
        try:
            os.link(self.source, alias)
        except (OSError, NotImplementedError):
            self.skipTest('hard links unavailable')
        with self.source.open('rb') as source_handle:
            with Xlsx2csv(source_handle) as converter:
                with self.assertRaises(OutFileAlreadyExistsException):
                    converter.convert(alias)
        self.assertEqual(self.source.read_bytes(), self.original)
        self.assertEqual(alias.read_bytes(), self.original)

    def test_symlink_output_does_not_truncate_input(self):
        alias = self.directory / 'alias.csv'
        try:
            alias.symlink_to(self.source)
        except (OSError, NotImplementedError):
            self.skipTest('symbolic links unavailable')
        with Xlsx2csv(str(self.source)) as converter:
            with self.assertRaises(OutFileAlreadyExistsException):
                converter.convert(str(alias))
        self.assertEqual(self.source.read_bytes(), self.original)
        self.assertEqual(alias.read_bytes(), self.original)

    def test_distinct_existing_csv_is_still_overwritten(self):
        target = self.directory / 'report.csv'
        target.write_text('old report', encoding='utf-8')
        with Xlsx2csv(self.source) as converter:
            expected = io.StringIO()
            converter.convert(expected)
            converter.convert(target)
        self.assertEqual(target.read_text(encoding='utf-8'), expected.getvalue())
        self.assertEqual(self.source.read_bytes(), self.original)

    def test_memory_workbook_can_write_csv_path(self):
        target = self.directory / 'report.csv'
        target.write_text('old report', encoding='utf-8')
        with Xlsx2csv(io.BytesIO(self.original)) as converter:
            expected = io.StringIO()
            converter.convert(expected)
            converter.convert(target)
        self.assertEqual(target.read_text(encoding='utf-8'), expected.getvalue())


if __name__ == '__main__':
    unittest.main()
