import tempfile
import unittest
from pathlib import Path

from xlsx2csv import Xlsx2csv


class TestTsvExtension(unittest.TestCase):
    def test_tab_delimiter_uses_tsv_extension_for_directory_output(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            out_dir = Path(tmpdir) / "out"
            out_dir.mkdir()
            Xlsx2csv("test/datetime.xlsx", delimiter="\t").convert(str(out_dir), sheetid=0)
            tsv_files = list(out_dir.glob("*.tsv"))
            csv_files = list(out_dir.glob("*.csv"))
            self.assertTrue(len(tsv_files) >= 1)
            self.assertEqual(csv_files, [])


if __name__ == "__main__":
    unittest.main()
