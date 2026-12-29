import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from xlsx2csv import Xlsx2csv


TEST_DIR = Path(__file__).resolve().parent


class TestTsvExtension(unittest.TestCase):
    def test_tab_delimiter_uses_tsv_extension_for_directory_output(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            out_dir = Path(tmpdir) / "out"
            out_dir.mkdir()
            with Xlsx2csv(str(TEST_DIR / "datetime.xlsx"), delimiter="\t") as converter:
                converter.convert(str(out_dir), sheetid=0)
            self.assertTrue(list(out_dir.glob("*.tsv")))
            self.assertEqual(list(out_dir.glob("*.csv")), [])

    def test_recursive_conversion_uses_delimiter_extension(self):
        script = str(TEST_DIR.parent / "xlsx2csv.py")
        expected_csv = (TEST_DIR / "empty_row.csv").read_text(encoding="utf-8")
        for delimiter, extension in (("tab", "tsv"), ("comma", "csv")):
            for explicit_outdir in (False, True):
                with self.subTest(delimiter=delimiter, explicit_outdir=explicit_outdir):
                    with tempfile.TemporaryDirectory() as tmpdir:
                        infile_dir = Path(tmpdir) / "input"
                        nested_dir = infile_dir / "nested"
                        nested_dir.mkdir(parents=True)
                        shutil.copyfile(TEST_DIR / "empty_row.xlsx", infile_dir / "root.xlsx")
                        shutil.copyfile(TEST_DIR / "empty_row.xlsx", nested_dir / "nested.xlsx")
                        command = [sys.executable, script, "-d", delimiter, str(infile_dir)]
                        if explicit_outdir:
                            outdir = Path(tmpdir) / "output"
                            outdir.mkdir()
                            command.append(str(outdir))
                            output_dirs = (outdir, outdir)
                        else:
                            output_dirs = (infile_dir, nested_dir)

                        subprocess.check_output(command)

                        expected = expected_csv.replace(",", "\t") if extension == "tsv" else expected_csv
                        for outdir, stem in zip(output_dirs, ("root", "nested")):
                            output = outdir / (stem + "." + extension)
                            self.assertTrue(output.is_file(), str(output))
                            self.assertEqual(output.read_text(encoding="utf-8"), expected)
                            other_extension = "csv" if extension == "tsv" else "tsv"
                            self.assertFalse((outdir / (stem + "." + other_extension)).exists())


if __name__ == "__main__":
    unittest.main()
