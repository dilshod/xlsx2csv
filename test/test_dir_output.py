import os
import shutil
import subprocess
import sys
import tempfile
import unittest

TEST_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPT = os.path.join(os.path.dirname(TEST_DIR), 'xlsx2csv.py')

sys.path.insert(0, os.path.dirname(TEST_DIR))
from xlsx2csv import convert_recursive


class DirOutputTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.directory)
        os.mkdir(os.path.join(self.directory, 'in'))
        for name in ('junk-small', 'empty_row'):
            shutil.copy(os.path.join(TEST_DIR, name + '.xlsx'), os.path.join(self.directory, 'in'))

    def convert(self, *args):
        subprocess.check_output([sys.executable, SCRIPT] + list(args), cwd=self.directory)

    def read(self, *path):
        with open(os.path.join(self.directory, *path), 'rb') as f:
            return f.read()

    def expected(self, name):
        with open(os.path.join(TEST_DIR, name + '.csv'), 'rb') as f:
            return f.read().replace(b'\r\n', b'\n')

    def test_new_output_directory_gets_one_file_per_workbook(self):
        for target in ('out', 'new/nested', 'slash/'):
            self.convert('in', target)
            for name in ('junk-small', 'empty_row'):
                self.assertEqual(self.read(target, name + '.csv'), self.expected(name))

    def test_new_output_directory_with_all_sheets(self):
        self.convert('-a', 'in', 'out')
        self.assertEqual(sorted(os.listdir(os.path.join(self.directory, 'out'))),
                         ['empty_row.csv', 'junk-small.csv'])

    def test_csv_or_tsv_path_stays_a_file(self):
        os.remove(os.path.join(self.directory, 'in', 'empty_row.xlsx'))
        for target in ('result.csv', 'result.TSV'):
            self.convert('in', target)
            self.assertEqual(self.read(target), self.expected('junk-small'))

    def test_empty_output_path_writes_next_to_the_workbooks(self):
        convert_recursive(os.path.join(self.directory, 'in'), 1, '', {})
        self.assertEqual(self.read('in', 'junk-small.csv').replace(b'\r\n', b'\n'), self.expected('junk-small'))


if __name__ == '__main__':
    unittest.main()
