import io
import os
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from xlsx2csv import Xlsx2csv


class StdinTests(unittest.TestCase):
    def test_stdin_replaced_with_a_stream_in_memory(self):
        with open(os.path.join(ROOT, "test", "junk-small.xlsx"), "rb") as f:
            data = f.read()
        output = io.StringIO()
        stdin = sys.stdin
        sys.stdin = io.TextIOWrapper(io.BytesIO(data))
        try:
            Xlsx2csv("-").convert(output)
        finally:
            sys.stdin = stdin
        with io.open(os.path.join(ROOT, "test", "junk-small.csv"), encoding="utf-8") as f:
            self.assertEqual(output.getvalue().replace("\r", ""), f.read())


if __name__ == '__main__':
    unittest.main()