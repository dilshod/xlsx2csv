import io
import ntpath
import os
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import xlsx2csv


class HyperlinkPathTests(unittest.TestCase):
    def test_hyperlinks_with_windows_path_rules(self):
        fixtures = Path(__file__).parent
        for case in ('hyperlinks', 'hyperlinks_continous'):
            with self.subTest(case=case):
                output = io.StringIO()
                expected = (fixtures / (case + '.csv')).read_text(encoding='utf-8')
                with xlsx2csv.Xlsx2csv(str(fixtures / (case + '.xlsm')),
                                      hyperlinks=True) as converter:
                    # Exercise Windows archive lookup even when the tests run on Unix.
                    with patch.object(xlsx2csv, 'os', SimpleNamespace(path=ntpath)):
                        converter.convert(output)
                self.assertEqual(output.getvalue(), expected)

    def test_hyperlinks_are_still_opt_in(self):
        source = Path(__file__).parent / 'hyperlinks.xlsm'
        output = io.StringIO()
        with xlsx2csv.Xlsx2csv(str(source)) as converter:
            with patch.object(converter.ziphandle, 'open', wraps=converter.ziphandle.open) as open_part:
                converter.convert(output)
        opened = [args[0] for args, _ in open_part.call_args_list]
        self.assertNotIn('xl/worksheets/_rels/sheet1.xml.rels', opened)
        self.assertEqual(output.getvalue(), 'google,yahoo,gmail,reddit,github\n')


if __name__ == '__main__':
    unittest.main()
