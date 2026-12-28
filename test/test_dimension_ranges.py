import io
import os
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from xlsx2csv import Xlsx2csv

SOURCE = os.path.join(ROOT, 'test', 'empty_row.xlsx')
SHEET_NS = b'http://schemas.openxmlformats.org/spreadsheetml/2006/main'


def patched_copy(path, old, new):
    with zipfile.ZipFile(SOURCE) as src, zipfile.ZipFile(path, 'w') as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == 'xl/worksheets/sheet1.xml':
                patched = re.sub(old, new, data, count=1)
                assert patched != data
                data = patched
            dst.writestr(item, data)


def convert(path, *args):
    # run in a subprocess so that an endless loop fails the test instead of hanging it
    return subprocess.run([sys.executable, os.path.join(ROOT, 'xlsx2csv.py')] + list(args) + [path],
                          stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=20)


class DimensionRangeTests(unittest.TestCase):
    def expected(self):
        out = io.StringIO()
        with Xlsx2csv(SOURCE) as converter:
            converter.convert(out)
        return out.getvalue().encode('utf-8')

    def check(self, old, new, *args):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'book.xlsx')
            patched_copy(path, old, new)
            result = convert(path, *args)
            self.assertEqual(result.returncode, 0, result.stderr)
            return result.stdout.replace(b'\r', b'')

    def test_prefixed_dimension_pads_first_row(self):
        out = self.check(rb'<dimension ref="[^"]*" />', b'<x:dimension xmlns:x="%s" ref="A1:O3" />' % SHEET_NS)
        self.assertEqual(out.splitlines()[0], self.expected().splitlines()[0] + b',,')

    def test_ignores_foreign_unbound_and_nested_dimensions(self):
        expected = self.expected().replace(b'\r', b'')
        for tag in (b'<alt:dimension ref="A1:O3" />',
                    b'<dimension xmlns="urn:other" ref="A1:O3" />',
                    b'<unbound:dimension ref="A1:O3" />',
                    b'<alt:info><dimension ref="A1:O3" /></alt:info>',
                    b'<alt:info><alt:sheetData><alt:sheetData/></alt:sheetData>'
                    b'<x:dimension xmlns:x="%s" ref="A1:O3" /></alt:info>' % SHEET_NS):
            with self.subTest(tag=tag):
                out = self.check(rb'(<worksheet\b[^>]*)(><dimension [^>]*/>)',
                                 rb'\1 xmlns:alt="urn:example:worksheet-annotation"\2' + tag)
                self.assertEqual(out, expected)

    def test_dimension_uses_root_binding_after_local_override(self):
        out = self.check(rb'(<worksheet\b[^>]*)><dimension [^>]*/>',
                         rb'\1 xmlns:ss="http://purl.oclc.org/ooxml/spreadsheetml/main">'
                         b'<ss:dimension xmlns:ss="urn:other" ref="A1:N3" />'
                         b'<ss:dimension ref="A1:O3" />'
                         b'<ss:dimension xmlns:ss="urn:other" ref="A1:P3" />')
        self.assertEqual(out.splitlines()[0], self.expected().splitlines()[0] + b',,')

    def test_dimension_without_ref_is_ignored(self):
        expected = self.expected().replace(b'\r', b'')
        for tag in (b'<dimension />', b'<x:dimension xmlns:x="%s" />' % SHEET_NS):
            with self.subTest(tag=tag):
                self.assertEqual(self.check(rb'<dimension ref="[^"]*" />', tag), expected)

    def test_reversed_dimension_does_not_hang(self):
        out = self.check(rb'<dimension ref="[^"]*" />', b'<dimension ref="B1:A1" />')
        self.assertEqual(out, self.expected().replace(b'\r', b''))

    def test_dimension_wider_than_a_worksheet_is_ignored(self):
        out = self.check(rb'<dimension ref="[^"]*" />', b'<dimension ref="A1:ZZZZZZZ1" />')
        self.assertEqual(out, self.expected().replace(b'\r', b''))

    def test_lowercase_dimension_end_is_ignored(self):
        out = self.check(rb'<dimension ref="[^"]*" />', b'<dimension ref="A1:a1" />')
        self.assertEqual(out, self.expected().replace(b'\r', b''))

    def test_reversed_merge_cell_does_not_hang(self):
        self.check(rb'</sheetData>', b'</sheetData><mergeCells count="1"><mergeCell ref="B1:A1"/></mergeCells>', '-m')

    def test_row_spans_wider_than_a_worksheet_are_capped(self):
        out = self.check(rb'<row r="1" ', b'<row r="1" spans="1:4000000000" ')
        self.assertEqual(out.split(b'\n')[0].count(b','), 16383)

    def test_cells_beyond_the_last_column_are_dropped(self):
        out = self.check(rb'<c r="A1"', b'<c r="ZZZZZZZ1"')
        self.assertLess(len(out), 10000)

    def test_huge_row_number_stops_at_the_last_worksheet_row(self):
        out = self.check(rb'</sheetData>', b'<row r="4000000000"><c r="A4000000000" t="inlineStr"><is><t>x</t></is></c></row></sheetData>')
        self.assertEqual(out.count(b'\n'), 1048576)

    def test_rows_going_backwards_do_not_repeat_the_gap(self):
        def row(r, v):
            return b'<row r="%d"><c r="A%d" t="inlineStr"><is><t>%s</t></is></c></row>' % (r, r, v)
        out = self.check(rb'</sheetData>', row(5000, b'x') + row(4, b'y') + row(5000, b'z') + b'</sheetData>')
        self.assertLess(out.count(b'\n'), 5010)

    def test_merge_range_outside_the_worksheet_is_ignored(self):
        self.check(rb'</sheetData>', b'</sheetData><mergeCells count="1"><mergeCell ref="A1:ZZZZZZZ999999999"/></mergeCells>', '-m')

    def test_long_bracketed_number_format_is_fast(self):
        # the date-format check used a regex that took cubic time in the format length
        fmt = '[d' * 2400
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'book.xlsx')
            with zipfile.ZipFile(SOURCE) as src, zipfile.ZipFile(path, 'w') as dst:
                for item in src.infolist():
                    data = src.read(item.filename)
                    if item.filename == 'xl/styles.xml':
                        data = (b'<?xml version="1.0" encoding="UTF-8"?>'
                                b'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                                b'<numFmts count="1"><numFmt numFmtId="164" formatCode="' + fmt.encode() + b'"/></numFmts>'
                                b'<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs>'
                                b'</styleSheet>')
                    elif item.filename == 'xl/worksheets/sheet1.xml':
                        data = (b'<?xml version="1.0" encoding="UTF-8"?>'
                                b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
                                b'<row r="1">' + b''.join(b'<c s="1"><v>1</v></c>' for _ in range(20)) + b'</row>'
                                b'</sheetData></worksheet>')
                    dst.writestr(item, data)
            result = convert(path)
            self.assertEqual(result.returncode, 0, result.stderr)


if __name__ == '__main__':
    unittest.main()
