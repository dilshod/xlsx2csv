#!/usr/bin/env python
#
# The MIT License
#
# Copyright (c) 2025 Dilshod Temirkhodjaev
#
# Permission is hereby granted, free of charge, to any person obtaining a copy
# of this software and associated documentation files (the "Software"), to deal
# in the Software without restriction, including without limitation the rights
# to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
# copies of the Software, and to permit persons to whom the Software is
# furnished to do so, subject to the following conditions:
#
# The above copyright notice and this permission notice shall be included in all
# copies or substantial portions of the Software.
#
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
# SOFTWARE.

__author__ = "Dilshod Temirkhodjaev <tdilshod@gmail.com>"
__license__ = "MIT"
__version__ = "0.8.8"

import csv, datetime, math, zipfile, sys, os, posixpath, re, signal, io
import xml.parsers.expat
from decimal import Decimal, InvalidOperation, localcontext, ROUND_HALF_UP
from xml.dom import minidom

try:
    # python2.4
    from cStringIO import StringIO
except:
    pass
try:
    from argparse import ArgumentParser
except:
    # python2.4
    from optparse import OptionParser

try:
    from typing import Union, Optional, Dict, Any, IO, List, TextIO, BinaryIO
    from types import TracebackType
except ImportError:
    # python2.4 or older versions without typing
    Union = None
    Optional = None
    Dict = None
    Any = None
    IO = None
    List = None
    TextIO = None
    BinaryIO = None
    TracebackType = None

# see also ruby-roo lib at: http://github.com/hmcgowan/roo
FORMATS = {
    'general': 'float',
    '0': 'float',
    '0.00': 'float',
    '#,##0': 'float',
    '#,##0.00': 'float',
    '0%': 'percentage',
    '0.00%': 'percentage',
    '0.00e+00': 'float',
    'mm-dd-yy': 'date',
    'd-mmm-yy': 'date',
    'd-mmm': 'date',
    'mmm-yy': 'date',
    'h:mm am/pm': 'date',
    'h:mm:ss am/pm': 'date',
    'h:mm': 'time',
    'h:mm:ss': 'time',
    'm/d/yy h:mm': 'date',
    '#,##0 ;(#,##0)': 'float',
    '#,##0 ;[red](#,##0)': 'float',
    '#,##0.00;(#,##0.00)': 'float',
    '#,##0.00;[red](#,##0.00)': 'float',
    'mm:ss': 'time',
    '[h]:mm:ss': 'time',
    'mmss.0': 'time',
    '##0.0e+0': 'float',
    '@': 'float',
    'yyyy\\-mm\\-dd': 'date',
    'dd/mm/yy': 'date',
    'hh:mm:ss': 'time',
    "dd/mm/yy\\ hh:mm": 'date',
    'dd/mm/yyyy hh:mm:ss': 'date',
    'yy-mm-dd': 'date',
    'd-mmm-yyyy': 'date',
    'm/d/yy': 'date',
    'm/d/yyyy': 'date',
    'dd-mmm-yyyy': 'date',
    'dd/mm/yyyy': 'date',
    'mm/dd/yy h:mm am/pm': 'date',
    'mm/dd/yy hh:mm': 'date',
    'mm/dd/yyyy h:mm am/pm': 'date',
    'mm/dd/yyyy hh:mm:ss': 'date',
    'yyyy-mm-dd hh:mm:ss': 'date',
    '#,##0;(#,##0)': 'float',
    '_(* #,##0_);_(* (#,##0);_(* "-"??_);_(@_)': 'float',
    '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)': 'float'
}
STANDARD_FORMATS = {
    0: 'general',
    1: '0',
    2: '0.00',
    3: '#,##0',
    4: '#,##0.00',
    9: '0%',
    10: '0.00%',
    11: '0.00e+00',
    12: '# ?/?',
    13: '# ??/??',
    14: 'mm-dd-yy',
    15: 'd-mmm-yy',
    16: 'd-mmm',
    17: 'mmm-yy',
    18: 'h:mm am/pm',
    19: 'h:mm:ss am/pm',
    20: 'h:mm',
    21: 'h:mm:ss',
    22: 'm/d/yy h:mm',
    37: '#,##0 ;(#,##0)',
    38: '#,##0 ;[red](#,##0)',
    39: '#,##0.00;(#,##0.00)',
    40: '#,##0.00;[red](#,##0.00)',
    45: 'mm:ss',
    46: '[h]:mm:ss',
    47: 'mmss.0',
    48: '##0.0e+0',
    49: '@',
}


def sheet_file_name(sheetname):
    """Turn a sheet name into a file name for directory output.

    Sheet names come from the workbook, so a crafted file can use names like
    "../x" or "/tmp/x" to make os.path.join() write outside the output
    directory. Excel does not allow / \\ or : in sheet names, so replacing
    them does not change the output for workbooks Excel writes."""
    return re.sub(r'[/\\:]', '_', sheetname)


# Largest number of columns (column XFD) and rows in a worksheet.
MAX_COLUMNS = 16384
MAX_ROWS = 1048576


def column_number(name):
    """Column letters to a 1-based number: "A" -> 1, "Z" -> 26, "AA" -> 27."""
    t = 0
    for i in name:
        t = t * 26 + ord(i) - 64
    return t


def column_name(number):
    """1-based column number to letters, the inverse of column_number()."""
    name = ""
    t = number - 1
    while t >= 0:
        name = chr(t % 26 + 65) + name
        t = t // 26 - 1
    return name


def round_half_up(number, digits):
    """Format a decimal number with the given count of decimal places. Excel
    rounds .5 away from zero and doesn't show a minus sign for zero."""
    with localcontext() as ctx:
        ctx.prec = 400  # enough for any float
        rounded = number.quantize(Decimal(10) ** -digits, ROUND_HALF_UP)
        return "{0:f}".format(rounded or abs(rounded))


def strip_format_literals(format_str):
    """Remove literal text from a number format code: quoted text such as
    0 "pcs" and _x / *x padding. What is left holds only format characters."""
    return re.sub(r'"[^"]*"|[_*].', '', format_str)


def unescape_format(format_code):
    """Remove the backslashes from a number format code. An escaped letter,
    such as \\d, is literal text, so it is quoted instead."""
    def unescape(match):
        if match.group(1):
            return '"%s"' % match.group(1)
        return match.group().replace('\\', '')
    return re.sub(r'"[^"]*"|\\([^\W\d_])|\\', unescape, format_code)


# Locale tag of a number format code. It holds a hexadecimal id or a language
# name: [$-409], [$-en-US], [$-en-US,101], [$-x-sysdate].
LOCALE_TAG = re.compile(r"\[\$-[^\[\]]*\]")


def is_date_format(format_str):
    """Tell if a number format code has date or time codes. The letters in a
    locale tag are not codes, so the tag is emptied first."""
    format_str = LOCALE_TAG.sub("[]", format_str)
    return re.match(".*[hsmdyY]", strip_format_literals(format_str)) and not re.match(
        r"[^\[\n]*\[[^dmhys\n]*[dmhys][^\]\n]*\]", format_str)


def am_pm_text(format_code, hour):
    """Return the AM/PM or A/P text Excel shows for the hour, in the case the
    format code uses for that half of the day, or None if there is none."""
    match = re.search(r"(am)/(pm)|(a)/(p)", format_code, re.IGNORECASE)
    if not match:
        return None
    am, pm = match.group(1, 2)
    if am is None:
        am, pm = match.group(3, 4)
    if hour < 12:
        return am
    return pm


def date_strftime_format(format_str, format_code, hour, month_initial=""):
    """Return the strftime format for an Excel date format code, for a time
    at the given hour (the AM/PM text depends on it) in a month whose name
    starts with month_initial (the mmmmm code depends on it)."""
    # h and hh are 24-hour hours unless the format has am/pm or a/p
    ampm = am_pm_text(format_code, hour)
    # keep literal text out of the replacements below
    literals = re.findall(r'"([^"]*)"', format_code)
    format_str = re.sub(r'"[^"]*"', "\0", format_str)
    hh = "%H"
    if ampm is not None:
        hh = "%I"
    # ignore ";@", don't know what does it mean right now
    # mmmmm is the first letter of the month name; strftime has no code
    # for it, so put the letter itself in. It is upper case and every
    # replacement below matches lower case codes, so it survives them.
    # It must go before mmmm, which would otherwise eat four of the five.
    dateformat = LOCALE_TAG.sub("", format_str) \
        .replace("am/pm", "%p").replace("a/p", "%p") \
        .replace("mmmmm", month_initial) \
        .replace(";@", "").replace("yyyy", "%Y").replace("yy", "%y") \
        .replace("hh", hh).replace("h", hh).replace("%H%H", "%H") \
        .replace("ss", "%S").replace("dddd", "%A").replace("ddd", "%a").replace("dd", "d").replace("d", "%d") \
        .replace("mmmm", "%B").replace("mmm", "%b")
    # m or mm right after an hour or right before seconds is minutes
    dateformat = re.sub(r"(%[HI][^A-Za-z%]*)mm?", r"\1%M", dateformat)
    dateformat = re.sub(r"mm?([^A-Za-z%]*%S)", r"%M\1", dateformat)
    dateformat = dateformat.replace("m", "%m").replace("%m%m", "%m")
    if ampm is not None:
        # Excel keeps the case the format uses: am/pm gives pm, A/P gives P
        dateformat = dateformat.replace("%p", ampm)
    for literal in literals:
        dateformat = dateformat.replace("\0", literal.replace("%", "%%"), 1)
    return str(dateformat)


EXCEL_ERROR_VALUES = [
    '#N/A', '#REF!', '#DIV/0!', '#CALC!', '#NAME?', '#NULL!', '#NUM!', '#SPILL!', '#VALUE!'
]
CONTENT_TYPES = set((
    'shared_strings',
    'styles',
    'workbook',
    'worksheet',
    'relationships',
))

DEFAULT_APP_PATH = "/xl"
DEFAULT_WORKBOOK_PATH = DEFAULT_APP_PATH + "/workbook.xml"

class XlsxException(Exception):
    pass


class InvalidXlsxFileException(XlsxException):
    pass


class SheetNotFoundException(XlsxException):
    pass


class OutFileAlreadyExistsException(XlsxException):
    pass


class XlsxValueError(XlsxException):
    pass


class Xlsx2csv:
    """
     Usage:
       with Xlsx2csv("test.xlsx", **params) as xlsx2csv:
           xlsx2csv.convert("test.csv", sheetid=1)

     Or for simple usage:
       Xlsx2csv("test.xlsx", **params).convert("test.csv", sheetid=1)
     Input:
       xlsxfile - path to file or filehandle
     options:
       sheetid - sheet no to convert (0 for all sheets)
       sheetname - sheet name to convert
       dateformat - override date/time format
       timeformat - override time format
       floatformat - override float format
       quoting - if and how to quote
       quotechar - CSV field quoting character (default: double quote)
       escapechar - CSV escape character (default: None)
       delimiter - csv columns delimiter symbol
       sheetdelimiter - sheets delimiter used when processing all sheets
       skip_empty_lines - skip empty lines
       skiprows - skip the first N output rows in each sheet
       skip_trailing_columns - skip trailing columns
       hyperlinks - include hyperlinks
       include_sheet_pattern - only include sheets named matching given pattern
       exclude_sheet_pattern - exclude sheets named matching given pattern
       exclude_hidden_sheets - exclude hidden sheets
       skip_hidden_rows - skip hidden rows
    """

    def __init__(self, xlsxfile, **options):
        # type: (Union[str, IO[bytes]], **Any) -> None
        self.ziphandle = None
        options.setdefault("delimiter", ",")
        options.setdefault("quoting", csv.QUOTE_MINIMAL)
        options.setdefault("quotechar", '"')
        options.setdefault("escapechar", None)
        options.setdefault("sheetdelimiter", "--------")
        options.setdefault("dateformat", None)
        options.setdefault("timeformat", None)
        options.setdefault("floatformat", None)
        options.setdefault("scifloat", False)
        options.setdefault("skip_empty_lines", False)
        options.setdefault("skiprows", 0)
        if type(options["skiprows"]) is not int or options["skiprows"] < 0:
            raise XlsxValueError("skiprows must be a non-negative integer")
        options.setdefault("skip_trailing_columns", False)
        options.setdefault("escape_strings", False)
        options.setdefault("no_line_breaks", False)
        options.setdefault("hyperlinks", False)
        options.setdefault("include_sheet_pattern", ["^.*$"])
        options.setdefault("exclude_sheet_pattern", [])
        options.setdefault("exclude_hidden_sheets", False)
        options.setdefault("merge_cells", False)
        options.setdefault("ignore_formats", [''])
        options.setdefault("lineterminator", "\n")
        options.setdefault("outputencoding", "utf-8")
        options.setdefault("skip_hidden_rows", True)
        options.setdefault("ignore_invalid_char_data", False)
        options.setdefault("ignore_percentage", False)

        self.options = options
        self.py3 = sys.version_info[0] == 3

        xlsxinputfile = None
        if xlsxfile == "-" and self.py3:
            xlsxfile = "STDIN"
            # on Windows seekable() is also True for a pipe
            if os.name != "nt" and sys.stdin.buffer.seekable():
                xlsxinputfile = sys.stdin.buffer
            else:
                xlsxinputfile = io.BytesIO(sys.stdin.buffer.read())
        elif xlsxfile == "-" and not self.py3:
            raise ValueError("The - notation for STDIN is not supported for python2")
        else:
            xlsxinputfile = xlsxfile

        try:
            self.ziphandle = zipfile.ZipFile(xlsxinputfile)
        except (zipfile.BadZipfile, IOError):
            raise InvalidXlsxFileException("Invalid xlsx file: " + str(xlsxfile))


        self.content_types = self._parse(ContentTypes, "/[Content_Types].xml")
        self.shared_strings = self._parse(SharedStrings, self.content_types.types["shared_strings"])
        self.styles = self._parse(Styles, self.content_types.types["styles"])
        self.workbook = self._parse(Workbook, self.content_types.types["workbook"])
        workbook_relationships = list(filter(lambda r: "book" in r, self.content_types.types["relationships"]))
        if len(workbook_relationships) > 0:
            self.workbook.relationships = self._parse(Relationships, workbook_relationships[0])
        else:
            self.workbook.relationships = Relationships()
        if self.options['escape_strings']:
            self.shared_strings.escape_strings()

    def __enter__(self):
        # type: () -> Xlsx2csv
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        # type: (Optional[type], Optional[Exception], Optional[TracebackType]) -> None
        self.close()

    def __del__(self):
        # Fallback cleanup, but prefer explicit close() or using as context manager
        self.close()

    def close(self):
        # type: () -> None
        """Explicitly close the underlying zip file handle."""
        if self.ziphandle:
            self.ziphandle.close()
            self.ziphandle = None

    def getSheetIdByName(self, name):
        # type: (str) -> Optional[int]
        for s in self.workbook.sheets:
            if s['name'] == name:
                return s['index']
        return None

    def convert(self, outfile, sheetid=1, sheetname=None):
        # type: (Union[str, TextIO], int, Optional[str]) -> None
        """outfile - path to file or filehandle"""
        if hasattr(outfile, "__fspath__"):
            outfile = os.fsdecode(outfile)
        if sheetname:
            sheetid = self.getSheetIdByName(sheetname)
            if not sheetid:
                raise XlsxException("Sheet '%s' not found" % sheetname)
        if sheetid > 0:
            self._convert(sheetid, outfile)
        else:
            if isinstance(outfile, str):
                if not os.path.exists(outfile):
                    os.makedirs(outfile)
                elif os.path.isfile(outfile):
                    raise OutFileAlreadyExistsException("File " + str(outfile) + " already exists!")

            for s in self.workbook.sheets:
                sheetname = s['name']
                sheetstate = s['state']

                # filter hidden sheets
                if sheetstate in ('hidden', 'veryHidden') and self.options['exclude_hidden_sheets']:
                    continue

                # filter sheets by include pattern
                include_sheet_pattern = self.options['include_sheet_pattern']
                if type(include_sheet_pattern) == type(""):  # optparser lib fix
                    include_sheet_pattern = [include_sheet_pattern]
                if len(include_sheet_pattern) > 0:
                    include = False
                    for pattern in include_sheet_pattern:
                        include = pattern and len(pattern) > 0 and re.match(pattern, sheetname)
                        if include:
                            break
                    if not include:
                        continue

                # filter sheets by exclude pattern
                exclude_sheet_pattern = self.options['exclude_sheet_pattern']
                if type(exclude_sheet_pattern) == type(""):  # optparser lib fix
                    exclude_sheet_pattern = [exclude_sheet_pattern]
                exclude = False
                for pattern in exclude_sheet_pattern:
                    exclude = pattern and len(pattern) > 0 and re.match(pattern, sheetname)
                    if exclude:
                        break
                if exclude:
                    continue

                if not self.py3:
                    sheetname = sheetname.encode('utf-8')
                of = outfile
                if isinstance(outfile, str):
                    of = os.path.join(outfile, sheet_file_name(sheetname) + '.csv')
                elif self.options['sheetdelimiter'] and len(self.options['sheetdelimiter']):
                    of.write(self.options['sheetdelimiter'] + " " + str(s['index']) + " - " + sheetname + self.options['lineterminator'])
                self._convert(s['index'], of)

    def _convert(self, sheet_index, outfile):
        sheets_filtered = list(filter(lambda s: s['index'] == sheet_index, self.workbook.sheets))
        if len(sheets_filtered) == 0:
            raise XlsxValueError("Sheet with index %i not found or can't be handled" % sheet_index)

        closefile = False
        try:
            sheet_path = None
            # using sheet relation information
            if 'relation_id' in sheets_filtered[0] and sheets_filtered[0]['relation_id'] is not None:

                relation_id = sheets_filtered[0]['relation_id']
                if relation_id in self.workbook.relationships.relationships and \
                                'target' in self.workbook.relationships.relationships[relation_id]:
                    relationship = self.workbook.relationships.relationships[relation_id]
                    sheet_path = relationship['target']
                    if not (sheet_path.startswith("/xl/") or sheet_path.startswith("xl/")):
                        sheet_path = "/xl/" + sheet_path

            sheet_file = None
            if sheet_path is None:
                sheet_path = "/xl/worksheets/sheet%i.xml" % sheet_index
                sheet_file = self._filehandle(sheet_path)
                if sheet_file is None:
                    sheet_path = None
            if sheet_path is None:
                sheet_path = "/xl/worksheets/worksheet%i.xml" % sheet_index
                sheet_file = self._filehandle(sheet_path)
                if sheet_file is None:
                    sheet_path = None
            if sheet_path is None and sheet_index == 1:
                sheet_path = self.content_types.types["worksheet"]
                sheet_file = self._filehandle(sheet_path)
                if sheet_file is None:
                    sheet_path = None
            if sheet_file is None and sheet_path is not None:
                sheet_file = self._filehandle(sheet_path)
            if sheet_file is None:
                raise SheetNotFoundException("Sheet %i not found" % sheet_index)
            sheet = Sheet(self.workbook, self.shared_strings, self.styles, sheet_file)
            try:
                # open output only after the sheet is found, so a failed lookup leaves it untouched
                if isinstance(outfile, str):
                    if sys.version_info[0] == 2:
                        outfile = open(outfile, 'wb+')
                    elif sys.version_info[0] == 3:
                        outfile = open(outfile, 'w+', encoding=self.options['outputencoding'], newline="")
                    else:
                        raise XlsxException("error: version of your Python is not supported: " + str(sys.version_info) + "\n")
                    closefile = True
                writer = csv.writer(outfile, quoting=self.options['quoting'], delimiter=self.options['delimiter'],
                                    quotechar=self.options['quotechar'], escapechar=self.options['escapechar'],
                                    lineterminator=self.options['lineterminator'])

                relationships_path = posixpath.join(posixpath.dirname(sheet_path),
                                                     "_rels",
                                                     posixpath.basename(sheet_path) + ".rels")
                sheet.relationships = self._parse(Relationships, relationships_path)
                sheet.set_dateformat(self.options['dateformat'])
                sheet.set_timeformat(self.options['timeformat'])
                sheet.set_floatformat(self.options['floatformat'])
                sheet.set_skip_empty_lines(self.options['skip_empty_lines'])
                sheet.set_skiprows(self.options['skiprows'])
                sheet.set_skip_trailing_columns(self.options['skip_trailing_columns'])
                sheet.set_include_hyperlinks(self.options['hyperlinks'])
                sheet.set_merge_cells(self.options['merge_cells'])
                sheet.set_scifloat(self.options['scifloat'])
                sheet.set_ignore_formats(self.options['ignore_formats'])
                sheet.set_skip_hidden_rows(self.options['skip_hidden_rows'])
                sheet.set_no_line_breaks(self.options['no_line_breaks'])
                sheet.set_ignore_percentage(self.options['ignore_percentage'])
                sheet.set_escape_strings(self.options['escape_strings'])
                sheet.set_ignore_invalid_char_data(self.options['ignore_invalid_char_data'])
                sheet.to_csv(writer)
            finally:
                sheet_file.close()
                sheet.close()
        finally:
            if closefile:
                outfile.close()

    def _filehandle(self, filename):
        for name in filter(lambda f: filename and f.lower() == filename.lower()[1:], self.ziphandle.namelist()):
            # python2.4 fix
            if not hasattr(self.ziphandle, "open"):
                return StringIO(self.ziphandle.read(name))
            return self.ziphandle.open(name, "r")
        return None

    def _parse(self, klass, filename):
        instance = klass()
        filehandle = self._filehandle(filename)
        if filehandle:
            instance.parse(filehandle)
            filehandle.close()
        return instance


class Workbook:
    def __init__(self):
        self.sheets = list()
        self.date1904 = False

    def parse(self, filehandle):
        workbook = minidom.parseString(filehandle.read()).documentElement
        if workbook.namespaceURI:
            fileVersion = workbook.getElementsByTagNameNS(workbook.namespaceURI, "fileVersion")
        else:
            fileVersion = workbook.getElementsByTagName("fileVersion")
        if len(fileVersion) == 0:
            self.appName = DEFAULT_APP_PATH
        else:
            try:
                if workbook.namespaceURI:
                    self.appName = \
                        workbook.getElementsByTagNameNS(
                            workbook.namespaceURI, "fileVersion")[0]._attrs['appName'].value
                else:
                    self.appName = workbook.getElementsByTagName("fileVersion")[0]._attrs['appName'].value
            except KeyError:
                # no app name
                self.appName = DEFAULT_APP_PATH
        try:
            if workbook.namespaceURI:
                self.date1904 = \
                    workbook.getElementsByTagNameNS(
                        workbook.namespaceURI, "workbookPr")[0]._attrs['date1904'].value.lower().strip() \
                    in ("1", "true")
            else:
                self.date1904 = \
                    workbook.getElementsByTagName("workbookPr")[0] \
                        ._attrs['date1904'].value.lower().strip() \
                    in ("1", "true")
        except:
            pass

        if workbook.namespaceURI:
            sheets = workbook.getElementsByTagNameNS(workbook.namespaceURI, "sheets")[0]
        else:
            sheets = workbook.getElementsByTagName("sheets")[0]
        if workbook.namespaceURI:
            sheetNodes = sheets.getElementsByTagNameNS(workbook.namespaceURI, "sheet")
        else:
            sheetNodes = sheets.getElementsByTagName("sheet")
        for i, sheetNode in enumerate(sheetNodes):
            attrs = sheetNode._attrs
            name = attrs["name"].value
            state = None
            if 'state' in attrs:
                state = attrs["state"].value
            # The prefix of the relationship ID can vary between workbooks.
            relation_id = (sheetNode.getAttributeNS(
                'http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') or
                sheetNode.getAttributeNS('http://purl.oclc.org/ooxml/officeDocument/relationships', 'id') or
                None)
            self.sheets.append(
                {
                    'name': name,
                    'relation_id': relation_id,
                    'index': i + 1,
                    'id': i + 1, # remove id starting 0.8.0 version
                    'state': state
                }
            )


class ContentTypes:
    def __init__(self):
        self.types = {}
        for type in CONTENT_TYPES:
            self.types[type] = None

    def parse(self, filehandle):
        types = minidom.parseString(filehandle.read()).documentElement
        if not types:
            return
        if types.namespaceURI:
            overrideNodes = types.getElementsByTagNameNS(types.namespaceURI, "Override")
        else:
            overrideNodes = types.getElementsByTagName("Override")
        for override in overrideNodes:
            attrs = override._attrs
            type = attrs.get('ContentType').value
            name = attrs.get('PartName').value
            if type == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml":
                self.types["workbook"] = name
            elif type == "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml":
                self.types["styles"] = name
            elif type == "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml":
                # BUG preserved only last sheet
                self.types["worksheet"] = name
            elif type == "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml":
                self.types["shared_strings"] = name
            elif type == "application/vnd.openxmlformats-package.relationships+xml":
                if self.types["relationships"] is None:
                    self.types["relationships"] = list()
                self.types["relationships"].append(name)

        if self.types["workbook"] is None:
            self.types["workbook"] = DEFAULT_WORKBOOK_PATH
        if self.types["relationships"] is None:
            self.types["relationships"] = [os.path.dirname(self.types["workbook"]) + "/_rels/" + \
                                           os.path.basename(self.types["workbook"]) + ".rels"]


class Relationships:
    def __init__(self):
        self.relationships = {}

    def parse(self, filehandle):
        doc = minidom.parseString(filehandle.read())
        if doc.namespaceURI:
            relationships = doc.getElementsByTagNameNS(doc.namespaceURI, "Relationships")
        else:
            relationships = doc.getElementsByTagName("Relationships")
        if not relationships:
            return
        if doc.namespaceURI:
            relationshipNodes = relationships[0].getElementsByTagNameNS(doc.namespaceURI, "Relationship")
        else:
            relationshipNodes = relationships[0].getElementsByTagName("Relationship")
        for rel in relationshipNodes:
            attrs = rel._attrs
            rId = attrs.get('Id')
            if rId:
                vtype = attrs.get('Type')
                target = attrs.get('Target')
                self.relationships[str(rId.value)] = {
                    "type": vtype and str(vtype.value) or None,
                    "target": target and str(target.value) or None
                }


class Styles:
    def __init__(self):
        self.numFmts = {}
        # format codes as written, numFmts holds them in lower case
        self.numFmtCodes = {}
        self.cellXfs = []

    def parse(self, filehandle):
        styles = minidom.parseString(filehandle.read()).documentElement
        # numFmts
        if styles.namespaceURI:
            numFmtsElement = styles.getElementsByTagNameNS(styles.namespaceURI, "numFmts")
        else:
            numFmtsElement = styles.getElementsByTagName("numFmts")
        if len(numFmtsElement) == 1:
            for numFmt in numFmtsElement[0].childNodes:
                if numFmt.nodeType == minidom.Node.ELEMENT_NODE:
                    numFmtId = int(numFmt._attrs['numFmtId'].value)
                    formatCode = unescape_format(numFmt._attrs['formatCode'].value)
                    self.numFmts[numFmtId] = formatCode.lower()
                    self.numFmtCodes[numFmtId] = formatCode

        if styles.namespaceURI:
            cellXfsElement = styles.getElementsByTagNameNS(styles.namespaceURI, "cellXfs")
        else:
            cellXfsElement = styles.getElementsByTagName("cellXfs")
        if len(cellXfsElement) == 1:
            for cellXfs in cellXfsElement[0].childNodes:
                if cellXfs.nodeType != minidom.Node.ELEMENT_NODE or not (
                                cellXfs.nodeName == "xf" or cellXfs.nodeName.endswith(":xf")):
                    continue
                if cellXfs._attrs and 'numFmtId' in cellXfs._attrs:
                    numFmtId = int(cellXfs._attrs['numFmtId'].value)
                    if self.chk_exists(numFmtId) == None:
                        numFmtId = int(cellXfs.getAttribute('applyNumberFormat') or 0)
                    self.cellXfs.append(numFmtId)
                else:
                    self.cellXfs.append(None)

    # When Unknown Numformat ID assign applyNumberFormat
    def chk_exists(self, numFmtId):
        xfs_numfmt = numFmtId
        format_str = None
        if xfs_numfmt in self.numFmts:
            format_str = self.numFmts[xfs_numfmt]
        elif xfs_numfmt in STANDARD_FORMATS:
            format_str = STANDARD_FORMATS[xfs_numfmt]
        return format_str


def _escape_string(value):
    return value.replace("\r", "\\r").replace("\n", "\\n").replace("\t", "\\t")


class SharedStrings:
    def __init__(self):
        self.parser = None
        self.strings = []
        self.si = False
        self.t = False
        self.rPh = False
        self.value = ""

    def parse(self, filehandle):
        self.parser = xml.parsers.expat.ParserCreate()
        self.parser.CharacterDataHandler = self.handleCharData
        self.parser.buffer_text = True
        self.parser.StartElementHandler = self.handleStartElement
        self.parser.EndElementHandler = self.handleEndElement
        self.parser.ParseFile(filehandle)

    def escape_strings(self):
        for i in range(0, len(self.strings)):
            self.strings[i] = _escape_string(self.strings[i])

    def replace_line_breaks(self):
        for i in range(0, len(self.strings)):
            self.strings[i] = self.strings[i].replace("\r", " ").replace("\n", " ").replace("\t", " ")

    def handleCharData(self, data):
        if self.t:
            self.value += data

    def handleStartElement(self, name, attrs):
        # ignore namespace
        i = name.find(":")
        if i >= 0:
            name = name[i + 1:]

        if name == 'si':
            self.si = True
            self.value = ""
        elif name == 't' and self.rPh:
            self.t = False
        elif name == 't' and self.si:
            self.t = True
        elif name == 'rPh':
            self.rPh = True

    def handleEndElement(self, name):
        # ignore namespace
        i = name.find(":")
        if i >= 0:
            name = name[i + 1:]

        if name == 'si':
            self.si = False
            self.strings.append(self.value)
        elif name == 't':
            self.t = False
        elif name == 'rPh':
            self.rPh = False


XMLPARSER_WINDOWS_NEWLINE_STR = "_x000D_\n"


class Sheet:
    def __init__(self, workbook, sharedString, styles, filehandle):
        self.py3 = sys.version_info[0] == 3
        self.parser = None
        self.writer = None
        self.sharedString = None
        self.styles = None
        self.relationships = None
        self.columns_count = -1

        self.in_sheet = False
        self.in_row = False
        self.in_hidden_row = False
        self.in_cell = False
        self.in_cell_value = False
        self.in_phonetic = False

        self.columns = {}
        self.date_formats = {}
        self.lastRowNum = 0
        self.rowNum = None
        self.colType = None
        self.cellId = None
        self.s_attr = None
        self.data = None
        self.max_columns = -1

        self.dateformat = None
        self.timeformat = "%H:%M"  # default time format
        self.floatformat = None
        self.skip_empty_lines = False
        self.skiprows = 0
        self.rows_seen = 0
        self.skip_trailing_columns = False

        self.filedata = None
        self.filehandle = filehandle
        self.workbook = workbook
        self.sharedStrings = sharedString.strings
        self.styles = styles

        self.hyperlinks = {}
        self.mergeCells = {}
        self.ignore_formats = []
        self.skip_hidden_rows = False
        self.escape_strings = False
        self.ignore_invalid_char_data = False
        self.no_line_breaks = False
        self.ignore_percentage = False

        self.colIndex = 0
        self.colNum = ""

    def close(self):
        # Make sure Worksheet is closed, parsers lib does not have a close() function, so simply delete it
        self.parser = None

    def set_dateformat(self, dateformat):
        self.dateformat = dateformat

    def set_timeformat(self, timeformat):
        if timeformat:
            self.timeformat = timeformat

    def set_floatformat(self, floatformat):
        self.floatformat = floatformat

    def set_skip_empty_lines(self, skip):
        self.skip_empty_lines = skip

    def set_skiprows(self, skiprows):
        self.skiprows = skiprows

    def write_row(self, row):
        if self.rows_seen >= self.skiprows:
            self.writer.writerow(row)
        self.rows_seen += 1

    def set_skip_trailing_columns(self, skip):
        self.skip_trailing_columns = skip

    def set_ignore_formats(self, ignore_formats):
        self.ignore_formats = ignore_formats

    def set_skip_hidden_rows(self, skip_hidden_rows):
        self.skip_hidden_rows = skip_hidden_rows

    def set_escape_strings(self, escape_strings):
        self.escape_strings = escape_strings

    def set_ignore_invalid_char_data(self, ignore_invalid_char_data):
        self.ignore_invalid_char_data = ignore_invalid_char_data

    def set_no_line_breaks(self, no_line_breaks):
        self.no_line_breaks = no_line_breaks

    def set_ignore_percentage(self, ignore_percentage):
        self.ignore_percentage = ignore_percentage

    def set_merge_cells(self, mergecells):
        if not mergecells:
            return
        if not self.filedata:
            self.filedata = self.filehandle.read()
        data = str(self.filedata)  # python3: convert byte buffer to string

        # find worksheet tag, we need namespaces from it
        start = data.find("<worksheet")
        if start < 0:
            return
        end = data.find(">", start)
        worksheet = data[start: end + 1]

        # find hyperlinks part
        start = data.find("<mergeCells")
        if start < 0:
            # hyperlinks not found
            return
        end = data.find("</mergeCells>")
        data = data[start: end + 13]

        # parse hyperlinks
        doc = minidom.parseString(worksheet + data + "</worksheet>").firstChild

        if doc.namespaceURI:
            mergeCells = doc.getElementsByTagNameNS(doc.namespaceURI, "mergeCell")
        else:
            mergeCells = doc.getElementsByTagName("mergeCell")
        for mergeCell in mergeCells:
            attrs = mergeCell._attrs
            if 'ref' in attrs.keys():
                rangeStr = attrs['ref'].value
                rng = rangeStr.split(":")
                if len(rng) > 1:
                    for cell in self._range(rangeStr):
                        self.mergeCells[cell] = {}
                        self.mergeCells[cell]['copyFrom'] = rng[0]

    def set_scifloat(self, scifloat):
        self.scifloat = scifloat

    def set_include_hyperlinks(self, hyperlinks):
        if not hyperlinks or not self.relationships or not self.relationships.relationships:
            return
        # we must read file first to get hyperlinks, but we don't wont to parse whole file
        if not self.filedata:
            self.filedata = self.filehandle.read()
        data = str(self.filedata)  # python3: convert byte buffer to string

        # find worksheet tag, we need namespaces from it
        start = data.find("<worksheet")
        if start < 0:
            return
        end = data.find(">", start)
        worksheet = data[start: end + 1]

        # find hyperlinks part; the element may carry a count attribute,
        # e.g. <hyperlinks count="5">
        start = data.find("<hyperlinks")
        if start < 0 or data[start + 11:start + 12] not in (" ", ">", "\t", "\r", "\n", "/"):
            # hyperlinks not found
            return
        end = data.find("</hyperlinks>")
        if end < 0:
            # empty <hyperlinks/> element
            return
        data = data[start: end + 13]

        # parse hyperlinks
        doc = minidom.parseString(worksheet + data + "</worksheet>").firstChild
        if doc.namespaceURI:
            hiperlinkNodes = doc.getElementsByTagNameNS(doc.namespaceURI, "hyperlink")
        else:
            hiperlinkNodes = doc.getElementsByTagName("hyperlink")
        for hlink in hiperlinkNodes:
            attrs = hlink._attrs
            ref = rId = None
            for k in attrs.keys():
                if k == "ref":
                    ref = str(attrs[k].value)
                if k.endswith(":id"):
                    rId = str(attrs[k].value)
            if not ref or not rId:
                continue
            rel = self.relationships.relationships.get(rId)
            if not rel:
                continue
            target = rel.get('target')
            for cell in self._range(ref):
                self.hyperlinks[cell] = target

    def to_csv(self, writer):
        self.writer = writer
        self.parser = xml.parsers.expat.ParserCreate()
        self.parser.buffer_text = True
        self.parser.CharacterDataHandler = self.handleCharData
        if self.mergeCells:
            self.parser.CharacterDataHandler = self.handleMergeCellsCharData
        self.parser.StartElementHandler = self.handleStartElement
        self.parser.EndElementHandler = self.handleEndElement
        if self.filedata:
            self.parser.Parse(self.filedata)
        else:
            self.parser.ParseFile(self.filehandle)

    def handleMergeCellsCharData(self, data):
        try:
            self.handleCharData(data)
        except Exception:
            if not self.in_hidden_row:
                raise
            # the hidden row is not written, only a visible cell that copies this value needs it
            self.mergeCells[self.cellId]['error'] = sys.exc_info()[1]

    def _iso_to_serial(self, value):
        """Return the serial number for an ISO 8601 date or time, or the value unchanged."""
        cleaned = re.sub(r"(?:Z|[+-]\d{2}:?\d{2})$", "", value.strip())
        cleaned = re.sub(r"(\.\d{6})\d+", r"\1", cleaned)
        for pattern in ("%H:%M:%S.%f", "%H:%M:%S", "%H:%M"):
            try:
                t = datetime.datetime.strptime(cleaned, pattern)
            except ValueError:
                continue
            return repr((t.hour * 3600 + t.minute * 60 + t.second) / 86400.0 + t.microsecond / 86400e6)
        for pattern in ("%Y-%m-%dT%H:%M:%S.%f", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M", "%Y-%m-%d"):
            try:
                date = datetime.datetime.strptime(cleaned, pattern)
            except ValueError:
                continue
            epoch = datetime.datetime(1904, 1, 1) if self.workbook.date1904 else datetime.datetime(1899, 12, 30)
            delta = date - epoch
            serial = delta.days + delta.seconds / 86400.0 + delta.microseconds / 86400e6
            # Excel counts a 29 February 1900 that did not exist
            if not self.workbook.date1904 and 1 <= serial < 61:
                serial -= 1
            return repr(serial)
        return value

    def handleCharData(self, data):
        if self.in_cell_value:
            format_type = None
            format_str = "general"
            self.data += data
            if self.colType == "e":  # Preserve error values regardless of the cell style.
                return
            if self.colType == "s":  # shared string
                format_type = "string"
                # Out-of-range SST index (missing/corrupt sharedStrings) -> empty cell.
                try:
                    sst_idx = int(data)
                except ValueError:
                    self.data = ""
                else:
                    if 0 <= sst_idx < len(self.sharedStrings):
                        self.data = self.sharedStrings[sst_idx]
                    else:
                        self.data = ""

                # Handle cell string data that has \r\n by changing the value that expat uses for the \r to an empty string.
                # This happens a lot with older versions of excel, and the character conversion is happening inside expat.
                if self.data.find(XMLPARSER_WINDOWS_NEWLINE_STR) > -1:
                    self.data = self.data.replace(XMLPARSER_WINDOWS_NEWLINE_STR, "\n")
            elif self.colType == "b":  # boolean
                format_type = "boolean"
                self.data = (int(data) == 1 and "TRUE") or (int(data) == 0 and "FALSE") or data
            elif self.colType == "str" or self.colType == "inlineStr":
                format_type = "string"

                # Again, check for the \r\n change and clear the apply hack
                if data.find(XMLPARSER_WINDOWS_NEWLINE_STR) > -1:
                    self.data = self.data.replace(XMLPARSER_WINDOWS_NEWLINE_STR, "\n")
            elif self.s_attr:
                s = int(self.s_attr)

                # get cell format
                xfs_numfmt = None
                if s < len(self.styles.cellXfs):
                    xfs_numfmt = self.styles.cellXfs[s]
                format_code = None
                if xfs_numfmt in self.styles.numFmts:
                    format_str = self.styles.numFmts[xfs_numfmt]
                    format_code = self.styles.numFmtCodes.get(xfs_numfmt)
                elif xfs_numfmt in STANDARD_FORMATS:
                    format_str = STANDARD_FORMATS[xfs_numfmt]
                    # the built-in formats 18 and 19 are h:mm AM/PM and h:mm:ss AM/PM
                    format_code = format_str.replace("am/pm", "AM/PM")
                if format_code is None:
                    format_code = format_str

                # get format type
                if not format_str:
                    raise XlsxValueError("unknown format %s at %d" % (format_str, xfs_numfmt))

                if format_str in FORMATS:
                    format_type = FORMATS[format_str]
                    if self.colType == "d":
                        if format_type in ("date", "time"):
                            self.data = self._iso_to_serial(self.data)
                        elif format_str == "general":
                            format_type = None
                elif self.colType == "d" and is_date_format(format_str):
                    serial_str = self._iso_to_serial(self.data)
                    if re.match(r"^\d+(\.\d+)?$", serial_str):
                        self.data = serial_str
                        format_type = "time" if float(serial_str) < 1 else "date"
                elif re.match(r"^\d+(\.\d+)?([eE][+-]?\d+)?$", self.data) and is_date_format(format_str):
                    # it must be date format
                    if float(self.data) < 1:
                        format_type = "time"
                    else:
                        format_type = "date"
                elif re.match(r"^-?\d+(.\d+)?$", self.data) or (
                            self.scifloat and re.match(r"^-?\d+(.\d+)?([eE]-?\d+)?$", self.data)):
                    format_type = "float"
                if format_type == 'date' and self.dateformat == 'float':
                    format_type = "float"
            elif self.colType == "n":
                format_type = "float"
            elif not self.colType and len(self.data) and self.data[0] >= '0' and self.data[0] <= '9':
                # default assumption for a cell without t attribute is that it is a number
                format_type = "float"
            elif not self.colType and self.floatformat and re.match(r"-\d", self.data):
                # --floatformat is for negative numbers too; without it their digits are kept as stored
                format_type = "float"

            if format_type and not format_type in self.ignore_formats and self.data not in EXCEL_ERROR_VALUES:
                try:
                    if format_type == 'date':  # date/time
                        if self.workbook.date1904:
                            date = datetime.datetime(1904, 1, 1) + datetime.timedelta(float(self.data))
                        else:
                            serial = float(self.data)
                            # The fictitious 1900 leap day is after these dates.
                            if 1 <= serial < 60:
                                serial += 1
                            date = datetime.datetime(1899, 12, 30) + datetime.timedelta(serial)
                        # Excel rounds a date-time to the nearest second, it doesn't truncate:
                        # 12:00:00.6 shows as 12:00:01 and 23:59:59.6 as the next day
                        if not (self.dateformat and '%f' in self.dateformat):
                            date = (date + datetime.timedelta(microseconds=500000)).replace(microsecond=0)
                        if self.dateformat:
                            # str(dateformat) - python2.5 bug, see: http://bugs.python.org/issue2782
                            self.data = date.strftime(str(self.dateformat))
                        else:
                            # the strftime format depends only on the cell format, on AM or PM
                            # and on the month (for the mmmmm first-letter code)
                            key = (format_str, format_code, date.hour < 12, date.month)
                            dateformat = self.date_formats.get(key)
                            if dateformat is None:
                                month_initial = date.strftime("%B")[0].upper()
                                dateformat = date_strftime_format(
                                    format_str, format_code, date.hour, month_initial)
                                self.date_formats[key] = dateformat
                            self.data = date.strftime(dateformat).strip()
                    elif format_type == 'time':  # time
                        # [h] is elapsed hours: a duration of 1.5 days is 36:00,
                        # so keep the whole days instead of taking the time of day
                        elapsed = format_str.startswith('[h')
                        value = float(self.data)
                        if '%f' in self.timeformat.replace('%%', ''):
                            # keep fractional seconds when the time format asks for them,
                            # to the millisecond as Excel does: the digits after that are noise
                            delta = datetime.timedelta(milliseconds=math.floor(value * 24 * 60 * 60 * 1000 + 0.5))
                            t = delta.days * 24 * 60 * 60 + delta.seconds
                            micros = delta.microseconds
                        else:
                            # seconds, rounded to the nearest one as Excel shows them
                            t = int(math.floor(value * 24 * 60 * 60 + 0.5))
                            micros = 0
                        if not elapsed:
                            t %= 24 * 60 * 60
                        d = datetime.time(int((t // 3600) % 24), int((t // 60) % 60), int(t % 60), micros)
                        timeformat = self.timeformat
                        if elapsed:
                            timeformat = re.sub(r'%(%|H)', lambda m: '%%' if m.group(1) == '%' else '%02d' % (t // 3600), timeformat)
                        self.data = d.strftime(timeformat)
                    elif format_type == 'float':
                        data = float(self.data)
                        if not self.floatformat and data.is_integer():
                            # repr(float(...)) - workaround to correctly round precision for floats
                            # repr gives same result on python 2 and 3, while str is different on python 2
                            self.data = "%i" % Decimal(repr(float(self.data)))
                        elif self.floatformat and self.floatformat != '%f':
                            self.data = str(self.floatformat) % data
                        elif 'E' in self.data or 'e' in self.data:
                            self.data = ("%f" % data).rstrip('0').rstrip('.')
                        # if cell is general, be aggressive about stripping any trailing 0s, decimal points, etc.
                        elif format_str == 'general':
                            self.data = ("%f" % data).rstrip('0').rstrip('.')
                        elif format_str[0:3] == '0.0':
                            if self.floatformat:
                                # self.floatformat can only be '%f'
                                # here; a custom format is already handled above.
                                self.data = ("%f" % data).rstrip('0').rstrip('.')
                            else:
                                # count the digit placeholders only, not literal text such as 0.0 "mm"
                                fmt = strip_format_literals(format_str)
                                frac = fmt.split(".")[1]
                                if re.search(r"e[+-]", frac):
                                    # scientific notation (0.00e+00): keep the previous count
                                    L = len(frac)
                                    if '%' in fmt:
                                        L += 1
                                else:
                                    L = len(re.match(r"[0#?]*", frac).group())
                                    if '%' in fmt:
                                        L += 2
                                # repr is the shortest form: 2.675 and not 2.6749999999999998
                                self.data = round_half_up(Decimal(repr(data)), L)
                        else:
                            # unsupported float formatting
                            self.data = ("%f" % data).rstrip('0').rstrip('.')
                    elif format_type == 'percentage':
                        if not self.ignore_percentage:
                            digits = 0
                            if format_str == "0.00%":
                                digits = 2
                            data = Decimal(repr(float(self.data))) * 100
                            self.data = round_half_up(data, digits) + "%"
                        else:
                            # %f rounds to six places and can turn small nonzero rates into zero.
                            # Use the shortest round-trip form for values like 0.28999999999999998.
                            value = Decimal(repr(float(self.data)))
                            # Keep the original value if conversion to float underflows.
                            if value.is_zero():
                                value = Decimal(self.data)
                            if value.is_finite() and -324 <= value.adjusted() <= 308:
                                self.data = format(value, 'f')
                                if '.' in self.data:
                                    self.data = self.data.rstrip('0').rstrip('.')

                except (ValueError, OverflowError, InvalidOperation):  # this catch must be removed, it's hiding potential problems
                    if self.ignore_invalid_char_data:
                        # If invalid character data or excel formulas are encountered,
                        # we set the data to empty string to avoid conversion errors
                        self.data = ""
                    else:
                        raise XlsxValueError("Error: potential invalid date format.")

    def handleStartElement(self, name, attrs):
        has_namespace = name.find(":") > 0
        if self.in_row and (name == 'c' or (has_namespace and name.endswith(':c'))):
            self.colType = attrs.get("t")
            self.s_attr = attrs.get("s")
            self.cellId = attrs.get("r")
            if self.cellId:
                self.colNum = self.cellId[:len(self.cellId) - len(self.rowNum)]
                self.colIndex = 0
            else:
                self.colIndex += 1
            self.data = ""
            # of a hidden row only the top-left cells of merged ranges are read
            self.in_cell = not self.in_hidden_row or (self.cellId in self.mergeCells and self.mergeCells[self.cellId].get('copyFrom') == self.cellId)
        elif self.in_cell and (name == 'rPh' or (has_namespace and name.endswith(':rPh'))):
            self.in_phonetic = True
        elif self.in_cell and ((name == 'v' or name == 't') or (has_namespace and (name.endswith(':v') or name.endswith(':t')))):
            self.in_cell_value = not self.in_phonetic
        elif self.in_sheet and (name == 'row' or (has_namespace and name.endswith(':row'))) and not (self.skip_hidden_rows and 'hidden' in attrs and attrs['hidden'] in ('1', 'true')):
            self.rowIndex += 1
            if 'r' in attrs:
                self.rowNum = attrs['r']
            else:
                self.rowNum = str(self.rowIndex)
            self.in_row = True
            self.in_hidden_row = False
            self.colIndex = 0
            self.colNum = ""
            self.columns = {}
            self.spans = None
            if 'spans' in attrs:
                self.spans = [int(i) for i in attrs['spans'].split(" ")[-1].split(":")]
        elif self.in_sheet and (name == 'row' or (has_namespace and name.endswith(':row'))):
            # skipped hidden row: it is not a gap, so don't write an empty line for it
            self.lastRowNum += 1
            # but a merged range can start in it, and the visible rows need that value
            if self.mergeCells and 'r' in attrs:
                self.rowNum = attrs['r']
                self.in_row = True
                self.in_hidden_row = True
                self.columns = {}

        elif name == 'sheetData' or (has_namespace and name.endswith(':sheetData')):
            self.in_sheet = True
            self.rowIndex = 0
        elif name == 'dimension':
            rng = attrs.get("ref").split(":")
            if len(rng) > 1:
                start = re.match(r"^([A-Z]+)(\d+)$", rng[0])
                end = re.match(r"^([A-Z]+)(\d+)$", rng[1])
                if start and end:
                    # rows are written from column A, also when the range starts further right
                    count = column_number(end.group(1))
                    # ignore reversed ranges and ranges wider than a worksheet
                    if column_number(start.group(1)) <= count <= MAX_COLUMNS:
                        self.columns_count = count

    def handleEndElement(self, name):
        has_namespace = name.find(":") > 0
        if self.in_cell and (name == 'rPh' or (has_namespace and name.endswith(':rPh'))):
            self.in_phonetic = False
        if self.in_cell and ((name == 'v' or name == 't') or (has_namespace and (name.endswith(':v') or name.endswith(':t')))):
            self.in_cell_value = False
        elif self.in_cell and (name == 'c' or (has_namespace and name.endswith(':c'))):
            t = 0
            for i in self.colNum: t = t * 26 + ord(i) - 64
            d = self.data
            # Shared strings are already escaped when the workbook is loaded.
            if self.escape_strings and self.colType != "s":
                d = _escape_string(d)
            if self.hyperlinks:
                hyperlink = self.hyperlinks.get(self.cellId)
                if hyperlink:
                    d = "<a href='" + hyperlink + "'>" + d + "</a>"
            if self.colNum + self.rowNum in self.mergeCells.keys():
                if 'copyFrom' in self.mergeCells[self.colNum + self.rowNum].keys() and \
                                self.mergeCells[self.colNum + self.rowNum]['copyFrom'] == self.colNum + self.rowNum:
                    self.mergeCells[self.colNum + self.rowNum]['value'] = d
                else:
                    topLeft = self.mergeCells[self.mergeCells[self.colNum + self.rowNum]['copyFrom']]
                    if 'error' in topLeft:
                        raise topLeft['error']
                    d = topLeft.get('value', "")

            if self.no_line_breaks:
              d = d.replace("\r", " ").replace("\n", " ").replace("\t", " ")

            # a worksheet has no cells beyond column XFD; don't pad rows to such a width
            if t - 1 + self.colIndex < MAX_COLUMNS:
                self.columns[t - 1 + self.colIndex] = d
            self.in_cell = False

        if self.in_row and (name == 'row' or (has_namespace and name.endswith(':row'))):
            if len(self.columns.keys()) > 0 and not self.in_hidden_row:
                if min(self.columns.keys()) < 0: # Weird
                    d = []
                    keys = self.columns.keys()
                    keys.sort()
                    for k in keys:
                        val = self.columns[k]
                        if not self.py3:
                            val = val.encode("utf-8")
                        d.append(val)
                else:
                    d = [""] * (max(self.columns_count, max(self.columns.keys()) + 1))
                    for k in self.columns.keys():
                        val = self.columns[k]
                        if not self.py3:
                            val = val.encode("utf-8")
                        d[k] = val
                if self.spans:
                    l = min(self.spans[1], MAX_COLUMNS)
                    if len(d) < l:
                        d += (l - len(d)) * ['']
                if self.columns_count < 0:
                    self.columns_count = len(d)

                # write empty lines
                if not self.skip_empty_lines:
                    # rows are in ascending order; never write empty lines past the last worksheet row
                    rowNum = int(self.rowNum)
                    for i in range(self.lastRowNum, min(rowNum, MAX_ROWS) - 1):
                        self.write_row([])
                    self.lastRowNum = max(self.lastRowNum, rowNum)

                # write line to csv
                if not self.skip_empty_lines or d.count('') != len(d):
                    while len(d) < self.columns_count:
                        d.append("")

                    if self.skip_trailing_columns:
                        if self.max_columns < 0:
                            self.max_columns = len(d)
                            while len(d) > 0 and d[-1] == "":
                                d = d[0:-1]
                                self.max_columns = self.max_columns - 1
                        elif self.max_columns > 0:
                            d = d[0:self.max_columns]
                    self.write_row(d)

            self.in_row = False
        elif self.in_sheet and (name == 'sheetData' or (has_namespace and name.endswith(':sheetData'))):
            self.in_sheet = False

    # rangeStr: "A3:C12" or "D5"
    # example: for cell in _range("A1:Z12"): print cell
    def _range(self, rangeStr):
        rng = rangeStr.split(":")
        if len(rng) == 1:
            yield rangeStr
        else:
            start = re.match(r"^([A-Z]+)(\d+)$", rng[0])
            end = re.match(r"^([A-Z]+)(\d+)$", rng[1])
            if not start or not end:
                return
            startCol = column_number(start.group(1))
            startRow = int(start.group(2))
            endCol = column_number(end.group(1))
            endRow = int(end.group(2))
            # a reversed range (e.g. "B1:A1") is empty; ignore ranges outside the worksheet
            if endCol > MAX_COLUMNS or endRow > MAX_ROWS:
                return
            for t in range(startCol, endCol + 1):
                col = column_name(t)
                for row in range(startRow, endRow + 1):
                    yield col + str(row)


def convert_recursive(path, sheetid, outfile, kwargs, continue_on_error=False, sheetname=None):
    # type: (str, int, Union[str, TextIO], Dict[str, Any], bool, Optional[str]) -> None
    for name in os.listdir(path):
        fullpath = os.path.join(path, name)
        if os.path.isdir(fullpath):
            convert_recursive(fullpath, sheetid, outfile, kwargs, continue_on_error, sheetname)
        elif name == '.DS_Store':
            continue
        else:
            outfilepath = outfile
            if isinstance(outfilepath, type(sys.stdout)):
                outfilepath = fullpath[:-4] + 'csv'
            elif os.path.isdir(outfilepath):
                outfilepath = os.path.join(outfilepath, name[:-4] + 'csv')
            elif len(outfilepath) == 0 and fullpath.lower().endswith(".xlsx"):
                outfilepath = fullpath[:-4] + 'csv'

            print("Converting %s to %s" % (fullpath, outfilepath))
            try:
                with Xlsx2csv(fullpath, **kwargs) as xlsx2csv:
                    xlsx2csv.convert(outfilepath, sheetid, sheetname)
            except Exception as e:
                if continue_on_error:
                    print("ERROR processing file '%s': %s" % (fullpath, str(e)), file=sys.stderr)
                    continue
                else:
                    if isinstance(e, zipfile.BadZipfile):
                        raise InvalidXlsxFileException("File %s is not a zip file" % fullpath)
                    else:
                        raise


def main():
    try:
        signal.signal(signal.SIGPIPE, signal.SIG_DFL)
        signal.signal(signal.SIGINT, signal.SIG_DFL)
    except AttributeError:
        pass

    if "ArgumentParser" in globals():
        parser = ArgumentParser(description="xlsx to csv converter")
        parser.add_argument('infile', metavar='xlsxfile', help="xlsx file path, use '-' to read from STDIN")
        parser.add_argument('outfile', metavar='outfile', nargs='?', help="output CSV file path")
        parser.add_argument('-v', '--version', action='version', version=__version__)
        nargs_plus = "+"
        argparser = True
    else:
        parser = OptionParser(usage="%prog [options] infile [outfile]", version=__version__)
        parser.add_argument = parser.add_option
        nargs_plus = 1
        argparser = False

    if sys.version_info[0] == 2 and sys.version_info[1] < 5:
        inttype = "int"
    else:
        inttype = int
    parser.add_argument("-a", "--all", dest="all", default=False, action="store_true",
                        help="export all sheets")
    parser.add_argument("--list-sheets", dest="list_sheets", default=False, action="store_true",
                        help="list sheet indices and names without converting cells")
    parser.add_argument("-c", "--outputencoding", dest="outputencoding", default="utf-8", action="store",
                        help="encoding of output CSV **Python 3 only** (default: utf-8)")
    parser.add_argument("-d", "--delimiter", dest="delimiter", default=",",
                        help="delimiter - column delimiter in CSV, 'tab' or 'x09' for a tab (default: comma ',')")
    parser.add_argument("--hyperlinks", "--hyperlinks", dest="hyperlinks", action="store_true", default=False,
                        help="include hyperlinks")
    parser.add_argument("-e", "--escape", dest='escape_strings', default=False, action="store_true",
                        help="escape \\r\\n\\t characters")
    parser.add_argument("--no-line-breaks", "--no-line-breaks", dest='no_line_breaks', default=False, action="store_true",
                        help="replace \\r\\n\\t with space")
    parser.add_argument("-E", "--exclude_sheet_pattern", nargs=nargs_plus, dest="exclude_sheet_pattern", default="",
                        help="exclude sheets with names matching the given pattern, only affects when -a option is enabled.")
    parser.add_argument("-f", "--dateformat", dest="dateformat",
                        help="override date/time format (ex. %%Y/%%m/%%d)")
    parser.add_argument("-t", "--timeformat", dest="timeformat",
                        help="override time format (ex. %%H/%%M/%%S)")
    parser.add_argument("--floatformat", dest="floatformat",
                        help="override float format (ex. %%.15f)")
    parser.add_argument("--sci-float", dest="scifloat", default=False, action="store_true",
                        help="force scientific notation to float")
    parser.add_argument("-I", "--include_sheet_pattern", nargs=nargs_plus, dest="include_sheet_pattern", default="^.*$",
                        help="only include sheets with names matching the given pattern, only affects when -a option is enabled.")
    parser.add_argument("--exclude_hidden_sheets", default=False, action="store_true",
                        help="exclude hidden sheets from the output, only affects when -a option is enabled.")
    parser.add_argument("--ignore-formats", nargs=nargs_plus, type=str, dest="ignore_formats", default=[''],
                        help="ignore format for specific data types")
    parser.add_argument("-l", "--lineterminator", dest="lineterminator", default="\n",
                        help="line terminator - line terminator in CSV, '\\n' '\\r\\n' or '\\r' (default: \\n)")
    parser.add_argument("-m", "--merge-cells", dest="merge_cells", default=False, action="store_true",
                        help="merge cells")
    parser.add_argument("-n", "--sheetname", dest="sheetname", default=None,
                        help="sheet name to convert")
    parser.add_argument("--skiprows", type=int, default=0,
                        help="skip the first N output rows of each sheet (default: 0)")
    parser.add_argument("-i", "--ignoreempty", dest="skip_empty_lines", default=False, action="store_true",
                        help="skip empty lines")
    parser.add_argument("--skipemptycolumns", dest="skip_trailing_columns", default=False, action="store_true",
                        help="skip trailing empty columns")
    parser.add_argument("-p", "--sheetdelimiter", dest="sheetdelimiter", default="--------",
                        help="text used to separate sheets, pass '' if you do not need a delimiter, or 'x07' "
                             "or '\\f' for form feed (default: '--------')")
    parser.add_argument("-q", "--quoting", dest="quoting", default="minimal",
                        help="quoting - field quoting in CSV, 'none' 'minimal' 'nonnumeric' or 'all' (default: minimal)")
    parser.add_argument("--quotechar", dest="quotechar", default='"',
                        help="character used to quote CSV fields (default: double quote)")
    parser.add_argument("--escapechar", dest="escapechar", default=None,
                        help="character used to escape CSV fields when quoting is none (default: none)")
    parser.add_argument("-s", "--sheet", dest="sheetid", default=1, type=inttype,
                        help="sheet number to convert")
    parser.add_argument("--include-hidden-rows", dest="include_hidden_rows", default=False, action="store_true",
                        help="include hidden rows")
    parser.add_argument("--continue-on-error", dest="continue_on_error", default=False, action="store_true",
                        help="continue processing remaining files when an error occurs during batch processing")
    parser.add_argument("--ignore-percentage", dest="ignore_percentage", default=False, action="store_true",
                        help="ignore percentage formatting and output raw values")

    if argparser:
        options = parser.parse_args()
    else:
        (options, args) = parser.parse_args()
        if len(args) < 1:
            parser.print_usage()
            sys.exit("error: too few arguments" + os.linesep)
        options.infile = args[0]
        options.outfile = len(args) > 1 and args[1] or None

    if len(options.quotechar) != 1:
        parser.error("--quotechar must be one character")
    if options.escapechar is not None and len(options.escapechar) != 1:
        parser.error("--escapechar must be one character")
    if options.list_sheets:
        if options.outfile is not None:
            parser.error("--list-sheets writes to stdout; omit the output path")
        if os.path.isdir(options.infile):
            parser.error("--list-sheets requires a single workbook, not a directory")

    if len(options.delimiter) == 1:
        pass
    elif options.delimiter == 'tab' or options.delimiter == '\\t':
        options.delimiter = '\t'
    elif options.delimiter == 'comma':
        options.delimiter = ','
    elif options.delimiter[0] == 'x':
        options.delimiter = chr(int(options.delimiter[1:]))
    elif options.delimiter == 'fs' or options.delimiter == 'FS':
        options.delimiter = chr(28)
    else:
        sys.exit("error: invalid delimiter\n")

    if options.quoting == 'none':
        options.quoting = csv.QUOTE_NONE
    elif options.quoting == 'minimal':
        options.quoting = csv.QUOTE_MINIMAL
    elif options.quoting == 'nonnumeric':
        options.quoting = csv.QUOTE_NONNUMERIC
    elif options.quoting == 'all':
        options.quoting = csv.QUOTE_ALL
    else:
        sys.exit("error: invalid quoting\n")

    if options.lineterminator == '\n':
        pass
    elif options.lineterminator == '\\n':
        options.lineterminator = '\n'
    elif options.lineterminator == '\\r':
        options.lineterminator = '\r'
    elif options.lineterminator == '\\r\\n':
        options.lineterminator = '\r\n'
    else:
        sys.exit("error: invalid line terminator\n")

    if options.sheetdelimiter == '\\f':
        options.sheetdelimiter = '\f'
    elif re.match(r'^x[0-9]+\Z', options.sheetdelimiter):
        options.sheetdelimiter = chr(int(options.sheetdelimiter[1:]))

    kwargs = {
        'delimiter': options.delimiter,
        'quoting': options.quoting,
        'quotechar': options.quotechar,
        'escapechar': options.escapechar,
        'sheetdelimiter': options.sheetdelimiter,
        'dateformat': options.dateformat,
        'timeformat': options.timeformat,
        'floatformat': options.floatformat,
        'scifloat': options.scifloat,
        'skip_empty_lines': options.skip_empty_lines,
        'skiprows': options.skiprows,
        'skip_trailing_columns': options.skip_trailing_columns,
        'escape_strings': options.escape_strings,
        'no_line_breaks': options.no_line_breaks,
        'hyperlinks': options.hyperlinks,
        'include_sheet_pattern': options.include_sheet_pattern,
        'exclude_sheet_pattern': options.exclude_sheet_pattern,
        'exclude_hidden_sheets': options.exclude_hidden_sheets,
        'merge_cells': options.merge_cells,
        'outputencoding': options.outputencoding,
        'lineterminator': options.lineterminator,
        'ignore_formats': options.ignore_formats,
        'skip_hidden_rows': not options.include_hidden_rows,
        'ignore_percentage': options.ignore_percentage
    }
    sheetid = options.sheetid
    if options.all:
        sheetid = 0

    outfile = options.outfile or sys.stdout
    try:
        if os.path.isdir(options.infile):
            convert_recursive(options.infile, sheetid, outfile, kwargs, options.continue_on_error, options.sheetname)
        elif not os.path.exists(options.infile) and options.infile != "-":
            raise InvalidXlsxFileException("Input file not found!")
        else:
            with Xlsx2csv(options.infile, **kwargs) as xlsx2csv:
                if options.list_sheets:
                    writer = csv.writer(sys.stdout, delimiter='\t', lineterminator=options.lineterminator)
                    for sheet in xlsx2csv.workbook.sheets:
                        name = sheet['name']
                        if sys.version_info[0] == 2:
                            name = name.encode('utf-8')
                        writer.writerow([sheet['index'], name])
                    return
                if options.sheetname:
                    sheetid = xlsx2csv.getSheetIdByName(options.sheetname)
                    if not sheetid:
                        sys.exit("Sheet '%s' not found" % options.sheetname)
                xlsx2csv.convert(outfile, sheetid)
    except XlsxException:
        _, e, _ = sys.exc_info()
        sys.exit(str(e) + "\n")


if __name__ == "__main__":
    main()
