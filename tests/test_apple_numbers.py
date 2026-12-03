"""Tests for scripts/apple_numbers.py against the real workbooks in xlsx/.

    python -m unittest tests.test_apple_numbers

The .numbers files are written to $APPLE_NUMBERS_TEST_OUT if set, otherwise to a temporary folder that is
removed afterwards. The expected values come straight from openpyxl (not from the model); the .numbers files are
read back with numbers_parser.Document. Numbers are compared as the exact decimal stored in each cell:
numbers-parser's own reader (Cell.value) converts that decimal to a float inexactly.
"""
import importlib.util
import math
import os
import random
import re
import struct
import subprocess
import sys
import tempfile
import unittest
import uuid
import warnings
from datetime import datetime, timedelta, timezone
from decimal import Decimal
from pathlib import Path
from unittest import mock
from zipfile import ZIP_STORED, ZipFile

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import numbers_parser  # noqa: E402
from numbers_parser import (  # noqa: E402
    RGB, BoolCell, DateCell, Document, DurationCell, DurationStyle, DurationUnits, EmptyCell, NumberCell, TextCell)
from numbers_parser import cell as np_cell, model as np_model, numbers_uuid as np_uuid  # noqa: E402
from numbers_parser.constants import DECIMAL128_BIAS, FormatType  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

import apple_numbers as A  # noqa: E402
from sheets import cell_texts, num_text, unescape_text  # noqa: E402
from workbook_model import Cell, Sheet, Workbook, read_workbook  # noqa: E402

DIDS = ["periodic-table", "fort-worth-trek-100-texas-2025-09-20", "friday-ski-2026-01-16",
        "halfway-house-morses-mill-2026-06-21", "old-west-austin-deep-eddy-2026-05-03"]
HEADER_FILL = RGB(0xDD, 0xE7, 0xF0)
ORIGINAL_UUID1 = np_uuid.uuid1                  # captured before any document is written
ORIGINAL_PACK = np_cell._pack_decimal128
ORIGINAL_SIGFIG = np_cell.sigfig
ORIGINAL_METHODS = {name: getattr(np_model.NumbersModel, name) for name in A.MODEL_STAND_INS}

# xlsx format -> (numbers-parser format type, decimal places, thousands separator)
NUMBER_FORMATS = {"0": (FormatType.DECIMAL, 0, False), "0.0": (FormatType.DECIMAL, 1, False),
                  "0.00": (FormatType.DECIMAL, 2, False), "0.000": (FormatType.DECIMAL, 3, False),
                  "0.000000": (FormatType.DECIMAL, 6, False), "#,##0": (FormatType.DECIMAL, 0, True),
                  "0.0%": (FormatType.PERCENT, 1, False)}
DATE_FORMATS = {"yyyy-mm-dd": ("yyyy-MM-dd", "%Y-%m-%d"),
                "yyyy-mm-dd hh:mm:ss": ("yyyy-MM-dd HH:mm:ss", "%Y-%m-%d %H:%M:%S")}
DURATION_FORMATS = {"[h]:mm:ss": DurationUnits.HOUR, "[m]:ss": DurationUnits.MINUTE}

_tmp = None
OUT = None
BOOKS = {}


def setUpModule():
    global _tmp, OUT
    if os.environ.get("APPLE_NUMBERS_TEST_OUT"):
        OUT = Path(os.environ["APPLE_NUMBERS_TEST_OUT"])
    else:
        _tmp = tempfile.TemporaryDirectory()
        OUT = Path(_tmp.name)
    for sub in ("numbers", "again", "subprocess", "synthetic"):
        (OUT / sub).mkdir(parents=True, exist_ok=True)


def tearDownModule():
    if _tmp is not None:
        _tmp.cleanup()


# ------------------------------------------------------------------ reference data straight from openpyxl
class Ref:
    """Expected content of one xlsx, read with openpyxl independently of workbook_model."""

    def __init__(self, path):
        wf = load_workbook(path)
        wv = load_workbook(path, data_only=True, read_only=True)
        self.names = wf.sheetnames
        self.cells, self.size, self.freeze, self.widths = {}, {}, {}, {}
        for ws in wf.worksheets:
            cached = {}
            for r, row in enumerate(wv[ws.title].iter_rows(values_only=True)):
                for c, v in enumerate(row):
                    if v is not None:
                        cached[(r, c)] = v
            cells = {}
            for row in ws.iter_rows():
                for c in row:
                    if c.value is None:
                        continue
                    v = cached[(c.row - 1, c.column - 1)]
                    cells[(c.row - 1, c.column - 1)] = dict(
                        value=unescape_text(v) if isinstance(v, str) else v,
                        formula=c.value if c.data_type == "f" else None, fmt=c.number_format,
                        bold=bool(c.font.b), fill=c.fill.fgColor.rgb[-6:] if c.fill.fill_type == "solid" else None,
                        wrap=bool(c.alignment.wrap_text), valign=c.alignment.vertical)
            self.cells[ws.title] = cells
            self.size[ws.title] = (ws.max_row, ws.max_column)
            m = re.match(r"([A-Z]+)(\d+)$", ws.freeze_panes or "A1")
            col = 0
            for ch in m.group(1):
                col = col * 26 + ord(ch) - 64
            self.freeze[ws.title] = (int(m.group(2)) - 1, col - 1)
            self.widths[ws.title] = {c - 1: d.width for d in ws.column_dimensions.values() if d.width is not None
                                     for c in range(d.min, d.max + 1)}
        wv.close()


class Book:
    def __init__(self, did):
        self.did = did
        self.src = ROOT / "xlsx" / f"{did}.xlsx"
        self.ref = Ref(self.src)
        self.path = OUT / "numbers" / f"{did}.numbers"
        A.write_numbers(read_workbook(self.src), self.path)
        self.doc = Document(self.path)


def book(did):
    if did not in BOOKS:
        BOOKS[did] = Book(did)
    return BOOKS[did]


# ------------------------------------------------------------------ readers for the output
def stored_decimal(cell):
    """The exact decimal a number cell stores (cell storage v5: a 12-byte header, then the decimal128 when
    flag 0x1 is set). Reads numbers-parser's private buffer because Cell.value converts it inexactly."""
    assert cell._flags & 1, "number cell without a decimal"
    b = cell._buffer[12:28]
    exp = (((b[15] & 0x7F) << 7) | (b[14] >> 1)) - DECIMAL128_BIAS
    coefficient = int.from_bytes(b[:14], "little") | ((b[14] & 1) << 112)
    d = Decimal(coefficient).scaleb(exp)
    return -d if b[15] & 0x80 else d


def expected_decimal(v):
    """The exact decimal the .numbers must hold for an xlsx number: an int itself, a float its shortest repr
    (which reads back as the same double, bit for bit)."""
    return Decimal(v) if isinstance(v, int) else Decimal(repr(v))


def table_format(cell, format_id):
    return cell._model.table_format(cell._table_id, format_id)


def zip_entries(path):
    with ZipFile(path) as z:
        return z.infolist()


def write_model(sheets, name):
    path = OUT / "synthetic" / f"{name}.numbers"
    A.write_numbers(Workbook(title=None, comments=None, created=None, sheets=sheets), path)
    return path


def plain(value, fmt="General", formula=None, bold=False, fill=None):
    return Cell(value=value, formula=formula, number_format=fmt, bold=bold, fill_rgb=fill, wrap=False, valign=None)


def sheet(name, cells, freeze=None):
    rows = max(r for r, _ in cells) + 1
    cols = max(c for _, c in cells) + 1
    return Sheet(name=name, n_rows=rows, n_cols=cols, cells=cells, col_widths={}, freeze=freeze, autofilter=None)


class AppleNumbersTests(unittest.TestCase):
    maxDiff = 2000

    def each(self):
        return [book(did) for did in DIDS]

    def each_table(self, b):
        names = [s.name for s in b.doc.sheets]
        self.assertEqual(names, b.ref.names)
        for s in b.doc.sheets:
            self.assertEqual(len(s.tables), 1, s.name)
            yield s.name, s.tables[0]

    def check_value(self, where, v, cell):
        """The cell holds exactly the xlsx value (numbers too: stored exactly, at full precision)."""
        if isinstance(v, str):
            self.assertIsInstance(cell, TextCell, where)
            self.assertEqual(cell.value, v, where)
        elif isinstance(v, bool):
            self.assertIsInstance(cell, BoolCell, where)
            self.assertIs(cell.value, v, where)
        elif isinstance(v, datetime):
            self.assertIsInstance(cell, DateCell, where)
            self.assertEqual(cell.value, v, where)          # microseconds included, no time-zone shift
        elif isinstance(v, timedelta):
            self.assertIsInstance(cell, DurationCell, where)
            self.assertEqual(cell.value, v, where)
        else:
            self.assertIsInstance(cell, NumberCell, where)
            d = stored_decimal(cell)
            self.assertEqual(d, expected_decimal(v), f"{where}: stored {d} for {v!r}")
            if isinstance(v, float):
                self.assertEqual(struct.pack("<d", float(d)), struct.pack("<d", v + 0.0), where)   # bit-exact
            if 1e-290 <= abs(v) < 1e308:    # numbers-parser reads the layout (its reader under/overflows outside)
                self.assertTrue(math.isclose(cell.value, v, rel_tol=1e-15), where)

    # 1. values ---------------------------------------------------------------
    def test_numbers_values_match_xlsx(self):
        totals = dict(crlf=0, over15=0, unicode=0)
        for b in self.each():
            with self.subTest(workbook=b.did):
                counts = dict(cells=0, formulas=0)
                for name, table in self.each_table(b):
                    self.assertEqual(table.name, name)
                    self.assertEqual((table.num_rows, table.num_cols), b.ref.size[name], name)
                    ref = b.ref.cells[name]
                    for r, row in enumerate(table.rows()):
                        for c, cell in enumerate(row):
                            where = f"{b.did}: {name}!R{r + 1}C{c + 1}"
                            self.assertFalse(cell.is_formula, where)
                            exp = ref.get((r, c))
                            if exp is None:
                                self.assertIsInstance(cell, EmptyCell, where)
                                continue
                            v = exp["value"]
                            self.check_value(where, v, cell)
                            counts["cells"] += 1
                            totals["crlf"] += isinstance(v, str) and "\r\n" in v
                            totals["unicode"] += isinstance(v, str) and not v.isascii()
                            totals["over15"] += isinstance(v, float) and float(f"{v:.15g}") != v   # 16-17 digits
                            if exp["formula"] is not None:
                                counts["formulas"] += 1
                                self.assertIsInstance(cell, (NumberCell, DurationCell), where)   # never formula text
                    self.assertEqual(sum(1 for (r, c) in ref if r >= table.num_rows or c >= table.num_cols), 0, name)
                self.assertEqual(counts["cells"], sum(len(v) for v in b.ref.cells.values()))
                if b.did != "periodic-table":
                    self.assertGreater(counts["formulas"], 0)
        self.assertGreater(min(totals.values()), 0, totals)    # the real data exercises each of these

    # 2. number formats -------------------------------------------------------
    def check_format(self, where, exp, cell):
        fmt, v = exp["fmt"], exp["value"]
        ids = (cell._num_format_id, cell._date_format_id, cell._duration_format_id, cell._currency_format_id)
        if fmt == "General":
            self.assertEqual(ids, (None, None, None, None), where)   # Numbers' automatic format
            return
        if fmt in NUMBER_FORMATS:
            f = table_format(cell, cell._num_format_id)
            self.assertEqual((f.format_type, f.decimal_places, f.show_thousands_separator), NUMBER_FORMATS[fmt], where)
        elif fmt in DATE_FORMATS:
            self.assertEqual(table_format(cell, cell._date_format_id).date_time_format, DATE_FORMATS[fmt][0], where)
        elif fmt in DURATION_FORMATS:
            f = table_format(cell, cell._duration_format_id)
            self.assertEqual((f.format_type, f.duration_style, f.duration_unit_largest, f.duration_unit_smallest,
                              f.use_automatic_duration_units),
                             (FormatType.DURATION, DurationStyle.COMPACT, DURATION_FORMATS[fmt], DurationUnits.SECOND,
                              False), where)
        else:
            self.fail(f"{where}: unexpected format {fmt!r}")

    def expected_text(self, exp):
        """(text numbers-parser's formatted_value must show, xlsx display text, why they may differ). For
        date-times and durations numbers-parser drops fractional seconds where the xlsx display rounds them, and
        it shows a duration whose largest unit is minutes with at least two minute digits ("07:56", not "7:56")."""
        fmt, v = exp["fmt"], exp["value"]
        display = cell_texts(v, fmt)[2]
        if isinstance(v, datetime):
            return v.replace(microsecond=0).strftime(DATE_FORMATS[fmt][1]), display, {"fraction": v.microsecond}
        if isinstance(v, timedelta):
            s = int(v.total_seconds())
            if fmt == "[m]:ss":
                text = f"{s // 60:02d}:{s % 60:02d}"
            else:
                text = f"{s // 3600}:{s % 3600 // 60:02d}:{s % 60:02d}"
            return text, display, {"fraction": v.microseconds, "padded": fmt == "[m]:ss" and s < 600}
        return display, display, {}

    def test_numbers_formats(self):
        seen, general = set(), dict(full=0, shorter=0)
        for b in self.each():
            with self.subTest(workbook=b.did):
                differ = {}
                for name, table in self.each_table(b):
                    for (r, c), exp in b.ref.cells[name].items():
                        where = f"{b.did}: {name}!R{r + 1}C{c + 1}"
                        cell = table.cell(r, c)
                        self.check_format(where, exp, cell)
                        seen.add(exp["fmt"])
                        v = exp["value"]
                        if exp["fmt"] == "General":
                            if isinstance(v, (int, float)) and not isinstance(v, bool):
                                # numbers-parser renders automatic numbers from its inexact float; compare the stored
                                # decimal with the xlsx General text where that shows every digit
                                display = cell_texts(v, "General")[2]
                                if display == num_text(v):
                                    self.assertEqual(num_text(float(stored_decimal(cell))), display, where)
                                    general["full"] += 1
                                else:
                                    general["shorter"] += 1
                            else:
                                self.assertEqual(cell.formatted_value, cell_texts(v, "General")[2], where)
                            continue
                        text, display, why = self.expected_text(exp)
                        self.assertEqual(cell.formatted_value, text, where)
                        if text != display:
                            differ.setdefault(exp["fmt"], []).append(where)
                            self.assertTrue(any(why.values()), f"{where}: {text!r} != {display!r}")
                # only date-times and durations may differ from the xlsx display text, for the reasons above
                self.assertLessEqual(set(differ), {"yyyy-mm-dd hh:mm:ss", "[h]:mm:ss", "[m]:ss"})
        self.assertEqual(seen, {"General"} | set(NUMBER_FORMATS) | set(DATE_FORMATS) | set(DURATION_FORMATS))
        self.assertGreater(general["full"], 0)

    # 3. header rows and styles -----------------------------------------------
    def test_numbers_header_rows_and_styles(self):
        for b in self.each():
            with self.subTest(workbook=b.did):
                headers = styled = 0
                for name, table in self.each_table(b):
                    hr, hc = b.ref.freeze[name]
                    self.assertEqual((table.num_header_rows, table.num_header_cols), (hr, hc), name)
                    for (r, c), exp in b.ref.cells[name].items():
                        where = f"{b.did}: {name}!R{r + 1}C{c + 1}"
                        st = table.cell(r, c).style
                        fill = RGB(*bytes.fromhex(exp["fill"])) if exp["fill"] else None
                        self.assertEqual((st.bold, st.bg_color), (exp["bold"], fill), where)
                        if exp["bold"] or exp["fill"] or exp["wrap"] or exp["valign"]:
                            styled += 1
                            self.assertEqual(st.text_wrap, exp["wrap"], where)
                            valign = {None: "top", "top": "top", "center": "middle", "bottom": "bottom"}[exp["valign"]]
                            self.assertEqual(st.alignment.vertical.name.lower(), valign, where)
                        if r < hr:
                            headers += 1
                            self.assertEqual((st.bold, st.bg_color), (True, HEADER_FILL), where)
                    for c in range(table.num_cols):
                        w = b.ref.widths[name].get(c)
                        if w is not None:
                            px = math.trunc(((256 * w + math.trunc(128 / 7)) / 256) * 7)
                            self.assertEqual(table.col_width(c), round(px * 0.75), f"{name} column {c}")
                self.assertGreater(headers, 0)
                self.assertGreater(styled, 0)

    # 4. determinism ----------------------------------------------------------
    def test_numbers_deterministic(self):
        for did in reversed(DIDS):      # a different order than the first writes: the UUID counter restarts
            b = book(did)
            again = OUT / "again" / f"{did}.numbers"
            A.write_numbers(read_workbook(b.src), again)
            self.assertEqual(again.read_bytes(), b.path.read_bytes(), did)
            self.assertPatchesRestored()
            for info in zip_entries(b.path):
                self.assertEqual((info.date_time, info.compress_type), (A.ZIP_DATE, ZIP_STORED), info.filename)
        script = ("import sys; sys.path.insert(0, sys.argv[1]); import apple_numbers as A; "
                  "from workbook_model import read_workbook\n"
                  "for did in sys.argv[4:]: A.write_numbers(read_workbook(f'{sys.argv[2]}/{did}.xlsx'), "
                  "f'{sys.argv[3]}/{did}.numbers')")
        env = dict(os.environ, PYTHONHASHSEED="12345")     # a different str hash order than this process
        subprocess.run([sys.executable, "-c", script, str(ROOT / "scripts"), str(ROOT / "xlsx"),
                        str(OUT / "subprocess"), *DIDS], check=True, env=env, cwd=str(OUT))
        for did in DIDS:
            with self.subTest(workbook=did):
                self.assertEqual((OUT / "subprocess" / f"{did}.numbers").read_bytes(), book(did).path.read_bytes())

    def test_numbers_failed_write_restores_patches_and_leaves_no_file(self):
        path = OUT / "synthetic" / "failed.numbers"
        path.unlink(missing_ok=True)
        model = Workbook(None, None, None, [sheet("S", {(0, 0): plain(1.5)})])
        with mock.patch.object(Document, "save", side_effect=OSError("disk full")):
            with self.assertRaises(OSError):
                A.write_numbers(model, path)
        self.assertPatchesRestored()
        self.assertEqual(sorted(p.name for p in path.parent.iterdir() if p.name.startswith(".failed")), [])
        self.assertFalse(path.exists())
        # a failed write leaves an existing document unchanged
        A.write_numbers(model, path)
        before = path.read_bytes()
        bad = Workbook(None, None, None, [sheet("S", {(0, 0): plain(float("nan"))})])
        with self.assertRaises(ValueError):
            A.write_numbers(bad, path)
        self.assertEqual(path.read_bytes(), before)
        self.assertEqual(sorted(p.name for p in path.parent.iterdir() if p.name.startswith(".failed")), [])

    # 5. version guard --------------------------------------------------------
    def load_module_copy(self):
        spec = importlib.util.spec_from_file_location("apple_numbers_copy", ROOT / "scripts" / "apple_numbers.py")
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module

    def test_numbers_version_guard(self):
        self.assertEqual(self.load_module_copy().NUMBERS_PARSER_VERSION, "4.23.2")    # the real version loads
        for version in ("4.23.1", "4.23.3", "5.0.0"):
            with self.subTest(version=version), mock.patch.object(numbers_parser, "__version__", version):
                with self.assertRaises(ImportError) as cm:
                    self.load_module_copy()
                self.assertIn("4.23.2", str(cm.exception))
                self.assertIn(version, str(cm.exception))
        self.assertPatchesRestored()

    # 6. failure modes ----------------------------------------------------------
    def test_numbers_failure_modes_round_trip(self):
        tricky = {
            (0, 0): plain("Header", bold=True, fill="DDE7F0"),
            (0, 1): plain("Ünïcødé ✓", bold=True, fill="DDE7F0"),
            (1, 0): plain("line one\r\nline two\r\n"),
            (1, 1): plain("日本語 — עברית — é — 🚴‍♀️ — \t tab"),
            (2, 0): plain(1e300), (2, 1): plain(1e-300), (2, 2): plain(5e-324), (2, 3): plain(-1.2345678901234567e-7),
            (2, 4): plain(0.1 + 0.2), (2, 5): plain(123456789012345), (2, 6): plain(-987654321098765.4),
            (2, 7): plain(-0.0), (2, 8): plain(9.999999999999999e22, "#,##0"),
            (3, 0): plain(timedelta(hours=100, minutes=2, seconds=3, microseconds=400000), "[h]:mm:ss"),
            (3, 1): plain(timedelta(minutes=125, seconds=30), "[m]:ss"),
            (3, 2): plain(timedelta(days=3, microseconds=1), "[h]:mm:ss"),
            (3, 3): plain(datetime(2026, 1, 2, 3, 4, 5, 678901), "yyyy-mm-dd hh:mm:ss"),
            (3, 4): plain(datetime(1999, 12, 31, 23, 59, 59), "yyyy-mm-dd"),
            (4, 0): plain(42.5, "0.0", formula="=A1*2"),
            (4, 1): plain(timedelta(seconds=3725), "[h]:mm:ss", formula="=SUM(B1:B9)"),
            (4, 2): plain(True), (4, 3): plain(0.256, "0.0%"),
        }
        path = write_model([sheet("Edge cases ✓", tricky, freeze=(1, 1))], "tricky")
        doc = Document(path)
        self.assertEqual([s.name for s in doc.sheets], ["Edge cases ✓"])
        table = doc.sheets[0].tables[0]
        self.assertEqual((table.name, table.num_rows, table.num_cols), ("Edge cases ✓", 5, 9))
        self.assertEqual((table.num_header_rows, table.num_header_cols), (1, 1))
        for (r, c), cell in tricky.items():
            got = table.cell(r, c)
            self.check_value(f"R{r + 1}C{c + 1}", cell.value, got)
            self.assertFalse(got.is_formula)
        self.assertEqual(stored_decimal(table.cell(2, 3)), Decimal("-1.2345678901234566E-7"))   # its repr
        self.assertEqual(stored_decimal(table.cell(2, 4)), Decimal("0.30000000000000004"))
        self.assertEqual(stored_decimal(table.cell(2, 5)), Decimal(123456789012345))
        self.assertEqual(table.cell(3, 0).formatted_value, "100:02:03")
        self.assertEqual(table.cell(3, 1).formatted_value, "125:30")
        self.assertEqual(table.cell(3, 2).formatted_value, "72:00:00")
        self.assertEqual(table.cell(4, 0).formatted_value, "42.5")
        self.assertEqual(table.cell(4, 1).formatted_value, "1:02:05")
        self.assertEqual(table.cell(4, 3).formatted_value, "25.6%")
        self.assertEqual(stored_decimal(table.cell(2, 8)), Decimal("1E+23"))     # the literal's repr is 1e+23
        for (r, c) in [(r, c) for r in range(5) for c in range(9) if (r, c) not in tricky]:
            self.assertIsInstance(table.cell(r, c), EmptyCell)

    def test_numbers_styles_survive_later_sheets(self):
        """Later sheets bring two styles each that earlier sheets didn't use. Left to name them, numbers-parser
        gives the second the name of the first, and the cells of the first then lose their text style."""
        keys = [[(True, "DDE7F0", True, "top")],
                [(True, None, False, None), (False, None, True, "top")],
                [(False, "FFEEDD", False, "bottom"), (True, None, True, "center")]]
        sheets = []
        for i, group in enumerate(keys):
            cells = {(0, j): Cell(f"styled {i}.{j}", None, "General", *key) for j, key in enumerate(group)}
            cells[(1, 0)] = plain(f"header column {i}")
            cells[(1, 1)] = plain(float(i))
            sheets.append(sheet(f"Sheet {i}", cells, freeze=(1, 1)))
        doc = Document(write_model(sheets, "styles"))
        for i, group in enumerate(keys):
            table = doc.sheets[i].tables[0]
            for j, (bold, fill, wrap, valign) in enumerate(group):
                st = table.cell(0, j).style
                want = (bold, RGB(*bytes.fromhex(fill)) if fill else None, wrap,
                        {None: "top", "top": "top", "center": "middle", "bottom": "bottom"}[valign])
                self.assertEqual((st.bold, st.bg_color, st.text_wrap, st.alignment.vertical.name.lower()), want,
                                 (i, j))
            self.assertFalse(table.cell(1, 0).style.bold, i)    # a plain cell in the header column stays plain
            self.assertFalse(table.cell(1, 1).style.bold, i)

    def test_numbers_floats_stored_exactly(self):
        """Floats are stored as their shortest repr (up to 17 digits), never rounded to 15; ints as themselves."""
        values = [-1.2345678901234567e-7, 0.1 + 0.2, 100.5083056478405, 5e-324, 1.7976931348623157e308,
                  2 ** 53, 10 ** 15 + 1]
        doc = Document(write_model([sheet("S", {(0, c): plain(v) for c, v in enumerate(values)})], "exact"))
        table = doc.sheets[0].tables[0]
        for c, v in enumerate(values):
            d = stored_decimal(table.cell(0, c))
            self.assertEqual(d, Decimal(v) if isinstance(v, int) else Decimal(repr(v)), repr(v))
            self.assertEqual(float(d), v, repr(v))
        self.assertEqual(stored_decimal(table.cell(0, 1)), Decimal("0.30000000000000004"))
        self.assertEqual(stored_decimal(table.cell(0, 2)), Decimal("100.5083056478405"))

    def test_numbers_rounding_warning_does_not_round_or_escape(self):
        """numbers-parser rounds a copy of a 16-17 digit float to 15 digits, warns, and stores the value it was
        given; its rounding call also clears every warnings filter. The write keeps the value exact, lets no
        warning out, leaves the caller's filters alone, and stores the same bytes as numbers-parser's own path."""
        v = 0.12345678901234568
        with self.assertWarnsRegex(RuntimeWarning, "rounded to 15 significant digits"):
            np_cell.Cell._from_value(0, 0, v)               # the stock warning path
        with warnings.catch_warnings(record=True):          # record: the wiped "ignore" no longer applies
            warnings.simplefilter("ignore")
            warnings.filterwarnings("ignore", message="marker filter")
            np_cell.Cell._from_value(0, 0, v)
            self.assertNotIn("marker filter", str(warnings.filters))    # ... wipes the filters
        rng = random.Random(3)
        values = [v] + [rng.uniform(-1e6, 1e6) for _ in range(50)]
        cells = {(0, 0): plain(v, "0.000000")} | {(1 + i // 10, i % 10): plain(x) for i, x in enumerate(values)}
        model = [sheet("S", cells)]
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            warnings.filterwarnings("ignore", message="marker filter")
            before = list(warnings.filters)
            path = write_model(model, "warning")
            self.assertEqual(warnings.filters, before)
        self.assertEqual([str(w.message) for w in caught], [])
        table = Document(path).sheets[0].tables[0]
        self.assertEqual(stored_decimal(table.cell(0, 0)), Decimal("0.12345678901234568"))
        self.assertEqual(stored_decimal(table.cell(1, 0)), Decimal("0.12345678901234568"))
        self.assertEqual(table.cell(0, 0).formatted_value, "0.123457")
        for i, x in enumerate(values):
            self.assertEqual(stored_decimal(table.cell(1 + i // 10, i % 10)), Decimal(repr(x)), repr(x))
        ours = path.read_bytes()
        with mock.patch.object(A, "_unrounded", ORIGINAL_SIGFIG), warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            stock = write_model(model, "warning-stock").read_bytes()
        self.assertTrue(any("rounded to 15 significant digits" in str(w.message) for w in caught))
        self.assertEqual(ours, stock)
        self.assertPatchesRestored()

    def test_numbers_column_widths(self):
        """Column widths against points worked out by hand: px = trunc(((256 w + 18) / 256) * 7), pt = 0.75 px,
        rounded to whole points (13.7109375 -> 96 px -> 72; 14.7109375 -> 103 px -> 77.25 -> 77;
        26.7109375 -> 187 px -> 140.25 -> 140; 24.7109375 -> 173 px -> 129.75 -> 130; 10.7109375 -> 75 px -> 56)."""
        doc = book("periodic-table").doc
        elements, by_period = doc.sheets["Elements"].tables[0], doc.sheets["By Period and Block"].tables[0]
        self.assertEqual([elements.col_width(c) for c in (0, 2, 9, 10)], [72, 77, 140, 130])
        self.assertEqual(by_period.col_width(0), 56)

    def test_numbers_refuses_what_it_cannot_store(self):
        cases = {
            "nan": plain(float("nan")),
            "infinity": plain(float("inf")),
            "integer not exact as a double": plain(10 ** 30 + 7),
            "integer beyond a decimal128 coefficient": plain(2 ** 200),
            "integer beyond a double": plain(10 ** 400),
            "aware date-time": plain(datetime(2026, 1, 1, tzinfo=timezone.utc), "yyyy-mm-dd"),
            "unknown format": plain(1.5, "0.0000"),
            "number format on text": plain("x", "0.00"),
            "date format on a number": plain(1.5, "yyyy-mm-dd"),
            "duration format on a date": plain(datetime(2026, 1, 1), "[h]:mm:ss"),
            "unsupported type": plain(b"bytes"),
            "unknown alignment": Cell("x", None, "General", False, None, False, "justify"),
        }
        for label, cell in cases.items():
            with self.subTest(case=label):
                with self.assertRaises((ValueError, TypeError)):
                    write_model([sheet("S", {(0, 0): cell})], "refused")
                self.assertFalse((OUT / "synthetic" / "refused.numbers").exists())
        with self.assertRaises(ValueError):
            write_model([sheet("S", {(0, 0): plain(1)}), sheet("s", {(0, 0): plain(2)})], "refused")
        with self.assertRaises(ValueError):
            write_model([sheet("S", {(0, 0): plain(1)}, freeze=(6, 0))], "refused")
        with self.assertRaises(ValueError):
            write_model([], "refused")
        self.assertPatchesRestored()

    def test_numbers_decimal_layout_matches_numbers_parser(self):
        rng = random.Random(7)
        values = [0.0, 28.0, 1000.0, 0.1805, 14.01, 1e-7, 5e-324, 1e300, -2.5, 2.0 ** 53]
        values += [float(f"{rng.uniform(-1, 1) * 10 ** rng.randint(-30, 30):.15g}") for _ in range(20000)]
        same = 0
        for v in values:
            ours = A._pack_decimal128(v)
            cell = mock.Mock(_flags=1, _buffer=bytes(12) + ours)
            self.assertEqual(stored_decimal(cell), Decimal(repr(v)), repr(v))
            if abs(v) >= 1e-290:
                self.assertTrue(math.isclose(np_cell._unpack_decimal128(ours), v, rel_tol=1e-15), repr(v))
            try:
                theirs = ORIGINAL_PACK(v)
            except (ZeroDivisionError, OverflowError):
                continue
            if stored_decimal(mock.Mock(_flags=1, _buffer=bytes(12) + theirs)) == Decimal(repr(v)):
                self.assertEqual(ours[14:], theirs[14:], repr(v))      # same exponent convention and sign
                same += ours == theirs
        self.assertGreater(same, 1000)

    def assertPatchesRestored(self):
        self.assertIs(np_uuid.uuid1, ORIGINAL_UUID1)
        self.assertIs(np_cell._pack_decimal128, ORIGINAL_PACK)
        self.assertIs(np_cell.sigfig, ORIGINAL_SIGFIG)
        for name, method in ORIGINAL_METHODS.items():
            self.assertIs(getattr(np_model.NumbersModel, name), method, name)

    def test_numbers_linear_stand_ins_match_numbers_parser(self):
        """The linear-time stand-ins write the same bytes as numbers-parser's own (quadratic) methods, on a real
        workbook with several tables of up to thousands of rows."""
        model = read_workbook(ROOT / "xlsx" / "old-west-austin-deep-eddy-2026-05-03.xlsx")
        self.assertGreater(max(s.n_rows for s in model.sheets), 3000)
        ours, theirs = OUT / "synthetic" / "update-ours.numbers", OUT / "synthetic" / "update-theirs.numbers"
        A.write_numbers(model, ours)
        with mock.patch.dict(A.MODEL_STAND_INS, ORIGINAL_METHODS):
            A.write_numbers(model, theirs)
        self.assertEqual(ours.read_bytes(), theirs.read_bytes())
        self.assertPatchesRestored()

    def test_numbers_uuids_are_counter_based_while_writing(self):
        seen = []
        real_save = Document.save

        def save(doc, filename, *args, **kwargs):
            seen.append((np_uuid.uuid1(), np_uuid.uuid1()))
            return real_save(doc, filename, *args, **kwargs)

        model = Workbook(None, None, None, [sheet("S", {(0, 0): plain(1)})])
        with mock.patch.object(Document, "save", save):
            write_model(model.sheets, "uuid-a")
            write_model(model.sheets, "uuid-b")
        self.assertEqual(seen[0], seen[1])       # restarted for every document
        self.assertNotEqual(seen[0][0], seen[0][1])
        self.assertIsInstance(seen[0][0], uuid.UUID)
        self.assertEqual(seen[0][0].version, 5)


if __name__ == "__main__":
    unittest.main()
