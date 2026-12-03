"""Tests for scripts/workbook_model.py and scripts/legacy_excel.py against the real workbooks in xlsx/.

    python -m unittest discover -s tests

The .xls and .xml files are written to $LEGACY_EXCEL_TEST_OUT if set, otherwise to a temporary folder that
is removed afterwards. The expected values come straight from openpyxl (not from the model), the .xls is
read back with xlrd (and its BIFF stream walked with olefile), the .xml with xml.etree.
"""
import os
import re
import struct
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import olefile  # noqa: E402
import xlrd  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

import legacy_excel as L  # noqa: E402
from sheets import EPOCH, unescape_text  # noqa: E402
from workbook_model import Cell, Sheet, Workbook, read_workbook  # noqa: E402

DIDS = ["periodic-table", "fort-worth-trek-100-texas-2025-09-20", "friday-ski-2026-01-16",
        "halfway-house-morses-mill-2026-06-21", "old-west-austin-deep-eddy-2026-05-03"]
SS = "urn:schemas-microsoft-com:office:spreadsheet"
XN = "urn:schemas-microsoft-com:office:excel"
ON = "urn:schemas-microsoft-com:office:office"
LEGACY_ONLY = ("COUNTIFS", "AVERAGEIFS")

_tmp = None
OUT = None
BOOKS = {}


def setUpModule():
    global _tmp, OUT
    if os.environ.get("LEGACY_EXCEL_TEST_OUT"):
        OUT = Path(os.environ["LEGACY_EXCEL_TEST_OUT"])
    else:
        _tmp = tempfile.TemporaryDirectory()
        OUT = Path(_tmp.name)
    (OUT / "xls").mkdir(parents=True, exist_ok=True)
    (OUT / "xml").mkdir(parents=True, exist_ok=True)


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
        self.title, self.description, self.created = wf.properties.title, wf.properties.description, wf.properties.created
        self.cells, self.freeze, self.autofilter, self.widths = {}, {}, {}, {}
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
                    fill = c.fill.fgColor.rgb[-6:] if c.fill.fill_type == "solid" else None
                    cells[(c.row - 1, c.column - 1)] = dict(
                        value=unescape_text(v) if isinstance(v, str) else v,
                        formula=c.value if c.data_type == "f" else None,
                        fmt=c.number_format, bold=bool(c.font.b), fill=fill,
                        wrap=bool(c.alignment.wrap_text), valign=c.alignment.vertical)
            self.cells[ws.title] = cells
            fp = ws.freeze_panes
            if fp:
                m = re.match(r"([A-Z]+)(\d+)", fp)
                self.freeze[ws.title] = (int(m.group(2)) - 1, L._col_index(m.group(1)))
            else:
                self.freeze[ws.title] = None
            self.autofilter[ws.title] = ws.auto_filter.ref
            w = {}
            for dim in ws.column_dimensions.values():
                for col in range(dim.min, dim.max + 1):
                    w[col - 1] = dim.width
            self.widths[ws.title] = w
        wv.close()


class Book:
    def __init__(self, did):
        self.did = did
        self.src = ROOT / "xlsx" / f"{did}.xlsx"
        self.ref = Ref(self.src)
        self.model = read_workbook(self.src)
        self.xls = OUT / "xls" / f"{did}.xls"
        self.xml = OUT / "xml" / f"{did}.xml"
        L.write_xls(self.model, self.xls)
        L.write_spreadsheetml(self.model, self.xml)
        self._xlrd = self._xmlbook = None

    @property
    def xlrd(self):
        if self._xlrd is None:
            self._xlrd = xlrd.open_workbook(str(self.xls), formatting_info=True)
        return self._xlrd

    @property
    def xmlbook(self):
        if self._xmlbook is None:
            self._xmlbook = read_xml(self.xml)
        return self._xmlbook


def book(did):
    if did not in BOOKS:
        BOOKS[did] = Book(did)
    return BOOKS[did]


# ------------------------------------------------------------------ readers for the outputs
def read_xml(path):
    raw = Path(path).read_bytes()
    root = ET.fromstring(raw)
    styles = {}
    for st in root.find(f"{{{SS}}}Styles"):
        sid = st.get(f"{{{SS}}}ID")
        font, interior = st.find(f"{{{SS}}}Font"), st.find(f"{{{SS}}}Interior")
        al, nf = st.find(f"{{{SS}}}Alignment"), st.find(f"{{{SS}}}NumberFormat")
        styles[sid] = dict(
            fmt=nf.get(f"{{{SS}}}Format") if nf is not None else "General",
            bold=font is not None and font.get(f"{{{SS}}}Bold") == "1",
            fill=(interior.get(f"{{{SS}}}Color").lstrip("#")
                  if interior is not None and interior.get(f"{{{SS}}}Pattern") == "Solid" else None),
            wrap=al is not None and al.get(f"{{{SS}}}WrapText") == "1",
            valign=(al.get(f"{{{SS}}}Vertical").lower() if al is not None and al.get(f"{{{SS}}}Vertical") else None))
    sheets = {}
    for ws in root.findall(f"{{{SS}}}Worksheet"):
        name = ws.get(f"{{{SS}}}Name")
        cells, r = {}, -1
        table = ws.find(f"{{{SS}}}Table")
        widths = {}
        col = -1
        for co in table.findall(f"{{{SS}}}Column"):
            idx = co.get(f"{{{SS}}}Index")
            col = int(idx) - 1 if idx else col + 1
            widths[col] = float(co.get(f"{{{SS}}}Width"))
        for row in table.findall(f"{{{SS}}}Row"):
            idx = row.get(f"{{{SS}}}Index")
            nr = int(idx) - 1 if idx else r + 1
            assert nr > r, f"{name}: row index not increasing"
            r, c = nr, -1
            for cell in row.findall(f"{{{SS}}}Cell"):
                idx = cell.get(f"{{{SS}}}Index")
                nc = int(idx) - 1 if idx else c + 1
                assert nc > c, f"{name}: cell index not increasing"
                c = nc
                data = cell.find(f"{{{SS}}}Data")
                cells[(r, c)] = dict(type=data.get(f"{{{SS}}}Type"), text=data.text or "",
                                     formula=cell.get(f"{{{SS}}}Formula"),
                                     style=styles[cell.get(f"{{{SS}}}StyleID", "Default")]
                                     if cell.get(f"{{{SS}}}StyleID") else dict(fmt="General", bold=False, fill=None,
                                                                              wrap=False, valign=None))
        af = ws.find(f"{{{XN}}}AutoFilter")
        opts = ws.find(f"{{{XN}}}WorksheetOptions")
        freeze = None
        if opts is not None and opts.find(f"{{{XN}}}FreezePanes") is not None:
            sh, sv = opts.find(f"{{{XN}}}SplitHorizontal"), opts.find(f"{{{XN}}}SplitVertical")
            freeze = (int(sh.text) if sh is not None else 0, int(sv.text) if sv is not None else 0)
        sheets[name] = dict(cells=cells, widths=widths, freeze=freeze,
                            autofilter=af.get(f"{{{XN}}}Range") if af is not None else None,
                            child_order=[ch.tag for ch in ws])
    props = root.find(f"{{{ON}}}DocumentProperties")
    return dict(raw=raw, names=[w.get(f"{{{SS}}}Name") for w in root.findall(f"{{{SS}}}Worksheet")],
                sheets=sheets, props={ch.tag.split("}")[1]: ch.text for ch in props}, root=root)


def biff_formulas(path):
    """[{(row, col): 8 result bytes}] per worksheet, from the FORMULA (0x0006) records of the BIFF stream."""
    with olefile.OleFileIO(str(path)) as ole:
        data = ole.openstream("Workbook").read()
    pos, out = 0, []
    while pos + 4 <= len(data):
        rid, ln = struct.unpack_from("<HH", data, pos)
        body = data[pos + 4:pos + 4 + ln]
        pos += 4 + ln
        if rid == 0x0809 and struct.unpack_from("<H", body, 2)[0] == 0x0010:
            out.append({})
        elif rid == 0x0006:
            row, col = struct.unpack_from("<2H", body, 0)
            out[-1][(row, col)] = body[6:14]
    return out


def bits(x):
    return struct.pack("<d", float(x))


def dt_from_serial(s):
    return EPOCH + timedelta(milliseconds=round(s * 86400000))


def td_from_serial(s):
    return timedelta(microseconds=round(s * 86400e6))


def number_or(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


# ------------------------------------------------------------------ R1C1 -> A1 (test-side, to check to_r1c1)
_R1C1 = re.compile(r"(?<![A-Za-z0-9_.])(?:((?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*))!)?"
                   r"R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![A-Za-z0-9_(])")


def _letters(c):
    s = ""
    c += 1
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


def r1c1_to_a1(formula, row0, col0):
    out = []
    for kind, text in L._segments(formula):
        if kind == "str":
            out.append(text)
            continue
        # R1C1 ranges appear as "RxCy:RzCw"; translate each cell on its own.
        def one(m):
            rp, cp = m.group(2), m.group(3)
            if rp is None:
                rs = str(row0 + 1)
            elif rp.startswith("["):
                rs = str(row0 + int(rp[1:-1]) + 1)
            else:
                rs = "$" + rp
            if cp is None:
                cs = _letters(col0)
            elif cp.startswith("["):
                cs = _letters(col0 + int(cp[1:-1]))
            else:
                cs = "$" + _letters(int(cp) - 1)
            return (m.group(1) + "!" if m.group(1) else "") + cs + rs
        out.append(_R1C1.sub(one, text))
    return "".join(out)


# ------------------------------------------------------------------ a small Excel 2003 evaluator
class Evaluator:
    """Evaluates the formula shapes in this data with Excel semantics: comparisons (blank as 0 or "",
    text above numbers, case-insensitive text), arithmetic (blank as 0, booleans as 1/0), & concatenation,
    and SUM, SUMPRODUCT, COUNTIF, COUNTBLANK, plus COUNTIFS and AVERAGEIFS to cross-check the originals."""

    TOKEN = re.compile(r'\s*(?:(?P<str>"(?:[^"]|"")*")|(?P<ref>(?:(?:\'(?:[^\']|\'\')+\'|[A-Za-z_][A-Za-z0-9_.]*)!)?'
                       r'\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![A-Za-z0-9_(])|(?P<func>[A-Z][A-Z0-9.]*)\(|'
                       r'(?P<num>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)|(?P<op><=|>=|<>|[-+*/&=<>(),]))')

    def __init__(self, ref, sheet):
        self.ref, self.sheet = ref, sheet

    def __call__(self, formula):
        self.toks, pos = [], 0
        text = formula[1:]
        while pos < len(text):
            m = self.TOKEN.match(text, pos)
            if not m or m.end() == pos:
                raise ValueError(f"can't tokenize {text[pos:]!r}")
            kind = m.lastgroup
            self.toks.append((kind, m.group(kind)))
            pos = m.end()
        self.i = 0
        v = self.compare()
        assert self.i == len(self.toks), f"trailing tokens in {formula}"
        return v

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else (None, None)

    def take(self, op=None):
        t = self.toks[self.i]
        if op is not None and t[1] != op:
            raise ValueError(f"expected {op}, got {t}")
        self.i += 1
        return t

    def binary(self, nxt, ops, fn):
        a = nxt()
        while self.peek()[0] == "op" and self.peek()[1] in ops:
            op = self.take()[1]
            a = self.elementwise(a, nxt(), lambda x, y, op=op: fn(x, op, y))
        return a

    def compare(self):
        return self.binary(self.concat, ("=", "<>", "<", ">", "<=", ">="), self.cmp)

    def concat(self):
        return self.binary(self.additive, ("&",), lambda x, op, y: self.text(x) + self.text(y))

    def additive(self):
        return self.binary(self.term, ("+", "-"), lambda x, op, y: self.num(x) + self.num(y) if op == "+" else self.num(x) - self.num(y))

    def term(self):
        return self.binary(self.unary, ("*", "/"), lambda x, op, y: self.num(x) * self.num(y) if op == "*" else self.num(x) / self.num(y))

    def unary(self):
        if self.peek() == ("op", "-"):
            self.take()
            return self.elementwise(self.unary(), 0, lambda x, _: -self.num(x))
        return self.primary()

    def primary(self):
        kind, text = self.take()
        if kind == "num":
            return float(text)
        if kind == "str":
            return text[1:-1].replace('""', '"')
        if kind == "ref":
            return self.resolve(text)
        if kind == "op" and text == "(":
            v = self.compare()
            self.take(")")
            return v
        if kind == "func":
            args = []
            if self.peek() != ("op", ")"):
                args.append(self.compare())
                while self.peek() == ("op", ","):
                    self.take()
                    args.append(self.compare())
            self.take(")")
            return getattr(self, "f_" + text.replace(".", "_"))(*args)
        raise ValueError(f"unexpected {kind} {text}")

    def resolve(self, text):
        m = L._RANGE.match(text)
        sheet = L._sheet_name(m.group("sheet")) or self.sheet
        r0, c0 = L._cell_rc(m.group("a"))
        r1, c1 = L._cell_rc(m.group("b") or m.group("a"))
        cells = self.ref.cells[sheet]
        vals = [cells.get((r, c), {}).get("value") for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)]
        for v in vals:
            assert v is None or isinstance(v, (str, bool, int, float)), f"unsupported value {v!r} in {text}"
        return vals if m.group("b") else Arr1(vals[0])

    @staticmethod
    def elementwise(a, b, fn):
        a = a.v if isinstance(a, Arr1) else a
        b = b.v if isinstance(b, Arr1) else b
        if isinstance(a, list) and isinstance(b, list):
            assert len(a) == len(b)
            return [fn(x, y) for x, y in zip(a, b)]
        if isinstance(a, list):
            return [fn(x, b) for x in a]
        if isinstance(b, list):
            return [fn(a, y) for y in b]
        return fn(a, b)

    @staticmethod
    def num(v):
        if v is None:
            return 0
        if isinstance(v, bool):
            return int(v)
        if isinstance(v, (int, float)):
            return v
        raise ValueError(f"#VALUE! ({v!r} in arithmetic)")

    @staticmethod
    def text(v):
        if v is None:
            return ""
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, (int, float)):
            return str(int(v)) if float(v).is_integer() and abs(v) < 1e15 else repr(float(v))
        return v

    @staticmethod
    def cmp(a, op, b):
        def rank(v):
            return 2 if isinstance(v, bool) else 1 if isinstance(v, str) else 0
        if a is None and b is None:
            a = b = 0
        elif a is None:
            a = "" if isinstance(b, str) else (False if isinstance(b, bool) else 0)
        elif b is None:
            b = "" if isinstance(a, str) else (False if isinstance(a, bool) else 0)
        ka = (rank(a), a.lower() if isinstance(a, str) else a)
        kb = (rank(b), b.lower() if isinstance(b, str) else b)
        return {"=": ka == kb, "<>": ka != kb, "<": ka < kb, ">": ka > kb, "<=": ka <= kb, ">=": ka >= kb}[op]

    @staticmethod
    def flat(v):
        v = v.v if isinstance(v, Arr1) else v
        return v if isinstance(v, list) else [v]

    def f_SUM(self, *args):
        total = 0
        for a in args:
            if isinstance(a, list):
                total += sum(x for x in a if number_or(x))
            else:
                total += self.num(a.v if isinstance(a, Arr1) else a)
        return total

    def f_SUMPRODUCT(self, *arrays):
        arrays = [self.flat(a) for a in arrays]
        n = len(arrays[0])
        assert all(len(a) == n for a in arrays)
        total = 0
        for i in range(n):
            p = 1
            for a in arrays:
                p *= a[i] if number_or(a[i]) else 0      # SUMPRODUCT treats non-numbers (booleans too) as 0
            total += p
        return total

    def matches(self, v, crit):
        """COUNTIF criterion matching: =, <, >, <=, >= with a number only match numeric cells (never a
        blank); "<>" matches every cell that isn't equal, blanks and text included; text criteria compare
        case-insensitively. Wildcards and coercible text (dates, percentages, booleans) aren't modelled."""
        crit = crit.v if isinstance(crit, Arr1) else crit
        if number_or(crit):
            return number_or(v) and v == crit
        op = next((o for o in ("<=", ">=", "<>", "<", ">", "=") if crit.startswith(o)), "=")
        body = crit[len(op):] if crit.startswith(op) else crit
        try:
            x = float(body)
        except ValueError:
            assert body and not any(ch in body for ch in "*?~") and op in ("=", "<>"), f"unsupported criterion {crit!r}"
            equal = isinstance(v, str) and v.lower() == body.lower()
            return equal if op == "=" else not equal
        if op == "<>":
            return not (number_or(v) and v == x)
        return number_or(v) and self.cmp(v, op, x)

    def f_COUNTIF(self, rng, crit):
        return sum(1 for v in rng if self.matches(v, crit))

    def f_COUNTIFS(self, *args):
        pairs = [(args[i], args[i + 1]) for i in range(0, len(args), 2)]
        return sum(1 for i in range(len(pairs[0][0])) if all(self.matches(r[i], c) for r, c in pairs))

    def f_AVERAGEIFS(self, avg, *args):
        pairs = [(args[i], args[i + 1]) for i in range(0, len(args), 2)]
        vals = [avg[i] for i in range(len(avg)) if all(self.matches(r[i], c) for r, c in pairs) and number_or(avg[i])]
        return sum(vals) / len(vals)

    def f_COUNTBLANK(self, rng):
        return sum(1 for v in rng if v is None or v == "")


class Arr1:
    """A single-cell reference (kept apart from a 1-element range)."""

    def __init__(self, v):
        self.v = v


def close(result, cached):
    """Counts must match exactly; averages to the 10 decimals the generator rounds its cached value to."""
    if isinstance(cached, int):
        return result == cached
    return abs(result - cached) <= 5e-10 + 1e-12 * abs(cached)


# ------------------------------------------------------------------ synthetic models
def cell(value, fmt="General", formula=None, bold=False, fill=None, wrap=False, valign=None):
    return Cell(value=value, formula=formula, number_format=fmt, bold=bold, fill_rgb=fill, wrap=wrap, valign=valign)


def model_of(*sheets, title="T", comments="C"):
    return Workbook(title=title, comments=comments, created=datetime(2026, 12, 2), sheets=list(sheets))


def sheet_of(name, cells, freeze=None, autofilter=None, col_widths=None):
    n_rows = max([1] + [r + 1 for r, _ in cells])
    n_cols = max([1] + [c + 1 for _, c in cells])
    return Sheet(name=name, n_rows=n_rows, n_cols=n_cols, cells=cells, col_widths=col_widths or {},
                 freeze=freeze, autofilter=autofilter)


def styles_4001():
    """4,001 distinct (format, bold, fill, wrap, valign) keys using only 150 number formats."""
    keys = []
    for f in range(150):
        for bold in (False, True):
            for fill in (None, "DDE7F0", "F0E0D0"):
                for wrap in (False, True):
                    for valign in (None, "top", "center"):
                        keys.append((f'0"k{f}"', None, bold, fill, wrap, valign))
    return keys[:4001]


# ------------------------------------------------------------------ the tests
class LegacyExcelTests(unittest.TestCase):
    maxDiff = 2000

    # 1. values ---------------------------------------------------------------
    def check_xls_value(self, where, v, cell):
        if isinstance(v, str):
            self.assertEqual((cell.ctype, cell.value), (xlrd.XL_CELL_TEXT, v), where)
        elif isinstance(v, bool):
            self.assertEqual((cell.ctype, cell.value), (xlrd.XL_CELL_BOOLEAN, int(v)), where)
        elif isinstance(v, datetime):
            self.assertEqual(cell.ctype, xlrd.XL_CELL_DATE, where)
            self.assertEqual(dt_from_serial(cell.value), v, where)
        elif isinstance(v, timedelta):
            self.assertEqual(cell.ctype, xlrd.XL_CELL_DATE, where)
            self.assertEqual(td_from_serial(cell.value), v, where)
        else:
            self.assertEqual(cell.ctype, xlrd.XL_CELL_NUMBER, where)
            self.assertEqual(bits(cell.value), bits(v), f"{where}: {cell.value!r} != {v!r}")

    def check_xml_value(self, where, v, got):
        if isinstance(v, str):
            self.assertEqual((got["type"], got["text"]), ("String", v), where)
        elif isinstance(v, bool):
            self.assertEqual((got["type"], got["text"]), ("Boolean", "1" if v else "0"), where)
        elif isinstance(v, datetime):
            self.assertEqual(got["type"], "DateTime", where)
            self.assertEqual(datetime.strptime(got["text"], "%Y-%m-%dT%H:%M:%S.%f"), v, where)
        elif isinstance(v, timedelta):
            self.assertEqual(got["type"], "Number", where)
            self.assertEqual(td_from_serial(float(got["text"])), v, where)
        else:
            self.assertEqual(got["type"], "Number", where)
            self.assertEqual(bits(float(got["text"])), bits(v), f"{where}: {got['text']} != {v!r}")
            if isinstance(v, int):
                self.assertEqual(got["text"], str(v), where)

    def test_xls_values_match_xlsx(self):
        crlf = 0
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                self.assertEqual(b.xlrd.sheet_names(), b.ref.names)
                for name in b.ref.names:
                    sh = b.xlrd.sheet_by_name(name)
                    exp = b.ref.cells[name]
                    got = {(r, c) for r in range(sh.nrows) for c in range(sh.ncols)
                           if sh.cell_type(r, c) not in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK)}
                    self.assertEqual(got, set(exp), f"{b.did} {name}: non-empty cells differ")
                    for rc, e in exp.items():
                        self.check_xls_value(f"{b.did} {name}!{rc}", e["value"], sh.cell(*rc))
                        if isinstance(e["value"], str):
                            self.assertNotIn("_x000D_", sh.cell_value(*rc))
                            crlf += "\r\n" in e["value"]
        self.assertGreater(crlf, 0, "no CR LF text in the data: the CR LF case went untested")

    def test_xml_values_match_xlsx(self):
        crlf = 0
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                x = b.xmlbook
                self.assertEqual(x["names"], b.ref.names)
                for name in b.ref.names:
                    exp, got = b.ref.cells[name], x["sheets"][name]["cells"]
                    self.assertEqual(set(got), set(exp), f"{b.did} {name}: non-empty cells differ")
                    for rc, e in exp.items():
                        self.check_xml_value(f"{b.did} {name}!{rc}", e["value"], got[rc])
                        if isinstance(e["value"], str):
                            crlf += "\r\n" in got[rc]["text"]
                self.assertNotIn(b"_x000D_", x["raw"])
        self.assertGreater(crlf, 0, "no CR LF text survived the XML round trip")

    # 2. number formats -------------------------------------------------------
    def test_xls_number_formats(self):
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                bk = b.xlrd
                for name in b.ref.names:
                    sh = bk.sheet_by_name(name)
                    for rc, e in b.ref.cells[name].items():
                        xf = bk.xf_list[sh.cell_xf_index(*rc)]
                        self.assertEqual(bk.format_map[xf.format_key].format_str, e["fmt"], f"{b.did} {name}!{rc}")

    def test_xml_number_formats(self):
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                for name in b.ref.names:
                    got = b.xmlbook["sheets"][name]["cells"]
                    for rc, e in b.ref.cells[name].items():
                        self.assertEqual(got[rc]["style"]["fmt"], e["fmt"], f"{b.did} {name}!{rc}")

    # 3. formulas keep cached values -------------------------------------------
    def test_xls_formulas_have_cached_values(self):
        total = 0
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                records = biff_formulas(b.xls)
                self.assertEqual(len(records), len(b.ref.names))
                for name, recs in zip(b.ref.names, records):
                    exp = {rc: e for rc, e in b.ref.cells[name].items() if e["formula"]}
                    self.assertEqual(set(recs), set(exp), f"{b.did} {name}: formula cells differ")
                    for rc, e in exp.items():
                        raw = recs[rc]
                        self.assertNotEqual(raw[6:8], b"\xff\xff", f"{b.did} {name}!{rc}: no cached result")
                        v = e["value"]
                        want = L.serial(v) if isinstance(v, timedelta) else v
                        self.assertEqual(raw, bits(want), f"{b.did} {name}!{rc}")
                        self.check_xls_value(f"{b.did} {name}!{rc}", v, b.xlrd.sheet_by_name(name).cell(*rc))
                        total += 1
        self.assertGreater(total, 0)

    def test_xml_formulas_have_cached_values(self):
        total = 0
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                for name in b.ref.names:
                    got = b.xmlbook["sheets"][name]["cells"]
                    exp = {rc: e for rc, e in b.ref.cells[name].items() if e["formula"]}
                    self.assertEqual({rc for rc, g in got.items() if g["formula"]}, set(exp), f"{b.did} {name}")
                    for rc, e in exp.items():
                        legacy = L.legacy_formula(e["formula"], b.model, name)
                        self.assertEqual(r1c1_to_a1(got[rc]["formula"], *rc), legacy, f"{b.did} {name}!{rc}")
                        if legacy == e["formula"]:
                            self.assertFalse(set(L.functions_used(legacy)) & set(LEGACY_ONLY))
                        self.check_xml_value(f"{b.did} {name}!{rc}", e["value"], got[rc])
                        total += 1
        self.assertGreater(total, 0)

    # 4. COUNTIFS / AVERAGEIFS rewrites ---------------------------------------
    def test_legacy_formula_rewrites_compute_cached_value(self):
        rewritten = 0
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                for name in b.ref.names:
                    ev = Evaluator(b.ref, name)
                    for rc, e in b.ref.cells[name].items():
                        f = e["formula"]
                        if not f:
                            continue
                        legacy = L.legacy_formula(f, b.model, name)
                        used = L.functions_used(legacy)
                        self.assertLessEqual(used, L.EXCEL_2003_FUNCTIONS, f"{b.did} {name}!{rc}: {legacy}")
                        self.assertFalse(used & set(LEGACY_ONLY))
                        if set(L.functions_used(f)) & set(LEGACY_ONLY):
                            cached = e["value"]
                            self.assertNotEqual(legacy, f)
                            self.assertTrue(close(ev(f), cached), f"{b.did} {name}!{rc}: original {f} -> {ev(f)} vs {cached}")
                            got = ev(legacy)
                            self.assertTrue(close(got, cached), f"{b.did} {name}!{rc}: {legacy} -> {got} vs {cached}")
                            rewritten += 1
                        else:
                            self.assertEqual(legacy, f, "only COUNTIFS / AVERAGEIFS formulas are rewritten")
                # every output formula in the .xml also only uses Excel 2003 functions
                for name, sh in b.xmlbook["sheets"].items():
                    for g in sh["cells"].values():
                        if g["formula"]:
                            self.assertLessEqual(L.functions_used(g["formula"]), L.EXCEL_2003_FUNCTIONS)
        # periodic-table: 28 + 8 COUNTIFS and 7 AVERAGEIFS cells; the FIT workbooks have none
        self.assertEqual(rewritten, 43)

        # The real data has no blanks in an AVERAGEIFS range and no mixed-case text; synthetic data that does.
        groups, weights, blocks = [1, 1, 1, 2, None, 1], [2.5, None, 3.5, 10, 7, 4.0], ["s", "S", "p", "s", "s", None]
        data = {(0, 0): cell("Group"), (0, 1): cell("Weight"), (0, 2): cell("Block")}
        for i, row in enumerate(zip(groups, weights, blocks)):
            data.update({(i + 1, c): cell(v) for c, v in enumerate(row) if v is not None})
        out = {(0, 0): cell(1), (0, 4): cell(1), (0, 5): cell(2)}
        m = model_of(sheet_of("Data", data), sheet_of("Out", out))
        ref = type("SyntheticRef", (), {})()
        ref.cells = {s.name: {rc: dict(value=c.value) for rc, c in s.cells.items()} for s in m.sheets}
        ev = Evaluator(ref, "Out")
        cases = {
            "=AVERAGEIFS(Data!$B$2:$B$7,Data!$A$2:$A$7,$A1)": (2.5 + 3.5 + 4.0) / 3,      # the blank weight is skipped
            '=COUNTIFS(Data!$A$2:$A$7,$A1,Data!$C$2:$C$7,"s")': 2,                       # "S" matches "s"
            '=COUNTIFS(Data!$A$2:$A$7,">="&E1,Data!$A$2:$A$7,"<="&F1)': 5,               # the blank group isn't counted
            '=COUNTIFS(Data!$A$2:$A$7,"<="&E1)': 4,
        }
        for f, want in cases.items():
            with self.subTest(synthetic=f):
                legacy = L.legacy_formula(f, m, "Out")
                self.assertNotEqual(legacy, f)
                self.assertAlmostEqual(ev(f), want, places=12)
                self.assertAlmostEqual(ev(legacy), want, places=12, msg=legacy)

    def test_legacy_formula_rewrite_refuses_inexact_data(self):
        def wb(year_cells, crit_cells):
            data = {(0, 0): cell("Year")}
            data.update({(i + 1, 0): cell(v) for i, v in enumerate(year_cells) if v is not None})
            return model_of(sheet_of("Data", data), sheet_of("Out", crit_cells))
        f2 = '=COUNTIFS(Data!$A$2:$A$4,">="&B1,Data!$A$2:$A$4,"<="&C1)'
        # a blank in range: the bounds -5..5 contain 0, so SUMPRODUCT would count the blank and COUNTIFS wouldn't
        m = wb([1, None, 3], {(0, 1): cell(-5), (0, 2): cell(5)})
        with self.assertRaisesRegex(ValueError, "blank"):
            L.legacy_formula(f2, m, "Out")
        # same data, bounds that exclude 0: exact, rewritten
        m = wb([1, None, 3], {(0, 1): cell(1), (0, 2): cell(5)})
        self.assertEqual(L.legacy_formula(f2, m, "Out"),
                         "=SUMPRODUCT((Data!$A$2:$A$4>=B1)*(Data!$A$2:$A$4<=C1))")
        # text in a range under a numeric criterion
        m = wb([1, "Ancient", 3], {(0, 1): cell(1), (0, 2): cell(5)})
        with self.assertRaisesRegex(ValueError, "non-numeric"):
            L.legacy_formula(f2, m, "Out")
        # wildcard text criterion
        m = wb(["a", "b", "c"], {})
        with self.assertRaisesRegex(ValueError, "no exact 2003 form"):
            L.legacy_formula('=COUNTIFS(Data!$A$2:$A$4,"a*",Data!$A$2:$A$4,"b")', m, "Out")
        # AVERAGEIFS over text
        m = model_of(sheet_of("Data", {(1, 0): cell(1), (1, 1): cell("x"), (2, 0): cell(1), (2, 1): cell(2)}),
                     sheet_of("Out", {}))
        with self.assertRaisesRegex(ValueError, "non-numeric"):
            L.legacy_formula("=AVERAGEIFS(Data!$B$2:$B$3,Data!$A$2:$A$3,1)", m, "Out")
        # functions Excel 2003 lacks and that aren't rewritten
        with self.assertRaisesRegex(ValueError, "IFERROR"):
            L.legacy_formula("=IFERROR(1/0,0)", m, "Out")
        # "<>" over a blank: COUNTIFS counts the blank, (r<>0) treats it as 0 and doesn't (inspection round 1)
        m = model_of(sheet_of("Data", {(1, 0): cell(1), (3, 0): cell(3),
                                       (1, 1): cell("x"), (2, 1): cell("x"), (3, 1): cell("y")}), sheet_of("Out", {}))
        with self.assertRaises(ValueError):
            L.legacy_formula('=COUNTIFS(Data!$A$2:$A$4,"<>0",Data!$B$2:$B$4,"x")', m, "Out")

    def test_legacy_formula_rewrite_refuses_not_equal_over_blanks(self):
        """COUNTIFS counts blank cells for "<>0"; (r<>0) treats a blank as 0 and doesn't. The inspector's case."""
        m = model_of(sheet_of("Data", {(1, 0): cell(1), (3, 0): cell(3),
                                       (1, 1): cell("x"), (2, 1): cell("x"), (3, 1): cell("y")}), sheet_of("Out", {}))
        f = '=COUNTIFS(Data!$A$2:$A$4,"<>0",Data!$B$2:$B$4,"x")'
        ref = type("SyntheticRef", (), {})()
        ref.cells = {s.name: {rc: dict(value=c.value) for rc, c in s.cells.items()} for s in m.sheets}
        self.assertEqual(Evaluator(ref, "Out")(f), 2)      # the oracle now counts the blank row
        with self.assertRaisesRegex(ValueError, "blank"):
            L.legacy_formula(f, m, "Out")
        # without the blank, "<>" is exact and rewritten
        m.sheets[0].cells[(2, 0)] = cell(2)
        legacy = L.legacy_formula(f, m, "Out")
        self.assertEqual(legacy, '=SUMPRODUCT((Data!$A$2:$A$4<>0)*(Data!$B$2:$B$4="x"))')
        ref.cells["Data"][(2, 0)] = dict(value=2)
        self.assertEqual(Evaluator(ref, "Out")(legacy), Evaluator(ref, "Out")(f))

    def test_legacy_formula_rewrite_refuses_coercible_text_criteria(self):
        """Text Excel may read as a number, percentage, currency, date, time, boolean or error isn't plain text."""
        m = model_of(sheet_of("Data", {(1, 0): cell(1), (2, 0): cell(2), (1, 1): cell("s"), (2, 1): cell("p")}),
                     sheet_of("Out", {(0, 0): cell(">1"), (0, 1): cell("1/2/2020"), (0, 2): cell(0.1 + 0.2)}))
        for text in ["50%", "1/2/2020", "2020-01-02", "12:30", "TRUE", "false", "$5", "1,000", "#N/A", "Jan 1",
                     " s", "s*", "<>s", ""]:
            with self.subTest(criterion=text):
                with self.assertRaisesRegex(ValueError, "no exact 2003 form"):
                    L.legacy_formula(f'=COUNTIFS(Data!$A$2:$A$3,1,Data!$B$2:$B$3,"{text}")', m, "Out")
        for ref in ("$A1", "$B1"):     # the same via a cell holding the text
            with self.subTest(criterion=ref):
                with self.assertRaisesRegex(ValueError, "no exact 2003 form"):
                    L.legacy_formula(f"=COUNTIFS(Data!$A$2:$A$3,1,Data!$B$2:$B$3,{ref})", m, "Out")
        # a number that "op"&cell would round to 15 digits
        with self.assertRaisesRegex(ValueError, "number-to-text"):
            L.legacy_formula('=COUNTIFS(Data!$A$2:$A$3,">="&$C1,Data!$A$2:$A$3,"<=5")', m, "Out")
        # numeric literals beyond 15 significant digits, in criterion text and bare
        for crit in ('">=0.30000000000000004"', '"0.30000000000000004"', "0.30000000000000004"):
            with self.subTest(criterion=crit):
                with self.assertRaisesRegex(ValueError, "15 significant digits"):
                    L.legacy_formula(f'=COUNTIFS(Data!$A$2:$A$3,{crit},Data!$A$2:$A$3,"<=5")', m, "Out")
        self.assertEqual(L.legacy_formula('=COUNTIFS(Data!$A$2:$A$3,">=0.3",Data!$A$2:$A$3,"<=5")', m, "Out"),
                         "=SUMPRODUCT((Data!$A$2:$A$3>=0.3)*(Data!$A$2:$A$3<=5))")
        # plain text is still rewritten
        self.assertEqual(L.legacy_formula('=COUNTIFS(Data!$A$2:$A$3,1,Data!$B$2:$B$3,"s")', m, "Out"),
                         '=SUMPRODUCT((Data!$A$2:$A$3=1)*(Data!$B$2:$B$3="s"))')

    def test_xls_formula_tokens_are_array_class_inside_sumproduct(self):
        """xlwt gives operands inside SUMPRODUCT (an array-class parameter) array-class tokens, which is how
        Excel itself encodes them; value-class area tokens there would be implicitly intersected."""
        import xlwt
        f = L.legacy_formula("=AVERAGEIFS(Data!$B$2:$B$3,Data!$A$2:$A$3,$C1)",
                             model_of(sheet_of("Data", {(1, 0): cell(1), (1, 1): cell(2.5), (2, 0): cell(1)}),
                                      sheet_of("Out", {(0, 2): cell(1)})), "Out")
        rpn = xlwt.Formula(f[1:]).rpn()
        self.assertEqual(rpn.count(b"\x7b"), 4)          # tArea3dA x4 (two per SUMPRODUCT)
        self.assertNotIn(b"\x5b", rpn)                    # no tArea3dV
        self.assertNotIn(b"\x3b", rpn)                    # no tArea3dR

    # 5. determinism --------------------------------------------------------------
    def test_outputs_deterministic(self):
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                again_xls = OUT / "xls" / f"{b.did}.again.xls"
                again_xml = OUT / "xml" / f"{b.did}.again.xml"
                L.write_xls(read_workbook(b.src), again_xls)
                L.write_spreadsheetml(read_workbook(b.src), again_xml)
                self.assertEqual(again_xls.read_bytes(), b.xls.read_bytes())
                self.assertEqual(again_xml.read_bytes(), b.xml.read_bytes())
                again_xls.unlink()
                again_xml.unlink()
                with olefile.OleFileIO(str(b.xls)) as ole:      # no timestamps in the compound file directory
                    for entry in [e for e in ole.direntries if e is not None]:
                        self.assertIsNone(entry.getctime())
                        self.assertIsNone(entry.getmtime())
                created = b.xmlbook["props"]["Created"]
                self.assertEqual(created, b.ref.created.strftime("%Y-%m-%dT%H:%M:%SZ"))
                today = datetime.now().strftime("%Y-%m-%d").encode()
                if not created.startswith(today.decode()):
                    self.assertNotIn(today, b.xmlbook["raw"])

    # 6. panes, styles, autofilter -------------------------------------------------
    def test_freeze_and_styles(self):
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                bk, x = b.xlrd, b.xmlbook
                headers = 0
                for name in b.ref.names:
                    sh, xs = bk.sheet_by_name(name), x["sheets"][name]
                    fr = b.ref.freeze[name]
                    if fr:
                        self.assertEqual((sh.panes_are_frozen, sh.horz_split_pos, sh.vert_split_pos), (1, *fr), name)
                    else:
                        self.assertFalse(sh.panes_are_frozen, name)
                    self.assertEqual(xs["freeze"], fr, name)
                    af = b.ref.autofilter[name]
                    if af:
                        c0, r0, c1, r1 = L._cell_rc(af.split(":")[0])[::-1] + L._cell_rc(af.split(":")[1])[::-1]
                        self.assertEqual(xs["autofilter"], f"R{r0 + 1}C{c0 + 1}:R{r1 + 1}C{c1 + 1}", name)
                    else:
                        self.assertIsNone(xs["autofilter"], name)
                    order = [t.split("}")[1] for t in xs["child_order"]]
                    self.assertEqual(order, sorted(order, key=["Names", "Table", "AutoFilter", "WorksheetOptions"].index))
                    for c, w in b.ref.widths[name].items():
                        self.assertEqual(sh.colinfo_map[c].width, round(w * 256), f"{name} col {c}")
                        self.assertEqual(xs["widths"][c], L.width_points(w), f"{name} col {c}")
                    for rc, e in b.ref.cells[name].items():
                        xf = bk.xf_list[sh.cell_xf_index(*rc)]
                        fill = (bk.colour_map[xf.background.pattern_colour_index]
                                if xf.background.fill_pattern == 1 else None)
                        want_fill = tuple(int(e["fill"][i:i + 2], 16) for i in (0, 2, 4)) if e["fill"] else None
                        vmap = {0: "top", 1: "center", 2: None}
                        self.assertEqual(
                            (bool(bk.font_list[xf.font_index].bold), fill, bool(xf.alignment.text_wrapped),
                             vmap[xf.alignment.vert_align]),
                            (e["bold"], want_fill, e["wrap"], e["valign"] if e["valign"] != "bottom" else None),
                            f"{b.did} {name}!{rc} (.xls)")
                        st = xs["cells"][rc]["style"]
                        self.assertEqual((st["bold"], st["fill"], st["wrap"], st["valign"]),
                                         (e["bold"], e["fill"], e["wrap"], e["valign"]), f"{b.did} {name}!{rc} (.xml)")
                        headers += e["bold"] and e["fill"] == "DDE7F0"
                self.assertGreater(headers, 0, "no bold filled header cells found")
                self.assertTrue(any(b.ref.autofilter.values()))
                self.assertTrue(any(b.ref.freeze.values()))

    # 7. document properties --------------------------------------------------------
    def test_xml_doc_properties(self):
        for did in DIDS:
            with self.subTest(workbook=did):
                b = book(did)
                raw = b.xmlbook["raw"]
                self.assertTrue(raw.startswith(b'<?xml version="1.0" encoding="UTF-8"?>\n<?mso-application progid="Excel.Sheet"?>\n'))
                p = b.xmlbook["props"]
                self.assertEqual(p["Title"], b.ref.title)
                self.assertEqual(p["Description"], b.ref.description)
                self.assertIn("hypothesis.sh", p["Description"])
                self.assertEqual(p["Created"], b.ref.created.strftime("%Y-%m-%dT00:00:00Z"))

    # 8. limits ---------------------------------------------------------------------
    def test_limits_fail_loudly(self):
        out = OUT / "limits"
        cases = {
            "65,537 rows": model_of(sheet_of("S", {(0, 0): cell("a"), (65536, 0): cell(1)})),
            "257 columns": model_of(sheet_of("S", {(0, 256): cell(1)})),
            "32-char sheet name": model_of(sheet_of("x" * 32, {(0, 0): cell(1)})),
            "bad sheet name": model_of(sheet_of("a/b", {(0, 0): cell(1)})),
            "text too long": model_of(sheet_of("S", {(0, 0): cell("x" * 32768)})),
            "date before 1900-03-01": model_of(sheet_of("S", {(0, 0): cell(datetime(1899, 1, 1), "yyyy-mm-dd")})),
            "int beyond 2**53": model_of(sheet_of("S", {(0, 0): cell(2 ** 53 + 1)})),
            "text of 32,768 UTF-16 units (astral)": model_of(sheet_of("S", {(0, 0): cell("\U0001F6B4" * 16383 + "ab")})),
            "32-unit sheet name (astral)": model_of(sheet_of("\U0001F6B4" * 16, {(0, 0): cell(1)})),
            "4,001 styles": model_of(sheet_of("S", {(i, 0): cell(i, *key) for i, key in enumerate(styles_4001())})),
            "201 custom number formats": model_of(sheet_of("S", {(i, 0): cell(i, f'0"u{i}"') for i in range(201)})),
        }
        for label, m in cases.items():
            for writer, ext in ((L.write_xls, "xls"), (L.write_spreadsheetml, "xml")):
                if label in ("4,001 styles", "201 custom number formats") and ext == "xml":
                    continue        # BIFF / Excel 97-2003 record limits; SpreadsheetML styles are just elements
                with self.subTest(case=label, fmt=ext):
                    path = out / f"limit.{ext}"
                    with self.assertRaises(ValueError):
                        writer(m, path)
                    self.assertFalse(path.exists(), "nothing may be written when a limit is exceeded")
        # exactly at the limits is fine (.xls)
        ok = model_of(sheet_of("x" * 31, {(65535, 255): cell(1)}))
        L.write_xls(ok, out / "ok.xls")
        sh = xlrd.open_workbook(str(out / "ok.xls")).sheet_by_index(0)
        self.assertEqual((sh.nrows, sh.ncols, sh.cell_value(65535, 255)), (65536, 256, 1.0))
        (out / "ok.xls").unlink()
        # 4,000 styles and 200 custom formats are accepted
        self.assertEqual(len(styles_4001()[:4000]), 4000)
        L.write_xls(model_of(sheet_of("S", {(i, 0): cell(i, *k) for i, k in enumerate(styles_4001()[:4000])})), out / "ok.xls")
        (out / "ok.xls").unlink()
        L.write_xls(model_of(sheet_of("S", {(i, 0): cell(i, f'0"u{i}"') for i in range(200)})), out / "ok.xls")
        self.assertEqual(xlrd.open_workbook(str(out / "ok.xls"), formatting_info=True).sheet_by_index(0).nrows, 200)
        (out / "ok.xls").unlink()
        # text of exactly 32,767 UTF-16 code units, most of them surrogate pairs, round-trips in both formats
        text = "\U0001F6B4" * 16383 + "a"
        self.assertEqual(L.utf16_len(text), 32767)
        m = model_of(sheet_of("\U0001F6B4" * 15 + "a", {(0, 0): cell(text)}))
        L.write_xls(m, out / "ok.xls")
        L.write_spreadsheetml(m, out / "ok.xml")
        bk = xlrd.open_workbook(str(out / "ok.xls"))
        self.assertEqual((bk.sheet_names(), bk.sheet_by_index(0).cell_value(0, 0)), ([m.sheets[0].name], text))
        self.assertEqual(read_xml(out / "ok.xml")["sheets"][m.sheets[0].name]["cells"][(0, 0)]["text"], text)
        (out / "ok.xls").unlink()
        (out / "ok.xml").unlink()
        # a non-numeric cached formula result can't be written to .xls; a character XML can't hold fails .xml
        with self.assertRaisesRegex(ValueError, "isn't numeric"):
            L.write_xls(model_of(sheet_of("S", {(0, 0): cell("x", formula='="x"')})), out / "f.xls")
        with self.assertRaisesRegex(ValueError, "XML 1.0"):
            L.write_spreadsheetml(model_of(sheet_of("S", {(0, 0): cell("a\x01b")})), out / "c.xml")
        if out.exists():
            out.rmdir()

    def test_xml_expanded_counts_cover_table(self):
        """ss:ExpandedColumnCount / ExpandedRowCount must cover every Column and Row element written."""
        m = model_of(sheet_of("S", {(0, 0): cell("a"), (4, 1): cell(1)}, col_widths={0: 10.0, 9: 20.0}))
        out = OUT / "expanded"
        L.write_spreadsheetml(m, out / "e.xml")
        books = [(out / "e.xml", None)] + [(book(did).xml, did) for did in DIDS]
        for path, did in books:
            root = ET.fromstring(Path(path).read_bytes())
            for ws in root.findall(f"{{{SS}}}Worksheet"):
                with self.subTest(workbook=did, sheet=ws.get(f"{{{SS}}}Name")):
                    t = ws.find(f"{{{SS}}}Table")
                    cols, rows, col, row = [], [], -1, -1
                    for co in t.findall(f"{{{SS}}}Column"):
                        col = int(co.get(f"{{{SS}}}Index", col + 2)) - 1
                        cols.append(col)
                    for r in t.findall(f"{{{SS}}}Row"):
                        row = int(r.get(f"{{{SS}}}Index", row + 2)) - 1
                        rows.append(row)
                        c = -1
                        for ce in r.findall(f"{{{SS}}}Cell"):
                            c = int(ce.get(f"{{{SS}}}Index", c + 2)) - 1
                            cols.append(c)
                    self.assertGreaterEqual(int(t.get(f"{{{SS}}}ExpandedColumnCount")), max(cols) + 1)
                    self.assertGreaterEqual(int(t.get(f"{{{SS}}}ExpandedRowCount")), max(rows) + 1)
        t = ET.fromstring((out / "e.xml").read_bytes()).find(f"{{{SS}}}Worksheet/{{{SS}}}Table")
        self.assertEqual((t.get(f"{{{SS}}}ExpandedColumnCount"), t.get(f"{{{SS}}}ExpandedRowCount")), ("10", "5"))
        (out / "e.xml").unlink()
        out.rmdir()

    def test_model_refuses_missing_created_and_error_values(self):
        """openpyxl invents a creation time when dcterms:created is missing, and error cells aren't text."""
        import xlsxwriter
        import zipfile
        out = OUT / "model"
        out.mkdir(parents=True, exist_ok=True)
        good = out / "good.xlsx"
        wb = xlsxwriter.Workbook(str(good))
        wb.set_properties({"title": "T", "created": datetime(2026, 12, 2)})
        wb.add_worksheet("S").write_number(0, 0, 1)
        wb.close()
        self.assertEqual(read_workbook(good).created, datetime(2026, 12, 2))
        # the same file without dcterms:created
        no_created = out / "no-created.xlsx"
        with zipfile.ZipFile(good) as zin, zipfile.ZipFile(no_created, "w") as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "docProps/core.xml":
                    data = re.sub(rb"<dcterms:created[^>]*>[^<]*</dcterms:created>", b"", data)
                    self.assertNotIn(b"dcterms:created", data)
                zout.writestr(item, data)
        with self.assertRaisesRegex(ValueError, "creation date"):
            read_workbook(no_created)
        # a formula whose cached result is an error, and an error literal
        cached_err = out / "cached-error.xlsx"
        wb = xlsxwriter.Workbook(str(cached_err))
        wb.set_properties({"created": datetime(2026, 12, 2)})
        wb.add_worksheet("S").write_formula(0, 0, "=1/0", None, "#DIV/0!")
        wb.close()
        with self.assertRaisesRegex(ValueError, "error value"):
            read_workbook(cached_err)
        import openpyxl
        literal_err = out / "literal-error.xlsx"
        owb = openpyxl.Workbook()
        owb.active["A1"] = "#N/A"
        self.assertEqual(owb.active["A1"].data_type, "e")
        owb.save(literal_err)
        with self.assertRaisesRegex(ValueError, "error value"):
            read_workbook(literal_err)
        for f in (good, no_created, cached_err, literal_err):
            f.unlink()
        out.rmdir()

    def test_failure_modes_round_trip(self):
        """Values that a careless writer gets wrong: CR LF and XML specials, floats an RK record would
        round, naive datetimes with milliseconds, durations over 24 hours."""
        text = 'a & b < c > d "q" \'x\'\r\nline 2\nline 3\r\n\ttab ° – é _x000D_ literal'
        floats = [0.1, 1 / 3, 123.45, 1.005, 0.30000000000000004, 1e-300, 5e-324, -1.5e15, 1234567.891,
                  2.0 ** 53, 536870911.0, 536870912.5, 0.01041666666666667]
        cells = {(0, 0): cell(text, wrap=True, valign="top", bold=True, fill="DDE7F0"), (0, 1): cell(True)}
        for i, f in enumerate(floats):
            cells[(i + 1, 0)] = cell(f, "0.000")
        dts = [datetime(2025, 9, 20, 7, 21, 5, 123000), datetime(1900, 3, 1), datetime(2026, 3, 8, 2, 30)]
        for i, d in enumerate(dts):
            cells[(i + 1, 1)] = cell(d, "yyyy-mm-dd hh:mm:ss")
        tds = [timedelta(hours=30, seconds=5), timedelta(minutes=95, seconds=7, milliseconds=500), timedelta(0)]
        for i, d in enumerate(tds):
            cells[(i + 1, 2)] = cell(d, "[h]:mm:ss" if i != 1 else "[m]:ss")
        cells[(0, 3)] = cell(timedelta(hours=60, seconds=10), "[h]:mm:ss", formula="=C2*2")
        # long astral-plane text crosses SST CONTINUE boundaries at both surrogate alignments
        cells[(20, 0)] = cell("\U0001F6B4" * 5000)
        cells[(21, 0)] = cell("a" + "\U0001F6B4" * 5000)
        cells[(22, 0)] = cell("ab" + "\U0001F525" * 9000 + "z")
        m = model_of(sheet_of("Edge <&> cases", cells, freeze=(1, 1), autofilter=(0, 0, 3, 3)))
        out = OUT / "edge"
        L.write_xls(m, out / "edge.xls")
        L.write_spreadsheetml(m, out / "edge.xml")
        sh = xlrd.open_workbook(str(out / "edge.xls"), formatting_info=True).sheet_by_index(0)
        x = read_xml(out / "edge.xml")["sheets"]["Edge <&> cases"]["cells"]
        for rc, c in cells.items():
            self.check_xls_value(f"edge {rc}", c.value, sh.cell(*rc))
            self.check_xml_value(f"edge {rc}", c.value, x[rc])
        self.assertEqual(x[(0, 3)]["formula"], "=R[1]C[-1]*2")
        self.assertEqual(biff_formulas(out / "edge.xls")[0][(0, 3)], bits(L.serial(cells[(0, 3)].value)))
        for p in ("edge.xls", "edge.xml"):
            (out / p).unlink()
        out.rmdir()


if __name__ == "__main__":
    unittest.main()
