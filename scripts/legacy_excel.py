"""Write a workbook model (workbook_model.py) as legacy Excel: .xls (BIFF8, Excel 97-2003) and .xml
(Excel 2003 XML Spreadsheet, "SpreadsheetML").

Both formats keep every value (formula cells as formulas with their cached results), number formats, bold,
solid fills, wrap, vertical alignment, column widths and frozen panes. The .xml also keeps the autofilter
range and the document properties (title, description = attribution, created); xlwt has no API for either,
so the .xls carries neither (the About sheet carries the attribution).

Excel 2003 has no COUNTIFS or AVERAGEIFS, so legacy_formula() rewrites them to COUNTIF / SUMPRODUCT forms.
A rewrite is only emitted when the referenced data meets the conditions under which the two forms agree
(see _condition); otherwise it raises. Every limit of the old formats is checked up front and raises:
nothing is ever truncated.
"""
import math
import re
import struct
from datetime import datetime, timedelta
from pathlib import Path

import xlwt
from xlwt import BIFFRecords, Cell as XlwtCell, ExcelMagic, Formatting, Style as XlwtStyle
from xlwt.UnicodeUtils import upack2

from sheets import EPOCH, num_text

# The cached-result formula record and the surrogate-safe string table below rely on xlwt internals
# (Cell.FormulaCell, BIFFRecords.FormulaRecord, BIFFRecords.SharedStringTable, Workbook.__sst).
if xlwt.__VERSION__ != "1.3.0":
    raise ImportError(f"legacy_excel needs xlwt 1.3.0, found {xlwt.__VERSION__}")

MAX_ROWS = 65536
MAX_COLS = 256
MAX_SHEET_NAME = 31
MAX_TEXT = 32767        # UTF-16 code units, as BIFF8 and Excel count them
MAX_XF = 4000           # Excel 97-2003: "approximately 4,000 different combinations of cell formats" (KB 213904)
# Microsoft's Excel limits table: "Number formats in a workbook: between 200 and 250, depending on the language
# version". That table is for current Excel; taking it to hold for Excel 97-2003 is an inference, so the
# lower bound is used, counted over custom formats only.
MAX_CUSTOM_NUM_FORMATS = 200
FIRST_DATE = datetime(1900, 3, 1)   # serials before this differ by the 1900 leap-year bug
BAD_SHEET_CHARS = set("[]:*?/\\")

# Built-in worksheet functions of BIFF8 (Excel 97-2003). Add-in functions (negative opcodes) are excluded.
EXCEL_2003_FUNCTIONS = frozenset(n for n, spec in ExcelMagic.all_funcs_by_name.items() if spec[0] >= 0)


# ------------------------------------------------------------------ shared checks
def _is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def utf16_len(s):
    """Length in UTF-16 code units (a character outside the Basic Multilingual Plane counts twice)."""
    return len(s.encode("utf-16-le")) // 2


def check_limits(model):
    """Raise ValueError if the model doesn't fit Excel 97-2003 (both formats share these limits)."""
    seen = set()
    for sh in model.sheets:
        n = sh.name
        if not 1 <= utf16_len(n) <= MAX_SHEET_NAME:
            raise ValueError(f"sheet name {n!r}: {utf16_len(n)} characters, the limit is {MAX_SHEET_NAME}")
        if BAD_SHEET_CHARS & set(n) or n.startswith("'") or n.endswith("'"):
            raise ValueError(f"sheet name {n!r} has a character Excel doesn't allow")
        if n.lower() in seen:
            raise ValueError(f"duplicate sheet name {n!r}")
        seen.add(n.lower())
        rows = max([sh.n_rows] + [r + 1 for r, _ in sh.cells])
        cols = max([sh.n_cols] + [c + 1 for _, c in sh.cells])
        if rows > MAX_ROWS:
            raise ValueError(f"{n}: {rows} rows, the limit is {MAX_ROWS}")
        if cols > MAX_COLS:
            raise ValueError(f"{n}: {cols} columns, the limit is {MAX_COLS}")
        if min([0] + [r for r, _ in sh.cells] + [c for _, c in sh.cells]) < 0:
            raise ValueError(f"{n}: negative cell index")
        for c, w in sh.col_widths.items():
            if not 0 <= c < MAX_COLS or not 0 <= round(w * 256) <= 0xFFFF:
                raise ValueError(f"{n}: column {c} width {w} out of range")
        for (r, c), cell in sh.cells.items():
            v = cell.value
            where = f"{n}!R{r + 1}C{c + 1}"
            if isinstance(v, str):
                if utf16_len(v) > MAX_TEXT:
                    raise ValueError(f"{where}: text of {utf16_len(v)} UTF-16 code units, the limit is {MAX_TEXT}")
            elif isinstance(v, bool):
                pass
            elif isinstance(v, int):
                if abs(v) > 2 ** 53:
                    raise ValueError(f"{where}: integer {v} can't be stored exactly as a double")
            elif isinstance(v, float):
                if not math.isfinite(v):
                    raise ValueError(f"{where}: {v} can't be stored")
            elif isinstance(v, datetime):
                if v.tzinfo is not None or not FIRST_DATE <= v:
                    raise ValueError(f"{where}: date-time {v!r} can't be stored as an Excel serial")
            elif isinstance(v, timedelta):
                if v < timedelta(0):
                    raise ValueError(f"{where}: negative duration {v}")
            else:
                raise TypeError(f"{where}: unsupported value {v!r}")


def serial(v):
    """Excel 1900-system serial (days) for a datetime or a timedelta, correctly rounded."""
    if isinstance(v, datetime):
        return (v - EPOCH) / timedelta(days=1)
    return v / timedelta(days=1)


def _style_key(cell):
    return (cell.number_format or "General", cell.bold, cell.fill_rgb, cell.wrap, cell.valign)


def _cells_in_order(sheet):
    return sorted(sheet.cells.items())


# ------------------------------------------------------------------ formula text
_STR = re.compile(r'"(?:[^"]|"")*"')
_QSHEET = re.compile(r"'(?:[^']|'')+'")
_SHEET = r"(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)"
_CELL = r"\$?[A-Za-z]{1,3}\$?[0-9]+"
_REF_AT = re.compile(rf"(?<![A-Za-z0-9_.$'!])(?:(?P<sheet>{_SHEET})!)?(?P<a>{_CELL})(?::(?P<b>{_CELL}))?(?![A-Za-z0-9_(!])")
_RANGE = re.compile(rf"^(?:(?P<sheet>{_SHEET})!)?(?P<a>{_CELL})(?::(?P<b>{_CELL}))?$")
_CELL_PARTS = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)$")
_FUNC = re.compile(r"(?<![A-Za-z0-9_.$])([A-Za-z][A-Za-z0-9.]*)\(")
_WHOLE_COLS = re.compile(r"(?<![A-Za-z0-9_.$])\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![A-Za-z0-9_(])")
_WHOLE_ROWS = re.compile(r"(?<![A-Za-z0-9_.$\]])\$?[0-9]+:\$?[0-9]+(?![0-9])")


def _segments(formula):
    """Split formula text into ("str", text) for string literals and ("code", text) for the rest."""
    out, i, code = [], 0, []
    while i < len(formula):
        if formula[i] == '"':
            m = _STR.match(formula, i)
            if not m:
                raise ValueError(f"unterminated string in {formula!r}")
            if code:
                out.append(("code", "".join(code)))
                code = []
            out.append(("str", m.group()))
            i = m.end()
        else:
            code.append(formula[i])
            i += 1
    if code:
        out.append(("code", "".join(code)))
    return out


def functions_used(formula):
    """Upper-case names of the functions a formula calls (string literals ignored)."""
    names = set()
    for kind, text in _segments(formula):
        if kind == "code":
            names.update(m.group(1).upper() for m in _FUNC.finditer(re.sub(_QSHEET, "''", text)))
    return names


def _col_index(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def _cell_rc(text):
    m = _CELL_PARTS.match(text)
    return int(m.group(4)) - 1, _col_index(m.group(2))


def _sheet_name(prefix):
    if prefix is None:
        return None
    return prefix[1:-1].replace("''", "'") if prefix.startswith("'") else prefix


def to_r1c1(formula, row0, col0):
    """Translate an A1 formula in the cell (row0, col0) to R1C1 notation (string literals untouched)."""
    out = []
    for kind, text in _segments(formula):
        if kind == "str":
            out.append(text)
            continue
        if _WHOLE_COLS.search(text) or _WHOLE_ROWS.search(text):
            raise ValueError(f"whole-row or whole-column references aren't supported: {formula!r}")

        def ref(m):
            def one(cell):
                cabs, col, rabs, row = _CELL_PARTS.match(cell).groups()
                r, c = int(row) - 1, _col_index(col)
                rs = f"R{r + 1}" if rabs else ("R" if r == row0 else f"R[{r - row0}]")
                cs = f"C{c + 1}" if cabs else ("C" if c == col0 else f"C[{c - col0}]")
                return rs + cs
            s = (m.group("sheet") + "!") if m.group("sheet") else ""
            return s + one(m.group("a")) + (":" + one(m.group("b")) if m.group("b") else "")

        out.append(_REF_AT.sub(ref, text))
    return "".join(out)


# ------------------------------------------------------------------ COUNTIFS / AVERAGEIFS rewrite
_LEGACY_CALL = re.compile(r"(?<![A-Za-z0-9_.])(COUNTIFS|AVERAGEIFS)\(", re.I)
_OPS = ("<=", ">=", "<>", "<", ">", "=")
_CRIT_CONCAT = re.compile(rf'^"(?P<op><=|>=|<>|<|>|=)"&(?P<ref>{_CELL})$')
_NUMBER = re.compile(r"^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$")


def _call_args(text, start):
    """Arguments of the call whose "(" ends just before `start`; returns (args, index after ")")."""
    args, depth, i, cur = [], 0, start, start
    while i < len(text):
        ch = text[i]
        if ch == '"':
            i = _STR.match(text, i).end()
            continue
        if ch == "'":
            i = _QSHEET.match(text, i).end()
            continue
        if ch in "({":
            depth += 1
        elif ch in ")}":
            if depth == 0:
                args.append(text[cur:i])
                return args, i + 1
            depth -= 1
        elif ch == "," and depth == 0:
            args.append(text[cur:i])
            cur = i + 1
        i += 1
    raise ValueError(f"unbalanced parentheses in {text!r}")


class _Context:
    def __init__(self, model, sheet_name, where):
        self.sheets = {s.name: s for s in model.sheets}
        self.sheet = sheet_name
        self.where = where

    def fail(self, msg):
        raise ValueError(f"{self.where}: {msg}")

    def range(self, text):
        m = _RANGE.match(text.strip())
        if not m:
            self.fail(f"can't rewrite a criteria range that isn't a plain reference: {text!r}")
        name = _sheet_name(m.group("sheet")) or self.sheet
        if name not in self.sheets:
            self.fail(f"unknown sheet {name!r}")
        (r0, c0) = _cell_rc(m.group("a"))
        (r1, c1) = _cell_rc(m.group("b") or m.group("a"))
        sh = self.sheets[name]
        vals = []
        for r in range(min(r0, r1), max(r0, r1) + 1):
            for c in range(min(c0, c1), max(c0, c1) + 1):
                cell = sh.cells.get((r, c))
                vals.append(None if cell is None else cell.value)
        return (abs(r1 - r0) + 1, abs(c1 - c0) + 1), vals

    def cell_value(self, ref_text):
        cell = self.sheets[self.sheet].cells.get(_cell_rc(ref_text))
        return None if cell is None else cell.value


def _plain_text_criterion(text):
    """True for criterion text COUNTIFS can only match as text. Refused, as Excel may read them otherwise:
    anything with a digit (numbers, percentages, currency, dates, times), TRUE/FALSE, error literals,
    a leading comparison operator, wildcards, and the empty string."""
    t = text.strip()
    return bool(t) and t == text and not any(ch.isdigit() for ch in t) and t.upper() not in ("TRUE", "FALSE") \
        and t[0] not in "#<>=" and not any(ch in t for ch in "*?~")


def _compare(a, op, b):
    return {"<=": a <= b, ">=": a >= b, "<>": a != b, "<": a < b, ">": a > b, "=": a == b}[op]


def _literal_number(text, ctx):
    """A numeric literal from a criterion. Excel reads number text to 15 significant digits, while xlwt stores
    the full double in the rewritten formula, so a literal that needs more digits is refused."""
    x = float(text)
    if float(f"{x:.15g}") != x:
        ctx.fail(f"numeric literal {text} needs more than 15 significant digits")
    return x


def _condition(rng_text, crit_text, ctx):
    """One COUNTIFS (range, criterion) pair as a comparison factor for SUMPRODUCT.

    Returns (range shape, factor text, per-cell COUNTIFS match, per-cell comparison result). The two
    semantics differ: COUNTIFS matches =, <, >, <= and >= with a number only against numeric cells (a blank
    never matches), but "<>" matches every cell not equal to it, blanks and text included; a comparison
    operator instead treats a blank as 0 (or "") and text as greater than any number. Only the cases whose
    COUNTIFS result is certain are accepted:
      - numeric criteria: the range holds only numbers and blanks, and "<>" only numbers;
      - text criteria: "=" with plain text Excel can't read as a number, date, time, boolean or error.
    Blanks under the other numeric operators are left to the caller, which checks row by row that the two
    results agree once every condition is combined."""
    rng_text, crit = rng_text.strip(), crit_text.strip()
    shape, cells = ctx.range(rng_text)
    m = _CRIT_CONCAT.match(crit)
    if m:
        op, rhs, value = m.group("op"), m.group("ref"), ctx.cell_value(m.group("ref"))
        # "op"&cell turns a number into text with at most 15 significant digits; the comparison keeps all 17.
        if _is_number(value) and float(f"{value:.15g}") != value:
            ctx.fail(f"{crit!r}: {value!r} doesn't survive Excel's number-to-text conversion")
    elif re.fullmatch(_CELL, crit):
        op, rhs, value = "=", crit, ctx.cell_value(crit)
    elif _NUMBER.match(crit):
        op, rhs, value = "=", crit, _literal_number(crit, ctx)
    elif _STR.fullmatch(crit):
        lit = crit[1:-1].replace('""', '"')
        op = next((o for o in _OPS if lit.startswith(o)), "=")
        body = lit[len(op):] if lit.startswith(op) else lit
        if _NUMBER.match(body):
            rhs, value = body, _literal_number(body, ctx)
        else:
            rhs, value = '"' + body.replace('"', '""') + '"', body
    else:
        ctx.fail(f"unsupported criterion {crit!r}")
    if _is_number(value):
        if any(not (v is None or _is_number(v)) for v in cells):
            ctx.fail(f"{rng_text} holds non-numeric cells; the numeric criterion {crit!r} has no exact 2003 form")
        if op == "<>" and None in cells:
            ctx.fail(f"{rng_text} has blank cells, which COUNTIFS counts for {crit!r} and the 2003 form may not")
        countifs = [v is not None and _compare(v, op, value) for v in cells]
        compared = [_compare(0 if v is None else v, op, value) for v in cells]
    elif isinstance(value, str):
        if op != "=" or not _plain_text_criterion(value):
            ctx.fail(f"text criterion {crit!r} has no exact 2003 form")
        if any(not (v is None or isinstance(v, str) or _is_number(v)) for v in cells):
            ctx.fail(f"{rng_text} holds cells that are neither text, numbers nor blank")
        # Both forms: case-insensitive text equality; numbers never equal text; a blank never equals non-empty text.
        countifs = [isinstance(v, str) and v.lower() == value.lower() for v in cells]
        compared = list(countifs)
    else:
        ctx.fail(f"criterion {crit!r} evaluates to {value!r}")
    return shape, f"({rng_text}{op}{rhs})", countifs, compared


def _rewrite_call(name, args, ctx):
    if name == "COUNTIFS":
        if len(args) < 2 or len(args) % 2:
            ctx.fail(f"COUNTIFS with {len(args)} arguments")
        if len(args) == 2:      # COUNTIF has exactly the semantics of a one-pair COUNTIFS
            return f"COUNTIF({args[0].strip()},{args[1].strip()})"
        pairs = args
        avg = None
    else:
        if len(args) < 3 or len(args) % 2 == 0:
            ctx.fail(f"AVERAGEIFS with {len(args)} arguments")
        avg, pairs = args[0].strip(), args[1:]
    conds = [_condition(pairs[i], pairs[i + 1], ctx) for i in range(0, len(pairs), 2)]
    shapes = {c[0] for c in conds}
    if avg is not None:
        shape, vals = ctx.range(avg)
        shapes.add(shape)
        if any(not (v is None or _is_number(v)) for v in vals):
            ctx.fail(f"{avg} holds non-numeric cells; AVERAGEIFS skips them but SUMPRODUCT can't")
    if len(shapes) != 1:
        ctx.fail(f"{name} ranges differ in size")
    countifs = [all(c[2][i] for c in conds) for i in range(len(conds[0][2]))]
    compared = [all(c[3][i] for c in conds) for i in range(len(conds[0][3]))]
    if countifs != compared:
        ctx.fail(f"{name}: blank cells would match in the SUMPRODUCT form but not in {name}")
    factors = "*".join(c[1] for c in conds)
    if avg is None:
        return f"SUMPRODUCT({factors})"
    # AVERAGEIFS averages the numeric cells that match; blanks in the average range are skipped, so the
    # count only takes matching rows whose average cell isn't blank (a blank multiplies in as 0 in the sum).
    return f'SUMPRODUCT({factors}*{avg})/SUMPRODUCT({factors}*({avg}<>""))'


def _rewrite(text, ctx):
    out, i = [], 0
    while i < len(text):
        ch = text[i]
        if ch == '"':
            j = _STR.match(text, i).end()
            out.append(text[i:j])
            i = j
            continue
        if ch == "'":
            j = _QSHEET.match(text, i).end()
            out.append(text[i:j])
            i = j
            continue
        m = _LEGACY_CALL.match(text, i)
        if m:
            args, end = _call_args(text, m.end())
            out.append(_rewrite_call(m.group(1).upper(), [_rewrite(a, ctx) for a in args], ctx))
            i = end
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def legacy_formula(formula, model, sheet_name, where=""):
    """The formula in a form Excel 97-2003 understands: COUNTIFS / AVERAGEIFS rewritten, all else as is.
    Raises if a rewrite isn't exact for the model's data, or if any function is missing from Excel 2003."""
    out = _rewrite(formula, _Context(model, sheet_name, where or sheet_name))
    missing = functions_used(out) - EXCEL_2003_FUNCTIONS
    if missing:
        raise ValueError(f"{where or sheet_name}: {formula!r} uses functions Excel 2003 doesn't have: {sorted(missing)}")
    return out


def _legacy_formulas(model):
    """{(sheet name, row0, col0): legacy A1 formula} for every formula cell."""
    out = {}
    for sh in model.sheets:
        for (r, c), cell in _cells_in_order(sh):
            if cell.formula is not None:
                out[(sh.name, r, c)] = legacy_formula(cell.formula, model, sh.name, f"{sh.name}!R{r + 1}C{c + 1}")
    return out


# ------------------------------------------------------------------ .xls (BIFF8 via xlwt)
def _is_high_surrogate(unit):
    return 0xD800 <= int.from_bytes(unit, "little") <= 0xDBFF


class _SurrogateSafeSST(BIFFRecords.SharedStringTable):
    """xlwt 1.3.0 splits a long string across SST/CONTINUE records at any even byte, which can separate the
    two halves of a UTF-16 surrogate pair (an emoji, say); readers that decode each piece on its own, such
    as xlrd, then fail. Same record layout, but a piece never ends on a high surrogate."""

    def _add_to_sst(self, s):
        u_str = upack2(s, self.encoding)
        is_unicode_str = u_str[2] == 1
        atom_len = 5 if is_unicode_str else 4          # length (2), options (1), first character (2 or 1)
        if is_unicode_str and len(u_str) >= 7 and _is_high_surrogate(u_str[3:5]):
            atom_len = 7                                # keep a leading surrogate pair together
        self._save_atom(u_str[0:atom_len])
        self._save_splitted(u_str[atom_len:], is_unicode_str)

    def _save_splitted(self, s, is_unicode_str):
        i = 0
        while i < len(s):
            free_space = 0x2020 - len(self._current_piece)
            tail_len = len(s) - i
            need_more_space = free_space < tail_len
            if not need_more_space:
                atom_len = tail_len
            elif is_unicode_str:
                atom_len = free_space & 0xFFFE
                if atom_len >= 2 and _is_high_surrogate(s[i + atom_len - 2:i + atom_len]):
                    atom_len -= 2
            else:
                atom_len = free_space
            self._current_piece += s[i:i + atom_len]
            if need_more_space:
                self._new_piece()
                self._current_piece += b"\x01" if is_unicode_str else b"\x00"
            i += atom_len


class _Workbook(xlwt.Workbook):
    def __init__(self, encoding):
        super().__init__(encoding=encoding)
        setattr(self, "_Workbook__sst", _SurrogateSafeSST(self.encoding))   # xlwt's private SST attribute


class _FormulaRecordWithResult(BIFFRecords.FormulaRecord):
    """FORMULA record carrying a numeric cached result. xlwt 1.3.0's FormulaRecord always writes the
    "no result" marker (0xFFFF000000000003) in bytes 6..13, so readers see an empty value until Excel
    recalculates; this writes the IEEE double there instead. Layout: row, col, XF index (3 x uint16),
    result (double), option flags (uint16), unused (uint32), then the RPN token array."""

    def __init__(self, row, col, xf_index, rpn, result):
        self._rec_data = struct.pack("<3HdHL", row, col, xf_index, result, 0, 0) + rpn


class _FormulaCellWithResult(XlwtCell.FormulaCell):
    __slots__ = ["result"]

    def __init__(self, rowx, colx, xf_idx, frmla, result):
        super().__init__(rowx, colx, xf_idx, frmla)
        self.result = result

    def get_biff_data(self):
        return _FormulaRecordWithResult(self.rowx, self.colx, self.xf_idx, self.frmla.rpn(), self.result).get()


_VALIGN = {None: Formatting.Alignment.VERT_BOTTOM, "bottom": Formatting.Alignment.VERT_BOTTOM,
           "top": Formatting.Alignment.VERT_TOP, "center": Formatting.Alignment.VERT_CENTER,
           "justify": Formatting.Alignment.VERT_JUSTIFIED, "distributed": Formatting.Alignment.VERT_DISTRIBUTED}


class _XlsStyles:
    """One XFStyle per distinct (number format, bold, fill, wrap, valign), sharing font, alignment and
    pattern objects, so xlwt writes one XF record per key and one FONT record per weight."""

    def __init__(self, wb):
        self.wb = wb
        self.styles, self.alignments, self.patterns, self.colours = {}, {}, {}, {}
        self.fonts = {}
        for bold in (False, True):
            f = Formatting.Font()
            f.bold = bold
            self.fonts[bold] = f
        self.borders, self.protection = Formatting.Borders(), Formatting.Protection()

    def _colour(self, rgb):
        if rgb not in self.colours:
            idx = 63 - len(self.colours)       # custom palette slots from the top down (56 slots, 8..63)
            if idx < 8:
                raise ValueError("more than 56 fill colours")
            self.wb.set_colour_RGB(idx, int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16))
            self.colours[rgb] = idx
        return self.colours[rgb]

    def get(self, cell):
        key = _style_key(cell)
        st = self.styles.get(key)
        if st is None:
            if len(self.styles) >= MAX_XF:
                raise ValueError(f"more than {MAX_XF} distinct cell styles")
            fmt, bold, fill, wrap, valign = key
            if valign not in _VALIGN:
                raise ValueError(f"unsupported vertical alignment {valign!r}")
            st = xlwt.XFStyle()
            st.num_format_str = _xls_num_format(fmt)
            st.font = self.fonts[bool(bold)]
            akey = (bool(wrap), valign)
            if akey not in self.alignments:
                a = Formatting.Alignment()
                a.wrap = Formatting.Alignment.WRAP_AT_RIGHT if wrap else Formatting.Alignment.NOT_WRAP_AT_RIGHT
                a.vert = _VALIGN[valign]
                self.alignments[akey] = a
            st.alignment = self.alignments[akey]
            if fill not in self.patterns:
                p = Formatting.Pattern()
                if fill is not None:
                    p.pattern = Formatting.Pattern.SOLID_PATTERN
                    p.pattern_fore_colour = self._colour(fill)
                self.patterns[fill] = p
            st.pattern = self.patterns[fill]
            st.borders, st.protection = self.borders, self.protection
            self.styles[key] = st
        return st


_BUILTIN_NUM_FORMATS = frozenset(XlwtStyle.StyleCollection._std_num_fmt_list)


def _xls_num_format(fmt):
    return "general" if fmt == "General" else fmt     # "general" is xlwt's name for built-in format 0


def _check_style_counts(model):
    keys = {_style_key(cell) for sh in model.sheets for cell in sh.cells.values()}
    if len(keys) > MAX_XF:
        raise ValueError(f"{len(keys)} distinct cell styles, the .xls limit used here is {MAX_XF}")
    custom = {_xls_num_format(k[0]) for k in keys} - _BUILTIN_NUM_FORMATS
    if len(custom) > MAX_CUSTOM_NUM_FORMATS:
        raise ValueError(f"{len(custom)} custom number formats, the .xls limit used here is {MAX_CUSTOM_NUM_FORMATS}")


def write_xls(model, out_path):
    """Write the model as a BIFF8 .xls. Raises (writing nothing) if anything doesn't fit the format."""
    check_limits(model)
    _check_style_counts(model)
    formulas = _legacy_formulas(model)
    by_name = {s.name: s for s in model.sheets}
    for name, r, c in formulas:
        v = by_name[name].cells[(r, c)].value
        if not (_is_number(v) or isinstance(v, timedelta)):   # xlwt can't write a text/boolean result record
            raise ValueError(f"{name}!R{r + 1}C{c + 1}: cached formula result {v!r} isn't numeric")

    wb = _Workbook(encoding="utf-8")
    styles = _XlsStyles(wb)
    sheets = [wb.add_sheet(sh.name, cell_overwrite_ok=True) for sh in model.sheets]   # all first: formulas refer across
    for sh, ws in zip(model.sheets, sheets):
        for c, w in sorted(sh.col_widths.items()):
            ws.col(c).width = round(w * 256)
        if sh.freeze:
            rows, cols = sh.freeze
            ws.set_panes_frozen(True)
            ws.set_horz_split_pos(rows)
            ws.set_vert_split_pos(cols)
        for (r, c), cell in _cells_in_order(sh):
            row, st, v = ws.row(r), styles.get(cell), cell.value
            if cell.formula is not None:
                frm = xlwt.Formula(formulas[(sh.name, r, c)][1:])
                row.set_cell_formula(c, frm, st)        # registers sheet references, row bounds and height
                result = serial(v) if isinstance(v, timedelta) else float(v)
                row.insert_cell(c, _FormulaCellWithResult(r, c, wb.add_style(st), frm, result))
            elif isinstance(v, str):
                row.set_cell_text(c, v, st)
            elif isinstance(v, bool):
                row.set_cell_boolean(c, v, st)
            elif isinstance(v, (datetime, timedelta)):
                row.set_cell_number(c, serial(v), st)   # xlwt's own date conversion drops sub-second parts
            else:
                row.set_cell_number(c, float(v), st)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))


# ------------------------------------------------------------------ .xml (SpreadsheetML 2003)
_XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff￾￿]")
MDW = 7     # maximum digit width in pixels of the default font (Calibri 11 / Arial 10 at 96 dpi)


def _xml_check(s, where):
    m = _XML_BAD.search(s)
    if m:
        raise ValueError(f"{where}: character U+{ord(m.group()):04X} can't be written in XML 1.0")
    return s


def _text(s, where=""):
    """Element content: & < > escaped; CR and LF as character references so parsers don't normalize them."""
    _xml_check(s, where)
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace("\r", "&#13;").replace("\n", "&#10;"))


def _attr(s, where=""):
    return _text(s, where).replace('"', "&quot;").replace("\t", "&#9;")


def width_points(w):
    """Column width in points from the stored character width (ECMA-376 pixel formula, 96 dpi)."""
    px = math.trunc(((256 * w + math.trunc(128 / MDW)) / 256) * MDW)
    return px * 0.75


def _data(v, where):
    if isinstance(v, str):
        return "String", _text(v, where)
    if isinstance(v, bool):
        return "Boolean", "1" if v else "0"
    if isinstance(v, datetime):
        if v.microsecond % 1000:
            raise ValueError(f"{where}: {v} has sub-millisecond precision")
        return "DateTime", v.strftime("%Y-%m-%dT%H:%M:%S") + f".{v.microsecond // 1000:03d}"
    if isinstance(v, timedelta):
        return "Number", num_text(serial(v))
    return "Number", num_text(v)


def _style_xml(sid, key):
    fmt, bold, fill, wrap, valign = key
    parts = [f'  <Style ss:ID="{sid}">']
    al = []
    if valign:
        al.append(f'ss:Vertical="{valign.capitalize()}"')
    if wrap:
        al.append('ss:WrapText="1"')
    if al:
        parts.append(f"   <Alignment {' '.join(al)}/>")
    if bold:
        parts.append('   <Font ss:Bold="1"/>')
    if fill:
        parts.append(f'   <Interior ss:Color="#{fill}" ss:Pattern="Solid"/>')
    if fmt != "General":
        parts.append(f'   <NumberFormat ss:Format="{_attr(fmt)}"/>')
    parts.append("  </Style>")
    return "\n".join(parts)


def _freeze_xml(rows, cols):
    o = ['  <WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel">',
         "   <FreezePanes/>", "   <FrozenNoSplit/>"]
    if rows:
        o += [f"   <SplitHorizontal>{rows}</SplitHorizontal>", f"   <TopRowBottomPane>{rows}</TopRowBottomPane>"]
    if cols:
        o += [f"   <SplitVertical>{cols}</SplitVertical>", f"   <LeftColumnRightPane>{cols}</LeftColumnRightPane>"]
    # Panes: 3 top-left, 1 top-right, 2 bottom-left, 0 bottom-right; the active one is the scrolling pane.
    active = 0 if rows and cols else (2 if rows else 1)
    panes = [3, 1, 2, 0] if rows and cols else ([3, 2] if rows else [3, 1])
    o.append(f"   <ActivePane>{active}</ActivePane>")
    o.append("   <Panes>" + "".join(f"<Pane><Number>{p}</Number></Pane>" for p in panes) + "</Panes>")
    o.append("  </WorksheetOptions>")
    return "\n".join(o)


def write_spreadsheetml(model, out_path):
    """Write the model as an Excel 2003 XML Spreadsheet. Raises (writing nothing) on anything it can't hold."""
    check_limits(model)
    formulas = _legacy_formulas(model)
    style_ids = {("General", False, None, False, None): None}   # the Default style
    body = []
    for sh in model.sheets:
        rows_out = []
        by_row = {}
        for (r, c), cell in _cells_in_order(sh):
            by_row.setdefault(r, []).append((c, cell))
        prev_r = -1
        for r in sorted(by_row):
            cells_xml, prev_c = [], -1
            for c, cell in by_row[r]:
                where = f"{sh.name}!R{r + 1}C{c + 1}"
                key = _style_key(cell)
                if key not in style_ids:
                    style_ids[key] = f"s{len(style_ids)}"
                attrs = []
                if c != prev_c + 1:
                    attrs.append(f'ss:Index="{c + 1}"')
                if style_ids[key]:
                    attrs.append(f'ss:StyleID="{style_ids[key]}"')
                if cell.formula is not None:
                    attrs.append(f'ss:Formula="{_attr(to_r1c1(formulas[(sh.name, r, c)], r, c), where)}"')
                typ, text = _data(cell.value, where)
                a = (" " + " ".join(attrs)) if attrs else ""
                cells_xml.append(f'<Cell{a}><Data ss:Type="{typ}">{text}</Data></Cell>')
                prev_c = c
            idx = f' ss:Index="{r + 1}"' if r != prev_r + 1 else ""
            rows_out.append(f"   <Row{idx}>" + "".join(cells_xml) + "</Row>")
            prev_r = r
        n_rows = max([sh.n_rows] + [r + 1 for r in by_row])
        # The expanded counts must cover every Row and Column element; Rows are only written for data rows.
        n_cols = max([sh.n_cols] + [c + 1 for _, c in sh.cells] + [c + 1 for c in sh.col_widths])
        ws = [f' <Worksheet ss:Name="{_attr(sh.name)}">',
              f'  <Table ss:ExpandedColumnCount="{n_cols}" ss:ExpandedRowCount="{n_rows}" x:FullColumns="1" x:FullRows="1">']
        ws += [f'   <Column ss:Index="{c + 1}" ss:AutoFitWidth="0" ss:Width="{num_text(width_points(w))}"/>'
               for c, w in sorted(sh.col_widths.items())]
        ws += rows_out
        ws.append("  </Table>")
        if sh.autofilter:
            r0, c0, r1, c1 = sh.autofilter
            ws.append(f'  <x:AutoFilter x:Range="R{r0 + 1}C{c0 + 1}:R{r1 + 1}C{c1 + 1}"/>')
        if sh.freeze:
            ws.append(_freeze_xml(*sh.freeze))
        ws.append(" </Worksheet>")
        body.append("\n".join(ws))

    head = ['<?xml version="1.0" encoding="UTF-8"?>',
            '<?mso-application progid="Excel.Sheet"?>',
            '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"'
            ' xmlns:o="urn:schemas-microsoft-com:office:office"'
            ' xmlns:x="urn:schemas-microsoft-com:office:excel"'
            ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"'
            ' xmlns:html="http://www.w3.org/TR/REC-html40">',
            ' <DocumentProperties xmlns="urn:schemas-microsoft-com:office:office">']
    if model.title:
        head.append(f"  <Title>{_text(model.title, 'title')}</Title>")
    if model.comments:
        head.append(f"  <Description>{_text(model.comments, 'comments')}</Description>")
    if model.created:
        head.append(f"  <Created>{model.created.strftime('%Y-%m-%dT%H:%M:%S')}Z</Created>")
    head.append(" </DocumentProperties>")
    head.append(" <Styles>")
    head.append('  <Style ss:ID="Default" ss:Name="Normal"/>')
    head += [_style_xml(sid, key) for key, sid in style_ids.items() if sid]
    head.append(" </Styles>")
    doc = "\n".join(head + body + ["</Workbook>", ""])
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    Path(out_path).write_bytes(doc.encode("utf-8"))
