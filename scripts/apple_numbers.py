"""Write a workbook model (workbook_model.py) as an Apple Numbers document (.numbers), using numbers-parser.

The document has one sheet per workbook sheet, in order, each holding one table with the sheet's name and size.
It keeps:
  - every value. Formula cells become their cached values: numbers-parser can't write formulas, and formula
    text is never written as a string;
  - the number formats in NUMBER_FORMATS ("General" stays Numbers' automatic format). Any other format raises;
  - bold, solid fills, wrap and vertical alignment on the cells that have them (and on every cell in a header
    row or column, whose default style in Numbers is bold);
  - column widths;
  - frozen rows and columns, as the table's header rows and columns (numbers-parser has no frozen-pane API).
numbers-parser has no API for an autofilter or for document properties, so the .numbers carries neither (the
About sheet carries the attribution).

Numbers stores numbers as decimals (decimal128: a coefficient of up to 113 bits, about 34 digits). Every number
is stored exactly: a float as the shortest decimal that reads back as the same double (at most 17 digits), an int
as itself. A float that isn't finite, an int that isn't exact as a double or doesn't fit the coefficient, a
time-zone-aware date-time or a value of another type raises: no value is ever changed. Date-times are written
as naive seconds since 2001-01-01 (no time-zone shift), durations as seconds.

numbers-parser 4.23.2 is patched while a document is built and saved (see _patched), so a version check guards
the import:
  - its decimal encoder (numbers_parser.cell._pack_decimal128) computes the coefficient in floating point and
    truncates it, so 31 is stored as 30.999999999999996 and 14.01 as 14.009999999999998. _pack_decimal128
    below writes the same layout exactly;
  - Table.write rounds a copy of every float to 15 significant digits with sigfig.round, warns when that
    changes it, and then stores the original value anyway (see _unrounded). sigfig.round(warn=False) also
    clears every warnings filter of the process. _unrounded replaces it, so nothing is rounded, no warning is
    raised and the caller's warnings filters stay as they were;
  - it makes UUIDs with uuid.uuid1() (time and MAC address based). They come from a counter instead, restarted
    for every document, so the output doesn't depend on the clock, the machine or earlier documents;
  - two NumbersModel methods that run for every table are quadratic in its rows (about 4 of the 5 minutes the
    largest ride workbook took): update_table_metadata_ranges finds each row's UUID with list.index, and
    recalculate_row_headers rebuilds the row-height map for every row. MODEL_STAND_INS has the same methods
    with a dict lookup and a single map.
The zip entries are then rewritten with a fixed date (ZIP_DATE), so the same model always gives the same bytes.
The patches are module-wide while they are active, so don't write documents from several threads at once.
"""
import itertools
import math
import os
import tempfile
import uuid
from contextlib import contextmanager
from datetime import datetime, timedelta
from decimal import Decimal
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile, ZipInfo

import numbers_parser

NUMBERS_PARSER_VERSION = "4.23.2"
if numbers_parser.__version__ != NUMBERS_PARSER_VERSION:
    raise ImportError(f"apple_numbers patches numbers-parser internals and needs numbers-parser "
                      f"{NUMBERS_PARSER_VERSION}, found {numbers_parser.__version__}")

from numbers_parser import RGB, Alignment, Document, DurationStyle, DurationUnits, Style  # noqa: E402
from numbers_parser import MergedCell, cell as np_cell, model as np_model, numbers_uuid as np_uuid  # noqa: E402
from numbers_parser.constants import (  # noqa: E402
    DECIMAL128_BIAS, MAX_COL_COUNT, MAX_HEADER_COUNT, MAX_ROW_COUNT, OwnerKind)
from numbers_parser.generated import TSCEArchives_pb2 as TSCEArchives, TSTArchives_pb2 as TSTArchives  # noqa: E402
from numbers_parser.numbers_uuid import NumbersUUID  # noqa: E402

ZIP_DATE = (1980, 1, 1, 0, 0, 0)       # the earliest date a zip entry can carry
ZIP_MODE = 0o644 << 16                  # unix permissions of every entry
UUID_NAMESPACE = uuid.UUID("5d0f6c2e-8a1b-4c57-9a43-2f6e0b7d9c14")   # fixed, arbitrary
MDW = 7     # maximum digit width in pixels of the default xlsx font (Calibri 11 at 96 dpi)

_NUMBER, _DATE, _DURATION = "number", "datetime", "duration"
# xlsx number format -> (value kind it applies to, numbers-parser format type, its options). None: automatic.
NUMBER_FORMATS = {
    "General": None,
    "0": (_NUMBER, "number", {"decimal_places": 0}),
    "0.0": (_NUMBER, "number", {"decimal_places": 1}),
    "0.00": (_NUMBER, "number", {"decimal_places": 2}),
    "0.000": (_NUMBER, "number", {"decimal_places": 3}),
    "0.000000": (_NUMBER, "number", {"decimal_places": 6}),
    "#,##0": (_NUMBER, "number", {"decimal_places": 0, "show_thousands_separator": True}),
    "0.0%": (_NUMBER, "percentage", {"decimal_places": 1}),
    "yyyy-mm-dd": (_DATE, "datetime", {"date_time_format": "yyyy-MM-dd"}),
    "yyyy-mm-dd hh:mm:ss": (_DATE, "datetime", {"date_time_format": "yyyy-MM-dd HH:mm:ss"}),
    "[h]:mm:ss": (_DURATION, "duration", {"duration_style": DurationStyle.COMPACT,
                                          "duration_unit_largest": DurationUnits.HOUR,
                                          "duration_unit_smallest": DurationUnits.SECOND}),
    "[m]:ss": (_DURATION, "duration", {"duration_style": DurationStyle.COMPACT,
                                       "duration_unit_largest": DurationUnits.MINUTE,
                                       "duration_unit_smallest": DurationUnits.SECOND}),
}
_VALIGN = {"top": "top", "center": "middle", "bottom": "bottom"}
_PLAIN = (False, None, False, None)     # (bold, fill, wrap, valign) of a cell left in the table's default style


# ------------------------------------------------------------------ values
def _kind(v):
    if isinstance(v, bool):
        return "bool"
    if isinstance(v, (int, float)):
        return _NUMBER
    if isinstance(v, datetime):
        return _DATE
    if isinstance(v, timedelta):
        return _DURATION
    if isinstance(v, str):
        return "text"
    return None


def number_value(v, where=""):
    """The value written for an int or float: v itself. Raises for a float that isn't finite, and for an int
    that isn't exact as a double or whose digits don't fit a decimal128 coefficient."""
    if isinstance(v, int):
        try:
            exact = float(v) == v
        except OverflowError:
            exact = False
        if not exact or (abs(v) > 2 ** 53 and _decimal_parts(v) is None):   # up to 2**53: 16 digits, fit
            raise ValueError(f"{where}: integer {v} can't be stored exactly")
        return v
    if not math.isfinite(v):
        raise ValueError(f"{where}: {v!r} can't be stored as a decimal")
    return v


def _cell_value(v, where):
    kind = _kind(v)
    if kind is None:
        raise TypeError(f"{where}: unsupported value {v!r} ({type(v).__name__})")
    if kind == _NUMBER:
        return number_value(v, where)
    if kind == _DATE and v.tzinfo is not None:
        raise ValueError(f"{where}: date-time {v!r} has a time zone")
    return v


def _decimal_parts(value):
    """(coefficient, exponent) of the exact decimal stored for a number, in numbers-parser's
    convention (exponent = decimal exponent of the leading digit - 16, so up to 17 digits make a 17-digit
    coefficient; longer ints keep their own digits). The decimal is an int itself, or a float's shortest repr,
    which reads back as the same double. None if it doesn't fit decimal128 (coefficient below 2**113, biased
    exponent in 14 bits)."""
    if isinstance(value, int):
        coefficient, exp = abs(value), 0
    else:
        _, digits, exp = Decimal(repr(value)).as_tuple()
        coefficient = int("".join(map(str, digits)))
    if coefficient == 0:
        return 0, -16                       # as numbers-parser stores zero (no sign)
    while coefficient % 10 == 0:
        coefficient, exp = coefficient // 10, exp + 1
    n = len(str(coefficient))
    if n <= 17:
        target = exp + n - 1 - 16           # leading-digit exponent - 16 (<= exp)
        coefficient, exp = coefficient * 10 ** (exp - target), target
    if coefficient >= 1 << 113 or not 0 <= exp + DECIMAL128_BIAS < 1 << 14:
        return None
    return coefficient, exp


def _pack_decimal128(value):
    """Exact stand-in for numbers_parser.cell._pack_decimal128 (same layout: a 113-bit little-endian
    coefficient in bytes 0-14, the biased exponent in bits 1-14 of bytes 14-15, the sign in the top bit). It
    gets the value Table.write was given: an int or a float, stored as the exact decimal of _decimal_parts."""
    if isinstance(value, float) and not math.isfinite(value):
        raise ValueError(f"{value!r} can't be stored as a decimal")
    parts = _decimal_parts(value)
    if parts is None:
        raise ValueError(f"{value!r} doesn't fit a decimal128")
    coefficient, exp = parts
    exp += DECIMAL128_BIAS
    buffer = bytearray(16)
    buffer[:15] = coefficient.to_bytes(15, "little")
    buffer[15] |= exp >> 7
    buffer[14] |= (exp & 0x7F) << 1
    if value < 0:
        buffer[15] |= 0x80
    return bytes(buffer)


def _update_table_metadata_ranges(self, table_id, num_rows, num_cols):
    """Stand-in for numbers_parser.model.NumbersModel.update_table_metadata_ranges (4.23.2): the same code,
    except that each UUID's position in the sorted list comes from a dict instead of list.index. With
    list.index, saving a table is quadratic in its rows (about 45 s for the 24,313-row Records sheet)."""
    table_model = self.table_model(table_id)

    def _positions(sorted_uuids):
        pos = {}
        for i, u in enumerate(sorted_uuids):
            pos.setdefault(u, i)            # the first equal UUID, as list.index finds it
        return pos

    def _update_map(uid_map_ref):
        if not uid_map_ref or uid_map_ref.identifier == 0:
            return
        uid_map = self.get_object(uid_map_ref.identifier, TSTArchives.ColumnRowUIDMapArchive)

        col_uuids = [NumbersUUID(uid_map.sorted_column_uids[i]) for i in uid_map.column_uid_for_index]
        row_uuids = [NumbersUUID(uid_map.sorted_row_uids[i]) for i in uid_map.row_uid_for_index]

        if num_cols > len(col_uuids):
            col_uuids.extend([NumbersUUID() for _ in range(num_cols - len(col_uuids))])

        if num_rows > len(row_uuids):
            row_uuids.extend([NumbersUUID() for _ in range(num_rows - len(row_uuids))])

        sorted_col_uuids = sorted(col_uuids, key=lambda x: x.int)
        sorted_row_uuids = sorted(row_uuids, key=lambda x: x.int)

        uid_map.sorted_column_uids.clear()
        for u in sorted_col_uuids:
            uid_map.sorted_column_uids.append(u.protobuf2)

        uid_map.column_uid_for_index.clear()
        uid_map.column_index_for_uid.clear()
        for _ in sorted_col_uuids:
            uid_map.column_index_for_uid.append(0)
        col_pos = _positions(sorted_col_uuids)
        for col_idx, u in enumerate(col_uuids):
            sorted_idx = col_pos[u]
            uid_map.column_uid_for_index.append(sorted_idx)
            uid_map.column_index_for_uid[sorted_idx] = col_idx

        uid_map.sorted_row_uids.clear()
        for u in sorted_row_uuids:
            uid_map.sorted_row_uids.append(u.protobuf2)

        uid_map.row_uid_for_index.clear()
        uid_map.row_index_for_uid.clear()
        for _ in sorted_row_uuids:
            uid_map.row_index_for_uid.append(0)
        row_pos = _positions(sorted_row_uuids)
        for row_idx, u in enumerate(row_uuids):
            sorted_idx = row_pos[u]
            uid_map.row_uid_for_index.append(sorted_idx)
            uid_map.row_index_for_uid[sorted_idx] = row_idx

    _update_map(table_model.base_column_row_uids)

    table_info = self.table_info(table_id=table_id)
    table_info_id = self.table_info_id(table_id)
    _update_map(table_info.view_column_row_uids)

    calc_engine = self.calc_engine()
    for dep_ref in calc_engine.dependency_tracker.formula_owner_dependencies:
        dep_archive = self.get_object(dep_ref.identifier, TSCEArchives.FormulaOwnerDependenciesArchive)
        if dep_archive.owner_kind == OwnerKind.TABLE_MODEL and dep_archive.formula_owner.identifier == table_info_id:
            for field in ["spanning_column_dependencies", "spanning_row_dependencies"]:
                spanning = getattr(dep_archive, field)
                spanning.total_range_for_table.bottom_right_row = num_rows - 1
                spanning.total_range_for_table.bottom_right_column = num_cols - 1
                spanning.body_range_for_table.bottom_right_row = num_rows - 1
                spanning.body_range_for_table.bottom_right_column = num_cols - 1


def _recalculate_row_headers(self, table_id, data):
    """Stand-in for numbers_parser.model.NumbersModel.recalculate_row_headers (4.23.2): the same code, except
    that the current row heights are read in one pass. The original calls row_height() for every row, which
    rebuilds the map of all row headers each time (quadratic in the rows)."""
    table_model = self.table_model(table_id)
    base_data_store = table_model.base_data_store
    buckets = self.get_object(base_data_store.rowHeaders.buckets[0].identifier, TSTArchives.HeaderStorageBucket)

    # row_height(table_id, row) without a height: a height set through the API, else the stored size (if not
    # 0), else the table's default row height
    explicit = self._row_heights.get(table_id, {})
    bucket_map = {x.index: x for x in buckets.headers}
    current_row_heights = {}
    for row in range(self.number_of_rows(table_id)):
        if row in explicit:
            current_row_heights[row] = explicit[row]
        elif row in bucket_map and bucket_map[row].size != 0.0:
            current_row_heights[row] = round(bucket_map[row].size)
        else:
            current_row_heights[row] = round(table_model.default_row_height)

    buckets.headers.clear()

    for row, cells in enumerate(data):
        num_cols = len(data) - sum(isinstance(x, MergedCell) for x in cells)
        height = current_row_heights[row]
        header = TSTArchives.HeaderStorageBucket.Header(
            index=row,
            numberOfCells=num_cols,
            size=height,
            hidingState=0,
        )
        buckets.headers.append(header)


# NumbersModel methods replaced while a document is written
MODEL_STAND_INS = {
    "update_table_metadata_ranges": _update_table_metadata_ranges,
    "recalculate_row_headers": _recalculate_row_headers,
}


def _unrounded(value, sigfigs=None, warn=None):
    """Stand-in for numbers_parser.cell.sigfig (sigfig.round), which Cell._from_value calls only to round a copy
    of a float to 15 significant digits and warn when that changes it (cell.py:978-986). The copy is thrown away:
    Table.write calls _update_value next (document.py:1312), which puts the original value back (cell.py:1337-1342),
    and that is what's stored. sigfig.round(warn=False) also runs warnings.filterwarnings("ignore") and then
    warnings.resetwarnings() (sigfig/sigfig.py:254-260, 556-557), which clears every warnings filter of the
    process, so a filter can't silence that warning. Returning the value unchanged skips both."""
    return value


# ------------------------------------------------------------------ deterministic numbers-parser
@contextmanager
def _patched():
    """While building and saving one document: exact decimals, no 15-digit rounding of a throw-away copy (see
    _unrounded), counter-based UUIDs (restarted here, so every document gets the same sequence whatever was
    written before) and the linear-time MODEL_STAND_INS. Everything is restored on exit, also when the build
    fails."""
    counter = itertools.count()

    def uuid1(node=None, clock_seq=None):
        return uuid.uuid5(UUID_NAMESPACE, str(next(counter)))

    model = np_model.NumbersModel
    saved = (np_uuid.uuid1, np_cell._pack_decimal128, np_cell.sigfig,
             {name: getattr(model, name) for name in MODEL_STAND_INS})
    np_uuid.uuid1, np_cell._pack_decimal128, np_cell.sigfig = uuid1, _pack_decimal128, _unrounded
    for name, method in MODEL_STAND_INS.items():
        setattr(model, name, method)
    try:
        yield
    finally:
        np_uuid.uuid1, np_cell._pack_decimal128, np_cell.sigfig = saved[:3]
        for name, method in saved[3].items():
            setattr(model, name, method)


def _rewrite_zip(src, dst):
    """Copy a saved document entry by entry, in order, with a fixed date, permissions and no compression
    (numbers-parser stores entries uncompressed too)."""
    with ZipFile(src) as zin, ZipFile(dst, "w") as zout:
        for info in zin.infolist():
            zi = ZipInfo(info.filename, date_time=ZIP_DATE)
            zi.compress_type = ZIP_STORED
            zi.create_system = 3
            zi.external_attr = ZIP_MODE
            zout.writestr(zi, zin.read(info))


# ------------------------------------------------------------------ tables
def width_points(w):
    """Column width in points from the stored xlsx character width (ECMA-376 pixel formula, 96 dpi)."""
    px = math.trunc(((256 * w + math.trunc(128 / MDW)) / 256) * MDW)
    return px * 0.75


def _size(sheet):
    rows = max([sheet.n_rows, 1] + [r + 1 for r, _ in sheet.cells])
    cols = max([sheet.n_cols, 1] + [c + 1 for _, c in sheet.cells])
    return rows, cols


def _check_sheet(sheet, seen):
    n = sheet.name
    if not isinstance(n, str) or not n:
        raise ValueError(f"sheet name {n!r} is empty")
    if n.lower() in seen:
        raise ValueError(f"duplicate sheet name {n!r}")
    seen.add(n.lower())
    rows, cols = _size(sheet)
    if rows > MAX_ROW_COUNT or cols > MAX_COL_COUNT:
        raise ValueError(f"{n}: {rows} x {cols} cells, Numbers allows {MAX_ROW_COUNT} x {MAX_COL_COUNT}")
    if min([0] + [i for rc in sheet.cells for i in rc]) < 0:
        raise ValueError(f"{n}: negative cell index")
    hr, hc = sheet.freeze or (0, 0)
    if not (0 <= hr <= min(rows, MAX_HEADER_COUNT) and 0 <= hc <= min(cols, MAX_HEADER_COUNT)):
        raise ValueError(f"{n}: {hr} frozen rows and {hc} frozen columns can't be Numbers header rows/columns "
                         f"(at most {MAX_HEADER_COUNT} of each)")
    return rows, cols, hr, hc


def _format(cell, where):
    if cell.number_format not in NUMBER_FORMATS:
        raise ValueError(f"{where}: number format {cell.number_format!r} has no Numbers mapping")
    fmt = NUMBER_FORMATS[cell.number_format]
    if fmt is not None and fmt[0] != _kind(cell.value):
        raise ValueError(f"{where}: number format {cell.number_format!r} on {cell.value!r}")
    return fmt


def _style(cell, styles, where, in_header):
    """The Style for a cell, or None to leave it in the table's default style. A plain cell in a header row
    or column gets an explicit plain style too: Numbers' default header style is bold."""
    key = (cell.bold, cell.fill_rgb, cell.wrap, cell.valign)
    if key == _PLAIN and not in_header:
        return None
    if key not in styles:
        if cell.valign is not None and cell.valign not in _VALIGN:
            raise ValueError(f"{where}: vertical alignment {cell.valign!r} has no Numbers mapping")
        kw = {"bold": cell.bold, "text_wrap": cell.wrap}
        if cell.fill_rgb is not None:
            kw["bg_color"] = RGB(*bytes.fromhex(cell.fill_rgb))
        if cell.valign is not None:
            kw["alignment"] = Alignment("auto", _VALIGN[cell.valign])
        # an explicit name: numbers-parser 4.23.2 names a nameless Style after the last "Custom Style N" it
        # finds rather than the highest, so after a second sheet two styles can share a name, and the cells of
        # the one that loses its name keep no text style (bold goes missing)
        styles[key] = Style(name=f"Workbook Style {len(styles) + 1}", **kw)
    return styles[key]


def _fill(table, sheet, cols, styles, hr, hc):
    for c, w in sorted(sheet.col_widths.items()):
        if c < cols:
            table.col_width(c, round(width_points(w)))     # whole points, as the API takes them
    for (r, c), cell in sorted(sheet.cells.items()):
        where = f"{sheet.name}!R{r + 1}C{c + 1}"
        fmt = _format(cell, where)
        table.write(r, c, _cell_value(cell.value, where), style=_style(cell, styles, where, r < hr or c < hc))
        if fmt is not None:
            table.set_cell_formatting(r, c, fmt[1], **fmt[2])


def _build(model):
    if not model.sheets:
        raise ValueError("a workbook without sheets")
    doc, seen, styles = None, set(), {}
    for sh in model.sheets:
        rows, cols, hr, hc = _check_sheet(sh, seen)
        if doc is None:
            doc = Document(sheet_name=sh.name, table_name=sh.name, num_header_rows=hr, num_header_cols=hc,
                           num_rows=rows, num_cols=cols)
        else:
            doc.add_sheet(sh.name, sh.name, rows, cols)
        table = doc.sheets[-1].tables[0]
        table.num_header_rows, table.num_header_cols = hr, hc
        _fill(table, sh, cols, styles, hr, hc)
    return doc


def write_numbers(model, out_path):
    """Write the model as a .numbers document. Raises if anything can't be stored as described in the module
    docstring; out_path is only replaced once the whole document is written."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, raw = tempfile.mkstemp(dir=out_path.parent, prefix=f".{out_path.stem}.", suffix=".numbers")
    os.close(fd)
    raw = Path(raw)
    tmp = raw.with_suffix(".tmp")
    try:
        with _patched():
            _build(model).save(raw)
        _rewrite_zip(raw, tmp)
        os.replace(tmp, out_path)
    finally:
        raw.unlink(missing_ok=True)
        tmp.unlink(missing_ok=True)
