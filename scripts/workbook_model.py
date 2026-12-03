"""Read a finished .xlsx workbook into a plain model that the other-format writers convert from.

The model keeps what those writers need and nothing else: document properties, and per sheet its size,
non-empty cells (value, formula, number format, bold, solid fill, wrap, vertical alignment), column widths,
frozen panes and the autofilter range.

Cell values:
  - formula cells carry the cached value the workbook was saved with, plus the A1 formula text;
  - text has the workbook escapes decoded (_x000D_ becomes a carriage return), see sheets.unescape_text;
  - numbers are int or float as stored, booleans are bool;
  - date-times are naive datetimes as stored (openpyxl rounds them to the millisecond);
  - durations (cells with an [h]:mm:ss or [m]:ss format) are timedeltas (rounded to the microsecond);
  - empty cells are absent from Sheet.cells, never 0 or "".
Anything else (dates without a time, times of day, error values, array formulas, theme fill colours,
split panes that are not frozen, a missing creation date) raises, so a writer never silently drops or
invents something.
"""
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from datetime import datetime, timedelta

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

from sheets import unescape_text


@dataclass(frozen=True)
class Cell:
    value: object               # str | int | float | bool | datetime | timedelta (cached value for formulas)
    formula: str | None         # A1 formula text with the leading "=", or None
    number_format: str          # Excel number format string ("General", "0.00", "[h]:mm:ss", ...)
    bold: bool
    fill_rgb: str | None        # solid fill colour as "RRGGBB", or None
    wrap: bool
    valign: str | None          # "top", "center", "bottom" ... as stored, or None for the default


@dataclass
class Sheet:
    name: str
    n_rows: int
    n_cols: int
    cells: dict                 # {(row0, col0): Cell}, non-empty cells only
    col_widths: dict            # {col0: width}, in the workbook's stored character units (cell padding included)
    freeze: tuple | None        # (frozen rows, frozen columns), or None
    autofilter: tuple | None    # (row0, col0, row1, col1) inclusive, or None


@dataclass
class Workbook:
    title: str | None
    comments: str | None        # the attribution ("Comments" / description document property)
    created: datetime | None    # the fixed creation date-time (midnight of the retrieval date)
    sheets: list


_VALUE_TYPES = (str, bool, int, float, datetime, timedelta)


def _value(v, where):
    if type(v) not in _VALUE_TYPES:     # exact types: date and time are subclasses we don't model
        raise TypeError(f"{where}: unsupported cell value {v!r} ({type(v).__name__})")
    if isinstance(v, str):
        return unescape_text(v)
    return v


def _fill(c, where):
    f = c.fill
    if f is None or f.fill_type is None:
        return None
    if f.fill_type != "solid":
        raise ValueError(f"{where}: unsupported fill type {f.fill_type!r}")
    col = f.fgColor
    if col is None or col.type != "rgb" or not isinstance(col.rgb, str) or len(col.rgb) not in (6, 8):
        raise ValueError(f"{where}: fill colour is not a plain RGB value ({col!r})")
    return col.rgb[-6:].upper()


def _freeze(ws):
    pane = ws.sheet_view.pane
    if pane is None:
        return None
    if pane.state != "frozen":
        raise ValueError(f"{ws.title}: pane state {pane.state!r} is not frozen")
    rows, cols = int(pane.ySplit or 0), int(pane.xSplit or 0)
    return (rows, cols) if rows or cols else None


def _col_widths(ws):
    widths = {}
    for dim in ws.column_dimensions.values():
        if dim.width is None or dim.min is None:
            continue
        for c in range(dim.min, (dim.max or dim.min) + 1):
            widths[c - 1] = float(dim.width)
    return widths


_CORE_REL = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
_PKG_RELS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_DCTERMS_CREATED = "{http://purl.org/dc/terms/}created"


def _require_created(path):
    """openpyxl fills a missing dcterms:created with the current time, so check the file itself has one."""
    with zipfile.ZipFile(path) as z:
        rels = ET.fromstring(z.read("_rels/.rels"))
        targets = [r.get("Target") for r in rels.iter(f"{_PKG_RELS}Relationship") if r.get("Type") == _CORE_REL]
        if not targets:
            raise ValueError(f"{path}: no core document properties, so no creation date")
        core = ET.fromstring(z.read(posixpath.normpath(targets[0].lstrip("/"))))
    el = core.find(_DCTERMS_CREATED)
    if el is None or not (el.text or "").strip():
        raise ValueError(f"{path}: the document properties have no creation date (dcterms:created)")


def read_workbook(path):
    """Read a finished .xlsx into a Workbook. Opens it twice: once for formulas and styles, once (read-only)
    for the cached values."""
    _require_created(path)
    wf = load_workbook(path)
    wv = load_workbook(path, data_only=True, read_only=True)
    try:
        sheets = []
        for ws in wf.worksheets:
            cached = {}
            for row in wv[ws.title].iter_rows():
                for c in row:
                    if c.value is None:
                        continue
                    if c.data_type == "e":      # an error literal, or a formula whose cached result is an error
                        raise ValueError(f"{path}: {ws.title}!{c.coordinate}: error value {c.value!r}")
                    cached[(c.row - 1, c.column - 1)] = c.value
            cells = {}
            for row in ws.iter_rows():
                for c in row:
                    if c.value is None:
                        continue
                    key = (c.row - 1, c.column - 1)
                    where = f"{path}: {ws.title}!{c.coordinate}"
                    if c.data_type == "e":
                        raise ValueError(f"{where}: error value {c.value!r}")
                    if c.data_type == "f":
                        if not isinstance(c.value, str) or not c.value.startswith("="):
                            raise TypeError(f"{where}: unsupported formula {c.value!r}")
                        if key not in cached:
                            raise ValueError(f"{where}: formula {c.value} has no cached value")
                        formula, value = c.value, _value(cached[key], where)
                    else:
                        formula, value = None, _value(c.value, where)
                        if cached.get(key) != c.value:
                            raise ValueError(f"{where}: value {c.value!r} differs from the cached {cached.get(key)!r}")
                    cells[key] = Cell(value=value, formula=formula, number_format=c.number_format or "General",
                                      bold=bool(c.font.b), fill_rgb=_fill(c, where),
                                      wrap=bool(c.alignment.wrap_text), valign=c.alignment.vertical)
            missing = set(cached) - set(cells)
            if missing:
                raise ValueError(f"{path}: {ws.title}: cached values without a cell at {sorted(missing)[:5]}")
            af = None
            if ws.auto_filter.ref:
                c0, r0, c1, r1 = range_boundaries(ws.auto_filter.ref)
                af = (r0 - 1, c0 - 1, r1 - 1, c1 - 1)
            sheets.append(Sheet(name=ws.title, n_rows=ws.max_row, n_cols=ws.max_column, cells=cells,
                                col_widths=_col_widths(ws), freeze=_freeze(ws), autofilter=af))
        p = wf.properties
        return Workbook(title=p.title, comments=p.description, created=p.created, sheets=sheets)
    finally:
        wv.close()
