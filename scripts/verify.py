"""Check the outputs. Exits non-zero if any check fails.

    python scripts/verify.py
"""
import csv
import io
import json
import logging
import os
import re
import struct
import sys
import tempfile
import urllib.parse
import warnings
import xml.etree.ElementTree as ET
import zipfile
import zlib
from datetime import datetime, timedelta
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import msoffcrypto  # noqa: E402
from numbers_parser import (  # noqa: E402
    BoolCell, DateCell, Document, DurationCell, EmptyCell, NumberCell, RichTextCell, TextCell)
from numbers_parser.constants import DECIMAL128_BIAS  # noqa: E402
import olefile  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from PIL import Image  # noqa: E402
import pillow_heif  # noqa: E402
from pypdf import PasswordType, PdfReader  # noqa: E402
import snappy  # noqa: E402
import xlrd  # noqa: E402

from common import IMAGE_FORMATS, ROOT, ordinal  # noqa: E402
import sheets  # noqa: E402

pillow_heif.register_heif_opener()
# Words that must not appear in any file, stored hex-encoded so this script doesn't contain them.
BLOCKED = [bytes.fromhex(h) for h in ("6b69636f6465", "6b697a656e", "73686565746a73", "6b656567616e")]
FORBID = re.compile(b"(?i)" + b"|".join(BLOCKED))
SKIP_DIRS = {".git", ".venv", ".cache", "node_modules", "__pycache__"}
NEG = ROOT / "negative"
NEG_EXTRA = {"manifest.json", ".gitattributes", ".DS_Store"}   # files in negative/ that aren't fixtures
failures = []
logging.getLogger("pypdf").setLevel(logging.CRITICAL)   # the broken PDFs make pypdf log repair warnings


def check(ok, what):
    if not ok:
        failures.append(what)
    return ok


def attribution(kind):
    cache = ROOT / ".cache"
    name = "periodic_table.json" if kind == "periodic-table" else "fit_activities.json"
    p = cache / name
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))["license"]["attribution"]
    return "licensed under CC BY 4.0"


datasets = sorted(p.stem for p in (ROOT / "xlsx").glob("*.xlsx"))

# 1. CSV row and column counts against the sheets; formula cells have cached values
csv_files = mism = formulas = no_cache = 0
books = {}      # {dataset: sheets.read_book of its xlsx}, reused in section 1b
for did in datasets:
    xp = ROOT / "xlsx" / f"{did}.xlsx"
    book = books[did] = sheets.read_book(xp)
    for name, rows in book.items():
        p = ROOT / "csv" / did / f"{sheets.slug(name)}.csv"
        with open(p, encoding="utf-8", newline="") as fh:
            crow = list(csv.reader(fh))
        csv_files += 1
        ok = len(crow) == len(rows) and {len(r) for r in crow} == {len(rows[0])}
        if not check(ok, f"CSV {did}/{p.name}: {len(crow)} rows vs sheet {len(rows)}"):
            mism += 1
    with zipfile.ZipFile(xp) as z:
        for n in z.namelist():
            if n.startswith("xl/worksheets/sheet"):
                xml = z.read(n).decode("utf-8")
                for m in re.finditer(r"<c [^>]*>(<f>.*?</f>)(<v>.*?</v>)?</c>", xml):
                    formulas += 1
                    if not m.group(2):
                        no_cache += 1
check(no_cache == 0, f"{no_cache} formula cells without a cached value")
print(f"CSV: {csv_files} files checked against their sheets, {mism} row/column mismatches")
print(f"Formulas: {formulas} formula cells, {no_cache} without a cached value")

# 1b. the .xls, .xml and .numbers copies of each workbook: the xlsx's sheets in order, every cell's value (compared as
#     its CSV text, sheets.cell_texts), formula cells, and the attribution. The text each format's reader sees is kept
#     for the blocked-word scan in section 8, since the .xls may store text as UTF-16, the .xml may escape characters
#     as character references, and the .numbers holds snappy-compressed protobufs that a byte scan can't read reliably.
COPIES = {"xls": ".xls", "xml": ".xml", "numbers": ".numbers"}
SS = "{urn:schemas-microsoft-com:office:spreadsheet}"
OFFICE = "{urn:schemas-microsoft-com:office:office}"
copy_text = {}      # {relative path: [bytes]}


def is_duration(fmt):
    """Durations are the cells with an [h]:mm:ss or [m]:ss format (see workbook_model.py)."""
    return fmt.lower().startswith(("[h", "[m"))


def from_serial(s, fmt):
    """A date-time (rounded to the millisecond, as openpyxl reads the xlsx) or a duration from an Excel serial."""
    if is_duration(fmt):
        return timedelta(microseconds=round(s * 86400e6))
    return sheets.EPOCH + timedelta(milliseconds=round(s * 86400000))


def copy_csv_text(v, fmt):
    """CSV text of a value read from a copy. Text is already decoded, so it isn't unescaped again."""
    return v if isinstance(v, str) else sheets.cell_texts(v, fmt)[1]


def xlsx_formulas_and_formats(path):
    """({sheet: {(row, col): formula text}}, {sheet: {(row, col): number format}}) for the non-empty cells, read
    from the xlsx itself (independently of workbook_model)."""
    wb = load_workbook(path, read_only=True)
    formulas, fmts = {}, {}
    for ws in wb.worksheets:
        fm = formulas[ws.title] = {}
        nf = fmts[ws.title] = {}
        for row in ws.iter_rows():
            for c in row:
                if getattr(c, "value", None) is None:
                    continue
                nf[(c.row - 1, c.column - 1)] = c.number_format
                if c.data_type == "f":
                    fm[(c.row - 1, c.column - 1)] = c.value
    wb.close()
    return formulas, fmts


def xls_book(path):
    """(sheet names, {sheet: {(row, col): csv text}}, text blobs) read with xlrd."""
    bk = xlrd.open_workbook(str(path), formatting_info=True)
    cells = {}
    blobs = [n.encode() for n in bk.sheet_names()] + [(f.format_str or "").encode() for f in bk.format_map.values()]
    for sh in bk.sheets():
        got = cells[sh.name] = {}
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                t, v = sh.cell_type(r, c), sh.cell_value(r, c)
                if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    continue
                fmt = bk.format_map[bk.xf_list[sh.cell_xf_index(r, c)].format_key].format_str or "General"
                if t == xlrd.XL_CELL_TEXT:
                    blobs.append(v.encode())
                elif t == xlrd.XL_CELL_DATE:
                    v = from_serial(v, fmt)
                elif t == xlrd.XL_CELL_BOOLEAN:
                    v = bool(v)
                elif t != xlrd.XL_CELL_NUMBER:
                    v = f"(error cell {v!r})"
                got[(r, c)] = copy_csv_text(v, fmt)
    bk.release_resources()
    return bk.sheet_names(), cells, blobs


def biff_formulas(path):
    """[{(row, col): (8 cached-result bytes, formula token length)}] per worksheet, from the FORMULA (0x0006)
    records of the BIFF stream (xlrd reads their cached results but not whether a cell is a formula)."""
    with olefile.OleFileIO(str(path)) as ole:
        data = ole.openstream("Workbook").read()
    pos, out = 0, []
    while pos + 4 <= len(data):
        rid, ln = struct.unpack_from("<HH", data, pos)
        body = data[pos + 4:pos + 4 + ln]
        pos += 4 + ln
        if rid == 0x0809 and struct.unpack_from("<H", body, 2)[0] == 0x0010:   # BOF of a worksheet
            out.append({})
        elif rid == 0x0006:
            row, col = struct.unpack_from("<2H", body, 0)
            out[-1][(row, col)] = (body[6:14], struct.unpack_from("<H", body, 20)[0])
    return out


def biff_cached(result):
    """A FORMULA record's result: a number, or (0xFFFF in bytes 6-7) a string or boolean whose type is byte 0.
    An error (2) or empty (3) result counts as no cached value."""
    return result[6:8] != b"\xff\xff" or result[0] in (0, 1)


def xml_book(path):
    """(sheet names, {sheet: {(row, col): csv text}}, {sheet: {(row, col): has a cached value}} for formula cells,
    document properties, text blobs) read with xml.etree."""
    root = ET.parse(path).getroot()
    fmts = {}
    for st in root.find(f"{SS}Styles"):
        nf = st.find(f"{SS}NumberFormat")
        fmts[st.get(f"{SS}ID")] = nf.get(f"{SS}Format") if nf is not None else "General"
    names, cells, forms = [], {}, {}
    for ws in root.findall(f"{SS}Worksheet"):
        name = ws.get(f"{SS}Name")
        names.append(name)
        got, fm = cells.setdefault(name, {}), forms.setdefault(name, {})
        r = -1
        for row in ws.find(f"{SS}Table").findall(f"{SS}Row"):
            r = int(row.get(f"{SS}Index")) - 1 if row.get(f"{SS}Index") else r + 1
            c = -1
            for cell in row.findall(f"{SS}Cell"):
                c = int(cell.get(f"{SS}Index")) - 1 if cell.get(f"{SS}Index") else c + 1
                data = cell.find(f"{SS}Data")
                if cell.get(f"{SS}Formula") is not None:
                    fm[(r, c)] = data is not None and data.get(f"{SS}Type") is not None
                if data is None:
                    continue
                fmt, kind = fmts.get(cell.get(f"{SS}StyleID"), "General"), data.get(f"{SS}Type")
                text = "".join(data.itertext())
                if kind == "String":
                    v = text
                elif kind == "Boolean":
                    v = text == "1"
                elif kind == "DateTime":
                    v = datetime.strptime(text, "%Y-%m-%dT%H:%M:%S.%f")
                elif kind == "Number":
                    v = int(text) if re.fullmatch(r"-?\d+", text) else float(text)
                    v = from_serial(v, fmt) if is_duration(fmt) else v
                else:
                    v = f"(data type {kind!r})"
                got[(r, c)] = copy_csv_text(v, fmt)
    props = root.find(f"{OFFICE}DocumentProperties")
    props = {} if props is None else {ch.tag.split("}")[1]: ch.text or "" for ch in props}
    blobs = [t.encode() for el in root.iter() for t in [el.text, el.tail, *el.attrib.values()] if t and t.strip()]
    return names, cells, forms, props, blobs


def stored_decimal(cell):
    """The exact decimal a Numbers number cell stores (cell storage v5: flags at bytes 8-11, then a decimal128 when
    flag 0x1 is set). numbers-parser's Cell.value converts it to a float inexactly, so read it from the buffer."""
    b = cell._buffer
    if not struct.unpack_from("<i", b, 8)[0] & 1:
        return None
    b = b[12:28]
    exp = (((b[15] & 0x7F) << 7) | (b[14] >> 1)) - DECIMAL128_BIAS
    d = Decimal(int.from_bytes(b[:14], "little") | ((b[14] & 1) << 112)).scaleb(exp)
    return -d if b[15] & 0x80 else d


def decimal_value(d):
    """The int or float a stored decimal denotes: an int when it is whole (below 1e21, where the two CSV texts
    agree), else the double whose shortest form it is. Anything else is reported as the decimal itself."""
    if d is None:
        return "(number cell without a decimal)"
    if d == d.to_integral_value() and abs(d) < Decimal("1e21"):
        return int(d)
    f = float(d)
    return f if Decimal(repr(f)) == d else f"(decimal {d})"


def numbers_book(path, fmts):
    """(sheet names, {sheet: {(row, col): csv text}}, {sheet: [(row, col) of formula cells]}, {sheet: {(row, col):
    text}}, text blobs) read with numbers_parser. fmts gives the xlsx number format per cell, for the CSV text of
    date-times and durations."""
    doc = Document(path)
    names, cells, forms, texts = [], {}, {}, {}
    blobs = [k.encode() for k in list(doc.styles) + list(doc.custom_formats)]
    for s in doc.sheets:
        names.append(s.name)
        blobs.append(s.name.encode())
        got, fm, tx = cells.setdefault(s.name, {}), forms.setdefault(s.name, []), texts.setdefault(s.name, {})
        if not check(len(s.tables) == 1, f"{path.name}: sheet {s.name!r} has {len(s.tables)} tables, not 1"):
            continue
        table = s.tables[0]
        blobs.append(table.name.encode())
        fmt = fmts.get(s.name, {})
        for r, row in enumerate(table.iter_rows()):
            for c, cell in enumerate(row):
                if cell.is_formula:
                    fm.append((r, c))
                if isinstance(cell, EmptyCell):
                    continue
                if isinstance(cell, (TextCell, RichTextCell)):
                    v = tx[(r, c)] = cell.value
                    blobs.append(v.encode())
                elif isinstance(cell, NumberCell):
                    v = decimal_value(stored_decimal(cell))
                elif isinstance(cell, (BoolCell, DateCell, DurationCell)):
                    v = cell.value
                else:
                    v = f"({type(cell).__name__})"
                got[(r, c)] = copy_csv_text(v, fmt.get((r, c), "General"))
    return names, cells, forms, texts, blobs


def rc_name(rc):
    return f"R{rc[0] + 1}C{rc[1] + 1}"


def compare(book, names, cells, where):
    """Mismatching cells of a copy against the xlsx's CSV text (the whole sheet grid, and anything outside it)."""
    bad = []
    if not check(names == list(book), f"{where}: sheets {names} differ from the xlsx's {list(book)}"):
        bad.append(f"{where}: sheet names or order")
    for name, rows in book.items():
        got = cells.get(name, {})
        grid = {(r, c) for r in range(len(rows)) for c in range(len(rows[0]) if rows else 0)}
        for rc in sorted(grid | set(got)):
            want = rows[rc[0]][rc[1]][1] if rc in grid else ""
            if got.get(rc, "") != want:
                bad.append(f"{where} {name}!{rc_name(rc)}: {got.get(rc, '')!r} != {want!r}")
    return bad


def tally(sub, rel, book, names, cells, blobs, about_has_attr):
    """Count one copy's cells, value mismatches and About-sheet attribution; keep its text for section 8."""
    st = copy_stats[sub]
    bad = compare(book, names, cells, rel)
    st["files"] += 1
    st["cells"] += sum(len(rows) * (len(rows[0]) if rows else 0) for rows in book.values())
    st["bad"] += len(bad)
    check(not bad, f"{rel}: {len(bad)} cells differ from the xlsx, e.g. {bad[:3]}")
    st["attr"] += check(about_has_attr, f"{rel}: attribution missing from the About sheet")
    copy_text[rel] = blobs


def formula_problems(xlsx, copy, where):
    """Formula cells of the xlsx that aren't formulas in the copy, and formulas only the copy has."""
    return ([f"{where}!{rc_name(rc)} not a formula" for rc in sorted(set(xlsx) - set(copy))] +
            [f"{where}!{rc_name(rc)} a formula in the copy only" for rc in sorted(set(copy) - set(xlsx))])


for sub, ext in COPIES.items():
    want = sorted(f"{did}{ext}" for did in datasets)
    have = sorted(p.name for p in (ROOT / sub).iterdir() if not p.name.startswith(".")) if (ROOT / sub).is_dir() else []
    check(have == want, f"{sub}/ holds {have}, expected {want}")
copy_stats = {sub: dict(files=0, cells=0, bad=0, formulas=0, formula_bad=0, attr=0) for sub in COPIES}
copy_stats["xml"]["props"] = 0
for did in datasets:
    xp, book = ROOT / "xlsx" / f"{did}.xlsx", books[did]
    xf, fmts = xlsx_formulas_and_formats(xp)
    attr = attribution(did)

    rel = f"xls/{did}.xls"
    if (ROOT / rel).is_file():
        names, cells, blobs = xls_book(ROOT / rel)
        tally("xls", rel, book, names, cells, blobs, any(attr in t for t in cells.get("About", {}).values()))
        recs = biff_formulas(ROOT / rel)
        bad_f = []
        for name, got in zip(xf, recs):
            bad_f += formula_problems(xf[name], got, f"{rel} {name}")
            bad_f += [f"{rel} {name}!{rc_name(rc)} without a cached value or formula tokens"
                      for rc, (res, cce) in got.items() if not (biff_cached(res) and cce > 0)]
        copy_stats["xls"]["formulas"] += sum(len(r) for r in recs)
        copy_stats["xls"]["formula_bad"] += len(bad_f)
        check(len(recs) == len(xf), f"{rel}: FORMULA records for {len(recs)} worksheets, the xlsx has {len(xf)} sheets")
        check(not bad_f, f"{rel}: formula problems: {bad_f[:5]}")

    rel = f"xml/{did}.xml"
    if (ROOT / rel).is_file():
        names, cells, forms, props, blobs = xml_book(ROOT / rel)
        tally("xml", rel, book, names, cells, blobs, any(attr in t for t in cells.get("About", {}).values()))
        bad_f = []
        for name in xf:
            got = forms.get(name, {})
            bad_f += formula_problems(xf[name], got, f"{rel} {name}")
            bad_f += [f"{rel} {name}!{rc_name(rc)} without a cached value" for rc, ok in got.items() if not ok]
        copy_stats["xml"]["formulas"] += sum(len(v) for v in forms.values())
        copy_stats["xml"]["formula_bad"] += len(bad_f)
        check(not bad_f, f"{rel}: formula problems: {bad_f[:5]}")
        copy_stats["xml"]["props"] += check(attr in props.get("Description", ""),
                                            f"{rel}: attribution missing from the DocumentProperties Description")

    rel = f"numbers/{did}.numbers"
    if (ROOT / rel).is_file():
        names, cells, forms, texts, blobs = numbers_book(ROOT / rel, fmts)
        tally("numbers", rel, book, names, cells, blobs, any(attr in t for t in texts.get("About", {}).values()))
        formula_texts = {f for v in xf.values() for f in v.values()}
        bad_f = [f"{rel} {name}!{rc_name(rc)} is a formula" for name, v in forms.items() for rc in v]
        bad_f += [f"{rel} {name}!{rc_name(rc)} holds formula text" for name, v in texts.items() for rc, t in v.items()
                  if rc in xf.get(name, {}) or t in formula_texts]
        copy_stats["numbers"]["formulas"] += sum(len(v) for v in xf.values())   # held as values here
        copy_stats["numbers"]["formula_bad"] += len(bad_f)
        check(not bad_f, f"{rel}: formula cells or formula text: {bad_f[:5]}")
for sub, st in copy_stats.items():
    if sub == "numbers":
        formula_note = (f"{st['formulas']} xlsx formula cells held as values, {st['formula_bad']} formulas "
                        "or cells with formula text")
    else:
        formula_note = f"{st['formulas']} formula cells, {st['formula_bad']} formula problems"
    props_note = f", in DocumentProperties {st['props']}/{st['files']}" if "props" in st else ""
    print(f"Copies {sub}/: {st['files']} files, {st['cells']:,} cells compared with the xlsx, {st['bad']} mismatches; "
          f"{formula_note}; attribution on About {st['attr']}/{st['files']}{props_note}")

# 2. text with CR LF survives into the CSVs (FIT session notes)
crlf = 0
for p in sorted((ROOT / "csv").glob("*/session.csv")):
    with open(p, encoding="utf-8", newline="") as fh:
        crlf += sum("\r\n" in c for r in csv.reader(fh) for c in r)
print(f"CR LF: {crlf} session.csv field(s) keep CR LF line breaks")

# 3. century labels use the right ordinal suffix
bad_ord = []
CENT = re.compile(r"\b(\d+)(st|nd|rd|th) century")


def ordinal_check(text, where):
    for m in CENT.finditer(text):
        if ordinal(int(m.group(1))) != m.group(1) + m.group(2):
            bad_ord.append(f"{where}: {m.group(0)}")


for p in sorted((ROOT / "csv").glob("*/*.csv")) + sorted((ROOT / "md").glob("*.md")):
    ordinal_check(p.read_text(encoding="utf-8"), p.relative_to(ROOT))

# 4. PDFs and Markdown carry content and the attribution
for p in sorted((ROOT / "pdf").glob("*.pdf")):
    r = PdfReader(p)
    text = "\n".join(pg.extract_text() or "" for pg in r.pages)
    ordinal_check(text, p.relative_to(ROOT))
    attr = attribution(p.stem)
    has = re.sub(r"\s+", "", attr) in re.sub(r"\s+", "", text)
    check(has and len(text) > 1000, f"PDF {p.name}: text or attribution missing")
    meta = {k: str(v) for k, v in (r.metadata or {}).items()}
    print(f"PDF {p.name}: {len(r.pages)} pages, {len(text):,} chars, attribution {has}, "
          f"title {meta.get('/Title')!r}, author {meta.get('/Author')!r}, producer {meta.get('/Producer')!r}")
for p in sorted((ROOT / "md").glob("*.md")):
    t = p.read_text(encoding="utf-8")
    check(attribution(p.stem) in t, f"MD {p.name}: attribution missing")
print(f"Markdown: {len(list((ROOT / 'md').glob('*.md')))} files, attribution present in all: "
      f"{not any(f.startswith('MD') for f in failures)}")
check(not bad_ord, f"wrong century ordinals: {bad_ord}")
print(f"Century labels: {len(bad_ord)} wrong ordinal suffix(es)")

# 5. every image opens; attribution in metadata where the format has metadata; animations
#    (only the image folders: the deliberately broken images under negative/ are checked in section 7)
img_count, anim = 0, []
for folder in IMAGE_FORMATS:
    d = ROOT / folder
    if not d.exists():
        check(False, f"missing folder {folder}/")
        continue
    files = sorted(f for f in d.iterdir() if not f.name.startswith("."))
    with_meta = 0
    for f in files:
        img_count += 1
        data = f.read_bytes()
        if folder == "svg":
            root = ET.fromstring(data)
            check(root.tag.endswith("svg"), f"{f.name}: not an SVG")
            meta = " ".join("".join(e.itertext()) for e in root.iter("{http://purl.org/dc/elements/1.1/}rights"))
            with_meta += "CC BY 4.0" in meta
            continue
        im = Image.open(f)
        im.load()
        frames = getattr(im, "n_frames", 1)
        blob = data.decode("latin-1")
        with_meta += "CC BY 4.0" in blob or "CC BY 4.0" in " ".join(str(v) for v in im.info.values())
        if frames > 1:
            anim.append(f"{folder}/{f.name}: {frames} frames, {len(data):,} bytes")
            check(len(data) < 5 * 1024 * 1024, f"{f.name}: animation over 5 MB")
    if folder != "bmp":
        check(with_meta == len(files), f"{folder}/: attribution metadata in {with_meta}/{len(files)}")
    print(f"Images {folder}/: {len(files)} files open, attribution in metadata {with_meta}/{len(files)}")
for a in anim:
    print(f"  animated {a}")

# 6. every link and image path in README.md resolves to a file
readme_text = (ROOT / "README.md").read_text(encoding="utf-8")
targets = re.findall(r"\]\(([^)\s]+)\)", readme_text) + re.findall(r'(?:src|href)="([^"]+)"', readme_text)
local = [t for t in targets if not t.startswith(("http://", "https://", "#", "mailto:"))]
broken = sorted({t for t in local if not (ROOT / urllib.parse.unquote(t)).is_file()})
anchors = [t for t in targets if t.startswith("#")]
heads = {re.sub(r"[^\w\- ]", "", h.lower()).replace(" ", "-") for h in re.findall(r"^#+ (.+)$", readme_text, re.M)}
bad_anchor = sorted({t for t in anchors if t[1:] not in heads})
check(not broken and not bad_anchor, f"README links that don't resolve: {broken + bad_anchor}")
print(f"README links: {len(local)} file links/images and {len(anchors)} anchors checked, broken: {broken + bad_anchor or 'none'}")


# 7. negative/: every file is in the manifest and vice versa, each is broken the way its entry says, sizes bounded
CATEGORIES = {"corrupt", "truncated", "wrong-type", "encoding", "structure", "resource-limit", "security", "naming",
              "edge-valid"}
MAGIC = {".png": [b"\x89PNG\r\n\x1a\n"], ".jpg": [b"\xff\xd8\xff"], ".gif": [b"GIF87a", b"GIF89a"], ".pdf": [b"%PDF-"],
         ".xlsx": [b"PK\x03\x04"], ".zip": [b"PK\x03\x04", b"PK\x05\x06"], ".tiff": [b"II*\x00", b"MM\x00*"],
         ".bmp": [b"BM"], ".svg": [b"<?xml", b"<svg"], ".xls": [b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"],
         ".xml": [b"<?xml"], ".numbers": [b"PK\x03\x04"]}
BINARY = [m for ms in MAGIC.values() for m in ms if m not in (b"<?xml", b"<svg")] + [b"\xd0\xcf\x11\xe0"]


def type_matches_extension(name, data):
    ext = os.path.splitext(name)[1].lower()
    if ext == ".webp":
        return data[:4] == b"RIFF" and data[8:12] == b"WEBP"
    if ext in (".heic", ".avif"):
        return data[4:8] == b"ftyp" and data[8:12] in ((b"heic", b"heix", b"mif1") if ext == ".heic" else (b"avif", b"avis"))
    if ext in MAGIC:
        return any(data.startswith(m) for m in MAGIC[ext])
    return b"\x00" not in data[:4096] and not any(data.startswith(m) for m in BINARY)   # text formats


def fails(fn):
    """True if fn raises: the reader under test rejects the file (any exception, but never a hang)."""
    try:
        fn()
    except Exception:
        return True
    return False


def open_numbers(data):
    with tempfile.TemporaryDirectory() as d:
        f = Path(d) / "x.numbers"
        f.write_bytes(data)
        return Document(f)


def ole_fat_loop(data):
    """True if a sector's FAT entry points at itself (read from the header's DIFAT, so no reader has to follow it)."""
    shift, = struct.unpack("<H", data[30:32])
    n_fat, = struct.unpack("<I", data[44:48])
    fat = []
    for i in range(min(n_fat, 109)):
        at = (struct.unpack("<I", data[76 + 4 * i:80 + 4 * i])[0] + 1) << shift
        fat += struct.unpack(f"<{(1 << shift) // 4}I", data[at:at + (1 << shift)])
    return any(nxt == s for s, nxt in enumerate(fat))


def iwa_chunk_corrupt(data, member):
    """True if a chunk of the .iwa entry doesn't snappy-decompress (the entry itself unzips and passes its CRC)."""
    raw = zip_of(data).read(member)
    while raw:
        n = int.from_bytes(raw[1:4], "little")
        if raw[0] != 0 or fails(lambda: snappy.uncompress(raw[4:4 + n])):
            return True
        raw = raw[4 + n:]
    return False


def zip_of(data):
    return zipfile.ZipFile(io.BytesIO(data))


def zip_raises(fn):
    try:
        fn()
    except (zipfile.BadZipFile, NotImplementedError, RuntimeError, OSError, EOFError, zlib.error, KeyError):
        return True
    return False


def member_count(z, name, needle):
    """Occurrences of `needle` in a zip member, read in chunks (never the whole member at once)."""
    n, tail = 0, b""
    with z.open(name) as fh:
        while chunk := fh.read(1 << 20):
            buf = tail + chunk
            n += buf.count(needle)
            tail = buf[-(len(needle) - 1):]
    return n


def nested_depth(data, limit=20):
    depth = 0
    while depth < limit and data.startswith(b"PK\x03\x04"):
        z = zip_of(data)
        inner = [n for n in z.namelist() if n.endswith((".zip", ".xlsx"))]
        if len(z.namelist()) != 1 or not inner or z.getinfo(inner[0]).file_size > 10 << 20:
            break
        data, depth = z.read(inner[0]), depth + 1
    return depth


def pdf_xref_ok(data):
    """True when every in-use entry of the classic xref table points at its 'N G obj' header."""
    m = re.search(rb"startxref\s+(\d+)\s+%%EOF\s*$", data)
    pos = int(m.group(1))
    h = re.match(rb"xref\s+(\d+) (\d+)\s+", data[pos:])
    if not h:
        return False
    first, count, at = int(h.group(1)), int(h.group(2)), pos + h.end()
    for k in range(count):
        off, gen, kind = data[at:at + 10], data[at + 11:at + 16], data[at + 17:at + 18]
        if kind == b"n" and not data[int(off):].startswith(b"%d %d obj" % (first + k, int(gen))):
            return False
        at += 20
    return True


def png_chunk_crcs(data):
    i, out = 8, []
    while i + 12 <= len(data):
        n, = struct.unpack(">I", data[i:i + 4])
        body = data[i + 4:i + 8 + n]
        out.append(zlib.crc32(body) == struct.unpack(">I", data[i + 8 + n:i + 12 + n])[0])
        i += 12 + n
    return out


def gif_walk(data):
    """(logical screen width, height, number of image frames), by walking the block structure."""
    w, h = struct.unpack("<HH", data[6:10])
    i, frames = 13 + (3 * 2 ** ((data[10] & 7) + 1) if data[10] & 0x80 else 0), 0
    while i < len(data) and data[i] != 0x3B:
        if data[i] == 0x21:
            i += 2
        else:
            frames += 1
            i += 11 + (3 * 2 ** ((data[i + 9] & 7) + 1) if data[i + 9] & 0x80 else 0)
        while data[i]:
            i += data[i] + 1
        i += 1
    return w, h, frames


def pillow(action, p):
    """True when the Pillow action raises (for '-fails' checks); never called on the decompression bombs."""
    try:
        im = Image.open(p)
        im.verify() if action == "verify" else im.load()
    except Exception:
        return True
    return False


def pdf_reader(data, password=None):
    r = PdfReader(io.BytesIO(data))
    if r.is_encrypted and password is not None:
        r.decrypt(password)
    return r


def neg_check(p, data, entry, check):
    kind, _, arg = check.partition(":")
    name = p.name
    source = (ROOT / entry["source"]).read_bytes()
    if kind == "smaller-than-source":
        return len(data) < len(source)
    if kind == "differs-from-source":
        return data != source
    if kind == "empty":
        return len(data) == 0
    if kind == "size-min":
        return len(data) >= int(arg)
    if kind == "size-max":
        return len(data) <= int(arg)
    if kind == "magic":
        return data.startswith(bytes.fromhex(arg))
    if kind == "magic-not":
        return not data.startswith(bytes.fromhex(arg))
    if kind == "extension-mismatch":
        return not type_matches_extension(name, data)
    if kind == "regex":
        return re.search(arg.encode("latin-1"), data) is not None
    if kind == "no-regex":
        return re.search(arg.encode("latin-1"), data) is None
    if kind == "name-regex":
        return re.search(arg, name) is not None
    if kind == "name-bytes":
        return len(name.encode("utf-8")) == int(arg)
    if kind in ("not-utf8", "utf8"):
        try:
            data.decode("utf-8")
            return kind == "utf8"
        except UnicodeDecodeError:
            return kind == "not-utf8"
    if kind == "utf16-no-bom":
        return (data[:2] not in (b"\xff\xfe", b"\xfe\xff") and data[1 if arg == "le" else 0] == 0
                and data.decode(f"utf-16-{arg}").startswith("Atomic Number"))
    if kind.startswith("csv-"):
        text = data.decode("utf-8")
        if kind == "csv-strict-error":
            try:
                list(csv.reader(io.StringIO(text, newline=""), strict=True))
            except csv.Error:
                return True
            return False
        rows = list(csv.reader(io.StringIO(text, newline="")))
        if kind == "csv-ragged":
            return len({len(r) for r in rows}) > 1
        if kind == "csv-duplicate-header":
            return len(set(rows[0])) < len(rows[0]) or "" in rows[0]
        if kind == "csv-rows":
            return len(rows) == int(arg)
    if kind == "max-line-min":
        return max(len(x) for x in re.split(rb"\r\n|\r|\n", data)) >= int(arg)
    if kind == "md-unclosed-fence":
        return len(re.findall(rb"(?m)^```", data)) % 2 == 1
    if kind == "zip-open-fails":
        return zip_raises(lambda: zip_of(data))
    if kind == "zip-testzip-fails":
        return zip_of(data).testzip() is not None
    if kind == "zip-member-regex":   # MEMBER:PATTERN, on the member's raw text (never parsed)
        member, _, pattern = arg.partition(":")
        return re.search(pattern.encode("latin-1"), zip_of(data).read(member)) is not None
    if kind == "zip-member-open-fails":
        return zip_raises(lambda: zip_of(data).open(arg).read(1))
    if kind.startswith("zip-") or kind.startswith("xlsx-"):
        z = zip_of(data)
        infos = z.infolist()
        names = [i.filename for i in infos]
        if kind == "zip-missing":
            return arg not in names
        if kind == "zip-duplicate-names":
            return len(names) != len(set(names))
        if kind == "zip-name-min-bytes":
            return max(len(n.encode("utf-8")) for n in names) >= int(arg)
        if kind == "zip-depth-min":
            return max(n.count("/") for n in names) >= int(arg)
        if kind == "zip-unsafe-path":
            return any(n.startswith(("/", "\\")) or re.match(r"[A-Za-z]:", n) or ".." in re.split(r"[\\/]", n)
                       for n in names)
        if kind == "zip-symlink":
            return any((i.external_attr >> 16) & 0o170000 == 0o120000 for i in infos)
        if kind == "zip-expanded-min":
            return sum(i.file_size for i in infos) >= int(arg) and sum(i.compress_size for i in infos) < int(arg) // 100
        if kind == "zip-nested-depth-min":
            return nested_depth(data) >= int(arg)
        if kind == "zip-encrypted":
            return any(i.flag_bits & 1 for i in infos) and zip_raises(lambda: z.read(names[0]))
        if kind == "zip-unsupported-method":
            return any(i.compress_type not in (0, 8, 12, 14) for i in infos)
        if kind == "zip-entries":
            return len(infos) == int(arg)
        sheet = "xl/worksheets/sheet1.xml"
        if kind == "xlsx-sst-out-of-range":
            count = len(re.findall(rb"<si>", z.read("xl/sharedStrings.xml")))
            idx = [int(v) for n in names if n.startswith("xl/worksheets/sheet")
                   for v in re.findall(rb't="s"><v>(\d+)</v>', z.read(n))]
            return max(idx) >= count
        if kind == "xlsx-uncached-formulas":
            xml = b"".join(z.read(n) for n in names if n.startswith("xl/worksheets/sheet"))
            return len(re.findall(rb"</f>", xml)) > 0 and not re.search(rb"</f><v>", xml)
        if kind == "xlsx-rows-min":
            return member_count(z, sheet, b"<row ") >= int(arg)
        if kind == "xlsx-cols-min":
            head = z.open(sheet).read(4 << 20)
            cols = re.findall(rb'<c r="([A-Z]+)1"', head)

            def num(s):
                v = 0
                for ch in s:
                    v = v * 26 + ch - 64
                return v
            return max(num(s) for s in cols) >= int(arg)
    if kind == "xls-open-fails":
        return fails(lambda: xlrd.open_workbook(file_contents=data, formatting_info=True))
    if kind == "numbers-open-fails":
        return fails(lambda: open_numbers(data))
    if kind == "ole-fat-loop":
        return ole_fat_loop(data)
    if kind == "iwa-chunk-corrupt":
        return iwa_chunk_corrupt(data, arg)
    if kind == "xml-well-formed":
        return not fails(lambda: ET.fromstring(data))
    if kind == "xml-malformed":
        xml = zip_of(data).read(arg) if arg else data
        try:
            ET.fromstring(xml)
        except ET.ParseError:
            return True
        return False
    if kind == "ole-encrypted":
        if not olefile.isOleFile(io.BytesIO(data)):
            return False
        f = msoffcrypto.OfficeFile(io.BytesIO(data))
        out = io.BytesIO()
        f.load_key(password=arg)
        f.decrypt(out)
        return f.is_encrypted() and zipfile.is_zipfile(out)
    if kind == "pdf-xref":
        return pdf_xref_ok(data) == (arg == "ok")
    if kind.startswith("pdf-"):
        r = PdfReader(io.BytesIO(data))
        if kind == "pdf-encrypted":
            return r.is_encrypted
        if kind == "pdf-user-password":
            return (r.decrypt("") == PasswordType.NOT_DECRYPTED and
                    PdfReader(io.BytesIO(data)).decrypt(entry["password"]) != PasswordType.NOT_DECRYPTED)
        if kind == "pdf-no-user-password":
            return r.decrypt("") != PasswordType.NOT_DECRYPTED
        root = r.trailer["/Root"]
        if kind == "pdf-page-count":
            return root["/Pages"]["/Count"] == int(arg)
        if kind == "pdf-openaction":
            return root["/OpenAction"]["/S"] == arg
        if kind == "pdf-attachment":
            return bool(r.attachments)
        if kind == "pdf-kids-cycle":
            ref = root.raw_get("/Pages")
            return any(k.idnum == ref.idnum for k in root["/Pages"].raw_get("/Kids"))
        if kind == "pdf-mediabox-min":
            kid = root["/Pages"]["/Kids"][0].get_object()
            return max(float(v) for v in kid["/MediaBox"]) >= int(arg)
    if kind == "png-ihdr":
        return data[12:16] == b"IHDR" and "%dx%d" % struct.unpack(">II", data[16:24]) == arg
    if kind == "png-bit-depth":
        return data[24] == int(arg)
    if kind == "png-crc-bad":
        return not all(png_chunk_crcs(data))
    if kind == "png-crc-ok":
        return all(png_chunk_crcs(data))
    if kind == "jpeg-sof":
        m = re.search(rb"\xff[\xc0-\xc2]..\x08(....)", data, re.S)
        return "%dx%d" % tuple(reversed(struct.unpack(">HH", m.group(1)))) == arg
    if kind == "gif-frames-min":
        return gif_walk(data)[2] >= int(arg)
    if kind == "gif-screen":
        return "%dx%d" % gif_walk(data)[:2] == arg
    if kind == "tiff-ifd-loop":
        fmt = "<" if data[:2] == b"II" else ">"
        ifd, = struct.unpack(fmt + "I", data[4:8])
        n, = struct.unpack(fmt + "H", data[ifd:ifd + 2])
        return struct.unpack(fmt + "I", data[ifd + 2 + 12 * n:ifd + 6 + 12 * n])[0] == ifd
    if kind == "pillow-bomb":   # Image.open checks the declared size before decoding anything
        try:
            Image.open(p)
        except Image.DecompressionBombError:
            return True
        return False
    if kind == "pillow-verify-fails":
        return pillow("verify", p)
    if kind == "pillow-verify-ok":
        return not pillow("verify", p)
    if kind == "pillow-load-fails":
        return pillow("load", p)
    if kind == "pillow-mode":
        return Image.open(p).mode == arg
    if kind == "exif-orientation":
        return Image.open(p).getexif().get(0x0112) == int(arg)
    raise ValueError(f"unknown check {check!r}")


neg_entries, neg_checks, neg_bad, neg_total, neg_largest = {}, 0, [], 0, (0, "")
neg_doc = json.loads((NEG / "manifest.json").read_text(encoding="utf-8")) if (NEG / "manifest.json").exists() else None
if not check(neg_doc is not None, "negative/manifest.json missing"):
    neg_doc = {"files": []}
for e in neg_doc["files"]:
    check(e["path"] not in neg_entries, f"negative manifest lists {e['path']} twice")
    neg_entries[e["path"]] = e
on_disk = sorted(p.relative_to(ROOT).as_posix() for p in NEG.rglob("*") if p.is_file() and p.name not in NEG_EXTRA)
unlisted = sorted(set(on_disk) - set(neg_entries))
missing = sorted(set(neg_entries) - set(on_disk))
check(not unlisted, f"negative/ files not in the manifest: {unlisted}")
check(not missing, f"negative manifest entries with no file: {missing}")
for rel, e in sorted(neg_entries.items()):
    p = ROOT / rel
    fields_ok = (e.get("category") in CATEGORIES and e.get("change") and e.get("expected") and e.get("checks")
                 and (ROOT / e.get("source", "")).is_file()
                 and (e["category"] not in ("resource-limit", "security") or e.get("hazard")))
    check(fields_ok, f"{rel}: manifest entry incomplete (category, change, expected, checks, source, hazard)")
    if not p.is_file():
        continue
    data = p.read_bytes()
    neg_total += len(data)
    neg_largest = max(neg_largest, (len(data), rel))
    check(len(data) <= 10 * 1024 * 1024, f"{rel}: over 10 MiB on disk")
    for c in e.get("checks", []):
        neg_checks += 1
        try:
            with warnings.catch_warnings():   # Pillow warns about the deliberately corrupt EXIF it is shown
                warnings.simplefilter("ignore")
                ok = neg_check(p, data, e, c)
        except Exception as ex:   # a check that can't even run counts as failed
            ok = False
            c = f"{c} ({type(ex).__name__}: {ex})"
        if not ok:
            neg_bad.append(f"{rel}: {c}")
check(not neg_bad, f"negative files not broken as stated: {neg_bad}")
check(neg_total <= 60 * 1024 * 1024, f"negative/ is {neg_total:,} bytes, over 60 MiB")
cats = {}
for e in neg_entries.values():
    cats[e["category"]] = cats.get(e["category"], 0) + 1
print(f"Negative files: {len(neg_entries)} in the manifest, {len(on_disk)} on disk, unlisted {unlisted or 'none'}, "
      f"missing {missing or 'none'}")
print(f"  {neg_checks} checks, failed: {neg_bad or 'none'}")
print(f"  {neg_total:,} bytes in total, largest {neg_largest[1]} ({neg_largest[0]:,} bytes)")
print("  by category: " + ", ".join(f"{k} {cats[k]}" for k in sorted(cats)))


# Opening negative/ files by hand: containers are walked from their raw bytes, since most are broken on purpose.
def inflate(buf, wbits):
    """Yield the inflated output of a deflate stream in 1 MiB pieces, stopping at its end or at the first error."""
    d, data = zlib.decompressobj(wbits), buf
    while data:
        try:
            out = d.decompress(data, 1 << 20)
        except zlib.error:
            return
        if out:
            yield out
        if d.eof:
            return
        data = d.unconsumed_tail


def zip_chunks(data, depth=0):
    """(entry key, chunk) for every deflated local entry found in the raw bytes (not via the central directory,
    which may be broken), inflated as a stream; nested archives recurse. Stored entries are already in the raw bytes."""
    for m in re.finditer(rb"PK\x03\x04", data):
        s = m.start()
        if s + 30 > len(data):
            continue
        method, = struct.unpack("<H", data[s + 8:s + 10])
        nlen, xlen = struct.unpack("<HH", data[s + 26:s + 30])
        if method != 8:
            continue
        kept, size, nested = [], 0, False
        for out in inflate(memoryview(data)[s + 30 + nlen + xlen:], -15):
            if not size:
                nested = out.startswith(b"PK\x03\x04")
            size += len(out)
            if nested and size <= 64 << 20:
                kept.append(out)
            yield (depth, s), out
        if nested and depth < 10 and size <= 64 << 20:
            yield from zip_chunks(b"".join(kept), depth + 1)


def content_chunks(data, entry):
    """(stream key, chunk) for every view of a file's content: the raw bytes, the bytes without NULs (UTF-16 text),
    the decrypted workbook, each inflated zip entry, each ZipCrypto entry and each inflated PDF stream."""
    yield "raw", data
    yield "no-nul", data.replace(b"\x00", b"")
    password = entry.get("password")
    if data.startswith(b"\xd0\xcf\x11\xe0") and password:
        f, out = msoffcrypto.OfficeFile(io.BytesIO(data)), io.BytesIO()
        f.load_key(password=password)
        f.decrypt(out)
        data = out.getvalue()
        yield "decrypted", data
    if b"PK\x03\x04" in data:
        for key, chunk in zip_chunks(data):
            yield ("zip",) + key, chunk
    if password and zipfile.is_zipfile(io.BytesIO(data)):
        z = zip_of(data)
        for n in z.namelist():
            yield ("zipcrypto", n), z.read(n, pwd=password.encode())
    if b"%PDF-" in data[:4096]:
        for m in re.finditer(rb"stream\r?\n", data):
            for chunk in inflate(memoryview(data)[m.end():], 15):
                yield ("pdf", m.start()), chunk


def negative_hits(p, data, entry):
    last, tail = None, b""
    for key, chunk in content_chunks(data, entry):
        if key != last:
            last, tail = key, b""
        buf = tail + chunk
        if FORBID.search(buf):
            return True
        tail = buf[-16:]
    if b"%PDF-" in data[:4096] and entry.get("category") != "resource-limit":   # cycles, 50,000 pages: streams only
        password = entry.get("password")
        try:
            r = pdf_reader(data, password if password is not None else "")
            text = "\n".join(pg.extract_text() or "" for pg in r.pages[:50])
            meta = json.dumps({k: str(v) for k, v in (r.metadata or {}).items()})
            return bool(FORBID.search((text + meta).encode()))
        except Exception:
            pass
    return False


# 7b. every network address or src/href a fixture adds (compared with its source) is on example.invalid
REF = re.compile(rb"\b(?:https?|ftp)://([A-Za-z0-9.-]{1,253})"
                 rb"|\b(?:src|href)\s*=\s*(?:\"\")?[\"']?([^\"'\s>]{1,400})", re.I)
SAFE_ATTR = re.compile(rb"(?i)(https?://example\.invalid[/:]|javascript:|data:|#)")
ATTR_HOSTS = {h.lower().encode() for h in re.findall(r"https?://([A-Za-z0-9.-]+)", neg_doc.get("attribution", ""))}
# Namespace identifiers a format writes itself (never fetched): the Office encryption header's XML names them.
ATTR_HOSTS.add(b"schemas.microsoft.com")


def refs(data, entry):
    """{('host', h) | ('attr', value)} over every view of the content; a match too close to a chunk's end is
    taken from the next chunk, which starts with the overlap."""
    found, last, tail = set(), None, b""

    def take(buf, final):
        for m in REF.finditer(buf):
            if final or m.end() < len(buf) - 512:
                found.add(("host", m.group(1).lower().rstrip(b".")) if m.group(1) else ("attr", m.group(2)))
    for key, chunk in content_chunks(data, entry):
        if key != last:
            take(tail, True)
            last, tail = key, b""
        buf = tail + chunk
        take(buf, False)
        tail = buf[-1024:]
    take(tail, True)
    return found


def foreign_refs(added):
    bad = []
    for kind, v in sorted(added):
        if kind == "host" and v not in ATTR_HOSTS and v != b"example.invalid":
            bad.append(v.decode("latin-1"))
        if kind == "attr" and not SAFE_ATTR.match(v):
            host = re.match(rb"(?i)https?://([A-Za-z0-9.-]+)", v)
            if not (host and host.group(1).lower() in ATTR_HOSTS):
                bad.append(v.decode("latin-1"))
    return bad


source_refs, ref_bad, ref_added = {}, [], 0
for rel, e in sorted(neg_entries.items()):
    p = ROOT / rel
    if not p.is_file():
        continue
    if e["source"] not in source_refs:
        source_refs[e["source"]] = refs((ROOT / e["source"]).read_bytes(), {})
    added = refs(p.read_bytes(), e) - source_refs[e["source"]]
    ref_added += len(added)
    bad = foreign_refs(added)
    if bad:
        ref_bad.append(f"{rel}: {bad}")
check(not ref_bad, f"negative files reference something other than example.invalid: {ref_bad}")
print(f"External references: {len(neg_entries)} negative files compared with their sources, {ref_added} added "
      f"URL hosts or src/href values, not on example.invalid: {ref_bad or 'none'}")

# 7c. zip/: the valid archives (see scripts/archives.py)
ZIP_DIR = ROOT / "zip"
ZIP_DATE = (1980, 1, 1, 0, 0, 0)
ZIP_FILE_ATTR, ZIP_DIR_ATTR = 0o100644 << 16, (0o40755 << 16) | 0x10
ZIP_PERIODIC, ZIP_RUN = "periodic-table", "old-west-austin-deep-eddy-2026-05-03"
ZIP_README = "periodic-table.zip is the periodic table dataset archive, nested one level inside this archive.\n"
ZIP_UNICODE = {"tabla periódica/elementos.csv": "csv/periodic-table/elements.csv",
               "元素周期表/elements.md": "md/periodic-table.md",
               "élément/density.png": "png/periodic-table-density.png"}
ZIP_NAMES = [f"{ZIP_PERIODIC}.zip", f"{ZIP_RUN}.zip", "csv-all.zip", "images-stored.zip", "nested.zip",
             "unicode-names.zip", "zip64.zip"]


def zip_mirror(did):
    """Repository paths of every output of a dataset: its file in each spreadsheet/report folder, its csv folder,
    and its images in every image folder."""
    rels = [f"{f}/{did}.{f}" for f in ("xlsx", "xls", "xml", "numbers", "pdf")] + [f"md/{did}.md"]
    rels += [p.relative_to(ROOT).as_posix() for p in (ROOT / "csv" / did).iterdir()
             if not p.name.startswith(".")]
    for fmt in IMAGE_FORMATS:
        rels += [p.relative_to(ROOT).as_posix() for p in (ROOT / fmt).iterdir()
                 if p.name.startswith(did + "-") and not p.name.startswith(".")]
    return rels


def zip_expected(name):
    """{entry name: (repository file it copies | bytes | None for a directory, compression method)}"""
    D, S = zipfile.ZIP_DEFLATED, zipfile.ZIP_STORED
    if name in (f"{ZIP_PERIODIC}.zip", f"{ZIP_RUN}.zip"):
        return {r: (ROOT / r, D) for r in zip_mirror(name[:-4])}
    if name == "csv-all.zip":
        csvs = [p.relative_to(ROOT).as_posix() for did in datasets
                for p in (ROOT / "csv" / did).iterdir() if not p.name.startswith(".")]
        return {**{r: (ROOT / r, D) for r in csvs}, "csv/": (None, S), **{f"csv/{d}/": (None, S) for d in datasets}}
    if name == "images-stored.zip":
        return {f"png/{p.name}": (p, S) for p in (ROOT / "png").iterdir()
                                    if p.name.startswith(ZIP_PERIODIC + "-") and not p.name.startswith(".")}
    if name == "nested.zip":
        return {"README.txt": (ZIP_README.encode(), D), "periodic-table.zip": (ZIP_DIR / "periodic-table.zip", S)}
    if name == "unicode-names.zip":
        return {n: (ROOT / r, D) for n, r in ZIP_UNICODE.items()}
    if name == "zip64.zip":
        return {"about.csv": (ROOT / "csv/periodic-table/about.csv", D)}
    return None


def zip_local_extra(path, info):
    with open(path, "rb") as f:
        f.seek(info.header_offset)
        head = f.read(30)
        nlen, xlen = struct.unpack("<HH", head[26:30])
        return f.read(nlen + xlen)[nlen:]


def zip_problems(path, name):
    """Everything wrong with one archive, judged as the archive called `name` (the file at `path` may be a copy)."""
    bad, expected = [], zip_expected(name)
    try:
        z = zipfile.ZipFile(path)
    except Exception as e:
        return [f"does not open: {e}"]
    with z:
        try:
            first = z.testzip()
        except Exception as e:
            return [f"testzip raised {type(e).__name__}"]
        if first is not None:
            bad.append(f"testzip: bad entry {first}")
        infos = z.infolist()
        names = [i.filename for i in infos]
        if len(names) != len(set(names)):
            bad.append("duplicate entry names")
        if set(names) != set(expected):
            bad.append(f"entries differ: missing {sorted(set(expected) - set(names))[:3]}, "
                       f"extra {sorted(set(names) - set(expected))[:3]}")
        if names != sorted(names):
            bad.append("entries are not in sorted order")
        if z.comment:
            bad.append("archive comment")
        for i in infos:
            n = i.filename
            if i.date_time != ZIP_DATE:
                bad.append(f"{n}: date {i.date_time}")
            if i.create_system != 3:
                bad.append(f"{n}: create_system {i.create_system}")
            if i.external_attr != (ZIP_DIR_ATTR if i.is_dir() else ZIP_FILE_ATTR):
                bad.append(f"{n}: external_attr {i.external_attr:#x}")
            if i.comment or i.extra:
                bad.append(f"{n}: comment or central extra field")
            if bool(i.flag_bits & 0x800) != (not n.isascii()) or i.flag_bits & ~0x800:
                bad.append(f"{n}: flag bits {i.flag_bits:#x} (UTF-8 flag is set only for non-ASCII names)")
            want = expected.get(n)
            if want is None:
                continue
            src, method = want
            if i.compress_type != method:
                bad.append(f"{n}: compression method {i.compress_type}, expected {method}")
            if src is None:
                if not i.is_dir() or i.file_size:
                    bad.append(f"{n}: not an empty directory entry")
                continue
            try:
                data = z.read(n)
            except Exception as e:
                bad.append(f"{n}: unreadable ({type(e).__name__})")
                continue
            if data != (src if isinstance(src, bytes) else src.read_bytes()):
                bad.append(f"{n}: bytes differ from {src if isinstance(src, bytes) else src.relative_to(ROOT)}")
            if i.compress_type == zipfile.ZIP_DEFLATED:
                c = zlib.compressobj(9, zlib.DEFLATED, -15)
                if len(c.compress(data) + c.flush()) != i.compress_size:
                    bad.append(f"{n}: not deflated at level 9")
            local = zip_local_extra(path, i)
            if name == "zip64.zip":
                # id 0x0001, 16 bytes: original size, then compressed size
                if local[:4] != struct.pack("<HH", 1, 16) or struct.unpack("<QQ", local[4:20])[0] != len(data) \
                        or len(local) != 20:
                    bad.append(f"{n}: no zip64 extra field in the local header")
            elif local:
                bad.append(f"{n}: local extra field")
    return bad


def zip_rewrite(src, dst, edit=lambda info, data: (info, data), comment=b"", level=9, reverse=False):
    """Copy an archive entry by entry into dst, letting edit(info, data) change or drop (None) each one."""
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        zo.comment = comment
        for info in reversed(zi.infolist()) if reverse else zi.infolist():
            out = edit(info, zi.read(info.filename))
            if out:
                zo.writestr(out[0], out[1], compress_type=out[0].compress_type, compresslevel=level)


def zip_patch_flags(src, dst, flags):
    """Copy an archive with every general-purpose flag field in the local and central headers set to `flags`."""
    b = bytearray(src.read_bytes())
    for sig, off in ((b"PK\x03\x04", 6), (b"PK\x01\x02", 8)):
        for m in re.finditer(re.escape(sig), bytes(b)):
            b[m.start() + off:m.start() + off + 2] = struct.pack("<H", flags)
    dst.write_bytes(bytes(b))


def zip_mutant(name, tmp):
    """{label: (path of a deliberately broken copy of archive `name`, text its problem list must contain)}, one
    copy per check: CRC, truncation, entry set, duplicates, order, content, date, method, level, permissions,
    comment, UTF-8 flag and zip64 field."""
    src, out = ZIP_DIR / name, {}
    with zipfile.ZipFile(src) as z:
        first = next(i for i in z.infolist() if not i.is_dir())
    raw = src.read_bytes()

    def to(label, expect):
        path = tmp / f"{len(out)}-{name}"
        out[label] = (path, expect)
        return path
    nlen, xlen = struct.unpack("<HH", raw[first.header_offset + 26:first.header_offset + 30])
    b = bytearray(raw)
    b[first.header_offset + 30 + nlen + xlen + 2] ^= 0xFF   # inside the first file entry's compressed data
    to("flipped data byte", "testzip").write_bytes(bytes(b))
    to("truncated", "")   # any problem.write_bytes(raw[:-30])
    zip_rewrite(src, to("entry dropped", "entries differ"), lambda i, d: None if i.filename == first.filename else (i, d))
    zip_rewrite(src, to("extra entry", "entries differ"))
    with zipfile.ZipFile(tmp / f"{len(out) - 1}-{name}", "a") as z:
        z.writestr(zipfile.ZipInfo("zzz-extra.txt", ZIP_DATE), b"x")
    zip_rewrite(src, to("duplicate name", "duplicate"))
    with zipfile.ZipFile(tmp / f"{len(out) - 1}-{name}", "a") as z, warnings.catch_warnings():
        warnings.simplefilter("ignore")
        z.writestr(zipfile.ZipInfo(first.filename, ZIP_DATE), b"x")
    if len(zipfile.ZipFile(src).namelist()) > 1:
        zip_rewrite(src, to("entries out of order", "sorted order"), reverse=True)

    def flip(i, d):
        return (i, d) if i.is_dir() else (i, d[:-1] + bytes([d[-1] ^ 1]))
    zip_rewrite(src, to("changed content (valid CRC)", "bytes differ"), flip)

    def redate(i, d):
        i.date_time = (2000, 1, 1, 0, 0, 0)
        return i, d
    zip_rewrite(src, to("wrong date", "date"), redate)

    def method(i, d):
        if not i.is_dir():
            i.compress_type = zipfile.ZIP_STORED if i.compress_type == zipfile.ZIP_DEFLATED else zipfile.ZIP_DEFLATED
        return i, d
    zip_rewrite(src, to("wrong compression method", "compression method"), method)
    # level 6 differs from level 9 only for entries big enough to compress differently; keep the copy only then
    level6 = to("deflated at level 6", "level 9")
    zip_rewrite(src, level6, level=6)
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(level6) as b:
        if [i.compress_size for i in a.infolist()] == [i.compress_size for i in b.infolist()]:
            del out["deflated at level 6"]
            level6.unlink()

    def mode(i, d):
        i.external_attr = 0o100600 << 16
        return i, d
    zip_rewrite(src, to("wrong permissions", "external_attr"), mode)
    zip_rewrite(src, to("archive comment", "archive comment"), comment=b"x")
    if name == "unicode-names.zip":
        zip_patch_flags(src, to("UTF-8 flag cleared", "flag bits"), 0)
    if name == "zip64.zip":
        zip_rewrite(src, to("no zip64 extra", "zip64"))
        zip_patch_flags(src, to("UTF-8 flag set on an ASCII name", "flag bits"), 0x800)
    return out


zip_present = sorted(p.name for p in ZIP_DIR.glob("*")) if ZIP_DIR.is_dir() else []
check(zip_present == sorted(ZIP_NAMES), f"zip/ holds {zip_present}, expected {sorted(ZIP_NAMES)}")
zip_bad, zip_entries, zip_mutants = [], 0, 0
with tempfile.TemporaryDirectory() as tmp_:
    for zname in ZIP_NAMES:
        zp = ZIP_DIR / zname
        if not zp.is_file():
            continue
        problems = zip_problems(zp, zname)
        zip_bad += [f"{zname}: {x}" for x in problems]
        if not problems:
            with zipfile.ZipFile(zp) as z:
                zip_entries += len(z.namelist())
        if zp.stat().st_size > 10 << 20:
            zip_bad.append(f"{zname}: over 10 MiB")
        if not problems:   # each check must fail on a deliberately broken copy (the copies are deleted with tmp_)
            for label, (mp, expect) in zip_mutant(zname, Path(tmp_)).items():
                zip_mutants += 1
                if not any(expect in x for x in zip_problems(mp, zname)):
                    zip_bad.append(f"{zname}: check missed a broken copy ({label}: expected a problem with '{expect}')")
    inner_ok = (ZIP_DIR / "nested.zip").is_file()
    if inner_ok:
        with zipfile.ZipFile(ZIP_DIR / "nested.zip") as z:
            inner_ok = z.read("periodic-table.zip") == (ZIP_DIR / "periodic-table.zip").read_bytes()
    check(inner_ok, "nested.zip: the inner archive is not zip/periodic-table.zip")
check(not zip_bad, f"zip/ archives: {zip_bad[:10]}")
print(f"Zip archives: {len(zip_present)} in zip/, {zip_entries} entries opened and compared with the repository files, "
      f"dates, methods, attributes, UTF-8 flag and zip64 field as documented; {zip_mutants} deliberately broken copies "
      f"all rejected; problems: {zip_bad or 'none'}")

# 8. blocked words in every file (xlsx and numbers parts unzipped, PDF text and metadata, the text the .xls, .xml and
#    .numbers readers see (section 1b), everything else as bytes; negative/ files through negative_hits, which also
#    opens their broken and encrypted containers)
scanned, read_through, hits = 0, 0, []
for dirpath, dirnames, filenames in os.walk(ROOT):
    dirnames[:] = [x for x in dirnames if x not in SKIP_DIRS]
    for fn in filenames:
        p = Path(dirpath) / fn
        if fn == ".DS_Store":
            continue
        scanned += 1
        if FORBID.search(fn.encode()):
            hits.append(f"{p.relative_to(ROOT)} (name)")
        data = p.read_bytes()
        rel = p.relative_to(ROOT).as_posix()
        if rel.startswith(("negative/", "zip/")):
            if negative_hits(p, data, neg_entries.get(rel, {})):
                hits.append(rel)
            continue
        blobs = [data] + copy_text.get(rel, [])
        read_through += rel in copy_text
        if fn.endswith((".xlsx", ".numbers")):
            with zipfile.ZipFile(p) as z:
                blobs += [z.read(n) for n in z.namelist()]
        if fn.endswith(".pdf"):
            r = PdfReader(p)
            blobs.append(("\n".join(pg.extract_text() or "" for pg in r.pages) + json.dumps(
                {k: str(v) for k, v in (r.metadata or {}).items()})).encode())
        if any(FORBID.search(b) for b in blobs):
            hits.append(str(p.relative_to(ROOT)))
check(not hits, f"blocked words found in {hits}")
check(read_through == len(copy_text), f"blocked-word scan read {read_through} of the {len(copy_text)} copies' text")
print(f"Blocked-word scan: {scanned} files ({read_through} .xls/.xml/.numbers also through their readers), "
      f"hits: {hits or 'none'}")

print("\nRESULT:", "PASS" if not failures else "FAIL")
for f in failures:
    print("  -", f)
sys.exit(1 if failures else 0)
