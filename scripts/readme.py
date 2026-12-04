"""Generate README.md: an index of every output file, built from the files themselves."""
import csv
import json
import re
import unicodedata
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from numbers_parser import Document
import olefile
from openpyxl import load_workbook
from PIL import Image
import pillow_heif
from pypdf import PdfReader
import xlrd

import archives
from common import IMAGE_FORMATS

pillow_heif.register_heif_opener()

FORMAT_NOTES = {
    "xlsx": ("Excel workbooks written with XlsxWriter.",
             ["Every formula cell (totals, unit conversions, shares, counts) stores its cached value, so readers that don't calculate still see numbers.",
              "Real date-time cells with date formats, and durations stored as day fractions with `[h]:mm:ss` / `[m]:ss` formats.",
              "Frozen header rows and autofilters; empty source values are empty cells, never 0.",
              "The ride workbook has {ride_sheets} sheets, including {undoc} sheets for FIT message types the FIT profile doesn't name.",
              "Text with CR LF line breaks is stored as `_x000D_` plus a line feed, the standard workbook escape."]),
    "xls": ("The workbooks as legacy Excel 97-2003 files (BIFF8), converted from the XLSX files with xlwt.",
            ["The same sheets, in the same order, with the same value in every cell.",
             "Formula cells are still formulas and keep their cached results.",
             "COUNTIFS and AVERAGEIFS, which Excel 2003 doesn't have, are rewritten as COUNTIF or SUMPRODUCT formulas. "
             "A formula is only rewritten where both forms give the same result for this data.",
             "Number formats, bold, solid fills, text wrap, vertical alignment, column widths and frozen panes are kept.",
             "No autofilter and no document properties: xlwt can't write either. The attribution is on the About sheet.",
             "{not_kept}"]),
    "xml": ("The workbooks as Excel 2003 XML Spreadsheet files (SpreadsheetML, plain UTF-8 XML), converted from the XLSX files.",
            ["The same sheets, in the same order, with the same value in every cell.",
             "Formula cells are still formulas (in R1C1 notation) and keep their cached results. COUNTIFS and AVERAGEIFS "
             "are rewritten as in the `.xls` files.",
             "Number formats, bold, solid fills, text wrap, vertical alignment, column widths, frozen panes and the "
             "autofilter range are kept.",
             "Document properties: Title, Description (the attribution) and Created (the retrieval date, `{xml_created}`).",
             "{not_kept}"]),
    "numbers": ("The workbooks as Apple Numbers documents, converted from the XLSX files with numbers-parser.",
                ["The same sheets, in the same order, each holding one table with the sheet's name and the same value in every cell.",
                 "Formula cells hold their values only: numbers-parser can't write formulas.",
                 "Every number is stored exactly: the format stores decimals, and each value is stored as the shortest "
                 "decimal that reads back as the same number.",
                 "Number formats, bold, solid fills, text wrap, vertical alignment and column widths are kept. Frozen rows "
                 "and columns become the table's header rows and columns.",
                 "No autofilter and no document properties: numbers-parser can't write either. The attribution is on the About sheet.",
                 "{not_kept}",
                 "{numbers_preview}"]),
    "csv": ("One CSV per workbook sheet, in a folder per dataset.",
            ["UTF-8 with a header row and LF line ends; formula cells hold their values.",
             "Date-times are ISO 8601 (`2025-09-20T07:21:10`) with the UTC offset in the column header or Unit column; durations are `h:mm:ss` text.",
             "Quoted fields with embedded line breaks: the run's session note keeps CR LF inside a quoted cell.",
             "The largest file is {largest_csv} ({largest_csv_size})."]),
    "md": ("One report per dataset in Markdown.",
           ["Tables of summary values, laps, splits, runs and heart-rate zones; the per-second records are left out.",
            "Text with line breaks inside table cells uses `<br>`."]),
    "pdf": ("The same reports as PDFs, with charts.",
            ["Text is extractable; charts are raster images with the same values in a table beside them.",
             "{pdf_meta}"]),
    "png": ("Lossless PNG renders of every image.",
            ["Attribution in iTXt chunks (Title, Description, Copyright, Source).",
             "Includes an 8000 px wide image and one with a transparent (RGBA) background."]),
    "jpg": ("JPEG renders, quality 90.",
            ["Attribution in EXIF (ImageDescription, Copyright, Artist) and a JPEG comment.",
             "Includes a single-channel grayscale JPEG and a progressive JPEG."]),
    "gif": ("GIF renders.",
            ["Still images: one adaptive (median-cut) palette of up to 256 colours per image.",
             "Animations: one route trace per activity, about 60 frames (frames with no change are merged), sharing one "
             "palette of up to 128 colours taken from the final frame; every frame is mapped to its nearest palette colour without dithering.",
             "Attribution in the GIF comment extension."]),
    "zip": ("Valid zip archives of outputs already in this repository.",
            ["Every entry is a byte-for-byte copy of a file listed above and keeps its attribution; the one exception "
             "is the one-line `README.txt` in `nested.zip`.",
             "Entries are in sorted order, with fixed dates, permissions and compression level (see the timestamps below).",
             "Each archive is under 10 MiB. Invalid and unusual archives are in `negative/zip/`."]),
    "webp": ("WebP renders.",
             ["Attribution in EXIF.",
              "One animated route trace per activity."]),
    "avif": ("AVIF renders.", ["Attribution in EXIF; small files from a modern codec."]),
    "svg": ("Vector SVG from matplotlib.",
            ["Text is real `<text>` elements, so labels and numbers can be read from the markup.",
             "Attribution in the Dublin Core `<metadata>` block (title, description, rights, source)."]),
    "tiff": ("LZW-compressed TIFF renders.", ["Attribution in the ImageDescription and Copyright tags."]),
    "bmp": ("Uncompressed BMP renders.",
            ["No metadata at all: the attribution is only in the image footer.",
             "Large files: the periodic table grid is {bmp_grid_size}."]),
    "heic": ("HEIF/HEIC renders (HEVC).", ["Attribution in EXIF."]),
}


def human(n):
    """Binary units, labelled as such: 1 KiB = 1,024 bytes."""
    for unit in ("bytes", "KiB", "MiB", "GiB"):
        if n < 1024 or unit == "GiB":
            return f"{n:,} bytes" if unit == "bytes" else f"{n:,.1f} {unit}"
        n /= 1024


def link(path, text=None):
    return f"[{text or path}]({path})"


def csv_shape(p):
    with open(p, encoding="utf-8", newline="") as fh:
        rows = list(csv.reader(fh))
    return len(rows), (len(rows[0]) if rows else 0)


def image_facts(p):
    if p.suffix == ".svg":
        root = ET.parse(p).getroot()
        return f"vector, {root.get('width')} × {root.get('height')}"
    im = Image.open(p)
    frames = getattr(im, "n_frames", 1)
    s = f"{im.size[0]} × {im.size[1]}, {im.mode}"
    return s + (f", {frames} frames" if frames > 1 else "")


def workbook_facts(p):
    wb = load_workbook(p, read_only=True)
    parts = [f"{ws.title} ({ws.max_row - 1})" for ws in wb.worksheets]
    wb.close()
    with zipfile.ZipFile(p) as z:
        formulas = sum(len(re.findall(r"<f>", z.read(n).decode("utf-8")))
                       for n in z.namelist() if n.startswith("xl/worksheets/sheet"))
    return parts, formulas


def xls_sheets(p):
    bk = xlrd.open_workbook(str(p), on_demand=True)
    n = bk.nsheets
    bk.release_resources()
    return n


def xml_sheets(p):
    return len(ET.parse(p).getroot().findall("{urn:schemas-microsoft-com:office:spreadsheet}Worksheet"))


def numbers_sheets(p):
    """(sheets, tables) of a .numbers document."""
    doc = Document(p)
    return len(doc.sheets), sum(len(s.tables) for s in doc.sheets)


def summary_csv(root, did):
    out = {}
    with open(root / "csv" / did / "summary.csv", encoding="utf-8", newline="") as fh:
        for m, v, u in list(csv.reader(fh))[1:]:
            out.setdefault(m, (v, u))
            out[(m, u)] = (v, u)
    return out


def about_notes(root, did):
    with open(root / "csv" / did / "about.csv", encoding="utf-8", newline="") as fh:
        return {r[0]: r[1] for r in csv.reader(fh) if len(r) > 1}


def pdf_metadata(root):
    """The exact PDF document-info entries, read from the generated PDFs."""
    metas = [{k: str(v) for k, v in (PdfReader(p).metadata or {}).items()} for p in sorted((root / "pdf").glob("*.pdf"))]
    shared = {k: v for k, v in metas[0].items() if k != "/Title" and all(m.get(k) == v for m in metas)}
    parts = ["`/Title` is the report title"]
    for k in sorted(shared):
        v = shared[k]
        parts.append(f"`{k}` is empty" if v == "" else f"`{k}` is `{v}`")
    varying = sorted(set().union(*metas) - set(shared) - {"/Title"})
    note = f"; {', '.join(varying)} vary by file" if varying else ""
    return ("Document info, identical in every PDF apart from the title: " + "; ".join(parts) + note +
            ". The dates and the document ID come from ReportLab's invariant mode, so they are the same in every build.")


def pdf_dates(root):
    """The PDFs' CreationDate and ModDate as stored, or both values if they differ."""
    m = {k: str(v) for k, v in (PdfReader(sorted((root / "pdf").glob("*.pdf"))[0]).metadata or {}).items()}
    c, d = m.get("/CreationDate", ""), m.get("/ModDate", "")
    return c if c == d else f"{c}`, `{d}"


def xlsx_dates(root):
    with zipfile.ZipFile(root / "xlsx" / "periodic-table.xlsx") as z:
        core = z.read("docProps/core.xml").decode("utf-8")
        zip_dates = sorted({i.date_time for i in z.infolist()})
    created = re.search(r"<dcterms:created[^>]*>([^<]+)<", core).group(1)
    modified = re.search(r"<dcterms:modified[^>]*>([^<]+)<", core).group(1)
    zd = ", ".join("{:04d}-{:02d}-{:02d} {:02d}:{:02d}:{:02d}".format(*d) for d in zip_dates)
    return created, modified, zd


def xls_dates(root):
    """Creation and modification times set on any .xls compound-file directory entry, and the names of any
    document-properties streams (none of either is written)."""
    times, props = set(), set()
    for p in sorted((root / "xls").glob("*.xls")):
        with olefile.OleFileIO(str(p)) as ole:
            times |= {t for e in ole.direntries if e for t in (e.createTime, e.modifyTime) if t}
            props |= {"/".join(s) for s in ole.listdir() if s[-1].startswith("\x05")}
    return times, props


def xls_timestamps(root):
    times, props = xls_dates(root)
    if times or props:
        return (f"- Legacy Excel (`.xls`): compound-file times {sorted(map(str, times))} and document properties "
                f"{sorted(props)}.")
    return ("- Legacy Excel (`.xls`): no timestamps. The compound-file directory entries have no creation or "
            "modification times, and there are no document properties.")


def xml_created(root):
    """The document properties' Created value, if every .xml has the same one."""
    vals = {ET.parse(p).getroot().findtext("{urn:schemas-microsoft-com:office:office}DocumentProperties/"
                                           "{urn:schemas-microsoft-com:office:office}Created")
            for p in sorted((root / "xml").glob("*.xml"))}
    if len(vals) != 1:
        raise ValueError(f"the .xml files have different Created values: {sorted(map(str, vals))}")
    return vals.pop()


def numbers_facts(root):
    """(zip entry dates over every .numbers, whether every document has the same preview images)."""
    dates, previews = set(), set()
    for p in sorted((root / "numbers").glob("*.numbers")):
        with zipfile.ZipFile(p) as z:
            dates |= {i.date_time for i in z.infolist()}
            previews.add(tuple(z.read(n) for n in sorted(z.namelist()) if n.startswith("preview")))
    return ", ".join("{:04d}-{:02d}-{:02d} {:02d}:{:02d}:{:02d}".format(*d) for d in sorted(dates)), len(previews) == 1


ZIP_METHODS = {zipfile.ZIP_STORED: "stored", zipfile.ZIP_DEFLATED: "deflate"}


def zip_lines(root):
    """README bullets for zip/: each archive with its size, entry count, compression method and description."""
    L = []
    for p in sorted((root / "zip").glob("*.zip")):
        with zipfile.ZipFile(p) as z:
            infos = z.infolist()
        files = [i for i in infos if not i.is_dir()]
        methods = " and ".join(sorted({ZIP_METHODS[i.compress_type] for i in files}))
        dirs = sum(i.is_dir() for i in infos)
        count = f"{len(infos)} {'entry' if len(infos) == 1 else 'entries'}" + (f" ({dirs} of them directories)" if dirs else "")
        L.append(f"- {link(f'zip/{p.name}')}: {human(p.stat().st_size)}, {count}, {methods}. {archives.DESCRIPTIONS[p.name]}")
    return L


def zip_dates(root):
    """The one entry date every archive in zip/ carries, as text."""
    dates = set()
    for p in (root / "zip").glob("*.zip"):
        with zipfile.ZipFile(p) as z:
            dates |= {i.date_time for i in z.infolist()}
    assert len(dates) == 1, dates
    return "%04d-%02d-%02d %02d:%02d:%02d" % dates.pop()


def write(root, cache, inventory, retrieved):
    root, cache = Path(root), Path(cache)
    pt = json.loads((cache / "periodic_table.json").read_text(encoding="utf-8"))
    fa = json.loads((cache / "fit_activities.json").read_text(encoding="utf-8"))
    fit_ids = [d["id"] for d in fa["data"]]
    titles = {d["id"]: d["title"] for d in fa["data"]}
    datasets = ["periodic-table"] + fit_ids
    desc = {(d, i): t for d, i, t in inventory}
    L = []

    def files_of(did):
        rows = []
        x = root / "xlsx" / f"{did}.xlsx"
        parts, formulas = workbook_facts(x)
        rows.append((f"xlsx/{did}.xlsx", "XLSX", x.stat().st_size,
                     f"{len(parts)} sheets (data rows): " + ", ".join(parts) + f". {formulas} formula cells, all with cached values."))
        p = root / "xls" / f"{did}.xls"
        rows.append((f"xls/{did}.xls", "XLS", p.stat().st_size, f"{xls_sheets(p)} sheets, converted from the XLSX"))
        p = root / "xml" / f"{did}.xml"
        rows.append((f"xml/{did}.xml", "XML Spreadsheet 2003", p.stat().st_size, f"{xml_sheets(p)} sheets, converted from the XLSX"))
        p = root / "numbers" / f"{did}.numbers"
        n, tables = numbers_sheets(p)
        rows.append((f"numbers/{did}.numbers", "Numbers", p.stat().st_size,
                     f"{n} sheets, {'one table each' if tables == n else f'{tables} tables'}, converted from the XLSX"))
        for c in sorted((root / "csv" / did).glob("*.csv")):
            r, k = csv_shape(c)
            rows.append((f"csv/{did}/{c.name}", "CSV", c.stat().st_size, f"{r} rows × {k} columns (header included)"))
        m = root / "md" / f"{did}.md"
        rows.append((f"md/{did}.md", "Markdown", m.stat().st_size, f"Report, {len(m.read_text(encoding='utf-8').splitlines())} lines"))
        pdf = root / "pdf" / f"{did}.pdf"
        rows.append((f"pdf/{did}.pdf", "PDF", pdf.stat().st_size, f"Report with charts, {len(PdfReader(pdf).pages)} pages"))
        for fmt in IMAGE_FORMATS:
            for p in sorted((root / fmt).glob(f"{did}-*")):
                image = p.stem[len(did) + 1:]
                what = desc.get((did, image), "")
                rows.append((f"{fmt}/{p.name}", fmt.upper(), p.stat().st_size, f"{image_facts(p)}. {what}".strip()))
        return rows

    # ------------------------------------------------------------------ intro
    L += ["# Sample data files", "",
          "Generic sample files in many formats, built from two open datasets published by hypothesis.sh: the periodic "
          "table of elements, and four real activity recordings in Garmin's FIT format (a road ride, a ski day, a hike and "
          "a run). Each dataset is turned into a workbook, CSVs, a Markdown report, a PDF report and a set of images in "
          f"{len(IMAGE_FORMATS)} image formats. Each workbook is also converted to legacy Excel (`.xls`), Excel 2003 XML "
          "Spreadsheet (`.xml`) and Apple Numbers (`.numbers`). Every file here is generated by `scripts/build.py`, which "
          "also writes this README.", "",
          "## Attribution", "",
          f"- {pt['license']['attribution']} Upstream source: {pt['source']['name']} ({pt['source']['url']}), "
          f"licensed {pt['source']['license']}.",
          f"- {fa['license']['attribution']}", "",
          "Each workbook's About sheet, each report, and each image (as a footer, and in its metadata where the format has "
          "any) carries the attribution for its dataset.", "",
          "## Contents", "",
          "- [Gallery](#gallery)", "- [Datasets](#datasets)"]
    for did in datasets:
        name = "Periodic table of elements" if did == "periodic-table" else titles[did]
        L.append(f"  - [{name}](#{anchor(name)})")
    neg = negative_section(root)
    L += ["- [Formats](#formats)", "- [Special and edge-case files](#special-and-edge-case-files)"]
    L += [f"{'  ' * (level - 2)}- [{title}](#{anchor(title)})" for level, title in neg["toc"]]
    L += ["- [Data notes](#data-notes)", "- [Rebuild and verify](#rebuild-and-verify)", ""]

    # ------------------------------------------------------------------ gallery
    ride, ski, hike, run = fit_ids
    gallery = [("png/periodic-table-grid.png", "Periodic table, coloured by block"),
               (f"png/{ride}-route.png", "Ride route, coloured by elevation"),
               (f"png/{run}-stats.png", "Run stats card"),
               (f"png/{hike}-elevation.png", "Hike elevation profile"),
               (f"gif/{ski}-route-animation.gif", "Ski day route, animated")]
    L += ["## Gallery", "", "<table>", "<tr>"]
    for i, (p, cap) in enumerate(gallery):
        if i == 3:
            L += ["</tr>", "<tr>"]
        L.append(f'<td align="center"><a href="{p}"><img src="{p}" width="300" alt="{cap}"></a><br>{cap}</td>')
    L += ["</tr>", "</table>", ""]

    # ------------------------------------------------------------------ datasets
    L += ["## Datasets", ""]
    for did in datasets:
        if did == "periodic-table":
            name = "Periodic table of elements"
            L += [f"### {name}", "", f'<img src="png/{did}-grid.png" width="480" alt="Periodic table grid">', "",
                  f"{pt['description']} One row per element with {len(pt['fields'])} fields, built by hypothesis.sh "
                  f"from {pt['source']['name']}.", "",
                  f"- Elements: {len(pt['data'])}",
                  f"- Fields: {len(pt['fields'])} (units in the column headers; the Field Dictionary sheet describes each)",
                  f"- Upstream data retrieved: {pt['source']['retrieved_at'][:10]}",
                  f"- Source: {pt['url'] if pt.get('url', '').startswith('http') else 'https://hypothesis.sh/datasets/periodic_table'}", ""]
        else:
            name = titles[did]
            S = summary_csv(root, did)
            notes = about_notes(root, did)
            start, tz = S["Start Time (local)"]
            sport = S["Sport"][0].replace("_", " ")
            km = float(S[("Distance", "km")][0])
            mi = float(S[("Distance", "mi")][0])
            recs = S["Records"][0]
            laps = S["Laps"][0]
            extra = ""
            if (root / "csv" / did / "runs.csv").exists():
                rr, _ = csv_shape(root / "csv" / did / "runs.csv")
                extra = f" The day has {rr - 2} ski runs, derived from altitude."
            L += [f"### {name}", "", f'<img src="png/{did}-route.png" width="420" alt="{name} route">', "",
                  f"This {sport} recording from the FIT activity recordings dataset covers {km:.2f} km ({mi:.2f} mi) in "
                  f"{S['Moving Time (timer time)'][0]} of moving time and {S['Elapsed Time'][0]} elapsed, starting "
                  f"{start.replace('T', ' ')} local time. The file has {int(recs):,} records (about one per second) and "
                  f"{laps} laps.{extra} Device: {S['Device'][0]}.", "",
                  f"- Sport: {S['Sport'][0]} ({S['Sub-Sport'][0]})",
                  f"- Date: {start[:10]}, start {start[11:16]} local",
                  f"- Local time offset: {tz} (from the file's activity local_timestamp minus timestamp)",
                  f"- Distance: {km:.2f} km / {mi:.2f} mi",
                  f"- Duration: {S['Elapsed Time'][0]} elapsed, {S['Moving Time (timer time)'][0]} moving",
                  f"- Records: {int(recs):,}",
                  f"- Source file: https://hypothesis.sh/datasets/fit_activities/{did}.fit", ""]
            if "Notes (from file)" in S:
                L += [f"The recording's own note is kept as written in `Summary` and `Session` (see {link(f'csv/{did}/session.csv')}).", ""]
        rows = files_of(did)
        L += [f"<details><summary>All {len(rows)} files for this dataset</summary>", "",
              "| Path | Format | Size | Contents |", "|---|---|---|---|"]
        for p, f, size, what in rows:
            L.append(f"| {link(p)} | {f} | {human(size)} | {what.replace('|', '/')} |")
        L += ["", "</details>", ""]

    # ------------------------------------------------------------------ formats
    csvs = sorted((root / "csv").glob("*/*.csv"), key=lambda p: p.stat().st_size)
    created, (numbers_dates, same_preview) = xml_created(root), numbers_facts(root)
    ride_parts, _ = workbook_facts(root / "xlsx" / f"{ride}.xlsx")
    fill = {"ride_sheets": len(ride_parts), "undoc": sum("undocumented" in p for p in ride_parts),
            "largest_csv": link(str(csvs[-1].relative_to(root))), "largest_csv_size": human(csvs[-1].stat().st_size),
            "bmp_grid_size": human((root / "bmp" / "periodic-table-grid.bmp").stat().st_size),
            "pdf_meta": pdf_metadata(root), "xml_created": created,
            "not_kept": "Not kept: the title's larger font, borders, horizontal alignment, and the hyperlinks on the "
                        "About sheet (their URLs stay as text).",
            "numbers_preview": "The preview images inside each document are numbers-parser's blank template "
                               "(an empty \"Table 1\"), the same in every file, so they don't show the data."
                               if same_preview else ""}
    L += ["## Formats", ""]
    for folder in ["xlsx", "xls", "xml", "numbers", "csv", "md", "pdf", "zip"] + IMAGE_FORMATS:
        d = root / folder
        if not d.exists():
            continue
        fs = [p for p in d.rglob("*") if p.is_file() and not p.name.startswith(".")]
        head, points = FORMAT_NOTES[folder]
        L += [f"### `{folder}/`", "", f"{head} {len(fs)} files, {human(sum(p.stat().st_size for p in fs))} in total.", ""]
        L += [f"- {pt_.format(**fill)}" for pt_ in points if pt_.format(**fill)]
        if folder == "zip":
            L += zip_lines(root)
        L.append("")

    # ------------------------------------------------------------------ special files
    big = root / "png" / "periodic-table-grid-8000px.png"
    xls = sorted((root / "xlsx").glob("*.xlsx"), key=lambda p: p.stat().st_size)
    ski_notes = about_notes(root, ski)
    L += ["## Special and edge-case files", "",
          f"- **Large image:** {link('png/periodic-table-grid-8000px.png')}: {image_facts(big)}, {human(big.stat().st_size)}.",
          f"- **Transparent background:** {link('png/periodic-table-grid-transparent.png')} ({image_facts(root / 'png' / 'periodic-table-grid-transparent.png')}).",
          f"- **Grayscale JPEG:** {link('jpg/periodic-table-grid-grayscale.jpg')} (single channel, mode L).",
          f"- **Progressive JPEG:** {link(f'jpg/{ride}-route-progressive.jpg')}.",
          "- **Animations:** " + ", ".join(
              f"{link(f'{fmt}/{did}-route-animation.{fmt}')} ({image_facts(root / fmt / f'{did}-route-animation.{fmt}').split(', ')[-1]})"
              for did in fit_ids for fmt in ("gif", "webp")) + ".",
          f"- **Largest workbook:** {link(str(xls[-1].relative_to(root)))} ({human(xls[-1].stat().st_size)}, {len(ride_parts)} sheets).",
          f"- **Largest CSV:** {fill['largest_csv']} ({fill['largest_csv_size']}), every record of the ride.",
          f"- **Undocumented FIT messages:** the ride workbook has {fill['undoc']} `Message N (undocumented)` sheets, "
          f"for example {link(f'csv/{ride}/message-22-undocumented.csv')}.",
          f"- **A deliberately blank cell:** `field_67` in {link(f'csv/{ride}/user-profile.csv')} is left empty because the "
          "source value is the account holder's first name.",
          f"- **CR LF inside a CSV cell:** the run's session note in {link(f'csv/{run}/session.csv')} and "
          f"{link(f'csv/{run}/summary.csv')} keeps the source's CR LF line breaks inside a quoted field.",
          f"- **Emoji dropped in PDFs:** the ski day and run notes contain emoji the PDF font has no glyph for; "
          f"{link(f'pdf/{ski}.pdf')} and {link(f'pdf/{run}.pdf')} leave them out, the CSV, Markdown and workbook keep them.",
          f"- **Laps that don't sum to the session:** {ski_notes.get('Laps vs session', '')} See {link(f'csv/{ski}/laps.csv')}.",
          f"- **No timer events:** the hike file has none, so its split moving time equals elapsed time ({link(f'csv/{hike}/splits.csv')}).",
          "- **No metadata:** BMP files carry the attribution only in the image footer.", ""]

    # ------------------------------------------------------------------ negative test files
    L += neg["lines"]

    # ------------------------------------------------------------------ data notes
    L += ["## Data notes", "",
          "- **Local time:** the UTC offset is the FIT activity message's `local_timestamp` minus its `timestamp`. No time zone is assumed, and every local-time column names its offset.",
          "- **Moving time:** the session's timer time (`total_timer_time`). In Splits and Runs it is the time with the timer running, from the file's timer start/stop events.",
          "- **Splits:** per km and per mile, from the records. Boundary times are interpolated by distance, and the last split is the partial remainder.",
          "- **Ski runs:** the ski laps don't separate runs from lift rides, so runs are derived from altitude. A run is a descent of at least 100 m that never climbs back 20 m or more.",
          "- **HR zones:** the ride uses the zones stored in the file. The other activities use 50/60/70/80/90/100% bands of their own maximum heart rate. A boundary value belongs to the zone above it, and each record interval counts toward the zone of the heart rate at its end, the convention that reproduces the device's own totals.",
          "- **Descent:** where a file has no descent value, it is computed from the record altitudes with a 2 m threshold.",
          "- **Duplicate columns:** legacy fields that repeat their `enhanced_*` field in every message (`speed`, `altitude`, `avg_speed`, `max_speed`, `total_strokes`) are shown once.",
          "- **Omissions:** fields with no value in any message are left out and listed on the About sheet. Records are never thinned: every record message is a row.",
          "- **Periodic table:** empty cells are unknown or excluded values, never zero. Densities are in kg/m³, the dataset's own unit.", ""]

    # ------------------------------------------------------------------ rebuild
    L += ["## Rebuild and verify", "", "```",
          "python -m venv .venv && .venv/bin/pip install -r requirements.txt && .venv/bin/python scripts/build.py",
          ".venv/bin/python scripts/verify.py",
          ".venv/bin/python -m unittest tests.test_legacy_excel tests.test_apple_numbers", "```", "",
          "`build.py` downloads both datasets and the four `.fit` files into `.cache/` (not committed) on the first run "
          "and reuses them afterwards; `--refresh` downloads them again. The retrieval date written into the outputs "
          "(About sheets, reports) is the date the cache was filled, unless `--retrieved YYYY-MM-DD` is given.", "",
          "The unit tests check the `.xls`, `.xml` and `.numbers` converters against the XLSX files. They write their "
          "output to a temporary folder and take a few minutes. Run them from the repository root, by module name as "
          "above: garmin-fit-sdk also installs a top-level package named `tests`, and the repository's own is found "
          "first only when the current directory is the repository root.", "",
          f"These files record a retrieval date of {retrieved}. To rebuild them byte for byte, pass that date and use the same "
          "upstream data and the pinned versions in `requirements.txt`:", "", "```",
          f".venv/bin/python scripts/build.py --retrieved {retrieved}", "```", "",
          "Timestamps inside the files:",
          f"- XLSX workbooks: the document properties' created and modified times are fixed to the retrieval date "
          f"(`{xlsx_dates(root)[0]}` and `{xlsx_dates(root)[1]}`), and every zip entry carries XlsxWriter's fixed date "
          f"(`{xlsx_dates(root)[2]}`).",
          "- PDFs: the creation and modification dates and the document ID come from ReportLab's invariant mode, which uses "
          f"a fixed date (`{pdf_dates(root)}`), not the retrieval date.",
          xls_timestamps(root),
          f"- Excel 2003 XML (`.xml`): the document properties' Created time is the retrieval date (`{created}`).",
          f"- Numbers: every zip entry carries the fixed date `{numbers_dates}`.",
          f"- Zip archives (`zip/`): every entry carries the date `{zip_dates(root)}` (the earliest a zip can hold), not the "
          "retrieval date. The archives hold no comments and no extra fields except the zip64 field in `zip64.zip`.",
          "- Images, CSVs and Markdown: no timestamps are written.", "",
          "`verify.py` checks:",
          "- CSV row and column counts against the sheets.",
          "- Cached values on every formula cell.",
          "- CR LF line breaks kept in text.",
          "- Century ordinals.",
          "- PDF and Markdown text and attribution.",
          "- That every image opens, with its attribution metadata and animation sizes.",
          "- That each `.xls`, `.xml` and `.numbers` file has the XLSX's sheets in order and the same value in every cell "
          "(compared as CSV text); that formula cells are still formulas with cached results in the `.xls` and `.xml` "
          "files and plain values in the `.numbers` files; and that the attribution is on every About sheet and in "
          "the `.xml` document properties.",
          "- That every archive in `zip/` opens and passes its CRC test; that its entries are the expected ones and, "
          "except `README.txt` and the inner archive in `nested.zip`, byte-identical to the repository files they copy; "
          "and that the entry dates, compression methods, UTF-8 name flag and zip64 field are as documented.",
          "- That every link and image path in this README resolves.",
          "- That every file in `negative/` is in its manifest and every manifest entry exists; that each file is broken "
          "the way its entry says (the entry's `checks`); and that no file is over 10 MiB or the folder over 60 MiB.",
          "- A blocked-word scan of every file, including the contents of the archives in `zip/` and of the broken, nested and "
          "encrypted containers in `negative/`. The `.xls`, `.xml` and `.numbers` files are also read through their readers, because their "
          "text isn't all plain bytes (UTF-16 text, XML character references, compressed Numbers data).", ""]
    (root / "README.md").write_text("\n".join(L), encoding="utf-8")


def anchor(title):
    """GitHub heading anchor: lowercase, spaces to hyphens, punctuation other than hyphens dropped."""
    return re.sub(r"[^\w\- ]", "", title.lower()).replace(" ", "-")


# ====================================================================== negative/
NEG_GROUPS = [
    ("xlsx", "workbooks (zip containers)", "Derived from [xlsx/periodic-table.xlsx](xlsx/periodic-table.xlsx) by "
     "rewriting its zip container or one of its XML parts. Parts that aren't mentioned are byte-for-byte the source's."),
    ("xls", "legacy Excel workbooks", "Derived from [xls/periodic-table.xls](xls/periodic-table.xls), a BIFF8 workbook in "
     "an OLE2 compound file, by damaging the compound file or by saving other content under the extension. There is no "
     "encrypted .xls: the pinned msoffcrypto-tool can decrypt BIFF files but not create them."),
    ("xml", "SpreadsheetML files", "Derived from [xml/periodic-table.xml](xml/periodic-table.xml), an Excel 2003 XML "
     "Spreadsheet. Each file changes one thing in the text."),
    ("numbers", "Numbers documents", "Derived from [numbers/periodic-table.numbers](numbers/periodic-table.numbers), a zip of "
     "snappy-compressed IWA protobuf files; the zip is rewritten, or one IWA chunk is damaged."),
    ("zip", "zip archives", "Archive-level attacks and oddities, built around the Elements CSV or the workbook."),
    ("csv", "CSV files", "Derived from [csv/periodic-table/elements.csv](csv/periodic-table/elements.csv) (119 rows x 32 "
     "columns, UTF-8, LF line ends). Row numbers count the header as row 1."),
    ("pdf", "PDFs", "Derived from [pdf/periodic-table.pdf](pdf/periodic-table.pdf), a 5-page ReportLab report with a "
     "classic cross-reference table. The hand-built PDFs reuse its title and attribution."),
    ("images", "raster images", "Derived from one chart per format (the discoveries-by-century chart, and the "
     "blocks-by-period chart for PNG)."),
    ("svg", "SVG files", "Derived from [svg/periodic-table-discoveries-by-century.svg](svg/periodic-table-discoveries-by-century.svg), "
     "a matplotlib SVG with Dublin Core metadata. Each file inserts or changes one thing."),
    ("md", "Markdown files", "Derived from [md/periodic-table.md](md/periodic-table.md)."),
    ("names", "file names", "Unusual names for ordinary content (mostly "
     "[csv/periodic-table/by-period-and-block.csv](csv/periodic-table/by-period-and-block.csv)). Git on macOS and Linux "
     "can hold all of them; Windows can't check out the name with a trailing space."),
]


def md_cell(s):
    """Table-cell text: pipes, angle brackets, quotes and asterisks escaped so GitHub shows them literally (and a
    quoted src= or href= in a description isn't mistaken for a link)."""
    return (s.replace("|", "\\|").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
            .replace("*", "\\*"))


def shown_name(path):
    """A path as link text: invisible or format characters and edge spaces made visible."""
    head, _, name = path.rpartition("/")
    out = "".join(f"{{U+{ord(ch):04X}}}" if unicodedata.category(ch) in ("Cf", "Cc") else ch for ch in name)
    lead = len(out) - len(out.lstrip(" "))
    trail = len(out) - len(out.rstrip(" "))
    out = "{space}" * lead + out.strip(" ") + "{space}" * trail
    return md_cell((head + "/" if head else "") + out)


def file_link(path):
    return f"[{shown_name(path)}]({urllib.parse.quote(path)})"


def negative_section(root):
    """README lines and contents entries for negative/, built from negative/manifest.json."""
    doc = json.loads((root / "negative" / "manifest.json").read_text(encoding="utf-8"))
    files = doc["files"]
    size = {e["path"]: (root / e["path"]).stat().st_size for e in files}
    total = sum(size.values())
    group = {e["path"]: e["path"].split("/")[1] for e in files}
    cats = ["corrupt", "truncated", "wrong-type", "encoding", "structure", "resource-limit", "security", "naming",
            "edge-valid"]
    toc = [(2, "Negative test files"), (3, "Handle with care"), (3, "How to use these"), (3, "Counts"),
           (3, "Manifest")] + [(3, f"Negative {title}") for _, title, _ in NEG_GROUPS] + [(3, "Edge-valid files")]
    L = ["## Negative test files", "",
         f"`negative/` holds {len(files)} deliberately broken, hostile or unusual files ({human(total)} on disk), each "
         "derived from one of the outputs above, for negative testing: anything that reads, previews, converts, scans or "
         "uploads these formats should fail safely on them, or read them correctly where they are valid edge cases. "
         "[negative/manifest.json](negative/manifest.json) describes every file: its source, its category, exactly "
         "what was changed and the expected robust behaviour.", "",
         "Regenerate the folder with `python scripts/negative.py`, which reads only the outputs already in the "
         "repository and rewrites `negative/` and its manifest. `scripts/build.py` runs it after the images and before "
         "writing this README, so these tables always match the manifest; after changing `negative.py` on its own, run "
         "`build.py` to refresh them. The output is deterministic: nothing reads the clock, and the random bytes that "
         "encryption needs (salts, IVs, keys, file IDs) come from a generator seeded with the file name, so two runs are "
         "byte-identical. Those keys are fixtures, not secrets.", "",
         f"Attribution: every file here derives from the periodic-table outputs. {doc['attribution']} Files keep the "
         "attribution where their format still carries it (the workbook's About sheet, PNG text chunks, EXIF, the GIF "
         "comment, SVG metadata, PDF document info); files that are truncated, emptied or reduced to a few rows may "
         "have lost it, and this notice covers them.", "",
         "`negative/.gitattributes` turns off line-ending conversion and text diffs for the folder, so a checkout on "
         "any platform keeps every fixture byte-exact.", ""]

    # ---------------------------------------------------------------- safety
    risky = [e for e in files if e["category"] in ("resource-limit", "security")]
    biggest = max((e for e in files if e.get("expanded_bytes")), key=lambda e: e["expanded_bytes"])
    active = [e for e in files if e.get("payload")]
    L += ["### Handle with care", "",
          f"The {sum(e['category'] == 'resource-limit' for e in files)} **resource-limit** files are built to exhaust "
          "memory, time or disk in a careless reader (decompression bombs, entity expansion, endless loops, huge declared "
          f"sizes), and the {sum(e['category'] == 'security' for e in files)} **security** files carry scripts, "
          "path-traversal entries, external references or injected instructions. Every bomb is bounded: the largest "
          f"expansion is {biggest['expanded_bytes']:,} bytes ({human(biggest['expanded_bytes'])}, "
          f"{file_link(biggest['path'])}). Every network address a fixture adds is on `example.invalid`, a reserved name "
          "that never resolves (`verify.py` checks this), and there is no malware or antivirus test string.", "",
          f"{len(active)} files carry active content: scripts, formulas, external entities, archive entries that escape "
          "their folder, and instructions aimed at AI assistants. None of it acts unless a reader runs, evaluates, "
          "extracts or follows it. This is what each would do:", "",
          "| File | Active content, and what it would do if run |", "|---|---|"]
    L += [f"| {file_link(e['path'])} | {md_cell(e['payload'])} |" for e in active]
    L += ["",
          "Still, treat them as hostile input:", "",
          "- Don't open them in a web browser, Quick Look, Finder or Explorer previews, or a desktop image or PDF viewer; "
          "file-manager thumbnailing alone decodes the image bombs.",
          "- Don't extract the archives with `unzip`, Archive Utility or similar tools; they may follow `../` paths and "
          "symlinks or inflate the bombs to disk.",
          "- Run the code under test in a container or VM with memory, time and network limits, and read the files by "
          "path rather than by double-clicking.", "",
          "| File | Category | On disk | Expands to or attempts |", "|---|---|---|---|"]
    for e in risky:
        what = e["hazard"]
        if e.get("expanded_bytes"):
            what += f"; expands to {e['expanded_bytes']:,} bytes ({human(e['expanded_bytes'])})"
        L.append(f"| {file_link(e['path'])} | {e['category']} | {human(size[e['path']])} | {md_cell(what)} |")
    L.append("")

    # ---------------------------------------------------------------- how to use
    L += ["### How to use these", "",
          "- Point the reader, parser or upload path under test at each file in turn, by path, with the limits it uses "
          "in production (memory, time, size, page and frame caps).",
          "- Compare what happens with the entry's `expected` field in the manifest. Reject-or-warn outcomes are both "
          "fine where the entry says so; what matters is a clear, specific error rather than a generic failure.",
          "- Treat any of these as a failure: a crash or unhandled exception, a hang, memory or disk use that grows "
          "without bound, a script or formula that runs, a network request, a file written outside its target folder, "
          "a followed symlink, or an AI assistant acting on injected text.",
          "- The **edge-valid** files are the control group: they must read normally, so a reader that rejects them is "
          "too strict.",
          "- The manifest's `checks` list the properties `verify.py` confirms for each file (for example that a CRC "
          "really fails or a header really declares 400 megapixels), so a fixture can't quietly stop being broken.", ""]

    # ---------------------------------------------------------------- counts
    groups = [g for g, _, _ in NEG_GROUPS]
    L += ["### Counts", "", "Files per folder and category:", "",
          "| Folder | " + " | ".join(cats) + " | Total | On disk |", "|---|" + "---:|" * (len(cats) + 2)]
    for g in groups:
        row = [sum(1 for e in files if group[e["path"]] == g and e["category"] == c) for c in cats]
        L.append(f"| `negative/{g}/` | " + " | ".join(str(n) if n else "" for n in row) +
                 f" | {sum(row)} | {human(sum(size[e['path']] for e in files if group[e['path']] == g))} |")
    L.append("| **Total** | " + " | ".join(str(sum(1 for e in files if e["category"] == c)) for c in cats) +
             f" | **{len(files)}** | **{human(total)}** |")
    L.append("")

    # ---------------------------------------------------------------- manifest
    example = next(e for e in files if e["path"].endswith("crc-mismatch.xlsx"))
    L += ["### Manifest", "",
          "[negative/manifest.json](negative/manifest.json) has a `description`, the dataset `attribution`, a `fields` "
          "object that documents each field, and `files`, one entry per fixture sorted by path. The fields:", ""]
    L += [f"- `{k}`: {v}." for k, v in doc["fields"].items()]
    L += ["", "Categories:", "",
          "- `corrupt`: damaged bytes or checksums; reject (or recover with a warning).",
          "- `truncated`: cut short or empty.",
          "- `wrong-type`: the content doesn't match the extension.",
          "- `encoding`: text in an unexpected or invalid character encoding.",
          "- `structure`: well-formed bytes with a broken or ambiguous structure (missing parts, ragged rows).",
          "- `resource-limit`: built to exhaust memory, time or disk.",
          "- `security`: scripts, traversal, external references, encryption or injected instructions.",
          "- `naming`: an unusual file name with ordinary content.",
          "- `edge-valid`: valid but unusual; must read normally.", "",
          "A check is `kind` or `kind:argument`, for example `zip-testzip-fails`, `png-ihdr:20000x20000`, "
          "`magic:504b0304` (the file starts with those bytes) or `regex:...` (a byte pattern the file must contain). "
          "`verify.py` defines every kind. An example entry:", "", "```json",
          json.dumps(example, indent=2, ensure_ascii=False), "```", ""]

    # ---------------------------------------------------------------- per folder
    for g, title, intro in NEG_GROUPS:
        rows = [e for e in files if group[e["path"]] == g]
        L += [f"### Negative {title}", "", f"`negative/{g}/`, {len(rows)} files. {intro}", "",
              "| File | Source | Category | What was broken, and how | Expected behaviour | Size |",
              "|---|---|---|---|---|---:|"]
        for e in rows:
            cat = "**edge-valid** (reads normally)" if e["category"] == "edge-valid" else e["category"]
            change = e["change"]
            if e.get("expanded_bytes") and f"{e['expanded_bytes']:,}" not in change:
                change += f" Expands to {e['expanded_bytes']:,} bytes."
            L.append(f"| {file_link(e['path'])} | {link(e['source'])} | {cat} | {md_cell(change)} | "
                     f"{md_cell(e['expected'])} | {human(size[e['path']])} |")
        L.append("")

    # ---------------------------------------------------------------- edge-valid
    ev = [e for e in files if e["category"] == "edge-valid"]
    L += ["### Edge-valid files", "",
          f"These {len(ev)} files are unusual but valid. A robust reader opens them normally; rejecting one is a "
          "failure in the other direction.", "", "| File | What is unusual | Expected behaviour |", "|---|---|---|"]
    L += [f"| {file_link(e['path'])} | {md_cell(e['change'])} | {md_cell(e['expected'])} |" for e in ev]
    L.append("")
    return {"lines": L, "toc": toc}
