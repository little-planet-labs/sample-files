"""Rebuild every output from the hypothesis.sh datasets.

    python scripts/build.py              # download into .cache/ if needed, then regenerate everything
    python scripts/build.py --refresh    # download again first
    python scripts/build.py --retrieved 2026-12-02   # set the retrieval date written into the outputs

Outputs: xlsx/; xls/ and xml/ (legacy Excel, see legacy_excel.py) and numbers/ (Apple Numbers, see
apple_numbers.py), each converted from the finished .xlsx; csv/, md/, pdf/, the image folders (png/ jpg/ gif/
webp/ avif/ svg/ tiff/ bmp/ heic/), zip/ (valid zip archives of those outputs, see archives.py), negative/
(broken files derived from those outputs, see negative.py) and README.md, which indexes them.
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from apple_numbers import write_numbers  # noqa: E402
import archives  # noqa: E402
from common import CACHE, ROOT, download  # noqa: E402
import fit  # noqa: E402
import images  # noqa: E402
from legacy_excel import write_spreadsheetml, write_xls  # noqa: E402
import negative  # noqa: E402
import periodic  # noqa: E402
import readme  # noqa: E402
import reports  # noqa: E402
import sheets  # noqa: E402
from workbook_model import read_workbook  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--refresh", action="store_true", help="download the datasets again")
    ap.add_argument("--retrieved", help="retrieval date (YYYY-MM-DD) to record; default: the date the cache was filled")
    ap.add_argument("--out", default=str(ROOT), help="output root (default: the repository root)")
    args = ap.parse_args()
    out = Path(args.out)

    retrieved, fit_ids = download(refresh=args.refresh, retrieved=args.retrieved)
    print(f"datasets cached in {CACHE} (retrieved {retrieved})")

    xdir = out / "xlsx"
    xdir.mkdir(parents=True, exist_ok=True)
    periodic.build(CACHE / "periodic_table.json", xdir / "periodic-table.xlsx", retrieved)
    for fid in fit_ids:
        fit.build(CACHE / "fit_activities.json", fid, CACHE / "fit" / f"{fid}.fit", xdir / f"{fid}.xlsx", retrieved)
    print("workbooks written")

    (out / "md").mkdir(exist_ok=True)
    (out / "pdf").mkdir(exist_ok=True)
    for did in ["periodic-table"] + fit_ids:
        book = sheets.read_book(xdir / f"{did}.xlsx")
        sheets.export_csv(book, out / "csv" / did)
        if did == "periodic-table":
            dropped = reports.periodic_report(book, did, out / "md" / f"{did}.md", out / "pdf" / f"{did}.pdf")
        else:
            dropped = reports.fit_report(book, out / "csv", did, out / "md" / f"{did}.md", out / "pdf" / f"{did}.pdf")
        note = f" (left out of the PDF, no glyph: {' '.join(sorted(dropped))})" if dropped else ""
        print(f"{did}: csv, md, pdf written{note}")

    # The same workbooks in other spreadsheet formats, each converted from the finished .xlsx.
    for sub in ("xls", "xml", "numbers"):
        (out / sub).mkdir(exist_ok=True)
    for did in ["periodic-table"] + fit_ids:
        model = read_workbook(xdir / f"{did}.xlsx")
        write_xls(model, out / "xls" / f"{did}.xls")
        write_spreadsheetml(model, out / "xml" / f"{did}.xml")
        write_numbers(model, out / "numbers" / f"{did}.numbers")
        print(f"{did}: xls, xml, numbers written")

    inventory = images.render_all(CACHE, out / "csv", out)
    print(f"images written: {len(inventory)} images")
    zips = archives.build(out)
    print(f"zip archives written: {len(zips)}")
    neg = negative.build(out)
    print(f"negative test files written: {len(neg)}")
    readme.write(out, CACHE, inventory, retrieved)
    print("README.md written")


if __name__ == "__main__":
    main()
