"""Write the valid zip archives in zip/, made from outputs already in the repository.

    python scripts/archives.py

Every entry is a byte-for-byte copy of a generated file, stored under the same relative path it has in the
repository (except unicode-names.zip, which renames three files on purpose). Nothing new is invented except the
one-line README.txt inside nested.zip. build.py runs this after the images and before negative.py.

The output is deterministic: entries are written in sorted order, every entry has the date 1980-01-01 00:00:00
(the earliest date a zip can hold, so no clock and no retrieval date is involved), Unix permissions 0644 for files
and 0755 plus the directory flag for directories, create_system 3 (Unix), deflate level 9, no archive or entry
comments, and no extra fields except the zip64 field in zip64.zip.
"""
import shutil
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from common import IMAGE_FORMATS, ROOT  # noqa: E402

DATE = (1980, 1, 1, 0, 0, 0)
FILE_ATTR = 0o100644 << 16
DIR_ATTR = (0o40755 << 16) | 0x10    # Unix directory mode, plus the DOS directory flag
LEVEL = 9
PERIODIC, RUN = "periodic-table", "old-west-austin-deep-eddy-2026-05-03"
NESTED_README = "periodic-table.zip is the periodic table dataset archive, nested one level inside this archive.\n"
# One line each, used by the README.
DESCRIPTIONS = {
    "periodic-table.zip": "Every output of the periodic table dataset (xlsx, xls, xml, numbers, csv folder, md, pdf and "
                          "its images in every image format), under their repository paths.",
    f"{RUN}.zip": "Every output of the run dataset, the smallest of the four FIT datasets, under their repository paths.",
    "csv-all.zip": "The csv folders of all five datasets, with explicit directory entries.",
    "images-stored.zip": "The periodic table PNGs, stored without compression.",
    "nested.zip": "periodic-table.zip inside another archive, one level deep, next to a one-line README.txt.",
    "unicode-names.zip": "Three periodic table files under non-ASCII names (UTF-8 name flag set).",
    "zip64.zip": "One small file whose local header carries a zip64 extra field.",
}
# unicode-names.zip: archive name -> repository file
UNICODE_NAMES = {
    "tabla periódica/elementos.csv": "csv/periodic-table/elements.csv",
    "元素周期表/elements.md": "md/periodic-table.md",
    "élément/density.png": "png/periodic-table-density.png",
}
ZIP64_SOURCE = "csv/periodic-table/about.csv"


def dataset_files(root, did):
    """Relative paths of every output of one dataset: its files in xlsx/ xls/ xml/ numbers/ md/ pdf/, its csv folder,
    and its images in every image folder (named <dataset>-*.<ext>)."""
    rels = [f"{f}/{did}.{f}" for f in ("xlsx", "xls", "xml", "numbers", "pdf")] + [f"md/{did}.md"]
    rels += [p.relative_to(root).as_posix() for p in (root / "csv" / did).glob("*.csv") if not p.name.startswith(".")]
    for fmt in IMAGE_FORMATS:
        rels += [p.relative_to(root).as_posix() for p in (root / fmt).glob(f"{did}-*.{fmt}")
                 if not p.name.startswith(".")]
    return sorted(rels)


def _info(name, method):
    zi = zipfile.ZipInfo(name, DATE)
    zi.compress_type = method
    zi.create_system = 3
    zi.external_attr = FILE_ATTR
    zi.compress_level = LEVEL   # zf.open() only takes the archive's level when given a name, not a ZipInfo
    return zi


def _copy(zf, name, src, method, **kw):
    with src.open("rb") as r, zf.open(_info(name, method), "w", **kw) as w:
        shutil.copyfileobj(r, w, 1 << 20)


def _write(path, entries, method=zipfile.ZIP_DEFLATED, dirs=()):
    """entries: {archive name: source Path}. dirs: explicit directory entry names (trailing slash)."""
    path.parent.mkdir(exist_ok=True)
    with zipfile.ZipFile(path, "w", method, compresslevel=LEVEL) as zf:
        items = [(d, None) for d in dirs] + list(entries.items())
        for name, src in sorted(items, key=lambda x: x[0]):
            if src is None:
                zi = zipfile.ZipInfo(name, DATE)
                zi.create_system = 3
                zi.external_attr = DIR_ATTR
                zf.writestr(zi, b"")   # a name ending in "/" is written as a stored directory entry
            else:
                _copy(zf, name, src, method)


def build(root=ROOT):
    """Write every archive into root/zip/. Returns the list of paths written."""
    out = root / "zip"
    out.mkdir(exist_ok=True)
    datasets = sorted(p.stem for p in (root / "xlsx").glob("*.xlsx"))
    files = lambda did: {r: root / r for r in dataset_files(root, did)}   # noqa: E731

    _write(out / "periodic-table.zip", files(PERIODIC))
    _write(out / f"{RUN}.zip", files(RUN))

    csvs = {p.relative_to(root).as_posix(): p for did in datasets for p in (root / "csv" / did).glob("*.csv")
            if not p.name.startswith(".")}
    _write(out / "csv-all.zip", csvs,
           dirs=["csv/"] + [f"csv/{did}/" for did in datasets])

    _write(out / "images-stored.zip",
           {p.relative_to(root).as_posix(): p for p in (root / "png").glob(f"{PERIODIC}-*.png")
            if not p.name.startswith(".")},
           method=zipfile.ZIP_STORED)

    nested = out / "nested.zip"
    with zipfile.ZipFile(nested, "w", zipfile.ZIP_DEFLATED, compresslevel=LEVEL) as zf:
        # sorted order: "README.txt" sorts before "periodic-table.zip"
        zf.writestr(_info("README.txt", zipfile.ZIP_DEFLATED), NESTED_README, compresslevel=LEVEL)
        # the inner archive is already compressed, so it is stored
        _copy(zf, "periodic-table.zip", out / "periodic-table.zip", zipfile.ZIP_STORED)

    _write(out / "unicode-names.zip", {n: root / r for n, r in UNICODE_NAMES.items()})

    with zipfile.ZipFile(out / "zip64.zip", "w", zipfile.ZIP_DEFLATED, compresslevel=LEVEL) as zf:
        _copy(zf, "about.csv", root / ZIP64_SOURCE, zipfile.ZIP_DEFLATED, force_zip64=True)

    return sorted(out.glob("*.zip"))


if __name__ == "__main__":
    for p in build():
        print(f"{p.name}: {p.stat().st_size:,} bytes")
