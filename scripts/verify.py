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
import urllib.parse
import warnings
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import msoffcrypto  # noqa: E402
import olefile  # noqa: E402
from PIL import Image  # noqa: E402
import pillow_heif  # noqa: E402
from pypdf import PasswordType, PdfReader  # noqa: E402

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
for did in datasets:
    xp = ROOT / "xlsx" / f"{did}.xlsx"
    book = sheets.read_book(xp)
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
         ".bmp": [b"BM"], ".svg": [b"<?xml", b"<svg"]}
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

# 8. blocked words in every file (xlsx parts unzipped, PDF text and metadata, everything else as bytes; negative/
#    files through negative_hits, which also opens their broken and encrypted containers)
scanned, hits = 0, []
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
        if rel.startswith("negative/"):
            if negative_hits(p, data, neg_entries.get(rel, {})):
                hits.append(rel)
            continue
        blobs = [data]
        if fn.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                blobs += [z.read(n) for n in z.namelist()]
        if fn.endswith(".pdf"):
            r = PdfReader(p)
            blobs.append(("\n".join(pg.extract_text() or "" for pg in r.pages) + json.dumps(
                {k: str(v) for k, v in (r.metadata or {}).items()})).encode())
        if any(FORBID.search(b) for b in blobs):
            hits.append(str(p.relative_to(ROOT)))
check(not hits, f"blocked words found in {hits}")
print(f"Blocked-word scan: {scanned} files, hits: {hits or 'none'}")

print("\nRESULT:", "PASS" if not failures else "FAIL")
for f in failures:
    print("  -", f)
sys.exit(1 if failures else 0)
