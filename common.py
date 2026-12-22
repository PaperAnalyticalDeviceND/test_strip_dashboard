"""Shared utilities for building the FTS/XTS lot-testing dashboards.

This module does no network I/O and calls no MCP tools — it only transforms
files already sitting on disk (a downloaded .xlsx, downloaded photo bytes)
into the JSON blobs and final HTML a dashboard template needs. The calling
routine (a Claude agent, human or scheduled) is responsible for fetching the
spreadsheet and photos via the Drive/Sheets connector first.
"""
import base64
import hashlib
import os
import json
import re
import shutil
import struct
import sys
import subprocess
import tempfile
import zipfile
from collections import defaultdict
from datetime import datetime, timedelta
from xml.etree import ElementTree as ET

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

# Shown in each page's footer. Bump by hand: increment the part before the
# dot for a major change (new view, new data model, a redesign), the part
# after for a minor one (new filter/sort, copy edits, a bugfix). One shared
# version for both FTS and XTS -- they're the same "lot checking dashboard"
# project, built from this same module, and versioned separately from the
# unrelated sibling dashboard project's own counter.
DASHBOARD_VERSION = '1.12'

# While True, the public xylazine dashboard (xts.html) is replaced by an
# "under construction" notice, the hub card and landing-page figures for it are
# removed, and the progress tracker stops linking to it. The full dashboard is
# still built (the hub and tracker read their numbers from it) but is never
# published. Set to False only when the sheet corrections are done and the
# rebuilt dashboard has been approved for publishing.
XTS_UNDER_CONSTRUCTION = True

# While True (and XTS_UNDER_CONSTRUCTION is also True), the full xylazine dashboard IS published at xts.html as a
# DRAFT (watermark and banner in templates/xts_template.html, noindex), and the hub card links to it but is
# labeled "under construction". The hub still shows no xylazine figures and the progress tracker still does
# not link to it. To release: remove the watermark, banner and noindex from the template, relabel the hub card
# as live, then set XTS_UNDER_CONSTRUCTION = False (and delete this flag) and push and rebuild.
XTS_DRAFT_PAGE = True

# While True, the medetomidine dashboard (mts.html) is a DRAFT: its page carries a DRAFT watermark and
# banner (in templates/mts_template.html), the hub card links to it but is labeled "under construction",
# and the progress tracker does not link to it. To release it: remove the watermark and banner from the
# template, relabel the hub card as live (with stats), set this to False, then push and rebuild.
MTS_DRAFT = True

# Strips sold for carfentanil are not designed to detect fentanyl, so their
# fentanyl results (e.g. 0/N at 200 ng/mL) are not a performance measure. The
# FTS dashboard flags these lots, shows a banner, and leaves them out of the
# pooled rates and the performance ranking. Matched on brand or lot text
# ("Carfentanil", "carfentanyl", "carfent...").
NOT_FENTANYL_TARGET_RE = re.compile(r'carfent', re.I)


def is_carfentanil_strip(brand, lot=''):
    return bool(NOT_FENTANYL_TARGET_RE.search(f'{brand or ""} {lot or ""}'))


# ---------------------------------------------------------------------------
# xlsx parsing (stdlib only — no openpyxl/pandas dependency)
# ---------------------------------------------------------------------------

def col_num(letters):
    n = 0
    for c in letters:
        n = n * 26 + (ord(c) - ord('A') + 1)
    return n


def excel_serial_to_dt(s):
    """Returns None, not a crash, for anything that isn't a real date serial
    -- including adversarial or just malformed free-text cell values like
    "inf"/"Infinity"/"nan"/a huge number, all of which float() happily
    parses but datetime + timedelta cannot represent (OverflowError/
    ValueError). Every response sheet this project reads (FTS, XTS, the
    lot-intake form) is a text field anyone with form access can type into,
    so this needs to fail closed rather than take down the whole weekly
    build over one bad cell in one row."""
    try:
        serial = float(s)
        return datetime(1899, 12, 30) + timedelta(days=serial)
    except (TypeError, ValueError, OverflowError):
        return None


class SheetRow(list):
    """A data row that remembers its row number in the sheet (rows with an empty first cell are dropped)."""
    number = None


def cell_ref(col_index, row_number):
    """0-indexed column + sheet row number -> a cell name such as 'DM3'."""
    letters, n = '', col_index + 1
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return f'{letters}{row_number}'


def _flag(title, msg):
    """One warning annotation on the workflow run, also appended to the file named by UNRECOGNIZED_LOG;
    the workflow's last step fails the run when that file is not empty."""
    print(f'::warning title={title}::' + msg.replace('%', '%25'))
    log = os.environ.get('UNRECOGNIZED_LOG')
    if log:
        with open(log, 'a', encoding='utf-8') as fh:
            fh.write(msg + '\n')


def report_unrecognized(label, problems):
    """Flag cells the build could not understand. problems: (cell, lot, typed text) tuples."""
    for cell, lot, text in problems:
        # the text is free-form input: repr() keeps it on one line, so it cannot start a workflow command
        _flag('Unrecognized sheet wording',
              f'{label} response sheet, cell {cell} (lot {str(lot)[:30]!r}): unrecognized wording {str(text)[:60]!r}')


def contradictory_cells(row, row_number, level_cols, parse):
    """Interference answers for one substance that cannot both be right, as (cell, explanation).

    level_cols: [(mg/mL, column index)], highest concentration first. parse: the builder's result parser.
    Flagged: a follow-up reading "Negative at 2.0 mg/mL" when the 2.0 cell is not a negative; and a clear
    positive (no test line) at a concentration below one that reads negative. A blank or "did not test"
    cell is simply not tested and is never flagged by itself."""
    results = [(mg, c, str(row[c]).strip()) for mg, c in level_cols]
    parsed = [parse(text) for _, _, text in results]
    top_mg, top_col, top_text = results[0]
    out = []
    for i in range(1, len(results)):
        mg, col, text = results[i]
        if text.lower().startswith('negative at'):
            if not (parsed[0] and parsed[0]['reads_positive'] is False):
                out.append((cell_ref(col, row_number),
                            f'says {text[:40]!r}, but the {top_mg} mg/mL cell {cell_ref(top_col, row_number)} '
                            f'is {top_text[:60]!r}'))
        elif parsed[i] and parsed[i]['kind'] == 'positive':
            for j in range(i):
                if parsed[j] and parsed[j]['reads_positive'] is False:
                    out.append((cell_ref(col, row_number),
                                f'is positive at {mg} mg/mL, but the higher {results[j][0]} mg/mL cell '
                                f'{cell_ref(results[j][1], row_number)} is negative'))
                    break
    return out


def report_contradictions(label, problems):
    """problems: (cell, lot, explanation) tuples from contradictory_cells()."""
    for cell, lot, why in problems:
        _flag('Contradicting sheet entries', f'{label} response sheet, cell {cell} (lot {str(lot)[:30]!r}) {why}')


def parse_xlsx_sheet(xlsx_path, sheet_file='xl/worksheets/sheet1.xml'):
    """Return (header_row, data_rows) as lists of cell strings, 0-indexed.

    header_row is row 1 of the sheet (assumed single header row — verify
    against a fresh export if a source sheet's layout changes). data_rows is
    every subsequent row that has a non-empty first cell.
    """
    z = zipfile.ZipFile(xlsx_path)
    shared = []
    if 'xl/sharedStrings.xml' in z.namelist():
        # Every real Google Sheets xlsx export has this part. Some writers
        # (e.g. openpyxl, used only for local test fixtures) skip it
        # entirely and inline every string with t="inlineStr" instead --
        # tolerate that rather than crash, since inline strings are already
        # handled below regardless of whether this table exists.
        sst_root = ET.fromstring(z.read('xl/sharedStrings.xml'))
        for si in sst_root.findall(f'{NS}si'):
            texts = si.findall(f'.//{NS}t')
            shared.append(''.join(t.text or '' for t in texts))

    root = ET.fromstring(z.read(sheet_file))
    sheetdata = root.find(f'{NS}sheetData')
    rows = {}
    max_col = 0
    for row in sheetdata.findall(f'{NS}row'):
        r_idx = int(row.get('r'))
        cells = {}
        for c in row.findall(f'{NS}c'):
            ref = c.get('r')
            m = re.match(r'([A-Z]+)(\d+)', ref)
            col_idx = col_num(m.group(1))
            max_col = max(max_col, col_idx)
            t = c.get('t')
            v_el = c.find(f'{NS}v')
            is_el = c.find(f'{NS}is')
            if t == 's' and v_el is not None:
                val = shared[int(v_el.text)]
            elif t == 'str' and v_el is not None:
                val = v_el.text
            elif t == 'inlineStr' and is_el is not None:
                texts = is_el.findall(f'.//{NS}t')
                val = ''.join(tt.text or '' for tt in texts)
            elif v_el is not None:
                val = v_el.text
            else:
                val = None
            cells[col_idx] = val
        rows[r_idx] = cells

    def clean(v):
        return '' if v is None else str(v).strip()

    header = [clean(rows.get(1, {}).get(i)) for i in range(1, max_col + 1)]
    data_rows = []
    r = 2
    while r in rows or any(k > r for k in rows):
        if r not in rows:
            r += 1
            if r > max(rows) + 1:
                break
            continue
        if rows[r].get(1) in (None, ''):
            r += 1
            continue
        data_row = SheetRow(clean(rows[r].get(i)) for i in range(1, max_col + 1))
        data_row.number = r
        data_rows.append(data_row)
        r += 1
    return header, data_rows


def fix_numeric_id(s):
    """Sheets sometimes stores a lot number as a plain number (e.g. 2404191.0
    or, for a free-text "lot number" field on the feedback form, -2.0).
    Strip the trailing .0 so it displays like the text everyone actually
    typed -- the leading `-?` matters: a lot value of "-2" round-trips
    through Sheets' numeric storage as "-2.0", and the un-hyphenated regex
    only matched a plain digit string, silently leaving the .0 in place."""
    return re.sub(r'\.0$', '', s) if re.match(r'^-?\d+\.0$', s.strip()) else s


_CONTROL_CHARS_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')


def sanitize_text(s, max_len=800):
    """Defensive cleanup for a free-text form field before it's embedded in
    a dashboard's JSON blob: strip non-printable control characters (keeps
    \\n/\\t) a garbled or pasted input could contain, and cap length so one
    pathological entry can't bloat the page or blow out a layout. HTML/JS
    safety is handled separately by esc() at render time and
    embed_json_in_script() at embed time -- this only guards against
    garbage bytes and unbounded size."""
    if s is None:
        return ''
    s = _CONTROL_CHARS_RE.sub('', str(s)).strip()
    if len(s) > max_len:
        s = s[:max_len].rstrip() + '…'
    return s


_CLAUDE_RE = re.compile(r'\bclaude\b', re.I)
_CLAUDE_ASIDE_RE = re.compile(r'\s*\(\s*I (?:attached|uploaded|added)\b[^)]*\)', re.I)


def split_claude_notes(*fields):
    """Testers can address a sentence to the assistant that maintains the
    dashboard ("Claude, note this in the summary: ...") in any free-text
    notes field. Returns (claude_notes, plain_notes): claude_notes is a list
    of the sentences meant for the lot summary, with the "Claude, ...:"
    address and any "(I attached the photo)" aside removed; plain_notes is
    the remaining ordinary note text, so the same words are not also counted
    as a routine tester comment."""
    claude, plain = [], []
    for f in fields:
        text = (f or '').strip()
        m = _CLAUDE_RE.search(text)
        if not m:
            if text:
                plain.append(text)
            continue
        before, after = text[:m.start()].strip(), text[m.end():]
        colon = after.find(':')
        period = re.search(r'[.!?]', after)
        if colon != -1 and colon < 80 and (not period or colon < period.start()):
            after = after[colon + 1:]
        else:
            after = re.sub(r'^[\s,;:-]+', '', after)
        after = _CLAUDE_ASIDE_RE.sub('', after).strip()
        if before:
            plain.append(before)
        if after:
            claude.append(sanitize_text(re.sub(r'\s+', ' ', after)))
    return claude, plain


# ---------------------------------------------------------------------------
# Photo processing — macOS `sips` locally, ImageMagick/Pillow elsewhere (e.g.
# a Linux cloud sandbox where `sips` doesn't exist)
# ---------------------------------------------------------------------------

# JPEG segments dropped from every published photo: APP1 (EXIF incl. GPS,
# device model, timestamps, embedded thumbnail; also XMP), APP3-APP13 (IPTC
# and vendor blocks) and COM comments. Kept: JFIF (APP0), ICC colour profile
# (APP2), Adobe (APP14) and all the structural segments the image needs.
_JPEG_DROP = {0xE1} | set(range(0xE3, 0xEE)) | {0xEF, 0xFE}


def _exif_orientation(exif_payload):
    """Read the Orientation tag (0x0112) from an EXIF APP1 payload (the bytes
    after the 6-byte 'Exif' header), or None. Needed so stripping EXIF does not
    leave a phone photo displaying sideways when the resize tool kept the tag
    rather than rotating the pixels."""
    t = exif_payload
    if len(t) < 8:
        return None
    bo = '<' if t[:2] == b'II' else '>' if t[:2] == b'MM' else None
    if bo is None:
        return None
    off = struct.unpack(bo + 'I', t[4:8])[0]
    if off + 2 > len(t):
        return None
    n = struct.unpack(bo + 'H', t[off:off + 2])[0]
    for k in range(n):
        e = t[off + 2 + 12 * k: off + 14 + 12 * k]
        if len(e) < 12:
            break
        tag = struct.unpack(bo + 'H', e[:2])[0]
        if tag == 0x0112:
            return struct.unpack(bo + 'H', e[8:10])[0]
    return None


def strip_jpeg_metadata(path):
    """Rewrite a JPEG in place without EXIF/GPS/XMP/IPTC/comment segments,
    losslessly (the compressed image data is copied byte for byte). If the
    photo carried a non-default orientation, a minimal EXIF block holding only
    that one number is written back so it still displays upright. Every photo
    that goes on a public page must pass through this: resizing or
    re-encoding alone does not remove metadata."""
    with open(path, 'rb') as f:
        data = f.read()
    if data[:2] != b'\xff\xd8':
        raise RuntimeError(f'{path} is not a JPEG; cannot strip metadata')
    kept = bytearray()
    orientation = None
    i = 2
    while i + 4 <= len(data):
        if data[i] != 0xFF:
            kept += data[i:]          # malformed tail: copy unchanged rather than guess
            break
        marker = data[i + 1]
        if marker == 0xFF:            # fill byte
            i += 1
            continue
        if marker == 0xDA:            # start of scan: the rest is compressed data
            kept += data[i:]
            break
        if marker == 0x01 or 0xD0 <= marker <= 0xD9:   # standalone markers, no length field
            kept += data[i:i + 2]
            i += 2
            continue
        length = struct.unpack('>H', data[i + 2:i + 4])[0]
        seg = data[i:i + 2 + length]
        if marker == 0xE1 and seg[4:10] == b'Exif\x00\x00':
            orientation = _exif_orientation(seg[10:])
        if marker not in _JPEG_DROP:
            kept += seg
        i += 2 + length
    out = bytearray(b'\xff\xd8')
    if orientation and 2 <= orientation <= 8:
        payload = (b'Exif\x00\x00' + b'MM\x00\x2a' + struct.pack('>I', 8) + struct.pack('>H', 1)
                   + struct.pack('>HHI', 0x0112, 3, 1) + struct.pack('>HH', orientation, 0)
                   + struct.pack('>I', 0))
        out += b'\xff\xe1' + struct.pack('>H', len(payload) + 2) + payload
    out += kept
    with open(path, 'wb') as f:
        f.write(out)


def _is_heif(path):
    with open(path, 'rb') as fh:
        head = fh.read(12)
    return head[4:8] == b'ftyp' and head[8:12] in (b'heic', b'heix', b'heim', b'heis', b'hevc', b'hevx', b'mif1', b'msf1')


def _register_heif():
    """Teach Pillow to open HEIC files. False if pillow-heif is not installed."""
    try:
        from pillow_heif import register_heif_opener
    except ImportError:
        return False
    register_heif_opener()
    return True


def process_photo(raw_path, out_jpg_path, max_dim=480, quality=45):
    """Convert/resize a downloaded photo (HEIC/JPEG/PNG/...) to a small JPEG
    and return its base64 string. Raises on failure — the caller should
    decide whether a single bad photo should abort the whole build."""
    if shutil.which('sips'):
        return _process_photo_sips(raw_path, out_jpg_path, max_dim, quality)
    # The build server's ImageMagick/libheif cannot decode some iPhone HEIC files; pillow-heif
    # ships its own, newer decoder.
    if _is_heif(raw_path) and _register_heif():
        return _process_photo_pillow(raw_path, out_jpg_path, max_dim, quality)
    if shutil.which('magick') or shutil.which('convert'):
        return _process_photo_imagemagick(raw_path, out_jpg_path, max_dim, quality)
    return _process_photo_pillow(raw_path, out_jpg_path, max_dim, quality)


def _process_photo_sips(raw_path, out_jpg_path, max_dim, quality):
    r = subprocess.run(
        ['sips', '-s', 'format', 'jpeg', '-Z', str(max_dim), raw_path, '--out', out_jpg_path],
        capture_output=True, text=True,
    )
    if r.returncode != 0:
        raise RuntimeError(f'sips failed on {raw_path}: {r.stderr[:300]}')
    subprocess.run(['sips', '-s', 'formatOptions', str(quality), out_jpg_path], capture_output=True, text=True)
    strip_jpeg_metadata(out_jpg_path)
    with open(out_jpg_path, 'rb') as f:
        return base64.b64encode(f.read()).decode('ascii')


def _process_photo_imagemagick(raw_path, out_jpg_path, max_dim, quality):
    exe = 'magick' if shutil.which('magick') else 'convert'
    cmd = [exe, raw_path + '[0]', '-auto-orient', '-strip', '-resize', f'{max_dim}x{max_dim}>', '-quality', str(quality), out_jpg_path]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0 or not os.path.exists(out_jpg_path):
        raise RuntimeError(f'{exe} failed on {raw_path}: {r.stderr[:300]}')
    strip_jpeg_metadata(out_jpg_path)
    with open(out_jpg_path, 'rb') as f:
        return base64.b64encode(f.read()).decode('ascii')


def _process_photo_pillow(raw_path, out_jpg_path, max_dim, quality):
    try:
        from PIL import Image
    except ImportError as e:
        raise RuntimeError(
            f'no photo-processing tool available (no sips, no ImageMagick, no Pillow) for {raw_path}'
        ) from e
    from PIL import ImageOps
    img = ImageOps.exif_transpose(Image.open(raw_path)).convert('RGB')
    img.thumbnail((max_dim, max_dim))
    img.save(out_jpg_path, 'JPEG', quality=quality)
    strip_jpeg_metadata(out_jpg_path)
    with open(out_jpg_path, 'rb') as f:
        return base64.b64encode(f.read()).decode('ascii')


def extract_drive_file_id(url):
    m = re.search(r'id=([a-zA-Z0-9_-]+)', url)
    return m.group(1) if m else None


def reconcile_photo_counts(dashboard_data, photos_by_lot, lotkey_fn):
    """Overwrite each lot's n_photos with the actual number of photos that
    will appear in its gallery. build_dashboard_data() counts raw photo
    references from the sheet; build_photos_by_lot() then drops references
    whose file isn't on disk and collapses duplicate-content uploads. Without
    this reconciliation the "N photos" badge can promise more than the
    gallery delivers when it's clicked.

    Also reconciles n_photos_packaging/n_photos_strip the same way, from
    each photo dict's 'kind' tag (set in build_photos_by_lot()) -- the
    lot-checking progress tracker needs to know packaging and strip photos
    were counted separately, not just that some photo exists."""
    for lot in dashboard_data['lots']:
        key = lotkey_fn(lot['brand'], lot['lot'])
        photos = photos_by_lot.get(key, [])
        lot['n_photos'] = len(photos)
        lot['n_photos_packaging'] = sum(1 for p in photos if p.get('kind') == 'packaging')
        lot['n_photos_strip'] = sum(1 for p in photos if p.get('kind') == 'strip')


# ---------------------------------------------------------------------------
# Hosted photos
# ---------------------------------------------------------------------------
# Each photo is processed once into a 1200 px JPEG (metadata stripped) and
# published as its own file next to the dashboards, e.g.
#   https://padproject.info/test_strip_dashboard/photos/v1/<name>.jpg
# The dashboard pages embed only a small thumbnail per photo and load the
# full-size file when someone opens it. Because a hosted file never changes,
# later builds reuse it instead of downloading and re-processing the original.
# To change the size or quality, bump the folder name (v1 -> v2): old files stay
# valid for old pages, and the next build regenerates everything at the new size.
HOSTED_PHOTO_SUBDIR = 'photos/v1'
HOSTED_PHOTO_DIM = 1200
HOSTED_PHOTO_QUALITY = 70
THUMB_DIM = 320
THUMB_QUALITY = 50


def hosted_photo_name(drive_id):
    """Published file name for a Drive file. A hash rather than the Drive ID itself,
    so the public site never lists the IDs of the lab's Drive files."""
    return hashlib.sha256(drive_id.encode('utf-8')).hexdigest()[:24] + '.jpg'


# Testers sometimes upload a PDF (a scan or several photos in one file) instead of an image. Each page
# becomes its own gallery photo. The page cap is only a guard against an unexpectedly huge upload.
PDF_MAX_PAGES = 10
PDF_RENDER_DPI = 150


def _is_pdf(path):
    with open(path, 'rb') as fh:
        return fh.read(5) == b'%PDF-'


def _render_pdf_pages(pdf_path, out_dir):
    """Rasterize a PDF with pdftoppm (poppler-utils); returns the page image paths in page order."""
    r = subprocess.run(
        ['pdftoppm', '-jpeg', '-r', str(PDF_RENDER_DPI), '-l', str(PDF_MAX_PAGES), pdf_path, os.path.join(out_dir, 'page')],
        capture_output=True, text=True,
    )
    pages = sorted((f for f in os.listdir(out_dir) if re.fullmatch(r'page-\d+\.jpg', f)),
                   key=lambda f: int(f[5:-4]))
    if r.returncode != 0 or not pages:
        raise RuntimeError(f'pdftoppm failed on {pdf_path}: {r.stderr[:300]}')
    return [os.path.join(out_dir, f) for f in pages]


def _write_hosted(source_path, hosted_path):
    tmp = hosted_path + '.part.jpg'
    try:
        process_photo(source_path, tmp, HOSTED_PHOTO_DIM, HOSTED_PHOTO_QUALITY)
        os.replace(tmp, hosted_path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def prepare_photo(drive_id, raw_dir, hosted_dir):
    """Make sure the hosted copy of an upload exists and return what the page needs.

    Returns a list with one {'h': <hosted file name>, 'thumb': <base64 thumbnail>, 'sha': <hash of
    the hosted file>} per photo (one for an image; one per page for a PDF), or None if the upload is
    neither already hosted nor present in raw_dir. Raises if the original is present but cannot be
    processed.

    If the hosted file already exists the original is not needed at all; the
    thumbnail is made from the hosted file. Further PDF pages are named <name>-p2.jpg, -p3.jpg, ...;
    page 1 is written last, so its presence means every page was written."""
    name = hosted_photo_name(drive_id)
    stem = name[:-len('.jpg')]
    hosted_path = os.path.join(hosted_dir, name)
    if not os.path.exists(hosted_path):
        raw = next((f for f in sorted(os.listdir(raw_dir)) if f.startswith(drive_id + '.')), None) \
            if os.path.isdir(raw_dir) else None
        if raw is None:
            return None
        os.makedirs(hosted_dir, exist_ok=True)
        raw_path = os.path.join(raw_dir, raw)
        if _is_pdf(raw_path):
            with tempfile.TemporaryDirectory() as tmp_dir:
                pages = _render_pdf_pages(raw_path, tmp_dir)
                for n in range(len(pages), 0, -1):
                    target = hosted_path if n == 1 else os.path.join(hosted_dir, f'{stem}-p{n}.jpg')
                    _write_hosted(pages[n - 1], target)
        else:
            _write_hosted(raw_path, hosted_path)
    extra = sorted((f for f in os.listdir(hosted_dir) if re.fullmatch(re.escape(stem) + r'-p\d+\.jpg', f)),
                   key=lambda f: int(f[len(stem) + 2:-4]))
    out = []
    for n in [name] + extra:
        path = os.path.join(hosted_dir, n)
        with open(path, 'rb') as fh:
            sha = hashlib.sha256(fh.read()).hexdigest()
        tmp_thumb = path + '.thumb.jpg'
        try:
            thumb = process_photo(path, tmp_thumb, THUMB_DIM, THUMB_QUALITY)
        finally:
            if os.path.exists(tmp_thumb):
                os.remove(tmp_thumb)
        out.append({'h': n, 'thumb': thumb, 'sha': sha})
    return out


def build_photos_by_lot(records, photos_dir, hosted_dir, lotkey_fn):
    """Photos for the dashboard's galleries, grouped by lot key.

    Every record's photos are made available as hosted files in hosted_dir (see
    prepare_photo) and each gallery entry carries only the hosted file name and a
    small embedded thumbnail. Photos whose hosted copy already exists need no
    original in photos_dir. Photos referenced by the sheet but found nowhere are
    skipped with a warning; if every available original fails to process the build
    aborts rather than publish a dashboard with no photos."""
    photos_by_lot = {}
    seen_hashes_by_lot = defaultdict(set)
    missing = []
    attempted = failed = skipped_dupes = 0
    for r in records:
        k = lotkey_fn(r['brand'], r['lot'])
        for p in r['photos']:
            fid = extract_drive_file_id(p['url'])
            if not fid:
                continue
            attempted += 1
            try:
                prepared = prepare_photo(fid, photos_dir, hosted_dir)
            except Exception as e:
                failed += 1
                print(f'WARN: photo {fid} failed to process: {e}', file=sys.stderr)
                continue
            if prepared is None:
                attempted -= 1
                missing.append(fid)
                continue
            for page in prepared:
                if page['sha'] in seen_hashes_by_lot[k]:
                    skipped_dupes += 1
                    continue
                seen_hashes_by_lot[k].add(page['sha'])
                photos_by_lot.setdefault(k, []).append({
                    'h': page['h'], 'thumb': page['thumb'],
                    'tester': r['name'], 'date': (r.get('test_dt') or r['dt']).strftime('%Y-%m-%d'), 'kind': p['kind'],
                })
    if missing:
        print(f'WARN: {len(missing)} photo(s) referenced in the sheet were not found in {photos_dir} or already hosted: {missing}', file=sys.stderr)
    if skipped_dupes:
        print(f'INFO: skipped {skipped_dupes} duplicate photo upload(s) (identical content within the same lot)', file=sys.stderr)
    if attempted > 0 and failed == attempted:
        raise RuntimeError(
            f'all {attempted} photo(s) on disk failed to process (0 succeeded) - '
            'this looks like a missing/broken image tool, not per-photo corruption; '
            'aborting rather than publishing a dashboard with zero photos'
        )
    return photos_by_lot


# ---------------------------------------------------------------------------
# Safe embedding into an HTML <script> tag
# ---------------------------------------------------------------------------

def extract_dashboard_data(dashboard_html_path):
    """Pull the whole embedded `const DATA = {...};` blob back out of an
    already-built dashboard HTML file (build_fts.py's/build_xts.py's own
    output). Used by build_hub.py (which only wants ['overall']) and
    build_progress.py (which wants the full ['lots'] list) so a lot's
    testing status is read once, from the one place it's actually
    computed, instead of being re-derived from the raw sheet a second
    time by a parallel parser that could drift from the real one."""
    html = open(dashboard_html_path, encoding='utf-8').read()
    m = re.search(r'const DATA = (.*?);\n', html)
    if not m:
        raise RuntimeError(f'could not find `const DATA = ...;` in {dashboard_html_path}')
    return json.loads(m.group(1))


def embed_json_in_script(json_obj):
    """json.dumps() a value for direct embedding inside a <script> tag.

    Two things a naive json.dumps + string-replace would get wrong:
    1. A literal "</script" inside a string value (e.g. someone's notes field)
       would prematurely close the surrounding <script> tag when the browser
       parses the HTML, regardless of it being "inside a JS string" — HTML
       tokenization doesn't know about JS string boundaries.
    2. Backslashes in the payload need doubling if this string is later used
       as a *replacement* string in re.sub (re.sub treats \\1 etc. specially)
       — callers using re.sub for injection should still do that themselves;
       this function only handles the HTML/script safety, not the regex one.
    """
    payload = json.dumps(json_obj)
    payload = re.sub(r'</(script)', r'<\\/\1', payload, flags=re.IGNORECASE)
    return payload


def inject_into_template(template_html, dashboard_data, photos_by_lot):
    """Fill a template's __DASHBOARD_DATA__ / __PHOTOS_DATA__ placeholders."""
    data_payload = embed_json_in_script(dashboard_data)
    photos_payload = embed_json_in_script(photos_by_lot)
    html = template_html.replace('__PHOTOS_DATA__', photos_payload, 1)
    html = html.replace('__DASHBOARD_DATA__', data_payload, 1)
    html = html.replace('__PHOTO_BASE__', HOSTED_PHOTO_SUBDIR + '/')
    return html
