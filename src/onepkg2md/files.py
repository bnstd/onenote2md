"""Extract every embedded file from a OneNote archive **structurally**, by its own record.

    onepkg2md-files --source ~/notebooks --out ~/attachments --manifest files.csv

The definitive extraction path for attachments, and the one every earlier approach went around.

`extract.py` reaches embedded files through pyOneNote's identity table (`get_files()`), which
is right for the common case and resolves a page's images to the page that holds them. For a
minority of page/file pairs that table resolves only to OneNote's ~1 KB "file attached" icon,
and the historical fallback was **carving**: find the `EmbeddedFileName` in the raw bytes, then
cut from the nearest magic signature to a guessed end. Carving is a guess at both ends and it
shows —

- the start is chosen by proximity, so a page can be handed its *neighbour's* document; on one
  corpus 140 of 212 distant carves turned out to be another page's file byte-for-byte;
- the end is guessed per format — a PDF carve stops at the first `%%EOF`, so an incrementally
  updated PDF comes out truncated, a few bytes short of the real file.

None of that is necessary. MS-ONESTORE stores each embedded file in a **FileDataStoreObject**:
a 16-byte header GUID, an explicit `cbLength`, 20 reserved bytes, the file data, 0-7 bytes of
padding, and a 16-byte footer GUID. Scanning for the header GUID and reading `cbLength` gives
**exact** boundaries, and the footer landing where the length says it should is the record
checking itself. On one 36 MB section: 296 of 296 non-empty records parse, zero unresolved,
29.3 MB of file data recovered.

So this does not carve, does not guess, and cannot hand one page another's file — because it
does not attribute at all. It answers "what files does this archive contain?" exactly, and
nothing else. Attribution to a page is `extract.py`'s job, deliberately separate, so that a
mistake in either cannot corrupt the other.

Files are named by SHA-1 of their contents and written once, so an attachment that appears on
forty pages costs one copy on disk. The manifest CSV records every occurrence — notebook,
section, byte offset, length, sniffed type, hash — so a caller can rebuild the mapping without
re-reading the archives.

Reads `.onepkg` and loose `.one`. Never writes anywhere but `--out` and `--manifest`.
"""
import argparse
import csv
import hashlib
import struct
import tempfile
from collections import Counter
from pathlib import Path

from . import onestore
from .onestore import _sections, archives, share_umask


HEADER_GUID = bytes.fromhex('e716e3bd65261145a4c48d4d0b7a9eac')
FOOTER_GUID = bytes.fromhex('22a7fb71790f0b4abb13899256426b24')
DATA_OFFSET = 36          # header GUID (16) + cbLength (8) + unused (4) + reserved (8)
MAX_PADDING = 8

SIGNATURES = [
    (b'%PDF-', '.pdf'), (b'\x89PNG\r\n\x1a\n', '.png'), (b'\xff\xd8\xff', '.jpg'),
    (b'GIF8', '.gif'), (b'BM', '.bmp'), (b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1', '.ole'),
    (b'PK\x03\x04', '.zip'), (b'{\\rtf', '.rtf'), (b'\x00\x00\x01\x00', '.ico'),
    (b'RIFF', '.riff'), (b'\x1f\x8b', '.gz'), (b'II*\x00', '.tif'), (b'MM\x00*', '.tif'),
]


def sniff(data):
    for magic, ext in SIGNATURES:
        if data.startswith(magic):
            return ext
    return '.bin'


def records(data):
    """Yield (offset, length, bytes) for every well-formed FileDataStoreObject.

    The footer is *searched for* in a short window rather than computed: padding runs 0-7
    bytes and is not a plain alignment of the absolute offset (observed 0,1,2,3,4,5,6,7 in
    roughly equal numbers on one section). Searching is both simpler and stricter — a record
    only counts if its declared length lands the footer where a footer actually is.
    """
    pos = 0
    while True:
        i = data.find(HEADER_GUID, pos)
        if i == -1:
            return
        pos = i + 16
        if i + DATA_OFFSET > len(data):
            continue
        cb, = struct.unpack_from('<Q', data, i + 16)
        if cb == 0 or cb > len(data):
            continue
        start = i + DATA_OFFSET
        end = start + cb
        if data.find(FOOTER_GUID, end, end + MAX_PADDING + 16) == -1:
            continue
        yield i, cb, data[start:end]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--source', required=True, help='folder searched for *.onepkg and *.one')
    ap.add_argument('--out', required=True, help='directory for extracted files')
    ap.add_argument('--manifest', required=True)
    ap.add_argument('--work', default=str(Path(tempfile.gettempdir()) / 'onepkg2md-files'),
                    help='scratch for unpacking (default: a onepkg2md-files/ under the '
                         'system temporary directory)')
    ap.add_argument('--umask', type=lambda v: int(v, 8), metavar='OCTAL',
                    help='umask for files written, e.g. 007 when a group needs write access '
                         'on a network share. Default: leave the process umask alone')
    args = ap.parse_args()
    if args.umask is not None:
        onestore.SHARE_UMASK = args.umask

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    work = Path(args.work)
    src = Path(args.source)

    rows = []
    seen = set()
    kinds = Counter()

    def harvest(notebook, section, path):
        data = path.read_bytes()
        n = 0
        for offset, cb, blob in records(data):
            sha = hashlib.sha1(blob).hexdigest()
            ext = sniff(blob)
            kinds[ext] += 1
            dest = out / f'{sha}{ext}'
            if sha not in seen:
                seen.add(sha)
                if not dest.exists():
                    dest.write_bytes(blob)
            rows.append({'notebook': notebook, 'section': section, 'offset': offset,
                         'bytes': cb, 'ext': ext, 'sha1': sha, 'path': str(dest)})
            n += 1
        print(f'  {notebook}/{section}: {n} records', flush=True)
        del data

    packages, loose = archives(src, work)
    with share_umask():
        for pkg in packages:
            print(f'### {pkg.name}', flush=True)
            for section, path in _sections(pkg, work):
                harvest(pkg.stem, section, path)
        for one in loose:
            harvest(one.parent.name, one.stem, one)

        # Written even when nothing was found: an empty manifest with a header row is a
        # result, and `rows[0].keys()` on no rows is a crash that reads like a parse failure.
        with open(args.manifest, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, fieldnames=['notebook', 'section', 'offset', 'bytes',
                                              'ext', 'sha1', 'path'])
            w.writeheader()
            w.writerows(rows)
    total = sum(r['bytes'] for r in rows)
    print(f'\n{len(rows)} records, {len(seen)} distinct files, {total/1e9:.2f} GB')
    print(dict(kinds.most_common()))


if __name__ == '__main__':
    main()
