"""The OneNote layer everything else stands on: unpacking, parsing, sanitising, converting.

Nothing here decides what a page is or what it should be called — that is `identity.py` — and
nothing here writes markdown. This is the part that has to be right before any of that means
anything: getting the bytes out of the archive uncorrupted, and getting a parser that does not
fall over on them.

## The two on-disk formats

A `.one` file declares a format GUID in its header, and only one is documented:

    109add3f-911b-49f5-a5d0-1791edc8aed8   MS-ONESTORE. Parses.
    638de92f-a6d4-4bc1-9a36-b3fc2511a5b7   Undocumented. Does not.

Every field after the GUID belongs to a different layout, so a `638de92f` file parses as
nonsense rather than failing cleanly. Re-exporting the notebook as `.onepkg` (or Save As →
"OneNote 2010-2016 Section") writes it in the documented format.

## Unpacking, and why it is not libarchive

A `.onepkg` is a Microsoft CAB compressed with LZX. `_sections()` shells out to `cabextract`
and refuses to run without it, because the obvious Python route silently corrupts the data —
see that function. This is the single most consequential thing in this file: every layer above
it was, for a while, diagnosing damage that had already happened before the parser was handed
anything.

## The parser patches

`_PATCHES` rewrites thirteen exact excerpts of pyOneNote's source at import time. Five of them
bound values read from the file so a corrupt length cannot exhaust the machine, four recover
text or structure the library parses and then discards, and the rest keep a bad subtree from
failing an otherwise readable section. Each is anchored on a verbatim excerpt, which is why the
dependency is pinned to `pyOneNote==0.0.2`: a patch that no longer matches raises rather than
silently doing nothing.

Two are worth knowing about before reading any output:

**Patch 12** — `read()` returned `body[head]` without advancing the cursor, so every
multi-entry child list resolved to one id repeated. Single-`ObjectID` properties are correct
at head 0, which is exactly why images resolved and page structure did not. Every page body
this tool produced before that patch was in revision-store order rather than document order.

**Patch 13** — `get_properties` drops every property whose id it cannot name, and the three
links joining a page to its handwriting are unnamed. The strokes were parsed and then made
unreachable, one level above the fault the ink decoder documents.

## Password-protected sections

A locked section parses without error and yields nothing: `get_properties()` returns an empty
list while `get_files()` still reports its blobs, because the object declarations are encrypted
and the file-data store is not. That is indistinguishable from an empty section, so callers
raise `Encrypted` instead — the presence of `ObjectDataEncryptionKeyV2FNDX` nodes with no
object declarations is the tell. Sections in this state also report `SKIPPED Nxfiledata`, since
lengths read out of encrypted bytes fail the bounds checks.

There is no code fix. pyOneNote implements no decryption, and *unlocking* a section decrypts it
for that session only, so an export taken afterwards still carries the encrypted bytes. The
password must be removed (Password Protection → Remove Password) and the notebook re-exported.

## The memory cap

A corrupt length field makes the parser ask for more memory than the machine will give, and an
unbounded process is then killed by the kernel — losing every notebook after the bad section,
with an exit code the shell reports as success. `--max-memory-gb` caps the address space so the
allocation raises `MemoryError`, which the caller already treats as an unparseable section,
costing one section instead of the run.

The cap must sit below the machine's real ceiling, which is not its RAM — a cgroup or
overcommit limit will kill the process well below the installed total. A cap above the kill
point does nothing at all. It must also sit above what a genuine section needs: a section of
dense handwriting can want several gigabytes, and a cap below that loses real pages. Measure
before moving it in either direction.
"""
import datetime
import importlib.util
import os
import re
import shutil
import subprocess
import sys
from collections import defaultdict
from contextlib import contextmanager
from pathlib import Path


# A network share often needs the group to be able to edit what is written. That is a
# property of the destination, not of OneNote, so it is an option (`--umask 007`) and off by
# default. Never chmod a directory on such a share — it silently strips setgid.
SHARE_UMASK = None


@contextmanager
def share_umask():
    if SHARE_UMASK is None:
        yield
        return
    old = os.umask(SHARE_UMASK)
    try:
        yield
    finally:
        os.umask(old)


GUID = re.compile(r'\((\w{8}-\w{4}-\w{4}-\w{4}-\w{12}), (\d+)\)')
BAD = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


class Encrypted(Exception):
    """The section is password-protected, so there is nothing here to read."""


# Kept out of the body and clearly labelled, because it is machine-read text about the
# attachments rather than anything typed. A downstream reader can split on this line.
OCR_HEADING = (
    '\n\n## Recognised text\n\n'
    "> OneNote's OCR of the attachments above — **not typed**. Kept because the scans and\n"
    '> converted printouts carry no text layer of their own, so this is the only searchable\n'
    '> copy of what they say.\n\n')

# Objects the patched parser refused to read, appended to by patch 5 inside pyOneNote and
# drained per section by parse_pages(). A skipped object is silent data loss, so it is
# counted and reported rather than left to be assumed zero.
SKIPPED = []

# Non-empty when the section is password-protected. See "Password-protected sections".
ENCRYPTED = []

_PATCHES = [
    # 1. ArrayOfPropertyValues (0x10) — unimplemented upstream. MS-ONE 2.6.10: a count, a
    #    PropertyID, then that many PropertySets. `prid` is absent when the count is zero.
    #    The adjacent 0x11 branch calls a five-argument constructor with one argument and
    #    would throw the moment it were reached; fixed alongside.
    ("""            elif type == 0x10:
                raise NotImplementedError('ArrayOfPropertyValues is not implement')
            elif type == 0x11:
                self.rgData.append(PropertySet(file))""",
     """            elif type == 0x10:
                count, = struct.unpack('<I', file.read(4))
                if count:
                    PropertyID(file)
                self.rgData.append([
                    PropertySet(file, OIDs, OSIDs, ContextIDs, document)
                    for _ in range(count)])
            elif type == 0x11:
                self.rgData.append(
                    PropertySet(file, OIDs, OSIDs, ContextIDs, document))"""),

    # 2. Descending into children assumes every node type sets `self.data` with a `.ref`.
    #    Three node types reaching here do not: DataSignatureGroupDefinitionFND has no ref,
    #    and an unrecognised id leaves `data` unset entirely. Skipping that subtree recovered
    #    three whole sections, one of them 503 MB.
    ("""        current_offset = file.tell()
        if self.file_node_header.baseType == 2:
            self.children.append(FileNodeList(file, self.document, self.data.ref))""",
     """        if self.file_node_header.file_node_type == 'ObjectDataEncryptionKeyV2FNDX':
            _ENCRYPTED.append(1)
        current_offset = file.tell()
        if self.file_node_header.baseType == 2:
            _d = getattr(self, 'data', None)
            if _d is not None and hasattr(_d, 'ref'):
                try:
                    self.children.append(FileNodeList(file, self.document, _d.ref))
                except _BadFragment:
                    pass"""),

    # 11. The hex dump at its source. A four-bytes-of-length property is decoded as UTF-16 and
    #     falls back to `.hex()` on failure — but the failure is routine, not exceptional:
    #     single-byte text of odd length cannot be UTF-16, so a five-letter word comes back as
    #     ten hex characters. That silently hexed real text on **2,474 of 5,292 pages** — short
    #     words, labels and timestamps — because `_decode`'s salvage needs twelve characters
    #     and most of these are shorter. Trying UTF-8 first fixes it at the source.
    #     Binary still falls through to hex: latin-1 never raises, so the decision is made on
    #     whether the result is ASCII text, which is the only thing that distinguishes a short
    #     string from a short blob.
    ("""                        try:
                            propertyVal = self.rgData[i].Data.decode('utf-16')
                        except:
                            propertyVal = self.rgData[i].Data.hex()""",
     """                        try:
                            propertyVal = self.rgData[i].Data.decode('utf-16')
                        except Exception:
                            _raw = self.rgData[i].Data
                            try:
                                propertyVal = _raw.decode('utf-8')
                            except Exception:
                                _txt = _raw.decode('latin-1')
                                _ascii = sum(32 <= ord(_c) < 127 or _c in '\\r\\n\\t'
                                             for _c in _txt)
                                propertyVal = (_txt if _txt and _ascii >= len(_txt) * 0.9
                                               else _raw.hex())"""),

    # 5. The second unchecked seek. An object declaration jumps to its own `ref` to read a
    #    property set; when that reference is garbage the parse reads noise and dies far away
    #    with an impossible allocation or "rgPrids[i].type is not valid". Bounding the
    #    reference and containing a failed parse costs at most one object — `_SKIPPED` counts
    #    them so the loss is reported rather than assumed to be zero.
    ("""            current_offset = file.tell()
            if self.data.body.jcid.IsPropertySet:
                file.seek(self.data.ref.stp)
                self.propertySet = ObjectSpaceObjectPropSet(file, document)
            file.seek(current_offset)""",
     """            current_offset = file.tell()
            if self.data.body.jcid.IsPropertySet:
                _r = self.data.ref
                _end = _os.fstat(file.fileno()).st_size
                if _r.isFcrNil() or _r.stp + _r.cb > _end:
                    _SKIPPED.append('ref')
                else:
                    file.seek(_r.stp)
                    try:
                        self.propertySet = ObjectSpaceObjectPropSet(file, document)
                    except (ValueError, struct.error, MemoryError, OverflowError,
                            _BadFragment):
                        _SKIPPED.append('parse')
            file.seek(current_offset)"""),

    # 6. The third trusted count, and the one that survived a 2 GB cap. `Count` is 24 bits, so
    #    a desynced read asks for up to 16.7 million CompactIDs. Each is exactly 4 bytes of
    #    file, so a count needing more bytes than remain cannot be real — the bound comes from
    #    the format, not from a guess about plausible sizes.
    ("""class ObjectSpaceObjectStreamOfIDs:
    def __init__(self, file, document):
        self.header = ObjectSpaceObjectStreamHeader(file)
        self.body = []
        self.head = 0
        for i in range(self.header.Count):
            self.body.append(CompactID(file, document))""",
     """class ObjectSpaceObjectStreamOfIDs:
    def __init__(self, file, document):
        self.header = ObjectSpaceObjectStreamHeader(file)
        self.body = []
        self.head = 0
        _room = (_os.fstat(file.fileno()).st_size - file.tell()) // 4
        if self.header.Count > _room:
            _SKIPPED.append('ids')
            self.header.Count = 0
        for i in range(self.header.Count):
            self.body.append(CompactID(file, document))"""),

    # 7. The fourth trusted count, and the one that actually survived every earlier guard.
    #    Bounding the *reference* to a file-data object still leaves `cbLength` — an 8-byte
    #    length read from inside the object — free to demand more memory than the machine has.
    #    The enclosing chunk already declares its own size, so that is the bound.
    ("""        self.guidHeader, self.cbLength, self.unused, self.reserved = struct.unpack('<16sQ4s8s', file.read(36))
        self.FileData, = struct.unpack('{}s'.format(self.cbLength), file.read(self.cbLength))""",
     """        self.guidHeader, self.cbLength, self.unused, self.reserved = struct.unpack('<16sQ4s8s', file.read(36))
        _room = min(fileNodeChunkReference.cb,
                    _os.fstat(file.fileno()).st_size - file.tell())
        if self.cbLength > _room:
            _SKIPPED.append('filedata')
            self.cbLength = 0
        self.FileData, = struct.unpack('{}s'.format(self.cbLength), file.read(self.cbLength))"""),

    # 8. Rendering a CompactID looks its index up in the revision's id table and assumes it is
    #    there. A garbage index raises KeyError from __str__, which kills the whole section for
    #    one unreadable identity. Degrading to a marker is safe rather than lossy-by-stealth:
    #    parse_pages matches identities by GUID regex, so an unresolved one fails to match and
    #    its property is dropped, never misattributed to the wrong page.
    ("""    def __str__(self):
        return '<ExtendedGUID> ({}, {})'.format(
        self.document._global_identification_table[self.current_revision][self.guidIndex],
        self.n)""",
     """    def __str__(self):
        try:
            _guid = self.document._global_identification_table[
                self.current_revision][self.guidIndex]
        except KeyError:
            _SKIPPED.append('identity')
            return '<ExtendedGUID> (unresolved, {})'.format(self.n)
        return '<ExtendedGUID> ({}, {})'.format(_guid, self.n)"""),

    # 9. The last trusted length. `cb` is four bytes straight from the file, so a desynced read
    #    asks for up to 4 GB — and the value is later rendered with `.hex()`, which doubles it
    #    again. Nothing can be longer than the file that contains it.
    ("""class PrtFourBytesOfLengthFollowedByData:
    def __init__(self, file, propertySet):
        self.cb, = struct.unpack('<I', file.read(4))
        self.Data, = struct.unpack('{}s'.format(self.cb), file.read(self.cb))""",
     """class PrtFourBytesOfLengthFollowedByData:
    def __init__(self, file, propertySet):
        self.cb, = struct.unpack('<I', file.read(4))
        _room = _os.fstat(file.fileno()).st_size - file.tell()
        if self.cb > _room:
            _SKIPPED.append('length')
            self.cb = 0
        self.Data, = struct.unpack('{}s'.format(self.cb), file.read(self.cb))"""),

    # 10. The format's own integrity check, unused upstream. MS-ONESTORE 2.4.2 requires every
    #    FileNodeListFragment to open with uintMagic == 0xA4567AB1F5F7F4C4, and requires a
    #    reference to lie inside the file. Neither is verified, so one garbage reference sends
    #    the traversal into arbitrary bytes and every structure read after it is noise —
    #    surfacing much later as an impossible allocation or a read past EOF, with nothing to
    #    say where it began. Checking the magic turns that into a bounded, detectable loss.
    ("""class FileNodeList:
    def __init__(self, file, document, file_chunk_reference):
        file.seek(file_chunk_reference.stp)""",
     """class _BadFragment(Exception):
    \"\"\"A reference did not lead to a valid FileNodeListFragment.\"\"\"


class FileNodeList:
    def __init__(self, file, document, file_chunk_reference):
        _end = _os.fstat(file.fileno()).st_size
        if (file_chunk_reference.isFcrNil() or file_chunk_reference.cb <= 0
                or file_chunk_reference.stp + file_chunk_reference.cb > _end):
            raise _BadFragment('reference outside the file')
        file.seek(file_chunk_reference.stp)"""),

    ("""class FileNodeListHeader:
    def __init__(self, file):
        self.uintMagic, self.FileNodeListID, self.nFragmentSequence = struct.unpack('<8sII', file.read(16))""",
     """class FileNodeListHeader:
    MAGIC = b'\\xc4\\xf4\\xf7\\xf5\\xb1\\x7aV\\xa4'

    def __init__(self, file):
        raw = file.read(16)
        if len(raw) < 16:
            raise _BadFragment('fragment header past end of file')
        self.uintMagic, self.FileNodeListID, self.nFragmentSequence = struct.unpack('<8sII', raw)
        if self.uintMagic != FileNodeListHeader.MAGIC:
            raise _BadFragment('fragment magic mismatch')"""),

    # 3. A file-data reference is followed without checking it. `isFcrNil()` exists upstream and
    #    is called elsewhere, but not here, and nothing bounds the offset against the file, so a
    #    nil or out-of-range reference reads past EOF and raises struct.error.
    ("""        current_offset = file.tell()
        file.seek(self.ref.stp)
        self.fileDataStoreObject = FileDataStoreObject(file, self.ref)
        file.seek(current_offset)""",
     """        current_offset = file.tell()
        _end = _os.fstat(file.fileno()).st_size
        if self.ref.isFcrNil() or self.ref.stp + self.ref.cb > _end:
            self.fileDataStoreObject = None
        else:
            file.seek(self.ref.stp)
            self.fileDataStoreObject = FileDataStoreObject(file, self.ref)
        file.seek(current_offset)"""),

    # 4. `count` here is read straight from the file and used as a loop bound, so a garbage
    #    value builds a list of billions of entries and exhausts the machine. The stream it
    #    reads from holds a known number of ids; asking for more than exist is proof the
    #    value is garbage, not a bigger array. Observed: 1,154,680,619 against a stream of 1.
    #    The bound is what **remains** in the stream, not its whole length: with patch 12 the
    #    cursor advances, so ids are consumed in sequence and capping against the total would
    #    let one property eat the ids belonging to the next.
    ("""    @staticmethod
    def get_compact_ids(stream_of_context_ids, count):
        data = []
        for i in range(count):
            data.append(stream_of_context_ids.read())
        return data""",
     """    @staticmethod
    def get_compact_ids(stream_of_context_ids, count):
        count = min(count, len(stream_of_context_ids.body) - stream_of_context_ids.head)
        data = []
        for i in range(count):
            data.append(stream_of_context_ids.read())
        return data"""),

    # 12. The cursor that never moves, and the root cause of scrambled page bodies. `read()`
    #     returns `body[head]` and leaves `head` where it was, so every multi-entry
    #     ArrayOfObjectIDs resolves to **one id repeated** — a 24-child outline comes back as
    #     one child 24 times. Single-`ObjectID` properties are correct at head 0, which is
    #     exactly why images resolve and page structure does not. Measured on
    #     one section of structured notes: 391 of 391 multi-entry child lists were one id
    #     repeated; with the cursor advancing, none are. Upstream bug, pyOneNote FileNode.py:578.
    ("""    def read(self):
        res = None
        if self.head < len(self.body):
            res = self.body[self.head]
        return res""",
     """    def read(self):
        res = None
        if self.head < len(self.body):
            res = self.body[self.head]
            self.head += 1
        return res"""),

    # 13. `get_properties` drops every property whose id it cannot name — and the child lists
    #     joining a page to its handwriting are three of them (0x35d7, 0x3415, 0x3416). So the
    #     strokes are parsed and then made *unreachable*, one level up from the fault
    #     `ink.py` documents. The chain they carry is
    #     page -> positioned container (0x00060014) -> 0x0002003b -> stroke (0x00020047).
    #
    #     Kept **only where the value is a list of object ids**, which is what a tree walk
    #     needs. Keeping blob properties too would hex-encode the 4.9 MB of stroke paths in
    #     one section into the property dict, which is the same mistake that made `get_json`
    #     unusable — see parse_pages on why this file calls `get_properties()` instead.
    ("""        for i in range(self.cProperties):
            propertyName = str(self.rgPrids[i])
            if propertyName != 'Unknown':""",
     """        for i in range(self.cProperties):
            propertyName = str(self.rgPrids[i])
            if propertyName == 'Unknown' and isinstance(self.rgData[i], list):
                self._formated_properties[
                    'Unknown(0x{:04x})'.format(self.rgPrids[i].id)] = [
                        str(_v) for _v in self.rgData[i]]
            if propertyName != 'Unknown':"""),
]

# Patch 3 can legitimately leave `fileDataStoreObject` unset, and the collector that reads it
# assumes it is always there — so refusing a bad reference has to be handled at both ends.
_DOC_PATCHES = [
    ("""                    self._files[str(node.data.guidReference)]["content"] = node.data.fileDataStoreObject.FileData""",
     """                    if node.data.fileDataStoreObject is not None:
                        self._files[str(node.data.guidReference)]["content"] = node.data.fileDataStoreObject.FileData"""),

    # One blob is declared once per revision that referenced it, each declaration carrying a
    # different identity, and `_files[guid]["identity"] = ...` keeps only the last. Every page
    # pointing at an earlier identity then resolves to nothing. Accumulating them costs a list
    # per blob; see "Why an image needs every identity" in the module docstring.
    ("""                    self._files[guid]["identity"] = str(node.data.oid)""",
     """                    self._files[guid]["identity"] = str(node.data.oid)
                    self._files[guid].setdefault("identities", []).append(str(node.data.oid))"""),
]


def _patch_module(name, patches, extra=None):
    """Import `name` from pyOneNote with `patches` applied to its source, in memory.

    Patched here rather than in site-packages so the fixes travel with this file — a
    hand-edited virtualenv is not a fix anyone else can reproduce. Every patch anchors on an
    exact source excerpt and is fatal if it stops matching, so an upgrade cannot silently
    leave the parser unguarded.
    """
    spec = importlib.util.find_spec(name)
    src = Path(spec.origin).read_text()
    for i, (old, new) in enumerate(patches, 1):
        if old not in src:
            raise SystemExit(f'pyOneNote has changed — {name} patch {i} no longer applies')
        src = src.replace(old, new)
    module = importlib.util.module_from_spec(spec)
    module.__dict__.update(extra or {})
    sys.modules[name] = module
    exec(compile(src, spec.origin, 'exec'), module.__dict__)
    return module


def _patched_pyonenote():
    """Load pyOneNote with every patch applied, plus one behavioural change made here:
    unrecognised node types are all named 'Unknown' upstream, which makes ink
    indistinguishable from any other unsupported structure. Keeping the jcid gives something
    to correlate.
    """
    module = _patch_module('pyOneNote.FileNode', _PATCHES,
                           {'_os': os, '_SKIPPED': SKIPPED, '_ENCRYPTED': ENCRYPTED})

    for name in dir(module):
        cls = getattr(module, name)
        mapping = getattr(cls, '_jcid_name_mapping', None)
        if isinstance(mapping, dict):
            def _get(self, _m=mapping):
                return _m.get(self.jcid, f'Unknown(0x{self.jcid:08x})')
            for attr in ('get_jcid_name', 'jcid_name'):
                if hasattr(cls, attr):
                    setattr(cls, attr, _get)

    _patch_module('pyOneNote.OneDocument', _DOC_PATCHES)
    from pyOneNote.OneDocument import OneDocment
    return OneDocment


_HEX = re.compile(r'^(?:[0-9a-f]{2})+$')


def _decode(text: str, prop_name: str) -> str:
    """Recover text from the two ways pyOneNote mangles it.

    Both were found by chasing pages that came through with a title and nothing else, and
    both look like corruption rather than an encoding problem, which is why they survived
    several passes.

    1. `TextExtendedAscii` holds single-byte text, but the library decodes every string as
       UTF-16 — "09 August 2016" arrives as `㤰䄠杵獵⁴〲㘱`, byte pairs read as CJK code
       points. Re-encoding to UTF-16LE recovers the bytes exactly.
    2. Values carried by the four-bytes-of-length-followed-by-data property type arrived as a
       **hex dump**: `4a616e75617279...` decodes to "January ...".

    Case 2 is now fixed upstream by patch 11, which tries UTF-8 before falling back to hex, so
    this branch is a **safety net rather than the main path**. It was never adequate as the
    main path: the guard below needs twelve characters, and the common casualties were shorter
    than that — `4c756e6368` is "Lunch" and `31383a3136` is "18:16". Between them they left
    real text hexed on 2,474 of 5,292 pages, which is what makes a salvage heuristic the wrong
    place to solve an encoding problem.

    The guard stays because a salvage pass must not destroy anything: short real text can be
    all hex characters ("added", "facade"), so it wants an even length of at least 12 and an
    almost entirely printable result. A missed decode leaves hex visible; the reverse silently
    destroys real text.
    """
    if prop_name == 'TextExtendedAscii':
        text = text.encode('utf-16-le').decode('ascii', 'replace').replace('\x00', '')
    stripped = text.strip().lower()
    if len(stripped) >= 12 and len(stripped) % 2 == 0 and _HEX.match(stripped):
        try:
            candidate = bytes.fromhex(stripped).decode('latin-1')
        except ValueError:
            return text
        printable = sum(c.isprintable() or c in '\r\n\t' for c in candidate)
        if printable >= len(candidate) * 0.9:
            return candidate
    return text


def _clean(text: str) -> str:
    text = text.replace(chr(0), '').replace('\r', '\n')
    text = re.sub('[﻿   -]', ' ', text)
    text = re.sub(r'HYPERLINK "[^"]*"', '', text)
    return re.sub(r'[ \t]{2,}', ' ', text).strip()


def _safe(name: str, fallback: str) -> str:
    """A filename Windows, Obsidian and a typical network share will all accept.

    **The length cap applies to the stem, never the extension.** Callers pass whole filenames
    as well as page titles, and cutting `... 01.png` at 80 characters left `... 01.` — a
    trailing dot, which some filesystems and sync clients reject outright and which loses the
    file's type. Stripping
    dots before the cut is no use either: the cut is what creates the last one, so it has to
    run again afterwards.
    """
    clean = BAD.sub('-', name).strip().strip('.') or fallback
    stem, dot, ext = clean.rpartition('.')
    if not (dot and 0 < len(ext) <= 6 and ext.isalnum()):
        stem, dot, ext = clean, '', ''
    return (stem[:80 - len(dot + ext)].strip().strip('.') or fallback[:80]) + dot + ext




def _fm(value: str) -> str:
    """Flatten a value for a frontmatter field. A page title may contain a newline."""
    return re.sub(r'\s+', ' ', str(value)).strip()




def _to_pdf(data: bytes) -> bytes:
    """An XPS printout as PDF bytes. Raises if it cannot be converted.

    "Print to OneNote" output is stored as XPS, and on a corpus of any age it is not a
    sideshow — one migration turned up 2,063 printouts running to 57,429 pages, and little
    outside Windows opens an `.xps`, so as extracted they are unreadable blobs.

    Nothing is lost by writing the PDF instead of the original. The XPS draws its glyphs as
    outlines rather than text, so **neither form has a text layer** and neither is searchable
    without OCR; the PDF is simply the one that opens. The `.one` sources remain the
    originals either way.
    """
    import pymupdf
    doc = pymupdf.open(stream=data, filetype='xps')
    try:
        return doc.convert_to_pdf()
    finally:
        doc.close()


def _convert_one(path: str):
    """Worker: one XPS → a sibling PDF. Returns (path, error or None).

    Module level so it pickles for the pool, and it sets its own umask because that is
    per-process — a worker inheriting the default ignores `--umask`.
    """
    xps = Path(path)
    if SHARE_UMASK is not None:
        os.umask(SHARE_UMASK)
    try:
        xps.with_suffix('.pdf').write_bytes(_to_pdf(xps.read_bytes()))
    except Exception as e:
        return path, f'{type(e).__name__}: {str(e)[:60]}'
    return path, None


def _repoint(converted, log):
    """Point each page's `![[...]]` link at the PDF instead of the XPS.

    **Done here, in the parent, and grouped per markdown file.** Several `.xps` can share one
    page, so their links live in the same `.md`. Rewriting that file
    once per attachment from parallel workers is a read-modify-write race that silently drops
    a link, and the loss would look exactly like an image that never existed.

    Run over every converted file, not just this run's, so a run interrupted before repointing
    is repaired by the next one rather than leaving links pointing at an XPS forever.
    """
    by_md = defaultdict(list)
    for xps in converted:
        by_md[xps.parent.parent / (xps.parent.name[:-len('_files')] + '.md')].append(xps)

    n = 0
    for md, items in by_md.items():
        if not md.exists():
            continue
        text = original = md.read_text(errors='replace')
        for xps in items:
            text = text.replace(f'{xps.parent.name}/{xps.name}',
                                f'{xps.parent.name}/{xps.with_suffix(".pdf").name}')
        if text != original:
            md.write_text(text)
            n += 1
    log(f'  repointed {n} pages')


def convert_xps(out: Path, log, workers: int = 5) -> tuple:
    """Convert `.xps` already written under `out`, and repoint the markdown that links them.

    **The only place XPS is converted.** A full run calls this after its sections; `--convert-xps`
    calls it alone, for output extracted before it existed. `write_section` used to convert
    inline as well, one file at a time on the main thread — ~18/min against ~90/min on six
    cores — so the same job existed twice, at a fifth of the speed, in the copy that every
    normal extraction actually used.

    Idempotent twice over: a file whose PDF exists is skipped, and repointing re-runs over
    everything, so an interrupted run costs only what it had not reached. That is what makes it
    safe to call unconditionally at the end of a run.

    The work is **CPU-bound in MuPDF, not I/O-bound**, so it runs in a process pool; one
    process left five of six cores idle.

    Originals are **kept** — the source export holds them anyway, but deleting files is the
    caller's decision, so the reclaimable size is reported instead.
    """
    from concurrent.futures import ProcessPoolExecutor

    found = sorted(out.rglob('*.xps'))
    if not found:
        log('no .xps found — nothing to convert')
        return 0, 0, 0

    done = [x for x in found if x.with_suffix('.pdf').exists()]
    todo = [x for x in found if not x.with_suffix('.pdf').exists()]
    log(f'{len(found)} .xps — {len(done)} already converted, {len(todo)} to do '
        f'on {workers} workers')

    ok, bad = list(done), []
    if todo:
        with ProcessPoolExecutor(max_workers=workers) as pool:
            for i, (path, err) in enumerate(
                    pool.map(_convert_one, [str(x) for x in todo], chunksize=4), 1):
                if err:
                    bad.append(path)
                    log(f'  FAILED {Path(path).relative_to(out)}  {err}')
                else:
                    ok.append(Path(path))
                if i % 200 == 0:
                    log(f'  ...{i}/{len(todo)}')

    with share_umask():
        _repoint(ok, log)

    reclaimable = sum(x.stat().st_size for x in ok if x.exists())
    log(f'\nXPS  {len(ok)} converted, {len(bad)} failed, '
        f'{reclaimable / 1e9:.2f} GB of .xps now redundant (kept — delete when satisfied)')
    return len(ok), len(bad), reclaimable




def _sections(pkg: Path, work: Path, only=None):
    """Yield (section name, extracted path) for each .one inside a .onepkg (a CAB).

    **Unpacked with `cabextract`, not libarchive, and that is not a preference.** A `.onepkg` is
    a CAB compressed with **LZX**, and libarchive's LZX decoder returns the right number of bytes
    with the wrong values in them. Both produce a byte-identical *length* — 119,014,976 for
    one 119 MB section — while differing in 276,291 bytes, and carving CRC-checked PNGs out of
    each tells the story:

        libarchive   15 valid PNGs, 68 broken
        cabextract   83 valid PNGs,  0 broken

    On one corpus that cost 67 images across 18 documents, five of which were dropped
    entirely, and it looked like damage in OneNote — the bytes arrive corrupt before
    pyOneNote is handed anything, so every diagnosis upstream of here was chasing the wrong
    layer. A wrong-value-right-length fault is why the PNG chunk framing chained perfectly while
    every CRC failed, and why the affected images had exactly the size distribution of the
    healthy ones: it tracks compression-block boundaries, not files.
    """
    if not shutil.which('cabextract'):
        raise SystemExit(
            'cabextract is required to unpack .onepkg, and is not on PATH.\n\n'
            '    Debian/Ubuntu   sudo apt install cabextract\n'
            '    Fedora/RHEL     sudo dnf install cabextract\n'
            '    macOS           brew install cabextract\n'
            '    Windows         https://www.cabextract.org.uk/ (or use WSL)\n\n'
            'There is deliberately no fallback. libarchive is the obvious substitute and its '
            'LZX decoder corrupts the output silently, in a way indistinguishable from a bad '
            'export — stopping is better than that.')
    dest = work / 'sections'
    shutil.rmtree(dest, ignore_errors=True)
    dest.mkdir(parents=True, exist_ok=True)
    # `only` pulls just the named sections out of the cabinet. A `.onepkg` is ~1.2 GB of `.one`
    # and a caller wanting two of them should not pay to unpack nineteen.
    patterns = [f'*{s}.one' for s in only] if only else ['*.one']
    cmd = ['cabextract', '-q']
    for pat in patterns:
        cmd += ['-F', pat]
    r = subprocess.run(cmd + ['-d', str(dest), str(pkg)], capture_output=True, text=True)
    if r.returncode != 0 and not any(dest.rglob('*.one')):
        raise RuntimeError(f'cabextract failed on {pkg.name}: '
                           f'{(r.stderr or r.stdout).strip()[:200]}')
    for one in sorted(dest.rglob('*.one')):
        name = str(one.relative_to(dest)).replace('\\', '/')
        yield re.sub(r'\.one$', '', name, flags=re.I).replace('/', ' - '), one




def archives(source: Path, work: Path):
    """-> (packages, loose sections) under `source`, which may itself be one archive.

    **A source that yields nothing is an error, not an empty extract.** `rglob` on a path that
    happens to be a file returns nothing at all, so pointing `--source` at a single `.onepkg`
    — the obvious thing to try — reported a successful run of zero pages. That is the failure
    this tool exists to not have.

    Anything under `work` is excluded: that is where packages are unpacked, so a `work`
    directory inside `source` would otherwise have every section extracted a second time as a
    loose file.
    """
    if source.is_file():
        if source.suffix.lower() == '.onepkg':
            return [source], []
        if source.suffix.lower() == '.one':
            return [], [source]
        raise SystemExit(f'{source} is not a .onepkg or .one file.')
    if not source.is_dir():
        raise SystemExit(f'--source {source} does not exist.')
    packages = sorted(source.rglob('*.onepkg'))
    loose = [p for p in sorted(source.rglob('*.one')) if not p.is_relative_to(work)]
    if not packages and not loose:
        raise SystemExit(
            f'No .onepkg or .one files under {source}.\n'
            'Export from OneNote with File -> Export -> Notebook -> OneNote Package.')
    return packages, loose


def _now() -> str:
    return datetime.datetime.now().strftime('%Y-%m-%d %H:%M')


