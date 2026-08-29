"""Extract OneNote notebooks to markdown — one file per page, in OneNote's own order.

    onepkg2md --source ~/notebooks --out ~/markdown

Reads `*.onepkg` (a Microsoft CAB) and loose `*.one` sections. Writes one markdown file per
page OneNote shows, named `NNN <page title>.md`, with that page's attachments beside it in
`NNN <title>_files/` and linked inline as `![[...]]`.

**It classifies nothing.** Every page becomes a `.md`; nothing is merged into a PDF, routed by
section or skipped. That is deliberate and it is the lesson of an earlier version that did the
opposite: classification is a judgement that keeps improving, merging is a transform that
cannot be undone, and coupling them meant 368 pages carrying over a thousand characters of
typed text were rendered into PDFs because of the section they happened to sit in. Decide what
a page *is* downstream, from this output.

## The tree walk

The core of the extractor, and what an earlier version got wrong. Collecting every object that
carries a page's GUID into a flat bag and joining it gives revision-store declaration order —
arbitrary with respect to the page, which on any structured page separates every heading from
its own paragraph and strands the date mid-note. So the page tree is walked instead.

Three things about the walk are not obvious and all three were found by losing content:

**The object index must be section-wide, not per-page.** Two thirds of child references point
into a different object space than the page holding them, so grouping by space before walking
reaches almost nothing.

**Children are unioned across an object's declarations.** An object is declared once per
revision that touched it and the declarations disagree about children; taking the last dropped
nineteen of thirty blocks from one page. Unioning cannot duplicate anything, because the walk
dedupes on object id — it can only add nodes that would otherwise be reported unreachable.
**Text is not unioned**, and the difference matters: unioning the wording of a paragraph across
revisions puts every draft of a sentence into the note at once, while unioning the *shape* of
the tree only ever recovers something that was really there.

**Ink hangs off properties the parser drops before any caller sees them.** See `onestore.py`
patch 13. Without it the walk reaches zero strokes in a section holding four thousand.

## Which pages, what they are called, and how they nest

Answered before the walk, out of the archive, by `identity.py` — read that module first if you
are wondering why a page you expected is absent or named differently than the body suggests.
In short: superseded revisions are marked in the archive and are not emitted as pages; the
title is the one OneNote displays rather than the page's first rendered block; and sub-pages
are recorded with their parent instead of being flattened into the folder.

## Nothing is dropped silently

The failure this whole design guards against is content vanishing while the output still looks
complete, so every path that could lose something reports instead. Three markers can appear in
a page — a missing attachment, an undecoded ink stroke, a block the walk could not reach — and
three CSVs sit beside the output:

    unresolved.csv        attachment references whose bytes are not in the archive
    unplaced_spaces.csv   text in a space with no page node, and where it went
    superseded_text.csv   wordings replaced by a later revision of the same object

An empty result must never be able to mean the read failed. A password-protected section
raises rather than returning nothing, and an unreadable one is named in the run log.
"""
import argparse
import csv
import hashlib
import json
import os
import re
import sys
import tempfile
import traceback

try:                        # POSIX only; the cap is skipped on platforms without it
    import resource
except ImportError:         # pragma: no cover - Windows
    resource = None
from collections import Counter, defaultdict
from fnmatch import fnmatch
from pathlib import Path

from . import onestore
from .identity import page_list
from .ink import INK_PATH_PRID, STROKE_JCID, stroke_points, svg
from .files import sniff
from .onestore import (
    ENCRYPTED, SKIPPED, Encrypted, _clean, _decode, _fm, _now, _patched_pyonenote, _safe,
    _sections, archives, convert_xps, share_umask)

ID = re.compile(r'\(([0-9a-f-]{36}), (\d+)\)')

# Ordered deliberately: a node's own content before its structural children, so an outline
# element's text precedes the sub-outline hanging off it. Unnamed id-list properties (ink)
# are followed after these — see _children().
CONTENT = 'ContentChildNodesOfPageManifest'
STRUCT = 'StructureElementChildNodes'
ELEM = 'ElementChildNodesOfVersionHistory'
ORDERED = (CONTENT, STRUCT, ELEM)

TEXT_PROPS = ('RichEditTextUnicode', 'TextExtendedAscii')
STROKE_TYPE = f'Unknown(0x{STROKE_JCID:08x})'
ATTACHMENT_TYPES = ('jcidImageNode', 'jcidEmbeddedFileNode')
OUTLINE_TYPES = ('jcidOutlineElementNode', 'jcidOutlineNode', 'jcidOutlineGroup',
                 'jcidNumberListNode')

MAX_DEPTH = 80          # the graph has cycles through version history; `seen` bounds it too

# The cap exists to turn a corrupt length field's impossible allocation into a MemoryError
# `write_section` can catch, rather than an OOM kill that loses every notebook after it.
# **The default has to clear what a genuine section needs, and a section of dense handwriting
# needs a lot.** One section of 268 pages carrying 43,529 ink strokes failed outright at a 2 GB
# cap and took all 268 pages with it, while parsing cleanly at 6. So the cap is wrong in both
# directions: above the machine's real ceiling it is a silent no-op, and below what a real
# section needs it silently loses pages. Measure before moving it.

# A zip holding these is an XPS "printout", not an archive. Written as .xps so convert_xps
# turns it into a PDF — filing it as .zip files a document nobody can open.
XPS_MARKERS = (b'FixedDocumentSequence.fdseq', b'FixedDocSeq.fdseq')


def _index(properties):
    """-> {(space guid, n): [declaration, ...]} across the whole section.

    Section-wide on purpose. See "The tree walk" in the module docstring.
    """
    idx = defaultdict(list)
    for prop in properties:
        m = ID.search(str(prop.get('identity', '')))
        if m:
            idx[(m.group(1), m.group(2))].append(prop)
    return idx


def _refs(value):
    return ID.findall(str(value or ''))


def _children(declarations):
    """-> [(child id, indent bump)] for an object, **unioned across all its declarations**.

    A node's `ElementChildNodesOfVersionHistory` under an outline is its *nested* list, so
    descending there is one level of indent; its `ContentChildNodes...` is its own text and is
    not. `OutlineElementChildLevel` looks like it should answer this and does not — it arrives
    as a raw byte and reads `b'\x01'` on 1,675 of 1,677 outline elements in one section, so
    the tree is the only place the nesting actually lives.

    **The union is the whole point, and taking the last declaration instead was a real bug.**
    An object is declared once per revision that touched it, and the declarations disagree
    about children: one outline node on a structured page has three declarations, two listing
    five children and the last listing one. Taking the last dropped nineteen of that page's
    thirty blocks into the unreachable-blocks marker.

    Unioning cannot duplicate anything, because `walk` dedupes on object id, so a child named
    by two declarations is still visited once. It can only *add* nodes that would otherwise be
    reported unreachable, which is why it is safe in a way that picking a winner is not.

    Text is the opposite case and is **not** unioned — `walk` takes the last declaration for
    that. Unioning the wording of a paragraph across revisions puts every draft of a sentence
    in the note at once, including both spellings of a word the author corrected; unioning the
    *shape* of the tree only ever recovers something that was really there.
    """
    node = declarations[-1]
    nests = node['type'] in OUTLINE_TYPES
    out, seen = [], set()
    for declaration in declarations:
        val = declaration.get('val') or {}
        for key in ORDERED:
            bump = 1 if (key == ELEM and nests) else 0
            for cid in _refs(val.get(key)):
                if cid not in seen:
                    seen.add(cid)
                    out.append((cid, bump))
        for key, value in val.items():
            if key not in ORDERED and key.startswith('Unknown(0x'):
                for cid in _refs(value):
                    if cid not in seen:
                        seen.add(cid)
                        out.append((cid, 0))
    return out


def _offset(node):
    val = node.get('val') or {}

    def num(key):
        try:
            return float(str(val.get(key, '')).strip() or 0)
        except (TypeError, ValueError):
            return 0.0

    return (num('OffsetFromParentVert'), num('OffsetFromParentHoriz'))


def _text(node):
    """Text carried by one object, decoded through `onestore`'s salvage for mangled strings."""
    blob = json.dumps(node.get('val') or {}, default=str)
    out = []
    for name in TEXT_PROPS:
        for raw in re.findall(f'"{name}": "(.*?)(?<!\\\\)"', blob):
            try:
                text = _clean(_decode(json.loads(f'"{raw}"'), name))
            except Exception:
                continue
            if text:
                out.append(text)
    return out


def strokes_by_oid(path, OneDocment):
    """-> {(guid, n): [(x, y), ...]}, keyed by the stroke's own object id.

    Keyed per stroke rather than per page, so the walk can put each stroke where it was
    drawn. A page of handwriting still renders as one image —
    `_render` groups consecutive strokes — but a scribble in the margin of a typed page stays
    in the margin instead of being lumped into a page-wide drawing.

    The path blob is read from the raw property set rather than the property dict: patch 13
    keeps unnamed *id lists* only, precisely so 4.9 MB of stroke paths per section stays out
    of memory.
    """
    import pyOneNote.FileNode as FN   # after _patched_pyonenote() — see collect_strokes

    out, undecoded = {}, 0
    with open(path, 'rb') as f:
        doc = OneDocment(f)
        nodes = []
        OneDocment.traverse_nodes(doc.root_file_node_list, nodes,
                                  ['ObjectDeclaration2RefCountFND'])
        for node in nodes:
            if not hasattr(node, 'propertySet'):
                continue
            if node.data.body.jcid.jcid != STROKE_JCID:
                continue
            m = ID.search(str(node.data.body.oid))
            if not m:
                continue
            key = (m.group(1), m.group(2))
            body = node.propertySet.body
            for prid, data in zip(body.rgPrids, body.rgData):
                if prid.id != INK_PATH_PRID:
                    continue
                if not isinstance(data, FN.PrtFourBytesOfLengthFollowedByData):
                    continue
                points = stroke_points(data.Data)
                if len(points) > 1:
                    out[key] = points
                else:
                    undecoded += 1
    return out, undecoded


def walk(root, index, strokes, seen=None, depth=0, level=1, out=None):
    """Emit `(level, kind, payload)` for one page, in document order.

    `kind` is one of text / ocr / file / ink. `level` is the outline indent the format itself
    declares (`OutlineElementChildLevel`), carried down to the text nodes beneath it, so
    rendering does not have to infer nesting from walk depth — which counts structural hops
    that have nothing to do with how the page looks.
    """
    if out is None:
        out = []
    if seen is None:
        seen = set()
    if root in seen or depth > MAX_DEPTH:
        return out
    seen.add(root)
    declarations = index.get(root)
    if not declarations:
        return out
    node = declarations[-1]
    kind = node['type']

    if kind == STROKE_TYPE:
        points = strokes.get(root)
        out.append((level, 'ink', points) if points else (level, 'ink', None))
        return out

    bucket = 'ocr' if kind in ATTACHMENT_TYPES else 'text'
    for text in _text(node):
        out.append((level, bucket, text))

    if kind in ATTACHMENT_TYPES:
        val = node.get('val') or {}
        name = (str(val.get('EmbeddedFileName', '')).rstrip('\x00') or None
                if kind == 'jcidEmbeddedFileNode' else None)
        alt = _clean(str(val.get('ImageAltText', '')))
        for key in ('PictureContainer', 'EmbeddedFileContainer'):
            for ref in (val.get(key) or []):
                out.append((level, 'file', (str(ref), alt, name)))

    children = [(cid, bump, (index.get(cid) or [None])[-1])
                for cid, bump in _children(declarations)]
    # Sort only when every sibling declares a geometry offset — that is the level (title node
    # and top-level outlines) where OneNote records position. Sorting a set where some carry
    # no offset would push those to the front on a default of zero.
    if children and all(child is not None and 'OffsetFromParentVert' in (child.get('val') or {})
                        for _, _, child in children):
        children.sort(key=lambda triple: _offset(triple[2]))
    for cid, bump, _ in children:
        walk(cid, index, strokes, seen, depth + 1, level + bump, out)
    return out


def parse_section(path, OneDocment):
    """-> (pages, files_by_identity, note, unplaced). Raises `Encrypted` for a locked section.

    An empty result must never be able to mean the read failed, so a password-protected
    section raises rather than returning nothing — see `onestore.py`.
    """
    SKIPPED.clear()
    ENCRYPTED.clear()
    with open(path, 'rb') as f:
        doc = OneDocment(f)
        properties = doc.get_properties()
        files = doc.get_files()
    if ENCRYPTED and not properties:
        raise Encrypted(f'password-protected ({len(ENCRYPTED)} encryption-key nodes)')

    strokes, undecoded = strokes_by_oid(path, OneDocment)
    index = _index(properties)

    in_space = defaultdict(list)
    for key in index:
        in_space[key[0]].append(key)

    # Which spaces are pages, what OneNote calls them, and how they nest — from the archive,
    # before anything is walked or written. See `identity.py`.
    listing, identity_stats = page_list(properties)
    identified = {entry['space']: entry for entry in listing}

    # Walked in the order `identity` returns, which is OneNote's display order, so the `NNN`
    # prefix a caller sees matches the notebook it came out of. A page node whose space is not
    # in the listing is a superseded revision and is not written at all.
    pages = []
    for entry in listing:
        space = entry['space']
        key = next((k for k in in_space[space]
                    if index[k][-1]['type'] == 'jcidPageNode'), None)
        if key is None:
            continue
        seen = set()
        blocks = walk(key, index, strokes, seen)
        # Normalise the indent so the page's shallowest content sits at level 1. How many
        # structural hops separate a page node from its first paragraph varies by how the page
        # was built, so the absolute depth means nothing; only the difference between siblings
        # and their children does.
        floor = min((lvl for lvl, k, _ in blocks if k in ('text', 'ocr')), default=1)
        blocks = [(lvl - floor + 1, k, payload) for lvl, k, payload in blocks]

        created = ''
        for other in in_space[space]:
            for decl in index[other]:
                if decl['type'] != 'jcidPageMetaData':
                    continue
                created = created or str((decl.get('val') or {}).get(
                    'TopologyCreationTimeStamp', ''))

        # The title OneNote displays, from the page's own space. The page's first rendered
        # block is *not* the title even though it usually looks like one — on a scanned page
        # it is the scanner's filename, and on a page whose header opens with a date it is the
        # date, which renamed three pages in one section to the same day. It is kept as a
        # variant rather than discarded, because where the two disagree the rendered block is
        # occasionally the more descriptive of the two.
        title = entry['title']
        rendered = next((t for lvl, k, t in blocks if k == 'text'), '')
        variants = list(entry['title_variants'])
        if not title:
            title, rendered = rendered, ''
        if rendered and rendered != title and rendered not in variants:
            variants.append(rendered)
        # A title block is dropped from the body, not from the page: it becomes the H1. Only
        # the first occurrence, because a page may legitimately repeat its own title further
        # down, and only a block that really is a title — matching either the name OneNote
        # shows or the block the page renders as its heading.
        heads = {t for t in (title, rendered) if t}
        for i, (lvl, k, payload) in enumerate(blocks):
            if k == 'text' and payload in heads:
                blocks.pop(i)
                break

        # Text in this page's space the walk never reached: superseded revisions, and any
        # subtree a bad reference bounded away. Reported, never dropped.
        orphans = []
        for other in in_space[space]:
            if other in seen:
                continue
            for text in _text(index[other][-1]):
                if text and text not in orphans:
                    orphans.append(text)

        # An object declared more than once can carry *different text* in each declaration:
        # one page's object 18 reads as a full sentence in its first declaration and as a
        # two-word heading in its last four. Keeping the last is right — it is the current
        # wording, and emitting every revision is what puts every draft of a sentence into one
        # note. But a replaced wording is still something that was written, so it is recorded
        # rather than dropped — in a CSV beside the output, not in the page, because a note
        # ending in a list of its own drafts is clutter nobody would read.
        emitted = {payload for _, kind, payload in blocks if kind in ('text', 'ocr')}
        superseded = []
        for other in seen:
            declarations = index.get(other) or []
            if len(declarations) < 2:
                continue
            for declaration in declarations[:-1]:
                for text in _text(declaration):
                    if text and text not in emitted and text not in superseded:
                        superseded.append(text)

        pages.append({
            'space': space, 'title': title, 'created': created,
            'title_variants': [t for t in variants if t != title],
            'level': entry['level'], 'parent': entry['parent'],
            'joined_by': entry['joined_by'],
            'blocks': blocks, 'orphans': orphans, 'superseded': superseded,
        })

    # Deliberately not sorted. `identity.page_list` already returned these in OneNote's own
    # display order, and re-sorting by date and title was how an earlier version lost the
    # order in the first place — a section's tail does not follow its timestamps.

    # Text in a space that holds no page node at all. Such a space yields no page, so nothing
    # in the output could carry a marker for it — it is the one loss the per-page markers
    # structurally cannot report, which is why it gets a sweep of its own.
    #
    # **A space excluded as a revision is not homeless**, and this is the trap: `identity` has
    # just removed the version-history spaces from `pages`, so testing "is this space in the
    # output?" would report every one of them here and write it back out as a stray note —
    # undoing the deduplication exactly. The test is whether the space holds a `jcidPageNode`,
    # which is what distinguishes "a page we chose not to write" from "text belonging to no
    # page at all".
    #
    # **Only text that appears nowhere in the extract is recorded.** On one section 1,913 of
    # 1,927 blocks in these spaces (99%) are already in an extracted page. Reporting the raw
    # count made the gap look seventy times worse than it is, and a number that alarming stops
    # being read.
    #
    # **Containment, not equality.** Comparing block payloads for exact equality reported 300
    # blocks unaccounted for across 276 spaces; 267 of those spaces were already in the output,
    # because the page renders a block joined to its neighbour or prefixed with a list marker,
    # so what the space holds is a *substring* of what the note says. The residue was 8 spaces
    # holding 32 blocks, every one an automation footer.
    #
    # **Titles belong in the corpus and are not in `blocks`**, having been popped out to
    # become the H1. A page-less space holding nothing but a superseded declaration of a
    # page's title is by far the commonest kind, and leaving titles out of the comparison
    # reported 220 spaces where including them reports 10. Each of the 210 it removes is
    # exactly the title of a page extracted in the same section: a proof of presence, not a
    # judgement about whether the text looks worth keeping.
    corpus = '\n'.join([payload for page in pages for _, kind, payload in page['blocks']
                        if kind in ('text', 'ocr')]
                       + [t for page in pages for t in page['orphans']]
                       + [t for page in pages for t in page['superseded']]
                       + [page['title'] for page in pages if page['title']]
                       + [t for page in pages for t in page['title_variants']])
    accounted = ({page['space'] for page in pages}
                 | identity_stats['spaces_with_page_node'])
    unplaced = []
    for space, keys in in_space.items():
        if space in accounted:
            continue
        texts = [t for key in keys for t in _text(index[key][-1]) if t and t not in corpus]
        if texts:
            unplaced.append({'space_guid': space, 'blocks': len(texts),
                             'texts': texts,
                             'sample': ' | '.join(texts[:3])[:300]})

    by_identity = {}
    for blob in files.values():
        for ident in (blob.get('identities')
                      or ([blob['identity']] if blob.get('identity') else [])):
            by_identity.setdefault(ident, blob)

    wanted = [ref for page in pages for _, kind, payload in page['blocks']
              if kind == 'file' for ref in [payload[0]]]
    missing = [r for r in wanted if not (by_identity.get(r) or {}).get('content')]
    n_ink = sum(1 for page in pages for _, kind, _ in page['blocks'] if kind == 'ink')
    note = (f'{len(pages)} pages, {len(wanted) - len(missing)}/{len(wanted)} files linked'
            + (f', {len(missing)} MISSING' if missing else '')
            + (f', {n_ink} ink strokes' if n_ink else '')
            + (f', {undecoded} strokes undecoded' if undecoded else '')
            + (', SKIPPED ' + ' '.join(f'{n}x{k}' for k, n in sorted(Counter(SKIPPED).items()))
               if SKIPPED else ''))
    return pages, by_identity, note, unplaced


def _ext_for(data, embedded_name):
    """The extension to write a blob under. XPS printouts are named .xps, not .zip."""
    ext = sniff(data)
    if ext == '.zip' and any(marker in data[:4096] for marker in XPS_MARKERS):
        return '.xps'
    if ext == '.zip' and any(marker in data for marker in XPS_MARKERS):
        return '.xps'
    if embedded_name and '.' in embedded_name:
        named = '.' + embedded_name.rsplit('.', 1)[-1].lower()
        if named not in ('.zip',) and ext == '.bin':
            return named
    return ext


def _render(page, blocks, files_dir_name):
    """One page's markdown body. Consecutive ink strokes become one SVG, as agreed."""
    lines, pending_ink = [], []

    def flush_ink():
        if not pending_ink:
            return
        drawn = [s for s in pending_ink if s]
        undecoded = len(pending_ink) - len(drawn)
        if drawn:
            name = f'ink {len(lines):04d}.svg'
            lines.append(('ink', name, drawn))
        if undecoded:
            lines.append(('text', f'> **Ink not decoded** — {undecoded} stroke'
                                  f'{"s" if undecoded > 1 else ""} on this page carried a path '
                                  f'property that would not decode.', None))
        pending_ink.clear()

    for level, kind, payload in blocks:
        if kind == 'ink':
            pending_ink.append(payload)
            continue
        flush_ink()
        if kind in ('text', 'ocr'):
            indent = '  ' * max(0, (level or 1) - 2)
            body = payload if (level or 1) <= 1 else f'{indent}- {payload}'
            lines.append(('text', body, None))
        elif kind == 'file':
            lines.append(('file', payload, None))
    flush_ink()
    return lines


def write_section(notebook, section, path, out_dir, OneDocment, log, dead, unresolved,
                  unplaced_rows, superseded_rows, resume=False):
    """Parse one `.one` and write its pages. Returns (pages, files, ink) written."""
    sec_dir = out_dir / _safe(notebook, 'Notebook') / _safe(section, 'Section')
    if resume and sec_dir.exists():
        log(f'  {section:<42} skipped (already extracted)')
        return 0, 0, 0
    try:
        pages, files, note, unplaced = parse_section(path, OneDocment)
    except Encrypted as e:
        log(f'  {section:<42} ENCRYPTED    {e}')
        dead.append((notebook, section, 'password-protected — remove the password in OneNote '
                                        '(unlocking is not enough) and re-export'))
        return 0, 0, 0
    except Exception as e:
        log(f'  {section:<42} UNPARSEABLE  {type(e).__name__}: {str(e)[:60]}')
        dead.append((notebook, section, f'{type(e).__name__}: {e}'))
        return 0, 0, 0

    for row in unplaced:
        unplaced_rows.append({'notebook': notebook, 'section': section,
                              **{k: v for k, v in row.items() if k != 'texts'}})
    for page in pages:
        for text in page['superseded']:
            superseded_rows.append({'notebook': notebook, 'section': section,
                                    'page_title': page['title'],
                                    'space_guid': page['space'], 'text': text[:500]})

    n_files = n_ink = 0
    with share_umask():
        sec_dir.mkdir(parents=True, exist_ok=True)
        titles_by_space = {page['space']: page['title'] for page in pages}
        for i, page in enumerate(pages, 1):
            # A sub-page carries its parent's name. Nine files called `Minutes.md` in one
            # folder are useless, and the relationship is in the frontmatter either way — but
            # the frontmatter is not what a person reads when scanning a directory listing.
            shown = page['title'] or f'Untitled page {i}'
            parent_title = titles_by_space.get(page['parent'] or '')
            if parent_title and parent_title != shown:
                shown = f'{parent_title} - {shown}'
            title = _safe(shown, f'Untitled page {i}')
            files_dir_name = f'{i:03d} {title}_files'
            files_dir = sec_dir / files_dir_name
            rendered = _render(page, page['blocks'], files_dir_name)

            body, k, written, reported = [], 0, {}, set()
            for kind, payload, extra in rendered:
                if kind == 'text':
                    body.append(payload)
                elif kind == 'ink':
                    files_dir.mkdir(exist_ok=True)
                    (files_dir / payload).write_text(svg(extra), encoding='utf-8')
                    body.append(f'![[{files_dir_name}/{payload}]]')
                    n_ink += len(extra)
                elif kind == 'file':
                    ref, alt, embedded_name = payload
                    data = (files.get(ref) or {}).get('content')
                    if not data:
                        # One marker and one report per reference, for the same reason a blob
                        # is written once: a page that references the same missing object 56
                        # times is one absent file, not 56. Counting per reference made an
                        # unresolved total read 555 where 324 attachments were missing.
                        if ref not in reported:
                            reported.add(ref)
                            body.append(f'> **Missing attachment** — `{embedded_name or ref}` '
                                        f'is referenced here but its bytes are not in the '
                                        f'archive reachable by identity.')
                            unresolved.append({
                                'notebook': notebook, 'section': section,
                                'page_title': page['title'], 'space_guid': page['space'],
                                'embedded_name': embedded_name or '', 'ref': ref})
                        continue
                    # **One copy per page, linked from every reference to it.** A OneNote
                    # page legitimately references the same object many times — one embedded
                    # slide deck came through as 76 image nodes over 22 distinct refs, one of
                    # them shared by 56 — and writing a file per *reference* gave 340 pages
                    # `001.pdf`-`056.pdf`, byte-identical, 4,362 redundant copies in all. The
                    # note keeps all 56 links; the folder gets one file.
                    #
                    # Keyed on the bytes rather than the ref, so two refs that resolve to the
                    # same blob collapse too, and paired with the embedded name so a file that
                    # arrives twice under two names keeps both. **Per page only** — 806
                    # contents are shared across pages (one 973-byte PNG rides 271 clipped
                    # emails) and those links must each keep working.
                    key = (hashlib.sha1(data).digest(), embedded_name or '')
                    name = written.get(key)
                    if name is None:
                        k += 1
                        files_dir.mkdir(exist_ok=True)
                        ext = _ext_for(data, embedded_name)
                        name = _safe(embedded_name or f'{k:03d}{ext}', f'{k:03d}{ext}')
                        if not name.lower().endswith(ext):
                            name = f'{Path(name).stem}{ext}'
                        (files_dir / name).write_bytes(data)
                        written[key] = name
                        n_files += 1
                    body.append(f'![[{files_dir_name}/{name}]]'
                                + (f'\n\n*{alt}*' if alt else ''))

            if page['orphans']:
                body.append('> **Unreachable blocks** — the following text is in this page\'s '
                            'object space but the page tree never reached it. Almost always a '
                            'superseded revision; kept because a walk that cannot reach '
                            'something must say so rather than drop it.\n>\n'
                            + '\n'.join(f'> - {t}' for t in page['orphans']))

            front = ['---', f'title: {_fm(page["title"] or f"Untitled page {i}")}']
            if page['created']:
                front.append(f'date: {_fm(page["created"])[:10]}')
            front += [f'notebook: {_fm(notebook)}', f'section: {_fm(section)}',
                      'source: onenote', f'space_guid: {page["space"]}']
            if (page['level'] or 1) > 1:
                front.append(f'page_level: {page["level"]}')
                if page['parent'] and titles_by_space.get(page['parent']):
                    front.append(f'parent: {_fm(titles_by_space[page["parent"]])}')
            # Recorded only when it is not the clean case, so its presence in a file is a
            # signal rather than noise: this page's place in the section was inferred, or
            # not established at all, and the order around it is worth a glance.
            if page['joined_by'] not in ('timestamp', 'title+level'):
                front.append(f'page_order: {page["joined_by"]}')
            if page['title_variants']:
                front.append('title_variants:')
                front += [f'  - {_fm(t)}' for t in page['title_variants']]
            if any(kind == 'ink' for kind, _, _ in rendered):
                front.append('handwriting: true')
            front.append('---')

            # The H1 is the page's own name — the parent prefix belongs on the filename,
            # where it disambiguates a listing, not in the note where it reads as a repetition.
            text = ('\n'.join(front) + '\n\n# ' + (page['title'] or f'Untitled page {i}')
                    + '\n\n' + '\n\n'.join(body) + '\n')
            (sec_dir / f'{i:03d} {title}.md').write_text(text, encoding='utf-8')

        # A space holding text but no `jcidPageNode` produces no page, so nothing in the output
        # could carry a marker for it — the one loss the per-page markers structurally cannot
        # report. It gets a note of its own instead. The rule is deliberately
        # unconditional: any text the rest of the section does not already contain becomes a
        # note, with no judgement about whether it looks worth keeping. Deleting eight notes of
        # automation footers is a minute's work; discovering years later that a page was dropped
        # because a filter thought it was noise is not recoverable.
        for j, row in enumerate(unplaced, len(pages) + 1):
            body = '\n\n'.join(row['texts'])
            front = ['---', f'title: Unplaced text ({row["space_guid"][:8]})',
                     f'notebook: {_fm(notebook)}', f'section: {_fm(section)}',
                     'source: onenote', f'space_guid: {row["space_guid"]}',
                     'unplaced: true', '---']
            (sec_dir / f'{j:03d} Unplaced text ({row["space_guid"][:8]}).md').write_text(
                '\n'.join(front) + '\n\n# Unplaced text\n\n'
                '> **No page node.** This text is in the section\'s object space but OneNote '
                'no longer attaches it to a page, and it appears nowhere else in this '
                'section. Extracted so that nothing is lost silently; usually a superseded '
                'revision or an automation footer.\n\n' + body + '\n', encoding='utf-8')

    log(f'  {section:<42} {note}')
    return len(pages), n_files, n_ink



FRONT = re.compile(r'^---\n(.*?)\n---', re.S)


def _page_meta(out: Path):
    """Yield (path, frontmatter dict) for every page already written under `out`."""
    for md in sorted(out.rglob('*.md')):
        if md.name.startswith('_'):
            continue
        m = FRONT.match(md.read_text(encoding='utf-8', errors='replace')[:4000])
        if not m:
            continue
        meta = {}
        for line in m.group(1).split('\n'):
            key, sep, value = line.partition(': ')
            if sep and not line.startswith(' '):
                meta[key.strip()] = value.strip()
        yield md, meta


def _corpus_summary(out: Path) -> str:
    """Per-section figures, rebuilt by reading the written pages back.

    **A file that claims to describe the whole extract is built by reading the extract, never
    by collecting as you go.** Written the other way round — from this run's own log lines — a
    `--resume` run replaces the file with the handful of sections it did not skip, and every
    earlier section's figures are gone. It still looks like a log, which is what makes that
    mistake expensive: nothing about the file says it has started describing a fraction of the
    corpus. Everything needed is in the frontmatter, so this cannot go stale.

    Its companion `_extraction runs.txt` is the opposite kind of file, and is only ever
    appended to. Between them: one describes the corpus, one describes the run, and neither
    can be partial.
    """
    sections, order = {}, []
    for md, meta in _page_meta(out):
        key = (meta.get('notebook', '?'), meta.get('section', '?'))
        if key not in sections:
            sections[key] = Counter()
            order.append(key)
        row = sections[key]
        row['pages'] += 1
        row['sub'] += 1 if meta.get('page_level') else 0
        row['ink'] += 1 if meta.get('handwriting') == 'true' else 0
        row['unplaced'] += 1 if meta.get('unplaced') == 'true' else 0
        row['inferred'] += 1 if meta.get('page_order') else 0
        files_dir = md.with_name(md.stem + '_files')
        if files_dir.is_dir():
            row['files'] += sum(1 for f in files_dir.iterdir() if f.is_file())

    head = f'{"notebook / section":<58}{"pages":>7}{"sub":>6}{"files":>7}{"ink":>6}'
    lines = ['# The extract, as it stands on disk', '',
             'Rebuilt by reading every page back, so a resumed run cannot leave this',
             "describing only the sections it touched. For one run's transcript, including",
             'failures and skips, see `_extraction runs.txt`.', '', head, '-' * len(head)]
    totals = Counter()
    for key in order:
        row = sections[key]
        totals.update(row)
        name = f'{key[0]} / {key[1]}'
        lines.append(f'{name[:57]:<58}{row["pages"]:>7}{row["sub"]:>6}'
                     f'{row["files"]:>7}{row["ink"]:>6}')
    lines += ['-' * len(head),
              f'{f"{len(order)} sections":<58}{totals["pages"]:>7}{totals["sub"]:>6}'
              f'{totals["files"]:>7}{totals["ink"]:>6}', '']
    if totals['unplaced']:
        lines.append(f'{totals["unplaced"]} pages hold text from an object space with no page '
                     'node — see unplaced_spaces.csv.')
    if totals['inferred']:
        lines.append(f'{totals["inferred"]} pages carry `page_order`, meaning their position '
                     'in the section was inferred or could not be established.')
    return '\n'.join(lines) + '\n'


def main():
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    ap.add_argument('--source', help='folder searched for *.onepkg and *.one')
    ap.add_argument('--out', required=True, help='where to write the markdown')
    ap.add_argument('--work', default=str(Path(tempfile.gettempdir()) / 'onepkg2md'),
                    help='scratch for unpacking (default: a onepkg2md/ under the system '
                         'temporary directory)')
    ap.add_argument('--resume', action='store_true',
                    help='skip sections that already have output; failures are retried')
    ap.add_argument('--only', metavar='GLOB', help='extract only matching section names')
    ap.add_argument('--notebook', metavar='GLOB', help='extract only matching notebooks')
    ap.add_argument('--exclude', action='append', default=[], metavar='GLOB',
                    help='skip source files matching this (repeatable). For a notebook '
                         'superseded by a re-export — leaving both in place extracts each of '
                         'them, under two notebook names')
    ap.add_argument('--max-memory-gb', type=float, default=6.0,
                    help='address-space cap, so a corrupt section fails alone instead of '
                         'being OOM-killed along with the rest of the run (default 6)')
    ap.add_argument('--convert-xps', action='store_true',
                    help='only convert .xps already under --out to PDF; no extraction. '
                         'A normal run does this itself')
    ap.add_argument('--no-xps', action='store_true', help='skip the XPS -> PDF pass')
    ap.add_argument('--workers', type=int, default=5,
                    help='parallel processes for XPS conversion (default 5)')
    ap.add_argument('--umask', type=lambda v: int(v, 8), metavar='OCTAL',
                    help='umask for files written, e.g. 007 when a group needs write access '
                         'on a network share. Default: leave the process umask alone')
    args = ap.parse_args()
    if args.umask is not None:
        onestore.SHARE_UMASK = args.umask
    if not args.source and not args.convert_xps:
        ap.error('--source is required unless --convert-xps')

    if args.max_memory_gb and resource is not None:
        cap = int(args.max_memory_gb * 1024 ** 3)
        try:
            resource.setrlimit(resource.RLIMIT_AS, (cap, cap))
        except (ValueError, OSError) as e:
            # macOS honours RLIMIT_AS only partially and some sandboxes refuse it outright.
            # Say so rather than leaving the caller believing a section that dies alone.
            print(f'warning: could not set the {args.max_memory_gb} GB memory cap ({e}). '
                  f'A corrupt section may be OOM-killed with the rest of the run.',
                  file=sys.stderr)
    elif args.max_memory_gb:
        print('warning: no `resource` module on this platform, so --max-memory-gb does '
              'nothing. A corrupt section may be OOM-killed with the rest of the run.',
              file=sys.stderr)

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    log_lines = []

    def log(message):
        print(message, flush=True)
        log_lines.append(message)

    if args.convert_xps:
        convert_xps(out, log, args.workers)
        return

    try:
        OneDocment = _patched_pyonenote()
        import pymupdf  # noqa: F401
    except ImportError as e:
        raise SystemExit(f'{e}\n\n    pip install pyOneNote pymupdf pillow')

    src = Path(args.source)
    work = Path(args.work)
    work.mkdir(parents=True, exist_ok=True)
    dead, unresolved, unplaced_rows, superseded_rows = [], [], [], []
    totals = Counter()

    def excluded(path):
        return any(fnmatch(path.name, pattern) for pattern in args.exclude)

    def run(notebook, section, path):
        if args.only and not fnmatch(section, args.only):
            return
        try:
            pages, files, ink = write_section(notebook, section, path, out, OneDocment, log,
                                              dead, unresolved, unplaced_rows,
                                              superseded_rows, args.resume)
        except Exception as e:
            log(f'  {section:<42} FAILED  {type(e).__name__}: {str(e)[:60]}')
            traceback.print_exc()
            dead.append((notebook, section, f'{type(e).__name__}: {e}'))
            return
        totals['pages'] += pages
        totals['files'] += files
        totals['ink'] += ink

    found, loose_found = archives(src, work)
    packages = [p for p in found if not excluded(p)]
    if args.notebook:
        packages = [p for p in packages if fnmatch(p.stem, args.notebook)]
    for pkg in packages:
        log(f'### {pkg.name}')
        try:
            sections = list(_sections(pkg, work))
        except Exception as e:
            log(f'  UNPACK FAILED  {type(e).__name__}: {str(e)[:80]}')
            dead.append((pkg.stem, '(whole notebook)', f'{type(e).__name__}: {e}'))
            continue
        for section, path in sections:
            run(pkg.stem, section, path)

    # **A `.one` sitting loose in the source is a notebook too.** There is no CAB to unpack:
    # the file *is* the section, and its folder names the notebook.
    loose = [p for p in loose_found if not excluded(p)]
    if args.notebook:
        loose = [p for p in loose if fnmatch(p.parent.name, args.notebook)]
    for one in loose:
        log(f'### {one.name}')
        run(one.parent.name, one.stem, one)

    log(f'\nTOTAL  {totals["pages"]} pages  {totals["files"]} files  '
        f'{totals["ink"]} ink strokes')

    # The sections wrote `.xps` untouched; convert them all here, in the pool. Doing it as part
    # of the run rather than leaving it to a second command keeps one invocation doing the
    # whole job — and the pass is idempotent, so it costs nothing when there is none.
    if not args.no_xps and any(out.rglob('*.xps')):
        log('')
        convert_xps(out, log, args.workers)

    with share_umask():
        for name, fields, rows in [
                ('unresolved.csv',
                 ['notebook', 'section', 'page_title', 'space_guid', 'embedded_name', 'ref'],
                 unresolved),
                ('unplaced_spaces.csv',
                 ['notebook', 'section', 'space_guid', 'blocks', 'sample'], unplaced_rows),
                ('superseded_text.csv',
                 ['notebook', 'section', 'page_title', 'space_guid', 'text'],
                 superseded_rows)]:
            with open(out / name, 'w', newline='', encoding='utf-8') as f:
                writer = csv.DictWriter(f, fieldnames=fields)
                writer.writeheader()
                writer.writerows(rows)

        log(f'{len(unresolved)} unresolved attachment references, '
            f'{sum(r["blocks"] for r in unplaced_rows)} text blocks in '
            f'{len(unplaced_rows)} spaces with no page, '
            f'{len(superseded_rows)} superseded wordings recorded, '
            f'{len(dead)} sections not read')
        for notebook, section, why in dead:
            log(f'  NOT READ  {notebook}/{section}: {why}')

        # Two files, each complete by construction: the summary is rebuilt from disk so a
        # resumed run cannot leave it describing only the sections it touched, and the
        # transcript is appended so no run's failures are ever written over.
        (out / '_extraction log.txt').write_text(_corpus_summary(out))
        with (out / '_extraction runs.txt').open('a', encoding='utf-8') as f:
            f.write(f'\n{"=" * 78}\n=== run {_now()}\n{"=" * 78}\n'
                    + '\n'.join(log_lines) + '\n')


if __name__ == '__main__':
    main()
