"""Which page nodes are real pages, what OneNote calls them, and how they nest.

`extract.py` can walk a page tree perfectly and still write the wrong thing, because three
questions come *before* the walk and none of them is answered by the page's own content:

    Is this a page at all, or a superseded revision of one?
    What is this page called?
    Is it a sub-page, and of what?

Getting those wrong is what produced duplicate notes, notes titled with a scanner's filename,
and a flat folder of nine files called `Minutes.md`. All three answers are in the archive. This
module reads them out of the property list the parse already produced — no second pass over the
file — and hands `extract.py` an ordered page list to write.

## Do not settle any of this by comparing page bodies

Three attempts at the duplicate question by body comparison gave three different answers (95,
143, 288) and each left cases needing a human, because two pages can be near-identical and both
real — two meter readings taken the same day for two different meters, three receipts from one
afternoon for three different things. Title, date, time and attachment count are identical in
all of those, and no similarity threshold separates them. Only the archive knows, and it says
so outright.

## A page is real unless the archive marks it otherwise

`get_properties()` returns every object declaration in the file, from every revision, with no
attribution — so "every `jcidPageNode` is a page" over-counts. Two markers identify the
surplus, and neither appears on a real page, sub-pages included:

- the page's object space holds a **`jcidVersionProxy`**;
- the space is listed inside another page's **`ContentChildNodesOfPageManifest`**, meaning its
  objects are that page's content rather than a page of its own.

Measured against a section whose page list was read out of OneNote by hand: 45 page-node
spaces, 1 marked, 44 real — matching OneNote exactly, with every title accounted for.

## The title is the first `CachedTitleString` in the page's own space

Not the rendered title block. For a page built from a scan the block holds the scanner's
filename, so 126 notes in one migration came out named after the scanning app and a timestamp
where OneNote showed a meeting and a date. Later `CachedTitleString`s in the same space are
title history and are kept as `title_variants` rather than discarded.

This is not free of judgement in one direction: OneNote's own title is occasionally something
unhelpful like `Printout` where the rendered block says what the page actually is. The rule
still wins, because it is the name OneNote shows and the alternative is wrong far more often —
but the discarded rendered title is kept in `title_variants` so nothing is lost.

## Hierarchy comes from the section, not from file order

`PageLevel` on `jcidPageMetaData` gives the level (1 = top, 2 = sub-page) — note it arrives as
the *repr* of a little-endian uint32, not as bytes or an int. Grouping comes from
`jcidSectionNode`, which holds an ordered list of `jcidPageSeriesNode`, each pairing one
top-level page with its sub-pages.

**A series is one top-level page, so the series count is not the page count** — reading it as
such made four sections look unreconcilable when the difference was sub-pages every time. And
the extraction's own file order does *not* match OneNote's display order in the tail of a
section, so "the parent is the nearest preceding top-level page" mis-assigns about half of
them. The series grouping is the only correct source.

## The join, and why it is not by key

A series names its pages by object-space id (`ChildGraphSpaceElementNodes`), and pyOneNote's
property table does not expose those — they resolve to nothing. So series members are matched
to page spaces by `TopologyCreationTimeStamp` first, which is unique in almost every case, and
by title-and-level where a timestamp is shared. Every page records which route found it in
`joined_by`, so an `ambiguous` or `unjoined` page stays visible instead of being quietly
absorbed into an order that might be wrong. A page the join never reaches is still emitted —
it goes to the end, marked `unjoined`, because a page whose position is unknown is a page,
and dropping it would be the one failure this module exists to prevent.
"""
import ast
import collections
import re
import struct

from .onestore import _clean

ID = re.compile(r'\(([0-9a-f-]{36}), (\d+)\)')


def oid(value):
    m = ID.search(str(value))
    return (m.group(1), m.group(2)) if m else None


def space(value):
    key = oid(value)
    return key[0] if key else None


def level(value):
    """PageLevel arrives as the *repr* of a little-endian uint32, not as bytes or an int."""
    if value is None:
        return None
    if isinstance(value, str) and value.startswith(("b'", 'b"')):
        try:
            value = ast.literal_eval(value)
        except Exception:
            return None
    if isinstance(value, (bytes, bytearray)) and len(value) >= 4:
        return struct.unpack('<I', bytes(value[:4]))[0]
    try:
        return int(value)
    except Exception:
        return None


def page_list(properties):
    """-> (pages, stats) for one section, in OneNote's display order.

    Each page is a dict of `space`, `title`, `title_variants`, `level`, `parent` (the space
    guid of its top-level page, or None) and `joined_by`. `stats` records how many page-node
    spaces were seen and how many each rule removed, so a caller can report the shape of what
    it dropped rather than only the total.
    """
    by_id = collections.defaultdict(list)
    types = collections.defaultdict(set)
    titles = collections.defaultdict(list)
    stamps = collections.defaultdict(list)
    levels = {}
    claimed = collections.defaultdict(set)

    for prop in properties:
        guid = space(prop['identity'])
        by_id[oid(prop['identity'])].append(prop)
        types[guid].add(prop['type'])
        val = prop['val'] or {}
        if prop['type'] == 'jcidPageMetaData':
            title = _clean(str(val.get('CachedTitleString', '')))
            if title and title not in titles[guid]:
                titles[guid].append(title)
            lv = level(val.get('PageLevel'))
            if lv is not None and guid not in levels:
                levels[guid] = lv
            stamp = str(val.get('TopologyCreationTimeStamp', ''))
            if stamp:
                stamps[guid].append(stamp)
        for key, value in val.items():
            if key == 'ContentChildNodesOfPageManifest' and isinstance(value, list):
                for child in value:
                    c = space(child)
                    if c and c != guid:
                        claimed[c].add(guid)

    page_spaces = {s for s, t in types.items() if 'jcidPageNode' in t}
    proxies = {s for s in page_spaces if 'jcidVersionProxy' in types[s]}
    as_content = {s for s in page_spaces if claimed.get(s)} - proxies
    live = page_spaces - proxies - as_content

    # --- the section's ordered page series -----------------------------------------------
    section_nodes = [p for p in properties if p['type'] == 'jcidSectionNode']
    series = []
    if section_nodes:
        for entry in section_nodes[0]['val'].get('ElementChildNodesOfVersionHistory', []):
            for prop in by_id.get(oid(entry), []):
                if prop['type'] != 'jcidPageSeriesNode':
                    continue
                n = len(prop['val'].get('ChildGraphSpaceElementNodes', []))
                meta = []
                for m in prop['val'].get('MetaDataObjectsAboveGraphSpace', []):
                    for q in by_id.get(oid(m), []):
                        if q['type'] != 'jcidPageMetaData':
                            continue
                        v = q['val'] or {}
                        meta.append((_clean(str(v.get('CachedTitleString', ''))),
                                     level(v.get('PageLevel')),
                                     str(v.get('TopologyCreationTimeStamp', ''))))
                # A series carries title history as well as its pages; the last `n` entries
                # are the pages themselves, earlier ones are superseded titles.
                series.append(meta[-n:] if n and len(meta) >= n else meta)

    # --- join series entries to live page spaces ------------------------------------------
    by_stamp = collections.defaultdict(list)
    for s in live:
        for stamp in stamps.get(s, []):
            by_stamp[stamp].append(s)

    used, ordered, joins = set(), [], collections.Counter()
    for si, members in enumerate(series):
        for pos, (title, lv, stamp) in enumerate(members):
            hit, how = None, ''
            candidates = [c for c in by_stamp.get(stamp, []) if c not in used]
            if len(candidates) == 1:
                hit, how = candidates[0], 'timestamp'
            else:
                same = [s for s in live if s not in used
                        and (titles.get(s) or [''])[0] == title
                        and levels.get(s) == lv]
                if len(same) == 1:
                    hit, how = same[0], 'title+level'
                elif same:
                    hit, how = same[0], 'ambiguous'
            if hit:
                used.add(hit)
                joins[how] += 1
                ordered.append((hit, si, pos, how))
    for s in sorted(live - used):
        joins['unjoined'] += 1
        ordered.append((s, -1, -1, 'unjoined'))

    pages, parent_of_series = [], {}
    for guid, si, pos, how in ordered:
        lv = levels.get(guid) or 1
        if si >= 0 and (lv <= 1 or si not in parent_of_series):
            parent_of_series[si] = guid
        found = titles.get(guid) or ['']
        pages.append({
            'space': guid,
            'title': found[0],
            'title_variants': found[1:],
            'level': lv,
            # A sub-page's parent is its series' top-level page. `parent_of_series` is filled
            # as the series is walked in order, so a level-2 page always sees it.
            'parent': (parent_of_series.get(si) if lv > 1 and parent_of_series.get(si) != guid
                       else None),
            'joined_by': how,
        })

    # `spaces_with_page_node` is the set, not a count, and it is the one entry here a caller
    # acts on rather than reports: a space excluded as a revision is *accounted for*, and a
    # caller sweeping up text that belongs to no page must not treat it as homeless. Without
    # it every superseded revision this module removes comes straight back as a stray note.
    stats = {'spaces_with_page_node': page_spaces,
             'page_spaces': len(page_spaces), 'version_proxies': len(proxies),
             'content_of_another': len(as_content), 'live': len(live),
             'series': len(series), 'joins': dict(joins)}
    return pages, stats
