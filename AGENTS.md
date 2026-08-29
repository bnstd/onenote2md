# AGENTS.md

Guidance for an AI coding agent driving this tool.

## Run

```bash
onepkg2md --source <folder of .onepkg/.one> --out <markdown tree>
```

One command, one pass. It writes one markdown file per page in OneNote's display order, with
attachments and rendered handwriting beside it, converts XPS printouts to PDF at the end of the
run in parallel, and leaves five reports (below). There is no second pass to run.

`--resume` skips sections that already produced output. A failed section produces no output and
is retried automatically, so nothing needs deleting before a re-run.

`onepkg2md-files` is a separate command answering a separate question — every embedded file in
the archive, by content hash, with a manifest. It does not attribute files to pages.

Add `--umask 007` when writing to a share where a group needs write access.

## Output shape

```
<out>/<notebook>/<section>/NNN <page title>.md
<out>/<notebook>/<section>/NNN <page title>_files/<attachments and ink SVGs>
```

Frontmatter carries `title`, `date`, `notebook`, `section`, `source`, `space_guid`, plus
`page_level` and `parent` on a sub-page, `title_variants` where the archive holds more than one
name, `handwriting: true` where ink was found, and `page_order` **only** when the page's
position in the section had to be inferred or could not be established. Links are
`![[wiki-style]]`.

`space_guid` is the durable handle back to a page. It survives renaming and re-filing, and it
is the only field that does — match on it, not on the title or the path.

## Reports, and which question each answers

| File | |
|---|---|
| `_extraction log.txt` | The corpus, rebuilt by reading the written pages back |
| `_extraction runs.txt` | This run's transcript, appended under a dated header |
| `unresolved.csv` | Attachment references whose bytes are not in the archive |
| `unplaced_spaces.csv` | Text in an object space holding no page node |
| `superseded_text.csv` | Wordings replaced by a later revision of the same object |

**A file that claims to describe the whole extract is built by reading the extract, never by
collecting as you go.** `_extraction log.txt` is derived from the pages on disk and
`_extraction runs.txt` is only ever appended to, so neither can be partial. Written the other
way round, a `--resume` run silently replaces the log with the handful of sections it did not
skip, and it still looks like a log. Keep that property if you touch either.

## Things that will catch you out

**An empty section may be an encrypted one.** A password-protected section parses without error
and yields nothing. The tool raises `Encrypted` and reports `ENCRYPTED` rather than returning an
empty result, so check the report before concluding a section had no content.

**Unlocking is not removing a password.** If a section is still reported as encrypted after the
user says they unlocked it, that is why — unlocking decrypts for that session only, and an
export taken afterwards still contains the encrypted bytes. They need Password Protection →
**Remove Password**, then a fresh export.

**Text on an image node is OneNote's OCR, not typed text.** A page of scans can carry a
six-figure character count. If you are measuring how much someone wrote, that is not the
measure. Beware the next layer too: pasted content — clipped articles, forwarded email — counts
as typed by any mechanical test, so no character count alone identifies original writing.

**OCR text is per attachment, not per page.** A converted printout can run to dozens of pages.
Writing OCR block N onto page N misplaces everything after the first multi-page attachment.

**Attachments are deduplicated per page, not globally.** A page referencing one object fifty-six
times gets one file and fifty-six links. The same bytes on a *different* page get their own
copy, deliberately, so each page's folder stands alone. Deduplicate by content hash before
reporting totals or you will overstate what an archive holds.

**`title_variants` is not noise.** Where it is present, the archive held more than one name for
the page, and the one this tool chose is the one OneNote displays. That is right far more often
than not, but occasionally OneNote's own title is something unhelpful like `Printout` where the
rendered block said what the page actually was. If a title looks wrong, the better one is
probably in `title_variants`.

**`page_order` present means the position is uncertain.** Its absence is the clean case. Do not
treat `NNN` as authoritative on a page that carries it.

**Verify ink by looking at it.** A wrong stroke decode produces plausible handwriting with the
pen apparently dragged between letters, not obvious garbage. Render a page and open it.

**Do not re-encode images.** The archive may hold the only copy of a scan at that resolution.

## If you are building the layer above this

The tool extracts; it decides nothing about where a page belongs. Every page becomes a `.md`.

**Classify per page, and keep classification separate from any transform.** An earlier design
assigned a destination per *section* — plausible, because a section name usually says what it
is where a page title often does not — and it was wrong: it rendered hundreds of pages of real
typed notes into PDFs because of where they happened to sit. Classification is a judgement that
keeps improving; merging is a transform that cannot be undone. Never couple them.

**A page's scans are one document.** Filing them individually produces orphaned images that
cannot be related back to anything. Merge them, and carry OneNote's OCR into the result as an
invisible text layer to keep it searchable.

**Do not deduplicate by comparing note bodies.** The tool has already removed version history
using the archive's own markers. Anything that still looks like a duplicate is probably two real
pages: two meter readings on one day are two meters, three receipts from one afternoon are three
purchases. Three attempts at this by body comparison gave three different answers and each left
cases needing a human.

## Working on the tool itself

The package is four layers, and the boundaries are load-bearing:

| | |
|---|---|
| `onestore.py` | Unpacking, the pyOneNote patches, sanitising, XPS conversion. No opinions about pages |
| `identity.py` | Which spaces are pages, what they are called, how they nest |
| `extract.py` | The tree walk, and writing markdown |
| `ink.py` / `files.py` | Stroke decoding; embedded-file records |

`identity.py` runs **before** the walk and its answers are not derived from page content. That
separation is the fix for three separate classes of bug and is worth preserving: content-based
answers to "is this a real page" have been tried and do not work.

`pyOneNote` is patched **at import time** (`_PATCHES`, `_DOC_PATCHES`, `_patch_module`), not
forked. Each patch anchors on an exact excerpt of upstream source and is **fatal if it stops
matching**, so an upstream change cannot leave the parser silently unguarded. The dependency is
pinned to `pyOneNote==0.0.2` for the same reason. If a patch stops applying, read the upstream
diff before touching the anchor.

The patches exist because values read from the file are used unchecked upstream. When adding
one, bound the value **by what the format permits** rather than by a guess about plausible
sizes, and count what you skip — `SKIPPED` reports it so a dropped object is not silently
assumed to be zero.

`--max-memory-gb` is not a tuning knob. It converts a kernel OOM kill, which loses the whole run
and exits zero, into one `MemoryError` costing one section. It has to sit **below the machine's
real ceiling** — which is not its installed RAM, since a cgroup or overcommit limit kills well
below the installed total — and **above what a genuine section needs**, since a section of dense
handwriting can want several gigabytes and a cap below that loses real pages. Wrong in either
direction it fails silently. Measure before moving it.

**When you change the walk, check for loss, not for difference.** Reordering is the point, so a
diff reports every improved page as a change. The question worth asking is whether any block
present before is absent now — compare bodies as sets of blocks, and match pages on
`space_guid`.
