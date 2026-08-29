# onepkg2md

Export OneNote notebooks to markdown — one file per page, with attachments, printouts and
handwriting.

## Install

```bash
pip install onepkg2md
```

Python 3.9+, and `cabextract` on your PATH:

| | |
|---|---|
| Debian/Ubuntu | `sudo apt install cabextract` |
| Fedora/RHEL | `sudo dnf install cabextract` |
| macOS | `brew install cabextract` |
| Windows | [cabextract.org.uk](https://www.cabextract.org.uk/), or run under WSL |

## Usage

```bash
onepkg2md --source ~/notebooks --out ~/markdown
```

`--source` is a folder of `.onepkg` exports (in OneNote: File → Export → Notebook → OneNote
Package), loose `.one` section files, or a single archive.

### Options

| Option | |
|---|---|
| `--source PATH` | Folder or archive to read |
| `--out PATH` | Where to write the markdown |
| `--resume` | Skip sections that already produced output; failures are retried |
| `--only GLOB` | Only sections whose name matches |
| `--notebook GLOB` | Only matching notebooks |
| `--exclude GLOB` | Skip matching source files (repeatable) |
| `--max-memory-gb N` | Address-space cap, so a corrupt section fails alone (default 6) |
| `--no-xps` | Skip the XPS → PDF conversion |
| `--convert-xps` | Only convert `.xps` already under `--out`; no extraction |
| `--workers N` | Parallel processes for XPS conversion (default 5) |
| `--work PATH` | Scratch directory for unpacking |
| `--umask OCTAL` | Umask for written files, e.g. `007` for a group-writable share |

### Extracting attachments on their own

```bash
onepkg2md-files --source ~/notebooks --out ~/attachments --manifest files.csv
```

Pulls every embedded file out of the archive, named by content hash, with a CSV of where each
one came from. Useful when you want the documents rather than the notes.

## Output

```
<out>/<notebook>/<section>/NNN <page title>.md
<out>/<notebook>/<section>/NNN <page title>_files/<attachments and ink>
```

`NNN` is OneNote's display order. Sub-pages are prefixed with their parent's title.

```markdown
---
title: Kitchen quotes
date: 2019-04-12
notebook: House
section: Renovation
source: onenote
space_guid: 8f2e1a44-...
page_level: 2
parent: Builder shortlist
handwriting: true
---
```

Links within notes use `![[wiki-style]]` syntax.

Four reports are written alongside the pages: `_extraction log.txt` (per-section figures for
the whole extract), `_extraction runs.txt` (each run's transcript), and `unresolved.csv`,
`unplaced_spaces.csv` and `superseded_text.csv` for anything the extraction could not place.

## Features

- **Page titles** are as per the OneNote title.
- **Sub-pages** are extracted as `Parent title - Sub-page title`.
- OneNote stores version history, however only the last revision is exported.
- **Handwriting** is decoded from vector strokes and rendered to SVG.
- **Embedded documents** are placed alongside the extracted note as `_files`.
- **Printouts** which OneNote stores as XPS are converted to PDF.

## Limitations

- **Password-protected sections** can't be read. You must manually remove password protection first.
  In OneNote use Password Protection → **Remove Password**
- **ZIP exported format** isn't supported. Re-export the notebook as `.onepkg`.
- **The undocumented `638de92f` section format** isn't supported, and is reported as
  `UNPARSEABLE`. Re-export the notebook as `.onepkg`.

## See also

[onenote.rs](https://github.com/msiemens/onenote.rs) reads the format more completely and
renders ink. If you're comfortable with Rust, start there.

`AGENTS.md` covers driving this with an AI agent.

## Credits

Built on [pyOneNote](https://github.com/DissectMalware/pyOneNote)

The ink encoding was reverse-engineered and published by
[Michael Siemens](https://m-siemens.de/blog/2026/05/decoding-onenote-s-file-format-secrets/).

## License

Apache-2.0. See [`NOTICE`](NOTICE)
