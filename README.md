# docx-log-splitter

Split a dated-entry DOCX log into an **archive volume** and an **active
volume** at a seam — safely, with reconciliation, a byte-identical backup,
a dry-run mode, and a publish-verification helper.

## Why

A canonical log DOCX that grows by daily dated entries eventually exceeds
what a publish step accepts (for example, an HTTP 413 on republish): the
published copy goes stale while the local log keeps growing. The fix is to
split the log at a date seam — older entries move to an archive volume,
recent entries onward stay in the active volume — while the canonical path
remains the active volume, so appenders and publishers need no path change.

## Document model

Deliberately narrow — this is a tool for dated-entry logs, not a general
DOCX editor:

- The body is front matter followed by entries. An entry begins at a
  paragraph whose style name starts with the entry style prefix (default
  `Heading 2`) and whose text matches the entry pattern (default: begins
  with an ISO date, captured as the entry key). Everything before the
  first entry is front matter, and it is carried into **both** volumes.
- A seam is either a **date** (entries with key < seam go to the archive;
  entries with key >= seam stay active) or a **count** (the first N
  entries go to the archive). A date seam must select a prefix of the
  entries in document order; a non-prefix seam is refused, never
  reordered.

## Safety discipline

- **Backup first.** Before any write, the source is copied to the backup
  path and the copy's sha256 is verified equal to the source's. An
  existing backup with different bytes is a refusal — a backup is never
  overwritten — and a backup is never deleted.
- **Reconciliation refuses.** Both volumes are built in temporary files
  and reconciled against the source before anything is moved into place:
  the entry keys must partition exactly (archive keys followed by active
  keys equal the source keys, in order), each entry's table count must
  match the source's, and the table totals must satisfy
  `archive + active − shared (front-matter) tables == source tables`.
  Any mismatch raises `SplitRefused`, the temporary files are removed,
  and the targets are left untouched.
- **Dry-run changes nothing.** With `dry_run=True` the tool returns the
  full plan (seam, per-volume entry keys and counts, byte sizes, target
  paths) and performs no write of any kind — no backup, no volumes.
- **Publish verification is a read-back.** `verify_published_text()`
  checks text extracted from the published copy for named markers and
  reports found/missing per marker; it performs no network access itself —
  the caller supplies the text it read back.
- The tool opens no network connection, starts no process, and deletes
  nothing. Paths are parameters — nothing about any specific log is baked
  in.

## Requirements

- Python 3
- [python-docx](https://pypi.org/project/python-docx/)

## Usage

```bash
# Census a DOCX log (read-only)
python -m factory.docx_log_splitter inspect log.docx

# Compute a split plan without writing anything
python -m factory.docx_log_splitter plan log.docx --seam-date 2026-11-25

# Split for real (backup first, reconciled before placement)
python -m factory.docx_log_splitter split log.docx \
    --archive archive.docx --active log.docx --seam-date 2026-11-25

# Preview a split end-to-end without writing
python -m factory.docx_log_splitter split log.docx \
    --archive archive.docx --active log.docx \
    --seam-date 2026-11-25 --dry-run

# Check text read back from a published copy for markers
python -m factory.docx_log_splitter verify published.txt \
    --marker "2026-12-09 — Daily report"
```

The module can also be used as a library: `inspect_document`,
`plan_split`, `split_document`, and `verify_published_text`.

## Tests

Synthetic DOCX fixtures only, built in temp directories:

```bash
python -m unittest discover -s tests
```

(Run from the repository root so the `factory` package is importable.)

## License

MIT — see [LICENSE](LICENSE).
