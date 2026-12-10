"""DOCX log splitter — split a dated-entry DOCX log into an
archive volume and an active volume at a seam, with
reconciliation, a byte-identical backup, a dry-run mode,
and a publish-verification helper.

Written in December 2026, generalizing a hand-executed
split of a growing dated-entry log: a canonical log DOCX
that grows by daily dated entries eventually exceeds what
the publish step accepts (HTTP 413 on republish; the
published copy goes stale while the local log keeps
growing). The fix that worked: split at a date seam into
an archive volume (older entries) and an active volume
(recent entries onward), keep the canonical path as the
active volume so appenders and publishers need no path
change, and verify the republish by read-back.

Document model (deliberately narrow — this is a tool for
dated-entry logs, not a general DOCX editor):

- The body is front matter followed by entries. An entry
  begins at a paragraph whose style name starts with the
  entry style prefix (default "Heading 2") and whose text
  matches the entry pattern (default: begins with an ISO
  date, captured as the entry key). Everything before the
  first entry is front matter (shared: it is carried into
  BOTH volumes). The section
  properties element is document shell, never an entry
  element, and is never removed.
- A seam is either a DATE (entries with key < seam go to
  the archive; entries with key >= seam stay active) or a
  COUNT (the first N entries go to the archive). A date
  seam must select a PREFIX of the entries in document
  order; a non-prefix seam is refused, never reordered.

Discipline:

- BACKUP FIRST. Before any write, the source is copied to
  the backup path and the copy's sha256 is verified equal
  to the source's. An existing backup with DIFFERENT bytes
  is a refusal (a backup is never overwritten); an existing
  backup with identical bytes is reused. The tool never
  deletes a backup.
- RECONCILIATION REFUSES. Both volumes are built in
  temporary files and reconciled against the source before
  anything is moved into place: the entry keys must
  partition exactly (archive keys followed by active keys
  equal the source keys, in order), each entry's table
  count must match the source's, and the table totals must
  satisfy archive + active − shared (front-matter) tables
  == source tables. Any mismatch raises SplitRefused, the
  temporary files are removed, and the targets are left
  untouched.
- DRY-RUN CHANGES NOTHING. With dry_run=True the tool
  returns the full plan (seam, per-volume entry keys and
  counts, byte sizes, target paths) and performs no write
  of any kind — no backup, no volumes.
- PUBLISH VERIFICATION IS A READ-BACK. verify_published_
  text() checks extracted published text for named markers
  and reports found/missing per marker; it performs no
  network access itself — the caller supplies the text it
  read back from the published copy.
- The tool reports what it did (a deterministic dict) and
  nothing else. It opens no network connection, starts no
  process, and deletes nothing. Paths are parameters —
  nothing about any specific log is baked in.

Dependency: python-docx. The tool itself authorizes
nothing: authorizes: False. It moves bytes only where its
caller points it.
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

DEFAULT_ENTRY_PATTERN = r"^(\d{4}-\d{2}-\d{2})\b"
DEFAULT_ENTRY_STYLE_PREFIX = "Heading 2"

# Verdicts.
SPLIT_OK = "SPLIT_OK"
DRY_RUN = "DRY_RUN"
REFUSED = "REFUSED"


class SplitRefused(Exception):
    """Raised when a split is refused; nothing was written
    to any target (a backup copy may exist — backups are
    never deleted)."""


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _entry_starts(doc, pattern, style_prefix):
    """Return (front_matter_elements, [(key, [elements])])
    for a loaded document. The sectPr element is shell: it
    belongs to no entry and is excluded from front matter
    accounting (it is never removed from either volume)."""
    rx = re.compile(pattern)
    body = doc.element.body
    front = []
    entries = []
    current = None
    for el in body.iterchildren():
        if el.tag == qn("w:sectPr"):
            continue
        is_start = False
        key = None
        if el.tag == qn("w:p"):
            par = Paragraph(el, doc)
            sty = par.style.name if par.style is not None else ""
            if sty.startswith(style_prefix):
                m = rx.match(par.text.strip())
                if m:
                    is_start = True
                    key = m.group(1)
        if is_start:
            current = (key, [el])
            entries.append(current)
        elif current is None:
            front.append(el)
        else:
            current[1].append(el)
    return front, entries


def _table_count(elements):
    return sum(1 for el in elements if el.tag == qn("w:tbl"))


def inspect_document(path, pattern=DEFAULT_ENTRY_PATTERN,
                     style_prefix=DEFAULT_ENTRY_STYLE_PREFIX):
    """Read-only census of a dated-entry DOCX log."""
    doc = Document(path)
    front, entries = _entry_starts(doc, pattern, style_prefix)
    shared_tables = _table_count(front)
    entry_rows = [{"key": key, "elements": len(els),
                   "tables": _table_count(els)}
                  for key, els in entries]
    return {
        "path": path,
        "size_bytes": os.path.getsize(path),
        "sha256": sha256_file(path),
        "total_tables": len(doc.tables),
        "shared_tables": shared_tables,
        "entry_count": len(entry_rows),
        "entries": entry_rows,
    }


def plan_split(source, seam_date=None, seam_count=None,
               pattern=DEFAULT_ENTRY_PATTERN,
               style_prefix=DEFAULT_ENTRY_STYLE_PREFIX):
    """Compute the split plan without writing anything.
    Exactly one seam is required."""
    if (seam_date is None) == (seam_count is None):
        raise SplitRefused(
            "exactly one seam is required: seam_date or seam_count")
    info = inspect_document(source, pattern, style_prefix)
    keys = [e["key"] for e in info["entries"]]
    if not keys:
        raise SplitRefused("no entries found in source document")
    if seam_count is not None:
        if not 0 < seam_count < len(keys):
            raise SplitRefused(
                f"seam_count {seam_count} does not split "
                f"{len(keys)} entries into two non-empty volumes")
        cut = seam_count
    else:
        cut = 0
        for i, key in enumerate(keys):
            if key < seam_date:
                if i != cut:
                    raise SplitRefused(
                        f"date seam {seam_date} does not select a "
                        f"prefix of the entries in document order "
                        f"(entry {key!r} at position {i})")
                cut += 1
        if cut == 0 or cut == len(keys):
            raise SplitRefused(
                f"date seam {seam_date} does not split "
                f"{len(keys)} entries into two non-empty volumes")
    archive = info["entries"][:cut]
    active = info["entries"][cut:]
    return {
        "source": info,
        "seam": {"date": seam_date, "count": seam_count},
        "archive": {"entry_count": len(archive),
                    "keys": [e["key"] for e in archive],
                    "tables": sum(e["tables"] for e in archive)},
        "active": {"entry_count": len(active),
                   "keys": [e["key"] for e in active],
                   "tables": sum(e["tables"] for e in active)},
    }


def _reconcile(source_info, archive_info, active_info):
    """Refuse unless the two volumes reconcile exactly
    against the source. Returns the reconciliation block."""
    src_keys = [e["key"] for e in source_info["entries"]]
    got_keys = ([e["key"] for e in archive_info["entries"]]
                + [e["key"] for e in active_info["entries"]])
    if got_keys != src_keys:
        raise SplitRefused(
            f"entry reconciliation failed: volumes carry "
            f"{len(got_keys)} entries, source carries "
            f"{len(src_keys)}; key sequences differ")
    src_tables = {e["key"]: e["tables"]
                  for e in source_info["entries"]}
    for vol in (archive_info, active_info):
        for e in vol["entries"]:
            if src_tables.get(e["key"]) != e["tables"]:
                raise SplitRefused(
                    f"entry reconciliation failed: entry "
                    f"{e['key']!r} carries {e['tables']} tables "
                    f"in a volume, {src_tables.get(e['key'])} "
                    f"in the source")
    shared = source_info["shared_tables"]
    total = (archive_info["total_tables"]
             + active_info["total_tables"] - shared)
    if total != source_info["total_tables"]:
        raise SplitRefused(
            f"table reconciliation failed: archive "
            f"{archive_info['total_tables']} + active "
            f"{active_info['total_tables']} - shared {shared} "
            f"= {total}, source has {source_info['total_tables']}")
    return {
        "entries": len(src_keys),
        "tables": source_info["total_tables"],
        "shared_tables": shared,
        "archive_tables": archive_info["total_tables"],
        "active_tables": active_info["total_tables"],
    }


def _build_volume(source, drop_keys, pattern, style_prefix,
                  note_text=None, note_after_front_matter=True):
    """Load the source and remove every entry whose key is
    in drop_keys. Optionally insert a plain note paragraph
    at the end of the front matter. Returns the Document."""
    doc = Document(source)
    front, entries = _entry_starts(doc, pattern, style_prefix)
    body = doc.element.body
    for key, els in entries:
        if key in drop_keys:
            for el in els:
                body.remove(el)
    if note_text:
        from docx.oxml import OxmlElement
        p_el = OxmlElement("w:p")
        r_el = OxmlElement("w:r")
        t_el = OxmlElement("w:t")
        t_el.text = note_text
        r_el.append(t_el)
        p_el.append(r_el)
        if note_after_front_matter and front:
            front[-1].addnext(p_el)
        elif entries:
            entries[0][1][0].addprevious(p_el)
        else:
            body.insert(0, p_el)
    return doc


def split_document(source, archive_path, active_path,
                   seam_date=None, seam_count=None,
                   backup_path=None, dry_run=False,
                   archive_note=None,
                   pattern=DEFAULT_ENTRY_PATTERN,
                   style_prefix=DEFAULT_ENTRY_STYLE_PREFIX):
    """Split a dated-entry DOCX log at the seam.

    archive_path receives the older entries, active_path
    the newer ones (active_path may equal source — the
    canonical path stays the active volume). backup_path
    defaults to the source path with a '.pre-split-backup'
    suffix inserted before the extension. Returns a report
    dict; raises SplitRefused on any refusal."""
    plan = plan_split(source, seam_date=seam_date,
                      seam_count=seam_count, pattern=pattern,
                      style_prefix=style_prefix)
    if backup_path is None:
        stem, ext = os.path.splitext(source)
        backup_path = stem + ".pre-split-backup" + ext
    report = {
        "verdict": DRY_RUN if dry_run else SPLIT_OK,
        "simulation_only": True,
        "authorizes": False,
        "source": source,
        "archive_path": archive_path,
        "active_path": active_path,
        "backup_path": backup_path,
        "seam": plan["seam"],
        "plan": {"archive": plan["archive"],
                 "active": plan["active"]},
    }
    if dry_run:
        report["writes"] = []
        return report

    # Backup first — byte-identical, verified, never
    # overwritten, never deleted.
    src_hash = plan["source"]["sha256"]
    if os.path.exists(backup_path):
        if sha256_file(backup_path) != src_hash:
            raise SplitRefused(
                f"backup path {backup_path} already exists "
                f"with different bytes; refusing to overwrite "
                f"a backup")
        backup_state = "REUSED_IDENTICAL"
    else:
        shutil.copyfile(source, backup_path)
        if sha256_file(backup_path) != src_hash:
            raise SplitRefused(
                f"backup copy at {backup_path} does not match "
                f"the source hash; refusing to proceed")
        backup_state = "CREATED"
    report["backup"] = {"state": backup_state, "sha256": src_hash}

    archive_keys = set(plan["archive"]["keys"])
    active_keys = set(plan["active"]["keys"])
    tmp_paths = []
    try:
        built = {}
        for name, path, drop, note in (
                ("archive", archive_path, active_keys,
                 archive_note),
                ("active", active_path, archive_keys, None)):
            doc = _build_volume(source, drop, pattern,
                                style_prefix, note_text=note)
            fd, tmp = tempfile.mkstemp(
                dir=os.path.dirname(os.path.abspath(path)),
                suffix=".docx")
            os.close(fd)
            tmp_paths.append(tmp)
            doc.save(tmp)
            built[name] = inspect_document(tmp, pattern,
                                           style_prefix)
        report["reconciliation"] = _reconcile(
            plan["source"], built["archive"], built["active"])
        # Reconciled — move into place (archive first, then
        # the active volume over the canonical path).
        os.replace(tmp_paths[0], archive_path)
        os.replace(tmp_paths[1], active_path)
        tmp_paths = []
    finally:
        for tmp in tmp_paths:
            if os.path.exists(tmp):
                os.remove(tmp)
    report["archive"] = {"path": archive_path,
                         "size_bytes": os.path.getsize(archive_path),
                         "sha256": sha256_file(archive_path)}
    report["active"] = {"path": active_path,
                        "size_bytes": os.path.getsize(active_path),
                        "sha256": sha256_file(active_path)}
    report["writes"] = [backup_path, archive_path, active_path]
    return report


def verify_published_text(published_text, markers):
    """Read-back check: is each named marker present in the
    text extracted from the published copy? Pure function —
    the caller supplies the text it read back."""
    found = [m for m in markers if m in published_text]
    missing = [m for m in markers if m not in published_text]
    return {"ok": not missing, "found": found, "missing": missing}


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="Split a dated-entry DOCX log into "
                    "archive + active volumes at a seam.")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_in = sub.add_parser("inspect", help="census a DOCX log")
    p_in.add_argument("source")

    for name in ("plan", "split"):
        p = sub.add_parser(name)
        p.add_argument("source")
        p.add_argument("--archive")
        p.add_argument("--active")
        g = p.add_mutually_exclusive_group(required=True)
        g.add_argument("--seam-date")
        g.add_argument("--seam-count", type=int)
        p.add_argument("--backup")
        p.add_argument("--archive-note")
        if name == "split":
            p.add_argument("--dry-run", action="store_true")

    p_v = sub.add_parser("verify",
                         help="check read-back text for markers")
    p_v.add_argument("text_file")
    p_v.add_argument("--marker", action="append", required=True)

    args = ap.parse_args(argv)
    try:
        if args.cmd == "inspect":
            out = inspect_document(args.source)
        elif args.cmd == "plan":
            out = plan_split(args.source, seam_date=args.seam_date,
                             seam_count=args.seam_count)
            out["verdict"] = DRY_RUN
        elif args.cmd == "split":
            if not args.archive or not args.active:
                ap.error("split requires --archive and --active")
            out = split_document(
                args.source, args.archive, args.active,
                seam_date=args.seam_date,
                seam_count=args.seam_count,
                backup_path=args.backup, dry_run=args.dry_run,
                archive_note=args.archive_note)
        elif args.cmd == "verify":
            with open(args.text_file, encoding="utf-8") as fh:
                out = verify_published_text(fh.read(), args.marker)
            print(json.dumps(out, indent=2))
            return 0 if out["ok"] else 1
    except SplitRefused as exc:
        print(json.dumps({"verdict": REFUSED, "reason": str(exc)},
                         indent=2), file=sys.stderr)
        return 2
    print(json.dumps(out, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
