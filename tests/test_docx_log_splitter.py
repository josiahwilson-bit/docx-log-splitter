"""Tests for factory/docx_log_splitter.py — synthetic
DOCX fixtures only, built in temp directories. The real
log documents are never touched. SIMULATION_ONLY /
authorizes: False.
"""
import hashlib
import os
import tempfile
import unittest

from docx import Document

from factory import docx_log_splitter as sp


def _sha(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        h.update(fh.read())
    return h.hexdigest()


def _build_log(path, dates, front_table=True, tables_per_entry=1):
    """Synthetic dated-entry log: front matter (title, an
    intro paragraph, optionally one shared table), then one
    entry per date, each a Heading 2 + a paragraph + tables."""
    doc = Document()
    doc.add_heading("Synthetic Log", level=1)
    doc.add_paragraph("Front matter intro.")
    if front_table:
        t = doc.add_table(rows=1, cols=1)
        t.rows[0].cells[0].text = "shared"
    for d in dates:
        doc.add_heading(f"{d} — Daily test report", level=2)
        doc.add_paragraph(f"Body of {d}.")
        for _ in range(tables_per_entry):
            t = doc.add_table(rows=1, cols=1)
            t.rows[0].cells[0].text = f"table for {d}"
    doc.save(path)


DATES = ["2026-10-04", "2026-10-05", "2026-11-24",
         "2026-11-25", "2026-12-09"]


class TestInspect(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.src = os.path.join(self.dir, "log.docx")
        _build_log(self.src, DATES)

    def test_inspect_counts(self):
        info = sp.inspect_document(self.src)
        self.assertEqual(info["entry_count"], 5)
        self.assertEqual(info["shared_tables"], 1)
        self.assertEqual(info["total_tables"], 6)
        self.assertEqual([e["key"] for e in info["entries"]], DATES)
        self.assertTrue(all(e["tables"] == 1
                            for e in info["entries"]))


class TestSplitByDate(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.src = os.path.join(self.dir, "log.docx")
        _build_log(self.src, DATES)
        self.arch = os.path.join(self.dir, "archive.docx")
        self.src_hash = _sha(self.src)

    def test_split_partitions_and_reconciles(self):
        rep = sp.split_document(self.src, self.arch, self.src,
                                seam_date="2026-11-25")
        self.assertEqual(rep["verdict"], sp.SPLIT_OK)
        self.assertEqual(rep["reconciliation"]["entries"], 5)
        self.assertEqual(rep["reconciliation"]["tables"], 6)
        arch = sp.inspect_document(self.arch)
        act = sp.inspect_document(self.src)
        self.assertEqual([e["key"] for e in arch["entries"]],
                         DATES[:3])
        self.assertEqual([e["key"] for e in act["entries"]],
                         DATES[3:])
        # Front matter carried into both volumes.
        self.assertEqual(arch["shared_tables"], 1)
        self.assertEqual(act["shared_tables"], 1)
        # archive 3 entries + shared = 4 tables; active 2 + 1 = 3;
        # 4 + 3 - 1 shared = 6 = source total.
        self.assertEqual(arch["total_tables"], 4)
        self.assertEqual(act["total_tables"], 3)

    def test_archive_note_lands_in_archive_only(self):
        sp.split_document(self.src, self.arch, self.src,
                          seam_date="2026-11-25",
                          archive_note="Archive Volume 1 — test.")
        arch_text = "\n".join(p.text for p in
                              Document(self.arch).paragraphs)
        act_text = "\n".join(p.text for p in
                             Document(self.src).paragraphs)
        self.assertIn("Archive Volume 1 — test.", arch_text)
        self.assertNotIn("Archive Volume 1 — test.", act_text)

    def test_backup_is_byte_identical_and_kept(self):
        rep = sp.split_document(self.src, self.arch, self.src,
                                seam_date="2026-11-25")
        backup = rep["backup_path"]
        self.assertTrue(os.path.exists(backup))
        self.assertEqual(_sha(backup), self.src_hash)
        self.assertEqual(rep["backup"]["state"], "CREATED")
        # The source path now holds the (smaller) active volume.
        self.assertNotEqual(_sha(self.src), self.src_hash)

    def test_backup_collision_with_different_bytes_refuses(self):
        backup = os.path.join(self.dir, "backup.docx")
        with open(backup, "wb") as fh:
            fh.write(b"not the source")
        with self.assertRaises(sp.SplitRefused):
            sp.split_document(self.src, self.arch, self.src,
                              seam_date="2026-11-25",
                              backup_path=backup)
        # Nothing was written to either target.
        self.assertFalse(os.path.exists(self.arch))
        self.assertEqual(_sha(self.src), self.src_hash)

    def test_non_prefix_date_seam_refuses(self):
        weird = os.path.join(self.dir, "weird.docx")
        _build_log(weird, ["2026-12-09", "2026-10-04",
                           "2026-11-25"])
        with self.assertRaises(sp.SplitRefused):
            sp.split_document(weird, self.arch, weird,
                              seam_date="2026-11-25")

    def test_seam_splitting_off_an_end_refuses(self):
        with self.assertRaises(sp.SplitRefused):
            sp.split_document(self.src, self.arch, self.src,
                              seam_date="2027-01-01")
        with self.assertRaises(sp.SplitRefused):
            sp.split_document(self.src, self.arch, self.src,
                              seam_date="2026-01-01")


class TestSplitByCount(unittest.TestCase):
    def test_split_by_count(self):
        d = tempfile.mkdtemp()
        src = os.path.join(d, "log.docx")
        _build_log(src, DATES, front_table=False)
        arch = os.path.join(d, "archive.docx")
        rep = sp.split_document(src, arch, src, seam_count=2)
        self.assertEqual(rep["plan"]["archive"]["keys"], DATES[:2])
        self.assertEqual(rep["plan"]["active"]["keys"], DATES[2:])
        self.assertEqual(rep["reconciliation"]["tables"], 5)


class TestDryRun(unittest.TestCase):
    def test_dry_run_changes_nothing(self):
        d = tempfile.mkdtemp()
        src = os.path.join(d, "log.docx")
        _build_log(src, DATES)
        before_hash = _sha(src)
        before_files = set(os.listdir(d))
        rep = sp.split_document(src, os.path.join(d, "a.docx"),
                                src, seam_date="2026-11-25",
                                dry_run=True)
        self.assertEqual(rep["verdict"], sp.DRY_RUN)
        self.assertEqual(rep["writes"], [])
        self.assertEqual(_sha(src), before_hash)
        self.assertEqual(set(os.listdir(d)), before_files)


class TestReconcile(unittest.TestCase):
    def _info(self, keys_tables, shared=1, total=None):
        entries = [{"key": k, "elements": 0, "tables": t}
                   for k, t in keys_tables]
        if total is None:
            total = shared + sum(t for _, t in keys_tables)
        return {"entries": entries, "shared_tables": shared,
                "total_tables": total}

    def test_reconcile_accepts_exact_partition(self):
        src = self._info([("a", 1), ("b", 2)])
        arch = self._info([("a", 1)], total=2)
        act = self._info([("b", 2)], total=3)
        out = sp._reconcile(src, arch, act)
        self.assertEqual(out["entries"], 2)
        self.assertEqual(out["tables"], 4)

    def test_reconcile_refuses_missing_entry(self):
        src = self._info([("a", 1), ("b", 2)])
        arch = self._info([("a", 1)], total=2)
        act = self._info([], total=1)
        with self.assertRaises(sp.SplitRefused):
            sp._reconcile(src, arch, act)

    def test_reconcile_refuses_table_mismatch(self):
        src = self._info([("a", 1), ("b", 2)])
        arch = self._info([("a", 1)], total=2)
        act = self._info([("b", 1)], total=2)  # b lost a table
        with self.assertRaises(sp.SplitRefused):
            sp._reconcile(src, arch, act)


class TestVerifyPublishedText(unittest.TestCase):
    def test_found_and_missing(self):
        out = sp.verify_published_text(
            "the 2026-12-09 — Daily report is here",
            ["2026-12-09 — Daily report", "no such marker"])
        self.assertFalse(out["ok"])
        self.assertEqual(out["found"], ["2026-12-09 — Daily report"])
        self.assertEqual(out["missing"], ["no such marker"])

    def test_all_found(self):
        out = sp.verify_published_text("alpha beta", ["alpha"])
        self.assertTrue(out["ok"])


class TestSourceDiscipline(unittest.TestCase):
    def test_no_network_or_process_code(self):
        path = os.path.join(
            os.path.dirname(os.path.dirname(
                os.path.abspath(__file__))),
            "factory", "docx_log_splitter.py")
        with open(path, encoding="utf-8") as fh:
            src = fh.read()
        for token in ("socket", "urllib", "requests.",
                      "subprocess", "os.system", "pip install"):
            self.assertNotIn(token, src)


if __name__ == "__main__":
    unittest.main()
