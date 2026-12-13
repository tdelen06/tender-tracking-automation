import unittest
import demo


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.db = demo.tracker()
        self.addCleanup(self.db.close)
        self.files = sorted(demo.Path("feeds").glob("*.csv"))

    def test_replay(self):
        self.assertEqual(demo.ingest(self.db, self.files), dict(new=3, updated=1, skipped=1))
        self.assertEqual(demo.ingest(self.db, self.files)["skipped"], 5)

    def test_reverse_order(self):
        demo.ingest(self.db, reversed(self.files))
        rows = list(demo.report(self.db, demo.date(2030, 5, 1)))
        self.assertEqual([r[3] for r in rows], ["closed", "urgent", "open"])
        self.assertEqual(rows[1][-2:], ("v2", "spec-B"))
        self.assertEqual(rows[2][-1], "MISSING")

    def test_rollback(self):
        import tempfile
        with tempfile.TemporaryDirectory() as folder:
            bad = demo.Path(folder) / "bad.csv"
            bad.write_text("ref,revision,due\nX,1,invalid\n")
            with self.assertRaises(ValueError):
                demo.ingest(self.db, self.files + [bad])
            self.assertEqual(list(demo.report(self.db, demo.date.today())), [])

    def test_excel_and_persistence(self):
        import tempfile
        from openpyxl import load_workbook
        with tempfile.TemporaryDirectory() as folder:
            path = demo.Path(folder)
            db = demo.tracker(path / "test.sqlite")
            demo.ingest(db, self.files)
            db.close()
            db = demo.tracker(path / "test.sqlite")
            self.addCleanup(db.close)
            demo.export_excel(db, demo.date(2030, 5, 1), path / "report.xlsx")
            book = load_workbook(path / "report.xlsx")
            self.assertEqual(book.active["F4"].value, "MISSING")
            self.assertEqual(book.active["D3"].value, "urgent")
            book.close()
            db.close()

