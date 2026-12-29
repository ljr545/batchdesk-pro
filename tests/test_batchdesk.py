import hashlib
import importlib.machinery
import importlib.util
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "batchdesk_pro.pyw"

loader = importlib.machinery.SourceFileLoader("batchdesk_pro", str(SRC))
spec = importlib.util.spec_from_loader(loader.name, loader)
bd = importlib.util.module_from_spec(spec)
loader.exec_module(bd)


class TestBatchDeskPro(unittest.TestCase):
    def test_mixed_xlsx_csv_dedupe_and_conflict(self):
        samples = ROOT / "samples"
        before_hashes = {
            p.name: hashlib.sha256(p.read_bytes()).hexdigest()
            for p in sorted(samples.iterdir())
            if p.is_file()
        }
        stats, headers, records, issues = bd.process_folder(
            samples, key_col="单号", sum_col="数量", all_sheets=False, dedupe_mode=True
        )
        self.assertEqual(stats["files"], 5)
        self.assertEqual(stats["read_rows"], 12)
        self.assertEqual(stats["kept_rows"], 6)
        self.assertEqual(stats["dup_rows"], 2)
        self.assertEqual(stats["review_rows"], 4)
        self.assertEqual(stats["sum_value"], "50")
        self.assertEqual(len(issues), 1)
        self.assertEqual(headers[0], "单号")

        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "run1"
            xlsx_path, html_path = bd.export_results(stats, headers, records, issues, out_dir)
            self.assertTrue(xlsx_path.exists())
            self.assertTrue(html_path.exists())
            with zipfile.ZipFile(xlsx_path) as z:
                self.assertIsNone(z.testzip())
                sheet2 = z.read("xl/worksheets/sheet2.xml").decode("utf-8")
                self.assertIn("0001", sheet2)
                self.assertIn("0008", sheet2)

        after_hashes = {
            p.name: hashlib.sha256(p.read_bytes()).hexdigest()
            for p in sorted(samples.iterdir())
            if p.is_file()
        }
        self.assertEqual(before_hashes, after_hashes)

    def test_formula_injection_neutralized(self):
        self.assertEqual(bd.safe_cell("=CMD|' /C calc'!A0"), "'=CMD|' /C calc'!A0")
        self.assertEqual(bd.safe_cell("+SUM(A1:A5)"), "'+SUM(A1:A5)")
        self.assertEqual(bd.safe_cell("0001"), "0001")


if __name__ == "__main__":
    unittest.main()
