import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from build import run

class WorkbookTest(unittest.TestCase):
    def test_demo(self):
        with TemporaryDirectory() as tmp:
            src = ROOT / "examples/demo.csv"
            dst = Path(tmp) / "review.xlsx"
            run(src, dst)
            book = load_workbook(dst)
            self.assertEqual(book.sheetnames, ["概览", "文献总表"])
            sheet = book.worksheets[1]
            self.assertEqual((sheet.max_row, sheet.max_column), (14, 23))
            labels = {r[0]: r[1][:2] for r in list(sheet.values)[1:]}
            self.assertEqual(len(labels), 13)
            self.assertEqual([labels[f"DEMO-{i:02}"] for i in range(1,7)],
                             ["01","02","03","04","05","06"])
            self.assertEqual(labels["DEMO-10"], "04")
            book.close()
            with self.assertRaises(FileExistsError):
                run(src, dst)
            duplicate = Path(tmp) / "duplicate.csv"
            duplicate.write_text(src.read_text(encoding="utf8").replace("DEMO-02","DEMO-01"), encoding="utf8")
            with self.assertRaises(AssertionError):
                run(duplicate, Path(tmp) / "invalid.xlsx")
