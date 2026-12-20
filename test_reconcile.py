import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook, Workbook
from reconcile import reconcile


class Comparison(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.a, self.b, self.out = [Path(folder.name, f"{i}.xlsx") for i in range(3)]
        for path, rows in [(self.a, [("001", 1), ("2", 2), ("3", 4), ("3", 5), ("4", 9)]),
                           (self.b, [("2", 1), ("001", 1.1), ("5", 6), ("4", "=1+8")])]:
            book = Workbook()
            book.active.append(["ID", "Amount"])
            for row in rows:
                book.active.append(row)
            book.save(path)

    def test_report(self):
        counts = reconcile(self.a, self.b, self.out, tolerance=".1")
        self.assertEqual(counts, {"Match": 1, "Mismatch": 1, "Duplicate ID": 1,
                                  "Invalid amount": 1, "Only right": 1})
        sheet = load_workbook(self.out)["Comparison"]
        self.assertEqual(sheet["A2"].value, "001")
        self.assertEqual(sheet["G3"].value, -1)
        self.assertEqual(sheet["C4"].value, "4, 5")

    def test_no_overwrite(self):
        with self.assertRaises(FileExistsError):
            reconcile(self.a, self.b, self.a)

    def test_invalid_inputs(self):
        for options in ({"key": "Missing"}, {"tolerance": "-1"}, {"tolerance": "NaN"}):
            with self.assertRaises(ValueError):
                reconcile(self.a, self.b, self.out, **options)
