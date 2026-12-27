import unittest
from pathlib import Path

from openpyxl import load_workbook

import main


TEMPLATES = Path(__file__).resolve().parents[1] / "templates"


class ManagementExpensesTests(unittest.TestCase):
    def setUp(self):
        self.common = load_workbook(TEMPLATES / "ΚΟΙΝΟΧΡΗΣΤΑ.xlsx")
        self.ledger = load_workbook(TEMPLATES / "ΒΙΒΛΙΟ ΕΣΟΔΩΝ_ΕΞΟΔΩΝ.xlsx")
        self.addCleanup(self.common.close)
        self.addCleanup(self.ledger.close)

    def test_old_labels_are_accepted_without_changing_existing_records(self):
        sheet = self.ledger.active
        sheet["L16"], sheet["F8"], sheet["F9"] = 45, 600, 70
        for label in ("Αμοιβή διαχείρισης", "Αμοιβή Διαχείρισης", "Εξοδα διαχείρισης",
                      "Έξοδα Διαχείρισης", "Management Fee", "Management Expenses"):
            with self.subTest(label=label):
                sheet["K16"] = label
                before = {cell.coordinate: cell.value for row in sheet for cell in row if cell.value is not None}
                main.validate_template_layout(self.common, self.ledger)
                self.assertEqual({cell.coordinate: cell.value for row in sheet for cell in row if cell.value is not None}, before)

    def test_new_month_uses_new_labels_and_preserves_old_month_and_amounts(self):
        original, original_cash = self.common.active, self.ledger.active
        original["A8"] = original_cash["K16"] = "Αμοιβή διαχείρισης"
        original["D8"], original["M14"], original["N14"] = 45, 12, -7
        original_cash["L16"], original_cash["F8"] = 45, 600
        _, _, _, sheet, cash = main.create_month_sheets(
            self.common, self.ledger, original.title, opening_cash=55500,
        )
        self.assertEqual((sheet["A8"].value, cash["K16"].value), ("Έξοδα Διαχείρισης",) * 2)
        self.assertEqual(sheet["D8"].value, 45)
        self.assertEqual(cash["F8"].value, 555)
        for _ in range(2):
            main.record_management_fee(sheet, cash)
        self.assertEqual((cash["K16"].value, cash["L16"].value), ("Έξοδα Διαχείρισης", 45))
        self.assertTrue(all(cash[f"F{row}"].value is None for row in range(9, 24)))
        self.assertEqual((original["A8"].value, original_cash["K16"].value), ("Αμοιβή διαχείρισης",) * 2)
        self.assertEqual((original["D8"].value, original["M14"].value, original["N14"].value), (45, 12, -7))
        self.assertEqual((original_cash["F8"].value, original_cash["L16"].value), (600, 45))


if __name__ == "__main__":
    unittest.main()
