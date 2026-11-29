import tempfile
import unittest
from copy import copy
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import main
from test_financial_integrity import CalculatedSheet


TEMPLATES = Path(__file__).resolve().parents[1] / "templates"
LABEL = "Προείσπραξη Φ.Α."


class GasPrepaymentTests(unittest.TestCase):
    def setUp(self):
        self.common = load_workbook(TEMPLATES / "ΚΟΙΝΟΧΡΗΣΤΑ.xlsx")
        self.ledger = load_workbook(TEMPLATES / "ΒΙΒΛΙΟ ΕΣΟΔΩΝ_ΕΞΟΔΩΝ.xlsx")
        self.addCleanup(self.common.close)
        self.addCleanup(self.ledger.close)
        self.sheet, self.cash = self.common.active, self.ledger.active
        self.addCleanup(main.set_language, main.LANGUAGE)
        main.set_language("en")
        for row, area, factor in ((14, 50, 1), (15, 100, 0.25), (16, 100, 0)):
            self.sheet[f"C{row}"] = area
            self.sheet[f"E{row}"] = f"Fictional owner {row - 13}"
            self.sheet[f"H{row + 22}"] = factor

    def data(self, gas=10001, prepayment=5000):
        data = {"standard": dict.fromkeys(main.STANDARD_BILLS, 0)}
        data["standard"].update({"Φ.Α.": gas, LABEL: prepayment, "Καθαρισμός κοιν/στων": 3000})
        data.update(dict.fromkeys(main.ADDITIONAL_BILLS, ("", 0)))
        data["allocations"] = main.monthly_allocations(self.sheet, main.bill_amounts(data))
        return data

    def snapshot(self, sheet):
        return ({cell.coordinate: (cell.value, copy(cell._style)) for row in sheet for cell in row
                 if cell.value is not None or cell.has_style},
                str(sheet.merged_cells), str(sheet.print_area))

    def test_mapping_and_bilingual_labels(self):
        self.assertEqual(main.STANDARD_BILLS[LABEL], ("G11", "L15"))
        self.assertEqual(main.STANDARD_BILLS["Φ.Α."], ("G4", "L10"))
        for language, expected in (("en", "Natural gas prepayment"), ("el", LABEL)):
            main.set_language(language)
            self.assertEqual(main.BILL_LABELS[LABEL], expected)
            self.assertEqual(main.money_cents("50,25"), 5025)
            self.assertEqual(main.money_cents("0"), 0)
            with self.assertRaises(ValueError):
                main.money_cents("50.001")

    def test_independent_heating_allocations_and_zero_exclusion(self):
        allocations = self.data()["allocations"]
        self.assertEqual(allocations["G4"][:3], [6667, 3334, 0])
        self.assertEqual(allocations["G11"][:3], [3333, 1667, 0])
        self.assertEqual(sum(allocations["G4"]), 10001)
        self.assertEqual(sum(allocations["G11"]), 5000)
        self.assertEqual(allocations["G7"][:3], [600, 1200, 1200])

    def test_equal_weights_break_cent_ties_in_row_order(self):
        for row in range(14, 17):
            self.sheet[f"C{row}"] = 50
            self.sheet[f"H{row + 22}"] = None
        allocations = self.data(gas=10000, prepayment=10000)["allocations"]
        for address in ("G4", "G11"):
            self.assertEqual(allocations[address][:3], [3334, 3333, 3333])

    def test_no_heating_participant_rejected_for_prepayment(self):
        for row in range(36, 39):
            self.sheet[f"H{row}"] = 0
        with self.assertRaisesRegex(ValueError, "Heating cannot be allocated"):
            self.data(gas=0, prepayment=5000)
        self.assertEqual(sum(self.data(gas=0, prepayment=0)["allocations"]["G11"]), 0)

    def test_recorded_once_as_cash_expense_and_safe_round_trip(self):
        self.sheet["D8"] = 60
        data = self.data()
        for _ in range(2):
            main.record_expenses(self.sheet, self.cash, data)
        self.assertEqual((self.sheet["G4"].value, self.cash["L10"].value), (Decimal("100.01"), Decimal("100.01")))
        self.assertEqual((self.sheet["G11"].value, self.cash["L15"].value), (50, 50))
        self.assertEqual((self.sheet["E11"].value, self.cash["K15"].value), (LABEL, LABEL))
        self.assertEqual(sum(main.money_cents(self.cash[f"L{row}"].value, blank_zero=True)
                             for row in range(8, 21)), 24001)
        self.assertTrue(all(self.cash[f"F{row}"].value is None for row in range(9, 24)))
        with tempfile.TemporaryDirectory() as directory:
            paths = [Path(directory) / name for name in ("common.xlsx", "ledger.xlsx")]
            self.common.save(paths[0])
            self.ledger.save(paths[1])
            with main.workbook_pair(*paths) as (common, ledger, revisions):
                main.save_workbooks_safely(common, paths[0], ledger, paths[1], revisions=revisions)
            with main.workbook_pair(*paths) as (common, ledger, _):
                self.assertEqual(common.active["G11"].value, 50)
                self.assertEqual(ledger.active["L15"].value, 50)

    def test_report_subtotals_reconcile_and_cash_carries_forward(self):
        self.sheet["D8"] = 60
        data = self.data()
        main.record_expenses(self.sheet, self.cash, data)
        values = {address: self.sheet[address].value for address in main.OWNER_EXPENSES + main.TENANT_EXPENSES}
        values.update(D12=60, G12=180.01, L12=240.01, H30=30, I30=150.01,
                      J30=180.01, K30=60, L30=240.01, R11="OK")
        for index, address in enumerate(main.OWNER_EXPENSES + main.TENANT_EXPENSES):
            column = get_column_letter(25 + 3 * index)
            values.update({f"{column}{row}": amount for row, amount in zip(main.APARTMENT_ROWS, data["allocations"][address])})
        for row, general, heating, owner in ((14, 6, 100, 12), (15, 12, 50.01, 24), (16, 12, 0, 24)):
            tenant = general + heating
            values.update({f"H{row}": general, f"I{row}": heating, f"J{row}": tenant,
                           f"K{row}": owner, f"L{row}": tenant + owner,
                           f"S{row}": tenant, f"T{row}": owner, f"U{row}": tenant + owner,
                           f"O{row}": tenant + owner})
        report = CalculatedSheet(self.sheet.title, values)
        cash = CalculatedSheet(self.cash.title, {"F8": 1000, "F9": 200, "F31": 1200,
                              "L8": 30, "L10": 100.01, "L15": 50, "L16": 60,
                              "L31": 240.01, "L34": 959.99})
        main.reconcile_expenses("common.xlsx", report, "ledger.xlsx", cash,
                                detailed=True, expected_allocations=data["allocations"])
        closing = main.calculated_closing_cash("ledger.xlsx", cash)
        self.assertEqual(closing, 95999)
        _, _, _, _, next_cash = main.create_month_sheets(self.common, self.ledger, self.sheet.title, opening_cash=closing)
        self.assertEqual(next_cash["F8"].value, Decimal("959.99"))
        cash.values["L15"] = 0
        with self.assertRaises(ValueError):
            main.reconcile_expenses("common.xlsx", report, "ledger.xlsx", cash, detailed=True)

    def test_new_month_clears_amounts_preserves_labels_and_history(self):
        main.record_expenses(self.sheet, self.cash, self.data())
        before = self.snapshot(self.sheet), self.snapshot(self.cash)
        _, _, _, common, ledger = main.create_month_sheets(self.common, self.ledger, self.sheet.title, opening_cash=0)
        self.assertEqual((common["G11"].value, ledger["L15"].value), (None, None))
        self.assertEqual((common["E11"].value, ledger["K15"].value), (LABEL, LABEL))
        self.assertEqual((self.snapshot(self.sheet), self.snapshot(self.cash)), before)

    def test_legacy_blank_slots_migrate_only_on_new_month(self):
        self.sheet["E11"], self.cash["K15"] = None, None
        before = self.snapshot(self.sheet), self.snapshot(self.cash)
        main.validate_template_layout(self.common, self.ledger)
        _, _, _, common, ledger = main.create_month_sheets(self.common, self.ledger, self.sheet.title, opening_cash=0)
        self.assertEqual((common["E11"].value, ledger["K15"].value), (LABEL, LABEL))
        self.assertEqual((self.snapshot(self.sheet), self.snapshot(self.cash)), before)

    def test_occupied_legacy_cells_fail_without_modification(self):
        for book, address, value in ((self.common, "E11", "Custom charge"),
                                     (self.ledger, "K15", "Custom cash expense"),
                                     (self.common, "G11", 50), (self.ledger, "L15", "=20+30")):
            with self.subTest(cell=address):
                self.sheet["E11"], self.cash["K15"] = None, None
                self.sheet["G11"], self.cash["L15"] = None, None
                book.active[address] = value
                before = self.snapshot(self.sheet), self.snapshot(self.cash)
                with self.assertRaisesRegex(ValueError, rf"xlsx.*December 2025!{address}"):
                    main.create_month_sheets(self.common, self.ledger, self.sheet.title, opening_cash=0)
                self.assertEqual((self.snapshot(self.sheet), self.snapshot(self.cash)), before)
                self.assertEqual(len(self.common.worksheets), 1)
                self.assertEqual(len(self.ledger.worksheets), 1)

    def test_original_allocation_formulas_are_accepted_without_rewriting(self):
        before = self.snapshot(self.sheet)
        main.validate_template_layout(self.common, self.ledger)
        self.assertEqual(self.snapshot(self.sheet), before)

    def test_formula_allocation_and_report_use_heating_for_both_categories(self):
        main.set_expense_formulas(self.sheet)
        self.assertIn("$C$36", self.sheet["BP14"].value)
        self.assertIn("BR14", self.sheet["I14"].value)
        self.assertNotIn("BR14", self.sheet["H14"].value)
        main.validate_template_layout(self.common, self.ledger)

    def test_incompatible_merge_is_rejected_before_month_creation(self):
        self.sheet.merge_cells("G11:H11")
        with self.assertRaisesRegex(ValueError, r"xlsx.*December 2025!G11"):
            main.create_month_sheets(self.common, self.ledger, self.sheet.title, opening_cash=0)
        self.assertEqual(len(self.common.worksheets), 1)
        self.assertEqual(len(self.ledger.worksheets), 1)

    def test_legacy_hidden_formulas_are_recognized_but_not_mixed(self):
        main.set_expense_formulas(self.sheet, legacy=True, gas_prepayment=False)
        before = self.snapshot(self.sheet)
        main.validate_template_layout(self.common, self.ledger)
        self.assertEqual(self.snapshot(self.sheet), before)
        self.sheet["BP14"] = main.allocation_layout(True)["BP14"]
        with self.assertRaisesRegex(ValueError, "reserved allocation cell"):
            main.validate_template_layout(self.common, self.ledger)

    def test_legacy_conflict_reports_selected_filename_on_open(self):
        self.cash["K15"] = "Unrelated historical expense"
        with tempfile.TemporaryDirectory() as directory:
            paths = [Path(directory) / name for name in ("selected-common.xlsx", "selected-ledger.xlsx")]
            self.common.save(paths[0])
            self.ledger.save(paths[1])
            with self.assertRaisesRegex(ValueError, r"selected-ledger.xlsx.*December 2025!K15"):
                main.open_workbook_pair(*paths)


if __name__ == "__main__":
    unittest.main()
