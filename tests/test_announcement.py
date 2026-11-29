import os
import shutil
import tempfile
import unittest
from copy import copy
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import load_workbook

import main


class AnnouncementTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.paths = tuple(Path(folder.name) / name for name in ("common.xlsx", "ledger.xlsx"))
        templates = Path(__file__).resolve().parents[1] / "templates"
        for source, destination in zip(("ΚΟΙΝΟΧΡΗΣΤΑ.xlsx", "ΒΙΒΛΙΟ ΕΣΟΔΩΝ_ΕΞΟΔΩΝ.xlsx"), self.paths):
            shutil.copy2(templates / source, destination)
        with main.workbook_pair(*self.paths) as (common, ledger, _):
            common.active["I3"] = "Existing announcement"
            common.save(self.paths[0])
        self.revisions = tuple(main.workbook_revision(path) for path in self.paths)

    def read(self):
        with main.workbook_pair(*self.paths) as (common, _, _):
            return main.announcement_text(common.worksheets[-1])

    def save(self, text):
        self.revisions, warnings = main.save_announcement(*self.paths, self.revisions, text)
        self.assertEqual(warnings, [])

    def test_read_existing_announcement(self):
        self.assertEqual(self.read(), "Existing announcement")

    def test_save_replace_clear_and_multiline(self):
        for text in ("New announcement", "Replacement", "", "First line\nΔεύτερη γραμμή\n"):
            with self.subTest(text=text):
                self.save(text)
                self.assertEqual(self.read(), text)
                if not text:
                    with main.workbook_pair(*self.paths) as (common, _, _):
                        self.assertIsNone(common.active["I3"].value)

    def test_formula_is_literal_text(self):
        self.save("=SUM(A1:A10)\nSecond line")
        with main.workbook_pair(*self.paths) as (common, _, _):
            self.assertEqual(common.active["I3"].data_type, "s")
            self.assertEqual(common.active["I3"].value, "=SUM(A1:A10)\nSecond line")

    def test_other_cells_layout_and_ledger_are_unchanged(self):
        with main.workbook_pair(*self.paths) as (common, _, _):
            sheet = common.active
            cells = {cell.coordinate: (cell.value, cell.data_type, copy(cell._style))
                     for row in sheet for cell in row if cell.coordinate != "I3"}
            style = copy(sheet["I3"]._style)
            merged = str(sheet.merged_cells)
            print_area = str(sheet.print_area)
        ledger_bytes = self.paths[1].read_bytes()
        self.save("Changed")
        with main.workbook_pair(*self.paths) as (common, _, _):
            sheet = common.active
            self.assertEqual(cells, {cell.coordinate: (cell.value, cell.data_type, copy(cell._style))
                                    for row in sheet for cell in row if cell.coordinate != "I3"})
            self.assertEqual(sheet["I3"]._style, style)
            self.assertEqual(str(sheet.merged_cells), merged)
            self.assertIn("I3:P6", merged)
            self.assertEqual(str(sheet.print_area), print_area)
        self.assertEqual(self.paths[1].read_bytes(), ledger_bytes)

    def test_next_month_carries_announcement_and_preserves_history(self):
        with main.workbook_pair(*self.paths) as (common, ledger, revisions):
            old_name = common.sheetnames[-1]
            main.create_month_sheets(common, ledger, old_name, opening_cash=100000)
            main.save_workbooks_safely(common, self.paths[0], ledger, self.paths[1], revisions=revisions)
        self.revisions = tuple(main.workbook_revision(path) for path in self.paths)
        self.assertEqual(self.read(), "Existing announcement")
        self.save("Latest month only")
        with main.workbook_pair(*self.paths) as (common, _, _):
            self.assertEqual(common[old_name]["I3"].value, "Existing announcement")
            self.assertEqual(common.worksheets[-1]["I3"].value, "Latest month only")

    def test_failed_replacement_preserves_originals(self):
        originals = [path.read_bytes() for path in self.paths]
        replace = os.replace
        failures = []

        def fail(source, destination):
            if Path(source).name.startswith(".bem-new-"):
                failures.append(Path(destination).resolve())
                raise PermissionError("announcement replacement blocked")
            return replace(source, destination)

        with patch.object(main.os, "replace", fail):
            with self.assertRaisesRegex(PermissionError, "replacement blocked"):
                self.save("Must not persist")
        self.assertEqual(failures, [self.paths[0].resolve()])
        self.assertEqual([path.read_bytes() for path in self.paths], originals)

    def test_conflicting_workbook_is_not_overwritten(self):
        for index in (0, 1):
            with self.subTest(workbook=index):
                path = self.paths[index]
                original = path.read_bytes()
                path.write_bytes(original + b"external edit")
                with self.assertRaisesRegex(ValueError, "changed on disk"):
                    self.save("Conflict")
                self.assertEqual(path.read_bytes(), original + b"external edit")
                path.write_bytes(original)

    def test_lock_blocks_save(self):
        original = self.paths[0].read_bytes()
        lock = main.lock_path(self.paths[0])
        lock.touch()
        with self.assertRaises(ValueError):
            self.save("Locked")
        self.assertEqual(self.paths[0].read_bytes(), original)

    def test_ledger_change_during_staging_blocks_save(self):
        original = self.paths[0].read_bytes()
        save = main.Workbook.save
        staged = []

        def change_ledger(book, path):
            save(book, path)
            staged.append(path)
            with self.paths[1].open("ab") as ledger:
                ledger.write(b"external edit during staging")

        with patch.object(main.Workbook, "save", change_ledger):
            with self.assertRaisesRegex(ValueError, "changed on disk"):
                self.save("Must not persist")
        self.assertEqual(len(staged), 1)
        self.assertEqual(self.paths[0].read_bytes(), original)
        self.assertTrue(self.paths[1].read_bytes().endswith(b"external edit during staging"))

    def test_overlong_text_preserves_original(self):
        original = self.paths[0].read_bytes()
        with self.assertRaisesRegex(ValueError, "cell limit"):
            self.save("x" * 32768)
        self.assertEqual(self.paths[0].read_bytes(), original)

    def test_unsaved_apartment_changes_are_not_saved_and_revisions_refresh(self):
        with main.workbook_pair(*self.paths) as (common, ledger, revisions):
            original_owner = common.active["E14"].value

            def form(sheet, save_properties, *, initial, save_announcement):
                # Even an in-memory property mutation must not leak into this save.
                sheet["E14"] = "Unsaved fictional owner"
                save_announcement("Independent announcement")
                with main.workbook_pair(*self.paths) as (saved, _, _):
                    self.assertEqual(saved.active["E14"].value, original_owner)
                    self.assertEqual(saved.active["I3"].value, "Independent announcement")
                self.assertEqual(sheet["I3"].value, "Independent announcement")
                save_announcement("Second save with refreshed revision")
                properties = [("", 10, "", "Fictional saved owner", None)] + [("", None, "", "", None)] * 14
                self.assertTrue(save_properties(properties, 0))

            with patch.object(main, "launch_edit_dashboard", form), patch.object(
                main, "previous_finances", return_value=([(0, 0, 0)] * 15, 0),
            ):
                main.edit_properties(*self.paths, common, ledger, revisions)
        self.assertEqual(self.read(), "Second save with refreshed revision")

    def test_editor_save_cancel_and_failure_in_both_languages(self):
        for language, title, save_label, cancel_label in (
            ("en", "Edit announcement", "Save", "Cancel"),
            ("el", "Επεξεργασία ανακοίνωσης", "Αποθήκευση", "Ακύρωση"),
        ):
            for action in ("save", "cancel", "failure"):
                with self.subTest(language=language, action=action), main.workbook_pair(*self.paths) as (common, _, _):
                    parent, window, editor, save = Mock(), Mock(), Mock(), Mock(return_value=[])
                    editor.get.return_value = "Edited text\n"
                    if action == "failure":
                        save.side_effect = PermissionError("Save blocked")
                    with patch.object(main, "LANGUAGE", language), patch.object(
                        main.tk, "Toplevel", return_value=window,
                    ), patch.object(main.tk, "Text", return_value=editor), patch.object(
                        main.tk, "Frame",
                    ), patch.object(main.tk, "Button") as button, patch.object(
                        main.messagebox, "showinfo",
                    ) as info, patch.object(main.messagebox, "showerror") as error:
                        main.launch_announcement_editor(parent, common.active, save)
                        window.title.assert_called_once_with(title)
                        window.transient.assert_called_once_with(parent)
                        window.grab_set.assert_called_once()
                        parent.wait_window.assert_called_once_with(window)
                        editor.insert.assert_called_once_with("1.0", "Existing announcement")
                        controls = {call.kwargs["text"]: call.kwargs["command"] for call in button.call_args_list}
                        self.assertEqual(set(controls), {save_label, cancel_label})
                        controls[cancel_label if action == "cancel" else save_label]()
                        if action == "cancel":
                            save.assert_not_called()
                        else:
                            save.assert_called_once_with("Edited text\n")
                            editor.get.assert_called_once_with("1.0", "end-1c")
                        if action == "failure":
                            window.destroy.assert_not_called()
                            info.assert_not_called()
                            self.assertIn("Save blocked", error.call_args.args[1])
                        else:
                            window.destroy.assert_called_once()
                            error.assert_not_called()


if __name__ == "__main__":
    unittest.main()
