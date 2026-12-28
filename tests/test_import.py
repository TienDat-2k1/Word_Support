import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from src.services import import_service, storage_service
from src.services.import_service import ImportSelection, Table, build_records, format_row_issues, read_table
from src.services.storage_service import DUP_RENAME, DUP_SKIP, DUP_UPDATE, ImportConflict, Store


def record(name, **values):
    return {"name": name, "values": values}


def confirm(store, records, mode):
    selection = ImportSelection(records, store.names())
    return selection.confirm(selection.plan(mode, store.names()), store.revision)


class ImportTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.data = self.root / "data.json"

    def test_csv_physical_lines_after_blank_rows_and_multiline_values(self):
        path = self.root / "input.csv"
        path.write_text(
            'Tên hồ sơ;Họ và tên;;Ngày sinh\n\n'
            'Một;"Nguyễn\nVăn A";;2/3/2000\n'
            'Hai;;cần tiêu đề;\n'
            'Ba;Trần B;;\n',
            encoding="utf-8-sig", newline="\r\n",
        )
        table = read_table(path)
        self.assertEqual(table.row_numbers, [3, 5, 6])
        result = build_records(table, ["Họ và tên", "Ngày sinh"])
        self.assertEqual(result.row_numbers, [3, 6])
        self.assertEqual(result.records[0]["values"]["Ngày sinh"], "02/03/2000")
        self.assertEqual(result.records[0]["values"]["Họ và tên"], "Nguyễn\r\nVăn A")
        self.assertEqual(result.empty_rows, 1)
        report = format_row_issues(result)
        self.assertIn("Dòng 5, cột C", report)
        self.assertIn("Dòng 5 — Bỏ dòng", report)

    def test_xlsx_reports_actual_row_and_column_for_numbers_and_excel_errors(self):
        path = self.root / "input.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.append([None, None])
        sheet.append(["Tên hồ sơ", "Giấy tờ"])
        sheet.append(["Chuỗi", "00012"])
        sheet.cell(5, 1, "Số")
        sheet.cell(5, 2, 123)
        sheet.cell(7, 1, "Lỗi")
        sheet.cell(7, 2, "#DIV/0!")
        book.save(path)
        book.close()
        result = build_records(read_table(path), ["CCCD"],
                               {0: import_service.TARGET_NAME, 1: "CCCD"})
        self.assertEqual(result.row_numbers, [3, 5])
        self.assertEqual([rec["values"]["CCCD"] for rec in result.records], ["00012", "123"])
        report = format_row_issues(result)
        self.assertIn("Dòng 5, cột B — Ô dạng số có thể mất số 0 đầu", report)
        self.assertIn("Dòng 7, cột B — Bỏ dòng do ô Excel báo lỗi", report)

    def test_limits_identify_scope_and_format_errors_report_position(self):
        path = self.root / "rows.csv"
        path.write_text("CCCD\n00001\n\n00002\n00003\n", encoding="utf-8")
        with patch.object(import_service, "MAX_ROWS", 2):
            result = build_records(read_table(path), ["CCCD"])
        self.assertEqual(result.row_numbers, [2, 4])
        self.assertIn("dòng 5", result.scope_notice)
        with patch.object(import_service, "MAX_CSV_BYTES", 8):
            with self.assertRaisesRegex(RuntimeError, "chia file"):
                read_table(path)
        path.write_text('Họ và tên,CCCD\nAn,123\n"chưa đóng', encoding="utf-8")
        with self.assertRaisesRegex(RuntimeError, "Dòng 3"):
            read_table(path)
        path.write_text("A,B\nA,B,C\n", encoding="utf-8")
        with patch.object(import_service, "MAX_COLS", 2):
            with self.assertRaisesRegex(RuntimeError, "Dòng 2, cột C"):
                read_table(path)
        self.assertFalse(self.data.exists())

    def test_xlsx_reports_physical_scan_limit_and_detects_actual_wide_rows(self):
        path = self.root / "sparse.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.cell(1, 1, "CCCD")
        sheet.cell(2, 1, "0001")
        sheet.cell(10, 1, "0010")
        book.save(path)
        with patch.object(import_service, "MAX_ROWS", 2):
            table = read_table(path)
        self.assertEqual(table.row_numbers, [2])
        self.assertIn("dòng 9", table.scope_notice)
        sheet.cell(2, 20, "extra")
        book.save(path)
        book.close()
        with patch.object(import_service, "MAX_COLS", 2):
            with self.assertRaisesRegex(RuntimeError, "Dòng 2, cột C"):
                read_table(path)

    def test_duplicate_targets_report_column_addresses_and_ambiguous_headers_are_not_learned(self):
        table = Table(["Mã", "Mã"], [["001", "002"]])
        with self.assertRaisesRegex(ValueError, "trùng ở cột A, B"):
            build_records(table, ["CCCD"], {0: "CCCD", 1: "CCCD"})
        self.assertEqual(import_service.learn_columns(table, {0: "CCCD", 1: None}), ({}, set()))

    def test_confirmed_modes_match_saved_actions_and_columns_in_one_commit(self):
        for mode, action in ((DUP_SKIP, "skip"), (DUP_UPDATE, "update"), (DUP_RENAME, "rename")):
            with self.subTest(mode=mode):
                store = Store(self.root / f"{mode}.json")
                store.save_record(record("An", keep="cũ"))
                previous = store.path.read_bytes()
                incoming = [record("An", code="001"), record("Bình", code="002")]
                batch = confirm(store, incoming, mode)
                self.assertEqual([line.action for line in batch.rows], [action, "add"])
                incoming[1]["values"]["code"] = "tampered"
                outcome = store.commit_import(batch, {"ma": "code"}, {"ghi chu"})
                self.assertEqual((outcome["added"], outcome["updated"], outcome["renamed"],
                                  len(outcome["skipped"])),
                                 (1, int(mode == DUP_UPDATE), int(mode == DUP_RENAME),
                                  int(mode == DUP_SKIP)))
                self.assertEqual(outcome["backup_path"].read_bytes(), previous)
                reopened = Store(store.path)
                self.assertEqual(reopened.records[-1]["values"], {"code": "002"})
                self.assertEqual(reopened.records[0]["values"].get("keep"), "cũ")
                self.assertEqual(reopened.aliases, {"ma": "code"})
                self.assertEqual(reopened.ignored_cols, ["ghi chu"])
                if mode == DUP_RENAME:
                    self.assertEqual(reopened.records[1]["name"], "An (2)")

    def test_selecting_only_later_duplicate_changes_exact_preview_action(self):
        store = Store(self.data)
        incoming = [record("An", code="001"), record("An", code="002")]
        selection = ImportSelection(incoming, [])
        selection.toggle(0)
        plan = selection.plan(DUP_SKIP, [])
        self.assertEqual(plan, [None, ("add", "An")])
        batch = selection.confirm(plan, store.revision)
        store.commit_import(batch, {}, ())
        self.assertEqual(Store(self.data).records, [incoming[1]])

    def test_identifier_preview_selects_exact_profile_and_preserves_excel_codes(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtCore import QSettings, Qt
        from PySide6.QtWidgets import QApplication, QFileDialog, QInputDialog, QMessageBox
        from docx import Document
        from src.ui_pyside import import_dialog
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        store = Store(self.data)
        for code, birth in (("0007", "01/01/2000"), ("0007", "02/01/2000"), ("7", "03/01/2000")):
            store.save_record(record("Trùng tên", **{"Mã hồ sơ": code, "Ngày sinh": birth}))
        ids = [row["profile_id"] for row in store.record_sources()]
        store.save()
        before = self.data.read_bytes()
        path = self.root / "Nhập.xlsx"
        book = Workbook()
        sheet = book.active
        for row in (
            ["Tên hồ sơ", "Mã hồ sơ", "Ghi chú"],
            ["Tên trong Excel", 7, "Cập nhật đúng người"],
            ["Trùng tên", "0008", "Hồ sơ mới"],
            ["Mã dạng số", 7, "Bỏ qua"],
            ["Thiếu mã", None, "Bỏ qua"],
            ["Dòng nhập trùng", "0008", "Bỏ qua"],
        ):
            sheet.append(row)
        sheet["B2"].number_format = "0000"
        book.save(path)
        book.close()
        raw = build_records(read_table(path), ["Mã hồ sơ", "Ghi chú"])
        self.assertEqual(raw.records[0]["values"]["Mã hồ sơ"], "7")
        document = Document()
        document.add_paragraph("{{Mã hồ sơ}} {{Ghi chú}}")
        document.save(self.root / "Mẫu.docx")
        with (patch("src.ui_pyside.window.Store", return_value=store),
              patch("src.services.template_service.TEMPLATE_DIR", self.root)):
            window = MainWindow(QSettings(str(self.root / "ui.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            window.refresh_templates()
        window._load_draft(0)

        def choose(*args):
            candidates = args[3]
            self.assertIn("01/01/2000", candidates[0])
            self.assertIn("02/01/2000", candidates[1])
            return candidates[1], True

        def preview(dialog):
            self.assertIsNone(dialog.identifier.currentData())
            dialog.identifier.setCurrentIndex(dialog.identifier.findData("Mã hồ sơ"))
            plan = dialog.model.plan
            self.assertEqual([item.action for item in plan], ["conflict"] * 5)
            self.assertEqual(dialog.model.matcher.keys, ("0007", "0008", "7", "", "0008"))
            self.assertEqual(plan[0].candidates, (0, 1))
            self.assertIn("dạng số Excel", plan[2].reason)
            self.assertIn("Thiếu mã", plan[3].reason)
            self.assertIn("Mã trùng", plan[4].reason)
            self.assertFalse(dialog.confirm.isEnabled())
            dialog.view.setCurrentIndex(dialog.model.index(0, 4))
            self.assertTrue(dialog.pick.isEnabled())
            with patch.object(QInputDialog, "getItem", side_effect=choose):
                dialog.pick.click()
            for row in (2, 3, 4):
                dialog.model.setData(dialog.model.index(row, 0), Qt.CheckState.Unchecked, Qt.ItemDataRole.CheckStateRole)
            self.assertEqual(dialog.model.plan[0].target_index, 1)
            self.assertEqual(dialog.model.plan[1].name, "Trùng tên (2)")
            self.assertTrue(dialog.confirm.isEnabled())
            self.assertEqual(self.data.read_bytes(), before)
            dialog.accept()
            return dialog.result()

        with (patch.object(QFileDialog, "getOpenFileName", return_value=(str(path), "")),
              patch.object(import_dialog.ImportDialog, "exec", preview),
              patch.object(window, "_can_leave", side_effect=AssertionError("Hồ sơ đang mở không phải đích nhập")),
              patch.object(QMessageBox, "warning", side_effect=AssertionError("Không được báo lỗi nhập")),
              patch.object(import_dialog, "show_report") as report):
            import_dialog.import_records(window)
        reopened = Store(self.data)
        self.assertEqual(reopened.names(), ["Trùng tên", "Trùng tên", "Trùng tên", "Trùng tên (2)"])
        self.assertEqual([row.get("profile_id") for row in reopened.records[:3]], ids)
        first, second, third, new = reopened.records
        self.assertNotIn("Ghi chú", first["values"])
        self.assertEqual(second["values"], {"Mã hồ sơ": "0007", "Ngày sinh": "02/01/2000", "Ghi chú": "Cập nhật đúng người"})
        self.assertEqual(second["xlsx_source"]["row"], 2)
        self.assertEqual(third["values"]["Mã hồ sơ"], "7")
        self.assertEqual(new["values"]["Mã hồ sơ"], "0008")
        self.assertEqual(new["xlsx_source"]["row"], 3)
        self.assertEqual(self.data.with_name("data.json.before-import.bak").read_bytes(), before)
        self.assertIn("1 dòng cập nhật cho 1 hồ sơ", report.call_args.args[2])
        window.close()
        app.processEvents()

    def test_identifier_confirmation_blocks_conflicts_and_detects_changed_store(self):
        store = Store(self.data)
        store.save_record(record("Cũ", Code="001"))
        result = build_records(Table(["Code"], [["001"], ["001"]]), ["Code"])
        matcher = import_service.IdentifierMatching(result, "Code", store.records)
        selection = ImportSelection(result.records, store.names(), result.row_numbers)
        with self.assertRaisesRegex(ValueError, "các dòng cần đối chiếu"):
            selection.confirm(matcher.plan([0, 1]), store.revision)
        batch = selection.confirm(matcher.plan([0]), store.revision)
        other = Store(self.data)
        other.save_record(record("Mới", Code="009"), 0)
        with self.assertRaises(ImportConflict):
            store.commit_import(batch, {}, ())
        self.assertEqual(Store(self.data).names(), ["Mới"])
        self.assertEqual(list(self.root.glob("*.bak")), [])

    def test_atomic_write_failure_leaves_records_and_mapping_unchanged_and_keeps_backup(self):
        store = Store(self.data)
        store.save_record(record("An", code="001"))
        store.remember_columns({"ma": "code"}, {"ghi chu"})
        previous = self.data.read_bytes()
        batch = confirm(store, [record("An", code="002")], DUP_UPDATE)
        with patch.object(store, "_replace_file", side_effect=OSError("disk full")):
            with self.assertRaisesRegex(OSError, "disk full"):
                store.commit_import(batch, {"ho so": "code"}, {"ma"})
        self.assertEqual(self.data.read_bytes(), previous)
        self.assertEqual(store.records, [record("An", code="001")])
        self.assertEqual(store.aliases, {"ma": "code"})
        self.assertEqual(store.ignored_cols, ["ghi chu"])
        backups = list(self.root.glob("data.json.before-import*.bak"))
        self.assertEqual([path.read_bytes() for path in backups], [previous])
        outcome = store.commit_import(batch, {"ho so": "code"}, {"ma"})
        self.assertNotEqual(outcome["backup_path"], backups[0])
        self.assertEqual(Store(self.data).aliases, {"ho so": "code"})

    def test_backup_failure_blocks_import_even_with_valid_confirmed_plan(self):
        store = Store(self.data)
        store.save_record(record("An", code="001"))
        previous = self.data.read_bytes()
        batch = confirm(store, [record("Bình", code="002")], DUP_SKIP)
        with patch.object(storage_service, "staged_file", side_effect=OSError("backup inaccessible")):
            with self.assertRaisesRegex(OSError, "backup inaccessible"):
                store.commit_import(batch, {"ma": "code"}, ())
        self.assertEqual(self.data.read_bytes(), previous)
        self.assertEqual(store.names(), ["An"])
        self.assertEqual(store.aliases, {})
        self.assertEqual(list(self.root.glob("*.bak")), [])

    def test_concurrent_writer_invalidates_preview_and_no_import_backup_is_created(self):
        first, second = Store(self.data), Store(self.data)
        batch = confirm(second, [record("An", code="from preview")], DUP_RENAME)
        first.save_record(record("An", code="from other instance"))
        with self.assertRaisesRegex(ImportConflict, "đã thay đổi"):
            second.commit_import(batch, {"ma": "code"}, ())
        self.assertEqual(Store(self.data).records, [record("An", code="from other instance")])
        self.assertEqual(second.records, [])
        self.assertEqual(second.aliases, {})
        self.assertEqual(list(self.root.glob("*.bak")), [])

    def test_legacy_source_edit_invalidates_preview_before_creating_primary(self):
        legacy = self.root / "du_lieu.json"
        original = json.dumps({"records": [record("An", code="001")]})
        legacy.write_text(original, encoding="utf-8")
        with patch.object(storage_service, "DATA_FILE", self.data):
            store = Store()
        batch = confirm(store, [record("An", code="002")], DUP_UPDATE)
        legacy.write_text(original.replace("001", "003"), encoding="utf-8")
        with self.assertRaisesRegex(ImportConflict, "Tệp hồ sơ cũ đã thay đổi"):
            store.commit_import(batch, {}, ())
        self.assertFalse(self.data.exists())
        self.assertEqual(list(self.root.glob("*.bak")), [])

    def test_first_import_preserves_recoverable_legacy_bytes_and_settings(self):
        legacy = self.root / "du_lieu.json"
        rules = {"Nhóm/Mẫu.docx": ["CCCD"]}
        original = json.dumps({"records": [record("An", code="001")], "template_required_fields": rules},
                              ensure_ascii=False, indent=2).encode("utf-8")
        legacy.write_bytes(original)
        with patch.object(storage_service, "DATA_FILE", self.data):
            store = Store()
        batch = confirm(store, [record("An", code="002")], DUP_UPDATE)
        outcome = store.commit_import(batch, {}, ())
        backup = Path(outcome["backup_path"])
        self.assertEqual(backup.read_bytes(), original)
        self.assertEqual(legacy.read_bytes(), original)
        self.assertEqual(Store(backup).records, [record("An", code="001")])
        reopened = Store(self.data)
        self.assertEqual(reopened.records, [record("An", code="002")])
        self.assertEqual(reopened.template_required_fields, rules)
