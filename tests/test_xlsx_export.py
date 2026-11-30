import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from src.services.import_service import ImportSelection, auto_mapping, build_records, read_table, xlsx_source_mapping
from src.services.storage_service import DUP_RENAME, DUP_UPDATE, Store
from src.services.task_service import TaskCancelled, TaskContext
from src.services.xlsx_service import XlsxError, prepare_xlsx_export, write_xlsx_export
from src.utils import file_utils


class XlsxExportTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.path = self.root / "dau-vao.xlsx"
        self.store = Store(self.root / "data.json")
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Hồ sơ"
        sheet.append(["Tên hồ sơ", "Mã", "Kết quả", "Cột riêng"])
        sheet.append(["An", "0001", "=1+1", "giữ nguyên"])
        sheet["B2"].font = Font(bold=True)
        sheet["B2"].number_format = "@"
        sheet.cell(4, 1, "Bình")
        sheet.cell(4, 2, "0002")
        workbook.create_sheet("Hướng dẫn")["A1"] = "Nội dung trang phụ"
        workbook.save(self.path)
        workbook.close()

    def import_rows(self, mode=DUP_UPDATE, uncheck=()):
        table = read_table(self.path)
        fields = ("Mã", "Kết quả")
        mapping = auto_mapping(table, fields)
        result = build_records(table, fields, mapping)
        selection = ImportSelection(result.records, self.store.names(), result.row_numbers)
        selection.set_checked(uncheck, False)
        batch = selection.confirm(selection.plan(mode, self.store.names()), self.store.revision)
        self.store.commit_import(batch, {}, (), xlsx_source_mapping(table, mapping))

    def edit(self, index, *, name=None, **changes):
        current = self.store.records[index]
        values = {**current["values"], **changes}
        self.store.save_record({"name": name or current["name"], "values": values}, index)

    def plan(self):
        return prepare_xlsx_export(self.store, self.store.records[0]["xlsx_source"])

    def test_copy_preserves_layout_and_only_writes_edited_cells(self):
        self.import_rows()
        self.assertEqual([record["xlsx_source"]["row"] for record in self.store.records], [2, 4])
        self.assertFalse(self.plan().changes)
        self.edit(0, **{"Mã": "0005", "Kết quả": "4"})
        self.edit(1, name="Bình mới", **{"Mã": "=7+2"})
        self.store = Store(self.store.path)
        plan = self.plan()
        self.assertEqual([change.address for change in plan.changes], ["B2", "A4", "B4"])
        self.assertIn("C2", plan.skipped[0])
        original = self.path.read_bytes()
        output = self.root / "ban-sao.xlsx"
        self.assertIsNone(write_xlsx_export(self.store, plan, output, False))
        self.assertEqual(self.path.read_bytes(), original)
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        sheet = workbook["Hồ sơ"]
        self.assertEqual(sheet["B2"].value, "0005")
        self.assertEqual(sheet["B2"].number_format, "@")
        self.assertTrue(sheet["B2"].font.bold)
        self.assertEqual(sheet["C2"].value, "=1+1")
        self.assertEqual(sheet["D2"].value, "giữ nguyên")
        self.assertEqual(sheet["A4"].value, "Bình mới")
        self.assertEqual((sheet["B4"].value, sheet["B4"].data_type), ("=7+2", "s"))
        self.assertEqual(workbook["Hướng dẫn"]["A1"].value, "Nội dung trang phụ")

    def test_original_backup_and_successive_writes_after_reopening(self):
        self.import_rows()
        self.edit(0, **{"Mã": "9999"})
        original = self.path.read_bytes()
        backup = write_xlsx_export(self.store, self.plan(), self.path, True)
        self.assertEqual(backup.read_bytes(), original)
        self.store = Store(self.store.path)
        self.assertFalse(self.plan().changes)
        self.edit(0, **{"Mã": "0001"})
        self.edit(1, **{"Mã": ""})
        after_first_write = self.path.read_bytes()
        backup2 = write_xlsx_export(self.store, self.plan(), self.path, True)
        self.assertNotEqual(backup2, backup)
        self.assertEqual(backup2.read_bytes(), after_first_write)
        workbook = load_workbook(self.path)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.active["B2"].value, "0001")
        self.assertIsNone(workbook.active["B4"].value)

    def test_cancel_xlsx_before_commit_preserves_original_and_link(self):
        self.import_rows()
        self.edit(0, **{"Mã": "9999"})
        plan = self.plan()
        before = self.path.read_bytes()
        revision = self.store.revision
        save = Workbook.save
        task = TaskContext()

        def save_then_cancel(workbook, path):
            save(workbook, path)
            task.request_stop()

        with patch.object(Workbook, "save", save_then_cancel), self.assertRaises(TaskCancelled):
            write_xlsx_export(self.store, plan, self.path, True, task=task)
        self.assertEqual(self.path.read_bytes(), before)
        self.assertEqual(self.store.revision, revision)
        self.assertFalse(list(self.root.glob("*.truoc-khi-cap-nhat.xlsx")))
        self.assertFalse(list(self.root.glob(".word-support-*.tmp")))

    def test_external_changes_block_preview_and_confirmed_write(self):
        self.import_rows()
        self.edit(0, **{"Mã": "1000"})
        plan = self.plan()
        workbook = load_workbook(self.path)
        workbook.active.insert_rows(2)
        workbook.save(self.path)
        workbook.close()
        modified = self.path.read_bytes()
        with self.assertRaisesRegex(XlsxError, "đã thay đổi"):
            self.plan()
        with self.assertRaisesRegex(XlsxError, "đã thay đổi"):
            write_xlsx_export(self.store, plan, self.path, True)
        self.assertEqual(self.path.read_bytes(), modified)
        self.assertFalse(list(self.root.glob("*.truoc-khi-cap-nhat.xlsx")))

    def test_retry_after_failure_to_replace_original(self):
        self.import_rows()
        self.edit(0, **{"Mã": "9696"})
        original = self.path.read_bytes()
        replace = file_utils.os.replace

        def deny_original(source, destination):
            if destination == self.path:
                raise PermissionError("Tệp nguồn đang bị khóa")
            return replace(source, destination)

        with patch.object(file_utils.os, "replace", side_effect=deny_original):
            with self.assertRaises(PermissionError):
                write_xlsx_export(self.store, self.plan(), self.path, True)
        self.assertEqual(self.path.read_bytes(), original)
        self.store = Store(self.store.path)
        self.assertEqual(len(self.plan().changes), 1)
        write_xlsx_export(self.store, self.plan(), self.path, True)
        self.assertFalse(self.plan().changes)

    def test_reimport_links_only_selected_rows_to_latest_target(self):
        self.import_rows(uncheck=(0,))
        self.assertEqual(self.store.records[0]["xlsx_source"]["row"], 4)
        self.import_rows(DUP_RENAME, uncheck=(0,))
        self.assertEqual(self.store.names(), ["Bình", "Bình (2)"])
        self.assertNotIn("xlsx_source", self.store.records[0])
        self.assertEqual(self.store.records[1]["xlsx_source"]["row"], 4)
        self.assertFalse(prepare_xlsx_export(self.store, self.store.records[1]["xlsx_source"]).changes)
