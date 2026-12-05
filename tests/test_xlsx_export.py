import os
import tempfile
import unittest
from datetime import datetime, time, timedelta
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table

from src.services.import_service import ImportSelection, auto_mapping, build_records, read_table, xlsx_source_mapping
from src.services.storage_service import DUP_RENAME, DUP_UPDATE, Store
from src.services.task_service import TaskCancelled, TaskContext
from src.services.xlsx_service import (
    XlsxError, find_xlsx_rows, match_xlsx_columns, prepare_xlsx_export, prepare_xlsx_target_export,
    read_xlsx_target, trusted_xlsx_source, write_xlsx_export, xlsx_record_values,
)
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

    def test_successive_original_writes_leave_no_backup(self):
        self.import_rows()
        self.edit(0, **{"Mã": "9999"})
        write_xlsx_export(self.store, self.plan(), self.path, True)
        self.store = Store(self.store.path)
        self.assertFalse(self.plan().changes)
        self.edit(0, **{"Mã": "0001"})
        self.edit(1, **{"Mã": ""})
        write_xlsx_export(self.store, self.plan(), self.path, True)
        self.assertEqual(list(self.root.glob("*.xlsx")), [self.path])
        if os.name == "nt":
            self.assertFalse(list(self.root.glob("*.xlsx.lock")))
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
        if os.name == "nt":
            self.assertFalse(list(self.root.glob("*.xlsx.lock")))

    @unittest.skipUnless(os.name == "nt", "Khóa tạm Windows")
    def test_temporary_excel_lock_blocks_another_writer_and_is_removed(self):
        with file_utils.write_lock(self.path, temporary=True):
            with self.assertRaises(OSError), file_utils.write_lock(self.path, temporary=True):
                self.fail("Hai tác vụ cùng giữ khóa Excel")
        self.assertFalse(list(self.root.glob("*.xlsx.lock")))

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

    def test_match_current_record_in_another_sheet_with_reordered_columns_and_rows(self):
        workbook = Workbook()
        sheet = workbook.create_sheet("Danh sách")
        sheet.append(["Tiêu đề báo cáo"])
        sheet.append(["Số căn cước", "Ho va ten", "Kết quả", "Mã HS", "Ghi chú"])
        sheet.append(["0123", "Bình", None, "0002", "Ghi chú khác"])
        sheet.append([7, "Tên cũ", "=2+2", 1, "Giữ nguyên"])
        sheet["D4"].number_format = "0000"
        sheet["A4"].font = Font(bold=True)
        workbook.save(self.path)
        workbook.close()
        original = self.path.read_bytes()
        record = {"name": "Hồ sơ An", "values": {"Họ và tên": "Nguyễn Ánh An", "Mã hồ sơ": "0001",
                                                "CCCD": "000123456789", "Kết quả": "5", "Ghi chú": " "}}

        target = read_xlsx_target(self.path, "Danh sách", 2)
        mapping = match_xlsx_columns(target.headers, xlsx_record_values(record))
        self.assertEqual(mapping, {1: "CCCD", 2: "Họ và tên", 3: "Kết quả", 4: "Mã hồ sơ", 5: "Ghi chú"})
        rows = find_xlsx_rows(target, record, mapping)
        self.assertEqual(rows.automatic, 4)
        plan = prepare_xlsx_target_export(self.store, target, record, mapping, rows.automatic)
        self.assertEqual([item.address for item in plan.changes], ["A4", "B4"])
        self.assertIn("C4", plan.skipped[0])
        output = self.root / "ket-qua.xlsx"
        write_xlsx_export(self.store, plan, output, False)
        self.assertEqual(self.path.read_bytes(), original)
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        sheet = workbook["Danh sách"]
        self.assertEqual([cell.value for cell in sheet[4]], ["000123456789", "Nguyễn Ánh An",
                                                           "=2+2", 1, "Giữ nguyên"])
        self.assertEqual(sheet["D4"].number_format, "0000")
        self.assertTrue(sheet["A4"].font.bold)
        self.assertEqual(sheet["A3"].value, "0123")
        self.assertEqual(sheet["A4"].data_type, "s")

    def test_duplicates_and_name_only_require_explicit_row(self):
        workbook = Workbook()
        workbook.active.append(["Mã hồ sơ", "Họ tên"])
        workbook.active.append(["001", "Nguyễn Ánh"])
        workbook.active.append(["001", "Nguyen Anh"])
        workbook.active.append(["002", "Người khác"])
        workbook.save(self.path)
        workbook.close()
        target = read_xlsx_target(self.path)
        record = {"name": "Hồ sơ", "values": {"Mã hồ sơ": "001", "Họ và tên": "Nguyễn Ánh"}}
        rows = find_xlsx_rows(target, record, {1: "Mã hồ sơ", 2: "Họ và tên"}, linked_row=2)
        self.assertIsNone(rows.automatic)
        self.assertEqual([row for row, _ in rows.matches], [2, 3])
        rows = find_xlsx_rows(target, record, {2: "Họ và tên"})
        self.assertIsNone(rows.automatic)
        self.assertEqual([row for row, _ in rows.matches], [2, 3])
        self.assertEqual(match_xlsx_columns(("Họ tên", "Ho ten", "CCCD", "Số căn cước"),
                                           ("Họ và tên", "CCCD")), {})
        self.assertEqual(match_xlsx_columns(("Cột khác",), ("CCCD",), remembered={"cot khac": "CCCD"}),
                         {1: "CCCD"})

    def test_append_extends_excel_table_and_keeps_existing_cells(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Mã hồ sơ", "Tên hồ sơ"])
        sheet.append(["0001", "Người thứ nhất"])
        sheet.add_table(Table(displayName="HoSo", ref="A1:B2"))
        workbook.save(self.path)
        workbook.close()
        target = read_xlsx_target(self.path)
        record = {"name": "Hồ sơ thứ hai", "values": {"Mã hồ sơ": "0002"}}
        mapping = match_xlsx_columns(target.headers, xlsx_record_values(record))
        rows = find_xlsx_rows(target, record, mapping)
        self.assertFalse(rows.matches)
        plan = prepare_xlsx_target_export(self.store, target, record, mapping)
        self.assertEqual(plan.append_row, 3)
        write_xlsx_export(self.store, plan, self.path, True)
        self.assertEqual(list(self.root.glob("*.xlsx")), [self.path])
        self.assertFalse(self.store.xlsx_writebacks)
        workbook = load_workbook(self.path)
        self.addCleanup(workbook.close)
        sheet = workbook.active
        self.assertEqual(sheet.tables["HoSo"].ref, "A1:B3")
        self.assertEqual(sheet.tables["HoSo"].autoFilter.ref, "A1:B3")
        self.assertEqual([cell.value for cell in sheet[2]], ["0001", "Người thứ nhất"])
        self.assertEqual([cell.value for cell in sheet[3]], ["0002", "Hồ sơ thứ hai"])

    def test_target_revision_is_checked_between_selection_preview_and_write(self):
        target = read_xlsx_target(self.path)
        record = {"name": "An mới", "values": {"Mã": "0001"}}
        plan = prepare_xlsx_target_export(self.store, target, record, {1: "", 2: "Mã"}, 2)
        workbook = load_workbook(self.path)
        workbook.active["B2"] = "0005"
        workbook.save(self.path)
        workbook.close()
        changed = self.path.read_bytes()
        with self.assertRaisesRegex(XlsxError, "đã thay đổi"):
            find_xlsx_rows(target, record, {1: ""})
        with self.assertRaisesRegex(XlsxError, "đã thay đổi"):
            prepare_xlsx_target_export(self.store, target, record, {1: ""}, 2)
        with self.assertRaisesRegex(XlsxError, "đã thay đổi"):
            write_xlsx_export(self.store, plan, self.path, True)
        self.assertEqual(self.path.read_bytes(), changed)
        self.assertFalse(list(self.root.glob("*.truoc-khi-cap-nhat.xlsx")))

    def test_new_flow_preserves_existing_links_when_writing_the_linked_file(self):
        self.import_rows()
        self.edit(0, **{"Mã": "0005"})
        record = self.store.records[0]
        source = record["xlsx_source"]
        target = read_xlsx_target(self.path, source["sheet"])
        mapping = match_xlsx_columns(target.headers, xlsx_record_values(record))
        rows = find_xlsx_rows(target, record, mapping, source["row"])
        self.assertEqual(rows.automatic, 2)
        plan = prepare_xlsx_target_export(self.store, target, record, mapping, rows.automatic)
        write_xlsx_export(self.store, plan, self.path, True)
        self.store = Store(self.store.path)
        self.assertFalse(self.plan().changes)

    def test_confirmed_mappings_win_over_header_guesses_and_reuse_duplicate_headers(self):
        self.import_rows()
        source = self.store.records[0]["xlsx_source"]
        target = read_xlsx_target(self.path, source["sheet"])
        self.assertTrue(trusted_xlsx_source(self.store, target, source))
        alternate_header = read_xlsx_target(self.path, source["sheet"], 2)
        self.assertFalse(trusted_xlsx_source(self.store, alternate_header, source))
        fields = ("Họ và tên", "CCCD", "Mã")
        headers = ("Họ và tên", "Người làm việc", "ID", "ID", "CCCD")
        mapping = match_xlsx_columns(headers, fields, aliases={"ho va ten": "CCCD"},
                                     linked={2: "Họ và tên", 4: "Mã"})
        self.assertEqual(mapping, {1: "CCCD", 2: "Họ và tên", 4: "Mã"})
        mapping = match_xlsx_columns(headers, fields, linked={4: "Mã"}, exact={3: "Mã"},
                                     remembered={"nguoi lam viec": "Họ và tên"})
        self.assertEqual(mapping, {2: "Họ và tên", 3: "Mã", 5: "CCCD"})

    def test_export_uses_existing_excel_formats_even_when_destination_cells_are_empty(self):
        workbook = Workbook()
        sheet = workbook.active
        fields = ("Ngày sinh", "Giờ hẹn", "Thời lượng", "Số tiền", "Tỷ lệ", "CCCD", "Mã hồ sơ", "Số lượng", "Hệ số")
        sheet.append(fields)
        formats = ("dd/mm/yyyy", "hh:mm", "[h]:mm", '#,##0.00 "₫"', "0.00%", "@", "000000", "0", "#,##0.00")
        for index, fmt in enumerate(formats, 1):
            sheet.cell(2, index).number_format = fmt
        sheet["A2"].font = Font(bold=True)
        workbook.save(self.path)
        workbook.close()
        record = {"name": "Hồ sơ", "values": dict(zip(
            fields, ("29/2/2024", "8:45", "26:30", "1.234,50", "12,5%", "000000000001", "000012", "không rõ", "0,125"),
        ))}
        target = read_xlsx_target(self.path)
        mapping = match_xlsx_columns(target.headers, xlsx_record_values(record))
        plan = prepare_xlsx_target_export(self.store, target, record, mapping)
        self.assertEqual(plan.append_row, 2)
        self.assertIn("H2", plan.skipped[0])
        output = self.root / "ket-qua.xlsx"
        write_xlsx_export(self.store, plan, output, False)
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        sheet = workbook.active
        expected = (datetime(2024, 2, 29), time(8, 45), timedelta(hours=26, minutes=30),
                    1234.5, 0.125, "000000000001", 12, None, 0.125)
        self.assertEqual(tuple(cell.value for cell in sheet[2]), expected)
        self.assertEqual(tuple(cell.number_format for cell in sheet[2]), formats)
        self.assertTrue(sheet["A2"].font.bold)
        self.assertEqual(sheet["F2"].data_type, "s")

    def test_new_row_inherits_styles_and_target_column_format(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Tên hồ sơ", "Ngày sinh", "Số lượng", "Tỷ lệ"])
        sheet.append(["Hồ sơ cũ", datetime(2025, 1, 2), 1, None])
        sheet["B2"].number_format = "yyyy-mm-dd"
        sheet["B2"].font = Font(italic=True)
        sheet["C2"].number_format = "0.0"
        sheet.column_dimensions["D"].number_format = "0%"
        sheet["B50"].number_format = "dd/mm/yyyy"
        workbook.save(self.path)
        workbook.close()
        record = {"name": "Hồ sơ mới", "values": {"Ngày sinh": "03/04/2024", "Số lượng": "2,5", "Tỷ lệ": "25%"}}
        target = read_xlsx_target(self.path)
        mapping = match_xlsx_columns(target.headers, xlsx_record_values(record))
        plan = prepare_xlsx_target_export(self.store, target, record, mapping)
        self.assertEqual(plan.append_row, 3)
        write_xlsx_export(self.store, plan, self.path, True)
        workbook = load_workbook(self.path)
        self.addCleanup(workbook.close)
        sheet = workbook.active
        self.assertEqual(sheet["B3"].value, datetime(2024, 4, 3))
        self.assertEqual(sheet["B3"].number_format, "yyyy-mm-dd")
        self.assertTrue(sheet["B3"].font.italic)
        self.assertEqual((sheet["C3"].value, sheet["C3"].number_format), (2.5, "0.0"))
        self.assertEqual((sheet["D3"].value, sheet["D3"].number_format), (0.25, "0%"))
        self.assertEqual(sheet["B50"].number_format, "dd/mm/yyyy")
