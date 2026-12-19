import json
import tempfile
import unittest
from copy import deepcopy
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from src.services.import_service import build_records, read_table
from src.services import storage_service
from src.services.record_export_service import export_all_records, export_saved_records
from src.services.task_service import TaskCancelled, TaskContext
from src.services.xlsx_service import XlsxError


class RecordExportTests(unittest.TestCase):
    def test_export_from_legacy_workspace_cannot_replace_legacy_json(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            primary, legacy, destination = root / "data.json", root / "du_lieu.json", root / "Hồ sơ.XLSX"
            original = b'{"records":[{"name":"A","values":{"CCCD":"000123456789"}}]}'
            legacy.write_bytes(original)
            with patch.object(storage_service, "DATA_FILE", primary):
                with self.assertRaisesRegex(XlsxError, r"\.xlsx"):
                    export_saved_records(primary, legacy)
                self.assertEqual(export_saved_records(primary, destination), (1, 1))
            self.assertEqual(legacy.read_bytes(), original)
            self.assertFalse(primary.exists())
            self.assertEqual(read_table(destination).rows, [["1", "A", "000123456789"]])

    def test_exports_saved_records_with_union_and_safe_literal_cells(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            source, destination = root / "data.json", root / "records.xlsx"
            records = [
                {"name": "Hồ sơ A", "id": "000123", "created_at": "2026-12-19", "values": {
                    "Ghi chú": "Tiếng Việt\nDòng hai", "CCCD": "001234567890123456789",
                    "Nội dung": '=HYPERLINK("https://example.invalid")',
                }},
                {"name": "Hồ sơ B", "values": {"Ghi chú": "#N/A", "Điện thoại": "0901234567"}},
            ]
            source.write_text(json.dumps({"records": records}, ensure_ascii=False), encoding="utf-8")
            original = source.read_bytes()
            self.assertEqual(export_saved_records(source, destination), (2, 4))
            self.assertEqual(source.read_bytes(), original)
            book = load_workbook(destination)
            try:
                sheet = book.active
                self.assertEqual(sheet.freeze_panes, "A2")
                self.assertEqual(sheet.auto_filter.ref, "A1:H3")
                self.assertEqual([cell.value for cell in sheet[1]],
                                 ["STT", "Mã hồ sơ", "Tên hồ sơ", "Ghi chú", "CCCD", "Nội dung", "Điện thoại", "Ngày tạo"])
                self.assertEqual(sheet["B2"].value, "000123")
                self.assertTrue(sheet["D2"].alignment.wrap_text)
                self.assertEqual(sheet["D2"].value, "Tiếng Việt\nDòng hai")
                self.assertEqual(sheet["E2"].value, "001234567890123456789")
                self.assertEqual(sheet["F2"].data_type, "s")
                self.assertEqual(sheet["D3"].data_type, "s")
                self.assertIsNone(sheet["E3"].value)
            finally:
                book.close()
            imported = build_records(read_table(destination), ["Ghi chú", "CCCD", "Nội dung", "Điện thoại"])
            self.assertEqual(imported.records, [{"name": row["name"], "values": row["values"]} for row in records])

    def test_failed_or_cancelled_export_preserves_destination(self):
        with tempfile.TemporaryDirectory() as temp:
            destination = Path(temp) / "existing.xlsx"
            destination.write_bytes(b"original")
            records = [{"name": "Mẫu", "values": {"Mã": "0" * 32768}}]
            before = deepcopy(records)
            with self.assertRaisesRegex(XlsxError, "C2"):
                export_all_records(records, destination)
            self.assertEqual(records, before)

            class CancelOnWrite(TaskContext):
                def report(self, completed, total, message):
                    if completed:
                        self.request_stop()

            with self.assertRaises(TaskCancelled):
                export_all_records([{"name": "Mẫu", "values": {}}], destination, task=CancelOnWrite())
            with patch("src.utils.file_utils.os.replace", side_effect=PermissionError("locked")):
                with self.assertRaises(PermissionError):
                    export_all_records([], destination)
            self.assertEqual(destination.read_bytes(), b"original")
            self.assertEqual(list(Path(temp).iterdir()), [destination])
