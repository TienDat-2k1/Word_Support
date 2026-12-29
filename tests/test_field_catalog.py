import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document

from src.services import template_service
from src.services.backup_service import create_backup, preview_backup, restore_backup
from src.services.field_catalog_service import FIELD_CATALOG_NAME, read_field_catalog
from src.services.storage_service import Store


class FieldCatalogTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.templates = self.root / "Templates"
        self.templates.mkdir()

    def catalog(self):
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("{{Địa chỉ")
        paragraph.add_run(" liên hệ}}")
        document.add_paragraph("{{Ngày sinh}} · {{Ngày sinh | ngày}} · {{today}}")
        document.add_table(rows=1, cols=1).cell(0, 0).text = "{{Mã nội bộ}}"
        document.save(self.templates / FIELD_CATALOG_NAME)

    def test_uses_word_fields_as_catalog_and_excludes_only_root_document(self):
        self.catalog()
        nested = self.templates / "Nhóm"
        nested.mkdir()
        Document().save(nested / FIELD_CATALOG_NAME)
        with patch.object(template_service, "TEMPLATE_DIR", self.templates):
            folders, reports, _, legacy, catalog = template_service.load_workspace_templates({})
        self.assertEqual(folders, ["Nhóm"])
        self.assertEqual(list(reports), [f"Nhóm/{FIELD_CATALOG_NAME}"])
        self.assertEqual(legacy, [])
        self.assertEqual(catalog.fields, ("Địa chỉ liên hệ", "Ngày sinh", "Mã nội bộ"))
        self.assertEqual(catalog.date_fields, ("Ngày sinh",))
        self.assertIn("Trùng trường: Ngày sinh", catalog.warning)

    def test_handles_legacy_suffix_and_reports_unreadable_catalog(self):
        self.catalog()
        source = self.templates / FIELD_CATALOG_NAME
        legacy = self.templates / "Các trường.doc"
        source.rename(legacy)
        self.assertEqual(read_field_catalog(self.templates).fields[0], "Địa chỉ liên hệ")
        source.write_bytes(b"invalid")
        catalog = read_field_catalog(self.templates)
        self.assertEqual(catalog.filename, FIELD_CATALOG_NAME)
        self.assertEqual(catalog.fields, ())
        self.assertIn("Không đọc được", catalog.warning)

    def test_prefers_canonical_catalog_and_keeps_fields_docx_readable(self):
        self.catalog()
        source = self.templates / FIELD_CATALOG_NAME
        legacy = self.templates / "Fields.docx"
        source.rename(legacy)
        self.assertEqual(read_field_catalog(self.templates, legacy=False).filename, legacy.name)
        document = Document()
        document.add_paragraph("{{Trường mới}}")
        document.save(source)
        with patch.object(template_service, "TEMPLATE_DIR", self.templates):
            _, reports, _, _, catalog = template_service.load_workspace_templates({})
        self.assertEqual(catalog.filename, FIELD_CATALOG_NAME)
        self.assertEqual(catalog.fields, ("Trường mới",))
        self.assertFalse(reports)

    def test_catalog_table_ignores_unused_rows(self):
        doc = Document()
        table = doc.add_table(rows=3, cols=3)
        for cell, title in zip(table.rows[0].cells, ("Tên trường", "Nhóm", "Kiểu dữ liệu")):
            cell.text = title
        table.cell(1, 0).text = "Mã dự án"
        table.cell(1, 2).text = "identifier"
        doc.save(self.templates / FIELD_CATALOG_NAME)
        catalog = read_field_catalog(self.templates)
        self.assertTrue(catalog.valid, catalog.warning)
        self.assertEqual(catalog.fields, ("Mã dự án",))

    def test_backup_restores_catalog_and_field_preferences(self):
        self.catalog()
        Document().save(self.templates / "Mẫu.docx")
        store = Store(self.root / "data.json")
        store.save_field_preferences({"Địa chỉ liên hệ": {"label": "Địa chỉ", "input": "multiline", "pinned": True}})
        archive = create_backup(self.root, self.root / "test.wsbackup")
        preview = preview_backup(archive)
        recovered = restore_backup(archive, self.root / "restored", preview)
        self.assertEqual(preview.templates, 1)
        self.assertEqual(read_field_catalog(recovered / "Templates"), read_field_catalog(self.templates))
        self.assertEqual(Store(recovered / "data.json").field_preferences, store.field_preferences)
