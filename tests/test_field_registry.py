import tempfile
import unittest
from datetime import date
from os import utime
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document

from src.services.backup_service import create_backup, preview_backup, restore_backup
from src.services.data_validation import REQUIRED
from src.services.export_service import check_export, export_batch
from src.services.field_catalog_service import FIELD_CATALOG_NAME, parse_catalog
from src.services.field_registry import FieldRegistryRepository
from src.services.import_service import auto_mapping, build_records, read_table
from src.services.multi_record_service import RecordSource
from src.services.profile_identity import profile_cccd
from src.services.storage_service import Store
from src.services.template_service import list_templates, tpl_path
from src.services.validation_session import ValidationSession


class RegistryTests(unittest.TestCase):
    def setUp(self):
        scratch = tempfile.TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.root = Path(scratch.name)
        self.templates = self.root / "Templates"
        self.templates.mkdir()
        self.source = self.templates / FIELD_CATALOG_NAME

    def write(self, *fields, group=None):
        doc = Document()
        if group:
            doc.add_heading(group, level=1)
        for field in fields:
            doc.add_paragraph(field)
        doc.save(self.source)

    def test_word_lists_headings_tables_and_shared_parser(self):
        doc = Document()
        doc.add_paragraph("CCCD")
        doc.add_paragraph("1.  Nơi   cấp CCCD")
        doc.add_heading("Thông tin cá nhân", level=1)
        doc.add_paragraph("Ho\u0323 và tên", style="List Bullet")
        doc.add_paragraph("Quốc tịch", style="List Number")
        line = doc.add_paragraph()
        line.add_run("{{record2.Ngày")
        line.add_run(" sinh | longday}} {{today +1}} {{longday}}")
        doc.add_paragraph("{{Họ và tên | upper}}")
        table = doc.add_table(rows=2, cols=3)
        for row, values in zip(table.rows, (("Tên trường", "Nhóm", "Kiểu dữ liệu"), ("Số tiền", "Vụ việc", "Số"))):
            for cell, value in zip(row.cells, values):
                cell.text = value
        layout = doc.add_table(rows=1, cols=1)
        layout.cell(0, 0).text = "Nội dung mô tả"
        catalog = parse_catalog(doc)
        self.assertTrue(catalog.valid)
        self.assertEqual(catalog.fields, ("CCCD", "Nơi cấp CCCD", "Họ và tên", "Quốc tịch", "Ngày sinh", "Số tiền"))
        self.assertEqual(catalog.date_fields, ("Ngày sinh",))
        self.assertIn("Trùng trường: Họ và tên", catalog.warning)
        self.assertEqual(catalog.declarations[2].group, "Thông tin cá nhân")
        self.assertEqual(catalog.declarations[-1].data_type, "number")

    def test_sync_rename_order_removal_aliases_and_restart(self):
        self.write("Họ và tên", "CCCD", "Quê quán")
        repo = FieldRegistryRepository(self.templates)
        before = repo.apply(repo.preview())
        identity = before.resolve("Họ và tên").field_id
        reference = before.reference("record2.Họ và tên")
        self.write("CCCD", "Tên đầy đủ", "Nơi sinh", group="Nhân thân")
        preview = repo.preview()
        self.assertEqual(preview.added, ("Tên đầy đủ", "Nơi sinh"))
        self.assertEqual(preview.removed, ("Họ và tên", "Quê quán"))
        repo.apply(preview, {"Tên đầy đủ": "Họ và tên"})
        restarted = FieldRegistryRepository(self.templates)
        after = restarted.registry
        self.assertFalse(restarted.preview().pending)
        self.assertEqual(after.fields, ("CCCD", "Tên đầy đủ", "Nơi sinh"))
        self.assertEqual(after.resolve("Họ và tên").field_id, identity)
        self.assertEqual(after.resolve(reference).group, "Nhân thân")
        self.assertEqual(after.resolve("Quê quán").status, "retired")
        self.assertEqual(after.required_names({reference: REQUIRED}, ("record2.Tên đầy đủ",)),
                         {"record2.Tên đầy đủ": REQUIRED})
        self.assertEqual(after.required_names({reference: REQUIRED}, ("record2.Tên đầy đủ", "record2.Họ và tên")),
                         {"record2.Họ và tên": REQUIRED})
        old = {"Họ và tên": "Nguyễn A"}
        self.assertEqual(after.value(old, "Tên đầy đủ"), "Nguyễn A")
        self.assertEqual(old, {"Họ và tên": "Nguyễn A"})
        self.assertEqual(after.value({**old, "Tên đầy đủ": "Nguyễn B"}, "Họ và tên"), "Nguyễn A")
        self.assertEqual(after.value({**old, "HỌ VÀ TÊN": "Nguyễn B"}, "Tên đầy đủ"), None)

    def test_unavailable_source_cache_stale_commit_backup_and_restore(self):
        self.write("CCCD")
        one = FieldRegistryRepository(self.templates)
        before = one.apply(one.preview())
        second = FieldRegistryRepository(self.templates)
        with patch("src.services.field_registry.read_field_catalog", side_effect=AssertionError):
            warm = one.preview()
            self.assertFalse(warm.pending)
            self.assertIs(one.preview(), warm)
        info = self.source.stat()
        utime(self.source, ns=(info.st_atime_ns, info.st_mtime_ns + 2_000_000_000))
        with patch("src.services.field_catalog_service.parse_catalog", side_effect=AssertionError) as parse:
            refreshed = one.preview()
            self.assertFalse(refreshed.pending)
            self.assertNotEqual(refreshed.stamp, warm.stamp)
            parse.assert_not_called()
        self.write("CCCD", "Số tiền")
        stale = second.preview()
        one.apply(one.preview())
        with self.assertRaisesRegex(ValueError, "phiên khác"):
            second.apply(stale)
        self.source.write_bytes(b"invalid")
        self.assertFalse(one.preview().catalog.valid)
        self.assertIn("Số tiền", one.registry.fields)
        with patch("src.services.field_catalog_service.Path.open", side_effect=PermissionError):
            self.assertIn("bị khóa", one.preview(force=True).catalog.warning)
        self.source.unlink()
        self.assertIn("Thiếu", one.preview().catalog.warning)
        self.assertEqual(one.restore().resolve("CCCD").field_id, before.resolve("CCCD").field_id)
        self.assertEqual(one.registry.resolve("Số tiền").status, "retired")
        Store(self.root / "data.json").save()
        backup = create_backup(self.root, self.root / "Danh muc.wsbackup")
        restored = restore_backup(backup, self.root / "restored", preview_backup(backup))
        self.assertEqual(FieldRegistryRepository(restored / "Templates").registry.definitions,
                         one.registry.definitions)

    def test_word_output_matches_legacy_and_applies_rules_to_raw_values(self):
        self.write("Họ và tên", "Ngày sinh", "CCCD")
        repo = FieldRegistryRepository(self.templates)
        registry = repo.apply(repo.preview())
        nested = self.templates / "Nhóm" / "Sâu"
        nested.mkdir(parents=True)
        sample = nested / FIELD_CATALOG_NAME
        doc = Document()
        doc.add_paragraph("{{Họ và tên | upper}} · {{Ngày sinh | longday}} · {{record2.CCCD}} · {{today +1}}")
        doc.add_paragraph('{{Ngoài danh mục | default("chưa nhập")}}')
        doc.save(sample)
        path = sample.relative_to(self.templates).as_posix()
        values = {"Họ và tên": "Nguyễn A", "Ngày sinh": "02/01/2000"}
        bindings = {path: {"record2": RecordSource.snapshot({
            "name": "B", "profile_id": "b", "values": {"CCCD": "012345678901"},
        })}}
        with patch("src.services.template_service.TEMPLATE_DIR", self.templates):
            self.assertEqual(list_templates(), [path])
            with self.assertRaises(ValueError):
                tpl_path(FIELD_CATALOG_NAME)
            options = {"today": date(2026, 1, 1), "record_bindings": bindings}
            before, after = (export_batch([path], values, "A", self.root, None, registry=setting, **options)[0]
                             for setting in (None, registry))
            self.assertIsNone(before.error)
            self.assertIsNone(after.error)
            with ZipFile(before.path) as legacy, ZipFile(after.path) as updated:
                self.assertEqual(legacy.read("word/document.xml"), updated.read("word/document.xml"))
            report = check_export([path], values, registry=registry, **options)[path]
            self.assertTrue(any(issue.category == "registry" for issue in report.issues))
            required = {path: {"Ngoài danh mục": REQUIRED}}
            self.assertTrue(check_export([path], values, required, registry=registry, **options)[path].required_issues)
            with self.assertRaisesRegex(ValueError, "đã được sử dụng"):
                repo.configure(registry.resolve("CCCD").field_id, aliases=("Ngày sinh",))
            registry = repo.configure(registry.resolve("CCCD").field_id, rule_kind="digits", rule_parameters=("12",))
            bad = {path: {"record2": RecordSource.snapshot({
                "name": "B", "profile_id": "b", "values": {"CCCD": "123"},
            })}}
            self.assertTrue(check_export([path], values, registry=registry, record_bindings=bad)[path].errors)
            session = ValidationSession({path: report}, [path],
                                        {path: {registry.reference("Họ và tên"): REQUIRED}}, values, set(values),
                                        registry=registry)
            session.update(("Họ và tên",), {"Họ và tên": ""})
            self.assertTrue(session.completion()[path])

    def test_csv_aliases_keep_leading_zero_and_flag_duplicate_headers(self):
        self.write("CCCD", "Họ và tên")
        repo = FieldRegistryRepository(self.templates)
        registry = repo.apply(repo.preview())
        registry = repo.configure(registry.resolve("CCCD").field_id, aliases=("Số căn cước",),
                                  rule_kind="digits", rule_parameters=("12",))
        csv = self.root / "input.csv"
        csv.write_text("Họ và tên,Số căn cước,Số căn cước\nNguyễn A,012345678901,100\n", encoding="utf-8-sig")
        table = read_table(csv)
        mapping = auto_mapping(table, registry.fields, registry=registry)
        result = build_records(table, registry.fields, mapping, registry=registry)
        self.assertEqual(result.records[0]["values"]["CCCD"], "012345678901")
        self.assertTrue(any("Tiêu đề cột trùng" in warning for warning in result.warnings))

    def test_renamed_identifier_keeps_text_and_profile_identity(self):
        self.write("CCCD")
        repo = FieldRegistryRepository(self.templates)
        before = repo.apply(repo.preview())
        self.write("Mã công dân")
        registry = repo.apply(repo.preview(), {"Mã công dân": "CCCD"})
        self.assertEqual(registry.resolve("Mã công dân").field_id, before.resolve("CCCD").field_id)
        self.assertEqual(registry.resolve("Mã công dân").effective_type, "identifier")
        self.assertEqual(profile_cccd({"values": {"Mã công dân": "012345678901"}}, registry), "012345678901")
        self.assertFalse(repo.preview().pending)
