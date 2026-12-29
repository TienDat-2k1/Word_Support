import hashlib
import json
import os
import stat
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile, ZipInfo

from docx import Document

from src.config import resolve_work_dir
from src.services.backup_service import BackupError, create_backup, preview_backup, restore_backup
from src.services.field_registry import REGISTRY_PATH
from src.services.storage_service import Store


class BackupTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.source = self.root / "hồ sơ hiện hành"
        self.source.mkdir()
        self.archive = self.root / "hồ sơ.wsbackup"
        self.target = self.root / "phục hồi"
        self.data = {
            "records": [{"name": "Hồ sơ tổng hợp", "values": {"Mã": "00123"}}],
            "history": {"Mã": ["00123"]},
            "ticked": ["Nhóm/Mẫu.docx"],
            "aliases": {"ma ho so": "Mã"},
            "ignored_cols": ["nhap thu"],
            "template_sets": {"Quy trình thử": ["Nhóm/Mẫu.docx"]},
            "active_template_set": "Quy trình thử",
            "template_required_fields": {"Nhóm/Mẫu.docx": ["Mã"]},
        }

    def write_source(self, name="data.json"):
        path = self.source / name
        path.write_text(json.dumps(self.data, ensure_ascii=False), encoding="utf-8")
        return path

    def rewrite_archive(self, name, payload):
        with ZipFile(self.archive) as original:
            entries = {item: original.read(item) for item in original.namelist()}
        with ZipFile(self.archive, "w") as archive:
            for item, data in entries.items():
                archive.writestr(item, data)
            archive.writestr(name, payload)

    def test_round_trip_nested_template_with_saved_rules(self):
        name = "Nhóm/Phụ lục/Cấp 3/Cấp 4/Mẫu.docx"
        path = self.source / "Templates" / name
        path.parent.mkdir(parents=True)
        Document().save(path)
        store = Store(self.source / "data.json")
        store.save_template_sets({"Bộ nhiều cấp": [name]}, "Bộ nhiều cấp")
        store.save_required_fields({name: ["Mã"]})
        create_backup(self.source, self.archive)
        preview = preview_backup(self.archive)
        restore_backup(self.archive, self.target, preview)
        self.assertEqual((self.target / "Templates" / name).read_bytes(), path.read_bytes())
        self.assertEqual(Store(self.target / "data.json").template_required_fields, {name: ["Mã"]})

    def test_round_trip_records_selections_and_templates_on_clean_workspace(self):
        stored = self.write_source("du_lieu.json")
        group = self.source / "Templates" / "Nhóm"
        group.mkdir(parents=True)
        template = group / "Mẫu.docx"
        doc = Document()
        doc.add_paragraph("{{Mã}}")
        doc.save(str(template))
        (group / "~$Mẫu.docx").write_bytes(b"temporary")
        (group / "Mẫu cũ.doc").write_bytes(b"legacy test fixture")
        (self.source / "Kết quả.docx").write_bytes(b"export")
        (self.source / "data.json.bak").write_bytes(b"another backup")

        self.assertEqual(create_backup(self.source, self.archive), self.archive)
        preview = preview_backup(self.archive)
        self.assertEqual((preview.version, preview.records, preview.selections, preview.templates),
                         (1, 1, 1, 2))
        self.assertFalse(self.target.exists())
        self.assertEqual(restore_backup(self.archive, self.target, preview), self.target)
        self.assertEqual({entry.path for entry in preview.entries},
                         {"data.json", "Templates/Nhóm/Mẫu.docx", "Templates/Nhóm/Mẫu cũ.doc"})
        for entry in preview.entries:
            content = (self.target / entry.path).read_bytes()
            self.assertEqual((len(content), hashlib.sha256(content).hexdigest()),
                             (entry.size, entry.sha256))
        restored = Store(self.target / "data.json")
        for key, expected in self.data.items():
            self.assertEqual(getattr(restored, key), expected)
        self.assertEqual(stored.read_bytes(), (self.target / "data.json").read_bytes())
        self.assertFalse((self.source / "data.json").exists())

        subprocess.run(
            [sys.executable, "-B", "-c",
             "from src.services.storage_service import Store; "
             "from src.services.template_service import list_templates; "
             "assert len(Store().records) == len(Store().ticked) == len(list_templates()) == 1"],
            cwd=Path(__file__).resolve().parents[1],
            env={**os.environ, "WORD_SUPPORT_HOME": str(self.target)},
            check=True, timeout=15,
        )

    def test_checksum_damage_is_rejected_before_restore_publishes_any_files(self):
        stored = self.write_source()
        create_backup(self.source, self.archive)
        preview = preview_backup(self.archive)
        original_data = stored.read_bytes()
        with ZipFile(self.archive) as archive:
            manifest = archive.read("manifest.json")
        modified_data = original_data.replace(b"00123", b"99123")
        with ZipFile(self.archive, "w") as archive:
            archive.writestr("data.json", modified_data)
            archive.writestr("manifest.json", manifest)

        with self.assertRaisesRegex(BackupError, "SHA-256"):
            preview_backup(self.archive)
        with self.assertRaisesRegex(BackupError, "SHA-256"):
            restore_backup(self.archive, self.target, preview)
        self.assertFalse(self.target.exists())
        self.assertEqual(stored.read_bytes(), original_data)
        self.assertEqual(list(self.root.glob(".word-support-restore-*")), [])

    def test_replaced_archive_requires_a_fresh_preview_and_existing_destination_is_protected(self):
        self.write_source()
        create_backup(self.source, self.archive)
        preview = preview_backup(self.archive)
        self.data["records"][0]["values"]["Mã"] = "98765"
        self.write_source()
        second = create_backup(self.source, self.archive)
        self.assertNotEqual(second, self.archive)
        self.assertEqual(preview_backup(self.archive), preview)
        with self.assertRaisesRegex(BackupError, "đã thay đổi"):
            restore_backup(second, self.target, preview)
        self.target.mkdir()
        marker = self.target / "keep.txt"
        marker.write_bytes(b"previous data")
        with self.assertRaisesRegex(BackupError, "thư mục mới"):
            restore_backup(self.archive, self.target, preview)
        self.assertEqual(list(self.target.iterdir()), [marker])
        self.assertEqual(marker.read_bytes(), b"previous data")

    def test_unreadable_zip_and_unsafe_members_are_rejected(self):
        self.archive.write_bytes(b"not a ZIP")
        with self.assertRaises(BackupError):
            preview_backup(self.archive)
        self.archive.unlink()
        self.write_source()
        create_backup(self.source, self.archive)
        self.rewrite_archive("Templates/../escape.docx", b"unexpected")
        with self.assertRaisesRegex(BackupError, "đường dẫn"):
            preview_backup(self.archive)
        self.assertFalse((self.root / "escape.docx").exists())

    def test_zip_symlink_is_rejected(self):
        self.write_source()
        create_backup(self.source, self.archive)
        member = ZipInfo("Templates/link.docx")
        member.create_system = 3
        member.external_attr = (stat.S_IFLNK | 0o777) << 16
        self.rewrite_archive(member, b"outside.docx")
        with self.assertRaisesRegex(BackupError, "kiểu tệp"):
            preview_backup(self.archive)

    def test_corrupt_current_source_does_not_fall_back_or_publish_backup(self):
        self.write_source("du_lieu.json")
        current = self.source / "data.json"
        current.write_bytes(b"{")
        with self.assertRaisesRegex(BackupError, "data.json"):
            create_backup(self.source, self.archive)
        self.assertEqual(current.read_bytes(), b"{")
        self.assertFalse(self.archive.exists())

    def test_configuration_must_resolve_inside_workspace(self):
        self.write_source()
        path = self.source / REGISTRY_PATH
        path.parent.mkdir()
        path.write_text('{"version": 1, "fields": []}', encoding="utf-8")
        resolve = Path.resolve

        def redirected(candidate, *args, **kwargs):
            if candidate == path:
                return self.root / "outside" / path.name
            return resolve(candidate, *args, **kwargs)

        with patch.object(Path, "resolve", redirected):
            with self.assertRaisesRegex(BackupError, "kho làm việc"):
                create_backup(self.source, self.archive)
        self.assertFalse(self.archive.exists())

    def test_new_install_is_per_user_and_explicit_home_wins(self):
        install = self.root / "application"
        install.mkdir()
        profile = self.root / "profile"
        env = {"LOCALAPPDATA": str(profile)}
        work_dir = resolve_work_dir(install, env)
        self.assertEqual(work_dir, profile / "WordSupport")
        store = Store(work_dir / "data.json")
        store.save_record(self.data["records"][0])
        self.assertEqual(Store(work_dir / "data.json").records, self.data["records"])
        self.assertEqual(list(install.iterdir()), [])
        (install / "du_lieu.json").touch()
        self.assertEqual(resolve_work_dir(install, env), install)
        self.assertEqual(resolve_work_dir(install, {**env, "WORD_SUPPORT_HOME": str(profile / "custom")}),
                         profile / "custom")
