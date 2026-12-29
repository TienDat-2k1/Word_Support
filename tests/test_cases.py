import json
import tempfile
import unittest
from pathlib import Path

from src.services.backup_service import create_backup, preview_backup, restore_backup
from src.services.profile_identity import profile_codes
from src.services.storage_service import ImportConflict, Store, decode_data


class CaseTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.path = self.root / "data.json"
        self.legacy = {
            "records": [
                {"name": "Hồ sơ A", "values": {"Họ và tên": "Nguyễn Văn An"},
                 "xlsx_source": {"path": str(self.root / "nguon.xlsx"), "sheet": "Hồ sơ", "row": 7,
                                 "revision": "0" * 64, "columns": {"Họ và tên": 1}, "edited": []}},
                {"name": "Hồ sơ B", "values": {"Họ và tên": "Nguyễn Văn An"}},
            ],
            "template_sets": {"Tiếp nhận": ["Mẫu.docx"]},
            "active_template_set": "Tiếp nhận",
            "template_required_fields": {"Mẫu.docx": ["Họ và tên"]},
            "template_metadata": {"Mẫu.docx": {"title": "Biên bản"}},
            "template_validation": {"Mẫu.docx": {"version": 1, "fields": {}, "allow_shared_records": True}},
            "aliases": {"ho va ten": "Họ và tên"},
        }
        self.path.write_text(json.dumps(self.legacy), encoding="utf-8")
        self.store = Store(self.path)
        self.assertIsNone(self.store.load_error)
        self.assertEqual(self.store.cases, {})
        self.a, self.b = (record["profile_id"] for record in self.store.record_sources())

    def create_case(self, code="VA-0007", **fields):
        data = {"code": code, "name": "Tiếp nhận thông tin", "kind": "Vụ án", "status": "Đang xử lý", "note": ""}
        return self.store.save_case(**{**data, **fields})

    def link_examples(self):
        first = self.create_case()
        second = self.create_case("VV-0014", kind="Vụ việc", status="Chờ bổ sung")
        self.store.set_case_role(first, self.a, "Người liên quan")
        self.store.set_case_role(first, self.b, "Người làm chứng")
        self.store.set_case_role(second, self.a, "Người cung cấp thông tin")
        return first, second

    def test_links_survive_reopen_and_renames_and_unlink_is_local(self):
        first, second = self.link_examples()
        self.store = Store(self.path)
        self.assertEqual(self.store.cases[first]["participants"],
                         {self.a: "Người liên quan", self.b: "Người làm chứng"})
        self.assertEqual(self.store.cases[second]["participants"], {self.a: "Người cung cấp thông tin"})
        self.assertEqual([case_id for case_id, _ in self.store.cases_for_profile(self.a)], [first, second])
        self.store.save_record({"name": "Hồ sơ A đổi tên", "values": {"Họ và tên": "Nguyễn Ánh"}}, 0)
        self.assertEqual(self.create_case("VA-0010", case_id=first), first)
        self.store.set_case_role(first, self.b, "Người chứng kiến")
        self.store.remove_case_participant(first, self.a)
        reopened = Store(self.path)
        self.assertEqual(reopened.cases[first]["code"], "VA-0010")
        self.assertEqual(reopened.records[0]["profile_id"], self.a)
        self.assertEqual(reopened.records[0]["name"], "Hồ sơ A đổi tên")
        self.assertEqual(reopened.cases[first]["participants"], {self.b: "Người chứng kiến"})
        self.assertEqual(reopened.cases[second]["participants"], {self.a: "Người cung cấp thông tin"})

    def test_backup_round_trip_preserves_old_store_and_case_roles(self):
        self.link_examples()
        archive = create_backup(self.root, self.root / "test.wsbackup")
        preview = preview_backup(archive)
        self.assertEqual((preview.records, preview.cases, preview.participants), (2, 2, 3))
        restored = restore_backup(archive, self.root / "restored", preview)
        restored_store = Store(restored / "data.json")
        self.assertEqual(restored_store.cases, self.store.cases)
        self.assertEqual(restored_store.records, self.store.records)
        for key, value in self.legacy.items():
            if key == "records":
                self.assertEqual([{k: v for k, v in record.items() if k != "profile_id"}
                                  for record in restored_store.records], value)
            else:
                self.assertEqual(getattr(restored_store, key), value)

    def test_duplicate_codes_and_invalid_links_are_rejected(self):
        first = self.create_case()
        with self.assertRaisesRegex(ValueError, "Mã vụ"):
            self.create_case(" va-0007 ")
        with self.assertRaises(ValueError):
            self.store.set_case_role(first, "f" * 32, "Người liên quan")
        with self.assertRaises(ValueError):
            self.store.set_case_role(first, self.a, " ")
        data = json.loads(self.path.read_bytes())
        data["cases"][first]["participants"]["f" * 32] = "Người liên quan"
        with self.assertRaises(ValueError):
            decode_data(json.dumps(data).encode())

    def test_delete_case_keeps_profiles_and_roles_in_other_cases(self):
        first, second = self.link_examples()
        self.store.delete_case(first)
        reopened = Store(self.path)
        self.assertEqual(list(reopened.cases), [second])
        self.assertEqual(reopened.cases[second]["participants"], {self.a: "Người cung cấp thông tin"})
        self.assertEqual(reopened.records, self.store.records)
        self.assertEqual(reopened.cases_for_profile(self.b), [])
        self.assertNotEqual(self.create_case("VA-0007"), first)

    def test_cccd_replaces_temporary_code_and_preserves_case_and_excel_links(self):
        first, _ = self.link_examples()
        self.assertEqual(profile_codes(self.store.records)[self.a], f"TẠM-{self.a[:8]}")
        session = {"templates": {"Mẫu.docx": "0" * 64},
                   "bindings": {"Mẫu.docx": {"record1": self.a}}, "current_profile_id": self.a}
        self.store.save_composition_session(session)
        values = {**self.store.records[0]["values"], "Số CCCD": "001234567890"}
        self.store.save_record({"name": "Hồ sơ A", "values": values}, 0)
        with self.assertRaisesRegex(ValueError, "CCCD"):
            self.store.save_record({"name": "Hồ sơ B", "values": {"CCCD": "001234567890"}}, 1)
        reopened = Store(self.path)
        self.assertEqual(profile_codes(reopened.records)[self.a], "001234567890")
        self.assertEqual(reopened.cases[first]["participants"][self.a], "Người liên quan")
        self.assertEqual(reopened.composition_session, session)
        self.assertEqual(reopened.records[0]["xlsx_source"], self.legacy["records"][0]["xlsx_source"])
        self.assertEqual(reopened.records[1]["values"], self.legacy["records"][1]["values"])

    def test_legacy_duplicate_cccd_loads_with_distinct_temporary_codes(self):
        for record in self.legacy["records"]:
            record["values"]["CCCD"] = "001234567890"
        self.path.write_text(json.dumps(self.legacy), encoding="utf-8")
        store = Store(self.path)
        records = store.record_sources()
        self.assertIsNone(store.load_error)
        self.assertEqual(list(profile_codes(records).values()), [f'TẠM-{r["profile_id"][:8]}' for r in records])
        store.save_record({"name": records[0]["name"], "values": {**records[0]["values"], "Ghi chú": "Mới"}}, 0)
        self.assertEqual(Store(self.path).records[0]["values"]["CCCD"], "001234567890")

    def test_conflicting_save_rolls_back_role_changes_and_profile_deletion(self):
        first, second = self.link_examples()
        active_store = Store(self.path)
        active_store.set_case_role(first, self.a, "Đại diện")
        with self.assertRaises(ImportConflict):
            self.store.delete_case(first)
        with self.assertRaises(ImportConflict):
            self.store.remove_case_participant(second, self.a)
        with self.assertRaises(ImportConflict):
            self.store.delete_record(0)
        self.assertEqual(self.store.records[0]["profile_id"], self.a)
        self.assertEqual(self.store.cases[first]["participants"][self.a], "Người liên quan")
        self.assertEqual(self.store.cases[second]["participants"][self.a], "Người cung cấp thông tin")
        active_store.delete_record(0)
        reopened = Store(self.path)
        self.assertIsNone(reopened.load_error)
        self.assertEqual(reopened.cases[first]["participants"], {self.b: "Người làm chứng"})
        self.assertEqual(reopened.cases[second]["participants"], {})
