import json
import os
import subprocess
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook

from src.services import storage_service, template_service
from src.services.export_service import export_documents
from src.services.import_service import build_records, export_sample_xlsx, read_table
from src.services.storage_service import DUP_RENAME, DUP_UPDATE, Store
from src.services.word_service import fill_template, template_fields
from src.utils.file_utils import safe_filename


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)

    def record(self, name="Hồ sơ thử", **values):
        return {"name": name, "values": values}

    def test_bad_json_and_bad_schema_are_preserved(self):
        path = self.root / "data.json"
        legacy = self.root / "du_lieu.json"
        legacy_contents = json.dumps({"records": [self.record("Legacy")]}).encode("utf-8")
        legacy.write_bytes(legacy_contents)
        for content in (b"{", b"[]", b'{"records": [1]}'):
            with self.subTest(content=content):
                path.write_bytes(content)
                with patch.object(storage_service, "DATA_FILE", path):
                    store = Store()
                self.assertIn("data.json", store.load_error)
                with self.assertRaises(OSError):
                    store.save_record(self.record())
                self.assertEqual(path.read_bytes(), content)
                self.assertEqual(legacy.read_bytes(), legacy_contents)
                self.assertEqual(store.records, [])

    def test_empty_data_directory_can_save_first_record(self):
        target = self.root / "data.json"
        with patch.object(storage_service, "DATA_FILE", target):
            store = Store()
            self.assertIsNone(store.load_error)
            self.assertEqual(store.records, [])
            self.assertFalse(target.exists())
            record = self.record(field="first")
            store.save_record(record)
            self.assertEqual(Store().records, [record])

    def test_primary_file_takes_precedence_over_legacy(self):
        target = self.root / "data.json"
        legacy = self.root / "du_lieu.json"
        legacy_contents = json.dumps({"records": [self.record("Legacy")]}).encode("utf-8")
        legacy.write_bytes(legacy_contents)
        for records in ([self.record("Current")], []):
            with self.subTest(records=records):
                target.write_text(json.dumps({"records": records}), encoding="utf-8")
                with patch.object(storage_service, "DATA_FILE", target):
                    store = Store()
                self.assertIsNone(store.load_error)
                self.assertEqual(store.records, records)
                self.assertEqual(legacy.read_bytes(), legacy_contents)

    def test_corrupt_legacy_prevents_saving_empty_primary(self):
        target = self.root / "data.json"
        legacy = self.root / "du_lieu.json"
        legacy.write_bytes(b"{")
        with patch.object(storage_service, "DATA_FILE", target):
            store = Store()
        self.assertIn("du_lieu.json", store.load_error)
        with self.assertRaises(OSError):
            store.save()
        self.assertFalse(target.exists())
        self.assertEqual(legacy.read_bytes(), b"{")

    def test_store_migrates_in_configured_home(self):
        home = self.root / "Hồ sơ riêng"
        home.mkdir()
        legacy = home / "du_lieu.json"
        data = {
            "records": [self.record("Hồ sơ cũ", **{"Số hồ sơ": "0012", "Trường tự tạo": "Đã nhận"})],
            "aliases": {"so ho so cu": "Số hồ sơ"},
            "ignored_cols": ["ghi chu noi bo"],
        }
        original = json.dumps(data, ensure_ascii=False).encode("utf-8")
        legacy.write_bytes(original)
        subprocess.run(
            [sys.executable, "-B", "-c",
             "from src.services.storage_service import Store; Store().save()"],
            cwd=Path(__file__).resolve().parents[1],
            env={**os.environ, "WORD_SUPPORT_HOME": str(home)},
            check=True,
            timeout=15,
        )
        current = json.loads((home / "data.json").read_text(encoding="utf-8"))
        self.assertEqual({key: current[key] for key in data}, data)
        self.assertEqual(legacy.read_bytes(), original)

    def test_stale_store_rolls_back_and_keeps_other_writer(self):
        path = self.root / "data.json"
        first, stale = Store(path), Store(path)
        record = self.record(field="first")
        first.save_record(record)
        with self.assertRaises(OSError):
            stale.save_record(self.record(field="stale"))
        self.assertEqual(stale.records, [])
        self.assertEqual(stale.history, {})
        self.assertEqual(Store(path).records, [record])

    def test_store_migrates_legacy_file_and_import_modes(self):
        legacy = self.root / "du_lieu.json"
        legacy.write_text('{"records":[{"name":"Old","values":{"keep":"x"}}]}', encoding="utf-8")
        target = self.root / "data.json"
        with patch.object(storage_service, "DATA_FILE", target):
            store = Store(target)
        updates = [self.record("Old", new="y"), self.record("Old", another="z")]
        self.assertEqual(store.apply_import(updates, store.plan(updates, DUP_UPDATE))["updated"], 2)
        self.assertEqual(store.apply_import(updates, store.plan(updates, DUP_RENAME))["renamed"], 2)
        self.assertEqual(Store(target).names(), ["Old", "Old (2)", "Old (3)"])
        self.assertEqual(Store(target).records[0]["values"], {"keep": "x", "new": "y", "another": "z"})
        self.assertTrue(legacy.exists())
        self.assertTrue(store.backup())
        self.assertEqual(target.read_bytes(), target.with_suffix(".json.bak").read_bytes())

    def test_template_required_fields_are_optional_in_legacy_store_and_save_atomically(self):
        path = self.root / "data.json"
        path.write_text('{"records": [], "ticked": []}', encoding="utf-8")
        store = Store(path)
        self.assertEqual(store.template_required_fields, {})
        store.save_required_fields({"Nhóm/Mẫu.docx": ["Họ và tên", "Mã"]})
        reopened = Store(path)
        self.assertEqual(reopened.template_required_fields, {"Nhóm/Mẫu.docx": ["Họ và tên", "Mã"]})
        with self.assertRaises(ValueError):
            reopened.save_required_fields({"../Mẫu.docx": ["Mã"]})
        with self.assertRaises(ValueError):
            reopened.save_required_fields({"Mẫu.docx": ["Mã", "Mã"]})
        with patch.object(reopened, "save", side_effect=OSError("Ghi thất bại")):
            with self.assertRaises(OSError):
                reopened.save_required_fields({})
        self.assertEqual(reopened.template_required_fields, store.template_required_fields)
        reopened.save_required_fields({})
        self.assertEqual(Store(path).template_required_fields, {})

    def test_template_set_round_trip_and_legacy_defaults(self):
        path = self.root / "data.json"
        path.write_text('{"records": [], "ticked": ["C.docx"]}', encoding="utf-8")
        store = Store(path)
        self.assertEqual((store.template_sets, store.active_template_set), ({}, ""))
        paths = ["Nhóm/B.docx", "A.docx"]
        store.save_template_sets({"Công việc": paths}, "Công việc")
        paths.reverse()
        reopened = Store(path)
        self.assertEqual(reopened.template_sets, {"Công việc": ["Nhóm/B.docx", "A.docx"]})
        self.assertEqual(reopened.active_template_set, "Công việc")
        self.assertEqual(reopened.ticked, ["C.docx"])

    def test_template_set_rejects_empty_duplicate_or_unsafe_paths(self):
        store = Store(self.root / "data.json")
        for sets, active in (
            ({"Bộ": []}, "Bộ"), ({"Bộ": ["A.docx", "A.docx"]}, "Bộ"),
            ({"Bộ": ["A.docx"], "BỘ": ["B.docx"]}, "Bộ"),
            ({"Bộ": ["../A.docx"]}, "Bộ"), ({"Bộ": ["C:/A.docx"]}, "Bộ"),
            ({"Bộ": ["A.docx"]}, "Bộ khác"),
        ):
            with self.subTest(sets=sets, active=active), self.assertRaises(ValueError):
                store.save_template_sets(sets, active)
        self.assertFalse(store.path.exists())

    def test_stale_template_set_edit_keeps_other_writer(self):
        path = self.root / "data.json"
        stale, other = Store(path), Store(path)
        other.save_template_sets({"Bộ khác": ["B.docx"]}, "Bộ khác")
        with self.assertRaises(OSError):
            stale.save_template_sets({"Bộ của tôi": ["A.docx"]}, "Bộ của tôi")
        self.assertEqual((stale.template_sets, stale.active_template_set), ({}, ""))
        self.assertEqual(Store(path).template_sets, {"Bộ khác": ["B.docx"]})

    def test_split_tag_in_merge_cell_header_and_hyperlink(self):
        source, output = self.root / "source.docx", self.root / "output.docx"
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("Trước {{Họ")
        r.bold = True
        mark = OxmlElement("w:proofErr")
        mark.set(qn("w:type"), "spellStart")
        p._p.append(mark)
        p.add_run(" và tên}} sau")
        mark_end = OxmlElement("w:proofErr")
        mark_end.set(qn("w:type"), "spellEnd")
        p._p.append(mark_end)
        p.add_run()._r.append(OxmlElement("w:drawing"))
        link = OxmlElement("w:hyperlink")
        link.set(qn("w:anchor"), "anchor")
        run = OxmlElement("w:r")
        text = OxmlElement("w:t")
        text.text = "{{Liên kết}}"
        run.append(text)
        link.append(run)
        p._p.append(link)
        table = doc.add_table(rows=1, cols=2)
        table.cell(0, 0).merge(table.cell(0, 1)).text = "{{Ô}}"
        doc.sections[0].header.paragraphs[0].text = "{{Đầu trang}}"
        doc.save(str(source))
        self.assertEqual(template_fields(source), ["Họ và tên", "Liên kết", "Ô", "Đầu trang"])
        fill_template(source, {"Họ và tên": "A\nB", "Liên kết": "Góc", "Ô": "{{Ô}}!",
                               "Đầu trang": "Hồ sơ"}, output)
        filled = Document(str(output))
        result = filled.paragraphs[0]
        self.assertEqual(result.text, "Trước A\nB sauGóc")
        self.assertTrue(result.runs[0].bold)
        self.assertTrue(result._p.xpath(".//w:drawing"))
        self.assertEqual(len(result._p.xpath("w:proofErr")), 2)
        self.assertEqual(result.hyperlinks[0].fragment, "anchor")
        self.assertEqual(filled.tables[0].cell(0, 0).text, "{{Ô}}!")
        self.assertEqual(filled.sections[0].header.paragraphs[0].text, "Hồ sơ")

    def test_export_isolates_failed_templates_and_never_replaces_outputs(self):
        templates, out = self.root / "Templates", self.root / "out"
        templates.mkdir()
        out.mkdir()
        bad = templates / "Bad.docx"
        bad.write_text("invalid", encoding="utf-8")
        doc = Document()
        doc.add_paragraph("{{Họ và tên}}")
        doc.save(str(templates / "Mẫu.docx"))
        existing = out / "Mẫu - A_B.docx"
        existing.write_bytes(b"existing")
        with patch.object(template_service, "TEMPLATE_DIR", templates):
            done, errors = export_documents(["Bad.docx", "../Mẫu.docx", "Mẫu.docx"],
                                            {"Họ và tên": "Nguyễn A"}, "A/B", out)
            with ThreadPoolExecutor(max_workers=2) as pool:
                futures = [pool.submit(export_documents, ["Mẫu.docx"], {}, "A/B", out)
                           for _ in range(2)]
                parallel = [future.result() for future in futures]
        self.assertEqual(len(errors), 2)
        self.assertEqual(existing.read_bytes(), b"existing")
        self.assertEqual(len(done), 1)
        self.assertEqual(Document(done[0]).paragraphs[0].text, "Nguyễn A")
        self.assertEqual({path.name for path in out.iterdir()},
                         {"Mẫu - A_B.docx", "Mẫu - A_B (2).docx", "Mẫu - A_B (3).docx",
                          "Mẫu - A_B (4).docx"})
        self.assertTrue(all(len(paths) == 1 and not errors for paths, errors in parallel))
        self.assertEqual(safe_filename("CON.txt"), "_CON.txt")
        self.assertEqual(safe_filename("A" + chr(92) + "B"), "A_B")

    def test_csv_quotes_delimiters_and_invalid_data(self):
        path = self.root / "data.csv"
        path.write_text('"Họ và tên";"Ghi chú, dạng, văn bản"\n"An";"một; hai"\n',
                        encoding="utf-8-sig")
        table = read_table(path)
        self.assertEqual(build_records(table, ["Họ và tên"]).records, [self.record("An", **{"Họ và tên": "An"})])
        path.write_text('Tên,Họ và tên\n"chưa đóng', encoding="utf-8")
        with self.assertRaises(RuntimeError):
            read_table(path)

    def test_xlsx_sample_preserves_headers_as_text_and_reads_leading_zeroes(self):
        path = self.root / "sample.xlsx"
        export_sample_xlsx(path, ["=1+1", "Họ và tên", "CCCD"])
        book = load_workbook(path)
        sheet = book.worksheets[0]
        self.assertEqual(sheet["B1"].value, "=1+1")
        self.assertEqual(sheet["B1"].data_type, "s")
        self.assertEqual(sheet.column_dimensions["D"].number_format, "@")
        sheet.append(["", "", "An", "00123"])
        book.save(path)
        book.close()
        table = read_table(path)
        self.assertEqual(table.rows[0][-1], "00123")
        self.assertTrue(table.warnings)

    def test_xlsx_rejects_surplus_columns_and_malformed_zip(self):
        path = self.root / "large.xlsx"
        book = Workbook()
        book.active.cell(1, 257, "Too wide")
        book.save(path)
        book.close()
        with self.assertRaisesRegex(RuntimeError, "256"):
            read_table(path)
        path.write_bytes(b"invalid")
        with self.assertRaises(RuntimeError):
            read_table(path)
