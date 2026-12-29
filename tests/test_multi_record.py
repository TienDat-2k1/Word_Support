import json
import os
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

from docx import Document

from src.services import template_service
from src.services.export_service import check_export, export_batch
from src.services.formatter_registry import FORMATTERS
from src.services.multi_record_service import RecordSource
from src.services.placeholder_service import PlaceholderError, VariableResolver, parse_expression
from src.services.record_export_service import export_saved_records
from src.services.storage_service import ImportConflict, Store
from src.services.template_validation_service import bind_report, check_values, inspect_document


TODAY = datetime(2026, 12, 20, 8, 30)
NAME = "Họ và tên"
DOB = "Ngày sinh"
FIRST = {"name": "Nguyễn Văn Minh", "values": {NAME: "Nguyễn Văn Minh", DOB: "05/03/2001",
                                                "CCCD": "000000000101", "Số tiền": "1250", "Giờ": "08:30"}}
SECOND = {"name": "Nguyễn Văn Minh", "values": {NAME: "Nguyễn Văn Minh", DOB: "15/08/1998",
                                                 "CCCD": "00000000205", "Số tiền": "2450", "Giờ": "09:15"}}


class MultiRecordTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.output = self.root / "Output"
        self.output.mkdir()
        self.data = self.root / "data.json"
        self.data.write_text(json.dumps({"records": [FIRST, {"name": "Hồ sơ khác", "values": {}}, SECOND]}),
                             encoding="utf-8")
        self.store = Store(self.data)
        first, _, second = self.store.record_sources()
        self.sources = {"record1": RecordSource.snapshot(first), "record2": RecordSource.snapshot(second)}
        templates = patch.object(template_service, "TEMPLATE_DIR", self.root)
        templates.start()
        self.addCleanup(templates.stop)

    def template(self, *paragraphs):
        doc = Document()
        for paragraph in paragraphs:
            doc.add_paragraph(paragraph)
        return doc

    def test_grammar_fields_and_legacy_collision(self):
        doc = self.template("<<record1.Họ và tên>> <<record1 . Họ và tên | upper>>",
                            "<<record03.Ngày sinh +18y | longday>> <<today +1 | longday>>",
                            "<<Điều tra viên>> <<Mã.hồ sơ>> <<Họ và tên>> <<record12.today>>")
        report = inspect_document(doc)
        self.assertFalse(report.errors)
        self.assertEqual(report.fields, ("Điều tra viên", "Mã.hồ sơ", NAME))
        self.assertEqual(report.record_fields, (("record1", (NAME,)), ("record3", (DOB,)), ("record12", ("today",))))
        self.assertTrue(any(not issue.error and issue.location == NAME for issue in report.issues))
        self.assertTrue(bind_report(report, {"record3.Ngày sinh"}).errors)
        self.assertFalse(check_values(report, {}, preview_sources=True).errors)
        malformed = ("record0.Họ tên", "record-1.Họ tên", "record2.", "record1.Ngày sinh +2q",
                     "record1.Ngày sinh | longdays", "record1.Ngày sinh +2y +1m", "record1.CCCD | money")
        for body in malformed:
            with self.subTest(body=body), self.assertRaises(PlaceholderError):
                parse_expression(body)
        self.assertEqual(inspect_document(self.template("<<record1.Họ và tên>>")).record_fields,
                         (("record1", (NAME,)),))

    def test_all_formatters_follow_existing_resolver(self):
        values = {**FIRST["values"], "Văn bản": "  nhiều   khoảng TRỐNG ", "Ngày tham chiếu": "06/03/2019"}
        record = RecordSource.snapshot({**self.store.records[0], "values": values})
        second_values = {**SECOND["values"], "Văn bản": "  MẪU thử   thứ hai ", "Ngày tham chiếu": values["Ngày tham chiếu"]}
        second = RecordSource.snapshot({**self.store.records[2], "values": second_values})
        resolver = VariableResolver(values, TODAY, records={"record1": record, "record2": second})
        expected = {"record1": VariableResolver(values, TODAY), "record2": VariableResolver(second_values, TODAY)}
        for formatter, spec in FORMATTERS.items():
            source = DOB if spec.date_parts else "Số tiền" if spec.value_type == "number" else (
                "Giờ" if spec.value_type == "time" else "Văn bản")
            call = {"default": 'default("Chưa xác định")', "age": 'age(@"Ngày tham chiếu")',
                    "money": 'money("VNĐ")', "number": "number(2)"}.get(formatter, formatter)
            for slot, unscoped in expected.items():
                with self.subTest(formatter=formatter, slot=slot):
                    self.assertEqual(resolver.evaluate(parse_expression(f"{slot}.{source} | {call}")),
                                     unscoped.evaluate(parse_expression(f"{source} | {call}")))
        self.assertEqual(resolver.evaluate(parse_expression("record1.Ngày sinh +18y | longday | capitalize")),
                         "Ngày 05 tháng 03 năm 2019")
        self.assertEqual(resolver.evaluate(parse_expression('record2.Ngày sinh | age(@"record1.Ngày sinh")')), "2")
        self.assertEqual(resolver.evaluate(parse_expression('record2.Nghề nghiệp | default("Chưa xác định")')),
                         "Chưa xác định")
        self.assertEqual(resolver.evaluate(parse_expression("record1.Văn bản | trim | title | normalize_space")),
                         "Nhiều Khoảng Trống")

    def test_required_sources_and_distinct_profile_policy(self):
        name = "Hai người.docx"
        doc = self.template('<<record1.CCCD>> <<record2.CCCD | default("trống")>>')
        doc.save(self.root / name)
        rules = {"record1.CCCD": {"kind": "digits", "parameters": ["12"]},
                 "record2.CCCD": {"kind": "digits", "parameters": ["12"]}}
        self.store.save_template_validation(name, list(rules), rules, True)
        reopened = Store(self.data)
        self.assertTrue(reopened.template_validation[name]["allow_shared_records"])
        self.assertEqual(reopened.records[0]["profile_id"], self.sources["record1"].profile_id)
        required = reopened.active_validation()
        def preview(sources, **kwargs):
            return check_export([name], {}, required, record_bindings={name: sources}, **kwargs)[name]
        report = preview(self.sources)
        self.assertEqual([issue.location for issue in report.required_issues], ["record2.CCCD"])
        self.assertIn("Thiếu 1 chữ số", report.required_issues[0].message)
        self.assertIn(self.sources["record2"].label, report.required_issues[0].message)
        self.assertEqual(preview({"record1": self.sources["record1"]}).source_issues[0].location, "record2")
        duplicate = dict.fromkeys(self.sources, self.sources["record1"])
        self.assertTrue(preview(duplicate).source_issues[0].error)
        self.assertFalse(preview(duplicate, allow_shared={name}).source_issues[0].error)
        empty = RecordSource.snapshot({**self.store.records[2], "values": {}})
        self.assertTrue(preview({**self.sources, "record2": empty}).required_issues)
        self.assertFalse(export_batch([name], {}, "Mẫu", self.output, None, required,
                                      record_bindings={name: self.sources})[0].path)

    def test_validation_checks_each_expression_once_and_keeps_its_first_location(self):
        from src.services import template_validation_service as validation

        body = "<<record2.Ngày sinh | iso>>"
        report = inspect_document(self.template(body, body, "<<record1.Ngày sinh | iso>>"))
        invalid = RecordSource.snapshot({"profile_id": "invalid", "name": "Mẫu", "values": {DOB: "31/02/2001"}})
        resolver = VariableResolver({}, TODAY, records={**self.sources, "record2": invalid})
        with patch.object(validation, "expression_issue", wraps=validation.expression_issue) as check:
            checked = validation.check_values(report, {}, resolver=resolver)
        self.assertEqual(check.call_count, 2)
        self.assertEqual([issue.location for issue in checked.value_issues], ["record2.Ngày sinh"])
        self.assertIn("đoạn 1", checked.value_issues[0].message)

    def test_mixed_batch_runs_tables_header_footer_and_no_data_mutation(self):
        name, legacy = "Hai người.docx", "Mẫu cũ.docx"
        doc = self.template("<<Điều tra viên>> — <<today +1 | longday>>")
        paragraph = doc.add_paragraph()
        run = paragraph.add_run("<<record1.")
        run.bold = True
        paragraph.add_run("CCCD>>")
        cell = doc.add_table(rows=1, cols=1).cell(0, 0)
        cell.add_table(rows=1, cols=1).cell(0, 0).text = "<<record2.Ngày sinh | iso>>"
        doc.sections[0].header.paragraphs[0].text = "<<record2.Họ và tên | upper>>"
        doc.sections[0].footer.paragraphs[0].text = "<<record1.Giờ | longtime>>"
        doc.save(self.root / name)
        self.template("<<Họ và tên | title>>").save(self.root / legacy)
        before = self.data.read_bytes()
        values = {NAME: "HỒ SƠ CHUNG", "Điều tra viên": "Người lập mẫu"}
        result = export_batch([legacy, name], values, "Thử nghiệm", self.output, None, today=TODAY,
                              record_bindings={name: self.sources})
        self.assertTrue(all(row.path for row in result), result)
        self.assertEqual(len(list(self.output.glob("*.docx"))), 2)
        self.assertEqual(Document(result[0].path).paragraphs[0].text, "Hồ Sơ Chung")
        output = Document(result[1].path)
        self.assertEqual(output.paragraphs[0].text, "Người lập mẫu — ngày 21 tháng 12 năm 2026")
        self.assertEqual(output.paragraphs[1].text, FIRST["values"]["CCCD"])
        self.assertTrue(output.paragraphs[1].runs[0].bold)
        self.assertEqual(output.tables[0].cell(0, 0).tables[0].cell(0, 0).text, "1998-08-15")
        self.assertEqual(output.sections[0].header.paragraphs[0].text, SECOND["name"].upper())
        self.assertEqual(output.sections[0].footer.paragraphs[0].text, "08 giờ 30 phút")
        self.assertEqual(self.data.read_bytes(), before)
        from openpyxl import load_workbook
        spreadsheet = self.root / "Hồ sơ.xlsx"
        export_saved_records(self.data, spreadsheet)
        workbook = load_workbook(spreadsheet, read_only=True)
        try:
            headers = next(workbook.active.values)
            self.assertIn(NAME, headers)
            self.assertNotIn("profile_id", headers)
            self.assertFalse(any(str(field).startswith("record") for field in headers))
        finally:
            workbook.close()

    def test_repeated_large_merge_reads_each_scoped_value_once_per_export(self):
        name = "Nhiều nguồn.docx"
        fields = (NAME, "CCCD", DOB, "Nơi thường trú", "Giới tính")
        values = {field: "Chỉ dùng cho thông tin chung" for field in fields}
        values[DOB] = "10/10/2010"
        slots = tuple(f"record{i}" for i in range(1, 13))
        sources = {}
        for i, slot in enumerate(slots, 1):
            record = dict(zip(fields, (f"Người thử {i}", f"{i:012d}", f"01/02/{2000 + i}",
                                       f"Địa chỉ {i}", "Giống nhau"), strict=True))
            if i == 2:
                record.pop("Nơi thường trú")
            sources[slot] = RecordSource.snapshot({"profile_id": slot, "name": record[NAME], "values": record})

        doc = self.template("<<Họ và tên>> · <<Ngày sinh | longday>>")
        for slot in slots:
            line = " · ".join("<<" + f"{slot}.{field}" + (" | year" if field == DOB else "") + ">>" for field in fields)
            for _ in range(30):
                doc.add_paragraph(line)
        source = self.root / name
        doc.save(source)
        before = source.read_bytes()
        missing = "record2.Nơi thường trú"
        refused, = export_batch([name], values, "Kiểm tra", self.output, {}, record_bindings={name: sources})
        self.assertIsNone(refused.path)
        self.assertEqual(refused.missing, (missing,))
        self.assertFalse(list(self.output.iterdir()))

        with patch.object(VariableResolver, "_render", autospec=True, side_effect=VariableResolver._render) as renders:
            first, = export_batch([name], values, "Kiểm tra", self.output, {name: (missing,)},
                                  record_bindings={name: sources})
        self.assertTrue(first.path, first.error)
        self.assertEqual(renders.call_count, len(fields) * len(slots) + 2)
        paragraphs = [paragraph.text for paragraph in Document(first.path).paragraphs]
        self.assertEqual(paragraphs[0], "Chỉ dùng cho thông tin chung · ngày 10 tháng 10 năm 2010")
        for i, slot in enumerate(slots, 1):
            stored = sources[slot].values
            expected = " · ".join((stored[NAME], stored["CCCD"], str(2000 + i),
                                   stored.get("Nơi thường trú", ""), stored["Giới tính"]))
            start = (i - 1) * 30 + 1
            self.assertEqual(paragraphs[start:start + 30], [expected] * 30)

        updated = RecordSource.snapshot({"profile_id": "record2", "name": "Tên cập nhật", "values": {
            **sources["record2"].values, NAME: "Tên cập nhật", "Nơi thường trú": "Địa chỉ mới",
        }})
        second, = export_batch([name], values, "Kiểm tra", self.output, {},
                               record_bindings={name: {**sources, "record2": updated}})
        self.assertTrue(second.path, second.error)
        self.assertNotEqual(second.path, first.path)
        result = [paragraph.text for paragraph in Document(second.path).paragraphs]
        self.assertEqual(result[:31], paragraphs[:31])
        self.assertEqual(result[31:61], ["Tên cập nhật · 000000000002 · 2002 · Địa chỉ mới · Giống nhau"] * 30)
        self.assertEqual(result[61:], paragraphs[61:])
        bad_date = RecordSource.snapshot({"profile_id": updated.profile_id, "name": "Ngày lỗi", "values": {
            **updated.values, DOB: "31/02/2002",
        }})
        bound = {name: {**sources, "record2": bad_date}}
        report = check_export([name], values, record_bindings=bound)[name]
        self.assertEqual([issue.location for issue in report.value_issues], ["record2.Ngày sinh"])
        self.assertIn(bad_date.label, report.value_issues[0].message)
        rejected, = export_batch([name], values, "Kiểm tra", self.output, {}, record_bindings=bound)
        self.assertIsNone(rejected.path)
        self.assertEqual(len(list(self.output.iterdir())), 2)
        self.assertEqual(source.read_bytes(), before)

    def test_saved_identity_survives_rename_update_and_delete_of_another_record(self):
        self.store.save()
        stale = Store(self.data)
        ident = self.store.records[2]["profile_id"]
        self.store.save_record({"name": "Đổi tên hồ sơ", "values": {NAME: "Tên mới"}}, 2)
        self.store.delete_record(1)
        self.assertEqual(Store(self.data).records[1]["profile_id"], ident)
        with self.assertRaises(ImportConflict):
            stale.verify_records_current()
        self.assertEqual(self.sources["record2"].values[NAME], SECOND["values"][NAME])
        self.store.delete_record(1)
        self.assertNotIn(ident, {record["profile_id"] for record in Store(self.data).record_sources()})

    def test_qt_selector_and_main_window_export(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication, QDialog
        from src.ui_pyside.export_dialog import BatchPreflightDialog
        from src.ui_pyside.multi_record import MultiRecordDialog, ProfilePicker
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        name = "Hai người.docx"
        self.template("<<record1.Ngày sinh | iso>> · <<record2.Ngày sinh | iso>>").save(self.root / name)
        with patch("src.ui_pyside.window.Store", return_value=self.store):
            window = MainWindow(QSettings(str(self.root / "ui.ini"), QSettings.Format.IniFormat))
        self.addCleanup(window.executor.shutdown)
        window.refresh_templates([name])
        window._load_draft(0)
        window.edits[DOB].setText("06/03/2001")
        first, second = (self.sources[slot].profile_id for slot in ("record1", "record2"))
        before = self.data.read_bytes()

        def select(dialog):
            self.assertEqual(dialog.bindings[name], {"record1": first})
            self.assertIn("Dữ liệu đang nhập", dialog.rows["record1"][3].text())
            picker = ProfilePicker(dialog, dialog.records, dialog.model)
            picker.findChild(type(window.search)).setText("nguyen van minh")
            self.assertEqual(dialog.model.rowCount(), 2)
            self.assertNotEqual(dialog.model.index(0, 0).data(), dialog.model.index(1, 0).data())
            dialog._assign("record2", first)
            self.assertIn("khác nhau", dialog.warning.text())
            with patch("src.ui_pyside.multi_record.show_report"):
                self.assertFalse(dialog._check(continuing=True))
            dialog._assign("record2", second)
            dialog.swap.click()
            self.assertEqual(window.record_index, 0)
            self.assertEqual(dialog.bindings[name], {"record1": second, "record2": first})
            dialog.accept()
            return dialog.result()

        def approve(batch):
            batch._choose_sources(name)
            batch.accept()
            return batch.result()

        with (patch.object(MultiRecordDialog, "exec", select),
              patch.object(BatchPreflightDialog, "exec", approve),
              patch("src.ui_pyside.window.QFileDialog.getExistingDirectory", return_value=str(self.output)),
              patch.object(window, "_show_export_results", return_value=[])):
            window.export()
        app.processEvents()
        output = next(self.output.glob("*.docx"))
        self.assertEqual(Document(output).paragraphs[0].text, "1998-08-15 · 2001-03-06")
        self.assertEqual(window.edits[DOB].text(), "06/03/2001")
        self.assertEqual(window.selected_templates(), [name])
        self.assertEqual(self.data.read_bytes(), before)
        self.assertEqual(window.record_index, 0)
        window.hide()
        window.deleteLater()

    def test_composition_resumes_three_templates_with_distinct_profiles_after_restore(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication
        from src.services.backup_service import create_backup, preview_backup, restore_backup
        from src.ui_pyside.export_dialog import BatchPreflightDialog
        from src.ui_pyside.multi_record import MultiRecordDialog
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        order = ["C.docx", "A.docx", "B.docx"]
        for path in order:
            self.template("<<record2.Ngày sinh | iso>> / <<record1.Ngày sinh | iso>>").save(self.root / path)
        first, second = (self.sources[slot].profile_id for slot in ("record1", "record2"))
        choices = {"record1": first, "record2": second}
        self.store.save_template_sets({"Bộ thử": order}, "")

        def make_window(store, name):
            with patch("src.ui_pyside.window.Store", return_value=store):
                window = MainWindow(QSettings(str(self.root / name), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            return window

        window = make_window(self.store, "first.ini")
        window.refresh_templates()
        window.set_combo.setCurrentIndex(window.set_combo.findData("Bộ thử"))
        window._load_draft(0)

        def save_roles(dialog):
            self.assertTrue(dialog.save_session)
            for path in order:
                self.assertEqual(dialog.bindings[path], {"record1": first})
                dialog.templates.setCurrentText(path)
                dialog._assign("record2", second)
            dialog.accept()
            return dialog.result()

        with patch.object(MultiRecordDialog, "exec", save_roles):
            window._save_composition()
        self.assertEqual(window.selected_templates(), order)
        window.close()

        # Tạo kho có cùng bố cục với ứng dụng để kiểm tra sao lưu và phục hồi.
        template_dir = self.root / "Templates"
        template_dir.mkdir()
        for path in order:
            (self.root / path).replace(template_dir / path)
        archive = self.root / "test.wsbackup"
        create_backup(self.root, archive)
        restored_dir = self.root / "restored"
        restore_backup(archive, restored_dir, preview_backup(archive))
        restored_store = Store(restored_dir / "data.json")
        self.assertEqual(restored_store.composition_session["bindings"], dict.fromkeys(order, choices))
        resumed = make_window(restored_store, "second.ini")

        def confirm_roles(dialog):
            self.assertEqual(dialog.assignments, dict.fromkeys(order, choices))
            dialog.accept()
            return dialog.result()

        with patch.object(template_service, "TEMPLATE_DIR", restored_dir / "Templates"):
            resumed.open_composition_action.trigger()
            self.assertEqual(resumed.selected_templates(), order)
            self.assertEqual(resumed.record_index, 0)
            with (patch.object(BatchPreflightDialog, "exec", confirm_roles),
                  patch("src.ui_pyside.window.QFileDialog.getExistingDirectory", return_value=str(self.output)),
                  patch.object(resumed, "_show_export_results", return_value=[]) as results):
                resumed.export()
            exported = results.call_args.args[0]
            self.assertEqual([row.name for row in exported], order)
            for row in exported:
                self.assertEqual(Document(row.path).paragraphs[0].text, "1998-08-15 / 2001-03-05")
                self.assertEqual(row.template_digest, restored_store.composition_session["templates"][row.name])

            restored_store.delete_record(2)
            self.template("<<record2.Ngày sinh>>").save(restored_dir / "Templates" / "C.docx")
            (restored_dir / "Templates" / "B.docx").unlink()
            with patch("src.ui_pyside.window.show_report") as notice:
                resumed._open_composition()
            self.assertEqual(resumed.selected_templates(), ["C.docx", "A.docx"])
            self.assertIn("C.docx — Mẫu đã thay đổi", notice.call_args.args[2])
            self.assertIn("A.docx · Record2 — Hồ sơ đã bị xóa", notice.call_args.args[2])
            self.assertIn("B.docx — Thiếu tệp", notice.call_args.args[2])
            digests = template_service.template_digests(resumed.selected_templates())
            self.assertEqual(resumed._saved_role_choices(digests), {"C.docx": {}, "A.docx": choices})
            self.template("Mẫu thay đổi lần nữa").save(restored_dir / "Templates" / "C.docx")
            stale = export_batch(["C.docx"], {}, "Kiểm thử", self.output, {}, template_versions=digests)[0]
            self.assertIsNone(stale.path)
            self.assertIn("đã thay đổi", stale.error)
        resumed.close()
        app.processEvents()

    def test_batch_preflight_repairs_all_three_problem_types_before_export(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication, QInputDialog
        from src.ui_pyside.export_dialog import BatchPreflightDialog
        from src.ui_pyside.multi_record import MultiRecordDialog
        from src.ui_pyside.templates import TemplateDetailsDialog
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        syntax, required, merge = ("A - Lỗi.docx", "B - Thiếu.docx", "C - Nguồn.docx")
        ready = [f"D{i}.docx" for i in range(7)]
        names = [syntax, required, merge, *ready]
        for path in ready:
            self.template("<<Họ và tên>>").save(self.root / path)
        self.template("<<Họ và tên>").save(self.root / syntax)
        self.template("<<Mã kiểm tra>>").save(self.root / required)
        self.template("<<record1.Ngày sinh | iso>> · <<record2.Ngày sinh | iso>>").save(self.root / merge)
        self.store.save_template_validation(required, ["Mã kiểm tra"], {})
        first, second = (self.sources[role].profile_id for role in ("record1", "record2"))
        with patch("src.ui_pyside.window.Store", return_value=self.store):
            window = MainWindow(QSettings(str(self.root / "batch.ini"), QSettings.Format.IniFormat))
        self.addCleanup(window.executor.shutdown)
        window.refresh_templates(names)
        window._load_draft(0)

        def edit_template(dialog, *, issue):
            self.assertEqual(dialog.name, syntax)
            self.assertIn("Họ và tên", issue.raw)
            self.template("<<Họ và tên>>").save(self.root / syntax)

        def source_choice(profile):
            def select(dialog):
                self.assertEqual(dialog.templates.currentText(), merge)
                dialog._assign("record2", profile)
                dialog.accept()
                return dialog.result()

            return select

        def review(dialog):
            self.assertEqual(dialog.tree.topLevelItemCount(), 10)
            self.assertEqual(set(dialog.ready()), set(ready))
            rows = {dialog.tree.topLevelItem(i).text(0): dialog.tree.topLevelItem(i) for i in range(10)}
            self.assertEqual(rows[syntax].text(1), "Mẫu có lỗi")
            self.assertEqual(rows[required].text(1), "Cần sửa dữ liệu")
            self.assertEqual(rows[merge].text(1), "Cần chọn nguồn hồ sơ")
            dialog.tree.setCurrentItem(rows[syntax].child(0))
            with patch.object(TemplateDetailsDialog, "edit", edit_template):
                dialog.fix.click()
            self.assertIn(syntax, dialog.ready())
            dialog.tree.setCurrentItem(dialog.tree.findItems(required, Qt.MatchFlag.MatchExactly, 0)[0])
            with patch.object(QInputDialog, "getMultiLineText", return_value=("00001", True)) as field:
                dialog.fix.click()
            self.assertIn("Mã kiểm tra", field.call_args.args[2])
            self.assertIn(required, dialog.ready())
            dialog.tree.setCurrentItem(dialog.tree.findItems(merge, Qt.MatchFlag.MatchExactly, 0)[0])
            with patch.object(MultiRecordDialog, "exec", source_choice(first)):
                dialog.fix.click()
            self.assertIn("Cùng hồ sơ", dialog.reports[merge].source_issues[0].message)
            self.assertNotIn(merge, dialog.ready())
            with patch.object(MultiRecordDialog, "exec", source_choice(second)):
                dialog.fix.click()
            self.assertEqual(set(dialog.ready()), set(names))
            self.assertFalse(list(self.output.glob("*.docx")))
            dialog.accept()
            return dialog.result()

        from PySide6.QtCore import Qt
        with (patch.object(BatchPreflightDialog, "exec", review),
              patch("src.ui_pyside.export_dialog.check_export", wraps=check_export) as checks,
              patch("src.ui_pyside.window.QFileDialog.getExistingDirectory", return_value=str(self.output)),
              patch.object(window, "_show_export_results", return_value=[]) as results):
            window.export()
        self.assertEqual([call.args[0] for call in checks.call_args_list[1:]], [[syntax], [required], [merge], [merge]])
        outputs = {row.name: row.path for row in results.call_args.args[0]}
        self.assertEqual(set(outputs), set(names))
        self.assertTrue(all(outputs.values()))
        self.assertEqual(Document(outputs[required]).paragraphs[0].text, "00001")
        self.assertEqual(Document(outputs[merge]).paragraphs[0].text, "2001-03-05 · 1998-08-15")
        window.close()
        app.processEvents()

    def test_composition_save_rejects_concurrent_store_change(self):
        self.store.save()
        stale = Store(self.data)
        self.store.save_record({"name": "Hồ sơ mới", "values": {}})
        session = {"templates": {"Mẫu.docx": "0" * 64}, "bindings": {}, "current_profile_id": None}
        with self.assertRaises(ImportConflict):
            stale.save_composition_session(session)
        self.assertIsNone(stale.composition_session)
        self.assertIsNone(Store(self.data).composition_session)

    def test_editing_template_path_preserves_composition_order_and_roles(self):
        profile_id = self.sources["record1"].profile_id
        session = {"templates": {"B.docx": "0" * 64, "A.docx": "1" * 64},
                   "bindings": {"B.docx": {"record1": profile_id}}, "current_profile_id": profile_id}
        self.store.save_composition_session(session)
        self.store.rename_template_references("B.docx", "Nhóm/Đổi tên.docx")
        saved = Store(self.data).composition_session
        self.assertEqual(list(saved["templates"]), ["Nhóm/Đổi tên.docx", "A.docx"])
        self.assertEqual(saved["bindings"], {"Nhóm/Đổi tên.docx": {"record1": profile_id}})

    def test_qt_refreshes_changed_profiles_and_preserves_slots_on_delete(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        from src.ui_pyside.multi_record import MultiRecordDialog

        app = QApplication.instance() or QApplication([])
        self.store.save()
        names = ("Mẫu A.docx", "Mẫu B.docx")
        sample = inspect_document(self.template("<<record1.Họ và tên>> <<record2.Họ và tên>>"))
        dialog = MultiRecordDialog(None, dict.fromkeys(names, sample), {}, {}, (), TODAY, self.store,
                                   None, None, frozenset())
        for slot, source in self.sources.items():
            dialog._assign(slot, source.profile_id)
        with patch("src.ui_pyside.multi_record.show_report", return_value=True):
            dialog.share.click()
        self.assertEqual(dialog.bindings[names[0]], dialog.bindings[names[1]])
        other_store = Store(self.data)
        other_store.save_record({"name": "Tên mới", "values": {NAME: "Tên mới"}}, 2)
        self.assertFalse(dialog._check(continuing=True))
        self.assertIn("đã thay đổi", dialog.warning.text())
        dialog._refresh()
        self.assertEqual(dialog._sources(names[0])["record2"].values[NAME], "Tên mới")
        other_store.delete_record(2)
        dialog._refresh()
        self.assertNotIn("record2", dialog._sources(names[0]))
        self.assertIn("bị xóa", dialog.rows["record2"][3].text())
        with patch("src.ui_pyside.multi_record.show_report"):
            self.assertFalse(dialog._check(continuing=True))
        dialog.deleteLater()
        app.processEvents()

    def test_qt_slot_counts_follow_optional_and_required_rules(self):
        from PySide6.QtWidgets import QApplication
        from src.services.data_validation import REQUIRED
        from src.ui_pyside.multi_record import MultiRecordDialog

        app = QApplication.instance() or QApplication([])
        name = "Mẫu hai nguồn.docx"
        report = inspect_document(self.template(
            '<<record1.Địa chỉ | default("Chưa rõ")>> · <<record2.Địa chỉ | default("Chưa rõ")>>'
        ))
        dialog = MultiRecordDialog(None, {name: report}, {name: {"record2.Địa chỉ": REQUIRED}},
                                   {}, (), TODAY, self.store, None, None, frozenset())
        for slot, source in self.sources.items():
            dialog._assign(slot, source.profile_id)
        self.assertIn("0 trường còn thiếu · 0 trường cần sửa", dialog.rows["record1"][3].text())
        self.assertIn("0 trường còn thiếu · 1 trường cần sửa", dialog.rows["record2"][3].text())
        dialog.deleteLater()
        app.processEvents()
