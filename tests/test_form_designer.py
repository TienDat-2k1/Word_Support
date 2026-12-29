"""Input layout persistence, Word validation, and Qt integration."""
import json
import unittest
from dataclasses import asdict, replace
from pathlib import Path
from tempfile import TemporaryDirectory
from types import MappingProxyType, SimpleNamespace
from unittest.mock import patch

from docx import Document

from src.services.backup_service import create_backup, preview_backup, restore_backup
from src.services.field_registry import FieldDefinition, FieldRegistry, decode_registry
from src.services.form_layout import (
    FORMS_PATH, FormField, FormGroup, FormLibrary, FormRepository, FormValidation, decode_layout, export_layout,
    new_layout, placements, read_layout,
)
from src.services.multi_record_service import RecordSource
from src.services.placeholder_service import VariableResolver
from src.services.template_validation_service import check_values, inspect_document


def registry():
    return FieldRegistry((
        FieldDefinition("name", "Họ và tên", "Họ và tên", "Cá nhân", 0, aliases=("Họ tên",)),
        FieldDefinition("cccd", "CCCD", "CCCD", "Cá nhân", 1, "identifier"),
        FieldDefinition("birth", "Ngày sinh", "Ngày sinh", "Cá nhân", 2, "date"),
        FieldDefinition("address", "Nơi ở hiện tại", "Nơi ở hiện tại", "Địa chỉ", 3),
    ), loaded=True)


def layout(*fields, **kwargs):
    return new_layout(groups=(FormGroup("person", "Cá nhân", 3, fields),), **kwargs)


class FormLayoutTests(unittest.TestCase):
    def test_layout_storage_scope_conflicts_backup_and_corruption(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            repo = FormRepository(root)
            item = FormField("cccd", required=True, rule="digits", parameters=("12",))
            shared = repo.save(layout(item), True)
            specific = repo.save(layout(replace(item, label="Số căn cước"), scope="template",
                                        scope_id="A.docx"), True)
            stale = FormRepository(root)
            personal = repo.save(layout(item, scope="personal"), True)
            self.assertEqual(FormRepository(root).library.applicable(("A.docx",)),
                             (specific, personal, shared))
            with self.assertRaises(OSError):
                stale.save(shared, True)
            self.assertTrue(repo.backup.exists())
            (root / "Templates").mkdir()
            archive = create_backup(root, root / "forms.wsbackup")
            restored = restore_backup(archive, root / "restored", preview_backup(archive))
            self.assertEqual(FormRepository(restored).library.applicable(("A.docx",)), (specific, personal, shared))
            repo.path.write_text("{bad", encoding="utf-8")
            repo.reload()
            self.assertTrue(repo.warning)
            self.assertFalse(repo.library.active)
            previous_bytes = repo.backup.read_bytes()
            repo.restore()
            self.assertEqual(repo.library.applicable(("A.docx",)), (specific, shared))
            self.assertEqual(repo.backup.read_bytes(), previous_bytes)
            self.assertEqual(repo.path.with_name("layouts.invalid.json").read_bytes(), b"{bad")
            self.assertTrue((Path(restored) / FORMS_PATH).exists())

    def test_schema_rejects_duplicates_invalid_dimensions_and_newer_versions(self):
        item = FormField("cccd")
        for invalid in (layout(item, item), layout(replace(item, span=4)), replace(layout(item), schema_version=2)):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                decode_layout(json.loads(json.dumps(asdict(invalid))))
        raw = json.loads(json.dumps(asdict(layout(item))))
        raw["groups"][0]["fields"] = {}
        with self.assertRaises(ValueError):
            decode_layout(raw)
        for bad in ({"version": True, "fields": []}, {"version": 1, "fields": {}},
                    {"version": 1, "fields": [{"field_id": "name", "sort_order": False}]}):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                decode_registry(json.dumps(bad))

    def test_grid_reflows_and_preserves_order(self):
        entries = (FormField("name", span=2), FormField("cccd", column=2), FormField("birth", new_row=True))
        self.assertEqual(list(placements(entries, 3)), [(0, 0, 2), (0, 2, 1), (1, 0, 1)])
        self.assertEqual(list(placements(entries, 2)), [(0, 0, 2), (1, 1, 1), (2, 0, 1)])
        self.assertEqual(list(placements(entries, 1)), [(0, 0, 1), (1, 0, 1), (2, 0, 1)])

    def test_exchange_and_scope_rename_keep_stable_field_references(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            layout_data = layout(FormField("name", label="Họ tên đầy đủ"), scope="template", scope_id="A.docx")
            consumer = root / "exchange.json"
            export_layout(consumer, layout_data, {"name": "Họ và tên"})
            self.assertEqual(read_layout(consumer), (layout_data, {"name": "Họ và tên"}))
            repo = FormRepository(root)
            repo.save(layout_data, True)
            repo.rename_target("template", "A.docx", "Mới/B.docx")
            self.assertFalse(repo.library.applicable(("A.docx",)))
            restored, = FormRepository(root).library.applicable(("Mới/B.docx",))
            renamed = FieldRegistry((replace(registry().by_id["name"], canonical_name="Họ và tên mới",
                                             former_names=("Họ và tên",)),))
            self.assertEqual(restored.form_id, layout_data.form_id)
            self.assertEqual(restored.groups[0].fields[0].field_id, renamed.identity("Họ và tên mới")[1])
            self.assertEqual(renamed.value({"Họ và tên": "Dữ liệu cũ"}, "Họ và tên mới"), "Dữ liệu cũ")

    def test_rules_are_additive_and_record_values_are_checked_independently(self):
        fields = registry()
        shared = layout(FormField("cccd", required=True, rule="digits", parameters=("12",)))
        specific = layout(FormField("cccd", label="Giấy tờ"), scope="template", scope_id="A.docx")
        library = FormLibrary().with_layout(shared, True).with_layout(specific, True)
        validation = FormValidation(library, fields, ["A.docx"], "", {})
        doc = Document()
        doc.add_paragraph("{{record1.CCCD}} · {{record2.CCCD}} · {{Họ tên | upper}} · {{Ngày sinh}}")
        report = inspect_document(doc)
        values = {"Họ và tên": "Nguyễn Văn A", "Ngày sinh": ""}
        records = {
            "record1": RecordSource("a", "Người A", MappingProxyType({"CCCD": "012345678901"})),
            "record2": RecordSource("b", "Người B", MappingProxyType({"CCCD": "12345678901"})),
        }
        resolver = VariableResolver(values, records=records, registry=fields)
        result = check_values(report, values, resolver=resolver,
                              form_check=lambda field, value: validation.word("A.docx", field, value))
        self.assertEqual([issue.location for issue in result.required_issues], ["record2.CCCD"])
        self.assertIn("Thiếu 1 chữ số", result.required_issues[0].message)
        self.assertIn("Ngày sinh", result.missing)
        self.assertEqual(resolver.get("record1.CCCD"), "012345678901")
        self.assertEqual(resolver.get("Họ tên"), "Nguyễn Văn A")


class FormDesignerTests(unittest.TestCase):
    def test_registry_sync_updates_cccd_search_and_open_editors_for_new_alias(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication

        from src.services.storage_service import Store
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        with TemporaryDirectory() as folder:
            root = Path(folder)
            store = Store(root / "data.json")
            number = "001234567890"
            store.save_record({"name": "Hồ sơ thử", "values": {"Mã công dân": number}})
            window = MainWindow(QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat),
                                store=store, template_root=root / "Templates")
            try:
                profile_id = store.records[0]["profile_id"]
                self.assertTrue(window.profile_codes[profile_id].startswith("TẠM-"))
                window.draft_values = {"Mã công dân": number, "Số CCCD": number}
                window._render_fields()
                editor = window.edits["Mã công dân"]
                window.field_sync.repo.registry = FieldRegistry((
                    FieldDefinition("citizen", "Mã công dân", "Mã công dân", "Cá nhân", 0,
                                    aliases=("Số CCCD",)),
                ))
                window._field_registry_updated()
                self.assertEqual(window.profile_codes[profile_id], number)
                window.search.setText(number)
                self.assertEqual(window.names.rowCount(), 1)
                self.assertIs(window.edits["Mã công dân"], editor)
                editor.setText("009876543210")
                self.assertEqual(window.edits["Số CCCD"].text(), "009876543210")
            finally:
                window.field_sync.stop()
                window.executor.shutdown()
                window.deleteLater()
                app.processEvents()

    def test_two_pane_selection_drop_inline_properties_and_saved_scope(self):
        from PySide6.QtCore import QMimeData, QPointF, QSettings, Qt
        from PySide6.QtGui import QDropEvent
        from PySide6.QtTest import QTest
        from PySide6.QtWidgets import QApplication, QComboBox, QLineEdit, QMessageBox

        from src.ui_pyside.form_designer import FormDesigner
        from src.ui_pyside.form_layout_view import FIELD_MIME, INPUT, REQUIRED, WIDTH
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        with TemporaryDirectory() as folder:
            root = Path(folder)
            with patch("src.services.storage_service.DATA_FILE", root / "data.json"):
                window = MainWindow(QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat))
            window.field_catalog = window.store.field_registry = registry()
            doc = Document()
            doc.add_paragraph("{{Ngày sinh}}")
            window.reports["Mẫu.docx"] = inspect_document(doc)
            window.store.template_required_fields["Mẫu.docx"] = ["Ngày sinh"]
            window.selected_templates = lambda: ["Mẫu.docx"]
            designer = FormDesigner(window)
            sample = FormField("name", span=2, column=1, width=186, height=6, side_label=True, hint="Giữ lại")
            original = layout(sample, FormField("birth"), form_name="Bố cục cũ")
            saved = designer.repository.save(original, True)
            alternate = designer.repository.save(layout(FormField("cccd"), form_name="Bố cục khác"), False)
            designer.load_layout(saved, True)
            try:
                designer.resize(920, 630)
                designer.show()
                app.processEvents()
                self.assertEqual(designer.splitter.count(), 2)
                self.assertEqual(designer.tree.findChildren(QComboBox), [])
                self.assertEqual(designer.canvas.findChildren(QLineEdit), [])
                self.assertEqual(designer.selected_field(), sample)
                birth = designer.layout_rows["birth"]
                self.assertEqual(birth.checkState(REQUIRED), Qt.CheckState.PartiallyChecked)
                birth.setCheckState(REQUIRED, Qt.CheckState.Checked)
                birth.setCheckState(REQUIRED, Qt.CheckState.Unchecked)
                self.assertEqual(birth.checkState(REQUIRED), Qt.CheckState.PartiallyChecked)
                designer.select(saved.groups[0].group_id, "name")
                personal = designer.catalog_groups["Cá nhân"]
                states = Qt.CheckState
                self.assertEqual(personal.checkState(0), states.PartiallyChecked)
                designer.search.setText("Ho ten")
                designer.filter_catalog()
                personal.setCheckState(0, states.Checked)
                self.assertTrue(designer.catalog_items["birth"].isHidden())
                self.assertEqual(designer.catalog_items["cccd"].checkState(0), states.Checked)
                designer.catalog_items["name"].setCheckState(0, states.Unchecked)
                designer.catalog_items["name"].setCheckState(0, states.Checked)
                self.assertEqual(designer.layout_data.groups[0].fields[0], sample)
                designer.select_all(False)
                self.assertFalse(designer.layout_rows)
                designer.history.undo()
                self.assertIn("cccd", designer.layout_rows)
                designer.search.clear()
                designer.filter_catalog()
                designer.catalog_items["address"].setCheckState(0, states.Checked)
                address = designer.layout_rows["address"].parent()
                mime = QMimeData()
                mime.setData(FIELD_MIME, b"cccd")
                event = QDropEvent(QPointF(designer.tree.visualItemRect(address).center()), Qt.DropAction.MoveAction,
                                   mime, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
                designer.tree.dropEvent(event)
                self.assertTrue(event.isAccepted())
                self.assertEqual(designer.layout_rows["cccd"].parent(), address)
                designer.history.undo()
                self.assertNotEqual(designer.layout_rows["cccd"].parent(), address)
                row = designer.layout_rows["cccd"]
                row.setCheckState(REQUIRED, states.Checked)
                target = designer.layout_rows["address"]
                designer.tree.scrollToItem(target)
                rect = designer.tree.visualRect(designer.tree.indexFromItem(target, INPUT))
                QTest.mouseClick(designer.tree.viewport(), Qt.MouseButton.LeftButton, pos=rect.center())
                editor = designer.tree.findChild(QComboBox)
                self.assertIsNotNone(editor)
                editor.setCurrentIndex(editor.findData("multiline"))
                editor.activated.emit(editor.currentIndex())
                designer.quick_edit("address", WIDTH, "full")
                self.assertEqual(designer.selected_field().widget, "multiline")
                self.assertEqual(designer.selected_field().span, 2)
                designer.select(saved.groups[0].group_id, "name")
                properties = designer.field_properties()
                self.assertNotIn(sample.field_id, properties.windowTitle())
                properties.controls["label"].setText("Chưa lưu")
                properties.reject()
                self.assertEqual(designer.selected_field(), sample)
                properties.deleteLater()
                with patch.object(QMessageBox, "exec", return_value=QMessageBox.StandardButton.Cancel):
                    designer.configs.setCurrentIndex(designer.configs.findData(alternate.form_id))
                    designer.switch_configuration()
                self.assertEqual(designer.configs.currentData(), saved.form_id)
                self.assertEqual(designer.selected_field(), sample)
                self.assertTrue(designer.save())
                stored = FormRepository(root).library.layouts[saved.form_id]
                self.assertEqual(stored.groups[0].fields[0], sample)
                renamed = replace(window.field_catalog.by_id["name"], display_name="Họ tên hiển thị mới",
                                  aliases=("Tên dùng để tìm",))
                window.field_catalog = FieldRegistry(
                    renamed if entry.field_id == "name" else entry for entry in window.field_catalog.definitions)
                window.field_registry_changed.emit()
                designer.search.setText("Ten dung de tim")
                designer.filter_catalog()
                self.assertFalse(designer.catalog_items["name"].isHidden())
                self.assertEqual(designer.layout_data, stored)
                self.assertEqual(designer.selected_field(), sample)
                designer.scope.setCurrentIndex(designer.scope.findData("personal"))
                designer.change_scope()
                self.assertEqual(designer.layout_data.scope, "personal")
                designer.scope.setCurrentIndex(designer.scope.findData("shared"))
                designer.change_scope()
                self.assertEqual(designer.layout_data, stored)
                designer.repository.delete(stored.form_id)
                self.assertNotIn(stored.form_id, FormRepository(root).library.layouts)
            finally:
                designer.deleteLater()
                window.field_sync.stop()
                window.executor.shutdown()
                window.deleteLater()
                app.processEvents()

    def test_preflight_rechecks_templates_bound_to_an_edited_alias(self):
        from unittest.mock import Mock

        from PySide6.QtWidgets import QApplication, QInputDialog

        from src.ui_pyside.export_dialog import BatchPreflightDialog

        app = QApplication.instance() or QApplication([])
        fields = registry()
        values = {"Họ tên": "Tên cũ"}
        changed = Mock()
        window = SimpleNamespace(field_catalog=fields, edits={}, _snapshot=lambda: ("Hồ sơ thử", dict(values)),
                                 _field_changed=changed)
        reports = {}
        for template, expression in (("A.docx", "{{Họ và tên}}"),
                                     ("B.docx", "{{Họ tên | upper}}"),
                                     ("C.docx", "{{record2.Họ và tên}}")):
            doc = Document()
            doc.add_paragraph(expression)
            reports[template] = inspect_document(doc)
        dialog = SimpleNamespace(window=window, reports=reports, _profiles=lambda: ("sample", {}),
                                 assignments={"C.docx": {"record2": "sample"}}, recheck=Mock())
        with patch.object(QInputDialog, "getMultiLineText", return_value=("Tên mới", True)):
            BatchPreflightDialog._edit_field(dialog, "A.docx", "Họ và tên")
        changed.assert_called_once_with("Họ tên", "Tên mới")
        dialog.recheck.assert_called_once_with(["A.docx", "B.docx", "C.docx"], cancellable=False)
        app.processEvents()

    def test_design_undo_preview_and_actual_input(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtTest import QTest
        from PySide6.QtWidgets import QApplication, QPlainTextEdit

        from src.ui_pyside.form_designer import FormDesigner
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        with TemporaryDirectory() as folder:
            root = Path(folder)
            with patch("src.services.storage_service.DATA_FILE", root / "data.json"):
                window = MainWindow(QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat))
            window.field_catalog = window.store.field_registry = registry()
            designer = FormDesigner(window)
            try:
                designer.show()
                app.processEvents()
                designer.search.setText("Ho ten")
                designer.filter_catalog()
                self.assertFalse(designer.catalog_items["name"].isHidden())
                self.assertTrue(designer.catalog_items["birth"].isHidden())
                personal, address = designer.layout_data.groups
                designer.select(personal.group_id, "cccd")
                designer.change_field("required", True)
                designer.change_field("read_only", True)
                designer.replace_field(replace(designer.selected_field(), rule="digits", parameters=("12",)))
                properties = designer.field_properties()
                properties.trial.setText("12345678901")
                self.assertIn("Thiếu 1 chữ số", properties.trial_result.text())
                properties.deleteLater()
                designer.place_field("cccd", address.group_id, "address")
                self.assertEqual(designer.selection, (address.group_id, "cccd"))
                designer.history.undo()
                self.assertEqual(designer.selection, (personal.group_id, "cccd"))
                designer.history.redo()
                designer.select(address.group_id, "address")
                designer.change_field("widget", "multiline")
                designer.change_field("pinned", True)
                designer.change_field("label", "Địa chỉ liên hệ")
                designer.preview_button.click()
                app.processEvents()
                self.assertTrue(designer.findChildren(QPlainTextEdit))
                self.assertEqual(window.draft_values, {})
                window.draft_values = {"CCCD": "012345678901", "Họ tên": "Nguyễn Văn A", "Ngày sinh": ""}
                designer.activate.setChecked(True)
                self.assertTrue(designer.save())
                self.assertEqual(window.edits["CCCD"].text(), "012345678901")
                self.assertEqual(window.edits["Họ tên"].text(), "Nguyễn Văn A")
                self.assertEqual(window.edits["Ngày sinh"].text(), "")
                date_entry = window.edits["Ngày sinh"]
                self.assertIsNone(getattr(date_entry, "form_picker", None))
                QTest.keyClicks(date_entry, "25012001")
                app.processEvents()
                self.assertEqual(date_entry.text(), "25/01/2001")
                self.assertEqual(window.draft_values["Ngày sinh"], "25/01/2001")
                date_entry.setText("31022001")
                date_entry.editingFinished.emit()
                self.assertEqual(date_entry.text(), "31022001")
                self.assertIsInstance(window.edits["Nơi ở hiện tại"], QPlainTextEdit)
                self.assertEqual(window.field_labels["Nơi ở hiện tại"].text(), "Địa chỉ liên hệ")
                self.assertEqual(window.draft_values["CCCD"], "012345678901")
                self.assertTrue(window.edits["CCCD"].isReadOnly())
                window.edits["CCCD"].setText("12345678901")
                window._flush_validation()
                self.assertFalse(window.edits["CCCD"].isReadOnly())
                self.assertIn("Thiếu 1 chữ số", window.field_feedback["CCCD"].text())
                self.assertNotIn("Không bắt buộc", window.field_feedback["CCCD"].text())
                window.edits["CCCD"].setText("012345678901")
                window.edits["Nơi ở hiện tại"].setPlainText("Tầng 2\nHà Nội")
                window._render_fields()
                self.assertEqual(window.draft_values["Nơi ở hiện tại"], "Tầng 2\nHà Nội")
                self.assertEqual(len(FormRepository(root).library.active), 1)
                designer.preview_button.click()
                doc = Document()
                doc.add_paragraph("{{record1.CCCD}} — {{record2.CCCD}} — {{record2.Ghi chú cũ}}")
                designer.origin, designer.origin_report = "Mẫu.docx", inspect_document(doc)
                designer.load_layout(layout(FormField("cccd"), scope="template", scope_id=designer.origin), False)
                designer.preview_button.click()
                for _ in range(4):
                    app.processEvents()
                self.assertIn(("record1", "person"), designer.group_widgets)
                self.assertIn(("record2", "person"), designer.group_widgets)
                self.assertIn(("record2", "fallback"), designer.group_widgets)
                first, second = (designer.group_widgets[(slot, "person")][0][1].findChild(type(window.edits["CCCD"]))
                                 for slot in ("record1", "record2"))
                first.setText("012345678901")
                second.setText("098765432101")
                self.assertEqual(designer.preview_values[("record1", "cccd")], "012345678901")
                self.assertEqual(designer.preview_values[("record2", "cccd")], "098765432101")
                self.assertEqual(window.edits["CCCD"].text(), "012345678901")
            finally:
                designer.deleteLater()
                window.field_sync.stop()
                window.executor.shutdown()
                window.deleteLater()
                app.processEvents()

    def test_choice_values_on_general_tab_and_in_editor(self):
        from PySide6.QtWidgets import QApplication, QWidget

        from src.ui_pyside.form_field_properties import FieldProperties
        from src.ui_pyside.form_renderer import configure_editor, create_editor

        app = QApplication.instance() or QApplication([])
        parent = QWidget()
        field = FormField("name", widget="choice", choices=("Có | Không",))
        groups = (FormGroup("person", "Cá nhân", fields=(field,)),)
        dialog = FieldProperties(parent, field, registry().by_id["name"], groups, ("person", 0), ())
        self.assertEqual(dialog.draft().choices, ("Có | Không",))
        dialog.controls["choices"].setPlainText("Lựa chọn A\n\nLựa chọn B\nLựa chọn A")
        dialog.accept()
        self.assertEqual(dialog.result_field.choices, ("Lựa chọn A", "Lựa chọn B"))
        entry = create_editor(False, lambda value: None)
        configure_editor(entry, dialog.result_field, registry().by_id["name"])
        entry.form_menu.actions()[1].trigger()
        self.assertEqual(entry.text(), "Lựa chọn B")
        dialog.deleteLater()
        entry.deleteLater()
        parent.deleteLater()
        app.processEvents()
