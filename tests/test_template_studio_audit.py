"""Kiểm thử toàn vẹn của Edit Mode qua tiến trình Windows độc lập."""
import os
import subprocess
import sys
import unittest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from lxml.etree import fromstring, tostring

from src.services.storage_service import Store
from src.services.template_studio_service import Edit, analyze, existing_occurrences, export_trial, prepare_template
from src.services.template_studio_transaction import recover_pending_template
from src.services.task_service import TaskCancelled


_INTERRUPT_SAVE = """
import os
from pathlib import Path
from src.services.storage_service import Store
from src.services.template_service import list_templates
from src.services.template_studio_service import Edit, analyze, existing_occurrences, publish_template
from src.services.template_studio_transaction import TemplateSave

root = Path(os.environ["WORD_SUPPORT_HOME"])
name = "Mẫu.docx"
source = root / "Templates" / name
snapshot = analyze(source)
span, = existing_occurrences(snapshot, ())
store = Store()
before = store.template_settings(name)
after = {"required": ["Mới"], "validation": None, "metadata": {"title": "Mới"}}
phase = os.environ["STUDIO_TEST_PHASE"]
target = source
original = snapshot
versions = root / "Backups" / "Template Studio" / name
if phase == "copy":
    name = "Bản sao.docx"
    target = source.with_name(name)
    before = store.template_settings(name)
    original = versions = None

def interrupt(self):
    if phase == "after":
        self.store.save_template_settings(self.name, self.after, expected=self.before)
    os._exit(37)

begin = TemplateSave.begin
def observe_staging(self, *args):
    begin(self, *args)
    assert list_templates() == [source.name]

TemplateSave.begin = observe_staging
TemplateSave.save = interrupt
publish_template(snapshot, (Edit(span, "{{Mới}}", True),), (), target, versions,
                 original=original, backup_settings=before if original else None,
                 transaction=TemplateSave(store, name, before, after))
"""


class TemplateStudioAuditTests(unittest.TestCase):
    def test_edit_and_trial_keep_word_structure_outside_target_text(self):
        with TemporaryDirectory() as folder:
            source, trial = (Path(folder) / name for name in ("Mẫu.docx", "Kết quả.docx"))
            doc = Document()
            section = doc.sections[0]
            section.left_margin = Inches(1.3)
            section.right_margin = Inches(0.9)
            section.header.paragraphs[0].text = "Đầu trang thử"
            footer = section.footer.paragraphs[0]
            page = OxmlElement("w:fldSimple")
            page.set(qn("w:instr"), "PAGE")
            footer._p.append(page)
            paragraph = doc.add_paragraph(style="List Number")
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            paragraph.paragraph_format.space_after = Pt(11)
            paragraph.paragraph_format.line_spacing = 1.4
            run = paragraph.add_run("{{Tên}}")
            run.font.name = "Times New Roman"
            run.font.size = Pt(13)
            table = doc.add_table(rows=2, cols=2)
            table.cell(0, 0).merge(table.cell(0, 1)).text = "Hàng có ô gộp"
            doc.add_page_break()
            doc.add_section()
            doc.save(source)
            snapshot = analyze(source)
            span, = existing_occurrences(snapshot, ())
            prepared = prepare_template(snapshot, (Edit(span, "{{Tên | upper}}", True),), ())
            self.assertTrue(export_trial(prepared, {"Tên": "Nguyễn An"}, trial, ((), {}, False)))
            with (ZipFile(source) as old, ZipFile(BytesIO(prepared.payload)) as edited, ZipFile(trial) as output):
                part = "word/document.xml"
                self.assertEqual(old.namelist(), edited.namelist())
                for entry in old.namelist():
                    if entry != part:
                        self.assertEqual(old.read(entry), edited.read(entry), entry)
                bodies = []
                for archive, value in ((old, "{{Tên}}"), (edited, "{{Tên | upper}}"), (output, "NGUYỄN AN")):
                    node = fromstring(archive.read(part))
                    run, = (text for text in node.iter(qn("w:t")) if text.text == value)
                    run.text = "THAY ĐỔI DỰ KIẾN"
                    bodies.append(tostring(node, method="c14n"))
                self.assertEqual(bodies[0], bodies[1])
                self.assertEqual(bodies[0], bodies[2])
                self.assertEqual(old.read("word/footer1.xml"), output.read("word/footer1.xml"))

    def test_restart_recovers_process_interrupted_during_save(self):
        for phase in ("before", "after", "copy", "external"):
            with self.subTest(phase=phase), TemporaryDirectory() as folder:
                root = Path(folder)
                templates = root / "Templates"
                templates.mkdir()
                source = templates / "Mẫu.docx"
                document = Document()
                document.add_paragraph("{{Cũ}}")
                document.save(source)
                original = source.read_bytes()
                data = root / "data.json"
                Store(data).save_template_validation(source.name, ["Cũ"], {})
                child = subprocess.run(
                    [sys.executable, "-c", _INTERRUPT_SAVE],
                    env={**os.environ, "WORD_SUPPORT_HOME": folder, "STUDIO_TEST_PHASE": phase},
                    capture_output=True, text=True, encoding="utf-8", timeout=30,
                )
                self.assertEqual(child.returncode, 37, child.stderr)
                self.assertTrue((root / ".template-studio-pending.json").is_file())
                with patch("src.services.template_service.TEMPLATE_DIR", templates):
                    if phase == "external":
                        document.add_paragraph("Đã sửa từ Word")
                        document.save(source)
                        external = source.read_bytes()
                        with self.assertRaisesRegex(ValueError, "Không thể xác định"):
                            recover_pending_template(data, root / "Backups" / "Template Studio")
                        self.assertEqual(source.read_bytes(), external)
                        self.assertTrue((root / ".template-studio-pending.json").is_file())
                        continue
                    self.assertTrue(recover_pending_template(data, root / "Backups" / "Template Studio"))
                    self.assertFalse(recover_pending_template(data, root / "Backups" / "Template Studio"))
                if phase == "after":
                    self.assertEqual(Document(source).paragraphs[0].text, "{{Mới}}")
                    self.assertEqual(Store(data).template_required_fields[source.name], ["Mới"])
                else:
                    self.assertEqual(source.read_bytes(), original)
                    self.assertEqual(Store(data).template_required_fields, {source.name: ["Cũ"]})
                    self.assertFalse((templates / "Bản sao.docx").exists())
                self.assertFalse(list(templates.glob(".word-support-*")))

    def test_search_keeps_unconfirmed_field_controls_and_close_warning(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        with TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "Mẫu.docx"
            doc = Document()
            doc.add_paragraph("{{Tên}}")
            doc.add_paragraph("{{Địa chỉ}}")
            doc.save(source)
            with patch("src.services.storage_service.DATA_FILE", root / "data.json"):
                window = MainWindow(QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat))
                try:
                    studio = TemplateStudioDialog(window, source.name)
                    self.assertTrue(studio.load_source(source))
                    studio.show()
                    app.processEvents()
                    self.assertLessEqual(studio.minimumSizeHint().width(), 960)
                    studio.formatter.setCurrentText("upper")
                    studio.search.setText("dia chi")
                    self.assertTrue(studio._unsaved())
                    self.assertEqual(studio.formatter.currentText(), "")
                    with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Cancel) as confirm:
                        studio.reject()
                        confirm.assert_called_once()
                    studio.search.clear()
                    studio.results.setCurrentRow(0)
                    self.assertEqual(studio.formatter.currentText(), "upper")
                    studio.confirm()
                    self.assertFalse(studio._pending_controls())
                    self.assertEqual(studio.edits()[0].value, "{{Tên | upper}}")
                    def confirm_once(_report):
                        studio.save()
                        return False

                    with patch.object(studio, "_confirm_update", side_effect=confirm_once) as confirm:
                        studio.save()
                        confirm.assert_called_once()
                    self.assertTrue(studio._unsaved())
                    self.assertEqual(Document(source).paragraphs[0].text, "{{Tên}}")

                    copy = root / "Bản sao.docx"

                    def change_source(*_args, **_kwargs):
                        doc.add_paragraph("Sửa bên ngoài sau bước đối chiếu")
                        doc.save(source)
                        return copy.stem, True

                    with (patch("src.ui_pyside.template_studio._group", return_value=""),
                          patch("src.ui_pyside.template_studio.tpl_path", return_value=copy),
                          patch.object(QInputDialog, "getText", side_effect=change_source),
                          patch.object(QMessageBox, "warning") as warning):
                        studio.save(as_new=True)
                        warning.assert_called_once()
                    self.assertFalse(copy.exists())
                    self.assertTrue(studio._unsaved())
                    studio.deleteLater()
                finally:
                    window.executor.shutdown()
            app.processEvents()

    def test_word_copy_tracks_replacement_and_cancelled_load_does_not_begin_recovery(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        with TemporaryDirectory() as folder:
            root = Path(folder)
            original, replacement = root / "Mẫu.docx", root / "Nguồn mới.docx"
            for path, content in ((original, "{{Tên}}"), (replacement, "{{Địa chỉ}}")):
                doc = Document()
                doc.add_paragraph(content)
                doc.save(path)
            with patch("src.services.storage_service.DATA_FILE", root / "data.json"):
                window = MainWindow(QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat))
                try:
                    studio = TemplateStudioDialog(window, original.name)
                    with (patch.object(window, "_run_task", side_effect=TaskCancelled) as task,
                          patch("src.ui_pyside.template_studio.list_template_versions", return_value=[root / "old.zip"])):
                        self.assertFalse(studio.load_source(original))
                        task.assert_called_once()
                    self.assertIsNone(studio.snapshot)
                    self.assertTrue(studio.load_source(original))
                    with (patch("src.ui_pyside.template_studio.open_path") as open_in_word,
                          patch("src.ui_pyside.template_studio.show_report", side_effect=[False, True])):
                        studio.open_word_copy()
                        old_copy = open_in_word.call_args.args[0]
                        self.assertFalse(studio.load_source(replacement, replacement=True))
                        self.assertTrue(old_copy.exists())
                        self.assertTrue(studio.load_source(replacement, replacement=True))
                        studio.open_word_copy()
                        new_copy = open_in_word.call_args.args[0]
                        self.assertNotEqual(new_copy, old_copy)
                        self.assertEqual(new_copy.read_bytes(), replacement.read_bytes())
                    studio.accept()
                    studio.deleteLater()
                finally:
                    window.executor.shutdown()
            app.processEvents()
