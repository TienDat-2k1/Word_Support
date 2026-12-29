import subprocess
import sys
import unittest
from io import BytesIO
from pathlib import Path
from struct import pack_into
from tempfile import TemporaryDirectory
from threading import Timer
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document

from src.services import converter_service
from src.services.task_service import TaskCancelled, TaskContext
from src.services.template_studio_document import rewrite_package
from src.services.template_studio_service import analyze, create_edits, find_candidates, parse_fields, save_template
from src.services.word_compound_file import SIGNATURE
from src.services.word_input_service import inspect_input
from src.utils import file_utils


def legacy_doc(*, encrypted=False, stream_name="WordDocument"):
    """Gói CFB tổng hợp có phần đầu FIB dùng đúng cấu trúc DOC."""
    header, directory, word, table, fat = bytearray(512), bytearray(512), bytearray(4096), bytearray(512), bytearray(512)
    header[:8] = SIGNATURE
    pack_into("<5H", header, 24, 0x3E, 3, 0xFFFE, 9, 6)
    end, free = 0xFFFFFFFE, 0xFFFFFFFF
    pack_into("<9I", header, 40, 0, 1, 0, 0, 4096, end, 0, end, 0)
    pack_into("<109I", header, 76, 10, *([free] * 108))
    for index, (name, kind, right, child, start, size) in enumerate((
        ("Root Entry", 5, free, 1, end, 0), (stream_name, 2, 2, free, 1, len(word)),
        ("0Table", 2, free, free, 9, len(table)),
    )):
        offset = index * 128
        label = (name + "\0").encode("utf-16-le")
        directory[offset:offset + len(label)] = label
        pack_into("<HBB3I", directory, offset + 64, len(label), kind, 1, free, right, child)
        pack_into("<IQ", directory, offset + 116, start, size)
    pack_into("<HH", word, 0, 0xA5EC, 0xC1)
    pack_into("<H", word, 10, 0x0100 if encrypted else 0)
    links = [end, *range(2, 9), end, end, 0xFFFFFFFD]
    pack_into("<128I", fat, 0, *links, *([free] * (128 - len(links))))
    return bytes(header + directory + word + table + fat)


class WordInputTests(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        doc = Document()
        doc.add_paragraph("Họ tên: ......")
        doc.add_table(rows=1, cols=2).cell(0, 0).text = "Địa chỉ"
        doc.sections[0].header.paragraphs[0].text = "Mẫu thử"
        doc.add_page_break()
        stream = BytesIO()
        doc.save(stream)
        self.docx = stream.getvalue()

    def _file(self, name, payload):
        path = self.root / name
        path.write_bytes(payload)
        return path

    def _ooxml(self, new_type, *, macros=False):
        with ZipFile(BytesIO(self.docx)) as archive:
            manifest = archive.read("[Content_Types].xml")
        payload = rewrite_package(self.docx, {"[Content_Types].xml": manifest.replace(
            b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            new_type.encode("ascii"),
        )})
        if macros:
            stream = BytesIO(payload)
            with ZipFile(stream, "a") as archive:
                archive.writestr("word/vbaProject.bin", b"fixture")
            payload = stream.getvalue()
        return payload

    def test_docx_mislabeled_doc_uses_native_path_without_converter(self):
        with patch.object(converter_service, "convert_to_docx") as convert:
            native = analyze(self._file("Mẫu.docx", self.docx))
            mislabeled = analyze(self._file("Mẫu.doc", self.docx))
        convert.assert_not_called()
        self.assertEqual(native.locations, mislabeled.locations)
        self.assertIn("mang đuôi DOC", mislabeled.conversion)

    def test_snapshot_read_enforces_size_limit_and_detects_growth_and_truncation(self):
        path = self._file("Mẫu.docx", self.docx)
        size = len(self.docx)
        with patch.object(file_utils, "MAX_OFFICE_BYTES", size):
            self.assertEqual(file_utils.read_office_bytes(path), self.docx)
        with patch.object(file_utils, "MAX_OFFICE_BYTES", size - 1):
            with self.assertRaisesRegex(ValueError, "128 MiB"):
                inspect_input(path)
        for reported_size in (size - 1, size + 1):
            with self.subTest(reported_size=reported_size):
                with patch.object(file_utils.os, "fstat") as stat:
                    stat.return_value.st_size = reported_size
                    with self.assertRaisesRegex(ValueError, "thay đổi kích thước"):
                        file_utils.read_office_bytes(path)

    def test_dotx_rewrites_only_content_manifest_and_can_save(self):
        data = self._ooxml("application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml")
        source = self._file("Mẫu.dotx", data)
        with patch.object(converter_service, "convert_to_docx") as convert:
            snapshot = analyze(source)
        convert.assert_not_called()
        with ZipFile(BytesIO(data)) as before, ZipFile(BytesIO(snapshot.payload)) as after:
            self.assertEqual([name for name in before.namelist() if before.read(name) != after.read(name)],
                             ["[Content_Types].xml"])
        self._save(snapshot)
        self.assertEqual(source.read_bytes(), data)

    def _save(self, snapshot):
        (field,), errors = parse_fields("- Họ và tên | upper")
        self.assertFalse(errors)
        candidate, = find_candidates(snapshot, (field,))[field]
        output = self.root / "saved.docx"
        report = save_template(snapshot, create_edits(field, candidate), (), output)
        self.assertEqual(report.fields, ("Họ và tên",))
        self.assertEqual(Document(output).paragraphs[0].text, "Họ tên: <<Họ và tên | upper>>")
        return output

    def test_doc_and_rtf_use_verified_copy_once_and_discard_intermediate(self):
        for suffix, payload in (("doc", legacy_doc()), ("rtf", b"{\\rtf1\\ansi Fixture}")):
            with self.subTest(suffix=suffix):
                source = self._file("Biên bản." + suffix, payload)
                folders = []

                def convert(_, env, task):
                    copy, result = Path(env["DOC_SRC"]), Path(env["DOC_DST"])
                    self.assertNotEqual(copy, source)
                    self.assertEqual(copy.read_bytes(), payload)
                    folders.append(copy.parent)
                    result.write_bytes(self.docx)

                with (patch.object(converter_service, "_word_installed", return_value=True),
                      patch.object(converter_service, "_run_conversion", side_effect=convert) as runner):
                    snapshot = analyze(source, task=TaskContext())
                    self.assertIs(analyze(source, snapshot), snapshot)
                runner.assert_called_once()
                self.assertFalse(folders[0].exists())
                self.assertEqual(source.read_bytes(), payload)
                self.assertEqual(set(self.root.iterdir()), {source})
                self._save(snapshot).unlink()
                source.unlink()

    def test_docm_requires_consent_and_rejects_macro_left_in_output(self):
        data = self._ooxml("application/vnd.ms-word.document.macroEnabled.main+xml", macros=True)
        source = self._file("macro.docm", data)
        with patch.object(converter_service, "convert_to_docx") as convert:
            with self.assertRaisesRegex(ValueError, "đồng ý"):
                analyze(source)
        convert.assert_not_called()
        unsafe = self._ooxml("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                             macros=True)
        with (patch.object(converter_service, "_word_installed", return_value=True),
              patch.object(converter_service, "_find_soffice", return_value=None),
              patch.object(converter_service, "_run_conversion",
                           side_effect=lambda command, env, task: Path(env["DOC_DST"]).write_bytes(unsafe))):
            with self.assertRaisesRegex(RuntimeError, "VBA"):
                analyze(source, allow_macros=True)
        self.assertEqual(source.read_bytes(), data)

    def test_wrong_suffix_invalid_encrypted_empty_and_pdf(self):
        for name, data, message in (
            ("as-docx.docx", b"{\\rtf1\\ansi Text}", "thực tế là .rtf"),
            ("broken.docx", b"PK\x03\x04", "bị hỏng"),
            ("empty.doc", b"", "rỗng"),
            ("spreadsheet.doc", legacy_doc(stream_name="Workbook"), "không có cấu trúc"),
            ("locked.doc", legacy_doc(encrypted=True), "mật khẩu"),
            ("encrypted.docx", legacy_doc(stream_name="EncryptedPackage"), "mật khẩu"),
            ("as-doc.doc", b"%PDF-1.6\n", "thực tế là PDF"),
            ("input.pdf", b"%PDF-1.6\n", "chuyển PDF"),
            ("input.xls", b"x", "chưa được hỗ trợ"),
        ):
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, message):
                inspect_input(self._file(name, data))

    def test_no_converter_and_cancel_cleanup(self):
        source = self._file("input.doc", legacy_doc())
        with (patch.object(converter_service, "_find_soffice", return_value=None),
              patch.object(converter_service, "_word_installed", return_value=False)):
            with self.assertRaisesRegex(RuntimeError, "Không tìm thấy"):
                analyze(source)
        folders = []

        def cancel(_, env, task):
            folders.append(Path(env["DOC_SRC"]).parent)
            task.request_stop()
            task.checkpoint()

        with (patch.object(converter_service, "_word_installed", return_value=True),
              patch.object(converter_service, "_run_conversion", side_effect=cancel)):
            with self.assertRaises(TaskCancelled):
                analyze(source, task=TaskContext())
        self.assertFalse(folders[0].exists())
        self.assertEqual(source.read_bytes(), legacy_doc())

    def test_subprocess_can_timeout_and_be_cancelled(self):
        command = [sys.executable, "-c", "import time; time.sleep(30)"]
        with patch.object(converter_service, "_TIMEOUT", 0.2):
            with self.assertRaises(subprocess.TimeoutExpired):
                converter_service._run_conversion(command, None, TaskContext())
        task = TaskContext()
        timer = Timer(0.2, task.request_stop)
        timer.start()
        try:
            with self.assertRaises(TaskCancelled):
                converter_service._run_conversion(command, None, task)
        finally:
            timer.cancel()
            timer.join()

    def test_studio_prompts_for_conversion_without_replacing_current_document_on_cancel(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication, QFileDialog
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        source = self._file("native.docx", self.docx)
        legacy = self._file("legacy.doc", legacy_doc())
        app = QApplication.instance() or QApplication([])
        with patch("src.services.storage_service.DATA_FILE", self.root / "records.json"):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            dialog = TemplateStudioDialog(window)
            self.assertTrue(dialog.load_source(source))
            with (patch.object(dialog, "_ask", return_value=False) as ask,
                  patch.object(converter_service, "convert_to_docx") as convert):
                self.assertFalse(dialog.load_source(legacy))
            self.assertIn("sử dụng định dạng DOC", ask.call_args.args[0])
            convert.assert_not_called()
            self.assertEqual(dialog.snapshot.source, source)
            with (patch.object(QFileDialog, "getOpenFileName", return_value=("", "")) as choose,
                  patch.object(converter_service, "available_converters", return_value=False)):
                dialog.open_file()
                self.assertNotIn("*.rtf", choose.call_args.args[-1])
                self.assertIn("*.dotx", choose.call_args.args[-1])
            app.processEvents()
