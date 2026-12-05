import tempfile
import unittest
from errno import ENOSPC
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from src.services import converter_service, template_service
from src.services.export_service import check_export, export_batch
from src.services.template_validation_service import check_values, inspect_template


class WordExportTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.templates = self.root / "Templates"
        self.out = self.root / "output"
        self.templates.mkdir()
        self.out.mkdir()
        patch_dir = patch.object(template_service, "TEMPLATE_DIR", self.templates)
        patch_dir.start()
        self.addCleanup(patch_dir.stop)

    def make_doc(self, name, content):
        doc = Document()
        doc.add_paragraph(content)
        path = self.templates / name
        doc.save(path)
        return path

    def test_required_fields_block_export_even_when_empty_fields_are_approved(self):
        path = self.make_doc("Mẫu.docx", "{{Mã}} {{Ngày sinh|năm}} {{Ghi chú}}")
        rules = {path.name: ["Mã", "Ngày sinh"]}
        values = {"Mã": "  ", "Ngày sinh": "31/02/2000"}
        report = check_export([path.name], values, rules)[path.name]
        self.assertEqual([issue.location for issue in report.required_issues], ["Mã", "Ngày sinh"])
        approved = {path.name: report.missing}
        result, = export_batch([path.name], values, "A", self.out, approved, rules)
        self.assertIsNone(result.path)
        self.assertEqual(list(self.out.iterdir()), [])
        values = {"Mã": "007", "Ngày sinh": "29/02/2000"}
        result, = export_batch([path.name], values, "A", self.out, approved, rules)
        self.assertIsNone(result.error)
        self.assertEqual(Document(result.path).paragraphs[0].text.strip(), "007 2000")

    def test_removed_required_tag_is_detected_at_write_time(self):
        path = self.make_doc("Mẫu.docx", "{{Mã}}")
        rules = {path.name: ["Mã"]}
        values = {"Mã": "007"}
        self.assertFalse(check_export([path.name], values, rules)[path.name].required_issues)
        self.make_doc(path.name, "{{Tên}}")
        result, = export_batch([path.name], values, "A", self.out, {path.name: ("Tên",)}, rules)
        self.assertIn("Thẻ không còn trong mẫu", result.error)
        self.assertIsNone(result.path)

    def test_supported_parts_keep_formatting_and_date_variants(self):
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("{{Họ ").bold = True
        paragraph.add_run("và tên}}")
        link = OxmlElement("w:hyperlink")
        link.set(qn("w:anchor"), "anchor")
        run = OxmlElement("w:r")
        text = OxmlElement("w:t")
        text.text = "{{Liên kết}}"
        run.append(text)
        link.append(run)
        paragraph._p.append(link)
        table = doc.add_table(rows=1, cols=2)
        table.cell(0, 0).merge(table.cell(0, 1)).text = "{{Ngày sinh|day}}/{{Ngày sinh|tháng}}/{{Ngày sinh|year}}"
        doc.sections[0].header.paragraphs[0].text = "{{Tiêu đề}}"
        doc.sections[0].footer.paragraphs[0].text = "{{today|năm}}"
        path = self.templates / "chuẩn.docx"
        doc.save(path)

        report = inspect_template(path)
        self.assertEqual(report.issues, ())
        self.assertEqual(report.fields, ("Họ và tên", "Liên kết", "Ngày sinh", "Tiêu đề"))
        self.assertEqual(report.date_fields, ("Ngày sinh",))
        rows = export_batch([path.name], {"Họ và tên": "Nguyễn A", "Liên kết": "Mở",
                            "Ngày sinh": "29/2/2000", "Tiêu đề": "Hồ sơ"}, "A", self.out, {})
        self.assertIsNone(rows[0].error)
        output = Document(rows[0].path)
        self.assertEqual(output.paragraphs[0].text, "Nguyễn AMở")
        self.assertTrue(output.paragraphs[0].runs[0].bold)
        self.assertEqual(output.paragraphs[0].hyperlinks[0].fragment, "anchor")
        self.assertEqual(output.tables[0].cell(0, 1).text, "29/02/2000")
        self.assertEqual(output.sections[0].header.paragraphs[0].text, "Hồ sơ")
        self.assertRegex(output.sections[0].footer.paragraphs[0].text, r"^\d{4}$")

    def test_invalid_tags_and_dates_have_diagnostics(self):
        path = self.make_doc("sai.docx", "{{Tên|uppercase}} {{|day}} {{{Thừa}}} {{day|ngày}}")
        report = inspect_template(path)
        self.assertTrue(report.readable)
        messages = " ".join(issue.message for issue in report.errors)
        for detail in ("không hợp lệ", "thiếu tên", "ngoặc", "{{today|ngay}}"):
            self.assertIn(detail, messages)
        self.assertEqual(report.errors[0].location, "Nội dung, đoạn 1")
        date_template = self.make_doc("ngày.docx", "{{Ngày sinh|d}}")
        invalid = check_values(inspect_template(date_template), {"Ngày sinh": "29/2/2001"})
        self.assertEqual(invalid.errors[0].location, "Ngày sinh")

    def test_placeholder_crosses_word_pagination_marker(self):
        doc = Document()
        paragraph = doc.add_paragraph("Đương sự: ")
        paragraph.add_run("{{Họ ").bold = True
        continuation = paragraph.add_run("và tên}}")
        continuation._r.find(qn("w:t")).addprevious(OxmlElement("w:lastRenderedPageBreak"))
        path = self.templates / "Mẫu.docx"
        doc.save(path)

        report = inspect_template(path)
        self.assertEqual(report.issues, ())
        self.assertEqual(report.fields, ("Họ và tên",))
        result, = export_batch([path.name], {"Họ và tên": "Nguyễn Ánh"}, "A", self.out, {})
        self.assertIsNone(result.error)
        output = Document(result.path).paragraphs[0]
        self.assertEqual(output.text, "Đương sự: Nguyễn Ánh")
        self.assertTrue(output.runs[1].bold)
        self.assertIsNotNone(output.runs[2]._r.find(qn("w:lastRenderedPageBreak")))

    def test_detects_unhandled_control_comment_and_interrupted_tag(self):
        doc = Document()
        paragraph = doc.add_paragraph("{{Tên")
        paragraph.runs[0].add_break()
        paragraph.add_run(" hồ sơ}}")
        control = OxmlElement("w:sdt")
        content = OxmlElement("w:sdtContent")
        block = OxmlElement("w:p")
        run = OxmlElement("w:r")
        text = OxmlElement("w:t")
        text.text = "{{Trong khối}}"
        run.append(text)
        block.append(run)
        content.append(block)
        control.append(content)
        doc.element.body.insert(0, control)
        doc.add_comment(paragraph.runs[0], text="{{Trong bình luận}}")
        path = self.templates / "đặc biệt.docx"
        doc.save(path)
        report = inspect_template(path)
        self.assertTrue(report.readable)
        self.assertTrue(any("bị ngắt" in issue.message for issue in report.errors))
        self.assertTrue(any("chưa hỗ trợ" in issue.message for issue in report.errors))
        self.assertTrue(any(issue.location == "Bình luận" for issue in report.errors))

    def test_recheck_at_write_rejects_new_missing_fields_until_accepted(self):
        path = self.make_doc("mẫu.docx", "{{Tên}}")
        preview = check_export([path.name], {"Tên": "A"})
        self.assertEqual(preview[path.name].missing, ())
        self.make_doc(path.name, "{{Tên}} {{CCCD}}")
        errors = export_batch([path.name], {"Tên": "A"}, "A", self.out, {path.name: ()})
        self.assertIn("CCCD", errors[0].error)
        self.assertEqual(errors[0].missing, ("CCCD",))
        self.assertEqual(list(self.out.iterdir()), [])
        allowed = export_batch([path.name], {"Tên": "A"}, "A", self.out, {path.name: ("CCCD",)})
        self.assertEqual(allowed[0].missing, ("CCCD",))
        self.assertEqual(Document(allowed[0].path).paragraphs[0].text, "A ")

    def test_preflight_reuses_matching_catalog_and_rechecks_replaced_template(self):
        path = self.make_doc("mẫu.docx", "{{Tên}}")
        _, cache, _ = template_service.scan_template_reports({})
        with patch("src.services.template_validation_service.inspect_template", wraps=inspect_template) as scan:
            report = check_export([path.name], {}, cache=cache)[path.name]
            self.assertEqual(report.missing, ("Tên",))
            scan.assert_not_called()
            changed = self.make_doc("thay-the.docx", "{{Mã hồ sơ}}")
            changed.replace(path)
            report = check_export([path.name], {}, cache=cache)[path.name]
            self.assertEqual(report.missing, ("Mã hồ sơ",))
            scan.assert_called_once_with(path)

    def test_partial_batch_can_retry_failed_template_without_touching_success(self):
        good = self.make_doc("tốt.docx", "{{Tên}}")
        corrupt = self.templates / "lỗi.docx"
        corrupt.write_bytes(b"bad zip")
        existing = self.out / "tốt - A.docx"
        existing.write_bytes(b"existing output")
        rows = export_batch([good.name, corrupt.name], {"Tên": "A"}, "A", self.out, {})
        self.assertEqual([row.name for row in rows], [good.name, corrupt.name])
        self.assertIsNotNone(rows[0].path)
        self.assertIsNotNone(rows[1].error)
        success = Path(rows[0].path)
        before = success.read_bytes()
        self.make_doc(corrupt.name, "{{Tên}}")
        retry = export_batch([row.name for row in rows if row.error], {"Tên": "A"}, "A", self.out, {})
        self.assertEqual([row.name for row in retry], [corrupt.name])
        self.assertIsNone(retry[0].error)
        self.assertEqual(success.read_bytes(), before)
        self.assertEqual(existing.read_bytes(), b"existing output")
        self.assertEqual(len(list(self.out.iterdir())), 3)

    def test_export_logs_exclude_record_template_and_exception_details(self):
        path = self.make_doc("Mẫu riêng.docx", "{{Nội dung}}")
        with (
            patch("src.services.export_service.fill_document", side_effect=OSError("Đường dẫn riêng")),
            self.assertLogs("src.services.export_service", level="INFO") as logs,
        ):
            result, = export_batch([path.name], {"Nội dung": "Giá trị riêng"}, "Tên riêng", self.out, {})
        self.assertIsNotNone(result.error)
        self.assertNotIn("riêng", "\n".join(logs.output))

    def test_export_distinguishes_unreadable_template_from_output_write_error(self):
        missing, = export_batch(["Thiếu.docx"], {}, "Hồ sơ", self.out, {})
        self.assertIn("Không đọc được mẫu", missing.error)
        path = self.make_doc("Có mẫu.docx", "{{Tên}}")
        with patch("src.services.export_service.fill_document", side_effect=OSError(ENOSPC, "Chi tiết")):
            failure, = export_batch([path.name], {"Tên": "A"}, "Hồ sơ", self.out, {})
        self.assertIn("không đủ dung lượng", failure.error)
        self.assertEqual(list(self.out.iterdir()), [])

    def test_plain_template_warns_and_still_exports(self):
        path = self.make_doc("tĩnh.docx", "Văn bản cố định")
        report = inspect_template(path)
        self.assertFalse(report.errors)
        self.assertIn("chưa có thẻ", report.issues[0].message)
        rows = export_batch([path.name], {}, "A", self.out, {})
        self.assertEqual(Document(rows[0].path).paragraphs[0].text, "Văn bản cố định")

    def test_invalid_libreoffice_output_falls_back_and_forced_engine_reports_failure(self):
        source = self.root / "source.doc"
        source.write_bytes(b"fixture")
        stage = self.root / "stage"
        stage.mkdir()

        def convert(command, **options):
            if command[0] == "soffice":
                self.assertIn("--headless", command)
                self.assertTrue(command[1].startswith("-env:UserInstallation=file:"))
                (stage / "source.docx").write_bytes(b"invalid")
            else:
                self.assertEqual(Path(options["env"]["DOC_SRC"]), source)
                doc = Document()
                doc.add_paragraph("{{Tên}}")
                doc.save(options["env"]["DOC_DST"])

        with (
            patch.object(converter_service, "_find_soffice", return_value="soffice"),
            patch.object(converter_service.tempfile, "mkdtemp", return_value=str(stage)),
            patch.object(converter_service.sys, "platform", "win32"),
            patch.object(converter_service.subprocess, "run", side_effect=convert) as run,
        ):
            path = converter_service.convert_doc_to_docx(source)
            self.assertEqual(inspect_template(path).fields, ("Tên",))
            self.assertEqual(run.call_count, 2)
            with self.assertRaisesRegex(RuntimeError, "LibreOffice"):
                converter_service.convert_doc_to_docx(source, engine="libreoffice")
            self.assertEqual(run.call_count, 3)
            self.assertFalse(stage.exists())

    def test_forced_libreoffice_returns_valid_output_without_calling_word(self):
        source = self.root / "sample.doc"
        source.write_bytes(b"fixture")
        stage = self.root / "stage"
        stage.mkdir()

        def convert(command, **options):
            self.assertEqual(command[0], "soffice")
            doc = Document()
            doc.add_paragraph("{{Tên}}")
            doc.save(stage / "sample.docx")

        with (
            patch.object(converter_service, "_find_soffice", return_value="soffice"),
            patch.object(converter_service.tempfile, "mkdtemp", return_value=str(stage)),
            patch.object(converter_service.subprocess, "run", side_effect=convert) as run,
        ):
            output = converter_service.convert_doc_to_docx(source, engine="libreoffice")
        self.assertEqual(inspect_template(output).fields, ("Tên",))
        self.assertEqual(run.call_count, 1)
