import unittest

from docx import Document

from src.services.field_catalog_service import parse_catalog
from src.services.placeholder_service import scan_tags
from src.services.template_studio_service import parse_fields
from src.services.template_validation_service import inspect_document
from src.services.word_service import fill_document


class PlaceholderSyntaxTests(unittest.TestCase):
    def test_syntax_diagnostics_and_studio_output(self):
        self.assertEqual(list(scan_tags("2 < 3 và 4 > 3; <góc> {chú thích}")), [])
        tags = list(scan_tags('<<Tên | default("<<mặc định>> và {{cũ}}")>><<today +1>>{{CCCD}}'))
        self.assertEqual([tag[3] for tag in tags], ['Tên | default("<<mặc định>> và {{cũ}}")', "today +1"])
        for raw in ("<<Tên>", "<Tên>>"):
            tag, = scan_tags(raw)
            self.assertEqual(tag[5], "<<Tên>>")
        for raw, message in (
            ("<<Tên", "Thiếu ký hiệu đóng >> tại vị trí 1"),
            ("Tên>>", "Thiếu ký hiệu mở << tại vị trí 4"),
            ("<<>>", "Tên trường không được để trống"),
            ("<<Tên}}", "không tương ứng"),
            ("{{Tên>>", "không tương ứng"),
            ("{{Tên}}", "cũ không còn được hỗ trợ"),
            ("<<Ngoài {{Bên trong}}>>", "lồng nhau"),
            ("<<Tên | unknown>>", "Không tồn tại formatter"),
        ):
            with self.subTest(raw=raw):
                doc = Document()
                doc.add_paragraph(raw)
                issue, = inspect_document(doc).errors
                self.assertIn(message, issue.message)
                self.assertEqual((issue.start, issue.end), (0, len(raw)))
        doc = Document()
        doc.add_paragraph("<<Tên")
        doc.add_paragraph(">>")
        self.assertEqual(len(inspect_document(doc).errors), 2)
        fields, issues = parse_fields("<<Họ và tên | upper>>\n<<record2.Ngày sinh | longday>>")
        self.assertFalse(issues)
        self.assertEqual([field.placeholder() for field in fields],
                         ["<<Họ và tên | upper>>", "<<record2.Ngày sinh | longday>>"])
        self.assertTrue(parse_fields("{{CCCD}}")[1])

    def test_legacy_placeholder_blocks_catalog_and_word_export(self):
        doc = Document()
        doc.add_paragraph("{{CCCD}}")
        self.assertFalse(parse_catalog(doc).valid)
        plans = []
        report = inspect_document(doc, plans=plans)
        self.assertFalse(plans)
        self.assertFalse(report.fields)
        with self.assertRaisesRegex(ValueError, "cũ không còn được hỗ trợ"):
            fill_document(doc, {"CCCD": "001234567890"}, None)
