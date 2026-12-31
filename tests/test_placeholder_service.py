import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch

from docx import Document

from src.services import template_service
from src.services.export_service import check_export, export_batch
from src.services.placeholder_service import PlaceholderError, VariableResolver, parse_expression
from src.services.template_validation_service import check_values, inspect_document
from src.services.word_service import fill_document


class PlaceholderTests(unittest.TestCase):
    def test_calendar_offsets_and_local_date(self):
        resolver = VariableResolver({"Ngày sinh": "29/2/2008", "Ngày tiếp nhận": "2024-01-31"}, date(2024, 1, 31))
        for body, result in (
            ("today+1", "01/02/2024"), ("today +1", "01/02/2024"),
            ("today + 1", "01/02/2024"), (" today + 1 ", "01/02/2024"),
            ("today -1", "30/01/2024"), ("today +2w | iso", "2024-02-14"),
            ("today -1m", "31/12/2023"), ("today +1m", "29/02/2024"),
            ("longday +7d", "ngày 07 tháng 02 năm 2024"), ("today | weekday", "Thứ tư"),
            ("Ngày sinh +18y", "28/02/2026"), ("Ngày tiếp nhận +1m | longday", "ngày 29 tháng 02 năm 2024"),
            ("today | daymonth", "31/01"), ("today | monthyear", "01/2024"),
            ("today | shortyear", "24"), ("today +7d | longday | capitalize", "Ngày 07 tháng 02 năm 2024"),
        ):
            with self.subTest(body=body):
                self.assertEqual(resolver.evaluate(parse_expression(body)), result)
        with self.assertRaisesRegex(ValueError, "phạm vi"):
            resolver.evaluate(parse_expression("today +999999999999y"))

    def test_partial_dates_preserve_precision(self):
        for value, result in (("5/3/2001", "ngày 05 tháng 03 năm 2001"), ("03/2001", "tháng 03 năm 2001"),
                              ("2001", "năm 2001")):
            resolver = VariableResolver({"Ngày sinh": value})
            self.assertEqual(resolver.evaluate(parse_expression("Ngày sinh | longday")), result)
        for value in ("2001", "03/2001", "31/02/2001"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                VariableResolver({"Ngày sinh": value}).evaluate(parse_expression("Ngày sinh +1m | longday"))

    def test_text_chains_and_type_checks(self):
        values = {"Tên": "  nGUYỄN  vĂN  đỨC  ", "Nội dung": "  tôi đã gặp Ưng và gửi cho UBND.\r\n  Ở đó."}
        resolver = VariableResolver(values)
        for body, result in (
            ("Tên | trim | normalize_space | title", "Nguyễn Văn Đức"),
            ("Tên | trim | capitalize each word", "Nguyễn  Văn  Đức"),
            ("Tên | trim | lower", "nguyễn  văn  đức"),
            ("Tên | trim | upper", "NGUYỄN  VĂN  ĐỨC"),
            ("Nội dung | trim | capitalize", "Tôi đã gặp Ưng và gửi cho UBND.\r\n  Ở đó."),
        ):
            self.assertEqual(resolver.evaluate(parse_expression(body)), result)
        for body in ("today +abc", "today +1h", "today +1 +2", "Tên | uppper", "today | longday | year"):
            with self.subTest(body=body), self.assertRaises(PlaceholderError):
                parse_expression(body)
        self.assertEqual(parse_expression("Ngày tiếp nhận +7d", {"Ngày tiếp nhận +7d"}).source, "Ngày tiếp nhận +7d")
        self.assertEqual(parse_expression("Ngày tiếp nhận +7d").source, "Ngày tiếp nhận")

    def test_validator_and_required_fields_use_same_expressions(self):
        doc = Document()
        doc.add_paragraph("<<Họ và tên>> <<Họ và tên | title>> <<Ngày sinh | longday>>")
        doc.add_paragraph("<<Ngày sinh +1y>> <<today +1>> <<longday>> <<Tên | uppper>>")
        report = inspect_document(doc)
        self.assertEqual(report.fields, ("Họ và tên", "Ngày sinh"))
        self.assertEqual((report.errors[0].location, report.errors[0].suggestion),
                         ("Nội dung, đoạn 2", "<<Tên | upper>>"))
        checked = check_values(report, {"Họ và tên": "An", "Ngày sinh": "2001"}, ["Ngày sinh"])
        self.assertIn("Nội dung, đoạn 2", checked.required_issues[0].message)
        empty = check_values(report, {"Họ và tên": "An"})
        self.assertEqual(empty.missing, ("Ngày sinh",))

    def test_given_name_formats_word_output(self):
        expression = parse_expression("Họ và tên | given_name")
        for name, expected in (("Nguyễn Văn An", "An"), ("  Nguyễn  Thị\tÁnh  ", "Ánh"),
                               ("An", "An"), ("   ", "")):
            with self.subTest(name=name):
                self.assertEqual(VariableResolver({"Họ và tên": name}).evaluate(expression), expected)
        doc = Document()
        doc.add_paragraph("Tên <<Họ và tên | given_name>> / <<Họ và tên | given_name | upper>>")
        values = {"Họ và tên": "Nguyễn Văn An"}
        with tempfile.TemporaryDirectory() as temp:
            output = Path(temp) / "output.docx"
            fill_document(doc, values, output)
            self.assertEqual(Document(output).paragraphs[0].text, "Tên An / AN")
        self.assertEqual(values["Họ và tên"], "Nguyễn Văn An")

    def test_batch_freezes_clock_and_rebinds_exact_declared_field(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            templates = root / "templates"
            templates.mkdir()
            output = root / "output"
            output.mkdir()
            names = ("a.docx", "b.docx")
            for name in names:
                doc = Document()
                para = doc.add_paragraph()
                para.add_run("<<longday").bold = True
                para.add_run(" +1>> / <<Mốc -1 | upper>>")
                doc.save(templates / name)
            values = {"Mốc -1": "dữ liệu"}
            with patch.object(template_service, "TEMPLATE_DIR", templates):
                _, cache, _ = template_service.scan_template_reports({})
                checked = check_export(names, values, cache=cache, today=date(2024, 12, 31))
                self.assertTrue(all(report.fields == ("Mốc -1",) and not report.errors for report in checked.values()))
                class Clock(datetime):
                    calls = 0

                    @classmethod
                    def now(cls):
                        cls.calls += 1
                        return cls(2024, 12, 31) if cls.calls == 1 else cls(2025, 1, 1)

                with patch("src.services.placeholder_service.datetime", Clock):
                    results = export_batch(names, values, "Kiểm tra", output, {})
                    self.assertEqual(Clock.calls, 1)
            for result in results:
                self.assertIsNone(result.error)
                paragraph = Document(result.path).paragraphs[0]
                self.assertEqual(paragraph.text, "ngày 01 tháng 01 năm 2025 / DỮ LIỆU")
                self.assertTrue(paragraph.runs[0].bold)
