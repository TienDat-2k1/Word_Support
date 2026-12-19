import json
import tempfile
import unittest
from base64 import b64decode
from datetime import datetime
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

from docx import Document

from src.services import template_service
from src.services.backup_service import create_backup, preview_backup, restore_backup
from src.services.data_validation import REQUIRED, check_rule, compile_rule, conflicting_templates
from src.services.export_service import check_export, export_batch
from src.services.placeholder_service import PlaceholderError, VariableResolver, parse_expression
from src.services.storage_service import Store
from src.services.template_validation_service import check_values, inspect_document
from src.services.validation_session import ValidationSession


class NewFormatterTests(unittest.TestCase):
    def evaluate(self, body, value, **extras):
        values = {"Trường": value, **extras}
        return VariableResolver(values, datetime(2026, 12, 19, 8, 30)).evaluate(parse_expression(body, values))

    def test_number_money_and_words_share_exact_decimal(self):
        cases = (
            ("number", "-1500000", "-1.500.000"),
            ("number", "1250,5", "1.250,5"),
            ("number", "123456789012345678901234567890,0007", "123.456.789.012.345.678.901.234.567.890,0007"),
            ("number(2)", "1250,5", "1.250,50"),
            ("number(2)", "-0,005", "-0,01"),
            ("number(0)", "1,4", "1"),
            ("money", "1000", "1.000 đồng"),
            ('money("VNĐ")', "1250,5", "1.250,5 VNĐ"),
            ('money("đ")', "0", "0 đ"),
            ("moneytext", "0", "Không đồng"),
            ("moneytext", "5", "Năm đồng"),
            ("moneytext", "15", "Mười lăm đồng"),
            ("moneytext", "21", "Hai mươi mốt đồng"),
            ("moneytext", "24", "Hai mươi tư đồng"),
            ("moneytext", "105", "Một trăm lẻ năm đồng"),
            ("moneytext", "1.000.000", "Một triệu đồng"),
            ("moneytext", "33068831", "Ba mươi ba triệu không trăm sáu mươi tám nghìn tám trăm ba mươi mốt đồng"),
            ("moneytext | lower", "-1000000001,05", "âm một tỷ không trăm lẻ một phẩy không năm đồng"),
            ("moneytext | upper", "21", "HAI MƯƠI MỐT ĐỒNG"),
            ("moneytext | capitalize", "21", "Hai mươi mốt đồng"),
        )
        for formatter, value, expected in cases:
            with self.subTest(formatter=formatter, value=value):
                self.assertEqual(self.evaluate(f"Trường | {formatter}", value), expected)
        for value in ("NaN", "1e3", "1.25,4", "10,2,3", "6 USD", "١٢"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                self.evaluate("Trường | number", value)
        with self.assertRaisesRegex(ValueError, "36 chữ số"):
            self.evaluate("Trường | moneytext", "9" * 37)
        with self.assertRaises(PlaceholderError):
            parse_expression("CCCD | number")
        with self.assertRaises(PlaceholderError):
            parse_expression("mobile_phone | number")

    def test_age_uses_partial_leap_reference_and_local_clock_rules(self):
        self.assertEqual(self.evaluate("Trường | age", "19/12/2008"), "18")
        self.assertEqual(self.evaluate("Trường | age", "20/12/2008"), "17")
        self.assertEqual(self.evaluate('Trường | age("28/02/2026")', "29/02/2008"), "18")
        self.assertEqual(self.evaluate('Trường | age("27/02/2026")', "29/02/2008"), "17")
        self.assertEqual(self.evaluate('Trường | age("28/02/2024")', "29/02/2008"), "15")
        self.assertEqual(self.evaluate('Trường | age(@"Ngày xảy ra")', "29/02/2008",
                                       **{"Ngày xảy ra": "01/03/2026"}), "18")
        self.assertEqual(self.evaluate("longtime", ""), "08 giờ 30 phút")
        self.assertEqual(self.evaluate("Trường | longtime", "8:30:40"), "08 giờ 30 phút")
        for birth in ("2008", "02/2008", "20/12/2026", "31/02/2008"):
            with self.subTest(birth=birth), self.assertRaises(ValueError):
                self.evaluate("Trường | age", birth)
        with self.assertRaises(PlaceholderError):
            parse_expression('Trường | age("2026")')
        doc = Document()
        doc.add_paragraph('{{Ngày sinh | age(@"Ngày xảy ra") | default("Không rõ")}}')
        check = check_values(inspect_document(doc), {"Ngày sinh": "29/02/2008"})
        self.assertEqual(check.missing, ("Ngày xảy ra",))
        self.assertEqual(check.value_issues[0].location, "Ngày xảy ra")
        empty = check_values(inspect_document(doc), {})
        self.assertEqual(empty.fields, ("Ngày sinh", "Ngày xảy ra"))
        self.assertEqual(empty.missing, ())
        self.assertFalse(empty.errors)

    def test_default_preserves_falsy_data_and_quoted_literals(self):
        for value, expected in ((None, "Không rõ"), ("", "Không rõ"), (" \t", "Không rõ"), (0, "0"), (False, "False")):
            self.assertEqual(self.evaluate('Trường | default("Không rõ")', value), expected)
        spec = 'Trường | longday | default("Chưa rõ | {x}")'
        self.assertEqual(self.evaluate(spec, ""), "Chưa rõ | {x}")
        with self.assertRaises(ValueError):
            self.evaluate(spec, "31/02/2026")
        doc = Document()
        doc.add_paragraph(' ( "{{Tên}}" ) {{Trường | default("Chưa rõ | {{x}}")}}')
        report = inspect_document(doc)
        self.assertEqual(report.fields, ("Tên", "Trường"))
        self.assertFalse(report.errors)
        result = check_values(report, {}, {"Trường": REQUIRED})
        self.assertEqual(result.missing, ("Tên",))
        self.assertEqual(result.required_issues[0].location, "Trường")
        for body in ('Trường | default', 'Trường | default("a", "b")', 'Trường | upper("a")', "Trường | number(-1)",
                     'Trường | age(@"" )', 'Trường | age(@"today")', "Trường | money | number"):
            with self.subTest(body=body), self.assertRaises(PlaceholderError):
                parse_expression(body)


class ValidationTests(unittest.TestCase):
    def test_conditions_validate_original_data_and_display_counts(self):
        rule = compile_rule("digits", ("12",))
        accepted = "079201001234"
        self.assertEqual(check_rule(rule, accepted), "")
        self.assertIn("Thiếu 1", check_rule(rule, accepted[:-1]))
        self.assertIn("Thừa 1", check_rule(rule, accepted + "0"))
        for value in (" " + accepted, accepted[:-1] + "Đ", "０７９２０１００１２３４"):
            self.assertIn("ASCII", check_rule(rule, value))
        self.assertEqual(check_rule(compile_rule("length", ("1",)), "o\u031b\u0309"), "")
        accepted_rules = [
            ("min_length", ("2",), "Đỗ"), ("max_length", ("4",), "Đỗ"), ("length_range", ("2", "4"), "Đỗ"),
            ("letters", (), "Đặng Thu"), ("date", (), "29/02/2024"), ("time", (), "07:15"),
            ("number", (), "1.234,56"), ("integer", (), "-12,00"), ("min_value", ("1,5",), "2"),
            ("max_value", ("7",), "6,99"), ("value_range", ("1,5", "2,5"), "2"), ("email", (), "x.y+z@example.com"),
        ]
        for name, parameters, value in accepted_rules:
            with self.subTest(name=name):
                self.assertEqual(check_rule(compile_rule(name, parameters), value), "")
        for name, value in (("date", "29/02/2025"), ("time", "24:00"), ("email", "a..b@example.com"), ("integer", "1,5")):
            self.assertTrue(check_rule(compile_rule(name), value))
        self.assertTrue(check_rule(compile_rule("letters"), "\u0309"))
        self.assertTrue(check_rule(compile_rule("email"), "a" * 65 + "@example.com"))
        for name, parameters in (("length", ("0",)), ("min_value", ("",)), ("value_range", ("2", "1")),
                                 ("length_range", ("12", "10")), ("digits", ("abc",))):
            with self.assertRaises(ValueError):
                compile_rule(name, parameters)

    def test_conflict_and_dependent_field_update(self):
        doc = Document()
        doc.add_paragraph('{{CCCD}} {{Ngày sinh | age(@"Ngày xảy ra")}}')
        report = inspect_document(doc)
        self.assertEqual(report.fields, ("CCCD", "Ngày sinh", "Ngày xảy ra"))
        rules = {"a": {"CCCD": compile_rule("digits", ("12",))}, "b": {"CCCD": compile_rule("digits", ("9",))}}
        values = {"CCCD": "000000000012", "Ngày sinh": "29/02/2008", "Ngày xảy ra": "31/02/2026"}
        session = ValidationSession({"a": report, "b": report}, ("a", "b"), rules, values, ())
        self.assertIn("Xung đột quy tắc (a, b)", session.feedback("CCCD", values["CCCD"])[0])
        self.assertIn("ngày không hợp lệ", session.feedback("Ngày xảy ra", values["Ngày xảy ra"])[0])
        self.assertIn("Ngày xảy ra", session.update({"Ngày xảy ra"}, {**values, "Ngày xảy ra": "01/03/2026"}))
        self.assertFalse(session.feedback("Ngày xảy ra", "01/03/2026")[1])
        self.assertEqual(conflicting_templates([("a", compile_rule("integer")),
                                                ("b", compile_rule("value_range", ("1,1", "1,9")))]), ("a", "b"))
        self.assertEqual(conflicting_templates([("a", compile_rule("date")),
                                                ("b", compile_rule("max_length", ("7",)))]), ("a", "b"))

    def test_configuration_survives_disable_move_backup_and_failed_save(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            path = root / "data.json"
            names = ("Nhóm A/Mẫu.docx", "Nhóm B/Mẫu.docx")
            payload = {"records": [{"name": "Nháp", "values": {"CCCD": "0001"}}],
                       "template_required_fields": {names[0]: ["CCCD"]}}
            path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
            store = Store(path)
            self.assertEqual(store.active_validation(), {names[0]: {"CCCD": REQUIRED}})
            config = {"CCCD": {"kind": "digits", "parameters": ["12"]}}
            store.save_template_validation(names[0], (), config)
            self.assertEqual(Store(path).active_validation(), {})
            self.assertEqual(Store(path).validation_for(names[0]), config)
            store.save_template_validation(names[0], ["CCCD"], config)
            store.rename_template_references(names[0], names[1])
            with patch.object(store, "save", side_effect=OSError("locked")):
                with self.assertRaises(OSError):
                    store.save_template_validation(names[1], (), {})
            self.assertEqual(store.active_validation(), {names[1]: {"CCCD": compile_rule("digits", ("12",))}})
            self.assertEqual(Store(path).records, payload["records"])
            backup = create_backup(root, root / "copy.wsbackup")
            restored = restore_backup(backup, root / "restored", preview_backup(backup))
            self.assertEqual(Store(restored / "data.json").validation_for(names[1]), config)

    def test_word_batch_validates_at_preview_and_write_without_changing_templates(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            templates, output = root / "Templates", root / "Output"
            templates.mkdir()
            output.mkdir()
            files = ("A.docx", "B.docx")
            picture = b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aC9sAAAAASUVORK5CYII=")
            for name in files:
                doc = Document()
                doc.sections[0].header.paragraphs[0].text = '{{CCCD | default("Chưa xác định")}}'
                paragraph = doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
                paragraph.add_run("{{Số tiền | money").bold = True
                paragraph.add_run("text}}")
                doc.sections[0].footer.paragraphs[0].text = '{{Ngày sinh | age(@"Ngày xảy ra")}}'
                doc.add_picture(BytesIO(picture))
                doc.save(templates / name)
            source = (templates / files[0]).read_bytes()
            values = {"CCCD": "079201001234", "Số tiền": "105", "Ngày sinh": "29/02/2008", "Ngày xảy ra": "28/02/2026"}
            rules = {files[0]: {"CCCD": compile_rule("digits", ("12",))},
                     files[1]: {"CCCD": compile_rule("digits", ("9",))}}
            with patch.object(template_service, "TEMPLATE_DIR", templates):
                reports = check_export(files, values, rules)
                self.assertFalse(reports[files[0]].required_issues)
                self.assertTrue(reports[files[1]].required_issues)
                rows = export_batch(files, values, "Hồ sơ", output, {}, rules)
            self.assertIsNone(rows[0].error)
            self.assertIsNone(rows[1].path)
            result = Document(rows[0].path)
            self.assertEqual(result.sections[0].header.paragraphs[0].text, values["CCCD"])
            self.assertEqual(result.sections[0].footer.paragraphs[0].text, "18")
            self.assertEqual(result.tables[0].cell(0, 0).text, "Một trăm lẻ năm đồng")
            self.assertTrue(result.tables[0].cell(0, 0).paragraphs[0].runs[0].bold)
            self.assertEqual([part.blob for part in result.part.package.image_parts], [picture])
            self.assertEqual((templates / files[0]).read_bytes(), source)
