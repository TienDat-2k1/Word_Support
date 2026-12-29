from io import BytesIO
from base64 import b64decode
from concurrent.futures import Future
from pathlib import Path
from tempfile import TemporaryDirectory
from shutil import copyfile
from unicodedata import normalize
import unittest
import os
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_BREAK, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from src.services.export_service import export_batch
from src.services.multi_record_service import RecordSource
from src.services.task_service import TaskCancelled, TaskContext
from src.services.template_studio_document import Span
from src.services.template_studio_service import (
    Candidate, Edit, Field, WordSearchIndex, analyze, check_template, create_edits, existing_fields, existing_occurrences,
    export_trial, find_candidates, list_template_versions, parse_fields, prepare_template, publish_template,
    partition_word_hits, recovery_snapshot, restore_template, save_template, search_word, word_hit_conflicts,
)


FIELDS = """[Thông tin chung]
- Họ và tên | upper
- Giới tính
- Ngày sinh | longday
- CCCD
- Nơi thường trú
- Nghề nghiệp | default("Chưa xác định")
[record1]
- Họ và tên
[record2]
- Họ và tên
"""


def demo_document(path, *, existing=True):
    doc = Document()
    sec = doc.sections[0]
    sec.header.paragraphs[0].text = "MẪU THỬ NGHIỆM"
    sec.footer.paragraphs[0].text = "Tài liệu minh họa"
    title = doc.add_paragraph("BIÊN BẢN LÀM VIỆC", style="Title")
    title.alignment = 1
    doc.add_paragraph("Thông tin chung", style="Heading 2")
    paragraph = doc.add_paragraph()
    paragraph.add_run("Họ ").bold = True
    paragraph.add_run("tên: ").bold = True
    style = doc.styles.add_style("Vùng nhập", WD_STYLE_TYPE.CHARACTER)
    run = paragraph.add_run("....", style=style)
    run.font.color.rgb = RGBColor(18, 90, 130)
    run.italic = True
    paragraph.add_run("..... ").underline = True
    paragraph.add_run("Giới tính: ________")
    doc.add_paragraph("Sinh ngày .... tháng .... năm ........")
    paragraph = doc.add_paragraph("Số CCCD:")
    paragraph.paragraph_format.tab_stops.add_tab_stop(Inches(3), leader=WD_TAB_LEADER.DOTS)
    paragraph.add_run("\t")
    table = doc.add_table(rows=2, cols=3)
    table.style = "Table Grid"
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Nơi thường trú"
    table.cell(1, 0).text = "Nơi tạm trú"
    table.cell(1, 2).text = "Địa chỉ để trống"
    doc.add_paragraph("Nghề nghiệp: đã xác minh")
    doc.add_paragraph("Mã biểu mẫu: {{Mã mẫu | upper}}" if existing else "Mã biểu mẫu: MINH HỌA")
    doc.add_paragraph("[record1] – Người thứ nhất", style="Heading 2")
    doc.add_paragraph("Họ và tên:     ")
    doc.add_paragraph("[record2] – Người thứ hai", style="Heading 2")
    doc.add_paragraph("Họ và tên:")
    doc.add_paragraph("Nội dung cần giữ nguyên", style="List Number")
    doc.add_page_break()
    doc.add_section()
    doc.save(path)


class TemplateStudioTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.source = self.root / "Gốc.docx"
        self.target = self.root / "Biểu mẫu.docx"

    def _parse(self, text=FIELDS):
        fields, issues = parse_fields(text)
        self.assertFalse(issues)
        return fields

    def _simple(self, *lines):
        doc = Document()
        for line in lines:
            doc.add_paragraph(line)
        doc.save(self.source)
        return analyze(self.source)

    def test_search_spans_preserve_unicode_clusters_and_context(self):
        decomposed = normalize("NFD", "Nguyễn") + "\u1ab0 Văn A"
        snapshot = self._simple(f"🌿 {decomposed} / Nguyễn\tVăn A / 42 + [A]", "ΟΣ / 가", "người khác", "Straße")
        for query, expected in (
            ("NGUYỄN  VĂN A", [decomposed, "Nguyễn\tVăn A"]),
            ("42 + [a]", ["42 + [A]"]),
            ("ΟΣ", ["ΟΣ"]),
            ("σ", ["Σ"]),
            ("STRASSE", ["Straße"]),
            ("ss", ["ß"]),
            ("s", ["S"]),
            ("가", ["가"]),
            ("ᄀ", []),
            ("ᅡ", []),
            ("không có", []),
        ):
            with self.subTest(query=query):
                hits = search_word(snapshot, query)
                self.assertEqual([snapshot.locations[s.paragraph].text[s.start:s.end] for s in hits], expected)

    def test_search_can_cancel_inside_large_paragraph(self):
        snapshot = self._simple("Nguyễn Văn A / " * 2000)
        index = WordSearchIndex(snapshot)
        task = TaskContext()
        with (patch.object(task, "checkpoint", side_effect=(None, None, TaskCancelled())) as checkpoint,
              self.assertRaises(TaskCancelled)):
            index.search("Nguyễn Văn A", task=task)
        self.assertEqual(checkpoint.call_count, 3)
        self.assertEqual(len(index.search("Nguyễn Văn A")), 2000)

    def test_search_clear_does_not_reuse_current_hit_and_manual_caret_takes_focus(self):
        from PySide6.QtCore import QSettings, Qt
        from PySide6.QtGui import QTextCursor
        from PySide6.QtWidgets import QApplication

        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        self._simple("🌿 Nguyễn Văn A / Nguyễn Văn A", "Ghi chú: giữ nguyên")
        app = QApplication.instance() or QApplication([])
        with patch("src.services.storage_service.DATA_FILE", self.root / "records.json"):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            studio = TemplateStudioDialog(window)
            self.assertTrue(studio.load_source(self.source))
            studio.field_input.setPlainText("- Cán bộ")
            studio.analyze_fields()
            studio.word_search.setText("Nguyễn Văn A")
            studio.find_text()
            studio._toggle_hit_list()
            studio._choose_hits("all")
            studio._choose_hits("all")
            self.assertEqual(len(studio.hit_selection), 2)
            studio.manual_button.click()
            self.assertIsNotNone(studio.word_candidate)
            studio._choose_hits("clear")
            studio.manual_button.click()
            self.assertIsNone(studio.word_candidate)
            self.assertIsNone(studio.positions.currentData())
            item = studio.hit_list.item(0)
            item.setCheckState(Qt.CheckState.Checked)
            item.setCheckState(Qt.CheckState.Unchecked)
            studio.manual_button.click()
            self.assertIsNone(studio.word_candidate)
            cursor = QTextCursor(studio.preview.document().findBlockByNumber(1))
            cursor.movePosition(QTextCursor.MoveOperation.EndOfBlock)
            studio.preview.setTextCursor(cursor)
            studio.manual_button.click()
            self.assertEqual(studio.positions.currentData().mode, "manual")
            studio.confirm()
            self.assertEqual(studio.edits()[0].span, Span(1, 19, 19))
            studio.undo()
            self.assertFalse(studio.edits())
            studio.word_search.clear()
            cursor = QTextCursor(studio.preview.document().firstBlock())
            cursor.setPosition(1)
            studio.preview.setTextCursor(cursor)
            studio.choose_manual()
            self.assertIn("Chọn trọn vẹn ký tự", studio.feedback.text())
            self.assertFalse(studio.edits())
            studio.word_search.setText("Nguyễn Văn A")
            studio.find_text(-1)
            self.assertEqual(studio.hit_index, 1)
            studio.manual_button.click()
            studio.confirm()
            self.assertEqual(studio.edits()[0].span, studio.word_hits[1])
            studio.done(0)

    def test_search_ignores_late_worker_results_and_caches_current_document(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication

        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        self._simple("Một A", "Hai B", "Hai B", "Hai B")
        replacement = self.root / "Nguồn khác.docx"
        doc = Document()
        doc.add_paragraph("Tài liệu có Hai B")
        doc.save(replacement)
        app = QApplication.instance() or QApplication([])
        pending = []

        def submit(callback, query, *, task):
            future = Future()
            future.set_running_or_notify_cancel()
            pending.append((future, callback, query, task))
            return future

        with patch("src.services.storage_service.DATA_FILE", self.root / "records.json"):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            studio = TemplateStudioDialog(window)
            self.assertTrue(studio.load_source(self.source))
            before = studio._state()
            with patch.object(window.executor, "submit", side_effect=submit):
                studio.word_search.setText("Một A")
                studio._start_word_search()
                original_index = studio.word_index
                studio.word_search.setText("Hai B")
                studio._start_word_search()
                self.assertIs(studio.word_index, original_index)
                self.assertTrue(pending[0][3].stop_requested)
                pending[0][0].set_result(search_word(studio.snapshot, "Một A"))
                studio._poll_word_search()
                self.assertFalse(studio.word_hits)
                studio.find_text(-1)
                studio.find_text(-1)
                self.assertEqual(len(pending), 2)
                future, callback, query, task = pending[1]
                future.set_result(callback(query, task=task))
                studio._poll_word_search()
                self.assertEqual(studio.hit_index, 1)
                self.assertEqual(studio.preview.textCursor().selectedText(), "Hai B")
                self.assertEqual(studio._state(), before)
                studio.word_search.setText("từ khóa rỗng")
                studio._start_word_search()
                future, callback, query, task = pending[2]
                future.set_result(callback(query, task=task))
                studio._poll_word_search()
                self.assertFalse(studio.word_hits)
                self.assertIn("0 kết quả", studio.hit_count.text())
            self.assertTrue(studio.load_source(replacement))
            self.assertIsNone(studio.word_index)
            self.assertFalse(studio.word_hits)
            studio.word_search.setText("Hai B")
            studio.find_text()
            self.assertEqual(studio.word_hits, (Span(0, 12, 17),))
            self.assertIsNot(studio.word_index, original_index)
            studio.done(0)
            self.assertIsNone(studio.word_index)
            app.processEvents()

    def test_search_batch_preserves_unselected_xml_and_rolls_back_write_failure(self):
        from src.services import template_studio_document

        doc = Document()
        section = doc.sections[0]
        section.header.paragraphs[0].text = "Tiêu đề {{Mẫu | upper}}"
        section.footer.paragraphs[0].text = "Chân trang"
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        original_run = paragraph.add_run("🌿 Nguyễn Văn A — Nguyễn Văn A — Nguyễn Văn A / ")
        original_run.bold = True
        original_run.font.name = "Arial"
        original_run.font.size = Pt(16)
        original_run.font.color.rgb = RGBColor(12, 40, 99)
        paragraph.add_run("Nguyễn ").italic = True
        paragraph.add_run("Văn A, giữ nguyên").underline = True
        table = doc.add_table(rows=1, cols=2)
        cell = table.cell(0, 0).merge(table.cell(0, 1))
        cell.text = "Nguyễn\tVăn A + {{Nguyễn Văn A | upper}}"
        doc.add_page_break()
        doc.add_picture(BytesIO(b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jKScAAAAASUVORK5CYII="
        )))
        doc.add_section()
        doc.save(self.source)
        payload = self.source.read_bytes()
        snapshot = analyze(self.source)
        hits = search_word(snapshot, "Nguyễn Văn A")
        valid, excluded = partition_word_hits(hits, word_hit_conflicts(snapshot, hits))
        self.assertEqual((len(valid), len(excluded)), (5, 1))
        first_group = Candidate((valid[0], valid[2], valid[3]), "Tìm kiếm", mode="search")
        second_group = Candidate((valid[4],), "Tìm kiếm", mode="search")
        edits = (*create_edits(Field("Họ và tên", "record1", "upper"), first_group),
                 *create_edits(Field("X"), second_group))
        writes = []
        write_text = template_studio_document._set_text

        def fail_on_second_write(node, value):
            writes.append(node)
            if len(writes) == 2:
                raise OSError("Lỗi giữa hai nút XML")
            write_text(node, value)

        with (patch.object(template_studio_document, "_set_text", fail_on_second_write),
              self.assertRaisesRegex(OSError, "giữa hai nút")):
            prepare_template(snapshot, edits, ())
        self.assertEqual(self.source.read_bytes(), payload)
        with patch.object(template_studio_document, "_set_text", wraps=write_text) as write:
            prepared = prepare_template(snapshot, edits, ())
        tag = "{{record1.Họ và tên | upper}}"
        combined = f"🌿 {tag} — Nguyễn Văn A — {tag} / "
        writes_to_first_run = [call.args[1] for call in write.call_args_list if call.args[1].startswith("🌿 ")]
        self.assertEqual(writes_to_first_run, [combined])
        actual = Document(BytesIO(prepared.payload))
        before = Document(BytesIO(payload))
        self.assertEqual(actual.paragraphs[0].text, combined + tag + ", giữ nguyên")
        for prior_run, current_run in zip(before.paragraphs[0].runs, actual.paragraphs[0].runs):
            self.assertEqual(prior_run._r.rPr.xml, current_run._r.rPr.xml)
        self.assertEqual(actual.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.RIGHT)
        self.assertEqual(actual.tables[0].cell(0, 0).text, "{{X}} + {{Nguyễn Văn A | upper}}")
        for prior, current in zip(before.paragraphs[1:], actual.paragraphs[1:]):
            self.assertEqual(prior._p.xml, current._p.xml)
        self.assertEqual(set(prepared.report.scoped_fields),
                         {"record1.Họ và tên", "X", "Nguyễn Văn A", "Mẫu"})
        with ZipFile(BytesIO(payload)) as original, ZipFile(BytesIO(prepared.payload)) as mapped:
            self.assertEqual(original.namelist(), mapped.namelist())
            for entry in original.namelist():
                if entry != "word/document.xml":
                    self.assertEqual(original.read(entry), mapped.read(entry), entry)

    def test_parser_unicode_record_duplicate_and_registry(self):
        fields, issues = parse_fields('• Họ và tên | trim | title\n1. Ngày sinh | longday\n'
                                      '[record02]\n- CCCD\n• CCCD\n'
                                      '- Phí | default("chưa | rõ")\n- Số tiền | money("VNĐ")\n'
                                      '- Mã | upper(2)\n- Ngày khác | missing')
        self.assertEqual([field.source for field in fields],
                         ["Họ và tên", "Ngày sinh", "record2.CCCD", "record2.Phí", "record2.Số tiền"])
        self.assertEqual(len(issues), 3)
        self.assertEqual(fields[3].placeholder(), '{{record2.Phí | default("chưa | rõ")}}')
        self.assertTrue(parse_fields("[record0]")[1])

    def test_quality_boundaries_ranges_and_empty_content(self):
        snapshot = self._simple("Họ tên: ........ Giới tính: ....", "Họ và tên: Nội dung đã điền",
                                "Giới tính trong câu văn: ....", "Họ tên: ........", "Nghề nghiệpp: ....",
                                "Nơi tạm trú: ....", "Họ tên:", "Họ tên: ........ Nhãn khác: ABC",
                                "Ngày cấp: ...")
        fields = self._parse("- Họ và tên\n- Giới tính\n- Nghề nghiệp\n- Nơi thường trú\n"
                             "- Ngày cấp CCCD\n[record1]\n- Họ và tên\n[record2]\n- Họ và tên")
        matches = find_candidates(snapshot, fields)
        self.assertEqual([candidate.spans[0].paragraph for candidate in matches[fields[0]]], [0, 3, 6])
        self.assertEqual(len(matches[fields[1]]), 1)
        self.assertEqual(matches[fields[2]][0].confidence, 1)
        self.assertFalse(matches[fields[3]])
        self.assertEqual(matches[fields[4]][0].confidence, 1)
        self.assertTrue(all(candidate.confidence == 1 for candidate in matches[fields[5]]))
        limited = find_candidates(snapshot, fields, ranges={"record1": (0, 1), "record2": (3, 4)})
        self.assertEqual([candidate.spans[0].paragraph for candidate in limited[fields[5]]], [0])
        self.assertEqual([candidate.spans[0].paragraph for candidate in limited[fields[6]]], [3])

    def test_roundtrip_package_style_and_export(self):
        demo_document(self.source)
        original = self.source.read_bytes()
        snapshot = analyze(self.source)
        fields = self._parse()
        matches = find_candidates(snapshot, fields)
        edits = []
        for field in fields:
            if field.name == "Nghề nghiệp":
                self.assertFalse(matches[field])
                continue
            self.assertEqual(len(matches[field]), 1, field)
            edits.extend(create_edits(field, matches[field][0]))
        self.assertEqual(existing_fields(snapshot, ()), {"Mã mẫu"})
        self.assertFalse(check_template(snapshot, edits, ()).errors)
        self.assertFalse(save_template(snapshot, edits, (), self.target).errors)
        self.assertEqual(self.source.read_bytes(), original)
        with ZipFile(BytesIO(original)) as before, ZipFile(self.target) as after:
            self.assertIsNone(after.testzip())
            self.assertEqual(before.namelist(), after.namelist())
            self.assertEqual([name for name in before.namelist() if before.read(name) != after.read(name)],
                             ["word/document.xml"])
        doc = Document(self.target)
        paragraph = doc.paragraphs[2]
        self.assertEqual(paragraph.text, "Họ tên: {{Họ và tên | upper}} Giới tính: {{Giới tính}}")
        self.assertTrue(paragraph.runs[0].bold)
        self.assertEqual(paragraph.runs[2].style.name, "Vùng nhập")
        self.assertTrue(paragraph.runs[2].italic)
        self.assertEqual(paragraph.runs[2].font.color.rgb, RGBColor(18, 90, 130))
        self.assertTrue(paragraph.runs[3].underline)
        self.assertEqual(doc.paragraphs[3].text, "Sinh {{Ngày sinh | longday}}")
        self.assertEqual(doc.paragraphs[4].paragraph_format.tab_stops[0].leader, WD_TAB_LEADER.DOTS)
        self.assertEqual(doc.tables[0].cell(0, 0).text, "Nơi thường trú")
        self.assertEqual(doc.tables[0].cell(0, 2).text, "{{Nơi thường trú}}")
        self.assertEqual(doc.tables[0].cell(1, 1).text, "")
        self.assertEqual(doc.paragraphs[6].text, "Mã biểu mẫu: {{Mã mẫu | upper}}")
        self.assertEqual(len(doc.sections), 2)
        values = {"Họ và tên": "Nguyễn Minh An", "Ngày sinh": "05/03/2001", "Giới tính": "Nam",
                  "CCCD": "000000000001", "Nơi thường trú": "Địa chỉ minh họa", "Mã mẫu": "demo"}
        records = {f"record{index}": RecordSource.snapshot({"profile_id": str(index), "name": name,
                   "values": {"Họ và tên": name}}) for index, name in enumerate(("An thử nghiệm", "Bình thử nghiệm"), 1)}
        with patch("src.services.export_service.tpl_path", return_value=self.target):
            row, = export_batch([self.target.name], values, "Kiểm thử", self.root, {},
                                record_bindings={self.target.name: records})
        self.assertTrue(row.path, row.error)
        text = "\n".join(paragraph.text for paragraph in Document(row.path).paragraphs)
        self.assertIn("NGUYỄN MINH AN", text)
        self.assertIn("Họ và tên: An thử nghiệm", text)
        self.assertIn("Họ và tên: Bình thử nghiệm", text)

    def test_protected_markers_image_hyperlink_and_header_footer(self):
        doc = Document()
        paragraph = doc.add_paragraph("Họ tên: ")
        paragraph.add_run("...")
        paragraph._p.append(OxmlElement("w:bookmarkStart"))
        paragraph.add_run("...")
        paragraph = doc.add_paragraph("Họ tên: ...")
        paragraph._p.append(OxmlElement("w:hyperlink"))
        paragraph = doc.add_paragraph()
        node = OxmlElement("w:fldChar")
        node.set(qn("w:fldCharType"), "begin")
        paragraph.add_run()._r.append(node)
        doc.add_paragraph("Họ tên: ...")
        paragraph = doc.add_paragraph()
        node = OxmlElement("w:fldChar")
        node.set(qn("w:fldCharType"), "end")
        paragraph.add_run()._r.append(node)
        image = Path(__file__).resolve().parents[1] / "src" / "ui_pyside" / "app_icon.png"
        doc.add_picture(str(image), width=Inches(0.2))
        doc.sections[0].header.paragraphs[0].text = "Họ tên: ...."
        doc.sections[0].footer.paragraphs[0].text = "Họ tên: ...."
        doc.save(self.source)
        snapshot = analyze(self.source)
        field, = self._parse("- Họ và tên")
        candidates = find_candidates(snapshot, (field,))[field]
        self.assertEqual([candidate.spans[0].paragraph for candidate in candidates], [6, 7])
        self.assertTrue(snapshot.warnings)
        edits = [edit for candidate in candidates for edit in create_edits(field, candidate)]
        save_template(snapshot, edits, (), self.target)
        with ZipFile(self.source) as before, ZipFile(self.target) as after:
            self.assertEqual({name for name in before.namelist() if before.read(name) != after.read(name)},
                             {"word/header1.xml", "word/footer1.xml"})

    def test_record_mapping_preserves_word_breaks_and_disambiguates_groups(self):
        doc = Document()
        paragraph = doc.add_paragraph("Người thứ nhất\nHọ và tên: ")
        paragraph.add_run("Mẫu ").bold = True
        paragraph.add_run("An").italic = True
        paragraph.add_run()._r.append(OxmlElement("w:cr"))
        paragraph.add_run("CCCD: 000000000001").add_break(WD_BREAK.PAGE)
        paragraph.add_run("Người thứ hai\nHọ và tên: Mẫu An\nNgày sinh: 02/02/2002")
        doc.add_paragraph("Người thứ ba")
        doc.add_paragraph("Họ và tên: ....")
        doc.add_paragraph("Thông tin chung")
        doc.add_paragraph("Họ và tên: ....")
        doc.save(self.source)
        snapshot = analyze(self.source)
        fields = self._parse("[record1]\nHọ và tên\nCCCD\n[record2]\nHọ và tên\nNgày sinh | longday\n"
                             "[record3]\nHọ và tên\n[Thông tin chung]\nHọ và tên")
        candidates = find_candidates(snapshot, fields)
        spans = [candidates[field][0].spans[0] for field in fields]
        self.assertEqual([len(candidates[field]) for field in fields], [1] * len(fields))
        self.assertEqual([span.paragraph for span in spans], [0, 0, 0, 0, 2, 4])
        self.assertEqual([(snapshot.locations[span.paragraph].text[span.start:span.end]) for span in spans],
                         ["Mẫu An", "000000000001", "Mẫu An", "02/02/2002", "....", "...."])
        self.assertEqual(search_word(snapshot, "Mẫu An"), (spans[0], spans[2]))
        self.assertFalse(word_hit_conflicts(snapshot, (spans[0], spans[2])))
        crossing, = search_word(snapshot, "Mẫu An CCCD")
        self.assertIn("dấu ngắt", word_hit_conflicts(snapshot, (crossing,))[crossing])
        with self.assertRaisesRegex(ValueError, "không còn khớp"):
            snapshot.locations[0].check(0, len(snapshot.locations[0].text) + 1)

        edits = tuple(edit for field in fields for edit in create_edits(field, candidates[field][0]))
        save_template(snapshot, edits, (), self.target)
        saved = Document(self.target).paragraphs[0]
        self.assertTrue(saved.runs[1].bold)
        self.assertEqual(saved.runs[1].text, "{{record1.Họ và tên}}")
        self.assertTrue(saved.runs[2].italic)
        self.assertEqual([item.get(qn("w:type")) for item in saved._p.iter(qn("w:br"))],
                         [None, "page", None, None])
        self.assertEqual(len(list(saved._p.iter(qn("w:cr")))), 1)
        self.assertIn("{{record2.Ngày sinh | longday}}", saved.text)
        ambiguous = self._simple("Họ và tên: ....")
        suggestions = find_candidates(ambiguous, fields)
        self.assertEqual([suggestions[field][0].confidence for field in (fields[0], fields[2], fields[4], fields[5])],
                         [1, 1, 1, 1])
        old = self._simple("{{Thiếu dấu\n{{record2.Họ và tên}}")
        intact, = (item for item in existing_occurrences(old, ()).values() if item.raw == "{{record2.Họ và tên}}")
        self.assertTrue(intact.editable)
        self.assertFalse(intact.message)

    def test_manual_existing_and_split_date(self):
        snapshot = self._simple("Sinh ngày .... tháng .... năm ........", "ABC {{Tên | lower}}")
        field, = self._parse("- Ngày sinh")
        candidate, = find_candidates(snapshot, (field,))[field]
        edits = create_edits(field, candidate, split_date=True)
        edits += create_edits(Field("Tên", formatter="upper"),
                              Candidate((Span(1, 4, 19),), "Tên", mode="existing"))
        save_template(snapshot, edits, (), self.target)
        document = Document(self.target)
        self.assertEqual(document.paragraphs[0].text,
                         "Sinh ngày {{Ngày sinh | day}} tháng {{Ngày sinh | month}} năm {{Ngày sinh | year}}")
        self.assertEqual(document.paragraphs[1].text, "ABC {{Tên | upper}}")

    def test_inline_filled_values_roles_and_system_date_are_reviewable(self):
        snapshot = self._simple(
            "Hồi .... giờ .... ngày .... tháng .... năm 2026 tại cơ quan.",
            "Ông: Người Thử A – điều tra viên;",
            "Bà: Người Thử B (sinh năm; 1995; nơi thường trú: Đường A; nơi ở hiện tại: Đường B; "
            "số CCCD: 000000000001) – người thứ hai.",
        )
        fields = self._parse("day, month, year\n- Điều tra viên\n- Họ và tên\n- Ngày sinh\n"
                             "- Nơi thường trú\n- Nơi ở hiện tại\n- CCCD")
        matches = find_candidates(snapshot, fields)
        expected = ("....", "....", "2026", "Người Thử A", "Người Thử B", "1995",
                    "Đường A", "Đường B", "000000000001")
        self.assertEqual(len(fields), len(expected))
        for field, text in zip(fields, expected):
            candidate, = matches[field]
            self.assertEqual(candidate.confidence, 1)
            span, = candidate.spans
            self.assertEqual(snapshot.locations[span.paragraph].text[span.start:span.end], text)
        year, = matches[fields[5]]
        self.assertEqual(create_edits(fields[5], year)[0].value, "{{Ngày sinh | year}}")
        cccd, = matches[fields[-1]]
        self.assertEqual(create_edits(fields[-1], cccd)[0].value, "{{CCCD}}")
        match, = search_word(snapshot, "noi   thuong tru")
        self.assertEqual(snapshot.locations[match.paragraph].text[match.start:match.end], "nơi thường trú")

        bounded = self._simple("Họ tên: ...; Ghi chú khác: giữ lại.")
        field, = self._parse("Họ và tên")
        candidate, = find_candidates(bounded, (field,))[field]
        self.assertEqual(bounded.locations[0].text[candidate.spans[0].start:candidate.spans[0].end], "...")

    def test_qt_updates_valid_fields_and_preserves_confirmed_mapping_on_reload(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        self._simple("Họ tên: ...", "🌿 Nơi thường trú: ...", "Nơi thường trú: ...")
        app = QApplication.instance() or QApplication([])
        with patch("src.services.storage_service.DATA_FILE", self.root / "records.json"):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            dialog = TemplateStudioDialog(window)
            self.assertTrue(dialog.load_source(self.source))
            dialog.field_input.setPlainText("- Họ và tên")
            dialog.analyze_fields()
            dialog.confirm()
            self.assertIn("{{Họ và tên}}", dialog.preview.toPlainText())
            dialog.search.setText("noi thuong tru")
            self.assertIsNone(dialog.selected_field())
            dialog.field_input.setPlainText("- Nơi thường trú\n- Họ và tên\n- Lỗi | no_such_formatter")
            dialog.analyze_fields()
            self.assertEqual(len(dialog.issues), 1)
            self.assertEqual(dialog.selected_field().name, "Nơi thường trú")
            self.assertIn("{{Họ và tên}}", dialog.preview.toPlainText())
            dialog.field_input.setPlainText("- Nơi thường trú\n- Họ và tên | upper\nmonth, year")
            dialog.analyze_fields(reload=True)
            self.assertFalse(dialog.issues)
            self.assertEqual(dialog.results.count(), 4)
            self.assertEqual(dialog.selected_field().name, "Nơi thường trú")
            dialog.word_search.setText("NOI THUONG TRU")
            dialog.find_text()
            self.assertEqual(dialog.preview.textCursor().selectedText(), "Nơi thường trú")
            self.assertEqual(dialog.preview.textCursor().blockNumber(), 1)
            dialog.find_text()
            self.assertEqual(dialog.preview.textCursor().blockNumber(), 2)
            dialog.find_text(-1)
            self.assertEqual(dialog.preview.textCursor().blockNumber(), 1)
            dialog.search.clear()
            dialog.results.setCurrentRow(1)
            self.assertEqual(dialog.formatter.currentText(), "upper")
            dialog.confirm()
            self.assertIn("{{Họ và tên | upper}}", [edit.value for edit in dialog.edits()])
            dialog.undo()
            self.assertIn("{{Họ và tên}}", [edit.value for edit in dialog.edits()])
            app.processEvents()

    def test_record_fields_create_edit_and_export_with_shared_word_coordinates(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        doc = Document()
        doc.add_paragraph("Cán bộ: ....")
        paragraph = doc.add_paragraph("Người thứ nhất\nHọ và tên: ")
        paragraph.add_run("Mẫu ").bold = True
        paragraph.add_run("Một").italic = True
        paragraph.add_run("\nCCCD: 000000000001\nNgười thứ hai\nHọ và tên: Mẫu Hai\nNgày sinh: 02/02/2002")
        doc.add_table(rows=1, cols=1).cell(0, 0).text = "Mẫu Hai / Mẫu Hai\n000000000002 / 000000000002"
        doc.save(self.source)
        before = self.source.read_bytes()
        app = QApplication.instance() or QApplication([])
        with (patch("src.services.storage_service.DATA_FILE", self.root / "records.json"),
              patch("src.services.template_service.TEMPLATE_DIR", self.root),
              patch("src.ui_pyside.template_studio.tpl_path", return_value=self.target),
              patch("src.ui_pyside.template_studio.BACKUP_DIR", self.root / "backups"),
              patch("src.ui_pyside.template_studio._group", return_value=""),
              patch.object(QInputDialog, "getText", return_value=(self.target.stem, True)),
              patch.object(TemplateStudioDialog, "_ask", return_value=True),
              patch.object(TemplateStudioDialog, "_confirm_update", return_value=True),
              patch.object(QMessageBox, "warning", side_effect=AssertionError("Unexpected warning"))):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            studio = TemplateStudioDialog(window)
            self.assertTrue(studio.load_source(self.source))
            studio.field_input.setPlainText("Cán bộ\n[record1]\nHọ và tên\nCCCD\n"
                                           "[record2]\nHọ và tên\nNgày sinh | longday")
            studio.analyze_fields()
            studio.confirm()
            studio.refresh_fields(("record1", "họ và tên"))
            studio.view_mode.setCurrentIndex(0)
            span, = search_word(studio.snapshot, "Mẫu Một")
            studio.go_to_span(span)
            studio.manual_button.click()
            self.assertEqual(studio.positions.currentData().spans, (span,))
            studio.source.setCurrentText("record2")
            self.assertEqual(studio.tag.text(), "{{record2.Họ và tên}}")
            self.assertEqual(studio.positions.currentData().spans, (span,))
            studio.source.setCurrentText("record1")
            studio.confirm()
            studio.refresh_fields(("record1", "cccd"))
            studio.confirm()
            studio.refresh_fields(("record2", "ngày sinh"))
            studio.confirm()
            studio.refresh_fields(("record2", "họ và tên"))
            studio.word_search.setText("Mẫu Hai")
            studio.find_text()
            studio._choose_hits("all")
            studio.manual_button.click()
            self.assertEqual(studio.confirm_button.text(), "Ánh xạ 3 vị trí")
            studio.confirm()
            self.assertEqual(studio.preview.toPlainText().count("{{record2.Họ và tên}}"), 3)
            studio.undo()
            self.assertNotIn("{{record2.Họ và tên}}", studio.preview.toPlainText())
            studio.redo()
            studio.save()
            self.assertEqual(self.source.read_bytes(), before)
            self.assertEqual(studio.saved_name, self.target.name)

            editor = TemplateStudioDialog(window, self.target.name)
            self.assertTrue(editor.load_source(self.target))
            editor.field_input.setPlainText("[record2]\nCCCD")
            editor.analyze_fields()
            editor.refresh_fields(("record2", "cccd"))
            editor.word_search.setText("000000000002")
            editor.find_text()
            editor._choose_hits("all")
            editor.manual_button.click()
            editor.confirm()
            self.assertEqual(editor.preview.toPlainText().count("{{record2.CCCD}}"), 2)
            editor.undo()
            self.assertNotIn("{{record2.CCCD}}", editor.preview.toPlainText())
            editor.redo()
            editor.save()
            reopened = analyze(self.target)
            self.assertEqual(reopened.report.record_fields, (("record1", ("Họ và tên", "CCCD")),
                                                             ("record2", ("Họ và tên", "Ngày sinh", "CCCD"))))
            output = self.root / "output"
            output.mkdir()
            records = {
                "record1": RecordSource.snapshot({"profile_id": "fixture1", "name": "fixture 1", "values": {
                    "Họ và tên": "An thử", "CCCD": "000000000011"
                }}),
                "record2": RecordSource.snapshot({"profile_id": "fixture2", "name": "fixture 2", "values": {
                    "Họ và tên": "Bình thử", "CCCD": "000000000022", "Ngày sinh": "02/02/2002"
                }}),
            }
            row, = export_batch([self.target.name], {"Cán bộ": "Cán bộ thử"}, "Minh họa", output, {},
                                record_bindings={self.target.name: records})
            self.assertTrue(row.path, row.error)
            filled = Document(row.path)
            self.assertEqual(filled.paragraphs[0].text, "Cán bộ: Cán bộ thử")
            self.assertIn("Họ và tên: An thử\nCCCD: 000000000011", filled.paragraphs[1].text)
            self.assertIn("Họ và tên: Bình thử\nNgày sinh: ngày 02 tháng 02 năm 2002", filled.paragraphs[1].text)
            self.assertEqual(filled.tables[0].cell(0, 0).text, "Bình thử / Bình thử\n000000000022 / 000000000022")
            matched_run, = (run for run in filled.paragraphs[1].runs if "An thử" in run.text)
            self.assertTrue(matched_run.bold)
            app.processEvents()

    def test_search_mapping_workflow_create_save_reopen_and_edit(self):
        from PySide6.QtCore import QSettings, Qt
        from PySide6.QtTest import QTest
        from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        doc = Document()
        doc.sections[0].header.paragraphs[0].text = "Tiêu đề giữ nguyên"
        paragraph = doc.add_paragraph("🌿 ")
        paragraph.add_run("Nguyễn ").bold = True
        paragraph.add_run("Văn A")
        paragraph.add_run(" / ")
        paragraph.add_run("Nguyễn Văn A").italic = True
        for _ in range(7):
            doc.add_paragraph("Nguyễn Văn A")
        table = doc.add_table(rows=1, cols=2)
        table.cell(0, 0).merge(table.cell(0, 1)).text = "Nguyễn Văn A"
        doc.add_paragraph("{{Cán bộ}}")
        doc.add_paragraph("Thử thủ công")
        doc.save(self.source)
        original = self.source.read_bytes()
        app = QApplication.instance() or QApplication([])
        with (patch("src.services.storage_service.DATA_FILE", self.root / "records.json"),
              patch("src.ui_pyside.template_studio.tpl_path", return_value=self.target),
              patch("src.ui_pyside.template_studio._group", return_value=""),
              patch("src.ui_pyside.template_studio.BACKUP_DIR", self.root / "Backups"),
              patch.object(QInputDialog, "getText", return_value=(self.target.stem, True)),
              patch.object(TemplateStudioDialog, "_ask", return_value=True),
              patch.object(TemplateStudioDialog, "_confirm_update", return_value=True),
              patch.object(QMessageBox, "warning", side_effect=AssertionError("Unexpected warning"))):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            studio = TemplateStudioDialog(window)
            self.assertTrue(studio.load_source(self.source))
            studio.word_search.setText("NGUYỄN VĂN A")
            for _ in range(50):
                if studio.word_hits:
                    break
                QTest.qWait(40)
            self.assertEqual(len(studio.word_hits), 10)
            studio._choose_hits("all")
            studio.manual_button.click()
            studio.field_input.setPlainText("- Cán bộ\n- Ghi chú")
            studio.analyze_fields()
            self.assertEqual(studio.confirm_button.text(), "Ánh xạ 10 vị trí")
            self.assertFalse(studio.edits())
            studio.confirm_button.click()
            self.assertEqual(len(studio.edits()), 10)
            self.assertEqual(len(studio.history), 1)
            self.assertEqual(studio.preview.toPlainText().count("{{Cán bộ}}"), 11)
            studio.undo()
            self.assertFalse(studio.edits())
            self.assertEqual(studio.preview.toPlainText().count("Nguyễn Văn A"), 10)
            studio.redo()
            self.assertEqual(len(studio.edits()), 10)

            # Từ khóa mới loại vùng đang chờ và checkbox chỉ chọn đúng năm kết quả.
            studio.undo()
            studio._toggle_hit_list()
            for number in (0, 2, 4, 6, 9):
                studio.hit_list.item(number).setCheckState(Qt.CheckState.Checked)
            studio.manual_button.click()
            self.assertEqual(studio.confirm_button.text(), "Ánh xạ 5 vị trí")
            studio.word_search.setText("Thử thủ công")
            self.assertIsNone(studio.word_candidate)
            self.assertFalse(studio.hit_selection)
            studio.word_search.setText("nguyen van a")
            studio.find_text()
            studio._toggle_hit_list()
            for number in (0, 2, 4, 6, 9):
                studio.hit_list.item(number).setCheckState(Qt.CheckState.Checked)
            studio.manual_button.click()
            studio.confirm_button.click()
            self.assertEqual(len(studio.edits()), 5)
            self.assertEqual({edit.value for edit in studio.edits()}, {"{{Cán bộ}}"})
            self.assertFalse(studio.redo_history)

            studio.results.setCurrentRow(1)
            studio.word_search.setText("Thử thủ công")
            studio.find_text()
            studio.manual_button.click()
            self.assertEqual(studio.confirm_button.text(), "Ánh xạ 1 vị trí")
            studio.confirm_button.click()
            self.assertEqual(studio.edits()[-1].value, "{{Ghi chú}}")
            both_groups = studio.edits()
            studio.undo()
            self.assertEqual(studio.edits(), both_groups[:-1])
            studio.undo()
            self.assertFalse(studio.edits())
            studio.redo()
            self.assertEqual(studio.edits(), both_groups[:-1])
            studio.redo()
            self.assertEqual(studio.edits(), both_groups)
            studio.save()
            self.assertEqual(studio.saved_name, self.target.name)
            self.assertEqual(self.source.read_bytes(), original)
            saved = Document(self.target)
            self.assertEqual(saved.paragraphs[0].text, "🌿 {{Cán bộ}} / Nguyễn Văn A")
            self.assertTrue(saved.paragraphs[0].runs[1].bold)
            self.assertTrue(saved.paragraphs[0].runs[-1].italic)
            self.assertEqual(saved.tables[0].cell(0, 1).text, "{{Cán bộ}}")
            self.assertEqual(saved.sections[0].header.paragraphs[0].text, "Tiêu đề giữ nguyên")
            studio.reject()

            editor = TemplateStudioDialog(window, self.target.name)
            self.assertTrue(editor.load_source(self.target))
            editor.field_input.setPlainText("- Cán bộ")
            editor.analyze_fields()
            editor.results.setCurrentRow(editor.results.count() - 1)
            editor.word_search.setText("Nguyễn Văn A")
            editor.find_text()
            editor._choose_hits("all")
            editor.manual_button.click()
            editor.confirm_button.click()
            self.assertEqual(len(editor.edits()), 5)
            editor._report()
            exported = self.root / "Kết quả.docx"
            export_trial(editor.prepared, {"Cán bộ": "Trần Văn B", "Ghi chú": "Đã kiểm tra"},
                         exported, ((), {}, False))
            filled = Document(exported)
            self.assertEqual(filled.paragraphs[0].text, "🌿 Trần Văn B / Trần Văn B")
            self.assertEqual(filled.tables[0].cell(0, 0).text, "Trần Văn B")
            self.assertEqual(filled.paragraphs[-1].text, "Đã kiểm tra")
            editor.undo()
            self.assertFalse(editor.edits())
            editor.redo()
            self.assertEqual(len(editor.edits()), 5)
            self.assertIn("Nguyễn Văn A", Document(self.target).paragraphs[0].text)
            editor.save()
            self.assertEqual(editor.saved_name, self.target.name)
            self.assertEqual(Document(self.target).paragraphs[0].text, "🌿 {{Cán bộ}} / {{Cán bộ}}")
            editor.reject()
            app.processEvents()

    def test_search_mapping_conflicts_and_atomic_failure(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication, QMessageBox
        from src.services.template_studio_document import _WordParagraph
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        self._simple("AAAAA / AAA", "{{AAA}}", "AAA")
        original = self.source.read_bytes()
        app = QApplication.instance() or QApplication([])
        with (patch("src.services.storage_service.DATA_FILE", self.root / "records.json"),
              patch.object(QMessageBox, "warning") as warning,
              patch("src.ui_pyside.template_studio.show_report", return_value=False) as review):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            studio = TemplateStudioDialog(window)
            self.assertTrue(studio.load_source(self.source))
            studio.field_input.setPlainText("- Cán bộ")
            studio.analyze_fields()
            studio.word_search.setText("aaa")
            studio.find_text()
            studio._choose_hits("all")
            studio.manual_button.click()
            self.assertEqual(len(studio.word_hits), 6)
            self.assertEqual(len(studio.hit_selection), 3)
            self.assertEqual(len(studio.hit_excluded), 3)
            studio.confirm_button.click()
            self.assertFalse(studio.edits())
            summary = review.call_args.args[2]
            self.assertIn("chồng lên một kết quả", summary)
            self.assertIn("chồng lên thẻ {{AAA}}", summary)
            review.return_value = True
            replace = _WordParagraph.replace
            attempts = []

            def fail_second(paragraph, span, value):
                attempts.append(span)
                if len(attempts) == 2:
                    raise ValueError("Lỗi ghi giữa nhóm")
                replace(paragraph, span, value)

            before = studio._state()
            preview = studio.preview.toPlainText()
            with patch.object(_WordParagraph, "replace", fail_second):
                studio.confirm_button.click()
            self.assertEqual(len(attempts), 2)
            warning.assert_called_once()
            self.assertEqual(studio._state(), before)
            self.assertEqual(studio.preview.toPlainText(), preview)
            self.assertFalse(studio.history)
            self.assertEqual(self.source.read_bytes(), original)
            studio.confirm_button.click()
            self.assertEqual(studio.preview.toPlainText().count("{{Cán bộ}}"), 3)
            self.assertIn("{{AAA}}", studio.preview.toPlainText())
            studio.undo()
            studio._choose_hits("all")
            studio.manual_button.click()
            self._simple("Tệp thay đổi sau tìm kiếm")
            studio.confirm_button.click()
            self.assertFalse(studio.edits())
            self.assertIsNone(studio.word_candidate)
            self.assertIn("đã thay đổi", studio.feedback.text())
            studio.done(0)
            app.processEvents()

    def test_bulk_mapping_scopes_identical_hits_and_owns_the_actual_record(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        self._simple("Người thứ nhất", *["Mẫu trùng"] * 5, "Người thứ hai", *["Mẫu trùng"] * 5)
        app = QApplication.instance() or QApplication([])
        with (patch("src.services.storage_service.DATA_FILE", self.root / "records.json"),
              patch.object(TemplateStudioDialog, "_ask", return_value=True),
              patch("src.ui_pyside.template_studio.show_report", return_value=True)):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            studio = TemplateStudioDialog(window)
            self.assertTrue(studio.load_source(self.source))
            studio.field_input.setPlainText("[record1]\nHọ và tên\n[record2]\nHọ và tên")
            studio.analyze_fields()
            studio.word_search.setText("Mẫu trùng")
            studio.find_text()
            self.assertEqual(len(studio.word_hits), 10)
            studio._choose_hits("all")
            studio.manual_button.click()
            self.assertEqual(studio.confirm_button.text(), "Ánh xạ 5 vị trí")
            studio.source.setCurrentText("record2")
            studio.confirm()
            self.assertEqual(studio.confirmed[0].owner, ("record2", "họ và tên"))
            self.assertEqual(tuple(edit.span.paragraph for edit in studio.edits()), (7, 8, 9, 10, 11))
            self.assertEqual(studio._unresolved(studio._report()), ["record1.Họ và tên"])

            studio.refresh_fields(("record1", "họ và tên"))
            studio._choose_hits("all")
            studio.manual_button.click()
            studio.confirm()
            self.assertEqual(tuple(edit.span.paragraph for edit in studio.edits()[5:]), (1, 2, 3, 4, 5))
            studio.undo()
            self.assertEqual(len(studio.edits()), 5)
            studio.undo()
            self.assertFalse(studio.edits())
            studio.redo()
            studio.redo()
            studio.analyze_fields()
            self.assertEqual(studio.preview.toPlainText().count("{{record1.Họ và tên}}"), 5)
            self.assertEqual(studio.preview.toPlainText().count("{{record2.Họ và tên}}"), 5)

            studio.refresh_fields(("record1", "họ và tên"))
            studio.source.setCurrentText("record2")
            studio.confirm()
            studio.undo()
            self.assertEqual(studio.preview.toPlainText().count("{{record1.Họ và tên}}"), 5)
            studio.field_input.setPlainText("[record2]\nHọ và tên")
            studio.analyze_fields()
            studio.redo()
            self.assertEqual(studio.preview.toPlainText().count("{{record2.Họ và tên}}"), 10)

            self._simple("Người thứ nhất", *["Mẫu trùng"] * 10)
            self.assertTrue(studio.load_source(self.source))
            self.assertFalse(studio.edits())
            studio.field_input.setPlainText("[record1]\nHọ và tên")
            studio.analyze_fields()
            studio.word_search.setText("Mẫu trùng")
            studio.find_text()
            studio._choose_hits("all")
            studio.manual_button.click()
            studio.confirm()
            self.assertEqual(studio.preview.toPlainText().count("{{record1.Họ và tên}}"), 10)
            studio.done(0)
            app.processEvents()

    def test_create_mode_trials_a_multi_record_template_before_saving(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication, QDialog, QFileDialog, QLineEdit
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        self._simple("{{Cán bộ}} · {{record1.Họ và tên | upper}} · {{record2.Họ và tên}}")
        output = self.root / "trial.docx"
        before = self.source.read_bytes()
        app = QApplication.instance() or QApplication([])
        with patch("src.services.storage_service.DATA_FILE", self.root / "records.json"):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
        self.addCleanup(window.executor.shutdown)
        studio = TemplateStudioDialog(window)
        self.assertTrue(studio.load_source(self.source))
        execute = QDialog.exec

        def input_data(dialog):
            if dialog.windowTitle() != "Dữ liệu mẫu để xuất thử":
                return execute(dialog)
            for entry, value in zip(dialog.findChildren(QLineEdit), ("Cán bộ thử", "An", "Bình"), strict=True):
                entry.setText(value)
            return QDialog.DialogCode.Accepted

        with (patch.object(QDialog, "exec", input_data),
              patch.object(QFileDialog, "getSaveFileName", return_value=(str(output), "")),
              patch("src.ui_pyside.template_studio.open_path")):
            studio.trial()
        self.assertEqual(Document(output).paragraphs[0].text, "Cán bộ thử · AN · Bình")
        self.assertEqual(self.source.read_bytes(), before)
        studio.done(0)
        app.processEvents()

    def test_record_mapping_preserves_xml_comments(self):
        from lxml.etree import Comment

        doc = Document()
        paragraph = doc.add_paragraph("Họ và tên: Mẫu ")
        paragraph._p.append(Comment("ghi chú XML"))
        paragraph.add_run("thử")
        doc.save(self.source)
        snapshot = analyze(self.source)
        span, = search_word(snapshot, "Mẫu thử")
        self.assertFalse(word_hit_conflicts(snapshot, (span,)))
        candidate = Candidate((span,), "Tìm kiếm", mode="search")
        save_template(snapshot, create_edits(Field("Họ và tên", "record2"), candidate), (), self.target)
        self.assertIn("<!--ghi chú XML-->", Document(self.target).paragraphs[0]._p.xml)

    def test_placeholder_guard_preserves_all_overlap_boundaries(self):
        snapshot = self._simple("A {{record1.CCCD}} B {{record2.CCCD}} C {{Thiếu dấu\n"
                                "D record3.CCCD}} E {{record4.CCCD}}")
        location = snapshot.locations[0]
        for start in range(len(location.text) + 1):
            for end in range(start, len(location.text) + 1):
                if "\n" in location.text[start:end]:
                    continue
                overlapping = next((tag for tag in location.tags if start < tag[1] and tag[0] < end), None)
                for existing in (False, True):
                    exact = overlapping is not None and overlapping[:2] == (start, end)
                    expected = (exact if existing else not overlapping and not set("{}").intersection(
                        location.text[start:end]
                    ))
                    try:
                        location.check(start, end, existing=existing)
                    except ValueError:
                        self.assertFalse(expected, (start, end, existing, overlapping))
                    else:
                        self.assertTrue(expected, (start, end, existing, overlapping))

    def test_qt_catalog_checkboxes_keep_selection_and_add_to_correct_sources(self):
        from PySide6.QtCore import QSettings, Qt
        from PySide6.QtWidgets import QApplication, QDialog
        from src.ui_pyside.template_studio import FieldCatalogDialog, TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        with patch("src.services.storage_service.DATA_FILE", self.root / "records.json"):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            studio = TemplateStudioDialog(window)
            studio.catalog = ["CCCD", "Họ và tên", "Nơi thường trú"]
            studio.field_input.setPlainText("- Họ và tên | upper\n[record2]\n- Trường nhập tay")

            def choose(dialog):
                def row_for(name):
                    return next(row for row in range(dialog.table.rowCount())
                                if dialog.table.item(row, 1).text().split(" · ")[0] == name)

                dialog.sources.setCurrentIndex(dialog.sources.findData(""))
                existing = dialog.table.item(row_for("Họ và tên"), 0)
                self.assertEqual(existing.checkState(), Qt.CheckState.Checked)
                self.assertFalse(existing.flags() & Qt.ItemFlag.ItemIsEnabled)
                dialog._click_name(row_for("CCCD"), 1)
                dialog.search.setText("noi thuong tru")
                self.assertTrue(dialog.table.isRowHidden(row_for("CCCD")))
                self.assertFalse(dialog.table.isRowHidden(row_for("Nơi thường trú")))
                dialog._click_name(row_for("Nơi thường trú"), 1)
                dialog.sources.setCurrentIndex(dialog.sources.findData("record2"))
                dialog.search.clear()
                dialog._click_name(row_for("Họ và tên"), 1)
                self.assertTrue(dialog.apply_button.isEnabled())
                return QDialog.DialogCode.Accepted

            with patch.object(FieldCatalogDialog, "exec", choose):
                studio.add_catalog_field()
            self.assertEqual([(field.source, field.formatter) for field in studio.fields], [
                ("Họ và tên", "upper"), ("record2.Trường nhập tay", ""), ("CCCD", ""),
                ("Nơi thường trú", ""), ("record2.Họ và tên", ""),
            ])
            self.assertFalse(studio.issues)
            before = studio.field_input.toPlainText()
            with patch.object(FieldCatalogDialog, "exec", return_value=QDialog.DialogCode.Rejected):
                studio.add_catalog_field()
            self.assertEqual(studio.field_input.toPlainText(), before)
            app.processEvents()

    def test_invalid_source_collision_cancel_and_overlap_leave_output_unchanged(self):
        snapshot = self._simple("Họ tên: ......")
        field, = self._parse("- Họ và tên")
        candidate, = find_candidates(snapshot, (field,))[field]
        edits = create_edits(field, candidate)
        with self.assertRaisesRegex(ValueError, "cùng một vùng"):
            save_template(snapshot, edits * 2, (), self.target)
        self.assertFalse(self.target.exists())
        task = TaskContext()
        task.request_stop()
        with self.assertRaises(TaskCancelled):
            save_template(snapshot, edits, (), self.target, task=task)
        self.assertFalse(self.target.exists())
        self.target.write_bytes(b"existing")
        with self.assertRaises(ValueError):
            save_template(snapshot, edits, (), self.target)
        self.assertEqual(self.target.read_bytes(), b"existing")
        with self.assertRaises(ValueError):
            save_template(snapshot, edits, (), self.source)
        Document().save(self.source)
        other = self.root / "Tên mới.docx"
        with self.assertRaisesRegex(ValueError, "đã thay đổi"):
            save_template(snapshot, edits, (), other)
        self.assertFalse(other.exists())

    def test_qt_workflow_offline_saves_and_reuses_validation(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtGui import QTextCursor
        from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        self._simple("Họ tên: ....", "🌿 Nghề nghiệp ....")
        app = QApplication.instance() or QApplication([])
        with (patch("src.services.storage_service.DATA_FILE", self.root / "records.json"),
              patch("socket.create_connection", side_effect=AssertionError("Network call")),
              patch("socket.socket.connect", side_effect=AssertionError("Network call"))):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            dialog = TemplateStudioDialog(window)
            self.assertTrue(dialog.load_source(self.source))
            dialog.field_input.setPlainText("- Họ và tên\n- Nghề nghiệp")
            dialog.analyze_fields()
            dialog.confirm()
            self.assertIn("{{Họ và tên}}", dialog.preview.toPlainText())
            dialog.undo()
            self.assertNotIn("{{Họ và tên}}", dialog.preview.toPlainText())
            dialog.confirm()
            dialog.results.setCurrentRow(1)
            dialog.view_mode.setCurrentIndex(0)
            dialog.go_to(1)
            cursor = dialog.preview.textCursor()
            cursor.movePosition(QTextCursor.MoveOperation.EndOfBlock)
            cursor.movePosition(QTextCursor.MoveOperation.Left, QTextCursor.MoveMode.KeepAnchor, 4)
            dialog.preview.setTextCursor(cursor)
            dialog.choose_manual()
            dialog.formatter.setCurrentText('default("Minh họa")')
            dialog.confirm()
            dialog.view_mode.setCurrentIndex(1)
            self.assertIn('{{Nghề nghiệp | default("Minh họa")}}', dialog.preview.toPlainText())
            app.processEvents()
            dialog.validation = ["Họ và tên"], {}, False
            with (patch("src.ui_pyside.template_studio._group", return_value=""),
                  patch.object(QInputDialog, "getText", return_value=(self.target.stem, True)),
                  patch.object(QMessageBox, "warning", side_effect=AssertionError("Unexpected warning")),
                  patch("src.ui_pyside.template_studio.tpl_path", return_value=self.target)):
                dialog.save()
            self.assertEqual(dialog.saved_name, self.target.name)
            required = window.store.template_required_fields
            self.assertEqual(set(required), {self.target.name})
            self.assertEqual(list(window.field_catalog.required_names(
                dict.fromkeys(required[self.target.name]), ("Họ và tên",))), ["Họ và tên"])
            self.assertEqual(Document(self.source).paragraphs[0].text, "Họ tên: ....")
            self.assertEqual(Document(self.target).paragraphs[0].text, "Họ tên: {{Họ và tên}}")

    def test_edit_repair_delete_backup_conflict_and_rollback(self):
        snapshot = self._simple("{{record2.Ngày sinh | longdays}} / {{Ghi chú}}", "Ngày: {{Ngày làm việc")
        original = self.source.read_bytes()
        occurrences = tuple(existing_occurrences(snapshot, ()).values())
        self.assertEqual(occurrences[0].suggestion, "{{record2.Ngày sinh | longday}}")
        issues = snapshot.report.errors
        self.assertEqual((issues[0].start, issues[0].end), (0, len(occurrences[0].raw)))
        edits = (Edit(occurrences[0].span, occurrences[0].suggestion, True),
                 Edit(occurrences[1].span, "", True),
                 Edit(occurrences[2].span, occurrences[2].suggestion, True))
        backup = self.root / "Backups"

        def failed_validation():
            raise OSError("disk full")

        with self.assertRaisesRegex(OSError, "disk full"):
            publish_template(snapshot, edits, (), self.source, backup, failed_validation)
        self.assertEqual(self.source.read_bytes(), original)
        with patch.object(Path, "replace", side_effect=PermissionError("locked")):
            with self.assertRaisesRegex(PermissionError, "locked"):
                publish_template(snapshot, edits, (), self.source, backup)
        self.assertEqual(self.source.read_bytes(), original)
        report = publish_template(snapshot, edits, (), self.source, backup)
        self.assertFalse(report.errors)
        self.assertEqual(report.scoped_fields, ("Ngày làm việc", "record2.Ngày sinh"))
        self.assertEqual(Document(self.source).paragraphs[0].text, "{{record2.Ngày sinh | longday}} / ")
        with ZipFile(BytesIO(original)) as before, ZipFile(self.source) as after:
            for entry in before.namelist():
                if entry != "word/document.xml":
                    self.assertEqual(before.read(entry), after.read(entry), entry)
        self.assertEqual(len(list(backup.glob("*.docx"))), 3)
        self.assertTrue(all(path.read_bytes() == original for path in backup.glob("*.docx")))
        current = self.source.read_bytes()
        with self.assertRaisesRegex(ValueError, "đã thay đổi"):
            publish_template(snapshot, edits, (), self.source, backup)
        publish_template(snapshot, edits, (), self.target, allow_stale_copy=True)
        self.assertEqual(self.source.read_bytes(), current)
        self.assertEqual(Document(self.target).paragraphs[1].text, "Ngày: {{Ngày làm việc}}")

    def test_details_edits_exact_path_and_refreshes_same_dialog(self):
        from PySide6.QtCore import Qt, QSettings
        from PySide6.QtWidgets import QApplication, QMessageBox
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.templates import TemplateDetailsDialog
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        self._simple("{{Họ và tên}} và {{Họ và tên | uppper}}")
        for group in ("A", "B"):
            (self.root / group).mkdir()
            copyfile(self.source, self.root / group / "Mẫu.docx")
        name, sibling = "B/Mẫu.docx", "A/Mẫu.docx"
        with (patch("src.services.storage_service.DATA_FILE", self.root / "records.json"),
              patch("src.services.template_service.TEMPLATE_DIR", self.root),
              patch("src.ui_pyside.template_studio.BACKUP_DIR", self.root / "Backups"),
              patch.object(QMessageBox, "warning", side_effect=AssertionError("Unexpected warning"))):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            window.refresh_templates([name])
            window.store.save_template_validation(name, ["Họ và tên"], {})
            window.draft_values["Họ và tên"] = "Hồ sơ thử"
            old_item = window.template_items[name]
            old_item.parent().setExpanded(False)
            old_sibling_report = window.reports[sibling]
            dialog = TemplateDetailsDialog(window, name)
            dialog.issues.setCurrentRow(0)

            def apply_fix(studio):
                self.assertEqual(studio.template_name, name)
                self.assertEqual(studio.preview.textCursor().selectedText(), "{{Họ và tên | uppper}}")
                self.assertEqual(studio.validation[0], ("Họ và tên",))
                studio.confirm()
                studio.undo()
                self.assertEqual(studio.edits(), ())
                studio.redo()
                studio.save()

            with (patch.object(TemplateStudioDialog, "exec", apply_fix),
                  patch.object(TemplateStudioDialog, "_confirm_update", return_value=True)):
                dialog.edit()
            self.assertFalse(window.reports[name].errors)
            self.assertIs(window.reports[sibling], old_sibling_report)
            self.assertIs(window.template_items[name], old_item)
            self.assertFalse(old_item.parent().isExpanded())
            self.assertEqual(old_item.checkState(0), Qt.CheckState.Checked)
            self.assertEqual(window.edits["Họ và tên"].text(), "Hồ sơ thử")
            self.assertEqual(window.store.template_required_fields[name], ["Họ và tên"])
            self.assertEqual(dialog.issues.count(), 0)
            self.assertEqual(len(window.reports), 3)
            self.assertEqual((self.root / sibling).read_bytes(), self.source.read_bytes())
            app.processEvents()

    def test_replacement_draft_noop_copy_trial_and_restore(self):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        app = QApplication.instance() or QApplication([])
        self._simple("{{record1.Họ và tên}}", "{{Ghi chú}}")
        before = self.source.read_bytes()
        replacement = self.root / "replacement.docx"
        doc = Document()
        doc.add_paragraph("{{record1.Họ và tên}}").runs[0].bold = True
        doc.add_paragraph('{{Nghề nghiệp | default("Chưa rõ")}}')
        doc.add_table(rows=1, cols=2).cell(0, 0).text = "Giữ bảng"
        doc.save(replacement)
        name = self.source.name
        with (patch("src.services.storage_service.DATA_FILE", self.root / "records.json"),
              patch("src.services.template_service.TEMPLATE_DIR", self.root),
              patch("src.ui_pyside.template_studio.BACKUP_DIR", self.root / "backups"),
              patch("src.ui_pyside.template_studio.show_report", return_value=True),
              patch("src.ui_pyside.template_studio._group", return_value=""),
              patch.object(TemplateStudioDialog, "_ask", return_value=True),
              patch.object(QMessageBox, "warning", side_effect=AssertionError("Unexpected warning"))):
            window = MainWindow(QSettings(str(self.root / "settings.ini"), QSettings.Format.IniFormat))
            self.addCleanup(window.executor.shutdown)
            store = window.store
            store.save_template_validation(name, ["record1.Họ và tên"], {})
            original_settings = store.template_settings(name)
            studio = TemplateStudioDialog(window, name)
            studio.template_saved.connect(window._studio_template_saved)
            self.assertTrue(studio.load_source(self.source))
            studio.save()
            self.assertFalse(list_template_versions(studio._version_dir()))
            self.assertEqual(self.source.read_bytes(), before)
            studio.formatter.setCurrentText("upper")
            studio.confirm()
            with patch("src.ui_pyside.template_studio.show_report", return_value=False):
                self.assertFalse(studio.load_source(replacement, replacement=True))
            self.assertEqual(studio.snapshot.source, self.source)
            self.assertTrue(studio.load_source(replacement, replacement=True))
            self.assertIn("{{record1.Họ và tên | upper}}", studio.preview.toPlainText())
            self.assertTrue(studio._unsaved())
            with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Discard):
                studio.reject()
            self.assertEqual(self.source.read_bytes(), before)
            self.assertEqual(store.template_settings(name), original_settings)

            studio = TemplateStudioDialog(window, name)
            studio.template_saved.connect(window._studio_template_saved)
            studio.load_source(self.source)
            studio.load_source(replacement, replacement=True)
            studio.metadata = {"title": "Tên hiển thị", "code": "T-01", "category": "Hồ sơ",
                               "description": "Mô tả", "labels": {"Nghề nghiệp": "Công việc"}}
            studio.results.setCurrentRow(1)
            with patch.object(QInputDialog, "getText", return_value=("Mặc định | thử", True)):
                studio.edit_default()
            studio.confirm()
            self.assertTrue(studio._report().readable)
            trial = self.root / "trial.docx"
            self.assertTrue(export_trial(studio.prepared, {"record1.Họ và tên": "An"}, trial, studio.validation))
            output = Document(trial)
            self.assertEqual([p.text for p in output.paragraphs], ["An", "Mặc định | thử"])
            self.assertTrue(output.paragraphs[0].runs[0].bold)
            self.assertEqual(output.tables[0].cell(0, 0).text, "Giữ bảng")
            with patch.object(QInputDialog, "getText", return_value=(self.target.stem, True)):
                studio.save(as_new=True)
            self.assertEqual(self.source.read_bytes(), before)
            self.assertEqual(store.template_metadata[self.target.name], studio.metadata)
            self.assertEqual(store.template_required_fields[self.target.name], ["record1.Họ và tên"])

            studio = TemplateStudioDialog(window, name)
            studio.template_saved.connect(window._studio_template_saved)
            studio.load_source(self.source)
            studio.load_source(replacement, replacement=True)
            studio.metadata = store.template_metadata[self.target.name].copy()
            studio.keep_open.setChecked(True)
            studio.save()
            version, = list_template_versions(studio._version_dir())
            self.assertEqual(window.template_items[name].text(0), "Tên hiển thị")
            self.assertFalse(studio._unsaved())
            with patch.object(QInputDialog, "getItem", side_effect=lambda *args, **kwargs: (args[3][0], True)):
                studio.restore()
            self.assertEqual(self.source.read_bytes(), before)
            self.assertEqual(store.template_settings(name), original_settings)
            self.assertEqual(window.template_items[name].text(0), name)
            self.assertTrue(version.is_file())
            app.processEvents()

    def test_version_commit_rolls_back_and_recovers_corrupt_docx(self):
        from src.services.storage_service import Store

        original = self._simple("{{Tên}}")
        store = Store(self.root / "records.json")
        name = self.source.name
        store.save_template_validation(name, ["Tên"], {})
        settings = store.template_settings(name)
        backup = self.root / "versions"
        doc = Document()
        doc.add_paragraph("{{Tên | upper}}")
        doc.save(self.target)
        candidate = analyze(self.target)
        prepared = prepare_template(candidate, (), ())
        changed = {**settings, "metadata": {"code": "T-02"}}

        def save_settings():
            store.save_template_settings(name, changed, expected=settings)

        with patch.object(store, "save", side_effect=OSError("disk full")):
            with self.assertRaisesRegex(OSError, "disk full"):
                publish_template(candidate, (), (), self.source, backup, save_settings, original=original,
                                 backup_settings=settings, prepared=prepared)
        self.assertEqual(self.source.read_bytes(), original.payload)
        self.assertEqual(store.template_settings(name), settings)
        self.assertFalse(list_template_versions(backup))
        publish_template(candidate, (), (), self.source, backup, save_settings, original=original,
                         backup_settings=settings, prepared=prepared)
        version, = list_template_versions(backup)
        self.source.write_bytes(b"invalid")
        with self.assertRaises(ValueError):
            analyze(self.source)
        restore_template(recovery_snapshot(self.source), version, backup, changed,
                         lambda restored: store.save_template_settings(name, restored, expected=changed))
        self.assertEqual(store.template_settings(name), settings)
        self.assertEqual(self.source.read_bytes(), original.payload)
        self.assertEqual(len(list(backup.glob("*.damaged"))), 1)

    @unittest.skipUnless(os.name == "nt", "Khóa chia sẻ của Windows")
    def test_update_respects_real_windows_file_lock(self):
        import ctypes
        from ctypes import wintypes

        snapshot = self._simple("{{Trường}}")
        original = self.source.read_bytes()
        occurrence, = existing_occurrences(snapshot, ()).values()
        edits = (Edit(occurrence.span, "{{Trường | upper}}", True),)
        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        create = kernel.CreateFileW
        create.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                           wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
        create.restype = wintypes.HANDLE
        close = kernel.CloseHandle
        close.argtypes = [wintypes.HANDLE]
        handle = create(str(self.source), 0x80000000, 1, None, 3, 0, None)
        self.assertNotEqual(handle, wintypes.HANDLE(-1).value)
        try:
            with self.assertRaises(PermissionError):
                publish_template(snapshot, edits, (), self.source, self.root / "Backups")
            self.assertEqual(self.source.read_bytes(), original)
        finally:
            close(handle)
        publish_template(snapshot, edits, (), self.source, self.root / "Backups")
        self.assertEqual(Document(self.source).paragraphs[0].text, "{{Trường | upper}}")


if __name__ == "__main__":
    unittest.main()
