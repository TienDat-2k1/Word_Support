import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook

from src.services import backup_service, export_service, import_service, template_import_service, template_service
from src.services.task_service import Progress, TaskCancelled, TaskContext
from src.services.template_validation_service import inspect_template


class StopOnProgress(TaskContext):
    def report(self, completed, total, message):
        super().report(completed, total, message)
        self.request_stop()


class TaskTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def test_task_reports_latest_progress_and_observes_stop_across_threads(self):
        task = TaskContext()
        self.assertIsNone(task.progress())
        with ThreadPoolExecutor(max_workers=1) as pool:
            pool.submit(task.report, 1, 3, "Mẫu đầu").result(timeout=3)
            self.assertEqual(task.progress(), Progress(1, 3, "Mẫu đầu"))
            task.request_stop()
            with self.assertRaises(TaskCancelled):
                pool.submit(task.checkpoint).result(timeout=3)

    def test_cancel_reading_csv_and_excel_in_mid_read(self):
        csv = self.root / "data.csv"
        csv.write_text("Mã\n001\n002\n", encoding="utf-8")
        sheet = self.root / "data.xlsx"
        book = Workbook()
        book.active.append(["Mã"])
        book.active.append(["001"])
        book.save(sheet)
        book.close()
        for path in (csv, sheet):
            with self.subTest(path=path.suffix):
                task = StopOnProgress()
                with self.assertRaises(TaskCancelled):
                    import_service.read_table(path, task=task)
                self.assertTrue(task.stop_requested)
        self.assertFalse((self.root / "data.json").exists())

    def test_cancel_building_import_preview(self):
        table = import_service.Table(["Mã"], [["0001"], ["0002"]])
        with self.assertRaises(TaskCancelled):
            import_service.build_records(table, ["Mã"], task=StopOnProgress())

    def test_cancel_template_preflight_discards_partial_report(self):
        task = TaskContext()

        def inspect(name):
            task.request_stop()
            return inspect_template(self.root / name)

        with patch.object(export_service, "inspect_named_template", side_effect=inspect) as check:
            with self.assertRaises(TaskCancelled):
                export_service.check_export(["a.docx", "b.docx"], {}, task=task)
        check.assert_called_once_with("a.docx")

    def test_stopping_during_document_write_finishes_current_file_and_resumes_remaining(self):
        templates = self.root / "Templates"
        out = self.root / "out"
        templates.mkdir()
        out.mkdir()
        names = ["a.docx", "b.docx", "c.docx"]
        for name in names:
            document = Document()
            document.add_paragraph("{{Tên}}")
            document.save(str(templates / name))
        task = TaskContext()
        fill = export_service.fill_document

        def fill_and_stop(doc, values, path, **kwargs):
            task.request_stop()
            fill(doc, values, path, **kwargs)

        with patch.object(template_service, "TEMPLATE_DIR", templates):
            with patch.object(export_service, "fill_document", side_effect=fill_and_stop):
                rows = export_service.export_batch(names, {"Tên": "A"}, "Hồ sơ", out, {},
                                                   task=task)
            self.assertEqual([row.name for row in rows if row.stopped], names[1:])
            self.assertTrue(all(row.error is None for row in rows))
            self.assertEqual(sorted(file.name for file in out.iterdir()), ["a - Hồ sơ.docx"])
            self.assertEqual(task.progress().completed, 1)
            first = Path(rows[0].path)
            contents = first.read_bytes()
            resumed = export_service.export_batch(
                [row.name for row in rows if row.stopped], {"Tên": "A"}, "Hồ sơ", out, {},
                task=TaskContext(),
            )
        self.assertEqual(len(list(out.iterdir())), 3)
        self.assertEqual(first.read_bytes(), contents)
        self.assertTrue(all(row.path and not row.error and not row.stopped for row in resumed))

    def test_export_stopped_before_first_file_does_not_resolve_source(self):
        task = TaskContext()
        task.request_stop()
        with patch.object(export_service, "tpl_path") as path:
            rows = export_service.export_batch(["never-open.docx"], {}, "A", self.root, {},
                                               task=task)
        path.assert_not_called()
        self.assertTrue(rows[0].stopped)
        self.assertIsNone(rows[0].error)

    def test_add_templates_stops_between_files_and_keeps_existing_if_validation_fails(self):
        templates = self.root / "Templates"
        templates.mkdir()
        source = self.root / "mau.docx"
        Document().save(source)
        jobs = [(source, "mau.docx", False), (source, "mau-khac.docx", False)]
        with patch.object(template_service, "TEMPLATE_DIR", templates):
            result = template_import_service.add_template_batch(jobs, task=StopOnProgress())
            self.assertEqual(result.added, ["mau.docx"])
            self.assertEqual(result.stopped, 1)
            target = templates / "mau.docx"
            before = target.read_bytes()
            source.write_bytes(b"invalid")
            result = template_import_service.add_template_batch([(source, target.name, True)])
            self.assertFalse(result.added)
            self.assertEqual(len(result.errors), 1)
            self.assertEqual(target.read_bytes(), before)
            self.assertEqual(list(templates.iterdir()), [target])

    def test_cancelled_backup_and_restore_leave_no_partial_output(self):
        workspace = self.root / "workspace"
        workspace.mkdir()
        archive = self.root / "backup.wsbackup"
        with self.assertRaises(TaskCancelled):
            backup_service.create_backup(workspace, archive, task=StopOnProgress())
        self.assertEqual(list(self.root.iterdir()), [workspace])

        backup_service.create_backup(workspace, archive)
        preview = backup_service.preview_backup(archive)
        target = self.root / "restore"
        with self.assertRaises(TaskCancelled):
            backup_service.restore_backup(archive, target, preview, task=StopOnProgress())
        self.assertEqual(set(self.root.iterdir()), {workspace, archive})
