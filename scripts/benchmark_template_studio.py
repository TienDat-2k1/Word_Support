"""Đo Template Studio bằng DOCX và dữ liệu tổng hợp trong thư mục tạm."""
import os
from pathlib import Path
from tempfile import TemporaryDirectory

from scripts.benchmark_performance import measure, report_memory


def main():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    with TemporaryDirectory(prefix="studio-benchmark-") as directory:
        os.environ["WORD_SUPPORT_HOME"] = directory
        from docx import Document
        from PySide6.QtCore import QCoreApplication, QEvent, QSettings
        from PySide6.QtWidgets import QApplication
        from src.services.template_studio_service import analyze, export_trial, find_candidates, parse_fields, prepare_template, publish_template
        from src.ui_pyside.template_studio import TemplateStudioDialog
        from src.ui_pyside.window import MainWindow

        root = Path(directory)
        source = root / "Templates" / "Mẫu đo.docx"
        source.parent.mkdir()
        document = Document()
        names = [f"Trường {i:03}" for i in range(120)]
        for index in range(2000):
            field = names[index % len(names)]
            document.add_paragraph(f"{field}: ...." if index % 2 else "{{" + field + "}}")
        document.save(source)
        fields, issues = parse_fields("\n".join(f"- {name}" for name in names))
        assert not issues and len(fields) == len(names)
        snapshot = analyze(source)
        prepared = prepare_template(snapshot, (), ())
        values = dict.fromkeys(names, "Giá trị thử")
        app = QApplication([])
        window = MainWindow(QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat))

        def open_studio(name="", *, load=False):
            dialog = TemplateStudioDialog(window, name)
            if load:
                assert dialog.load_source(source)
            dialog.deleteLater()
            QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)

        measure("Create dialog", 15, lambda _: open_studio())
        measure("Edit dialog + DOCX", 15, lambda _: open_studio(source.name, load=True))
        dialog = TemplateStudioDialog(window, source.name)
        assert dialog.load_source(source)
        measure("Analyze DOCX", 15, lambda _: analyze(source))
        measure("Find fields", 15, lambda _: find_candidates(snapshot, fields))
        measure("Preview", 15, lambda _: dialog.render_preview())
        measure("Publish copy", 15, lambda i: publish_template(snapshot, (), (), root / f"copy-{i}.docx", prepared=prepared))
        measure("Trial export", 15, lambda i: export_trial(prepared, values, root / f"out-{i}.docx", ((), {}, False)))
        report_memory()
        dialog.deleteLater()
        window.executor.shutdown()
        QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
        app.quit()


if __name__ == "__main__":
    main()
