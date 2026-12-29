"""Measure release workflows on an isolated, synthetic Windows workspace."""
import argparse
import cProfile
import os
import subprocess
import sys
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory

from scripts.benchmark_performance import measure, report_memory

SIZES = {"small": (100, 50), "medium": (1000, 200), "large": (10000, 1000)}
FIELDS = [f"Trường {index}" for index in range(64)]


def benchmark(root, record_count, template_count, profile):
    os.environ["WORD_SUPPORT_HOME"] = str(root)
    os.environ["QT_QPA_PLATFORM"] = "offscreen"
    from docx import Document
    from PySide6.QtCore import QCoreApplication, QEvent, QSettings
    from PySide6.QtWidgets import QApplication
    from src.services.export_service import check_export, export_batch
    from src.services.field_catalog_service import FIELD_CATALOG_NAME
    from src.services.field_registry import FieldRegistryRepository
    from src.services.import_service import build_records, read_table
    from src.services.record_export_service import export_saved_records
    from src.services.storage_service import Store
    from src.services.template_service import load_template_catalog, validate_templates
    from src.ui_pyside.window import MainWindow

    storage = root / "data.json"
    store = Store(storage)
    store.records = [
        {"name": f"Hồ sơ {i:05d}", "values": {field: f"Mẫu {i}-{j}" for j, field in enumerate(FIELDS[:16])}}
        for i in range(record_count)
    ]
    store.save()
    templates = root / "Templates"
    templates.mkdir()
    guide = Document()
    guide.add_heading("Nhóm thử", level=1)
    for field in FIELDS:
        guide.add_paragraph(field)
    guide.save(templates / FIELD_CATALOG_NAME)
    registry = FieldRegistryRepository(templates)
    registry.apply(registry.preview())
    sample = Document()
    for field in FIELDS:
        sample.add_paragraph("{{" + field + "}}")
    names = [f"Mẫu {i:04d}.docx" for i in range(template_count)]
    sample.save(templates / names[0])
    for name in names[1:]:
        copyfile(templates / names[0], templates / name)

    settings_path = root / "bench.ini"
    startup = (
        "from PySide6.QtCore import QSettings; "
        "from PySide6.QtWidgets import QApplication; "
        "from src.ui_pyside.window import MainWindow; "
        f"app = QApplication([]); window = MainWindow(QSettings({str(settings_path)!r}, QSettings.Format.IniFormat)); "
        "window.show(); app.processEvents()"
    )
    measure("Startup (process)", 5, lambda _: subprocess.run(
        [sys.executable, "-B", "-c", startup], check=True, capture_output=True,
    ))
    app = QApplication([])
    settings = QSettings(str(settings_path), QSettings.Format.IniFormat)
    window = MainWindow(settings)
    window.show()
    app.processEvents()

    measure("JSON read", 5, lambda _: Store(storage))
    measure("Record search", 9, lambda i: window.search.setText(f"ho so {i:05d}"))
    measure("Field Registry cold", 5, lambda _: FieldRegistryRepository(templates).preview())
    measure("Field Registry warm", 9, lambda _: registry.preview())
    measure("Template scan", 5, lambda _: load_template_catalog({}))
    measure("Template validate", 3, lambda _: validate_templates(names, {}))
    reports, cache = validate_templates(names, {})
    measure("Template cached", 5, lambda _: load_template_catalog(cache))
    values = {field: "Giá trị kiểm thử" for field in FIELDS}
    measure("Word preflight", 5, lambda _: check_export(names, values, cache=cache))

    def export_word(index):
        target = root / f"word-{index}"
        target.mkdir()
        results = export_batch(names, values, "Hồ sơ thử", target, {})
        assert all(result.path for result in results)

    measure("Word export", 3, export_word)
    if profile:
        with cProfile.Profile() as profiler:
            check_export(names, values, cache=cache)
            registry.preview()
        profiler.dump_stats(profile)

    window.reports = reports
    window.selected_templates = lambda: names
    window.field_order_mode = "catalog"
    window.draft_values = values.copy()
    measure("Form render cold", 1, lambda _: window._render_fields())
    measure("Form render warm", 5, lambda _: window._render_fields())

    from src.ui_pyside.form_designer import FormDesigner
    from src.ui_pyside.template_studio import TemplateStudioDialog

    def dialogs(dialog_type, *args):
        dialog = dialog_type(window, *args)
        dialog.show()
        app.processEvents()
        dialog.reject()
        dialog.deleteLater()
        QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)

    report_memory()
    measure("Open Form Designer", 7, lambda _: dialogs(FormDesigner))
    measure("Open Template Studio", 7, lambda _: dialogs(TemplateStudioDialog, names[0]))
    report_memory()
    measure("Excel export", 3, lambda i: export_saved_records(storage, root / f"records-{i}.xlsx"))
    book = root / "records-0.xlsx"
    measure("Excel import preview", 3, lambda _: build_records(read_table(book), FIELDS))
    report_memory()
    window.field_sync.stop()
    window.executor.shutdown()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("size", choices=SIZES)
    parser.add_argument("--profile", type=Path)
    args = parser.parse_args()
    print(f"{args.size}: {SIZES[args.size]} on {sys.version.split()[0]}", flush=True)
    with TemporaryDirectory(prefix="word-support-benchmark-") as directory:
        benchmark(Path(directory), *SIZES[args.size], args.profile)
