"""Đo hiệu năng trên dữ liệu tổng hợp. Chạy bằng python -m scripts.benchmark_performance."""
import json
import os
import platform
import statistics
import subprocess
import sys
from inspect import signature
from math import ceil
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from time import perf_counter


def measure(label, repeats, operation):
    samples = []
    for index in range(repeats):
        start = perf_counter()
        operation(index)
        samples.append((perf_counter() - start) * 1000)
    median = statistics.median(samples)
    p95 = sorted(samples)[ceil(len(samples) * 0.95) - 1]
    print(f"{label:23s} median={median:8.1f} ms  p95={p95:8.1f} ms", flush=True)


def main():
    print(platform.platform(), sys.version.split()[0], flush=True)
    print(os.environ.get("PROCESSOR_IDENTIFIER", platform.machine()), os.cpu_count(), "logical CPUs", flush=True)
    with TemporaryDirectory() as directory:
        root = Path(directory)
        storage = root / "data.json"
        records = [
            {"name": f"Hồ sơ {i:05d}", "values": {f"Trường {j}": f"Giá trị mẫu {i}-{j}" for j in range(16)}}
            for i in range(10000)
        ]
        storage.write_text(json.dumps({"records": records}, ensure_ascii=False, indent=2), encoding="utf-8")
        os.environ["WORD_SUPPORT_HOME"] = directory
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        settings = str(root / "settings.ini")
        startup = (
            "from src.ui_pyside.window import MainWindow; "
            "from PySide6.QtCore import QSettings; "
            "from PySide6.QtWidgets import QApplication; "
            f"app = QApplication([]); window = MainWindow(QSettings({settings!r}, QSettings.Format.IniFormat)); "
            "window.show(); app.processEvents()"
        )
        measure("Startup (process)", 20, lambda _: subprocess.run(
            [sys.executable, "-B", "-c", startup], check=True, capture_output=True,
        ))

        from docx import Document
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication
        from src.services.export_service import check_export, export_batch
        from src.services.import_service import build_records, read_table
        from src.services.storage_service import Store
        from src.services.template_service import scan_template_reports
        from src.ui_pyside.window import MainWindow

        app = QApplication([])
        window = MainWindow(QSettings(settings, QSettings.Format.IniFormat))
        window.show()
        app.processEvents()

        def search(index):
            window.search.setText(f"ho so 0{index:02d}")
            app.processEvents()
            assert window.records.model().rowCount() == 100

        measure("Record search 10k", 20, search)
        window.hide()
        window.executor.shutdown()
        del window

        store = Store(storage)
        measure("JSON read 10k", 20, lambda _: Store(storage))

        def save(index):
            store.out_dir = str(index)
            store.save()

        measure("JSON write 10k", 20, save)
        print(f"JSON bytes={storage.stat().st_size}", flush=True)
        measure("JSON reread 10k", 20, lambda _: Store(storage))

        table = root / "sample.csv"
        table.write_text("Tên hồ sơ,Trường 0\n" + "\n".join(
            f"Hồ sơ {i:05d},Giá trị {i}" for i in range(5000)
        ), encoding="utf-8-sig")
        measure("CSV preview 5k", 20, lambda _: build_records(read_table(table), ["Trường 0"]))

        templates = root / "Templates"
        templates.mkdir()
        doc = Document()
        for index in range(120):
            doc.add_paragraph(f"Đoạn tổng hợp số {index}.")
        cells = doc.add_table(rows=12, cols=4)
        for cell in cells.column_cells(0):
            cell.text = "{{Trường 0}}"
        names = [f"Mẫu {i:02d}.docx" for i in range(38)]
        doc.save(templates / names[0])
        for name in names[1:]:
            copyfile(templates / names[0], templates / name)
        _, cache, _ = scan_template_reports({})
        values = {"Trường 0": "Giá trị mẫu"}

        def export(index):
            output = root / f"out-{index}"
            output.mkdir()
            rows = export_batch(names, values, "Hồ sơ tổng hợp", output, {})
            assert len(rows) == len(names) and all(row.path for row in rows)

        measure("Word catalog 38 cold", 20, lambda _: scan_template_reports({}))
        measure("Word catalog 38 warm", 20, lambda _: scan_template_reports(cache))
        options = {"cache": cache} if "cache" in signature(check_export).parameters else {}
        measure("Word preflight 38", 20, lambda _: check_export(names, values, **options))
        measure("Word export 38", 20, export)


if __name__ == "__main__":
    main()
