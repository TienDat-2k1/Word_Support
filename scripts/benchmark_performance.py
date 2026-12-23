"""Đo hiệu năng trên dữ liệu tổng hợp. Chạy bằng python -m scripts.benchmark_performance."""
import json
import os
import platform
import statistics
import subprocess
import sys
from importlib.util import find_spec
from inspect import signature
from math import ceil
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from time import perf_counter, process_time


def measure(label, repeats, operation):
    samples, cpu = [], []
    for index in range(repeats):
        start = perf_counter()
        cpu_start = process_time()
        operation(index)
        samples.append((perf_counter() - start) * 1000)
        cpu.append((process_time() - cpu_start) * 1000)
    median = statistics.median(samples)
    p95 = sorted(samples)[ceil(len(samples) * 0.95) - 1]
    print(f"{label:23s} median={median:8.1f} ms  p95={p95:8.1f} ms  CPU median={statistics.median(cpu):7.1f} ms",
          flush=True)


def report_memory():
    if sys.platform != "win32":
        return
    import ctypes
    from ctypes import wintypes

    class Counters(ctypes.Structure):
        _fields_ = [("size", wintypes.DWORD), ("page_faults", wintypes.DWORD),
                    ("peak_working_set", ctypes.c_size_t), ("working_set", ctypes.c_size_t),
                    ("peak_paged", ctypes.c_size_t), ("paged", ctypes.c_size_t),
                    ("peak_non_paged", ctypes.c_size_t), ("non_paged", ctypes.c_size_t),
                    ("pagefile", ctypes.c_size_t), ("peak_pagefile", ctypes.c_size_t)]

    kernel = ctypes.WinDLL("kernel32")
    kernel.GetCurrentProcess.restype = wintypes.HANDLE
    info = Counters()
    info.size = ctypes.sizeof(info)
    if kernel.K32GetProcessMemoryInfo(wintypes.HANDLE(kernel.GetCurrentProcess()), ctypes.byref(info), info.size):
        print(f"Process peak working set={info.peak_working_set / 2**20:.1f} MiB", flush=True)


def benchmark_word_merge():
    """So sánh cùng tải Word trên mã nguồn cũ và nguồn hỗ trợ nhiều hồ sơ."""
    from docx import Document

    with TemporaryDirectory() as directory:
        root = Path(directory)
        os.environ["WORD_SUPPORT_HOME"] = directory
        from src.services.export_service import check_export, export_batch
        from src.services.template_service import scan_template_reports

        multi = "record_bindings" in signature(export_batch).parameters
        cases = ("single", "flat", "multi") if multi else ("single", "flat")
        texts = {
            "single": "{{Họ và tên | upper}} · {{Ngày sinh | longday}}",
            "flat": "{{Người A | upper}} · {{Sinh A | longday}} · {{Người B | upper}} · {{Sinh B | longday}}",
            "multi": ("{{record1.Họ và tên | upper}} · {{record1.Ngày sinh | longday}} · "
                      "{{record2.Họ và tên | upper}} · {{record2.Ngày sinh | longday}}"),
        }
        values = {"Họ và tên": "Nguyễn Minh An", "Ngày sinh": "05/03/2001", "Người A": "Nguyễn Minh An",
                  "Sinh A": "05/03/2001", "Người B": "Trần Mai Bình", "Sinh B": "15/08/1998"}
        templates = root / "Templates"
        templates.mkdir()
        for case in cases:
            for index in range(12):
                doc = Document()
                for _ in range(32):
                    doc.add_paragraph(texts[case])
                doc.save(templates / f"{case}-{index}.docx")
        _, cache, _ = scan_template_reports({})
        for case in cases:
            names = [f"{case}-{index}.docx" for index in range(12)]
            options = {}
            if case == "multi":
                from src.services.multi_record_service import RecordSource

                sources = {f"record{idx}": RecordSource.snapshot({
                    "profile_id": str(idx).zfill(32), "name": values[f"Người {letter}"],
                    "values": {"Họ và tên": values[f"Người {letter}"], "Ngày sinh": values[f"Sinh {letter}"]},
                }) for idx, letter in enumerate("AB", 1)}
                options["record_bindings"] = dict.fromkeys(names, sources)

            def preflight(_):
                reports = check_export(names, values, cache=cache, **options)
                assert all(not report.errors and not report.missing for report in reports.values())

            def write(index):
                out = root / f"{case}-out-{index}"
                out.mkdir()
                rows = export_batch(names, values, "Hồ sơ kiểm thử", out, {}, **options)
                assert len(rows) == len(names) and all(row.path for row in rows)

            preflight(0)
            measure(f"{case} preflight 12", 40, preflight)
            measure(f"{case} export 12", 12, write)


def benchmark_studio_dense():
    """Đo ánh xạ hàng loạt và kiểm tra xuất trên một đoạn có nhiều thẻ."""
    from docx import Document

    with TemporaryDirectory(prefix="word-studio-dense-") as directory:
        os.environ["WORD_SUPPORT_HOME"] = directory
        from src.services.export_service import check_export
        from src.services.multi_record_service import RecordSource
        from src.services.template_service import scan_template_reports, tpl_path
        from src.services.template_studio_service import WordSearchIndex, analyze, word_hit_conflicts

        name = "Mẫu kiểm thử.docx"
        source = tpl_path(name)
        source.parent.mkdir()
        document = Document()
        document.add_paragraph(" | ".join(["{{record1.CCCD}} Vùng thử"] * 2000))
        document.save(source)
        snapshot = analyze(source)
        index = WordSearchIndex(snapshot)
        hits = index.search("Vùng thử")
        assert len(hits) == 2000
        _, cache, _ = scan_template_reports({})
        record = RecordSource.snapshot({"profile_id": "fixture", "name": "Mẫu", "values": {"CCCD": "000000000001"}})
        bindings = {name: {"record1": record}}

        def conflicts(_):
            assert not word_hit_conflicts(snapshot, hits)

        def validate(_):
            result = check_export([name], {}, cache=cache, record_bindings=bindings)
            assert not result[name].errors

        measure("Studio conflicts 2000", 12, conflicts)
        measure("Studio warm search 2000", 12, lambda _: index.search("Vùng thử"))
        measure("Studio analyze 2000", 8, lambda _: analyze(source))
        measure("Preflight repeated 2000", 25, validate)
        report_memory()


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
        from src.services.word_service import template_fields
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
        reports, cache, _ = scan_template_reports({})
        values = {"Trường 0": "Giá trị mẫu"}

        def export(index):
            output = root / f"out-{index}"
            output.mkdir()
            rows = export_batch(names, values, "Hồ sơ tổng hợp", output, {})
            assert len(rows) == len(names) and all(row.path for row in rows)

        measure("Word catalog 38 cold", 20, lambda _: scan_template_reports({}))
        measure("Word catalog 38 warm", 20, lambda _: scan_template_reports(cache))
        measure("Word fields 1 cold", 20, lambda _: template_fields(templates / names[0]))
        options = {"cache": cache} if "cache" in signature(check_export).parameters else {}
        measure("Word preflight 38", 20, lambda _: check_export(names, values, **options))
        field_window = MainWindow(QSettings(settings, QSettings.Format.IniFormat))
        field_window.reports = reports
        field_window.selected_templates = lambda: names
        field_window.store.template_required_fields = {name: ["Trường 0"] for name in names}
        field_window._render_fields()
        entry = field_window.edits["Trường 0"]
        flush = getattr(field_window, "_flush_validation", None)

        def edit_required(index):
            entry.setText("Giá trị mẫu" if index % 2 == 0 else "")
            if flush:
                flush()
            assert field_window.completion_button.isEnabled() == bool(index % 2)

        measure("Required edit 38", 30, edit_required)
        field_window.executor.shutdown()
        field_window.deleteLater()
        measure("Word export 38", 20, export)
        report_memory()
        if find_spec("src.services.record_export_service") is not None:
            from src.services.record_export_service import export_saved_records

            measure("Excel export 10k x 16", 5, lambda index:
                    export_saved_records(storage, root / f"records-{index}.xlsx"))
            report_memory()


if __name__ == "__main__":
    if sys.argv[1:] == ["--word-merge"]:
        benchmark_word_merge()
    elif sys.argv[1:] == ["--studio-dense"]:
        benchmark_studio_dense()
    else:
        main()
