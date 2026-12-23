"""Đo tìm kiếm và ánh xạ trong Template Studio bằng DOCX tổng hợp."""
import argparse
import cProfile
import json
import os
import pstats
from pathlib import Path
from statistics import median
from tempfile import TemporaryDirectory
from time import perf_counter


def benchmark(root, rounds):
    os.environ["WORD_SUPPORT_HOME"] = str(root)
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from docx import Document
    from PySide6.QtCore import QSettings, Qt
    from PySide6.QtWidgets import QApplication

    from src.services.template_studio_service import WordSearchIndex, prepare_word_mapping
    from src.ui_pyside.template_studio import TemplateStudioDialog
    from src.ui_pyside.window import MainWindow

    phrase = "Nguyễn Văn A"
    query = "nguyen van a"
    app = QApplication.instance() or QApplication([])
    window = MainWindow(QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat))
    output = {}
    try:
        for size in (1, 10, 50, 100, 2000):
            path = root / f"Fixture-{size}.docx"
            doc = Document()
            for number in range(80):
                doc.add_paragraph(f"Nội dung đối chiếu {number}.")
            doc.add_paragraph("🌿 " + " / ".join([phrase] * size))
            doc.save(path)
            studio = TemplateStudioDialog(window)
            studio.show()
            assert studio.load_source(path)
            studio.field_input.setPlainText("- Cán bộ")
            studio.analyze_fields()
            history = {}

            def record(label, action):
                start = perf_counter()
                result = action()
                history.setdefault(label, []).append((perf_counter() - start) * 1000)
                return result

            for _ in range(rounds):
                index = WordSearchIndex(studio.snapshot)
                hits = record("search_new_ms", lambda: index.search(query))
                assert len(hits) == size
                record("search_next_query_ms", lambda: index.search("van a"))
                studio.word_search.setText(query)
                studio.find_text()
                record("result_list_ms", studio._toggle_hit_list)
                record("select_all_ms", lambda: studio._choose_hits("all"))
                record("navigate_ms", studio.find_text)
                item = studio.hit_list.item(0)
                record("checkbox_ms", lambda: item.setCheckState(Qt.CheckState.Unchecked))
                item.setCheckState(Qt.CheckState.Checked)
                studio.manual_button.click()
                record("confirm_ui_ms", studio.confirm)
                edits = studio.edits()
                assert len(edits) == size and len(studio.history) == 1
                prepared = record("prepare_docx_ms", lambda: prepare_word_mapping(studio.snapshot, edits, studio.declared))
                assert len(prepared.report.expressions) == size
                studio.undo()
                assert not studio.edits()
                studio.word_search.clear()
            output[size] = {key: round(median(values), 3) for key, values in history.items()}
            studio.done(0)
            studio.deleteLater()
            app.processEvents()
    finally:
        window.executor.shutdown()
        window.deleteLater()
        app.processEvents()
    return output


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--rounds", type=int, default=5)
    parser.add_argument("--profile", action="store_true")
    args = parser.parse_args()
    with TemporaryDirectory(prefix="word-support-search-benchmark-") as directory:
        profiler = cProfile.Profile()
        if args.profile:
            profiler.enable()
        print(json.dumps(benchmark(Path(directory), args.rounds), indent=2))
        if args.profile:
            pstats.Stats(profiler).strip_dirs().sort_stats("cumulative").print_stats(
                r"template_studio|benchmark_search_mapping", 35
            )


if __name__ == "__main__":
    main()
