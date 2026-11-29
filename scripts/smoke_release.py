"""Khởi chạy main.py và diễn tập nhập Excel, xuất Word với dữ liệu giả."""
import os
import runpy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from docx import Document
from openpyxl import DEFUSEDXML, Workbook


def _fixtures(scratch):
    profile = scratch / "Local"
    templates = profile / "WordSupport" / "Templates"
    templates.mkdir(parents=True)
    template = Document()
    template.add_paragraph("Mã hồ sơ {{Mã hồ sơ}}")
    template.save(str(templates / "Mẫu.docx"))

    worksheet = Workbook()
    worksheet.active.append(["Tên hồ sơ", "Mã hồ sơ"])
    worksheet.active.append(["Hồ sơ tổng hợp", "00123"])
    workbook = scratch / "test.xlsx"
    worksheet.save(workbook)
    worksheet.close()
    out = scratch / "exports"
    out.mkdir()
    return profile, workbook, out


def _exercise(app, workbook, out):
    from src.services.storage_service import Store

    assert app.store.load_error is None
    assert not app.store.records
    app.templates.select_all(True)
    app.records.import_records()
    assert app.store.names() == ["Hồ sơ tổng hợp"]
    app.records.lb.selection_set(0)
    app.records.pick_record()
    app.export()
    files = list(out.glob("*.docx"))
    assert len(files) == 1 and Document(str(files[0])).paragraphs[0].text == "Mã hồ sơ 00123"
    reopened = Store()
    assert reopened.records[0]["values"]["Mã hồ sơ"] == "00123"
    assert reopened.ticked == ["Mẫu.docx"]


def _launch(profile, workbook, out):
    from tkinter import filedialog, messagebox

    from src.ui import app as ui, import_dialog

    original_app = ui.App
    original_preview = import_dialog.ImportDialog
    failures = []
    completed = False

    def fail_dialog(title, message, **kwargs):
        raise AssertionError(f"{title}: {message}")

    def create_app(root):
        nonlocal completed
        root.withdraw()
        root.report_callback_exception = lambda kind, value, traceback: failures.append(value)
        app = original_app(root)
        assert app.store.path.parent == profile / "WordSupport"

        def test_workflow():
            nonlocal completed
            try:
                _exercise(app, workbook, out)
                app.on_close()
                completed = True
            except Exception as exc:
                failures.append(exc)
                app.executor.shutdown(wait=False)
                root.destroy()

        root.after_idle(test_workflow)
        return app

    def confirm_preview(*args):
        dialog = original_preview(*args)
        dialog.win.after_idle(dialog._ok)
        return dialog

    with (
        patch.object(ui, "App", side_effect=create_app),
        patch.object(ui, "show_export_results", return_value=[]),
        patch.object(filedialog, "askopenfilename", return_value=str(workbook)),
        patch.object(filedialog, "askdirectory", return_value=str(out)),
        patch.object(messagebox, "showinfo"),
        patch.object(messagebox, "showwarning", side_effect=fail_dialog),
        patch.object(messagebox, "showerror", side_effect=fail_dialog),
        patch.object(messagebox, "askyesno", return_value=False),
        patch.object(import_dialog, "ImportDialog", side_effect=confirm_preview),
    ):
        runpy.run_path(str(Path(__file__).resolve().parents[1] / "main.py"), run_name="__main__")
    if failures:
        raise failures[0]
    assert completed, "Luồng Tkinter kết thúc trước khi kiểm tra xong."


def main():
    assert DEFUSEDXML, "openpyxl cần defusedxml trong bản phát hành."
    with TemporaryDirectory(prefix="word-support-smoke-") as temporary:
        profile, workbook, out = _fixtures(Path(temporary))
        with patch.dict(os.environ, LOCALAPPDATA=str(profile)):
            os.environ.pop("WORD_SUPPORT_HOME", None)
            _launch(profile, workbook, out)
    print("OK main.py, Tkinter, Excel -> Store -> Word")


if __name__ == "__main__":
    main()
