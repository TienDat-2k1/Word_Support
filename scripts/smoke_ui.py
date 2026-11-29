"""Diễn tập bàn phím, mức thu phóng Tk và dừng tác vụ bằng dữ liệu tổng hợp."""
import os
import time
import tkinter as tk
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
from unittest.mock import patch

from docx import Document


def make_fixture(home):
    templates = home / "Templates"
    templates.mkdir(parents=True)
    for name in ("a.docx", "b.docx"):
        doc = Document()
        doc.add_paragraph("{{Họ và tên}} {{Ngày sinh|ngày}}")
        for i in range(20):
            doc.add_paragraph("{{Trường %d}}" % (i + 1))
        doc.save(str(templates / name))


def descendants(widget):
    for child in widget.winfo_children():
        yield child
        yield from descendants(child)


def button(root, text):
    return next((widget for widget in descendants(root)
                 if widget.winfo_class() == "TButton" and widget.cget("text") == text), None)


def key(root, widget, sequence):
    widget.focus_force()
    root.update()
    widget.event_generate(sequence, when="tail")
    root.update()


def assert_in_window(root, widget, scale):
    x = widget.winfo_rootx() - root.winfo_rootx()
    y = widget.winfo_rooty() - root.winfo_rooty()
    assert widget.winfo_ismapped() and widget.winfo_height() > 5, (scale, str(widget))
    assert 0 <= x and x + widget.winfo_width() <= root.winfo_width(), (scale, str(widget), x)
    assert 0 <= y and y + widget.winfo_height() <= root.winfo_height(), (scale, str(widget), y)


def keyboard_check(app, scale):
    root, form, records, templates = app.root, app.form, app.records, app.templates
    app.store.save_record({"name": "Hồ sơ A", "values": {"Họ và tên": "Nguyễn A"}})
    app.store.save_record({"name": "Hồ sơ B", "values": {"Họ và tên": "Nguyễn B"}})
    records.refresh_list()
    templates.select_all(True)
    root.update()

    for widget in (records.search_entry, form.name_entry, form.save_button,
                   templates.search_entry, templates.export_button):
        assert_in_window(root, widget, scale)
    key(root, records.search_entry, "<F6>")
    assert root.focus_get() == form.name_entry
    key(root, form.name_entry, "<F6>")
    assert root.focus_get() == templates.search_entry
    templates.search_var.set("a.docx")
    root.update()
    focus = templates.search_entry
    for _ in range(12):
        focus = focus.tk_focusNext()
        if focus.winfo_class() == "Checkbutton":
            break
    assert focus.winfo_class() == "Checkbutton"
    key(root, focus, "<space>")
    assert not templates.tick["a.docx"].get()
    key(root, focus, "<space>")
    assert templates.tick["a.docx"].get()
    templates.search_var.set("")
    key(root, templates.search_entry, "<Shift-F6>")
    assert root.focus_get() == form.name_entry
    key(root, form.name_entry, "<Control-o>")
    assert root.focus_get() == records.search_entry

    records.search_var.set("ho so a")
    key(root, records.search_entry, "<Return>")
    assert form.record_name == "Hồ sơ A" and root.focus_get() == form.name_entry
    key(root, form.name_entry, "<Tab>")
    first = form.widgets["Họ và tên"][1]
    assert root.focus_get() == first
    form.vars["Họ và tên"].set("Tạm sửa")
    key(root, first, "<Tab>")
    date_entry = form.widgets["Ngày sinh"][1]
    assert root.focus_get() == date_entry
    form.vars["Ngày sinh"].set("31/02/2000")
    key(root, date_entry, "<Tab>")
    assert form.field_errors["Ngày sinh"].winfo_ismapped()
    form.vars["Ngày sinh"].set("29/02/2000")
    root.update()
    assert not form.field_errors["Ngày sinh"].winfo_ismapped()

    for field in form.visible_fields[2:-1]:
        key(root, form.widgets[field][1], "<Tab>")
    assert form.scroll.canvas.yview()[0] > 0
    key(root, form.widgets[form.visible_fields[-1]][1], "<Tab>")
    assert root.focus_get() == form.save_button

    key(root, form.save_button, "<Control-o>")
    records.search_var.set("")
    key(root, records.search_entry, "<Down>")
    assert root.focus_get() == records.lb
    with patch("src.ui.records_panel.messagebox.askyesnocancel", return_value=None) as confirm:
        key(root, records.lb, "<Down>")
        confirm.assert_not_called()
        key(root, records.lb, "<Return>")
        app.on_close()
        assert confirm.call_count == 2
    assert root.winfo_exists()
    assert form.record_name == "Hồ sơ A" and form.vars["Họ và tên"].get() == "Tạm sửa"
    key(root, form.name_entry, "<Control-s>")
    assert app.store.records[0]["values"]["Họ và tên"] == "Tạm sửa"
    key(root, form.name_entry, "<Control-o>")
    key(root, records.search_entry, "<Down>")
    key(root, records.lb, "<Down>")
    key(root, records.lb, "<Return>")
    assert form.record_name == "Hồ sơ B"

    key(root, form.name_entry, "<Control-n>")
    assert form.record_name == ""
    key(root, form.name_entry, "<Control-s>")
    assert form.name_error.winfo_ismapped()
    form.record_name = "Hồ sơ A"
    root.update()
    assert not form.name_error.winfo_ismapped()
    form.record_name = ""


def dialog_check(app, scale):
    from src.services.import_service import Table, build_records
    from src.ui.import_dialog import ImportDialog
    from src.ui.mapping_dialog import MappingDialog

    root = app.root
    table = Table(["Họ và tên", "Ngày sinh"], [["Nguyễn A", "1/2/2000"]])
    targets = {0: "Họ và tên", 1: "Ngày sinh"}
    mapping = MappingDialog(root, table, targets.values(), targets.values(), targets, "Bảng thử.xlsx")
    root.update()
    assert_in_window(mapping.win, mapping.next_btn, scale)
    key(root, mapping.next_btn, "<Control-Return>")
    assert mapping.value == targets

    result = build_records(table, targets.values())
    result.scope_notice = "Chỉ nhập phần đã đọc và xem trước."
    preview = ImportDialog(root, result, app.store.names(), "Bảng thử.xlsx", app.store.revision)
    root.update()
    assert_in_window(preview.win, preview.ok_btn, scale)
    key(root, preview.tree, "<Control-Return>")
    assert preview.win.winfo_exists() and preview.value is None
    preview.accept_scope.set(True)
    preview._update_summary()
    key(root, preview.tree, "<Control-Return>")
    assert preview.value is not None


def click_when_running(root, label, started, release):
    deadline = time.monotonic() + 8
    clicked = []

    def poll():
        control = button(root, label)
        if started.is_set() and control is not None:
            clicked.append(True)
            control.invoke()
            release.set()
        elif time.monotonic() < deadline:
            root.after(20, poll)
        else:
            release.set()

    root.after(0, poll)
    return clicked


def cancel_import(app, scratch):
    from src.services import import_service

    scratch.mkdir(parents=True, exist_ok=True)
    source = scratch / "input.csv"
    source.write_text("Họ và tên\nHồ sơ thử\n", encoding="utf-8")
    before = app.store.path.read_bytes()
    read = import_service.read_table
    started, release = Event(), Event()

    def wait(path, *, task):
        table = read(path, task=task)
        started.set()
        assert release.wait(10)
        task.checkpoint()
        return table

    clicked = click_when_running(app.root, "Hủy", started, release)
    with (
        patch.object(import_service, "read_table", side_effect=wait),
        patch("src.ui.records_panel.filedialog.askopenfilename", return_value=str(source)),
    ):
        key(app.root, app.records.search_entry, "<Control-i>")
    assert clicked and "trước khi ghi" in app.status_var.get()
    assert app.store.path.read_bytes() == before
    assert not list(app.store.path.parent.glob("data.json.before-import*.bak"))


def stop_and_resume_export(app, scratch):
    from src.services import export_service
    from src.ui import app as ui

    target = scratch / "export"
    target.mkdir()
    app.form.record_name = "G5"
    for field in app.form.visible_fields:
        app.form.vars[field].set("01/02/2000" if field == "Ngày sinh" else "Kiểm thử")
    real_fill, real_results = export_service.fill_document, ui.show_export_results
    started, release = Event(), Event()
    clicked = click_when_running(app.root, "Dừng sau tệp hiện tại", started, release)
    observed = []
    first_file = None

    def work(doc, values, path):
        if not started.is_set():
            started.set()
            assert release.wait(10)
        real_fill(doc, values, path)

    def show(parent, results, out_dir, open_template, notice):
        nonlocal first_file
        observed.append([(row.name, row.stopped, bool(row.path), bool(row.error)) for row in results])
        if len(observed) == 1:
            first_file = Path(results[0].path).read_bytes()
            action = "Tiếp tục mẫu chưa xuất"
        else:
            assert first_file == Path(results[0].path).read_bytes()
            action = "Đóng"

        def invoke():
            control = button(parent, action)
            assert control is not None, action
            control.invoke()

        parent.after_idle(invoke)
        return real_results(parent, results, out_dir, open_template, notice)

    with (
        patch.object(ui.filedialog, "askdirectory", return_value=str(target)),
        patch.object(ui, "show_export_results", side_effect=show),
        patch.object(export_service, "fill_document", side_effect=work),
    ):
        key(app.root, app.form.name_entry, "<Control-e>")
    assert clicked
    assert observed == [
        [("a.docx", False, True, False), ("b.docx", True, False, False)],
        [("a.docx", False, True, False), ("b.docx", False, True, False)],
    ], observed
    assert len(list(target.glob("*.docx"))) == 2


def main():
    with TemporaryDirectory(prefix="word-support-ui-") as directory:
        scratch = Path(directory)
        home = scratch / "workspace"
        make_fixture(home)
        with patch.dict(os.environ, WORD_SUPPORT_HOME=str(home)):
            from src.services.storage_service import Store
            from src.ui import app as ui

            for scale in (100, 125, 150):
                root = tk.Tk()
                root.attributes("-alpha", 0.0)
                root.tk.call("tk", "scaling", 96 * scale / 7200)
                failures = []
                root.report_callback_exception = lambda kind, error, trace: failures.append(error)
                storage = Store(scratch / str(scale) / "data.json")
                with patch.object(ui, "Store", return_value=storage):
                    desktop = ui.App(root)
                width = min(900, root.winfo_screenwidth() - 40)
                height = min(520, root.winfo_screenheight() - 80)
                root.geometry(f"{width}x{height}")
                root.update()
                try:
                    keyboard_check(desktop, scale)
                    dialog_check(desktop, scale)
                    if scale == 100:
                        cancel_import(desktop, scratch)
                        stop_and_resume_export(desktop, scratch)
                    suggestion = desktop.form.widgets["Họ và tên"][1]
                    suggestion._show(["Nguyễn thử"])
                    suggestion._schedule_hide()
                    timer = suggestion._hide_timer
                    assert timer and timer in root.tk.splitlist(root.tk.call("after", "info"))
                    suggestion.hide()
                    assert timer not in root.tk.splitlist(root.tk.call("after", "info"))
                    assert not failures, failures
                    desktop.on_close()
                finally:
                    desktop.executor.shutdown(wait=True)
                    try:
                        root.destroy()
                    except tk.TclError:
                        pass
                print(f"OK Tk {scale}%: bàn phím, hộp thoại, cuộn khi nhận focus và bản nháp")


if __name__ == "__main__":
    main()
