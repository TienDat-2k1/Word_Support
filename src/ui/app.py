"""Cửa sổ chính: ghép 3 panel lại và điều phối (xuất file, trạng thái, đóng app)."""
import os
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from tkinter import ttk, messagebox, filedialog, font

from src.config import APP_TITLE
from src.services.export_service import check_export, export_batch
from src.services.storage_service import Store
from src.services.task_service import TaskCancelled
from src.ui.backup_dialog import restore_from_backup, save_backup
from src.ui.export_dialog import show_export_results, show_template_checks
from src.ui.form_panel import FormPanel
from src.ui.records_panel import RecordsPanel
from src.ui.templates_panel import TemplatesPanel
from src.ui.task_dialog import wait_for_task
from src.ui.widgets import ScrollFrame, fit_window


class App:
    def __init__(self, root):
        self.root = root
        self.store = Store()
        self.status_var = tk.StringVar(value="")
        self.executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="word-support")

        menu = tk.Menu(root)
        record_menu = tk.Menu(menu, tearoff=False)
        for label, accelerator, action in (
            ("Tìm hồ sơ", "Ctrl+O", lambda: self.records.search_entry.focus_set()),
            ("Hồ sơ mới", "Ctrl+N", lambda: self.records.new_record()),
            ("Lưu hồ sơ", "Ctrl+S", lambda: self.records.save_record()),
            ("Nhập Excel/CSV…", "Ctrl+I", lambda: self.records.import_records()),
            ("Xuất Word…", "Ctrl+E", self.export),
            ("Chuyển vùng thao tác", "F6", lambda: self.cycle_focus(1)),
        ):
            record_menu.add_command(label=label, accelerator=accelerator, command=action)
        menu.add_cascade(label="Hồ sơ", menu=record_menu)
        data_menu = tk.Menu(menu, tearoff=False)
        data_menu.add_command(label="Tạo bản sao lưu…", command=lambda: save_backup(self))
        data_menu.add_command(label="Khôi phục từ bản sao…", command=lambda: restore_from_backup(self))
        menu.add_cascade(label="Dữ liệu", menu=data_menu)
        root.configure(menu=menu)
        root.title(APP_TITLE)
        fit_window(root, 1220, 700, 900, 520)
        style = ttk.Style(root)
        style.configure("Export.TButton", padding=(14, 8))
        style.configure("Workspace.TLabelframe", padding=10)
        self.section_font = font.nametofont("TkDefaultFont", root=root).copy()
        self.section_font.configure(weight="bold")
        style.configure("Workspace.TLabelframe.Label", font=self.section_font)
        style.configure("Status.TLabel", padding=(12, 7))

        # thanh trạng thái pack trước để luôn có chỗ ở đáy cửa sổ
        ttk.Label(root, textvariable=self.status_var, anchor="w",
                  style="Status.TLabel").pack(side="bottom", fill="x")
        ttk.Separator(root).pack(side="bottom", fill="x")

        main = ttk.Frame(root, padding=12)
        main.pack(fill="both", expand=True)
        main.columnconfigure(1, weight=1)
        main.rowconfigure(0, weight=1)

        self.records = RecordsPanel(main, self)
        self.form = FormPanel(main, self)
        self.templates = TemplatesPanel(main, self)
        self.records.grid(row=0, column=0, sticky="ns", padx=(0, 8))
        self.form.grid(row=0, column=1, sticky="nsew", padx=(0, 8))
        self.templates.grid(row=0, column=2, sticky="ns")

        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            root.bind_all(ev, self._wheel)
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.bind_all("<FocusIn>", self._reveal_focus, add="+")
        for key, action in (
            ("<Control-o>", self.records.search_entry.focus_set),
            ("<Control-n>", self.records.new_record),
            ("<Control-s>", self.records.save_record),
            ("<Control-i>", self.records.import_records),
            ("<Control-e>", self.export),
            ("<F6>", lambda: self.cycle_focus(1)),
            ("<Shift-F6>", lambda: self.cycle_focus(-1)),
        ):
            root.bind(key, self._shortcut(action))

        self.templates.refresh_templates()
        self.records.refresh_list()
        self.records.search_entry.focus_set()
        if self.store.load_error:
            messagebox.showwarning("Không đọc được hồ sơ", self.store.load_error, parent=root)
            self.status("Có lỗi dữ liệu. Vui lòng kiểm tra file hồ sơ.")

    # ---- tiện ích chung
    def status(self, msg):
        self.status_var.set(msg)

    def _wheel(self, event):
        """Chuyển cuộn chuột tới ScrollFrame đang được trỏ vào."""
        try:
            w = self.root.winfo_containing(event.x_root, event.y_root)
        except Exception:
            return
        while w is not None:
            if isinstance(w, ScrollFrame):
                w.scroll(event)
                return
            w = getattr(w, "master", None)

    def _reveal_focus(self, event):
        widget = event.widget
        container = getattr(widget, "master", None)
        while container is not None:
            if isinstance(container, ScrollFrame):
                if widget.winfo_toplevel() == container.winfo_toplevel():
                    container.reveal(widget)
                return
            container = getattr(container, "master", None)

    def _shortcut(self, action):
        def invoke(_event):
            if self.root.grab_current() is None:
                action()
            return "break"
        return invoke

    def cycle_focus(self, step):
        targets = [(self.records, self.records.search_entry),
                   (self.form, self.form.name_entry),
                   (self.templates, self.templates.search_entry)]
        focused = str(self.root.focus_get())
        current = next((i for i, (panel, _) in enumerate(targets)
                        if focused.startswith(str(panel) + ".")), None)
        index = (current + step) % len(targets) if current is not None else (0 if step > 0 else -1)
        targets[index][1].focus_set()

    def run_task(self, label, func, *args, stop=None):
        return wait_for_task(self.root, self.executor, label, func, args, stop)

    # ---- xuất Word
    def export(self):
        names = self.templates.ticked_names()
        if not names:
            messagebox.showinfo("Chưa chọn biểu mẫu", "Hãy tick chọn ít nhất một biểu mẫu để xuất.")
            return
        values = self.form.collect_values()
        pending, results = names, {}
        out_dir = None
        while pending:
            try:
                reports = self.run_task("Đang kiểm tra biểu mẫu…", check_export, pending, values,
                                        stop="cancel")
            except TaskCancelled:
                self.status("Đã hủy kiểm tra biểu mẫu trước khi xuất.")
                return
            if any(report.issues or report.missing for report in reports.values()):
                if not show_template_checks(self.root, reports, confirm=True):
                    return
            approved = {name: report.missing for name, report in reports.items()}
            if out_dir is None:
                out_dir = filedialog.askdirectory(
                    title="Chọn thư mục lưu file Word", parent=self.root,
                    initialdir=self.store.out_dir or os.path.expanduser("~"))
                if not out_dir:
                    return
                saved = self.records.save_record(silent=True)
                record_name = self.form.record_name.strip() or "HoSo"
                notice = ""
                if not saved and (self.form.record_name.strip() or any(values.values())):
                    notice = "Hồ sơ chưa được lưu. Dùng nút Lưu hồ sơ để xem chi tiết."
            attempt = self.run_task("Đang xuất biểu mẫu Word…", export_batch,
                                    pending, values, record_name, out_dir, approved,
                                    stop="between_files")
            results.update((row.name, row) for row in attempt)
            self.store.out_dir = out_dir
            complete = list(results.values())
            done = sum(row.path is not None for row in complete)
            stopped = sum(row.stopped for row in complete)
            errors = sum(row.error is not None for row in complete)
            self.status(f"Đã xuất {done}/{len(complete)} mẫu Word. {errors} lỗi, {stopped} chưa xuất.")
            pending = show_export_results(self.root, complete, out_dir, self.templates.open_template, notice)

    def on_close(self):
        if self.root.grab_current() is not None or not self.records.can_leave():
            return
        self.store.ticked = self.templates.ticked_names()
        if not self.store.load_error:
            try:
                self.store.save()
            except OSError as exc:
                if not messagebox.askyesno("Không lưu được thiết lập", f"{exc}\nVẫn thoát?",
                                           parent=self.root):
                    return
        self.executor.shutdown(wait=False)
        self.root.destroy()


def run_gui():
    root = tk.Tk()
    App(root)
    root.mainloop()
