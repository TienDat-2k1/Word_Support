"""Cửa sổ chính: ghép 3 panel lại và điều phối (xuất file, trạng thái, đóng app)."""
import os
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from tkinter import ttk, messagebox, filedialog

from src.config import APP_TITLE
from src.services.export_service import export_documents
from src.services.storage_service import Store
from src.ui.form_panel import FormPanel
from src.ui.records_panel import RecordsPanel
from src.ui.templates_panel import TemplatesPanel
from src.ui.widgets import ScrollFrame
from src.utils.file_utils import open_path


class App:
    def __init__(self, root):
        self.root = root
        self.store = Store()
        self.status_var = tk.StringVar(value="")
        self.executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="word-support")

        root.title(APP_TITLE)
        root.geometry("1220x700")
        root.minsize(900, 520)
        style = ttk.Style(root)
        style.configure("Export.TButton", padding=(14, 8))
        style.configure("Workspace.TLabelframe", padding=10)
        style.configure("Workspace.TLabelframe.Label", font=("TkDefaultFont", 10, "bold"))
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
        root.bind("<Control-s>", self._save_shortcut)

        self.templates.refresh_templates()
        self.records.refresh_list()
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

    def run_task(self, label, func, *args):
        """Giữ vòng lặp Tk hoạt động trong khi xử lý file ở luồng nền."""
        dialog = tk.Toplevel(self.root)
        dialog.title(APP_TITLE)
        dialog.transient(self.root)
        dialog.resizable(False, False)
        dialog.protocol("WM_DELETE_WINDOW", lambda: None)
        frame = ttk.Frame(dialog, padding=18)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=label).pack(anchor="w")
        bar = ttk.Progressbar(frame, mode="indeterminate", length=300)
        bar.pack(fill="x", pady=(10, 0))
        bar.start()
        future = self.executor.submit(func, *args)

        def poll():
            if future.done():
                bar.stop()
                dialog.destroy()
            else:
                dialog.after(80, poll)

        dialog.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dialog.winfo_reqwidth()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dialog.winfo_reqheight()) // 2
        dialog.geometry(f"{x:+d}{y:+d}")
        dialog.grab_set()
        dialog.after(0, poll)
        self.root.wait_window(dialog)
        return future.result()

    # ---- xuất Word
    def export(self):
        names = self.templates.ticked_names()
        if not names:
            messagebox.showinfo("Chưa chọn biểu mẫu", "Hãy tick chọn ít nhất một biểu mẫu để xuất.")
            return
        vals = self.form.collect_values()
        empty = [f for f in self.templates.needed_fields() if not vals.get(f)]
        if empty:
            shown = "\n- ".join(empty[:10]) + ("\n- …" if len(empty) > 10 else "")
            if not messagebox.askyesno(
                    "Còn trường trống",
                    f"Còn {len(empty)} trường chưa nhập:\n- {shown}\n\nVẫn xuất (để trống)?"):
                return
        out_dir = filedialog.askdirectory(
            title="Chọn thư mục lưu file Word",
            initialdir=self.store.out_dir or os.path.expanduser("~"))
        if not out_dir:
            return
        saved = self.records.save_record(silent=True)
        rec_name = self.form.record_name.strip() or "HoSo"
        done, errors = self.run_task("Đang xuất biểu mẫu Word…", export_documents,
                                     names, vals, rec_name, out_dir)
        self.store.out_dir = out_dir
        msg = f"Đã xuất {len(done)} file vào:\n{out_dir}"
        if not saved and (self.form.record_name.strip() or any(vals.values())):
            msg += "\n\nHồ sơ chưa được lưu. Dùng nút Lưu hồ sơ để xem chi tiết."
        if errors:
            msg += "\n\nLỗi:\n" + "\n".join(errors)
            messagebox.showwarning("Xuất xong (có lỗi)", msg)
        elif messagebox.askyesno("Xuất xong", msg + "\n\nMở thư mục này?"):
            open_path(out_dir)
        self.status(f"Đã xuất {len(done)} file.")

    def _save_shortcut(self, _event):
        if self.root.grab_current() is None:
            self.records.save_record()
        return "break"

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
