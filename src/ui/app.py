"""Cửa sổ chính: ghép 3 panel lại và điều phối (xuất file, trạng thái, đóng app)."""
import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from src.config import APP_TITLE
from src.services.export_service import export_documents
from src.services.storage_service import Store
from src.ui.form_panel import FormPanel
from src.ui.records_panel import RecordsPanel
from src.ui.templates_panel import TemplatesPanel
from src.ui.widgets import ScrollFrame
from src.utils.file_utils import safe_filename, open_path


class App:
    def __init__(self, root):
        self.root = root
        self.store = Store()
        self.status_var = tk.StringVar(value="")

        root.title(APP_TITLE)
        root.geometry("1220x700")
        root.minsize(1000, 520)
        try:
            ttk.Style().configure("Export.TButton", padding=8)
        except Exception:
            pass

        # thanh trạng thái pack trước để luôn có chỗ ở đáy cửa sổ
        ttk.Label(root, textvariable=self.status_var, anchor="w", relief="sunken",
                  padding=(6, 2)).pack(side="bottom", fill="x")

        main = ttk.Frame(root, padding=8)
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

        self.templates.refresh_templates()
        self.records.refresh_list()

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
        self.records.save_record(silent=True)  # lưu luôn hồ sơ + gợi ý
        rec_name = safe_filename(self.form.record_name.strip() or "HoSo")
        done, errors = export_documents(names, vals, rec_name, out_dir)
        self.store.out_dir = out_dir
        self.store.save()
        msg = f"Đã xuất {len(done)} file vào:\n{out_dir}"
        if errors:
            msg += "\n\nLỗi:\n" + "\n".join(errors)
            messagebox.showwarning("Xuất xong (có lỗi)", msg)
        elif messagebox.askyesno("Xuất xong", msg + "\n\nMở thư mục này?"):
            open_path(out_dir)
        self.status(f"Đã xuất {len(done)} file.")

    def on_close(self):
        self.store.ticked = self.templates.ticked_names()
        try:
            self.store.save()
        except OSError:
            pass
        self.root.destroy()


def run_gui():
    root = tk.Tk()
    App(root)
    root.mainloop()
