"""Cột trái: danh sách hồ sơ đã lưu."""
import tkinter as tk
from tkinter import ttk, messagebox

from src.utils.text_utils import fold


class RecordsPanel(ttk.LabelFrame):
    def __init__(self, master, app):
        super().__init__(master, text="① Hồ sơ đã lưu", padding=6)
        self.app = app
        self.cur_idx = None   # chỉ số hồ sơ đang mở (None = hồ sơ mới)
        self.view = []        # ánh xạ dòng listbox -> chỉ số hồ sơ
        self.search_var = tk.StringVar()

        ttk.Label(self, text="Tìm:").pack(anchor="w")
        ttk.Entry(self, textvariable=self.search_var).pack(fill="x", pady=(0, 6))
        lbf = ttk.Frame(self)
        lbf.pack(fill="both", expand=True)
        self.lb = tk.Listbox(lbf, width=28, exportselection=False, activestyle="none")
        sb = ttk.Scrollbar(lbf, orient="vertical", command=self.lb.yview)
        self.lb.configure(yscrollcommand=sb.set)
        self.lb.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.lb.bind("<<ListboxSelect>>", self.pick_record)
        self.search_var.trace_add("write", lambda *_: self.refresh_list())

        bf = ttk.Frame(self)
        bf.pack(fill="x", pady=(6, 0))
        ttk.Button(bf, text="Hồ sơ mới", command=self.new_record).pack(
            side="left", expand=True, fill="x", padx=(0, 2))
        ttk.Button(bf, text="Xóa", command=self.delete_record).pack(
            side="left", expand=True, fill="x", padx=(2, 0))

    @property
    def store(self):
        return self.app.store

    def refresh_list(self):
        q = fold(self.search_var.get().strip())
        self.lb.delete(0, "end")
        self.view = []
        for i, r in enumerate(self.store.records):
            if q and q not in fold(r.get("name", "")):
                continue
            self.lb.insert("end", r.get("name", ""))
            self.view.append(i)
        if self.cur_idx in self.view:
            self.lb.selection_set(self.view.index(self.cur_idx))

    def pick_record(self, _e=None):
        sel = self.lb.curselection()
        if not sel:
            return
        idx = self.view[sel[0]]
        rec = self.store.records[idx]
        self.cur_idx = idx
        self.app.form.record_name = rec.get("name", "")
        self.app.form.set_values(rec.get("values", {}))
        self.app.status(f"Đã mở hồ sơ “{rec.get('name', '')}”.")

    def new_record(self):
        self.cur_idx = None
        self.app.form.record_name = ""
        self.app.form.clear_values()
        self.lb.selection_clear(0, "end")
        self.app.status("Hồ sơ mới.")

    def delete_record(self):
        if self.cur_idx is None:
            messagebox.showinfo("Chưa chọn", "Hãy chọn một hồ sơ trong danh sách bên trái.")
            return
        name = self.store.records[self.cur_idx].get("name", "")
        if not messagebox.askyesno("Xóa hồ sơ", f"Xóa hồ sơ “{name}”?"):
            return
        del self.store.records[self.cur_idx]
        self.store.save()
        self.cur_idx = None
        self.new_record()
        self.refresh_list()

    def save_record(self, silent=False):
        form = self.app.form
        vals = form.collect_values()
        name = form.record_name.strip()
        if not name:  # tự đặt tên: ưu tiên ô "Họ và tên", không có thì ô đầu tiên có dữ liệu
            fs = [f for f in self.app.templates.needed_fields() if vals.get(f)]
            pick = next((f for f in fs if fold(f) in ("ho va ten", "ho ten")), None)
            name = vals[pick] if pick else (vals[fs[0]] if fs else "")
        if not name:
            if not silent:
                messagebox.showwarning("Thiếu tên", "Hãy nhập tên hồ sơ (hoặc điền thông tin).")
            return False
        form.record_name = name
        idx = self.cur_idx
        if idx is None:
            dup = next((i for i, r in enumerate(self.store.records)
                        if r.get("name") == name), None)
            if dup is not None:
                if not silent and not messagebox.askyesno(
                        "Trùng tên", f"Đã có hồ sơ “{name}”. Ghi đè?"):
                    return False
                idx = dup
        rec = {"name": name, "values": {f: v for f, v in vals.items() if v}}
        if idx is None:
            self.store.records.append(rec)
            idx = len(self.store.records) - 1
        else:
            self.store.records[idx] = rec
        for f, v in vals.items():
            self.store.add_history(f, v)
        self.store.save()
        self.cur_idx = idx
        self.search_var.set("")
        self.refresh_list()
        self.app.status(f"Đã lưu hồ sơ “{name}”.")
        return True
