"""Cột giữa: ô nhập thông tin (chỉ hiện các trường của biểu mẫu đã tick)."""
import tkinter as tk
from tkinter import ttk

from src.services.word_service import is_date_field, normalize_date
from src.ui.widgets import ScrollFrame, AutoEntry


class FormPanel(ttk.LabelFrame):
    def __init__(self, master, app):
        super().__init__(master, text="② Nhập thông tin", padding=6)
        self.app = app
        self.vars = {}      # trường -> StringVar
        self.widgets = {}   # trường -> (label, entry)
        self.name_var = tk.StringVar()

        self.columnconfigure(1, weight=1)
        self.rowconfigure(1, weight=1)
        top = ttk.Frame(self)
        top.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        top.columnconfigure(1, weight=1)
        ttk.Label(top, text="Tên hồ sơ:").grid(row=0, column=0, sticky="w")
        ttk.Entry(top, textvariable=self.name_var).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(top, text="💾 Lưu hồ sơ",
                   command=lambda: self.app.records.save_record()).grid(row=0, column=2)

        self.scroll = ScrollFrame(self)
        self.scroll.grid(row=1, column=0, columnspan=2, sticky="nsew")
        self.scroll.inner.columnconfigure(1, weight=1)
        self.hint = ttk.Label(
            self.scroll.inner,
            text="← Hãy tick chọn biểu mẫu ở cột bên phải,\nphần mềm sẽ hiện đúng các ô cần nhập.",
            justify="left", foreground="#666")

    # ---- tên hồ sơ
    @property
    def record_name(self):
        return self.name_var.get()

    @record_name.setter
    def record_name(self, value):
        self.name_var.set(value)

    # ---- tạo / hiện / ẩn ô nhập
    def ensure_fields(self, templates):
        """templates: {tên mẫu: [trường]}. Tạo ô nhập cho mọi trường chưa có."""
        for fields in templates.values():
            for f in fields:
                if f not in self.vars:
                    self.vars[f] = tk.StringVar()
                if f not in self.widgets:
                    lbl = ttk.Label(self.scroll.inner, text=f)
                    ent = AutoEntry(
                        self.scroll.inner, self.vars[f],
                        lambda text, f=f: self.app.store.suggestions(f, text))
                    if is_date_field(f):  # rời ô -> tự chuẩn hóa dd/mm/yyyy
                        ent.bind(
                            "<FocusOut>",
                            lambda e, f=f: self.vars[f].set(normalize_date(self.vars[f].get())),
                            add="+")
                    self.widgets[f] = (lbl, ent)

    def apply_visibility(self, needed):
        """Chỉ hiện các trường trong danh sách `needed`, theo đúng thứ tự."""
        for f, (lbl, ent) in self.widgets.items():
            if f not in needed:
                lbl.grid_remove()
                ent.grid_remove()
        if needed:
            self.hint.grid_remove()
        else:
            self.hint.grid(row=0, column=0, columnspan=2, sticky="w", padx=6, pady=12)
        for r, f in enumerate(needed):
            lbl, ent = self.widgets[f]
            lbl.grid(row=r, column=0, sticky="w", padx=(4, 8), pady=4)
            ent.grid(row=r, column=1, sticky="ew", padx=(0, 6), pady=4)

    # ---- đọc / ghi giá trị
    def collect_values(self):
        out = {}
        for f, v in self.vars.items():
            val = v.get().strip()
            out[f] = normalize_date(val) if is_date_field(f) else val
        return out

    def set_values(self, values):
        for f, var in self.vars.items():
            var.set(values.get(f, ""))

    def clear_values(self):
        for var in self.vars.values():
            var.set("")
