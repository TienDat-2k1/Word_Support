"""Cột giữa: ô nhập thông tin (chỉ hiện các trường của biểu mẫu đã tick)."""
import tkinter as tk
from tkinter import ttk

from src.services.word_service import is_date_field, normalize_date
from src.ui.widgets import ScrollFrame, AutoEntry


class FormPanel(ttk.LabelFrame):
    def __init__(self, master, app):
        super().__init__(master, text="Thông tin hồ sơ", style="Workspace.TLabelframe")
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
            text="Chọn biểu mẫu để hiện các trường cần nhập.",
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
        """Đăng ký trường. Chỉ tạo widget khi người dùng cần nhập."""
        for fields in templates.values():
            for field in fields:
                if field not in self.vars:
                    self.vars[field] = tk.StringVar()

    def _field_widgets(self, field):
        if field not in self.widgets:
            label = ttk.Label(self.scroll.inner, text=field, wraplength=190)
            variable = self.vars[field]
            entry = AutoEntry(self.scroll.inner, variable,
                              lambda text: self.app.store.suggestions(field, text))
            if is_date_field(field):
                entry.bind("<FocusOut>", lambda event: variable.set(normalize_date(variable.get())),
                           add="+")
            self.widgets[field] = label, entry
        return self.widgets[field]

    def apply_visibility(self, needed):
        """Chỉ hiện các trường trong danh sách `needed`, theo đúng thứ tự."""
        visible = set(needed)
        for f, (lbl, ent) in self.widgets.items():
            if f not in visible:
                lbl.grid_remove()
                ent.grid_remove()
        if needed:
            self.hint.grid_remove()
        else:
            self.hint.grid(row=0, column=0, columnspan=2, sticky="w", padx=6, pady=12)
        for r, f in enumerate(needed):
            lbl, ent = self._field_widgets(f)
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
