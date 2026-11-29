"""Cột giữa hiển thị thông tin của hồ sơ và trường cần điền."""
import tkinter as tk
from tkinter import ttk

from src.services.word_service import is_date_field, normalize_date, parse_date
from src.ui.widgets import ScrollFrame, AutoEntry


class FormPanel(ttk.LabelFrame):
    def __init__(self, master, app):
        super().__init__(master, text="Thông tin hồ sơ", style="Workspace.TLabelframe")
        self.app = app
        self.vars = {}
        self.widgets = {}
        self.visible_fields = []
        self.date_fields = set()
        self.field_errors = {}
        self.name_var = tk.StringVar()

        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        top = ttk.Frame(self)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        top.columnconfigure(1, weight=1)
        ttk.Label(top, text="Tên hồ sơ").grid(row=0, column=0, sticky="w")
        self.name_entry = ttk.Entry(top, textvariable=self.name_var, width=18)
        self.name_entry.grid(row=0, column=1, sticky="ew", padx=6)
        self.save_button = ttk.Button(top, text="Lưu hồ sơ", command=self._save)
        self.save_button.grid(row=0, column=2)
        self.name_error = ttk.Label(top, foreground="#8b2222", wraplength=230)
        self.name_error.grid(row=1, column=1, columnspan=2, sticky="w", padx=6)
        self.name_error.grid_remove()
        self.name_var.trace_add("write", lambda *_: self._clear_name_error())
        self._bind_traversal(self.name_entry)
        self._bind_traversal(self.save_button)
        self.name_entry.bind("<Return>", self._next_field)
        self.save_button.bind("<Return>", self._save)

        self.scroll = ScrollFrame(self)
        self.scroll.grid(row=1, column=0, sticky="nsew")
        self.scroll.inner.columnconfigure(1, weight=1)
        self.hint = ttk.Label(self.scroll.inner, text="Chọn biểu mẫu để hiện các trường cần nhập.",
                              justify="left", foreground="#666", wraplength=235)

    @property
    def record_name(self):
        return self.name_var.get()

    @record_name.setter
    def record_name(self, value):
        self.name_var.set(value)

    def _save(self, _event=None):
        self.app.records.save_record()
        return "break"

    def focus_name(self):
        self.name_entry.focus_set()

    def show_name_error(self, message):
        self.name_error.configure(text=message)
        self.name_error.grid()
        self.name_entry.state(["invalid"])
        self.focus_name()

    def _clear_name_error(self):
        self.name_error.grid_remove()
        self.name_entry.state(["!invalid"])

    def _bind_traversal(self, entry):
        entry.bind("<Tab>", self._next_field)
        entry.bind("<Shift-Tab>", self._previous_field)
        entry.bind("<ISO_Left_Tab>", self._previous_field)

    def _next_field(self, event):
        return self._move_focus(event.widget, 1)

    def _previous_field(self, event):
        return self._move_focus(event.widget, -1)

    def _move_focus(self, widget, step):
        order = [self.name_entry, *(self.widgets[name][1] for name in self.visible_fields),
                 self.save_button]
        if widget in order:
            index = order.index(widget) + step
            if 0 <= index < len(order):
                order[index].focus_set()
            else:
                self.app.cycle_focus(step)
        return "break"

    def ensure_fields(self, templates):
        """Đăng ký trường, tạo ô khi trường được hiển thị."""
        for fields in templates.values():
            for field in fields:
                if field not in self.vars:
                    self.vars[field] = tk.StringVar()

    def _field_widgets(self, field):
        if field not in self.widgets:
            label = ttk.Label(self.scroll.inner, text=field, wraplength=160)
            variable = self.vars[field]
            entry = AutoEntry(self.scroll.inner, variable,
                              lambda text: self.app.store.suggestions(field, text),
                              advance=self._next_field, width=16)
            self.widgets[field] = label, entry
            self.field_errors[field] = ttk.Label(self.scroll.inner, foreground="#8b2222", wraplength=230)
            self._bind_traversal(entry)
            entry.bind("<FocusOut>", lambda event: self._check_field(field), add="+")
            variable.trace_add("write", lambda *_: self._clear_field_error(field))
        return self.widgets[field]

    def apply_visibility(self, needed, date_fields=()):
        self.visible_fields = list(needed)
        self.date_fields = set(date_fields)
        visible = set(needed)
        for field, (label, entry) in self.widgets.items():
            if field not in visible:
                label.grid_remove()
                entry.grid_remove()
                self._clear_field_error(field)
        if needed:
            self.hint.grid_remove()
        else:
            self.hint.grid(row=0, column=0, columnspan=2, sticky="w", padx=6, pady=12)
        for row, field in enumerate(needed):
            label, entry = self._field_widgets(field)
            label.grid(row=2 * row, column=0, sticky="w", padx=(4, 8), pady=4)
            entry.grid(row=2 * row, column=1, sticky="ew", padx=(0, 6), pady=4)
            self.field_errors[field].grid(row=2 * row + 1, column=1, sticky="w", padx=(0, 6))
            self._clear_field_error(field)
            self._show_date_issue(field)

    def _clear_field_error(self, field):
        self.field_errors[field].grid_remove()
        self.widgets[field][1].state(["!invalid"])

    def _check_field(self, field):
        if is_date_field(field):
            variable = self.vars[field]
            value = normalize_date(variable.get())
            if variable.get() != value:
                variable.set(value)
        self._show_date_issue(field)

    def _show_date_issue(self, field):
        value = self.vars[field].get().strip()
        if field in self.date_fields and value and parse_date(value) is None:
            label = self.field_errors[field]
            label.configure(text="Nhập ngày hợp lệ theo dạng dd/mm/yyyy.")
            label.grid()
            self.widgets[field][1].state(["invalid"])

    def collect_values(self):
        values = {}
        for field, var in self.vars.items():
            value = var.get().strip()
            values[field] = normalize_date(value) if is_date_field(field) else value
        return values

    def set_values(self, values):
        for field, var in self.vars.items():
            var.set(values.get(field, ""))
        for field in self.visible_fields:
            self._show_date_issue(field)

    def clear_values(self):
        self.set_values({})
