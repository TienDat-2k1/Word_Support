"""Hộp thoại ghép cột trong file Excel/CSV với trường của biểu mẫu."""
import tkinter as tk
from tkinter import ttk

from src.services.import_service import (
    TARGET_NAME, apply_suggestions, column_label, sample_values, suggest_fields, validate_mapping)
from src.ui.widgets import ScrollFrame, fit_window, wrap_to_window

LABEL_SKIP = "(Bỏ qua cột này)"
LABEL_NAME = "★ Tên hồ sơ"


class MappingDialog:
    def __init__(self, parent, table, known_fields, focus_fields, mapping, filename):
        self.table = table
        self.focus = list(focus_fields)              # trường của các biểu mẫu đang tick
        self.cols = [i for i, h in enumerate(table.headers) if h.strip()]
        self.sugg = suggest_fields(table, mapping, known_fields)
        rest = [f for f in known_fields if f not in self.focus]
        self.choices = [LABEL_SKIP, LABEL_NAME] + self.focus + rest
        self.value = None                            # mapping hoặc None nếu hủy
        self.vars = {}

        win = self.win = tk.Toplevel(parent)
        win.title("Ghép cột với trường")
        fit_window(win, 900, 580, 720, 400)
        win.transient(parent)
        win.columnconfigure(0, weight=1)
        win.rowconfigure(1, weight=1)

        instructions = ttk.Label(win, justify="left", wraplength=860, text=(
            f"{filename}\nChọn trường cho từng cột. Cách ghép được lưu sau khi nhập thành công."))
        instructions.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        wrap_to_window(instructions, win)

        self.scroll = ScrollFrame(win)
        self.scroll.grid(row=1, column=0, sticky="nsew", padx=10, pady=4)
        inner = self.scroll.inner
        inner.columnconfigure(1, weight=1)
        for c, text in enumerate(("Cột trong file", "Dữ liệu mẫu", "Ghép với", "Gợi ý")):
            ttk.Label(inner, text=text, font=("", 9, "bold")).grid(
                row=0, column=c, sticky="w", padx=6, pady=(0, 4))
        first_combo = None
        for r, i in enumerate(self.cols, start=1):
            ttk.Label(inner, text=f"{column_label(i)} · {table.headers[i]}", wraplength=140).grid(
                row=r, column=0, sticky="w", padx=6, pady=3)
            ttk.Label(inner, text=sample_values(table, i), wraplength=155, foreground="#666").grid(
                row=r, column=1, sticky="w", padx=6)
            var = tk.StringVar(value=self._label(mapping.get(i)))
            var.trace_add("write", lambda *_: self._update())
            self.vars[i] = var
            combo = ttk.Combobox(inner, textvariable=var, values=self.choices, state="readonly", width=21)
            combo.grid(row=r, column=2, sticky="w", padx=6)
            combo.bind("<FocusIn>", lambda event: self.scroll.reveal(event.widget), add="+")
            if first_combo is None:
                first_combo = combo
            hint = f"→ {self.sugg[i]}" if i in self.sugg and mapping.get(i) is None else ""
            ttk.Label(inner, text=hint, wraplength=115, foreground="#2b7a2b").grid(row=r, column=3, sticky="w", padx=6)

        self.status_var = tk.StringVar()
        status = ttk.Label(win, textvariable=self.status_var, wraplength=860, justify="left")
        status.grid(row=2, column=0, sticky="ew", padx=10, pady=(6, 0))
        wrap_to_window(status, win)
        bar = ttk.Frame(win)
        bar.grid(row=3, column=0, sticky="ew", padx=10, pady=10)
        ttk.Button(bar, text="Dùng các gợi ý", command=self._use_suggestions).pack(side="left")
        ttk.Button(bar, text="Hủy", command=self._cancel).pack(side="right")
        self.next_btn = ttk.Button(bar, text="Tiếp tục →", command=self._ok)
        self.next_btn.pack(side="right", padx=6)

        self._update()
        win.protocol("WM_DELETE_WINDOW", self._cancel)
        win.bind("<Escape>", lambda event: self._cancel())
        win.bind("<Control-Return>", lambda event: self._ok())
        try:
            win.grab_set()
            (first_combo or self.next_btn).focus_set()
        except Exception:
            pass

    # ---- đổi qua lại giữa nhãn hiển thị và đích ghép
    @staticmethod
    def _label(target):
        if target is None:
            return LABEL_SKIP
        return LABEL_NAME if target == TARGET_NAME else target

    @staticmethod
    def _target(label):
        if label == LABEL_SKIP or not label:
            return None
        return TARGET_NAME if label == LABEL_NAME else label

    def _mapping(self):
        return {i: self._target(v.get()) for i, v in self.vars.items()}

    def _update(self):
        mapping = self._mapping()
        errors = validate_mapping(mapping)
        used = {t for t in mapping.values() if t is not None}
        missing = [f for f in self.focus if f not in used]
        if errors:
            self.status_var.set("⚠ " + "; ".join(errors) + ". Mỗi trường chỉ ghép được với một cột.")
        elif missing:
            self.status_var.set("Trường của biểu mẫu đang tick chưa có cột (sẽ để trống): "
                                + ", ".join(missing[:8]) + (" …" if len(missing) > 8 else ""))
        else:
            self.status_var.set("✓ Đã ghép đủ các trường của biểu mẫu đang tick.")
        self.next_btn.configure(state="disabled" if errors else "normal")

    def _use_suggestions(self):
        new = apply_suggestions(self._mapping(), self.sugg)
        for i, t in new.items():
            label = self._label(t)
            if self.vars[i].get() != label:
                self.vars[i].set(label)

    def _ok(self):
        if self.next_btn.instate(["!disabled"]):
            self.value = self._mapping()
            self.win.destroy()

    def _cancel(self):
        self.value = None
        self.win.destroy()


def ask_mapping(parent, table, known_fields, focus_fields, mapping, filename):
    """Trả về mapping {chỉ số cột: đích} hoặc None nếu người dùng hủy."""
    dlg = MappingDialog(parent, table, known_fields, focus_fields, mapping, filename)
    parent.wait_window(dlg.win)
    return dlg.value