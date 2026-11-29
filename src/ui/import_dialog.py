"""Bảng xem trước khi nhập hồ sơ từ Excel/CSV: tick từng dòng, chọn cách xử lý trùng tên."""
import tkinter as tk
from tkinter import ttk

from src.services.import_service import (
    DUP_RENAME, DUP_SKIP, DUP_UPDATE, MODE_LABELS, ImportSelection, format_columns_info,
    format_row_issues,
)

from src.ui.widgets import fit_window, wrap_to_window

TICK_ON, TICK_OFF = "☑", "☐"
REMAP = "remap"   # giá trị trả về khi người dùng muốn quay lại bước ghép cột


def show_import_issues(parent, result):
    previous_grab = parent.grab_current()
    win = tk.Toplevel(parent)
    win.title("Báo cáo theo dòng và cột")
    fit_window(win, 720, 390, 480, 300)
    win.transient(parent)
    frame = ttk.Frame(win, padding=10)
    frame.pack(fill="both", expand=True)
    report = tk.Text(frame, wrap="word", padx=6, pady=6)
    scrollbar = ttk.Scrollbar(frame, orient="vertical", command=report.yview)
    report.configure(yscrollcommand=scrollbar.set)
    report.insert("1.0", format_row_issues(result))
    report.configure(state="disabled")
    scrollbar.pack(side="right", fill="y")
    report.pack(side="left", fill="both", expand=True)
    ttk.Button(win, text="Đóng", command=win.destroy).pack(pady=(0, 10))
    win.bind("<Escape>", lambda event: win.destroy())
    win.grab_set()
    report.focus_set()
    parent.wait_window(win)
    if previous_grab is not None and previous_grab.winfo_exists():
        previous_grab.grab_set()


class ImportDialog:
    def __init__(self, parent, result, existing_names, filename, revision):
        self.existing = list(existing_names)
        self.sel = ImportSelection(result.records, self.existing)
        self.value = None
        self.revision = revision
        self.plan = ()
        self._last = {}

        win = self.win = tk.Toplevel(parent)
        win.title("Xem trước khi nhập hồ sơ")
        fit_window(win, 1000, 670, 760, 500)
        win.transient(parent)
        win.columnconfigure(0, weight=1)
        win.rowconfigure(2, weight=1)

        info = f"File: {filename}  —  {len(result.records)} dòng có thể nhập\n" + format_columns_info(result)
        info_label = ttk.Label(win, text=info, justify="left", wraplength=940)
        info_label.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        wrap_to_window(info_label, win)

        bar = ttk.Frame(win)
        bar.grid(row=1, column=0, sticky="ew", padx=10)
        ttk.Button(bar, text="Chọn tất cả", command=lambda: self._set_all(True)).pack(side="left")
        ttk.Button(bar, text="Bỏ chọn tất cả", command=lambda: self._set_all(False)).pack(
            side="left", padx=4)
        ttk.Button(bar, text="Chỉ chọn hồ sơ mới", command=self._new_only).pack(side="left")
        ttk.Button(bar, text="↺ Ghép lại cột…", command=self._remap).pack(side="right")
        if result.issues:
            ttk.Button(bar, text=f"Báo cáo dòng/cột ({len(result.issues)})",
                       command=lambda: show_import_issues(win, result)).pack(side="right", padx=4)

        cols = ("tick", "stt", "name", "status", "data", "action")
        box = ttk.Frame(win)
        box.grid(row=2, column=0, sticky="nsew", padx=10, pady=6)
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(box, columns=cols, show="headings", selectmode="extended")
        for c, text, w, anchor, stretch in (
                ("tick", "✔", 40, "center", False), ("stt", "Dòng tệp", 64, "center", False),
                ("name", "Tên hồ sơ", 200, "w", False), ("status", "Tình trạng", 100, "w", False),
                ("data", "Dữ liệu (3 trường đầu)", 300, "w", True), ("action", "Sẽ làm", 230, "w", False)):
            self.tree.heading(c, text=text)
            self.tree.column(c, width=w, anchor=anchor, stretch=stretch)
        ysb = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(box, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<space>", self._on_space)

        mode_box = ttk.LabelFrame(win, text="Khi tên hồ sơ đã tồn tại", padding=6)
        mode_box.grid(row=3, column=0, sticky="ew", padx=10)
        self.mode = tk.StringVar(value=DUP_SKIP)
        for m in (DUP_SKIP, DUP_UPDATE, DUP_RENAME):
            ttk.Radiobutton(mode_box, text=MODE_LABELS[m], value=m, variable=self.mode,
                            command=self._refresh).pack(anchor="w")

        self.accept_scope = tk.BooleanVar(value=not result.scope_notice)
        if result.scope_notice:
            scope = ttk.Frame(win)
            scope.grid(row=4, column=0, sticky="ew", padx=10, pady=(8, 0))
            scope_label = ttk.Label(scope, text=result.scope_notice, wraplength=720, justify="left")
            scope_label.pack(anchor="w")
            wrap_to_window(scope_label, win)
            ttk.Checkbutton(scope, text="Tôi xác nhận chỉ nhập phần đã đọc và xem trước",
                            variable=self.accept_scope, command=self._update_summary).pack(anchor="w")
        self.summary_var = tk.StringVar()
        ttk.Label(win, textvariable=self.summary_var, font=("", 10, "bold")).grid(
            row=5, column=0, sticky="w", padx=10, pady=(8, 0))
        btns = ttk.Frame(win)
        btns.grid(row=6, column=0, sticky="e", padx=10, pady=10)
        self.ok_btn = ttk.Button(btns, text="Nhập", command=self._ok)
        self.ok_btn.pack(side="left", padx=4)
        ttk.Button(btns, text="Hủy", command=self._cancel).pack(side="left")

        for i, (line, rec) in enumerate(zip(result.row_numbers, result.records, strict=True)):
            data = " · ".join(list(rec["values"].values())[:3])
            self.tree.insert("", "end", iid=str(i), values=(TICK_ON, line, rec["name"], "", data, ""))
        self._refresh()

        win.protocol("WM_DELETE_WINDOW", self._cancel)
        win.bind("<Escape>", lambda event: self._cancel())
        win.bind("<Control-Return>", lambda event: self._ok())
        try:
            win.grab_set()
            self.tree.focus_set()
        except Exception:
            pass

    # ---- cập nhật hiển thị
    def _refresh(self):
        self.plan = self.sel.plan(self.mode.get(), self.existing)
        for i, item in enumerate(self.plan):
            iid = str(i)
            status = "—" if item is None else ("Mới" if item[0] == "add" else "Trùng tên")
            now = (TICK_ON if self.sel.checked[i] else TICK_OFF, ImportSelection.action_text(item), status)
            if self._last.get(iid) != now:
                self.tree.set(iid, "tick", now[0])
                self.tree.set(iid, "action", now[1])
                self.tree.set(iid, "status", now[2])
                self._last[iid] = now
        self._update_summary()

    def _update_summary(self):
        self.summary_var.set(ImportSelection.summary(self.plan, len(self.sel)))
        n = ImportSelection.effective(self.plan)
        enabled = n > 0 and self.accept_scope.get()
        self.ok_btn.configure(text=f"Áp dụng {n} dòng", state="normal" if enabled else "disabled")

    def _set_all(self, flag):
        self.sel.set_all(flag)
        self._refresh()

    def _new_only(self):
        self.sel.select_new_only()
        self._refresh()

    def _toggle(self, i):
        self.sel.toggle(i)
        self._refresh()

    # ---- sự kiện bảng
    def _on_click(self, e):
        if self.tree.identify_region(e.x, e.y) != "cell" or self.tree.identify_column(e.x) != "#1":
            return
        iid = self.tree.identify_row(e.y)
        if iid:
            self._toggle(int(iid))
            return "break"

    def _on_space(self, e):
        rows = [int(x) for x in self.tree.selection()]
        if rows:
            self.sel.set_checked(rows, not self.sel.checked[rows[0]])
            self._refresh()
        return "break"

    # ---- kết thúc
    def _ok(self):
        if self.accept_scope.get() and ImportSelection.effective(self.plan):
            self.value = self.sel.confirm(self.plan, self.revision)
            self.win.destroy()

    def _remap(self):
        self.value = REMAP
        self.win.destroy()

    def _cancel(self):
        self.value = None
        self.win.destroy()


def ask_import(parent, result, existing_names, filename, revision):
    """Trả kế hoạch đã xác nhận, yêu cầu ghép lại cột hoặc hủy."""
    dlg = ImportDialog(parent, result, existing_names, filename, revision)
    parent.wait_window(dlg.win)
    return dlg.value
