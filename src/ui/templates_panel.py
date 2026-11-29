"""Cột phải: danh sách biểu mẫu theo nhóm, tick chọn, thêm/xóa/chuyển nhóm."""
import os
import shutil
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from src.config import TEMPLATE_DIR
from src.services.converter_service import convert_doc_to_docx
from src.services.export_service import check_export
from src.services.task_service import TaskCancelled
from src.services.template_service import (
    scan_template_reports, tpl_folder, tpl_path, tpl_group, tpl_title)
from src.services.template_validation_service import inspect_template
from src.ui.dialogs import ask_group
from src.ui.export_dialog import show_template_checks
from src.ui.widgets import ScrollFrame
from src.utils.file_utils import open_path, staged_file
from src.utils.text_utils import fold


class TemplatesPanel(ttk.LabelFrame):
    def __init__(self, master, app):
        super().__init__(master, text="Biểu mẫu Word", style="Workspace.TLabelframe")
        self.app = app
        self.tpl = {}           # đường dẫn mẫu -> [trường]
        self.tick = {}          # đường dẫn mẫu -> BooleanVar
        self.gvars = {}
        self.group_buttons = {}
        self.collapsed = set()  # các nhóm đang thu gọn
        self._first_load = True
        self._report_cache = {}
        self.reports = {}
        self.search_var = tk.StringVar()

        self.rowconfigure(2, weight=1)
        srow = ttk.Frame(self)
        srow.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        srow.columnconfigure(1, weight=1)
        ttk.Label(srow, text="Tìm mẫu").grid(row=0, column=0, padx=(0, 4))
        self.search_entry = ttk.Entry(srow, textvariable=self.search_var, width=16)
        self.search_entry.grid(row=0, column=1, sticky="ew")
        ttk.Button(srow, text="✕", width=3, command=self.clear_search).grid(
            row=0, column=2, padx=(4, 0))
        self.search_entry.bind("<Escape>", lambda event: self.clear_search())
        self.search_var.trace_add("write", lambda *_: self.render_list())

        sel = ttk.Frame(self)
        sel.grid(row=1, column=0, sticky="ew", pady=(0, 4))
        ttk.Button(sel, text="Chọn tất cả", command=lambda: self.select_all(True)).pack(
            side="left", expand=True, fill="x", padx=(0, 2))
        ttk.Button(sel, text="Bỏ chọn", command=lambda: self.select_all(False)).pack(
            side="left", expand=True, fill="x", padx=(2, 0))

        self.list_frame = ScrollFrame(self, width=280)
        self.list_frame.grid(row=2, column=0, sticky="nsew")

        tb = ttk.Frame(self)
        tb.grid(row=3, column=0, sticky="ew", pady=(6, 0))
        ttk.Button(tb, text="Thêm biểu mẫu…", command=self.add_templates).pack(fill="x")
        row2 = ttk.Frame(tb)
        row2.pack(fill="x", pady=2)
        ttk.Button(row2, text="Làm mới", command=self.refresh_templates).pack(
            side="left", expand=True, fill="x", padx=(0, 2))
        ttk.Button(row2, text="Mở thư mục mẫu",
                   command=lambda: open_path(TEMPLATE_DIR)).pack(
            side="left", expand=True, fill="x", padx=(2, 0))
        ttk.Button(tb, text="Kiểm tra biểu mẫu…", command=self.check_templates).pack(fill="x", pady=2)
        self.export_button = ttk.Button(tb, text="Xuất Word", style="Export.TButton",
                                        command=lambda: self.app.export())
        self.export_button.pack(fill="x", pady=(8, 0))
        ttk.Label(self, text="✎ sửa mẫu trong Word   ✕ xóa mẫu\n"
                             "Trong file mẫu gõ {{Tên trường}} ở chỗ cần điền.",
                  foreground="#666", justify="left").grid(row=4, column=0, sticky="w",
                                                          pady=(6, 0))

    @property
    def store(self):
        return self.app.store

    # ---- tìm kiếm
    def clear_search(self):
        self.search_var.set("")

    def visible_names(self):
        """Các mẫu khớp ô tìm kiếm (không phân biệt hoa/thường, dấu; tìm cả trong tên nhóm)."""
        q = fold(self.search_var.get().strip())
        return [n for n in self.tpl if not q or q in fold(n)]

    # ---- truy vấn trạng thái
    def ticked_names(self):
        return [n for n in self.tpl if self.tick[n].get()]

    def needed_fields(self):
        return list(dict.fromkeys(field for name in self.ticked_names() for field in self.tpl[name]))

    def _refresh_fields(self):
        date_fields = {field for name in self.ticked_names() for field in self.reports[name].date_fields}
        self.app.form.apply_visibility(self.needed_fields(), date_fields)

    # ---- nạp & vẽ danh sách
    def refresh_templates(self):
        try:
            reports, cache, legacy = self.app.run_task("Đang nạp danh sách biểu mẫu…",
                                                       scan_template_reports, self._report_cache,
                                                       stop="cancel")
        except TaskCancelled:
            self.app.status("Đã hủy nạp danh sách biểu mẫu.")
            return
        except (OSError, ValueError) as exc:
            self.app.status(f"Không đọc được thư mục biểu mẫu. {exc}")
            return
        self._report_cache = cache
        self.reports = reports
        info = {name: report.fields for name, report in reports.items()}
        self.tpl = info
        for n in info:
            if n not in self.tick:
                self.tick[n] = tk.BooleanVar(value=n in self.store.ticked)
        for n in [k for k in self.tick if k not in info]:
            del self.tick[n]

        self.app.form.ensure_fields(info)

        if self._first_load:  # mở phần mềm: mặc định thu gọn mọi nhóm
            self._first_load = False
            groups = {tpl_group(n) for n in info}
            if len(groups) > 1 or groups - {""}:
                self.collapsed = set(groups)
        self.render_list()
        self._refresh_fields()

        messages = [f"Đã nạp {len(info)} biểu mẫu."]
        if legacy:
            messages.append(f"Có {len(legacy)} file .doc cần chuyển sang .docx.")
        bad = sum(bool(report.errors) for report in reports.values())
        if bad:
            messages.append(f"{bad} mẫu có lỗi. Dùng “Kiểm tra biểu mẫu” để xem chi tiết.")
        self.app.status(" ".join(messages))

    def render_list(self):
        """Vẽ danh sách biểu mẫu theo nhóm (có thể thu gọn / tick cả nhóm)."""
        inner = self.list_frame.inner
        for child in inner.winfo_children():
            child.destroy()
        self.gvars = {}
        self.group_buttons = {}
        if not self.tpl:
            ttk.Label(inner, text="Chưa có biểu mẫu.\nBấm “＋ Thêm biểu mẫu…”",
                      foreground="#666").pack(anchor="w", pady=8)
            return
        searching = bool(self.search_var.get().strip())
        visible = self.visible_names()
        if not visible:
            ttk.Label(inner, text=f"Không có biểu mẫu nào khớp “{self.search_var.get().strip()}”.",
                      foreground="#666", wraplength=240, justify="left").pack(anchor="w", pady=8)
            return
        groups = {}
        for n in visible:
            groups.setdefault(tpl_group(n), []).append(n)
        order = sorted(groups, key=lambda g: (g != "", g))
        show_head = len(order) > 1 or order[0] != ""
        for g in order:
            names = groups[g]
            if show_head:
                head = ttk.Frame(inner)
                head.pack(fill="x", pady=(8, 1))
                button = ttk.Button(head, text="▸" if (g in self.collapsed and not searching) else "▾",
                                    width=2, command=lambda g=g: self.toggle_group(g))
                button.pack(side="left")
                self.group_buttons[g] = button
                gv = tk.BooleanVar(value=all(self.tick[n].get() for n in names))
                self.gvars[g] = gv
                tk.Checkbutton(
                    head, text=f"📁 {g or 'Không nhóm'} ({len(names)})", variable=gv,
                    command=lambda g=g: self.tick_group(g), anchor="w").pack(
                    side="left", fill="x", expand=True)
            if show_head and g in self.collapsed and not searching:  # đang tìm: luôn mở nhóm
                continue
            for n in names:
                row = ttk.Frame(inner)
                row.pack(fill="x", pady=1, padx=(20 if show_head else 0, 0))
                report = self.reports[n]
                status = "có lỗi" if report.errors else f"{len(report.fields)} trường"
                tk.Checkbutton(
                    row, text=f"{tpl_title(n)}  ({status})",
                    variable=self.tick[n], command=self.on_tick, anchor="w",
                    takefocus=True, justify="left", wraplength=150).pack(side="left", fill="x", expand=True)
                ttk.Button(row, text="✎", width=3,
                           command=lambda n=n: self.open_template(n)).pack(side="right")
                ttk.Button(row, text="📁", width=3,
                           command=lambda n=n: self.move_template(n)).pack(
                    side="right", padx=2)
                ttk.Button(row, text="✕", width=3,
                           command=lambda n=n: self.remove_template(n)).pack(side="right")

    # ---- tick
    def toggle_group(self, g):
        if g in self.collapsed:
            self.collapsed.discard(g)
        else:
            self.collapsed.add(g)
        self.render_list()
        if g in self.group_buttons:
            self.group_buttons[g].focus_set()

    def tick_group(self, g):
        flag = self.gvars[g].get()
        for n in self.visible_names():
            if tpl_group(n) == g:
                self.tick[n].set(flag)
        self.on_tick()

    def on_tick(self):
        self.store.ticked = self.ticked_names()
        groups = {}
        for name in self.visible_names():
            groups.setdefault(tpl_group(name), []).append(name)
        for group, var in self.gvars.items():
            var.set(all(self.tick[name].get() for name in groups[group]))
        self._refresh_fields()
        self.app.status(f"Đã chọn {len(self.store.ticked)} biểu mẫu.")

    def select_all(self, flag):
        for n in self.visible_names():  # đang tìm kiếm: chỉ chọn/bỏ chọn các mẫu đang hiện
            self.tick[n].set(flag)
        self.on_tick()

    def check_templates(self):
        names = self.ticked_names() or list(self.tpl)
        if not names:
            messagebox.showinfo("Chưa có biểu mẫu", "Hãy thêm một mẫu DOCX để kiểm tra.", parent=self)
            return
        try:
            reports = self.app.run_task("Đang kiểm tra biểu mẫu…", check_export,
                                        names, self.app.form.collect_values(), stop="cancel")
        except TaskCancelled:
            self.app.status("Đã hủy kiểm tra biểu mẫu.")
            return
        show_template_checks(self.winfo_toplevel(), reports)

    # ---- thêm / xóa / chuyển / sửa mẫu
    def add_templates(self):
        paths = filedialog.askopenfilenames(
            title="Chọn file Word làm biểu mẫu (.docx hoặc .doc)",
            filetypes=[("Word (*.docx, *.doc)", "*.docx *.doc"), ("Tất cả", "*.*")])
        if not paths:
            return
        group = ask_group(self.winfo_toplevel(), "Thêm biểu mẫu vào nhóm nào?")
        if group is None:
            return
        try:
            tpl_folder(group).mkdir(parents=True, exist_ok=True)
        except (OSError, ValueError) as exc:
            messagebox.showerror("Không mở được nhóm biểu mẫu", str(exc), parent=self)
            return
        added, warn, converted = [], [], []
        for src in paths:
            tmp_dir = None
            if src.lower().endswith(".doc"):
                self.app.status(f"Đang chuyển {os.path.basename(src)} sang .docx…")
                self.app.root.update_idletasks()
                try:
                    src = self.app.run_task("Đang chuyển sang .docx…", convert_doc_to_docx, src)
                except Exception as e:
                    messagebox.showerror("Không chuyển được .doc", str(e))
                    continue
                tmp_dir = os.path.dirname(src)
            fname = os.path.basename(src)
            name = f"{group}/{fname}" if group else fname
            try:
                dst = tpl_path(name)
                same_file = dst.exists() and dst.samefile(src)
                if dst.exists() and not same_file:
                    if not messagebox.askyesno("Trùng tên", f"Đã có biểu mẫu “{name}”. Ghi đè?"):
                        continue
                report = inspect_template(src)
                if not report.readable:
                    messagebox.showerror("Không đọc được biểu mẫu", report.errors[0].message, parent=self)
                    continue
                if not same_file:
                    with staged_file(dst) as staging:
                        shutil.copyfile(src, staging)
                added.append(name)
                if tmp_dir:
                    converted.append(name)
                if report.issues:
                    warn.append(name)
            except (OSError, ValueError) as exc:
                messagebox.showerror("Không thêm được biểu mẫu", f"{name}\n{exc}", parent=self)
            finally:
                if tmp_dir:
                    shutil.rmtree(tmp_dir, ignore_errors=True)
        self.store.ticked = list(dict.fromkeys(self.ticked_names() + added))
        for n in added:
            self.tick.pop(n, None)  # để refresh tạo lại theo store.ticked
        self.refresh_templates()
        if warn:
            messagebox.showwarning(
                "Có lưu ý về biểu mẫu",
                f"{len(warn)} mẫu vừa thêm có vấn đề cần xem lại. Dùng “Kiểm tra biểu mẫu” để xem chi tiết.",
                parent=self,
            )
        if added:
            self.app.status(
                f"Đã thêm {len(added)} biểu mẫu."
                + (f" (đã chuyển {len(converted)} file .doc sang .docx)" if converted else ""))

    def remove_template(self, name):
        if not messagebox.askyesno("Xóa biểu mẫu",
                                   f"Xóa biểu mẫu “{tpl_title(name)}” khỏi phần mềm?"):
            return
        try:
            os.remove(tpl_path(name))
        except (OSError, ValueError) as e:
            messagebox.showerror("Lỗi", str(e))
            return
        self._rmdir_if_empty(tpl_group(name))
        self.store.ticked = [n for n in self.ticked_names() if n != name]
        self.refresh_templates()

    @staticmethod
    def _rmdir_if_empty(group):
        if group:
            try:
                tpl_folder(group).rmdir()
            except (OSError, ValueError):
                pass

    def move_template(self, name):
        old = tpl_group(name)
        g = ask_group(self.winfo_toplevel(),
                      f"Chuyển “{tpl_title(name)}” sang nhóm nào?", old)
        if g is None or g == old:
            return
        fname = name.split("/")[-1]
        new = f"{g}/{fname}" if g else fname
        try:
            dst = tpl_path(new)
            dst.parent.mkdir(parents=True, exist_ok=True)
            if dst.exists():
                messagebox.showwarning("Trùng tên", f"Nhóm đó đã có biểu mẫu “{fname}”.")
                return
            shutil.move(tpl_path(name), dst)
        except (OSError, ValueError) as exc:
            messagebox.showerror("Không chuyển được biểu mẫu", str(exc), parent=self)
            return
        self._rmdir_if_empty(old)
        self.store.ticked = [new if n == name else n for n in self.ticked_names()]
        self.tick.pop(name, None)
        self.refresh_templates()
        self.app.status(f"Đã chuyển “{tpl_title(name)}” sang nhóm “{g or 'Không nhóm'}”.")

    def open_template(self, name):
        try:
            path = tpl_path(name)
            if not path.is_file():
                raise FileNotFoundError("Chưa tìm thấy mẫu. Đặt lại tệp ở vị trí ban đầu rồi thử lại.")
            open_path(path)
        except (OSError, ValueError) as exc:
            messagebox.showerror("Không mở được biểu mẫu", str(exc), parent=self)
            return
        self.app.status("Sửa xong, lưu file Word rồi bấm “Làm mới”.")
