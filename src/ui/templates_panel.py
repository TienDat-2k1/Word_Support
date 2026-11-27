"""Cột phải: danh sách biểu mẫu theo nhóm, tick chọn, thêm/xóa/chuyển nhóm."""
import os
import shutil
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from src.config import TEMPLATE_DIR
from src.services.converter_service import convert_doc_to_docx
from src.services.template_service import (
    list_templates, legacy_docs, tpl_path, tpl_group, tpl_title)
from src.services.word_service import template_fields
from src.ui.dialogs import ask_group
from src.ui.widgets import ScrollFrame
from src.utils.file_utils import open_path
from src.utils.text_utils import fold


class TemplatesPanel(ttk.LabelFrame):
    def __init__(self, master, app):
        super().__init__(master, text="③ Chọn biểu mẫu để xuất", padding=6)
        self.app = app
        self.tpl = {}           # đường dẫn mẫu -> [trường]
        self.tick = {}          # đường dẫn mẫu -> BooleanVar
        self.gvars = {}         # nhóm -> BooleanVar (tick cả nhóm)
        self.collapsed = set()  # các nhóm đang thu gọn
        self._first_load = True
        self.search_var = tk.StringVar()

        self.rowconfigure(2, weight=1)
        srow = ttk.Frame(self)
        srow.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        srow.columnconfigure(1, weight=1)
        ttk.Label(srow, text="🔍 Tìm:").grid(row=0, column=0, padx=(0, 4))
        sent = ttk.Entry(srow, textvariable=self.search_var)
        sent.grid(row=0, column=1, sticky="ew")
        ttk.Button(srow, text="✕", width=3, command=self.clear_search).grid(
            row=0, column=2, padx=(4, 0))
        sent.bind("<Escape>", lambda e: self.clear_search())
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
        ttk.Button(tb, text="＋ Thêm biểu mẫu…", command=self.add_templates).pack(fill="x")
        row2 = ttk.Frame(tb)
        row2.pack(fill="x", pady=2)
        ttk.Button(row2, text="Làm mới", command=self.refresh_templates).pack(
            side="left", expand=True, fill="x", padx=(0, 2))
        ttk.Button(row2, text="Mở thư mục mẫu",
                   command=lambda: open_path(TEMPLATE_DIR)).pack(
            side="left", expand=True, fill="x", padx=(2, 0))
        ttk.Button(tb, text="⬇  XUẤT FILE WORD", style="Export.TButton",
                   command=lambda: self.app.export()).pack(fill="x", pady=(8, 0))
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
        out = []
        for n in self.ticked_names():
            for f in self.tpl[n]:
                if f not in out:
                    out.append(f)
        return out

    # ---- nạp & vẽ danh sách
    def refresh_templates(self):
        info, bad = {}, []
        for n in list_templates():
            try:
                info[n] = template_fields(tpl_path(n))
            except Exception:
                bad.append(n)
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
        self.app.form.apply_visibility(self.needed_fields())

        legacy = legacy_docs()
        if legacy:
            self.app.status("Có file .doc chưa dùng được: " + ", ".join(legacy)
                            + " → bấm “＋ Thêm biểu mẫu…” để tự chuyển sang .docx.")
        elif bad:
            self.app.status("Không đọc được: " + ", ".join(bad))
        else:
            self.app.status(f"Đã nạp {len(info)} biểu mẫu.")

    def render_list(self):
        """Vẽ danh sách biểu mẫu theo nhóm (có thể thu gọn / tick cả nhóm)."""
        inner = self.list_frame.inner
        for child in inner.winfo_children():
            child.destroy()
        self.gvars = {}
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
                ttk.Button(head, text="▸" if (g in self.collapsed and not searching) else "▾", width=2,
                           command=lambda g=g: self.toggle_group(g)).pack(side="left")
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
                tk.Checkbutton(
                    row, text=f"{tpl_title(n)}  ({len(self.tpl[n])} trường)",
                    variable=self.tick[n], command=self.on_tick, anchor="w",
                    justify="left", wraplength=160).pack(side="left", fill="x", expand=True)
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

    def tick_group(self, g):
        flag = self.gvars[g].get()
        for n in self.visible_names():
            if tpl_group(n) == g:
                self.tick[n].set(flag)
        self.on_tick()

    def on_tick(self):
        self.store.ticked = self.ticked_names()
        self.store.save()
        for g, gv in self.gvars.items():
            names = [n for n in self.visible_names() if tpl_group(n) == g]
            gv.set(bool(names) and all(self.tick[n].get() for n in names))
        self.app.form.apply_visibility(self.needed_fields())

    def select_all(self, flag):
        for n in self.visible_names():  # đang tìm kiếm: chỉ chọn/bỏ chọn các mẫu đang hiện
            self.tick[n].set(flag)
        self.on_tick()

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
        dest_dir = os.path.join(TEMPLATE_DIR, group) if group else TEMPLATE_DIR
        os.makedirs(dest_dir, exist_ok=True)
        added, warn, converted = [], [], []
        for src in paths:
            tmp_dir = None
            if src.lower().endswith(".doc"):
                self.app.status(f"Đang chuyển {os.path.basename(src)} sang .docx…")
                self.app.root.update_idletasks()
                try:
                    src = convert_doc_to_docx(src)
                except Exception as e:
                    messagebox.showerror("Không chuyển được .doc", str(e))
                    continue
                tmp_dir = os.path.dirname(src)
                converted.append(os.path.basename(src))
            fname = os.path.basename(src)
            name = f"{group}/{fname}" if group else fname
            dst = os.path.join(dest_dir, fname)
            try:
                if os.path.exists(dst) and os.path.abspath(src) != os.path.abspath(dst):
                    if not messagebox.askyesno("Trùng tên", f"Đã có biểu mẫu “{name}”. Ghi đè?"):
                        continue
                try:
                    fields = template_fields(src)
                except Exception as e:
                    messagebox.showerror(
                        "Lỗi", f"Không đọc được “{name}”:\n{e}\n\n"
                               "Có thể file đặt mật khẩu, bị hỏng, hoặc không phải file Word.")
                    continue
                if os.path.abspath(src) != os.path.abspath(dst):
                    shutil.copy(src, dst)
                added.append(name)
                if not fields:
                    warn.append(name)
            finally:
                if tmp_dir:
                    shutil.rmtree(tmp_dir, ignore_errors=True)
        self.store.ticked = list(dict.fromkeys(self.store.ticked + added))
        for n in added:
            self.tick.pop(n, None)  # để refresh tạo lại theo store.ticked
        self.refresh_templates()
        if warn:
            messagebox.showwarning(
                "Chưa có thẻ",
                "Các file sau không có thẻ {{...}} nào nên không có gì để điền:\n- "
                + "\n- ".join(warn)
                + "\n\nHãy mở file bằng Word, gõ ví dụ {{Họ và tên}} vào chỗ cần điền, "
                  "rồi bấm “Làm mới”.")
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
        except OSError as e:
            messagebox.showerror("Lỗi", str(e))
            return
        self._rmdir_if_empty(tpl_group(name))
        self.store.ticked = [n for n in self.store.ticked if n != name]
        self.refresh_templates()

    @staticmethod
    def _rmdir_if_empty(group):
        if group:
            try:
                os.rmdir(os.path.join(TEMPLATE_DIR, group))
            except OSError:
                pass

    def move_template(self, name):
        old = tpl_group(name)
        g = ask_group(self.winfo_toplevel(),
                      f"Chuyển “{tpl_title(name)}” sang nhóm nào?", old)
        if g is None or g == old:
            return
        dest_dir = os.path.join(TEMPLATE_DIR, g) if g else TEMPLATE_DIR
        os.makedirs(dest_dir, exist_ok=True)
        fname = name.split("/")[-1]
        dst = os.path.join(dest_dir, fname)
        if os.path.exists(dst):
            messagebox.showwarning("Trùng tên", f"Nhóm đó đã có biểu mẫu “{fname}”.")
            return
        try:
            shutil.move(tpl_path(name), dst)
        except OSError as e:
            messagebox.showerror("Lỗi", str(e))
            return
        self._rmdir_if_empty(old)
        new = f"{g}/{fname}" if g else fname
        self.store.ticked = [new if n == name else n for n in self.store.ticked]
        self.tick.pop(name, None)
        self.refresh_templates()
        self.app.status(f"Đã chuyển “{tpl_title(name)}” sang nhóm “{g or 'Không nhóm'}”.")

    def open_template(self, name):
        open_path(tpl_path(name))
        self.app.status("Sửa xong, lưu file Word rồi bấm “Làm mới”.")
