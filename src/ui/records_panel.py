"""Cột trái: danh sách hồ sơ đã lưu."""
import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from src.services import import_service
from src.services.storage_service import ImportConflict
from src.services.task_service import TaskCancelled
from src.ui.import_dialog import REMAP, ask_import, show_import_issues
from src.ui.mapping_dialog import ask_mapping
from src.utils.file_utils import open_path
from src.utils.text_utils import fold


class RecordsPanel(ttk.LabelFrame):
    def __init__(self, master, app):
        super().__init__(master, text="Hồ sơ đã lưu", style="Workspace.TLabelframe")
        self.app = app
        self.cur_idx = None   # chỉ số hồ sơ đang mở (None = hồ sơ mới)
        self._saved_form = ("", {})
        self.view = []        # ánh xạ dòng listbox -> chỉ số hồ sơ
        self.search_var = tk.StringVar()

        ttk.Label(self, text="Tìm hồ sơ").pack(anchor="w")
        self.search_entry = ttk.Entry(self, textvariable=self.search_var)
        self.search_entry.pack(fill="x", pady=(0, 6))
        self.search_entry.bind("<Down>", self._focus_list)
        self.search_entry.bind("<Return>", self._open_active)
        lbf = ttk.Frame(self)
        lbf.pack(fill="both", expand=True)
        self.lb = tk.Listbox(lbf, width=24, exportselection=False, activestyle="underline")
        sb = ttk.Scrollbar(lbf, orient="vertical", command=self.lb.yview)
        self.lb.configure(yscrollcommand=sb.set)
        self.lb.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.lb.bind("<<ListboxSelect>>", self.pick_record)
        self.lb.bind("<Up>", lambda event: self._move_active(-1))
        self.lb.bind("<Down>", lambda event: self._move_active(1))
        self.lb.bind("<Return>", self._open_active)
        self.lb.bind("<KP_Enter>", self._open_active)
        self.search_var.trace_add("write", lambda *_: self.refresh_list())

        bf = ttk.Frame(self)
        bf.pack(fill="x", pady=(6, 0))
        ttk.Button(bf, text="Hồ sơ mới", command=self.new_record).pack(
            side="left", expand=True, fill="x", padx=(0, 2))
        ttk.Button(bf, text="Xóa", command=self.delete_record).pack(
            side="left", expand=True, fill="x", padx=(2, 0))
        ttk.Button(self, text="Nhập Excel/CSV…", command=self.import_records).pack(
            fill="x", pady=(6, 0))
        ttk.Button(self, text="Tạo mẫu Excel…", command=self.make_sample_file).pack(
            fill="x", pady=(2, 0))

    @property
    def store(self):
        return self.app.store

    def refresh_list(self):
        q = fold(self.search_var.get().strip())
        self.lb.delete(0, "end")
        self.view = []
        names = []
        for index, record in enumerate(self.store.records):
            name = record["name"]
            if not q or q in fold(name):
                self.view.append(index)
                names.append(name)
        if names:
            self.lb.insert("end", *names)
        if self.cur_idx in self.view:
            index = self.view.index(self.cur_idx)
            self.lb.selection_set(index)
            self.lb.activate(index)
            self.lb.see(index)
        elif names:
            self.lb.activate(0)

    def _focus_list(self, _event=None):
        if self.view:
            self.lb.focus_set()
        return "break"

    def _move_active(self, step):
        if self.view:
            index = max(0, min(self.lb.index("active") + step, len(self.view) - 1))
            self.lb.activate(index)
            self.lb.see(index)
        return "break"

    def _open_active(self, _event=None):
        if self.view:
            index = self.lb.index("active")
            self.lb.selection_clear(0, "end")
            self.lb.selection_set(index)
            if self.pick_record():
                self.app.form.focus_name()
        return "break"

    def pick_record(self, _e=None):
        sel = self.lb.curselection()
        if not sel:
            return False
        idx = self.view[sel[0]]
        if idx == self.cur_idx:
            return True
        if not self.can_leave():
            self.refresh_list()
            return False
        rec = self.store.records[idx]
        self.cur_idx = idx
        self.app.form.record_name = rec.get("name", "")
        self.app.form.set_values(rec.get("values", {}))
        self._saved_form = self._form_snapshot()
        self.refresh_list()
        self.app.status(f"Đã mở hồ sơ “{rec.get('name', '')}”.")
        return True

    def _form_snapshot(self):
        form = self.app.form
        return form.record_name.strip(), {f: v for f, v in form.collect_values().items() if v}

    def can_leave(self):
        if self._form_snapshot() == self._saved_form:
            return True
        decision = messagebox.askyesnocancel("Có thay đổi chưa lưu",
                                              "Bạn có muốn lưu thông tin hồ sơ hiện tại?",
                                              parent=self)
        if decision is None:
            return False
        return self.save_record() if decision else True

    def new_record(self):
        if self.can_leave():
            self._clear_form()
            self.app.form.focus_name()

    def _clear_form(self):
        self.cur_idx = None
        self.app.form.record_name = ""
        self.app.form.clear_values()
        self._saved_form = ("", {})
        self.lb.selection_clear(0, "end")
        self.app.status("Hồ sơ mới.")

    def delete_record(self):
        if self.cur_idx is None:
            messagebox.showinfo("Chưa chọn", "Hãy chọn một hồ sơ trong danh sách bên trái.")
            return
        name = self.store.records[self.cur_idx].get("name", "")
        if not messagebox.askyesno("Xóa hồ sơ", f"Xóa hồ sơ “{name}”?"):
            return
        try:
            self.store.delete_record(self.cur_idx)
        except OSError as exc:
            messagebox.showerror("Không xóa được hồ sơ", str(exc), parent=self)
            return
        self._clear_form()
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
                form.show_name_error("Nhập tên hoặc điền thông tin để tạo tên hồ sơ.")
            return False
        idx = self.cur_idx
        duplicate = next((i for i, record in enumerate(self.store.records)
                          if i != idx and record["name"] == name), None)
        original_name = self.store.records[idx]["name"] if idx is not None else None
        if duplicate is not None and name != original_name:
            if silent:
                return False
            if idx is not None:
                form.show_name_error("Tên này đã được dùng. Hãy chọn tên khác.")
                return False
            if not messagebox.askyesno("Trùng tên", f"Đã có hồ sơ “{name}”. Ghi đè?",
                                       parent=self):
                return False
            idx = duplicate

        values = dict(self.store.records[idx]["values"]) if idx is not None else {}
        values.update(vals)
        record = {"name": name, "values": {f: v for f, v in values.items() if v}}
        try:
            self.cur_idx = self.store.save_record(record, idx)
        except OSError as exc:
            if not silent:
                messagebox.showerror("Không lưu được hồ sơ", str(exc), parent=self)
            return False
        form.record_name = name
        self._saved_form = self._form_snapshot()
        if self.search_var.get():
            self.search_var.set("")
        else:
            self.refresh_list()
        self.app.status(f"Đã lưu hồ sơ “{name}”.")
        return True

    # ---- nhập hàng loạt từ Excel / CSV
    def import_records(self):
        if self.store.load_error:
            messagebox.showerror("Không nhập được hồ sơ", self.store.load_error, parent=self)
            return
        known = list(self.app.form.vars)
        if not known:
            messagebox.showinfo(
                "Chưa có biểu mẫu",
                "Hãy thêm ít nhất một biểu mẫu (cột bên phải) trước,\n"
                "để phần mềm biết các trường cần khớp với cột trong file.")
            return
        path = filedialog.askopenfilename(
            title="Chọn file Excel / CSV chứa danh sách hồ sơ",
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv *.tsv *.txt"), ("Tất cả", "*.*")])
        if not path:
            return
        self.app.status("Đang đọc file…")
        try:
            table = self.app.run_task("Đang đọc bảng dữ liệu…", import_service.read_table, path,
                                      stop="cancel")
        except TaskCancelled:
            self.app.status("Đã hủy nhập trước khi ghi hồ sơ.")
            return
        except RuntimeError as e:
            messagebox.showerror("Không nhập được", str(e))
            self.app.status("Nhập hồ sơ: thất bại.")
            return
        mapping = import_service.auto_mapping(table, known, self.store.aliases)
        need_map = bool(import_service.unmapped_columns(table, mapping, self.store.ignored_cols))
        fname = os.path.basename(path)
        top = self.winfo_toplevel()
        while True:
            if need_map:  # có cột chưa ghép được: cho người dùng ghép tay
                mapping = ask_mapping(top, table, known, self.app.templates.needed_fields(), mapping, fname)
                if mapping is None:
                    self.app.status("Đã hủy nhập hồ sơ.")
                    return
            try:
                result = self.app.run_task("Đang chuẩn bị danh sách xem trước…",
                                           import_service.build_records, table, known, mapping,
                                           stop="cancel")
            except TaskCancelled:
                self.app.status("Đã hủy nhập trước khi ghi hồ sơ.")
                return
            if not result.records:
                messagebox.showwarning("Không có hồ sơ để nhập", import_service.format_nothing(result),
                                       parent=top)
                if result.issues:
                    show_import_issues(top, result)
                if result.unmatched or not result.matched:
                    need_map = True
                    continue
                self.app.status("Không có hồ sơ nào nhập được.")
                return
            picked = ask_import(top, result, self.store.names(), fname, self.store.revision)
            if picked == REMAP:
                need_map = True
                continue
            if picked is None:
                self.app.status("Đã hủy nhập hồ sơ.")
                return
            open_name = self.store.records[self.cur_idx]["name"] if self.cur_idx is not None else None
            if open_name in picked.updated_names and not self.can_leave():
                self.app.status("Đã hủy nhập hồ sơ.")
                return
            if picked.revision != self.store.revision:
                messagebox.showinfo("Xem lại kế hoạch nhập",
                                    "Hồ sơ vừa được lưu. Hãy xác nhận lại danh sách xem trước.",
                                    parent=top)
                continue
            break
        aliases, ignored = import_service.learn_columns(table, mapping)
        try:
            outcome = self.app.run_task("Đang sao lưu và ghi hồ sơ đã xác nhận…",
                                        self.store.commit_import, picked, aliases, ignored)
        except ImportConflict as exc:
            messagebox.showwarning("Cần xem trước lại", str(exc), parent=top)
            self.app.status("Dữ liệu đã thay đổi. Đợt nhập chưa được ghi.")
            return
        except OSError as exc:
            messagebox.showerror(
                "Lỗi lưu dữ liệu",
                f"{exc}\nHãy kiểm tra quyền ghi và dung lượng đĩa rồi thử lại. "
                "Đợt nhập và thiết lập ghép cột chưa được ghi.",
                parent=top,
            )
            self.app.status("Đợt nhập chưa được ghi.")
            return
        self.refresh_list()
        self._reload_open_record(outcome["updated_names"])
        summary = import_service.format_outcome(result, outcome)
        if result.issues:
            if messagebox.askyesno("Nhập xong", summary + "\n\nMở báo cáo theo dòng và cột?", parent=top):
                show_import_issues(top, result)
        else:
            messagebox.showinfo("Nhập xong", summary, parent=top)
        done = outcome["added"] + outcome["renamed"]
        self.app.status(f"Đã nhập: thêm {done}, cập nhật {outcome['updated']}, "
                        f"bỏ qua {len(outcome['skipped'])} hồ sơ.")

    def _reload_open_record(self, updated_names):
        """Nếu hồ sơ đang mở vừa được cập nhật, nạp lại vào form (tránh lưu đè dữ liệu cũ)."""
        if self.cur_idx is None or self.cur_idx >= len(self.store.records):
            return
        rec = self.store.records[self.cur_idx]
        if rec.get("name") in updated_names:
            self.app.form.record_name = rec["name"]
            self.app.form.set_values(rec.get("values", {}))
            self._saved_form = self._form_snapshot()

    def make_sample_file(self):
        ticked = self.app.templates.needed_fields()
        fields = ticked or list(self.app.form.vars)
        if not fields:
            messagebox.showinfo("Chưa có biểu mẫu", "Hãy thêm biểu mẫu trước để tạo file mẫu.")
            return
        path = filedialog.asksaveasfilename(
            title="Lưu file Excel mẫu", defaultextension=".xlsx",
            filetypes=[("Excel (*.xlsx)", "*.xlsx")], initialfile="Mau_nhap_ho_so.xlsx",
            initialdir=self.store.out_dir or os.path.expanduser("~"))
        if not path:
            return
        try:
            n = self.app.run_task("Đang tạo file Excel mẫu…", import_service.export_sample_xlsx,
                                  path, fields)
        except RuntimeError as e:
            messagebox.showerror("Không tạo được file mẫu", str(e))
            return
        which = "theo các biểu mẫu đang tick" if ticked else "của tất cả biểu mẫu (chưa tick mẫu nào)"
        if messagebox.askyesno(
                "Đã tạo file mẫu",
                f"Đã tạo file mẫu gồm {n} cột {which}.\n"
                "Điền dữ liệu rồi bấm “Nhập từ Excel/CSV…”.\n\nMở file bây giờ?"):
            open_path(path)
        self.app.status("Đã tạo file Excel mẫu.")