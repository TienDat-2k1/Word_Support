"""Hộp thoại kiểm tra mẫu và kết quả của từng tệp xuất."""
import tkinter as tk
from tkinter import ttk

from src.services.template_validation_service import SCOPE
from src.ui.widgets import fit_window, wrap_to_window
from src.utils.file_utils import open_path


def _text_box(parent):
    frame = ttk.Frame(parent)
    frame.pack(fill="both", expand=True, padx=12, pady=8)
    text = tk.Text(frame, wrap="word", height=8, padx=6, pady=6)
    scrollbar = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
    text.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side="right", fill="y")
    text.pack(side="left", fill="both", expand=True)
    return text


def _set_text(widget, content):
    widget.configure(state="normal")
    widget.delete("1.0", "end")
    widget.insert("1.0", content)
    widget.configure(state="disabled")


def show_template_checks(parent, reports, confirm=False):
    win = tk.Toplevel(parent)
    win.title("Kiểm tra biểu mẫu Word")
    fit_window(win, 800, 490, 560, 360)
    win.transient(parent)
    scope = ttk.Label(win, text=SCOPE, wraplength=745, padding=(12, 10))
    scope.pack(fill="x")
    wrap_to_window(scope, win)

    lines = []
    for name, report in reports.items():
        lines.append(name)
        for issue in report.issues:
            level = "Lỗi" if issue.error else "Lưu ý"
            lines.append(f"  {level} · {issue.location} — {issue.message}")
        if report.missing:
            lines.append("  Trường sẽ để trống — " + ", ".join(report.missing))
        if not report.issues and not report.missing:
            lines.append(f"  Hợp lệ · {len(report.fields)} trường")
        lines.append("")
    _set_text(_text_box(win), "\n".join(lines))
    result = False

    def approve():
        nonlocal result
        result = True
        win.destroy()

    buttons = ttk.Frame(win, padding=10)
    buttons.pack(fill="x")
    if confirm:
        ttk.Label(buttons, text="Mẫu có lỗi được ghi vào báo cáo kết quả.").pack(side="left")
        ttk.Button(buttons, text="Tiếp tục xuất", command=approve).pack(side="right")
        win.bind("<Control-Return>", lambda event: approve())
    ttk.Button(buttons, text="Hủy" if confirm else "Đóng", command=win.destroy).pack(side="right", padx=6)
    win.bind("<Escape>", lambda event: win.destroy())
    win.grab_set()
    parent.wait_window(win)
    return result


def show_export_results(parent, results, out_dir, open_template, notice=""):
    win = tk.Toplevel(parent)
    win.title("Kết quả xuất Word")
    fit_window(win, 850, 540, 620, 410)
    win.transient(parent)
    win.rowconfigure(0, weight=1)
    success = sum(row.path is not None for row in results)
    failed = [row for row in results if row.error]
    stopped = [row for row in results if row.stopped]
    summary = (f"Đã xuất {success}/{len(results)} mẫu · {len(failed)} lỗi · "
               f"{len(stopped)} chưa xuất — {out_dir}")
    if notice:
        summary += "\n" + notice
    summary_label = ttk.Label(win, text=summary, wraplength=790, padding=10)
    summary_label.pack(fill="x")
    wrap_to_window(summary_label, win)
    frame = ttk.Frame(win)
    frame.pack(fill="both", expand=True, padx=12)
    columns = ("template", "status")
    tree = ttk.Treeview(frame, columns=columns, show="headings", height=7, selectmode="extended")
    tree.heading("template", text="Mẫu")
    tree.heading("status", text="Kết quả")
    tree.column("template", width=640)
    tree.column("status", width=110, stretch=False)
    scrollbar = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side="right", fill="y")
    tree.pack(side="left", fill="both", expand=True)
    for i, row in enumerate(results):
        status = "Đã xuất" if row.path else "Chưa xuất" if row.stopped else "Lỗi"
        tree.insert("", "end", iid=str(i), values=(row.name, status))
    detail = _text_box(win)

    def selected_rows():
        return [results[int(i)] for i in tree.selection()]

    def show_detail(_event=None):
        _set_text(detail, "\n\n".join(
            f"{row.name}\n{row.path or row.error or 'Chưa bắt đầu trong lượt đã dừng.'}"
            for row in selected_rows()
        ))

    pending = []

    def retry(rows):
        pending.extend(row.name for row in rows)
        if pending:
            win.destroy()

    def open_selected():
        for row in selected_rows():
            open_template(row.name)

    tree.bind("<<TreeviewSelect>>", show_detail)
    first = next((i for i, row in enumerate(results) if row.error or row.stopped), 0)
    tree.selection_set(str(first))
    tree.focus(str(first))
    tree.see(str(first))
    show_detail()
    buttons = ttk.Frame(win, padding=10)
    buttons.pack(fill="x")
    ttk.Button(buttons, text="Mở thư mục xuất", command=lambda: open_path(out_dir)).pack(side="left")
    ttk.Button(buttons, text="Mở mẫu", command=open_selected).pack(side="left", padx=4)
    ttk.Button(buttons, text="Đóng", command=win.destroy).pack(side="right")
    if failed or stopped:
        actions = ttk.Frame(win, padding=(10, 0, 10, 10))
        actions.pack(fill="x")
        if failed:
            ttk.Button(actions, text="Thử lại mẫu lỗi đã chọn",
                       command=lambda: retry([row for row in selected_rows() if row.error])).pack(side="left")
            ttk.Button(actions, text="Thử lại tất cả mẫu lỗi",
                       command=lambda: retry(failed)).pack(side="left", padx=4)
        if stopped:
            ttk.Button(actions, text="Tiếp tục mẫu chưa xuất",
                       command=lambda: retry(stopped)).pack(side="left", padx=4)
    win.bind("<Escape>", lambda event: win.destroy())
    win.grab_set()
    tree.focus_set()
    parent.wait_window(win)
    return pending
