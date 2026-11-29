"""Đọc tiến trình của luồng nền và quản lý yêu cầu dừng từ Tkinter."""
import tkinter as tk
from tkinter import ttk

from src.config import APP_TITLE
from src.services.task_service import TaskContext


_STOP_LABELS = {
    "cancel": ("Hủy", "Đang hủy trước khi ghi…"),
    "between_files": ("Dừng sau tệp hiện tại", "Đang hoàn tất tệp đang xử lý…"),
}


def wait_for_task(parent, executor, label, func, args, stop):
    previous_focus = parent.focus_get()
    previous_grab = parent.grab_current()
    context = TaskContext() if stop else None
    dialog = tk.Toplevel(parent)
    dialog.title(APP_TITLE)
    dialog.transient(parent)
    dialog.resizable(False, False)
    frame = ttk.Frame(dialog, padding=18)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text=label, wraplength=350).pack(anchor="w")
    status = ttk.Label(frame, text="", wraplength=350)
    status.pack(fill="x", pady=(6, 0))
    bar = ttk.Progressbar(frame, mode="indeterminate", length=350)
    bar.pack(fill="x", pady=(8, 0))
    bar.start()
    progress_mode = "indeterminate"

    if context:
        button_text, waiting_text = _STOP_LABELS[stop]

        def request_stop(_event=None):
            if not context.stop_requested:
                context.request_stop()
                cancel.state(["disabled"])
                status.configure(text=waiting_text)
            return "break"

        cancel = ttk.Button(frame, text=button_text, command=request_stop)
        cancel.pack(anchor="e", pady=(10, 0))
        cancel.bind("<Return>", request_stop)
        dialog.bind("<Escape>", request_stop)
        dialog.protocol("WM_DELETE_WINDOW", request_stop)
        future = executor.submit(func, *args, task=context)
    else:
        dialog.protocol("WM_DELETE_WINDOW", lambda: None)
        status.configure(text="Đợi thao tác ghi hoặc xử lý tệp hoàn tất.")
        future = executor.submit(func, *args)

    def poll():
        nonlocal progress_mode
        if future.done():
            bar.stop()
            dialog.destroy()
            return
        progress = context.progress() if context and not context.stop_requested else None
        if progress is not None:
            status.configure(text=progress.message)
            if progress.total:
                if progress_mode != "determinate":
                    bar.stop()
                    progress_mode = "determinate"
                    bar.configure(mode=progress_mode)
                bar.configure(maximum=progress.total, value=progress.completed)
        dialog.after(50, poll)

    dialog.update_idletasks()
    x = parent.winfo_rootx() + (parent.winfo_width() - dialog.winfo_reqwidth()) // 2
    y = parent.winfo_rooty() + (parent.winfo_height() - dialog.winfo_reqheight()) // 2
    dialog.geometry(f"{max(0, x):+d}{max(0, y):+d}")
    dialog.grab_set()
    if context:
        cancel.focus_set()
    dialog.after(0, poll)
    try:
        parent.wait_window(dialog)
        if stop == "cancel":
            context.checkpoint()
        return future.result()
    finally:
        if previous_grab is not None and previous_grab.winfo_exists():
            previous_grab.grab_set()
        if previous_focus is not None and previous_focus.winfo_exists():
            previous_focus.focus_set()
