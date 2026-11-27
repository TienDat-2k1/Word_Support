"""Các hộp thoại tự viết."""
import tkinter as tk
from tkinter import ttk

from src.services.template_service import all_groups
from src.utils.file_utils import safe_filename


def ask_group(parent, title, current=""):
    """Chọn nhóm có sẵn hoặc gõ tên nhóm mới.
    Trả về None nếu hủy, "" nếu không nhóm, hoặc tên nhóm."""
    win = tk.Toplevel(parent)
    win.title(title)
    win.transient(parent)
    ttk.Label(win, text=title + "\nChọn nhóm có sẵn hoặc gõ tên nhóm mới\n"
                        "(để trống = không nhóm):", justify="left").pack(
        padx=12, pady=(12, 6), anchor="w")
    var = tk.StringVar(value=current)
    cb = ttk.Combobox(win, textvariable=var, values=all_groups(), width=36)
    cb.pack(padx=12, pady=4)
    result = {"v": None}

    def ok(_e=None):
        g = var.get().strip()
        result["v"] = safe_filename(g) if g else ""
        win.destroy()

    bf = ttk.Frame(win)
    bf.pack(pady=10)
    ttk.Button(bf, text="OK", command=ok).pack(side="left", padx=4)
    ttk.Button(bf, text="Hủy", command=win.destroy).pack(side="left", padx=4)
    win.bind("<Return>", ok)
    win.bind("<Escape>", lambda e: win.destroy())
    try:
        cb.focus_set()
        win.grab_set()
    except Exception:
        pass
    parent.wait_window(win)
    return result["v"]
