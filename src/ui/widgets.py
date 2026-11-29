"""Widget tùy biến dùng chung: khung cuộn và ô nhập có gợi ý."""
import tkinter as tk
from tkinter import ttk


def fit_window(window, width, height, min_width=0, min_height=0):
    width = min(width, max(1, window.winfo_screenwidth() - 40))
    height = min(height, max(1, window.winfo_screenheight() - 80))
    window.geometry(f"{width}x{height}")
    if min_width or min_height:
        window.minsize(min(min_width, width), min(min_height, height))


def wrap_to_window(label, window, margin=40):
    def adjust(event):
        if event.widget == window:
            label.configure(wraplength=max(120, event.width - margin))

    window.bind("<Configure>", adjust, add="+")


class ScrollFrame(ttk.Frame):
    """Khung cuộn dọc. Đặt widget con vào self.inner."""

    def __init__(self, master, width=None):
        super().__init__(master)
        kw = {"width": width} if width else {}
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0, **kw)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.inner.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.bind(
            "<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))
        self.canvas.configure(yscrollcommand=sb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

    def reveal(self, widget):
        if not widget.winfo_ismapped():
            return
        height = self.inner.winfo_height()
        viewport = self.canvas.winfo_height()
        if height <= viewport:
            return
        top = widget.winfo_rooty() - self.inner.winfo_rooty()
        bottom = top + widget.winfo_height()
        visible = self.canvas.canvasy(0)
        if top < visible:
            self.canvas.yview_moveto(max(0, top) / height)
        elif bottom > visible + viewport:
            self.canvas.yview_moveto((bottom - viewport) / height)

    def scroll(self, event):
        if self.inner.winfo_height() <= self.canvas.winfo_height():
            return
        if getattr(event, "num", None) == 4:
            d = -1
        elif getattr(event, "num", None) == 5:
            d = 1
        else:
            d = -1 if event.delta > 0 else 1
        self.canvas.yview_scroll(d, "units")


class AutoEntry(ttk.Entry):
    """Ô nhập có danh sách gợi ý (gõ không dấu cũng tìm được; ↑↓ chọn, Enter nhận)."""

    NAV = {"Up", "Down", "Left", "Right", "Return", "KP_Enter", "Escape", "Tab",
           "ISO_Left_Tab", "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L",
           "Alt_R", "Caps_Lock", "Home", "End", "Prior", "Next", "Meta_L", "Meta_R"}

    def __init__(self, master, var, provider, advance=None, **kw):
        super().__init__(master, textvariable=var, **kw)
        self.var = var
        self.advance = advance
        self.provider = provider  # provider(text) -> list[str]
        self.pop = None
        self.lb = None
        self._hide_timer = None
        self.bind("<KeyRelease>", self._on_key)
        self.bind("<Down>", self._on_down)
        self.bind("<Up>", self._on_up)
        self.bind("<Return>", self._on_return)
        self.bind("<KP_Enter>", self._on_return)
        self.bind("<Escape>", lambda e: self.hide())
        self.bind("<FocusOut>", self._schedule_hide)

    def _items(self):
        return self.provider(self.var.get())

    def _on_key(self, e):
        if e.keysym in self.NAV:
            return
        self._show(self._items())

    def _show(self, items):
        if not items:
            self.hide()
            return
        if self.pop is None:
            self.pop = tk.Toplevel(self)
            self.pop.wm_overrideredirect(True)
            self.lb = tk.Listbox(self.pop, exportselection=False, activestyle="none",
                                 relief="solid", borderwidth=1)
            self.lb.pack()
            self.lb.bind("<ButtonRelease-1>", self._click)
        self.lb.delete(0, "end")
        for it in items:
            self.lb.insert("end", it)
        self.lb.configure(height=len(items),
                          width=max(24, min(70, max(len(i) for i in items) + 2)))
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        self.pop.wm_geometry(f"+{max(0, x)}+{max(0, y)}")
        self.pop.lift()

    def _cancel_hide_timer(self):
        if self._hide_timer is not None:
            self.after_cancel(self._hide_timer)
            self._hide_timer = None

    def _schedule_hide(self, _event=None):
        if self.pop is not None:
            self._cancel_hide_timer()
            self._hide_timer = self.after(250, self._check_hide)

    def hide(self):
        self._cancel_hide_timer()
        if self.pop is not None:
            try:
                self.pop.destroy()
            except Exception:
                pass
        self.pop = None
        self.lb = None

    def destroy(self):
        self.hide()
        super().destroy()

    def _check_hide(self):
        self._hide_timer = None
        try:
            fg = self.focus_get()
        except Exception:
            fg = None
        if fg is self or (self.lb is not None and fg is self.lb):
            return
        self.hide()

    def _move(self, d):
        n = self.lb.size()
        cur = self.lb.curselection()
        i = (cur[0] + d) if cur else (0 if d > 0 else n - 1)
        i = max(0, min(n - 1, i))
        self.lb.selection_clear(0, "end")
        self.lb.selection_set(i)
        self.lb.activate(i)
        self.lb.see(i)

    def _on_down(self, e):
        if self.pop is None:
            self._show(self._items())
        else:
            self._move(1)
        return "break"

    def _on_up(self, e):
        if self.pop is not None:
            self._move(-1)
            return "break"

    def _accept(self):
        sel = self.lb.curselection() if self.lb is not None else ()
        if sel:
            self.var.set(self.lb.get(sel[0]))
        self.hide()
        self.focus_set()
        self.icursor("end")

    def _click(self, e):
        i = self.lb.nearest(e.y)
        self.lb.selection_clear(0, "end")
        self.lb.selection_set(i)
        self._accept()

    def _on_return(self, e):
        if self.pop is not None and self.lb.curselection():
            self._accept()
        else:
            self.hide()
            try:
                if self.advance:
                    self.advance(e)
                else:
                    self.tk_focusNext().focus_set()
            except Exception:
                pass
        return "break"
