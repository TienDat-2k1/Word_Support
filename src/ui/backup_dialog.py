"""Hộp thoại sao lưu và xem trước khôi phục."""
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog

from src.services.backup_service import (
    BACKUP_EXTENSION, BackupError, create_backup, preview_backup, restore_backup,
)
from src.utils.file_utils import safe_filename

FILE_TYPES = [("Bản sao Word Support", f"*{BACKUP_EXTENSION}")]


def save_backup(app):
    root = app.root
    path = filedialog.asksaveasfilename(
        parent=root, title="Chọn nơi lưu bản sao Word Support",
        initialfile="WordSupport" + BACKUP_EXTENSION, defaultextension=BACKUP_EXTENSION,
        filetypes=FILE_TYPES, confirmoverwrite=False,
    )
    if not path:
        return
    try:
        app.store.ticked = app.templates.ticked_names()
        app.store.save()
        saved = app.run_task("Đang sao lưu hồ sơ và biểu mẫu…",
                             create_backup, app.store.path.parent, path)
    except (BackupError, OSError) as exc:
        messagebox.showerror("Không tạo được bản sao lưu", str(exc), parent=root)
        return
    messagebox.showinfo("Đã sao lưu", f"Đã xác minh bản sao lưu tại:\n{saved}", parent=root)
    app.status("Đã tạo và kiểm tra bản sao lưu.")


def restore_from_backup(app):
    root = app.root
    archive = filedialog.askopenfilename(parent=root, title="Mở bản sao lưu", filetypes=FILE_TYPES)
    if not archive:
        return
    try:
        preview = app.run_task("Đang kiểm tra bản sao lưu…", preview_backup, archive)
    except (BackupError, OSError) as exc:
        messagebox.showerror("Bản sao lưu không hợp lệ", str(exc), parent=root)
        return
    parent = filedialog.askdirectory(parent=root, title="Chọn nơi tạo thư mục khôi phục",
                                     mustexist=True)
    if not parent:
        return
    name = simpledialog.askstring("Thư mục khôi phục", "Tên thư mục mới", parent=root,
                                  initialvalue="WordSupport-PhucHoi")
    if name is None:
        return
    if safe_filename(name) != name:
        messagebox.showerror("Tên thư mục không hợp lệ",
                             "Hãy nhập tên thư mục mới hợp lệ trên Windows.", parent=root)
        return
    target = Path(parent) / name
    summary = (f"Bản sao phiên bản {preview.version}\n"
               f"{preview.records} hồ sơ, {preview.templates} mẫu Word, "
               f"{preview.selections} lựa chọn mẫu.\n\n"
               f"Khôi phục vào thư mục mới này?\n{target}")
    if not messagebox.askyesno("Xem trước khôi phục", summary, parent=root):
        return
    try:
        restored = app.run_task("Đang khôi phục hồ sơ và biểu mẫu…",
                                restore_backup, archive, target, preview)
    except (BackupError, OSError) as exc:
        messagebox.showerror("Không khôi phục được", str(exc), parent=root)
        return
    messagebox.showinfo("Đã khôi phục",
                        f"Thư mục đã kiểm tra:\n{restored}\n\n"
                        "Để mở dữ liệu này, đặt WORD_SUPPORT_HOME thành đường dẫn trên rồi khởi động lại.",
                        parent=root)
    app.status("Đã khôi phục vào thư mục riêng.")
