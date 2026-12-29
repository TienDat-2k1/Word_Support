"""Sao lưu và khôi phục hồ sơ từ giao diện Qt."""
from pathlib import Path

from PySide6.QtWidgets import QFileDialog, QInputDialog, QMessageBox

from src.config import BACKUP_DIR, FROZEN
from src.services.backup_service import BACKUP_EXTENSION, BackupError, create_backup, preview_backup, restore_backup
from src.services.task_service import TaskCancelled
from src.utils.file_utils import file_error_message, safe_filename

FILE_TYPES = f"Bản sao Word Support (*{BACKUP_EXTENSION})"


def save_backup(window):
    filename, _ = QFileDialog.getSaveFileName(window, "Tạo bản sao lưu",
                                               str(BACKUP_DIR / ("WordSupport" + BACKUP_EXTENSION)), FILE_TYPES)
    if not filename:
        return
    if Path(filename).suffix.lower() != BACKUP_EXTENSION:
        filename += BACKUP_EXTENSION
    try:
        window.store.ticked = window.selected_templates()
        window._run_task("Đang lưu lựa chọn biểu mẫu…", window.store.save, cancellable=False)
        result = window._run_task("Đang sao lưu dữ liệu và mẫu…", create_backup,
                                  window.store.path.parent, filename)
    except TaskCancelled:
        window.statusBar().showMessage("Đã hủy tạo bản sao lưu")
        return
    except (BackupError, OSError) as exc:
        QMessageBox.warning(window, "Không tạo được bản sao", file_error_message(exc))
        return
    QMessageBox.information(window, "Đã sao lưu", f"Đã kiểm tra bản sao lưu tại\n{result}")


def restore_from_backup(window):
    archive, _ = QFileDialog.getOpenFileName(window, "Mở bản sao lưu", "", FILE_TYPES)
    if not archive:
        return
    try:
        preview = window._run_task("Đang kiểm tra bản sao lưu…", preview_backup, archive)
        parent = QFileDialog.getExistingDirectory(window, "Chọn nơi tạo thư mục khôi phục")
        if not parent:
            return
        name, accepted = QInputDialog.getText(window, "Thư mục khôi phục", "Tên thư mục mới",
                                               text="WordSupport-PhucHoi")
        if not accepted:
            return
        if safe_filename(name) != name:
            raise BackupError("Nhập tên thư mục mới hợp lệ trên Windows.")
        target = Path(parent) / name
        text = (f"Phiên bản {preview.version} · {preview.records} hồ sơ · {preview.templates} mẫu Word"
                f" · {preview.selections} lựa chọn\n"
                f"{preview.cases} vụ · {preview.participants} lượt tham gia"
                f"\n\nKhôi phục vào thư mục mới?\n{target}")
        buttons = QMessageBox.StandardButton
        if QMessageBox.question(window, "Xem trước khôi phục", text,
                                buttons.Yes | buttons.No, buttons.No) != buttons.Yes:
            return
        result = window._run_task("Đang khôi phục hồ sơ và mẫu…", restore_backup,
                                  archive, target, preview)
    except TaskCancelled:
        window.statusBar().showMessage("Đã hủy khôi phục")
        return
    except (BackupError, OSError) as exc:
        QMessageBox.warning(window, "Không khôi phục được", file_error_message(exc))
        return
    command = 'Word_Support.exe' if FROZEN else 'python main.py'
    QMessageBox.information(window, "Đã khôi phục",
                            f"Dữ liệu đã được kiểm tra tại\n{result}\n\n"
                            f'Mở lại bằng {command} --workspace "{result}".')
