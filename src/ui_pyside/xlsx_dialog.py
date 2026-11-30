"""Xem trước và xuất các thay đổi vào tệp Excel đã nhập."""
from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtWidgets import (
    QDialog, QDialogButtonBox, QFileDialog, QHeaderView, QLabel, QMessageBox, QTableView, QVBoxLayout,
)

from src.services.task_service import TaskCancelled
from src.services.xlsx_service import XlsxError, prepare_xlsx_export, write_xlsx_export
from src.utils.file_utils import file_error_message


class XlsxChanges(QAbstractTableModel):
    headers = ("Hồ sơ", "Trang tính", "Ô", "Trong tệp nguồn", "Sau khi cập nhật")

    def __init__(self, changes, parent):
        super().__init__(parent)
        self.changes = changes

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.changes)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.headers)

    def headerData(self, section, orientation, role):
        if orientation == Qt.Orientation.Horizontal and role == Qt.ItemDataRole.DisplayRole:
            return self.headers[section]
        return super().headerData(section, orientation, role)

    def data(self, index, role):
        if index.isValid() and role in (Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ToolTipRole):
            change = self.changes[index.row()]
            return (change.name, change.sheet, change.address, change.before, change.after)[index.column()]
        return None


class XlsxPreview(QDialog):
    def __init__(self, plan, parent):
        super().__init__(parent)
        self.setWindowTitle("Xem trước cập nhật Excel")
        self.resize(850, 500)
        self.overwrite = False
        layout = QVBoxLayout(self)
        summary = QLabel(f"{plan.path}\n{len(plan.changes)} ô sẽ cập nhật từ các hồ sơ đã lưu cùng tệp nguồn.")
        summary.setTextFormat(Qt.TextFormat.PlainText)
        summary.setWordWrap(True)
        layout.addWidget(summary)
        table = QTableView()
        table.setModel(XlsxChanges(plan.changes, table))
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        layout.addWidget(table)
        if plan.skipped:
            shown = "\n".join(plan.skipped[:8])
            if len(plan.skipped) > 8:
                shown += "…"
            skipped = QLabel(f"Bỏ qua {len(plan.skipped)} ô\n{shown}")
            skipped.setTextFormat(Qt.TextFormat.PlainText)
            skipped.setWordWrap(True)
            layout.addWidget(skipped)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Cancel)
        copy = buttons.addButton("Xuất bản sao…", QDialogButtonBox.ButtonRole.AcceptRole)
        original = buttons.addButton("Ghi vào tệp gốc…", QDialogButtonBox.ButtonRole.ActionRole)
        copy.setEnabled(bool(plan.changes))
        original.setEnabled(bool(plan.changes))
        copy.setDefault(bool(plan.changes))
        original.clicked.connect(self._choose_original)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _choose_original(self):
        self.overwrite = True
        self.accept()


def export_linked_xlsx(window):
    index = window.record_index
    store = window.store
    source = store.records[index].get("xlsx_source") if index is not None else None
    if not source:
        QMessageBox.information(window, "Chưa có liên kết Excel",
                                "Chọn hồ sơ được nhập từ tệp .xlsx có lưu liên kết với tệp nguồn.")
        return
    if window._snapshot() != window.saved:
        buttons = QMessageBox.StandardButton
        answer = QMessageBox.question(window, "Hồ sơ chưa lưu", "Lưu hồ sơ trước khi xuất Excel?",
                                      buttons.Save | buttons.Cancel, buttons.Save)
        if answer != buttons.Save or not window.save_record():
            return

    try:
        plan = window._run_task("Đang đối chiếu tệp Excel…", prepare_xlsx_export, store, source)
        if not (plan.changes or plan.skipped):
            QMessageBox.information(window, "Không có thay đổi", "Các ô đã ghép khớp với tệp nguồn.")
            return
        preview = XlsxPreview(plan, window)
        if not preview.exec():
            return
        if preview.overwrite:
            destination = plan.path
            buttons = QMessageBox.StandardButton
            answer = QMessageBox.question(window, "Xác nhận ghi vào tệp gốc",
                                          f"Cập nhật {len(plan.changes)} ô trong tệp này?\n{destination}\n"
                                          "Ứng dụng sẽ lưu một bản sao trước khi thay tệp.",
                                          buttons.Yes | buttons.No, buttons.No)
            if answer != buttons.Yes:
                return
        else:
            suggested = plan.path.with_name(f"{plan.path.stem}.da-cap-nhat.xlsx")
            filename, _ = QFileDialog.getSaveFileName(window, "Lưu bản sao Excel", str(suggested),
                                                       "Tệp Excel (*.xlsx)")
            if not filename:
                return
            destination = filename if filename.lower().endswith(".xlsx") else filename + ".xlsx"
        backup = window._run_task("Đang ghi tệp Excel…", write_xlsx_export, store, plan, destination,
                                  preview.overwrite)
    except TaskCancelled:
        window.statusBar().showMessage("Đã hủy cập nhật Excel")
        return
    except PermissionError:
        QMessageBox.warning(window, "Không truy cập được tệp Excel",
                            "Kiểm tra quyền truy cập. Nếu tệp đang mở trong Excel, hãy đóng tệp rồi thử lại.")
        return
    except (XlsxError, OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không xuất được Excel", file_error_message(exc))
        return
    message = f"Đã cập nhật {len(plan.changes)} ô.\n{destination}"
    if backup:
        message += f"\nBản sao trước khi cập nhật:\n{backup}"
    QMessageBox.information(window, "Đã xuất Excel", message)
