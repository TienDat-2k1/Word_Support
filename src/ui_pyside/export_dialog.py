"""Xem kết quả xuất, mở tài liệu đã tạo hoặc thử lại mẫu lỗi."""
from pathlib import Path
from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QDialog, QHBoxLayout, QLabel, QMessageBox, QPlainTextEdit, QPushButton, QTreeWidget, QTreeWidgetItem, QVBoxLayout,
)


def show_export_results(window, rows, output, notice=""):
    dialog = QDialog(window)
    dialog.setWindowTitle("Kết quả xuất Word")
    dialog.resize(940, 520)
    layout = QVBoxLayout(dialog)
    success = sum(row.path is not None for row in rows)
    pending = []
    failed = [row.name for row in rows if row.error]
    stopped = [row.name for row in rows if row.stopped]
    title = f"Đã xuất {success}/{len(rows)} mẫu · {len(failed)} lỗi · {len(stopped)} chưa xuất"
    window.statusBar().showMessage(title)
    label = QLabel(title + "\n" + output + ("\n" + notice if notice else ""))
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setWordWrap(True)
    layout.addWidget(label)

    tree = QTreeWidget()
    tree.setHeaderLabels(["Biểu mẫu", "Kết quả", "Tệp xuất", "Trường còn thiếu"])
    tree.setSelectionMode(QTreeWidget.SelectionMode.ExtendedSelection)
    tree.setColumnWidth(0, 235)
    tree.setColumnWidth(1, 95)
    tree.setColumnWidth(2, 280)
    tree.setRootIsDecorated(False)
    layout.addWidget(tree, 2)
    detail = QPlainTextEdit()
    detail.setAccessibleName("Chi tiết xuất Word")
    detail.setReadOnly(True)
    layout.addWidget(detail, 1)
    for row in rows:
        status = "Đã xuất" if row.path else "Chưa xuất" if row.stopped else "Lỗi"
        filename = Path(row.path).name if row.path else ""
        missing = ", ".join(row.missing)
        item = QTreeWidgetItem(tree, [row.name, status, filename, missing])
        item.setToolTip(0, row.name)
        item.setToolTip(2, row.path or "")
        item.setToolTip(3, missing)

    def selected():
        indexes = sorted(tree.indexOfTopLevelItem(item) for item in tree.selectedItems())
        return [rows[index] for index in indexes]

    def remember(names):
        if names:
            pending.extend(names)
            dialog.accept()

    def update_details():
        current = selected()
        details = []
        for row in current:
            status = f"Tệp xuất: {row.path}" if row.path else row.error or "Chưa xuất"
            lines = [row.name, status]
            if row.missing:
                lines.append("Trường còn thiếu: " + ", ".join(row.missing))
            details.append("\n".join(lines))
        detail.setPlainText("\n\n".join(details))
        retry_one.setEnabled(any(row.error for row in current))
        open_file.setEnabled(len(current) == 1 and bool(current[0].path))

    tools = QHBoxLayout()
    layout.addLayout(tools)
    open_folder = QPushButton("Mở thư mục")
    open_folder.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(output)))
    tools.addWidget(open_folder)

    def open_output():
        current = selected()
        if len(current) != 1 or not current[0].path:
            return
        path = Path(current[0].path)
        if not path.is_file() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path.resolve()))):
            QMessageBox.warning(dialog, "Không mở được tệp đã xuất",
                                f"Kiểm tra tệp và ứng dụng đọc tài liệu Word.\n{path}")

    open_file = QPushButton("Mở tệp đã xuất")
    open_file.clicked.connect(open_output)
    tools.addWidget(open_file)
    retry_one = QPushButton("Thử lại mẫu lỗi đã chọn")
    retry_one.clicked.connect(lambda: remember([row.name for row in selected() if row.error]))
    retry_one.setVisible(bool(failed))
    tools.addWidget(retry_one)
    if failed:
        retry = QPushButton("Thử lại tất cả mẫu lỗi")
        retry.clicked.connect(lambda: remember(failed))
        tools.addWidget(retry)
    if stopped:
        resume = QPushButton("Tiếp tục mẫu chưa xuất")
        resume.clicked.connect(lambda: remember(stopped))
        tools.addWidget(resume)
    tools.addStretch()
    close = QPushButton("Đóng")
    close.clicked.connect(dialog.reject)
    tools.addWidget(close)
    tree.itemSelectionChanged.connect(update_details)
    if rows:
        first = next((i for i, row in enumerate(rows) if row.error or row.stopped), 0)
        tree.setCurrentItem(tree.topLevelItem(first))
    update_details()
    tree.setFocus()
    dialog.exec()
    return pending
