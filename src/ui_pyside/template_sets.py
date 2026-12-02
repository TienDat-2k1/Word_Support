"""Soạn danh sách biểu mẫu và thứ tự xuất cho một công việc."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QHBoxLayout, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QPushButton, QVBoxLayout,
)

from src.utils.text_utils import fold


class TemplateSetDialog(QDialog):
    def __init__(self, parent, available, existing_names, name="", paths=()):
        super().__init__(parent)
        self.setWindowTitle("Sửa bộ biểu mẫu" if name else "Tạo bộ biểu mẫu")
        self.resize(620, 485)
        self.available = list(available)
        self.known_paths = set(self.available)
        self.existing_names = {existing.casefold() for existing in existing_names if existing != name}
        layout = QVBoxLayout(self)
        self.name = QLineEdit(name)
        label = QLabel("Tên quy trình")
        label.setBuddy(self.name)
        layout.addWidget(label)
        layout.addWidget(self.name)
        self.template_search = QLineEdit()
        self.template_search.setPlaceholderText("Tìm mẫu theo tên hoặc nhóm")
        self.template_search.setAccessibleName("Tìm mẫu theo tên hoặc nhóm")
        self.template_search.setClearButtonEnabled(True)
        layout.addWidget(self.template_search)
        self.choices = QComboBox()
        self.choices.setAccessibleName("Mẫu có thể thêm")
        self.add = QPushButton("Thêm vào bộ")
        self.add.clicked.connect(self._add)
        choices = QHBoxLayout()
        choices.addWidget(self.choices, 1)
        choices.addWidget(self.add)
        layout.addLayout(choices)

        self.order = QListWidget()
        label = QLabel("Thứ tự xuất từ trên xuống")
        label.setBuddy(self.order)
        layout.addWidget(label)
        layout.addWidget(self.order, 1)
        for path in paths:
            self._append(path)
        buttons = QHBoxLayout()
        self.up = QPushButton("Lên")
        self.down = QPushButton("Xuống")
        self.remove = QPushButton("Bỏ mẫu khỏi bộ")
        for button, action in ((self.up, lambda: self._move(-1)),
                               (self.down, lambda: self._move(1)), (self.remove, self._remove)):
            button.clicked.connect(action)
            buttons.addWidget(button)
        buttons.addStretch()
        layout.addLayout(buttons)

        self.notice = QLabel()
        self.notice.setWordWrap(True)
        layout.addWidget(self.notice)
        actions = QDialogButtonBox(QDialogButtonBox.StandardButton.Save |
                                   QDialogButtonBox.StandardButton.Cancel)
        self.save = actions.button(QDialogButtonBox.StandardButton.Save)
        self.save.setText("Lưu bộ")
        actions.accepted.connect(self.accept)
        actions.rejected.connect(self.reject)
        layout.addWidget(actions)
        self.name.textChanged.connect(self._update)
        self.template_search.textChanged.connect(self._refresh_choices)
        self.order.currentRowChanged.connect(self._update)
        self._refresh_choices()
        self.order.setCurrentRow(0)
        self.name.setFocus()

    def paths(self):
        return [self.order.item(row).data(Qt.ItemDataRole.UserRole) for row in range(self.order.count())]

    def _append(self, path):
        item = QListWidgetItem(path if path in self.known_paths else f"{path} (Thiếu tệp)")
        item.setData(Qt.ItemDataRole.UserRole, path)
        item.setToolTip(item.text())
        self.order.addItem(item)

    def _refresh_choices(self):
        query = fold(self.template_search.text().strip())
        included = set(self.paths())
        selected = self.choices.currentData()
        self.choices.clear()
        self.choices.setPlaceholderText("Không tìm thấy mẫu có thể thêm" if query else "Không còn mẫu để thêm")
        for path in self.available:
            if path not in included and query in fold(path):
                self.choices.addItem(path, path)
        has_choices = self.choices.count() > 0
        if has_choices:
            self.choices.setCurrentIndex(max(0, self.choices.findData(selected)))
        self.choices.setEnabled(has_choices)
        self.add.setEnabled(has_choices)
        self._update()

    def _add(self):
        path = self.choices.currentData()
        if path:
            self._append(path)
            self.order.setCurrentRow(self.order.count() - 1)
            self._refresh_choices()

    def _remove(self):
        row = self.order.currentRow()
        if row >= 0:
            self.order.takeItem(row)
            self._refresh_choices()

    def _move(self, offset):
        row = self.order.currentRow()
        target = row + offset
        if row >= 0 and 0 <= target < self.order.count():
            self.order.insertItem(target, self.order.takeItem(row))
            self.order.setCurrentRow(target)

    def _update(self):
        row = self.order.currentRow()
        count = self.order.count()
        self.up.setEnabled(row > 0)
        self.down.setEnabled(0 <= row < count - 1)
        self.remove.setEnabled(row >= 0)
        name = self.name.text().strip()
        if not name:
            message = "Nhập tên cho bộ biểu mẫu."
        elif name.casefold() in self.existing_names:
            message = "Tên bộ đã được sử dụng."
        elif not count:
            message = "Thêm ít nhất một biểu mẫu."
        else:
            message = ""
        self.save.setEnabled(not message)
        self.notice.setText(message)
        self.notice.setVisible(bool(message))

    def accept(self):
        if self.save.isEnabled():
            super().accept()
