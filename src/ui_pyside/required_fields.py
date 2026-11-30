"""Hộp thoại cấu hình và điều hướng các trường bắt buộc."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog, QDialogButtonBox, QHeaderView, QLabel, QListWidget, QListWidgetItem,
    QTreeWidget, QTreeWidgetItem, QVBoxLayout,
)


class RequiredFieldsDialog(QDialog):
    def __init__(self, parent, template, fields, required):
        super().__init__(parent)
        self.setWindowTitle("Trường bắt buộc của mẫu")
        self.resize(560, 455)
        layout = QVBoxLayout(self)
        title = QLabel(template)
        title.setTextFormat(Qt.TextFormat.PlainText)
        title.setWordWrap(True)
        layout.addWidget(title)
        layout.addWidget(QLabel("Đánh dấu các trường phải nhập trước khi xuất."))
        self.fields = QListWidget()
        layout.addWidget(self.fields, 1)
        for field in dict.fromkeys((*fields, *required)):
            item = QListWidgetItem(field if field in fields else f"{field} (Thẻ không còn trong mẫu)")
            item.setToolTip(item.text())
            item.setData(Qt.ItemDataRole.UserRole, field)
            item.setCheckState(Qt.CheckState.Checked if field in required else Qt.CheckState.Unchecked)
            self.fields.addItem(item)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save |
                                   QDialogButtonBox.StandardButton.Cancel)
        buttons.button(QDialogButtonBox.StandardButton.Save).setText("Lưu cấu hình")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def required_fields(self):
        return [self.fields.item(row).data(Qt.ItemDataRole.UserRole)
                for row in range(self.fields.count())
                if self.fields.item(row).checkState() == Qt.CheckState.Checked]


class CompletionDialog(QDialog):
    def __init__(self, parent, issues, reports):
        super().__init__(parent)
        self.setWindowTitle("Trường cần hoàn tất")
        self.resize(695, 485)
        self.field = None
        layout = QVBoxLayout(self)
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["Mẫu / Trường", "Cần sửa"])
        self.tree.header().setStretchLastSection(False)
        self.tree.header().setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        self.tree.header().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.tree.setColumnWidth(0, 320)
        layout.addWidget(self.tree, 1)
        first = None
        for name, entries in issues.items():
            group = QTreeWidgetItem(self.tree, [name])
            group.setFirstColumnSpanned(True)
            group.setToolTip(0, name)
            for issue in entries:
                item = QTreeWidgetItem(group, [issue.location, issue.message])
                item.setToolTip(0, issue.location)
                item.setToolTip(1, issue.message)
                if issue.location in reports[name].fields:
                    item.setData(0, Qt.ItemDataRole.UserRole, issue.location)
                    if first is None:
                        first = item
        self.tree.expandAll()
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        self.go = buttons.addButton("Đi tới ô nhập", QDialogButtonBox.ButtonRole.ActionRole)
        self.go.clicked.connect(self._jump)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.tree.currentItemChanged.connect(self._update)
        self.tree.itemActivated.connect(self._jump)
        self.tree.setCurrentItem(first or self.tree.topLevelItem(0))
        self._update()

    def _selected_field(self):
        item = self.tree.currentItem()
        return item.data(0, Qt.ItemDataRole.UserRole) if item else None

    def _update(self):
        self.go.setEnabled(bool(self._selected_field()))

    def _jump(self):
        self.field = self._selected_field()
        if self.field:
            self.accept()
