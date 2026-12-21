"""Hộp thoại cấu hình và điều hướng các trường bắt buộc."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDialogButtonBox, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
    QPushButton, QTableWidget, QTableWidgetItem, QTreeWidget, QTreeWidgetItem, QVBoxLayout, QWidget,
)

from src.services.data_validation import RULES, configured_rule, suggested_rule
from src.services.placeholder_service import split_record
from src.utils.text_utils import fold


class RequiredFieldsDialog(QDialog):
    def __init__(self, parent, template, fields, required, configured=None, *, allow_shared=False):
        super().__init__(parent)
        self.setWindowTitle("Trường bắt buộc và kiểm tra dữ liệu")
        self.resize(930, 500)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(8)
        title = QLabel(template)
        title.setProperty("sectionHeading", True)
        title.setTextFormat(Qt.TextFormat.PlainText)
        title.setWordWrap(True)
        layout.addWidget(title)
        hint = QLabel("Đánh dấu Bắt buộc để bật điều kiện. Bỏ dấu chọn để tạm tắt và giữ thiết lập.")
        hint.setWordWrap(True)
        layout.addWidget(hint)
        filters = QHBoxLayout()
        self.search = QLineEdit(placeholderText="Tìm tên trường")
        self.search.setAccessibleName("Tìm tên trường")
        self.search.setClearButtonEnabled(True)
        filters.addWidget(self.search, 1)
        for label, state in (("Chọn tất cả", Qt.CheckState.Checked), ("Bỏ chọn", Qt.CheckState.Unchecked)):
            button = QPushButton(label)
            button.setToolTip("Áp dụng cho các trường đang hiển thị.")
            button.clicked.connect(lambda checked=False, state=state: self._set_visible_checks(state))
            filters.addWidget(button)
        layout.addLayout(filters)
        self.error = QLabel()
        self.error.setTextFormat(Qt.TextFormat.PlainText)
        self.error.setProperty("validationError", True)
        self.error.setWordWrap(True)
        self.error.hide()
        layout.addWidget(self.error)
        configured = configured or {}
        names = tuple(dict.fromkeys((*fields, *required, *configured)))
        self.group = QComboBox()
        self.allow_shared = QCheckBox("Cho phép dùng cùng một hồ sơ ở nhiều vai trò trong mẫu này")
        self.allow_shared.setChecked(allow_shared)
        groups = dict.fromkeys(record for name in names if (record := split_record(name)[0]))
        if groups:
            self.group.setAccessibleName("Nhóm nguồn dữ liệu")
            self.group.addItem("Tất cả các nhóm", None)
            self.group.addItem("Thông tin chung", "")
            for record in groups:
                self.group.addItem(record.capitalize(), record)
            filters.insertWidget(0, self.group)
        self.table = QTableWidget(len(names), 5)
        self.table.setHorizontalHeaderLabels(["Bắt buộc", "Tên trường", "Điều kiện kiểm tra", "Tham số", "Trạng thái"])
        self.table.verticalHeader().hide()
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.resizeSection(2, 220)
        header.resizeSection(3, 175)
        header.resizeSection(4, 155)
        layout.addWidget(self.table, 1)
        if groups:
            layout.addWidget(self.allow_shared)
        self.rows = {}
        self.updaters = {}
        self.removed = set()
        self.selection = None
        for row, field in enumerate(names):
            self._add_row(row, field, field in required, configured.get(field), field in fields)
        self.table.itemChanged.connect(self._update_row)
        self.search.textChanged.connect(self._filter_rows)
        self.group.currentIndexChanged.connect(lambda _: self._filter_rows(self.search.text()))
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save |
                                   QDialogButtonBox.StandardButton.Cancel)
        save = buttons.button(QDialogButtonBox.StandardButton.Save)
        save.setText("Lưu cấu hình")
        save.setProperty("primaryAction", True)
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("Hủy")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _add_row(self, row, field, required, configured, present):
        item = QTableWidgetItem()
        item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsUserCheckable)
        item.setCheckState(Qt.CheckState.Checked if required else Qt.CheckState.Unchecked)
        self.table.setItem(row, 0, item)
        record, base = split_record(field)
        name = QTableWidgetItem(f"{record.capitalize()} · {base}" if record else field)
        name.setToolTip(field)
        name.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
        self.table.setItem(row, 1, name)
        choice = QComboBox()
        choice.setAccessibleName(f"Điều kiện của {field}")
        for kind, spec in RULES.items():
            choice.addItem(spec.label, kind)
        self.table.setCellWidget(row, 2, choice)
        parameter_cell = QWidget()
        layout = QHBoxLayout(parameter_cell)
        layout.setContentsMargins(2, 0, 2, 0)
        entries = (QLineEdit(), QLineEdit())
        for entry in entries:
            layout.addWidget(entry)
        self.table.setCellWidget(row, 3, parameter_cell)

        def update(*_):
            active = item.checkState() == Qt.CheckState.Checked
            choice.setEnabled(active)
            labels = RULES[choice.currentData()].parameters
            for index, entry in enumerate(entries):
                entry.setVisible(index < len(labels))
                entry.setEnabled(active)
                if index < len(labels):
                    entry.setAccessibleName(f"{field} · {labels[index]}")
                    entry.setPlaceholderText(labels[index])
            if suggestion_button is not None:
                suggestion_button.setEnabled(active)

        suggestion = suggested_rule(base) if present else None
        suggestion_button = QPushButton("Dùng gợi ý") if suggestion else None
        if suggestion_button is not None:
            def suggest():
                kind, parameters = suggestion
                choice.setCurrentIndex(choice.findData(kind))
                for index, entry in enumerate(entries):
                    entry.setText(parameters[index] if index < len(parameters) else "")

            suggestion_button.clicked.connect(suggest)
            self.table.setCellWidget(row, 4, suggestion_button)
        elif not present:
            remove = QPushButton("Bỏ cấu hình cũ")
            remove.setToolTip("Trường không còn trong biểu mẫu.")
            def remove_row():
                self.removed.add(field)
                self.table.hideRow(row)

            remove.clicked.connect(remove_row)
            self.table.setCellWidget(row, 4, remove)
        if configured:
            choice.setCurrentIndex(choice.findData(configured["kind"]))
            for entry, value in zip(entries, configured["parameters"]):
                entry.setText(value)
        self.rows[field] = (item, choice, entries)
        self.updaters[row] = update
        choice.currentIndexChanged.connect(update)
        update()
        self.table.setRowHeight(row, 33)

    def _update_row(self, item):
        if item.column() == 0:
            self.updaters[item.row()]()

    def _filter_rows(self, query):
        query = fold(query.strip())
        group = self.group.currentData()
        for field, (item, _, _) in self.rows.items():
            record, _ = split_record(field)
            self.table.setRowHidden(item.row(), field in self.removed or query not in fold(field)
                                    or (group is not None and record != group))

    def _set_visible_checks(self, state):
        for item, _, _ in self.rows.values():
            if not self.table.isRowHidden(item.row()):
                item.setCheckState(state)

    def accept(self):
        required, settings = [], {}
        for field, (item, choice, entries) in self.rows.items():
            if field in self.removed:
                continue
            if item.checkState() == Qt.CheckState.Checked:
                required.append(field)
            kind = choice.currentData()
            if kind == "required":
                continue
            parameters = [entry.text().strip() for entry in entries[:len(RULES[kind].parameters)]]
            try:
                configured_rule(split_record(field)[1], kind, parameters)
            except ValueError as exc:
                self.error.setText(f"{field} — {exc}")
                self.error.show()
                if self.table.isRowHidden(item.row()):
                    self.group.setCurrentIndex(0)
                    self.search.clear()
                self.table.scrollToItem(item)
                return
            settings[field] = {"kind": kind, "parameters": parameters}
        self.selection = required, settings, self.allow_shared.isChecked()
        super().accept()


class CompletionDialog(QDialog):
    def __init__(self, parent, issues, reports, *, skip=False):
        super().__init__(parent)
        self.setWindowTitle("Trường cần hoàn tất")
        self.resize(695, 485)
        self.field = None
        self.skip = False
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
        if skip:
            proceed = buttons.addButton("Bỏ qua mẫu lỗi", QDialogButtonBox.ButtonRole.ActionRole)
            proceed.clicked.connect(self._skip)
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

    def _skip(self):
        self.skip = True
        self.accept()
