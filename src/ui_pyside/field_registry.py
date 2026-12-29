"""Manage and synchronize the workspace field registry."""
from collections import Counter
from functools import partial

from PySide6.QtCore import QFileSystemWatcher, QObject, Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QFormLayout, QHBoxLayout, QHeaderView, QLabel,
    QLineEdit, QMessageBox, QPlainTextEdit, QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout,
)

from src.services.data_validation import RULES
from src.services.field_catalog_service import catalog_path
from src.services.field_registry import DATA_TYPES, FieldRegistryRepository
from src.ui_pyside.messages import show_report
from src.utils.file_utils import file_error_message, open_path
from src.utils.text_utils import fold


class FieldSync(QObject):
    changed = Signal()

    def __init__(self, window, template_root):
        super().__init__(window)
        self.window = window
        self.repo = FieldRegistryRepository(template_root)
        self.pending = None
        self.status = self.repo.registry.warning
        self.last_summary = ""
        self.future = None
        self.refreshing = False
        self.closed = False
        self.watcher = QFileSystemWatcher(self)
        self.debounce = QTimer(self, singleShot=True, interval=500)
        self.debounce.timeout.connect(self._start)
        self.watcher.directoryChanged.connect(self._schedule)
        self.watcher.fileChanged.connect(self._schedule)
        self.poll = QTimer(self, interval=75)
        self.poll.timeout.connect(self._finish)
        self._watch()

    def _watch(self):
        try:
            path = catalog_path(self.repo.root)
        except OSError:
            return
        if self.repo.root.is_dir() and str(self.repo.root) not in self.watcher.directories():
            self.watcher.addPath(str(self.repo.root))
        watched = self.watcher.files()
        for stale_path in watched:
            if stale_path != str(path):
                self.watcher.removePath(stale_path)
        if path.is_file() and str(path) not in watched:
            self.watcher.addPath(str(path))

    def _schedule(self, _path):
        self.debounce.start()

    def _start(self):
        if self.closed:
            return
        if self.future is not None or self.refreshing:
            self.debounce.start()
            return
        try:
            self.future = self.window.executor.submit(self.repo.preview)
        except RuntimeError:
            self.stop()
            return
        self.poll.start()

    def stop(self):
        self.closed = True
        self.debounce.stop()
        self.poll.stop()
        self.watcher.blockSignals(True)

    def _finish(self):
        if not self.future.done():
            return
        self.poll.stop()
        future, self.future = self.future, None
        self._watch()
        try:
            self._receive(future.result())
        except (OSError, ValueError) as exc:
            self._notify(file_error_message(exc))

    def _receive(self, preview):
        self.pending = preview if preview.pending else None
        if preview.summary():
            self.last_summary = preview.summary()
        if not preview.catalog.valid:
            self._notify(preview.catalog.warning)
        elif self.repo.registry.warning:
            self._notify(self.repo.registry.warning)
        elif preview.removed:
            self._notify("Danh mục có trường bị bỏ hoặc đổi tên. Mở Dữ liệu → Danh mục trường để xác nhận.")
        elif preview.pending or not self.repo.registry.loaded:
            self.apply(preview)
        else:
            self._notify(preview.catalog.warning or "Danh mục đã đồng bộ.")

    def _notify(self, message):
        self.status = message
        self.changed.emit()
        self.window.statusBar().showMessage(message)

    def apply(self, preview, renames=None):
        self.repo.apply(preview, renames)
        if renames:
            self.last_summary += "\n" + "\n".join(f"Đổi tên: {old} → {new}" for new, old in renames.items())
        self.pending = None
        self._notify(preview.catalog.warning or "Danh mục đã đồng bộ.")

    def refresh(self, *, manual=False):
        if self.closed:
            return
        if self.future is not None or self.refreshing:
            if manual:
                self._notify("Đang đọc danh mục. Hãy thử lại sau khi hoàn tất.")
            return
        self.refreshing = True
        try:
            if manual:
                self.repo.reload()
            preview = self.window._run_task("Đang đọc danh mục trường…",
                                            partial(self.repo.preview, force=manual), cancellable=False)
            self._watch()
            if manual and preview.pending and preview.catalog.valid:
                self.pending = preview
                self.last_summary = preview.summary()
                self._notify("Có thay đổi đang chờ xác nhận.")
            else:
                self._receive(preview)
        except (OSError, ValueError) as exc:
            self._notify(file_error_message(exc))
        finally:
            self.refreshing = False


class RegistryDialog(QDialog):
    def __init__(self, window):
        super().__init__(window)
        self.window = window
        self.sync = window.field_sync
        self.setWindowTitle("Danh mục trường")
        self.resize(1020, 560)
        layout = QVBoxLayout(self)
        self.status = QLabel(wordWrap=True)
        self.status.setTextFormat(Qt.TextFormat.PlainText)
        layout.addWidget(self.status)
        tools = QHBoxLayout()
        for label, action in (
            ("Mở tài liệu Word", window._open_field_catalog),
            ("Mở thư mục", lambda: open_path(self.sync.repo.root)),
            ("Đồng bộ lại…", self._resync),
            ("Xem thay đổi…", self._show_changes),
            ("Khôi phục…", self._restore),
        ):
            button = QPushButton(label)
            button.clicked.connect(action)
            tools.addWidget(button)
        tools.addStretch()
        layout.addLayout(tools)
        filters = QHBoxLayout()
        self.search = QLineEdit(placeholderText="Tìm tên, nhóm hoặc alias", clearButtonEnabled=True)
        self.group = QComboBox()
        self.filter = QComboBox()
        self.filter.addItems(("Mọi trạng thái", "Đang sử dụng", "Ngừng sử dụng", "Chưa khai báo"))
        filters.addWidget(self.search, 1)
        filters.addWidget(self.group)
        filters.addWidget(self.filter)
        layout.addLayout(filters)
        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(("Tên trường", "Nhóm", "Kiểu", "Alias", "Trạng thái", "Số mẫu tham chiếu"))
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        layout.addWidget(self.table, 1)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        buttons.button(QDialogButtonBox.StandardButton.Close).setText("Đóng")
        settings = buttons.addButton("Thuộc tính / ánh xạ…", QDialogButtonBox.ButtonRole.ActionRole)
        settings.clicked.connect(self._edit)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.table.cellDoubleClicked.connect(self._edit)
        self.search.textChanged.connect(self._render)
        self.group.currentIndexChanged.connect(self._render)
        self.filter.currentIndexChanged.connect(self._render)
        self.sync.changed.connect(self._refresh)
        self._refresh()

    def _refresh(self):
        registry = self.window.field_catalog
        self.status.setText(self.sync.status or "Danh mục đang được đọc.")
        group = self.group.currentText()
        self.group.blockSignals(True)
        self.group.clear()
        self.group.addItems(("Tất cả nhóm", *dict.fromkeys(entry.group for entry in registry.definitions)))
        self.group.setCurrentIndex(max(0, self.group.findText(group)))
        self.group.blockSignals(False)
        self._render()

    def _render(self, *_):
        registry = self.window.field_catalog
        counts = Counter()
        for report in self.window.reports.values():
            if report.checked:
                counts.update({registry.identity(name) for name in report.profile_fields})
        states = {"active": 1, "retired": 2, "legacy": 3}
        state = self.filter.currentIndex()
        group = self.group.currentText() if self.group.currentIndex() > 0 else ""
        fields = [(entry.canonical_name, entry.group, entry.effective_type, ", ".join(entry.alternate_names),
                   entry.status, entry.field_id) for entry in registry.definitions]
        fields.extend((field, "", "", "", "legacy", "") for field in self.window.field_choices()
                      if registry.resolve(field) is None)
        query = fold(self.search.text())
        fields = [row for row in fields if (not state or states[row[4]] == state)
                  and (not group or row[1] == group) and query in fold(" ".join(row[:4]))]
        self.table.setRowCount(len(fields))
        labels = ("", "Đang sử dụng", "Ngừng sử dụng", "Chưa khai báo")
        for row, (name, group, kind, aliases, state, field_id) in enumerate(fields):
            values = (name, group, kind, aliases, labels[states[state]], str(counts[registry.identity(name)]))
            for column, value in enumerate(values):
                item = QTableWidgetItem(value)
                if column == 0:
                    item.setData(Qt.ItemDataRole.UserRole, field_id)
                self.table.setItem(row, column, item)

    def _show_changes(self):
        pending = self.sync.pending
        if pending is None:
            show_report(self, "Thay đổi danh mục", self.sync.last_summary or self.sync.status)
        else:
            self._confirm(pending)

    def _resync(self):
        self.sync.refresh(manual=True)
        if self.sync.pending:
            self._confirm(self.sync.pending)

    def _confirm(self, preview):
        dialog = QDialog(self)
        dialog.setWindowTitle("Xác nhận thay đổi danh mục")
        layout = QVBoxLayout(dialog)
        layout.addWidget(QPlainTextEdit(plainText=preview.summary(), readOnly=True))
        form = QFormLayout()
        targets = {}
        if preview.added and preview.removed:
            layout.addWidget(QLabel("Nếu đổi tên, chọn trường cũ tương ứng để giữ mã và dữ liệu."))
            for name in preview.added:
                combo = targets[name] = QComboBox()
                combo.addItems(("Trường mới", *preview.removed))
                form.addRow(name, combo)
        layout.addLayout(form)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Apply | QDialogButtonBox.StandardButton.Cancel)
        buttons.button(QDialogButtonBox.StandardButton.Apply).setText("Áp dụng")
        layout.addWidget(buttons)
        buttons.button(QDialogButtonBox.StandardButton.Apply).clicked.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            try:
                self.sync.apply(preview, {name: combo.currentText() for name, combo in targets.items()
                                          if combo.currentIndex()})
            except (ValueError, OSError) as exc:
                QMessageBox.warning(self, "Chưa đồng bộ được", file_error_message(exc))

    def _restore(self):
        if not show_report(self, "Khôi phục danh mục", "Khôi phục cấu hình và định danh từ bản trước. "
                           "Đồng bộ lại để áp dụng các khai báo hiện có trong Word.",
                           confirm=True, confirm_text="Khôi phục"):
            return
        try:
            self.sync.repo.restore()
            self.sync.pending = None
            self.sync._notify("Đã khôi phục cấu hình. Có thể đồng bộ lại với Word.")
        except (ValueError, OSError) as exc:
            QMessageBox.warning(self, "Chưa khôi phục được", file_error_message(exc))

    def _edit(self, *_):
        item = self.table.item(self.table.currentRow(), 0)
        if item is None:
            return
        field_id = item.data(Qt.ItemDataRole.UserRole)
        registry = self.window.field_catalog
        if not field_id:
            self._map_legacy(item.text())
            return
        entry = registry.by_id[field_id]
        dialog = QDialog(self)
        dialog.setWindowTitle(entry.canonical_name)
        form = QFormLayout(dialog)
        inputs = {"aliases": QLineEdit(" | ".join(entry.aliases)), "data_type": QComboBox(),
                  "default_value": QLineEdit(entry.default_value), "rule_kind": QComboBox(),
                  "choices": QLineEdit(" | ".join(entry.choices)), "description": QLineEdit(entry.description)}
        inputs["data_type"].addItems(("", *DATA_TYPES))
        inputs["data_type"].setCurrentText(entry.data_type)
        inputs["rule_kind"].addItem("Không có", "")
        for key, rule in RULES.items():
            if key != "required":
                inputs["rule_kind"].addItem(rule.label, key)
        inputs["rule_kind"].setCurrentIndex(max(0, inputs["rule_kind"].findData(entry.rule_kind)))
        form.addRow("Mã trường", QLabel(entry.field_id, textInteractionFlags=Qt.TextInteractionFlag.TextSelectableByMouse))
        if entry.former_names:
            form.addRow("Tên trước đây", QLabel(", ".join(entry.former_names)))
        for key, label in (("aliases", "Alias (phân cách bằng |)"), ("data_type", "Kiểu dữ liệu"),
                           ("default_value", "Giá trị mặc định"), ("rule_kind", "Quy tắc kiểm tra"),
                           ("choices", "Giá trị lựa chọn (phân cách bằng |)"), ("description", "Mô tả")):
            form.addRow(label, inputs[key])
        parameters = [QLineEdit(), QLineEdit()]
        for index, control in enumerate(parameters):
            if index < len(entry.rule_parameters):
                control.setText(entry.rule_parameters[index])
            form.addRow(f"Tham số {index + 1}", control)

        def update_parameters():
            rule = RULES.get(inputs["rule_kind"].currentData())
            for index, control in enumerate(parameters):
                label = rule.parameters[index] if rule and index < len(rule.parameters) else ""
                control.setPlaceholderText(label)
                form.setRowVisible(control, bool(label))

        inputs["rule_kind"].currentIndexChanged.connect(update_parameters)
        update_parameters()
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        form.addRow(buttons)

        def save():
            kind = inputs["rule_kind"].currentData()
            changes = {key: inputs[key].text().strip() for key in ("default_value", "description")}
            for key in ("aliases", "choices"):
                changes[key] = tuple(dict.fromkeys(part.strip() for part in inputs[key].text().split("|") if part.strip()))
            changes.update(data_type=inputs["data_type"].currentText(), rule_kind=kind,
                           rule_parameters=tuple(control.text() for control in parameters if not control.isHidden()))
            if self._configure(field_id, changes):
                dialog.accept()

        buttons.accepted.connect(save)
        buttons.rejected.connect(dialog.reject)
        dialog.exec()

    def _map_legacy(self, name):
        from PySide6.QtWidgets import QInputDialog

        registry = self.window.field_catalog
        if not registry.fields:
            QMessageBox.information(self, "Trường chưa khai báo",
                                    f"Thêm tên trường vào {catalog_path(self.sync.repo.root).name} rồi đồng bộ.")
            return
        target, accepted = QInputDialog.getItem(
            self, "Ánh xạ trường cũ", f"Dùng “{name}” làm alias của trường chuẩn", registry.fields, editable=False)
        if accepted:
            entry = registry.resolve(target)
            self._configure(entry.field_id, {"aliases": (*entry.aliases, name)})

    def _configure(self, field_id, changes):
        try:
            self.sync.repo.configure(field_id, **changes)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Chưa lưu được thuộc tính", file_error_message(exc))
            return False
        self.sync._notify("Đã lưu thuộc tính trường.")
        return True
