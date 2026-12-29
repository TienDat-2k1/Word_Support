"""Ghép cột, xem trước và xác nhận lô nhập trên Qt."""
from functools import partial
from pathlib import Path

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFileDialog, QHeaderView, QHBoxLayout,
    QInputDialog, QLabel, QMessageBox, QPushButton, QTableView, QTableWidget, QTableWidgetItem,
    QVBoxLayout,
)

from src.services import import_service as services
from src.services.profile_identity import profile_codes
from src.services.task_service import TaskCancelled
from src.ui_pyside.messages import show_report
from src.utils.file_utils import file_error_message, open_path


class MappingDialog(QDialog):
    def __init__(self, parent, table, known, focus, mapping, filename):
        super().__init__(parent)
        self.setWindowTitle("Ghép cột với trường")
        self.resize(850, 580)
        self.result_mapping = None
        self.controls = {}
        self.focus_fields = focus
        self.suggestions = services.suggest_fields(table, mapping, known)
        layout = QVBoxLayout(self)
        header = QLabel(f"{filename} — chọn trường cho từng cột")
        header.setTextFormat(Qt.TextFormat.PlainText)
        header.setWordWrap(True)
        layout.addWidget(header)
        grid = QTableWidget(len(mapping), 4)
        grid.setHorizontalHeaderLabels(["Cột", "Dữ liệu mẫu", "Ghép với", "Gợi ý"])
        grid.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        grid.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        layout.addWidget(grid)
        fields = list(dict.fromkeys([*focus, *known]))
        for row, column in enumerate(sorted(mapping)):
            title = f"{services.column_label(column)} · {table.headers[column]}"
            grid.setItem(row, 0, QTableWidgetItem(title))
            grid.setItem(row, 1, QTableWidgetItem(services.sample_values(table, column)))
            grid.setItem(row, 3, QTableWidgetItem(self.suggestions.get(column, "")))
            combo = QComboBox()
            combo.addItem("Bỏ qua", None)
            combo.addItem("Tên hồ sơ", services.TARGET_NAME)
            for field in fields:
                combo.addItem(field, field)
            combo.setCurrentIndex(max(0, combo.findData(mapping[column])))
            combo.currentIndexChanged.connect(self._update)
            grid.setCellWidget(row, 2, combo)
            self.controls[column] = combo

        self.status = QLabel()
        self.status.setTextFormat(Qt.TextFormat.PlainText)
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.next_button = buttons.button(QDialogButtonBox.StandardButton.Ok)
        self.next_button.setText("Tiếp tục")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        suggestions = buttons.addButton("Dùng các gợi ý", QDialogButtonBox.ButtonRole.ActionRole)
        suggestions.clicked.connect(self._apply_suggestions)
        layout.addWidget(buttons)
        QShortcut(QKeySequence("Ctrl+Return"), self, self.accept)
        self._update()
        if self.controls:
            next(iter(self.controls.values())).setFocus()

    def mapping(self):
        return {column: combo.currentData() for column, combo in self.controls.items()}

    def _update(self):
        mapping = self.mapping()
        errors = services.validate_mapping(mapping)
        used = set(mapping.values())
        missing = [field for field in self.focus_fields if field not in used]
        self.status.setText("\n".join(errors) if errors else
                            "Trường của mẫu chưa ghép — " + ", ".join(missing) if missing else
                            "Các trường của mẫu đang chọn đã được ghép.")
        self.next_button.setEnabled(not errors)

    def _apply_suggestions(self):
        mapping = services.apply_suggestions(self.mapping(), self.suggestions)
        for column, value in mapping.items():
            combo = self.controls[column]
            combo.setCurrentIndex(max(0, combo.findData(value)))

    def accept(self):
        if self.next_button.isEnabled():
            self.result_mapping = self.mapping()
            super().accept()


class PreviewRows(QAbstractTableModel):
    headers = ("Chọn", "Dòng tệp", "Hồ sơ từ tệp", "Dữ liệu mẫu", "Thao tác", "Mã định danh")

    def __init__(self, result, existing_records, parent):
        super().__init__(parent)
        self.result = result
        self.existing_records = existing_records
        self.existing = [record["name"] for record in existing_records]
        self.selection = services.ImportSelection(result.records, self.existing, result.row_numbers)
        self.matcher = None
        self.mode = services.DUP_SKIP
        self.plan = self.selection.plan(self.mode, self.existing)
        self.samples = [" · ".join(list(row["values"].values())[:3])[:140] for row in result.records]

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.selection)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.headers)

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if orientation == Qt.Orientation.Horizontal and role == Qt.ItemDataRole.DisplayRole:
            return self.headers[section]
        return None

    def flags(self, index):
        flags = super().flags(index)
        if index.isValid() and index.column() == 0:
            flags |= Qt.ItemFlag.ItemIsUserCheckable
        return flags

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        row, column = index.row(), index.column()
        if role == Qt.ItemDataRole.CheckStateRole and column == 0:
            return Qt.CheckState.Checked if self.selection.checked[row] else Qt.CheckState.Unchecked
        if role not in (Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ToolTipRole):
            return None
        if column == 4:
            return self.selection.action_text(self.plan[row])
        if column == 5:
            return (self.matcher.keys[row] or "—") if self.matcher else None
        return ("", self.result.row_numbers[row], self.result.records[row]["name"], self.samples[row])[column]

    def setData(self, index, value, role=Qt.ItemDataRole.EditRole):
        if not index.isValid() or index.column() != 0 or role != Qt.ItemDataRole.CheckStateRole:
            return False
        self.selection.set_checked([index.row()], Qt.CheckState(value) == Qt.CheckState.Checked)
        self.replan()
        return True

    def replan(self):
        self.plan = (self.matcher.plan(self.selection.selected_indices()) if self.matcher
                     else self.selection.plan(self.mode, self.existing))
        if self.rowCount():
            self.dataChanged.emit(self.index(0, 0), self.index(self.rowCount() - 1, len(self.headers) - 1),
                                  [Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ToolTipRole, Qt.ItemDataRole.CheckStateRole])

    def select_new_only(self):
        if not self.matcher:
            self.selection.select_new_only()
            return
        decisions = self.matcher.plan(range(len(self.selection)))
        self.selection.checked = [item is not None and item.action in ("add", "rename") for item in decisions]


class ImportDialog(QDialog):
    REMAP = 2

    def __init__(self, parent, result, records, revision, filename, identifier=None):
        super().__init__(parent)
        self.setWindowTitle("Xem trước lô nhập")
        self.resize(1000, 650)
        self.revision = revision
        self.batch = None
        self.model = PreviewRows(result, records, self)
        layout = QVBoxLayout(self)
        caption = QLabel(filename + "\n" + services.format_columns_info(result))
        caption.setTextFormat(Qt.TextFormat.PlainText)
        caption.setWordWrap(True)
        layout.addWidget(caption)
        keys = QHBoxLayout()
        label = QLabel("Đối chiếu theo")
        self.identifier = QComboBox()
        label.setBuddy(self.identifier)
        self.identifier.setAccessibleName("Đối chiếu theo")
        self.identifier.addItem("Tên hồ sơ", None)
        for field, (column, header) in result.mapped_columns.items():
            self.identifier.addItem(f"{services.column_label(column)} · {header} → {field}", field)
        keys.addWidget(label)
        keys.addWidget(self.identifier, 1)
        layout.addLayout(keys)
        tools = QHBoxLayout()
        for title, action in (("Chọn tất cả", lambda: self.model.selection.set_all(True)),
                              ("Bỏ chọn", lambda: self.model.selection.set_all(False)),
                              ("Chỉ hồ sơ mới", self.model.select_new_only)):
            control = QPushButton(title)
            control.clicked.connect(lambda checked=False, action=action: self._change(action))
            tools.addWidget(control)
        self.pick = QPushButton("Chọn hồ sơ khớp…")
        self.pick.clicked.connect(self._choose_target)
        tools.addWidget(self.pick)
        if result.issues:
            report = QPushButton(f"Báo cáo dòng/cột ({len(result.issues)})")
            report.clicked.connect(lambda: show_report(self, "Báo cáo dòng/cột", services.format_row_issues(result)))
            tools.addWidget(report)
        tools.addStretch()
        layout.addLayout(tools)

        self.view = view = QTableView()
        view.setModel(self.model)
        view.setSelectionBehavior(QTableView.SelectionBehavior.SelectRows)
        view.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        view.setColumnWidth(0, 52)
        view.setColumnWidth(2, 185)
        view.setColumnWidth(4, 290)
        view.setColumnWidth(5, 120)
        layout.addWidget(view, 1)

        self.mode = QComboBox()
        for mode, label in services.MODE_LABELS.items():
            self.mode.addItem(label, mode)
        layout.addWidget(self.mode)
        self.scope = QCheckBox("Tôi xác nhận chỉ nhập phần đã đọc và xem trước")
        self.scope.setChecked(not result.scope_notice)
        self.scope.setVisible(bool(result.scope_notice))
        if result.scope_notice:
            notice = QLabel(result.scope_notice)
            notice.setWordWrap(True)
            layout.addWidget(notice)
        layout.addWidget(self.scope)
        self.summary = QLabel()
        layout.addWidget(self.summary)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.confirm = buttons.button(QDialogButtonBox.StandardButton.Ok)
        remap = buttons.addButton("Ghép lại cột…", QDialogButtonBox.ButtonRole.ActionRole)
        remap.clicked.connect(lambda: self.done(self.REMAP))
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.mode.currentIndexChanged.connect(self._change_mode)
        self.identifier.currentIndexChanged.connect(self._change_identifier)
        self.scope.toggled.connect(self._update)
        self.model.dataChanged.connect(self._update)
        view.selectionModel().currentChanged.connect(self._update_target_button)
        view.doubleClicked.connect(self._choose_target)
        QShortcut(QKeySequence("Ctrl+Return"), self, self.accept)

        def toggle_selected():
            rows = sorted(index.row() for index in view.selectionModel().selectedRows())
            if rows:
                self._change(lambda: self.model.selection.set_checked(
                    rows, not self.model.selection.checked[rows[0]]))

        mark = QShortcut(QKeySequence("Space"), view, toggle_selected)
        mark.setContext(Qt.ShortcutContext.WidgetShortcut)
        selected = self.identifier.findData(identifier) if identifier else 0
        if selected > 0:
            self.identifier.setCurrentIndex(selected)
        else:
            self._change_identifier()
        view.setFocus()

    def _change(self, action):
        action()
        self.model.replan()

    def _change_mode(self):
        self.model.mode = self.mode.currentData()
        self.model.replan()

    def _change_identifier(self):
        field = self.identifier.currentData()
        self.model.matcher = services.IdentifierMatching(self.model.result, field, self.model.existing_records) if field else None
        self.mode.setVisible(not field)
        self.view.setColumnHidden(5, not field)
        self.model.replan()

    def _target(self):
        row = self.view.currentIndex().row()
        item = self.model.plan[row] if row >= 0 else None
        if isinstance(item, services.IdentifierDecision) and len(item.candidates) > 1:
            return row, item
        return None

    def _update_target_button(self, *_):
        self.pick.setVisible(self.model.matcher is not None)
        self.pick.setEnabled(self._target() is not None)

    def _choose_target(self, *_):
        selected = self._target()
        if selected is None:
            return
        row, decision = selected
        matcher = self.model.matcher
        codes = profile_codes(matcher.existing)
        labels = []
        for index in decision.candidates:
            record = matcher.existing[index]
            birth = record["values"].get("Ngày sinh")
            profile_id = record.get("profile_id")
            labels.append(" · ".join(part for part in (record["name"], birth, codes.get(profile_id, ""),
                                                       f"hồ sơ #{index + 1}") if part))
        current = decision.candidates.index(decision.target_index) if decision.target_index is not None else 0
        line = self.model.result.row_numbers[row]
        choice, ok = QInputDialog.getItem(self, "Chọn hồ sơ cần cập nhật",
                                          f"Dòng {line} · mã {matcher.keys[row]}", labels, current, False)
        if ok:
            matcher.choose(row, decision.candidates[labels.index(choice)])
            self.model.replan()

    def _update(self):
        count = self.model.selection.effective(self.model.plan)
        conflicts = self.model.selection.counts(self.model.plan)["conflict"]
        self.confirm.setEnabled(count > 0 and not conflicts and self.scope.isChecked())
        self.confirm.setText(f"Áp dụng {count} dòng")
        summary = self.model.selection.summary(self.model.plan, len(self.model.selection))
        if conflicts:
            summary += "\nChọn hồ sơ khớp, sửa dữ liệu nguồn hoặc bỏ chọn các dòng cần xử lý."
        self.summary.setText(summary)
        self._update_target_button()

    def accept(self):
        if self.confirm.isEnabled():
            self.batch = self.model.selection.confirm(self.model.plan, self.revision)
            super().accept()


def import_records(window):
    store = window.store
    known = window.field_choices()
    registry = window.field_catalog
    if store.load_error or not known:
        QMessageBox.warning(window, "Không nhập được hồ sơ",
                            store.load_error or "Thêm biểu mẫu có trường cần điền trước khi nhập.")
        return
    filename, _ = QFileDialog.getOpenFileName(window, "Nhập hồ sơ", "",
                                               "Excel hoặc CSV (*.xlsx *.xlsm *.csv *.tsv *.txt);;Tất cả (*)")
    if not filename:
        return
    try:
        table = window._run_task("Đang đọc bảng dữ liệu…", services.read_table, filename)
        mapping = services.auto_mapping(table, known, store.aliases, registry=registry)
        remap = bool(services.unmapped_columns(table, mapping, store.ignored_cols))
        identifier = None
        while True:
            if remap:
                dialog = MappingDialog(window, table, known, window.template_fields(), mapping, Path(filename).name)
                if not dialog.exec():
                    return
                mapping = dialog.result_mapping
                remap = False
            result = window._run_task("Đang chuẩn bị xem trước…", partial(services.build_records, registry=registry),
                                      table, known, mapping)
            if not result.records:
                report = "\n\n".join(filter(None, (services.format_nothing(result), services.format_row_issues(result))))
                if result.unmatched and show_report(window, "Ghép lại cột?", report, confirm=True):
                    remap = True
                    continue
                if not result.unmatched:
                    show_report(window, "Chưa có hồ sơ để nhập", report)
                return
            preview = ImportDialog(window, result, store.records, store.revision, Path(filename).name, identifier)
            choice = preview.exec()
            identifier = preview.identifier.currentData()
            if choice == ImportDialog.REMAP:
                remap = True
                continue
            if choice != QDialog.DialogCode.Accepted:
                window.statusBar().showMessage("Đã hủy nhập trước khi ghi")
                return
            batch = preview.batch
            index = window.record_index
            selected = store.records[index]["name"] if index is not None else None
            if batch.updates_record(index, selected) and not window._can_leave():
                return
            if batch.revision != store.revision:
                QMessageBox.information(window, "Cần xác nhận lại", "Hồ sơ vừa được lưu. Xem lại lô nhập.")
                continue
            break
        aliases, ignored = services.learn_columns(table, mapping)
        outcome = window._run_task("Đang sao lưu và ghi hồ sơ…", store.commit_import,
                                   batch, aliases, ignored, services.xlsx_source_mapping(table, mapping),
                                   cancellable=False)
    except TaskCancelled:
        window.statusBar().showMessage("Đã hủy nhập trước khi ghi")
        return
    except (RuntimeError, OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không nhập được hồ sơ", file_error_message(exc))
        return

    window._update_record_list()
    if index in outcome["updated_indices"]:
        window._load_draft(index)
    window.statusBar().showMessage("Đã nhập hồ sơ")
    summary = "\n\n".join(filter(None, (services.format_outcome(result, outcome), services.format_row_issues(result))))
    show_report(window, "Kết quả nhập hồ sơ", summary)


def make_sample(window):
    fields = window.field_catalog.choices(window.template_fields()) or window.known_fields()
    if not fields:
        QMessageBox.information(window, "Chưa có biểu mẫu", "Thêm biểu mẫu có trường trước khi tạo tệp Excel mẫu.")
        return
    filename, _ = QFileDialog.getSaveFileName(window, "Lưu tệp Excel mẫu", "Mau_nhap_ho_so.xlsx",
                                               "Excel (*.xlsx)")
    if not filename:
        return
    if Path(filename).suffix.lower() != ".xlsx":
        filename += ".xlsx"
    try:
        count = window._run_task("Đang tạo tệp Excel mẫu…", services.export_sample_xlsx,
                                 filename, fields, cancellable=False)
    except (RuntimeError, OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không tạo được tệp mẫu", file_error_message(exc))
        return
    choice = QMessageBox.question(window, "Đã tạo mẫu", f"Đã tạo {count} cột. Mở tệp Excel ngay?")
    if choice == QMessageBox.StandardButton.Yes:
        open_path(filename)
