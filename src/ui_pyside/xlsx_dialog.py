"""Ghép cột, chọn dòng và xem trước khi cập nhật Excel."""
from collections import Counter
from functools import partial
from hashlib import sha256
from pathlib import Path

from openpyxl.utils import get_column_letter
from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QHeaderView, QInputDialog,
    QLabel, QMessageBox, QPushButton, QSpinBox, QTableView, QTableWidget, QTableWidgetItem, QVBoxLayout,
)

from src.services.import_service import norm
from src.services.task_service import TaskCancelled
from src.services.xlsx_service import (
    MAX_XLSX_SCAN_ROWS, XlsxError, find_xlsx_rows, match_xlsx_columns, prepare_xlsx_target_export,
    read_xlsx_target, trusted_xlsx_source, write_xlsx_export, xlsx_record_values,
)
from src.utils.file_utils import file_error_message


class XlsxTargetDialog(QDialog):
    def __init__(self, window, record):
        super().__init__(window)
        self.window = window
        self.fields = xlsx_record_values(record)
        self.source = record.get("xlsx_source")
        self.target = None
        self.mapping = {}
        self.columns = {}
        self.setWindowTitle("Xuất cập nhật Excel")
        self.resize(680, 520)

        self.path = QLabel("Chọn bảng Excel để điền dữ liệu.")
        self.path.setTextFormat(Qt.TextFormat.PlainText)
        self.path.setWordWrap(True)
        browse = QPushButton("Chọn tệp Excel…")
        browse.clicked.connect(self._browse)
        self.sheet = QComboBox()
        self.header = QSpinBox()
        self.header.setRange(1, MAX_XLSX_SCAN_ROWS)
        self.header.setKeyboardTracking(False)
        form = QFormLayout()
        form.addRow(browse, self.path)
        form.addRow("Trang tính", self.sheet)
        form.addRow("Dòng tiêu đề", self.header)

        self.table = QTableWidget(0, 2, self)
        self.table.setHorizontalHeaderLabels(("Cột Excel", "Trường Word Support"))
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.verticalHeader().hide()
        self.summary = QLabel()
        self.summary.setWordWrap(True)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Cancel)
        self.continue_button = buttons.addButton("Tiếp tục", QDialogButtonBox.ButtonRole.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)

        layout = QVBoxLayout(self)
        layout.addLayout(form)
        layout.addWidget(self.table)
        layout.addWidget(self.summary)
        layout.addWidget(buttons)
        self.sheet.currentTextChanged.connect(self._sheet_changed)
        self.header.valueChanged.connect(self._header_changed)
        self.sheet.setEnabled(False)
        self.header.setEnabled(False)
        self._check_mapping()

    def _browse(self):
        current = str(self.target.path) if self.target else ""
        path, _ = QFileDialog.getOpenFileName(self, "Chọn bảng Excel", current, "Tệp Excel (*.xlsx)")
        if path:
            self.load(path)

    def _sheet_changed(self, name):
        if self.target:
            self.load(self.target.path, name)

    def _header_changed(self, row):
        if self.target:
            self.load(self.target.path, self.target.sheet, row)

    def _settings_key(self, path):
        scope = f"{path}\0{self.target.sheet}".encode("utf-8")
        return "excelExport/mapping/" + sha256(scope).hexdigest()

    def _layout_key(self, path):
        layout = "\0".join((str(self.target.header_row), *self.target.headers))
        return self._settings_key(path) + "/layout/" + sha256(layout.encode("utf-8")).hexdigest()

    def load(self, path, sheet=None, row=None):
        try:
            target = self.window._run_task("Đang đọc bảng Excel…", read_xlsx_target, path, sheet, row)
        except TaskCancelled:
            self._show_target()
            return
        except (XlsxError, OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không đọc được bảng Excel", file_error_message(exc))
            self._show_target()
            return
        self.target = target
        self._show_target()
        settings, store = self.window.settings, self.window.store
        saved = settings.value(self._settings_key(target.path), {})
        exact = settings.value(self._layout_key(target.path), {})
        linked = {}
        if trusted_xlsx_source(store, target, self.source):
            linked = {column: field for field, column in self.source["columns"].items()}
        automatic = match_xlsx_columns(
            target.headers, self.fields, store.aliases, saved if isinstance(saved, dict) else {},
            linked=linked,
            exact={column: exact.get(str(column)) for column in range(1, len(target.headers) + 1)}
            if isinstance(exact, dict) else {},
            registry=self.window.field_catalog,
        )
        self.columns.clear()
        headers = [(column, title) for column, title in enumerate(target.headers, 1) if title]
        self.table.setRowCount(len(headers))
        for index, (column, title) in enumerate(headers):
            item = QTableWidgetItem(f"{get_column_letter(column)} · {title}")
            item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.table.setItem(index, 0, item)
            combo = QComboBox()
            combo.setAccessibleName(f"Trường dùng cho cột {get_column_letter(column)}")
            combo.addItem("Bỏ qua cột này", None)
            for field in self.fields:
                combo.addItem(field or "Tên hồ sơ", field)
            if column in automatic:
                combo.setCurrentIndex(combo.findData(automatic[column]))
            combo.currentIndexChanged.connect(self._check_mapping)
            self.table.setCellWidget(index, 1, combo)
            self.columns[column] = combo
        self._check_mapping()

    def _show_target(self):
        if self.target is None:
            return
        self.path.setText(str(self.target.path))
        self.sheet.blockSignals(True)
        self.header.blockSignals(True)
        self.sheet.clear()
        self.sheet.addItems(self.target.sheets)
        self.sheet.setCurrentText(self.target.sheet)
        self.header.setValue(self.target.header_row)
        self.sheet.blockSignals(False)
        self.header.blockSignals(False)
        self.sheet.setEnabled(True)
        self.header.setEnabled(True)

    def _check_mapping(self):
        self.mapping = {column: combo.currentData() for column, combo in self.columns.items()
                        if combo.currentData() is not None}
        conflicts = len(set(self.mapping.values())) != len(self.mapping)
        self.continue_button.setEnabled(bool(self.mapping) and not conflicts)
        if conflicts:
            self.summary.setText("Mỗi trường chỉ được ghép với một cột.")
        elif self.target:
            self.summary.setText(f"Đã ghép {len(self.mapping)}/{len(self.columns)} cột. "
                                 "Cột chưa ghép sẽ được bỏ qua.")

    def remember_mapping(self, destination):
        normalized = [norm(title) for title in self.target.headers]
        counts = Counter(normalized)
        settings = self.window.settings
        titles = {column: title for column, title in enumerate(normalized, 1) if title and counts[title] == 1}
        for path in dict.fromkeys((self.target.path, Path(destination).resolve())):
            for key, columns in ((self._settings_key(path), titles),
                                 (self._layout_key(path), {column: str(column) for column in self.columns})):
                saved = settings.value(key, {})
                saved = saved if isinstance(saved, dict) else {}
                for column, label in columns.items():
                    if column in self.mapping:
                        saved[label] = self.mapping[column]
                    elif saved.get(label) in self.fields:
                        saved.pop(label, None)
                settings.setValue(key, saved)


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
        first = plan.changes[0] if plan.changes else None
        action = ""
        if first:
            operation = "Thêm dòng" if plan.append_row else "Cập nhật dòng"
            action = f"\n{first.sheet} · {operation} {first.row} · {len(plan.changes)} ô"
        summary = QLabel(f"{plan.path}{action}")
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
        original = buttons.addButton("Cập nhật tệp gốc", QDialogButtonBox.ButtonRole.AcceptRole)
        copy = buttons.addButton("Xuất bản sao…", QDialogButtonBox.ButtonRole.ActionRole)
        copy.setEnabled(bool(plan.changes))
        original.setEnabled(bool(plan.changes))
        original.setDefault(bool(plan.changes))
        copy.clicked.connect(self.accept)
        buttons.accepted.connect(self._choose_original)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _choose_original(self):
        self.overwrite = True
        self.accept()


def _choose_row(parent, target, rows):
    if rows.automatic is not None:
        return True, rows.automatic
    if rows.matches:
        options = {f"Dòng {row}" + (f" · {label}" if label else ""): row for row, label in rows.matches}
        if not rows.key_header:
            options["Thêm dòng mới"] = None
        prompt = ("Có nhiều dòng phù hợp hoặc cần xác nhận dòng liên kết."
                  if rows.key_header else "Đối chiếu tên và chọn dòng cần cập nhật.")
        selected, accepted = QInputDialog.getItem(parent, "Chọn dòng Excel", prompt, list(options), -1, False)
        return accepted, options.get(selected)
    message = ("Không tìm thấy dòng khớp mã hồ sơ." if rows.key_header
               else "Chưa xác định được dòng của hồ sơ trong bảng.")
    dialog = QMessageBox(QMessageBox.Icon.Question, "Chọn cách điền Excel", message, parent=parent)
    append = dialog.addButton("Thêm dòng mới", QMessageBox.ButtonRole.AcceptRole)
    existing = None
    if rows.last_row > target.header_row:
        existing = dialog.addButton("Chọn dòng có sẵn…", QMessageBox.ButtonRole.ActionRole)
    cancel = dialog.addButton(QMessageBox.StandardButton.Cancel)
    dialog.setDefaultButton(cancel)
    dialog.exec()
    clicked = dialog.clickedButton()
    if clicked is append:
        return True, None
    if existing is not None and clicked is existing:
        row, accepted = QInputDialog.getInt(parent, "Chọn dòng Excel", "Số dòng trong Excel",
                                            target.header_row + 1, target.header_row + 1, rows.last_row)
        return accepted, row
    return False, None


def export_all_records(window):
    from datetime import datetime

    from src.config import OUTPUT_DIR
    from src.services.record_export_service import export_saved_records
    from src.ui_pyside.messages import show_report
    from src.utils.file_utils import open_path

    suggested = OUTPUT_DIR / f"WordSupport_HoSo_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    filename, _ = QFileDialog.getSaveFileName(window, "Xuất toàn bộ hồ sơ ra Excel", str(suggested),
                                               "Tệp Excel (*.xlsx)")
    if not filename:
        return
    added_suffix = not filename.lower().endswith(".xlsx")
    path = Path(filename + ".xlsx" if added_suffix else filename)
    try:
        if added_suffix and path.exists():
            answer = QMessageBox.question(window, "Thay thế tệp Excel", f"Ghi đè tệp {path.name}?")
            if answer != QMessageBox.StandardButton.Yes:
                return
        export = partial(export_saved_records, registry=window.field_catalog)
        count, fields = window._run_task("Đang xuất toàn bộ hồ sơ…", export, window.store.path, path)
    except TaskCancelled:
        window.statusBar().showMessage("Đã hủy xuất toàn bộ hồ sơ")
        return
    except (XlsxError, OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không xuất được Excel", file_error_message(exc))
        return
    show_report(window, "Đã xuất toàn bộ hồ sơ", f"Đã xuất {count:,} hồ sơ và {fields:,} trường dữ liệu.\n{path}",
                actions=(("Mở tệp", lambda: open_path(path)), ("Mở thư mục", lambda: open_path(path.parent))))


def export_xlsx(window):
    if window._snapshot() != window.saved:
        buttons = QMessageBox.StandardButton
        answer = QMessageBox.question(window, "Hồ sơ chưa lưu", "Lưu hồ sơ trước khi xuất Excel?",
                                      buttons.Save | buttons.Cancel, buttons.Save)
        if answer != buttons.Save or not window.save_record():
            return
    if window.record_index is None:
        QMessageBox.information(window, "Chưa mở hồ sơ", "Mở hồ sơ cần điền vào bảng Excel.")
        return
    store = window.store
    record = store.records[window.record_index]
    source = record.get("xlsx_source")
    setup = XlsxTargetDialog(window, record)
    if source and Path(source["path"]).is_file():
        setup.load(source["path"], source["sheet"])
    if not setup.exec():
        return

    try:
        target = setup.target
        linked_row = None
        if trusted_xlsx_source(store, target, source):
            linked_row = source["row"]
        rows = window._run_task("Đang tìm dòng của hồ sơ…", find_xlsx_rows,
                                target, record, setup.mapping, linked_row)
        confirmed, row = _choose_row(window, target, rows)
        if not confirmed:
            return
        prepare = partial(prepare_xlsx_target_export, registry=window.field_catalog)
        plan = window._run_task("Đang chuẩn bị các ô cần điền…", prepare,
                                store, target, record, setup.mapping, row)
        if not (plan.changes or plan.skipped):
            setup.remember_mapping(plan.path)
            QMessageBox.information(window, "Không có thay đổi", "Các ô đã ghép khớp với tệp nguồn.")
            return
        preview = XlsxPreview(plan, window)
        if not preview.exec():
            return
        if preview.overwrite:
            destination = plan.path
        else:
            suggested = plan.path.with_name(f"{plan.path.stem}.da-cap-nhat.xlsx")
            filename, _ = QFileDialog.getSaveFileName(window, "Lưu bản sao Excel", str(suggested),
                                                       "Tệp Excel (*.xlsx)")
            if not filename:
                return
            destination = filename if filename.lower().endswith(".xlsx") else filename + ".xlsx"
        window._run_task("Đang ghi tệp Excel…", write_xlsx_export, store, plan, destination, preview.overwrite)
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
    setup.remember_mapping(destination)
    message = f"Đã cập nhật {len(plan.changes)} ô.\n{destination}"
    if plan.append_row:
        message = f"Đã thêm dòng {plan.append_row} và điền {len(plan.changes)} ô.\n{destination}"
    QMessageBox.information(window, "Đã xuất Excel", message)
