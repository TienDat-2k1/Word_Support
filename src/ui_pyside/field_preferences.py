"""Chọn và cấu hình ô nhập từ danh mục trường của kho."""
from copy import deepcopy
from functools import partial

from PySide6.QtCore import QSignalBlocker, Qt
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFormLayout, QHBoxLayout, QLabel,
    QLineEdit, QListWidget, QPlainTextEdit, QPushButton, QVBoxLayout, QWidget,
)

from src.services.field_catalog_service import FIELD_CATALOG_NAME
from src.services.profile_identity import is_cccd_field
from src.ui_pyside.field_order import MULTILINE, field_key
from src.utils.file_utils import file_error_message
from src.utils.text_utils import fold


def _label(text, *, heading=False):
    widget = QLabel(text)
    widget.setTextFormat(Qt.TextFormat.PlainText)
    widget.setWordWrap(True)
    if heading:
        widget.setProperty("sectionHeading", True)
    return widget


def _combo(options):
    widget = QComboBox()
    for label, value in options:
        widget.addItem(label, value)
    return widget


class FieldPreferencesDialog(QDialog):
    def __init__(self, parent, fields, catalog, store):
        super().__init__(parent)
        self.setWindowTitle("Cấu hình trường nhập")
        self.resize(990, 510)
        self.store = store
        self.registry = catalog
        self.fields = fields
        self.date_fields = set(catalog.date_fields)
        self.original_preferences = deepcopy(store.field_preferences)
        self.preferences = {}
        self.preference_keys = {}
        for key, config in self.original_preferences.items():
            field = catalog.canonical(key)
            if field in self.preferences:
                field = key
            self.preferences[field] = config.copy()
            self.preference_keys[field] = key
        self.initial_preferences = deepcopy(self.preferences)
        self.field = None

        layout = QVBoxLayout(self)
        layout.addWidget(_label(f"Danh mục · {catalog.filename}" if catalog.filename
                                else f"Danh mục · Đặt {FIELD_CATALOG_NAME} ở thư mục gốc Templates và làm mới mẫu."))
        if catalog.warning:
            layout.addWidget(_label(catalog.warning))
        body = QHBoxLayout()
        layout.addLayout(body, 1)
        sidebar = QVBoxLayout()
        sidebar.addWidget(_label("Danh sách trường", heading=True))
        self.search = QLineEdit(placeholderText="Tìm trường")
        self.search.setAccessibleName("Tìm trường")
        self.search.setClearButtonEnabled(True)
        sidebar.addWidget(self.search)
        self.list = QListWidget()
        self.list.setAccessibleName("Danh sách trường dữ liệu")
        sidebar.addWidget(self.list, 1)
        body.addLayout(sidebar, 2)

        self.editor = QWidget()
        form = QFormLayout(self.editor)
        self.title = _label("", heading=True)
        form.addRow(self.title)
        form.addRow(_label("Khóa dữ liệu dùng trong Word và Excel"))
        self.label = QLineEdit()
        self.hint = QLineEdit()
        self.input = _combo((("Tự động", "auto"), ("Văn bản một dòng", "line"), ("Văn bản nhiều dòng", "multiline")))
        self.width = _combo((("Tự động", "auto"), ("Nửa hàng", "half"), ("Cả hàng", "full")))
        self.pinned = QCheckBox("Luôn hiện trong hồ sơ")
        for label, widget in (("Tên hiển thị", self.label), ("Gợi ý nhập", self.hint),
                              ("Kiểu nhập", self.input), ("Độ rộng", self.width)):
            form.addRow(label, widget)
        form.addRow(self.pinned)
        reset = QPushButton("Khôi phục mặc định của trường")
        reset.clicked.connect(self._reset)
        form.addRow(reset)
        body.addWidget(self.editor, 3)

        preview = QVBoxLayout()
        preview.addWidget(_label("Xem trước", heading=True))
        self.preview_label = _label("")
        preview.addWidget(self.preview_label)
        self.preview_line = QLineEdit(readOnly=True)
        self.preview_text = QPlainTextEdit(readOnly=True)
        self.preview_text.setFixedHeight(95)
        preview.addWidget(self.preview_line)
        preview.addWidget(self.preview_text)
        preview.addStretch(1)
        body.addLayout(preview, 2)

        self.error = _label("")
        self.error.setProperty("validationError", True)
        self.error.hide()
        layout.addWidget(self.error)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.button(QDialogButtonBox.StandardButton.Save).setText("Lưu cấu hình")
        buttons.button(QDialogButtonBox.StandardButton.Save).setProperty("primaryAction", True)
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("Hủy")
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self.list.currentTextChanged.connect(self._select)
        self.search.textChanged.connect(self._filter)
        self.label.textEdited.connect(partial(self._remember, "label"))
        self.hint.textEdited.connect(partial(self._remember, "hint"))
        self.input.activated.connect(lambda _: self._remember("input", self.input.currentData()))
        self.width.activated.connect(lambda _: self._remember("width", self.width.currentData()))
        self.pinned.clicked.connect(lambda: self._remember("pinned", self.pinned.isChecked()))
        self._filter()

    def _filter(self):
        query = fold(self.search.text().strip())
        visible = [field for field in self.fields if query in fold(field)
                   or query in fold(self.preferences.get(field, {}).get("label", ""))]
        previous = self.field
        with QSignalBlocker(self.list):
            self.list.clear()
            self.list.addItems(visible)
            if visible:
                self.list.setCurrentRow(visible.index(previous) if previous in visible else 0)
        self._select(self.list.currentItem().text() if self.list.currentItem() else "")

    def _select(self, field):
        self.field = field or None
        self.editor.setEnabled(bool(field))
        config = self.preferences.get(field, {})
        self.title.setText(field)
        self.label.setPlaceholderText(field)
        self.label.setText(config.get("label", ""))
        self.hint.setText(config.get("hint", ""))
        self.input.setCurrentIndex(self.input.findData(config.get("input", "auto")))
        self.width.setCurrentIndex(self.width.findData(config.get("width", "auto")))
        self.pinned.setChecked(config.get("pinned", False))
        self._preview()

    def _remember(self, key, value):
        config = self.preferences.get(self.field, {}).copy()
        if isinstance(value, str):
            value = value.strip()
        if not value or value == "auto" and key in {"input", "width"}:
            config.pop(key, None)
        else:
            config[key] = value
        if config:
            self.preferences[self.field] = config
        else:
            self.preferences.pop(self.field, None)
        self._preview()

    def _preview(self):
        config = self.preferences.get(self.field, {})
        kind = config.get("input", "auto")
        multiline = kind == "multiline" or (kind == "auto" and field_key(self.field or "") in MULTILINE)
        self.preview_label.setText(config.get("label") or self.field or "")
        hint = config.get("hint", "")
        if not hint and self.field:
            if is_cccd_field(self.field):
                hint = "12 chữ số, có thể để trống"
            elif self.field in self.date_fields:
                hint = "dd/mm/yyyy"
        self.preview_line.setPlaceholderText(hint)
        self.preview_text.setPlaceholderText(hint)
        self.preview_line.setVisible(bool(self.field) and not multiline)
        self.preview_text.setVisible(bool(self.field) and multiline)

    def _reset(self):
        self.preferences.pop(self.field, None)
        self._select(self.field)

    def _save(self):
        try:
            if self.preferences != self.initial_preferences:
                result = self.original_preferences.copy()
                for field in self.preferences.keys() | self.initial_preferences.keys():
                    if self.preferences.get(field) == self.initial_preferences.get(field):
                        continue
                    previous = self.preference_keys.get(field)
                    if previous is not None:
                        result.pop(previous, None)
                    if field in self.preferences:
                        result[self.registry.reference(field)] = self.preferences[field]
                self.store.save_field_preferences(result)
        except (OSError, ValueError) as exc:
            self.error.setText(file_error_message(exc))
            self.error.show()
            return
        self.accept()
