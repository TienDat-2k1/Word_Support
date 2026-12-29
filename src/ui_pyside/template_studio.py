"""Cửa sổ chuẩn hóa Word cục bộ."""
import json
from bisect import bisect_left, bisect_right
from copy import deepcopy
from collections import Counter, defaultdict
from dataclasses import dataclass
from functools import partial
from itertools import islice
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError
from PySide6.QtCore import QSignalBlocker, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QKeySequence, QPalette, QShortcut, QTextCharFormat, QTextCursor
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout,
    QHBoxLayout, QHeaderView, QInputDialog, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMenu, QMessageBox,
    QPlainTextEdit, QPushButton, QScrollArea, QSizePolicy, QSplitter, QTableWidget, QTableWidgetItem,
    QTextEdit, QToolButton,
    QVBoxLayout, QWidget,
)

from src.services.formatter_registry import FORMATTERS
from src.services.task_service import TaskCancelled, TaskContext
from src.config import BACKUP_DIR
from src.services.placeholder_service import PlaceholderError, _split_formatters, make_tag, parse_expression, split_record, tag_body
from src.services.storage_service import with_template_validation
from src.services.template_service import tpl_folder, tpl_group, tpl_path, tpl_title
from src.services.template_validation_service import bind_report, registry_report
from src.services.template_studio_transaction import TemplateSave
from src.services.template_studio_document import Span, overlaps
from src.services.template_studio_service import (
    DEFAULT_ALIASES, Candidate, Edit, Field, analyze, create_edits, existing_fields,
    existing_occurrences, field_list_groups, find_candidates, key, mapping_value_warning, occurrence_placeholder,
    parse_fields, prepare_template,
    export_trial, list_template_versions, preview_template_version, publish_template, recovery_snapshot, restore_template,
    WordSearchIndex, partition_word_hits, prepare_word_mapping, record_name, source_unchanged, word_hit_conflicts,
)
from src.services.word_input_service import inspect_input, source_revision
from src.ui_pyside.messages import show_report
from src.ui_pyside.required_fields import RequiredFieldsDialog
from src.ui_pyside.templates import _group, _name
from src.utils.file_utils import file_error_message, open_path, safe_filename
from src.utils.text_utils import fold


_ALIAS_SETTING = "templateStudio/aliases"
_DATA = Qt.ItemDataRole.UserRole
_SEARCH = _DATA + 1
_COMPLETE = _DATA + 2
_CURSOR = QTextCursor.MoveMode.KeepAnchor
_ERRORS = (OSError, RuntimeError, ValueError, KeyError, BadZipFile, XMLSyntaxError)


def _button(layout, title, slot, *, primary=False):
    button = QPushButton(title)
    button.setAutoDefault(False)
    if primary:
        button.setProperty("primaryAction", True)
    button.clicked.connect(slot)
    layout.addWidget(button)
    return button


def _label(title="", heading=False):
    label = QLabel(title)
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setWordWrap(True)
    if heading:
        label.setProperty("sectionHeading", True)
    return label


def _panel(splitter, title, *, scroll=False):
    panel = QWidget()
    panel.setProperty("panel", True)
    layout = QVBoxLayout(panel)
    layout.addWidget(_label(title, heading=True))
    if scroll:
        area = QScrollArea(widgetResizable=True)
        area.setFrameShape(QScrollArea.Shape.NoFrame)
        area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        area.setWidget(panel)
        area.setMinimumWidth(245)
        splitter.addWidget(area)
    else:
        splitter.addWidget(panel)
    return layout


def _utf16(text):
    return len(text.encode("utf-16-le")) // 2


@dataclass(frozen=True)
class _Mapping:
    owner: tuple[str, str] | Span
    field: Field
    candidate: Candidate
    edits: tuple
    list_formatter: str
    split_date: bool


class AliasDialog(QDialog):
    def __init__(self, parent, aliases):
        super().__init__(parent)
        self.setWindowTitle("Quy tắc ánh xạ")
        self.resize(630, 400)
        layout = QVBoxLayout(self)
        search = QLineEdit(placeholderText="Tìm nhãn hoặc tên trường")
        layout.addWidget(search)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(("Nhãn Word", "Trường dữ liệu", "Sử dụng"))
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setColumnWidth(0, 210)
        self.table.setColumnWidth(1, 210)
        layout.addWidget(self.table)
        for values in aliases:
            self._add(*values)
        actions = QHBoxLayout()
        _button(actions, "Thêm", lambda: self._add())
        _button(actions, "Xóa dòng chọn", self._remove)
        layout.addLayout(actions)
        layout.addWidget(_label("Quy tắc được ghi khi lưu biểu mẫu. Nhãn có nhiều ánh xạ sẽ cần xác nhận."))
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        search.textChanged.connect(self._filter)

    def _add(self, label="", field="", enabled=True):
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setItem(row, 0, QTableWidgetItem(label))
        self.table.setItem(row, 1, QTableWidgetItem(field))
        item = QTableWidgetItem()
        item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsUserCheckable)
        item.setCheckState(Qt.CheckState.Checked if enabled else Qt.CheckState.Unchecked)
        self.table.setItem(row, 2, item)

    def _remove(self):
        rows = {index.row() for index in self.table.selectedIndexes()}
        for row in sorted(rows, reverse=True):
            self.table.removeRow(row)

    def _filter(self, value):
        for row in range(self.table.rowCount()):
            self.table.setRowHidden(row, not any(fold(value) in fold(self.table.item(row, column).text())
                                                 for column in (0, 1)))

    def accept(self):
        values = []
        seen = set()
        for row in range(self.table.rowCount()):
            label, field = (self.table.item(row, column).text().strip() for column in (0, 1))
            if not label and not field:
                continue
            identity = key(label), key(field)
            if not label or not field or identity in seen or any(char in label for char in ":\n\t{}"):
                QMessageBox.warning(self, "Quy tắc ánh xạ", f"Dòng {row + 1} thiếu thông tin, trùng hoặc có ký tự sai.")
                return
            seen.add(identity)
            values.append((label, field, self.table.item(row, 2).checkState() == Qt.CheckState.Checked))
        self.aliases = tuple(values)
        super().accept()


class FieldCatalogDialog(QDialog):
    def __init__(self, parent, catalog, declared, fields, groups, current_source, registry):
        super().__init__(parent)
        self.setWindowTitle("Chọn trường cần ánh xạ")
        self.resize(530, 560)
        self.catalog = catalog
        self.registry = registry
        self.declared = declared
        self.existing = {field.identity for field in fields}
        self.checked = defaultdict(set)
        self.search = QLineEdit(placeholderText="Tìm tên trường, có thể gõ không dấu")
        self.search.setClearButtonEnabled(True)
        self.sources = QComboBox()
        self.sources.addItem("Thông tin chung", "")
        for group in groups:
            self.sources.addItem(group, group)
        self.sources.setCurrentIndex(max(0, self.sources.findData(current_source)))
        self.table = QTableWidget(0, 3)
        self.table.setAccessibleName("Danh mục trường có ô chọn")
        self.table.setHorizontalHeaderLabels(("Chọn", "Trường dữ liệu", "Nhóm"))
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.table.verticalHeader().hide()
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.count = _label()
        controls = QHBoxLayout()
        controls.addWidget(_label("Nguồn dữ liệu"))
        controls.addWidget(self.sources, 1)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.apply_button = buttons.button(QDialogButtonBox.StandardButton.Ok)
        self.apply_button.setText("Thêm trường đã chọn")
        self.apply_button.setProperty("primaryAction", True)
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("Hủy")
        layout = QVBoxLayout(self)
        layout.addLayout(controls)
        layout.addWidget(self.search)
        layout.addWidget(self.table, 1)
        layout.addWidget(self.count)
        layout.addWidget(buttons)
        self.sources.currentIndexChanged.connect(self._populate)
        self.search.textChanged.connect(self._filter)
        self.table.itemChanged.connect(self._toggle)
        self.table.cellClicked.connect(self._click_name)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        self._populate()

    def _populate(self):
        source = self.sources.currentData()
        heading = f"[{source}]\n" if source else ""
        text = heading + "\n".join(f"- {name}" for name in self.catalog)
        fields, _ = parse_fields(text, self.catalog, self.declared)
        fields = tuple(field for field in fields if field.record == source)
        self.table.blockSignals(True)
        self.table.setRowCount(len(fields))
        for row, field in enumerate(fields):
            definition = self.registry.resolve(field.name)
            existing = field.identity in self.existing
            check = QTableWidgetItem()
            check.setData(_DATA, field.name)
            check.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsUserCheckable
                           | (Qt.ItemFlag.NoItemFlags if existing else Qt.ItemFlag.ItemIsEnabled))
            check.setCheckState(Qt.CheckState.Checked if existing or field.name in self.checked[source]
                                else Qt.CheckState.Unchecked)
            name = QTableWidgetItem(field.name + (" · Đã có" if existing else ""))
            group = definition.group if definition else "Chưa khai báo"
            if definition and definition.status == "retired":
                group += " · Ngừng sử dụng"
            name.setData(_SEARCH, fold(" ".join((field.name, group, *(definition.alternate_names if definition else ())))))
            self.table.setItem(row, 0, check)
            self.table.setItem(row, 1, name)
            self.table.setItem(row, 2, QTableWidgetItem(group))
        self.table.blockSignals(False)
        self._filter(self.search.text())
        self._update_count()

    def _filter(self, text):
        words = fold(text).split()
        for row in range(self.table.rowCount()):
            self.table.setRowHidden(row, not all(word in self.table.item(row, 1).data(_SEARCH) for word in words))

    def _click_name(self, row, column):
        check = self.table.item(row, 0)
        if column and check.flags() & Qt.ItemFlag.ItemIsEnabled:
            check.setCheckState(Qt.CheckState.Unchecked if check.checkState() == Qt.CheckState.Checked
                                else Qt.CheckState.Checked)

    def _toggle(self, item):
        if item.column() != 0:
            return
        selected = self.checked[self.sources.currentData()]
        if item.checkState() == Qt.CheckState.Checked:
            selected.add(item.data(_DATA))
        else:
            selected.discard(item.data(_DATA))
        self._update_count()

    def _update_count(self):
        count = sum(map(len, self.checked.values()))
        self.count.setText(f"{count} trường sẽ thêm. Các trường đã có được giữ trong danh sách.")
        self.apply_button.setEnabled(count > 0)


class TemplateStudioDialog(QDialog):
    template_saved = Signal(str)

    def __init__(self, window, template_name=""):
        super().__init__(window)
        self.window = window
        self.template_name = template_name
        self.occurrences = {}
        self.setWindowTitle("Template Studio — " + ("Chỉnh sửa biểu mẫu" if template_name else "Thêm biểu mẫu"))
        self.setWindowFlag(Qt.WindowType.WindowMaximizeButtonHint, True)
        screen = self.screen().availableGeometry()
        self.resize(min(1220, screen.width() - 32), min(760, screen.height() - 56))
        self.snapshot = None
        self.original = None
        self.saved_settings = None
        self.metadata = {}
        self.word_copy = None
        self.source_changes = ()
        self.prepared = None
        self.fields = ()
        self.field_by_id = {}
        self.issues = ()
        self.field_summary = ""
        self.analyzed_text = ""
        self.matches = {}
        self.ranges = {}
        self.confirmed = []
        self.history = []
        self.redo_history = []
        self.skipped = set()
        self.existing = set()
        self.manual = None
        self.word_hits = ()
        self.hit_index = -1
        self.hit_query = ""
        self.hit_selection = set()
        self.hit_excluded = set()
        self.hit_explicit_scope = False
        self.hit_scope_all = False
        self.hit_conflicts = {}
        self.hit_available = ()
        self.hit_all_excluded = {}
        self.hit_scope_counts = (0, 0)
        self.word_candidate = None
        self.hit_cursor = None
        self.preview_navigation = False
        self.hit_task = None
        self.word_index = None
        self.hit_pending_index = None
        self.hit_highlights = {}
        self.hit_offsets = {}
        self.saved_name = ""
        self.validation = (), {}, False
        self.clean_state = None
        self.control_baseline = None
        self.control_drafts = {}
        self.saving = False
        self.declared = frozenset(window.declared_fields())
        self.catalog = window.field_choices()
        self.aliases = self._read_aliases()

        layout = QVBoxLayout(self)
        toolbar = QHBoxLayout()
        if template_name:
            self.documents = QToolButton(text="Tài liệu")
            self.documents.setAccessibleName("Tài liệu và phiên bản")
            self.documents.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
            documents = QMenu(self.documents)
            documents.addAction("Thay tài liệu nguồn…", self.open_file)
            documents.addAction("Mở bản làm việc bằng Word", self.open_word_copy)
            documents.addAction("Nạp bản làm việc đã sửa", self.reload_word_copy)
            documents.addAction("Xem bản đang lưu", self.preview_original)
            documents.addAction("Khôi phục phiên bản…", self.restore)
            self.documents.setMenu(documents)
            toolbar.addWidget(self.documents)
            _button(toolbar, "Thông tin…", self.edit_metadata).setAccessibleName("Thông tin biểu mẫu")
            _button(toolbar, "Trường nhập…",
                    lambda: window._open_form_designer(self.template_name, self._report(), parent=self))
        else:
            _button(toolbar, "Mở file Word", self.open_file)
        _button(toolbar, "Đọc lại tệp", lambda: self.analyze_fields(reload=True))
        self.undo_button = _button(toolbar, "Hoàn tác", self.undo)
        self.redo_button = _button(toolbar, "Làm lại", self.redo)
        if not template_name:
            _button(toolbar, "Quy tắc ánh xạ", self.manage_aliases)
        self.file_label = _label("Chọn tệp DOCX")
        self.file_label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        toolbar.addWidget(self.file_label, 1)
        layout.addLayout(toolbar)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setChildrenCollapsible(False)
        layout.addWidget(splitter, 1)
        left = _panel(splitter, "Danh sách trường")
        self.field_input = QPlainTextEdit()
        self.field_input.setPlaceholderText("- Họ và tên\n- Ngày sinh | longday\n\n[record1]\n- CCCD")
        self.field_input.setAccessibleName("Danh sách trường theo gạch đầu dòng")
        self.field_input.setMaximumHeight(150)
        left.addWidget(self.field_input)
        _button(left, "Nhận diện lại" if template_name else "Cập nhật danh sách", self.analyze_fields)
        _button(left, "Chọn trường…", self.add_catalog_field)
        self.issue_button = _button(left, "", self.show_field_issues)
        self.issue_button.hide()
        self.issue_hint = _label()
        self.issue_hint.setProperty("muted", True)
        self.issue_hint.hide()
        left.addWidget(self.issue_hint)
        left.addWidget(_label("Kết quả nhận diện", heading=True))
        self.summary = _label()
        left.addWidget(self.summary)
        self.search = QLineEdit(placeholderText="Tìm trường, nhãn, nguồn…")
        self.search.setClearButtonEnabled(True)
        left.addWidget(self.search)
        self.pending_only = QCheckBox("Chưa hoàn tất")
        self.pending_only.setToolTip("Chỉ hiện các trường còn cần tìm vị trí hoặc xác nhận.")
        left.addWidget(self.pending_only)
        self.results = QListWidget()
        self.results.setAccessibleName("Kết quả nhận diện")
        self.results.setWordWrap(True)
        self.results.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        left.addWidget(self.results, 1)
        self.skip_button = _button(left, "Bỏ qua trường", self.toggle_skip)
        self.remove_button = _button(left, "Xóa placeholder" if template_name else "Xóa placeholder đã chọn",
                                     self.remove_occurrence)
        self.remove_button.hide()

        center = _panel(splitter, "Xem trước nội dung")
        modes = QHBoxLayout()
        modes.addWidget(_label("Văn bản trích xuất"))
        modes.addStretch()
        self.view_mode = QComboBox()
        self.view_mode.addItems(("Bản gốc", "Sau chuẩn hóa"))
        self.view_mode.setCurrentIndex(1)
        modes.addWidget(self.view_mode)
        _button(modes, "−", lambda: self.preview.zoomOut()).setAccessibleName("Thu nhỏ văn bản")
        _button(modes, "+", lambda: self.preview.zoomIn()).setAccessibleName("Phóng to văn bản")
        center.addLayout(modes)
        search_word_row = QHBoxLayout()
        self.word_search = QLineEdit(placeholderText="Tìm trong tài liệu (Ctrl+F)")
        self.word_search.setAccessibleName("Tìm trong tài liệu")
        self.word_search.setClearButtonEnabled(True)
        search_word_row.addWidget(self.word_search, 1)
        _button(search_word_row, "Trước", lambda: self.find_text(-1))
        _button(search_word_row, "Tiếp", lambda: self.find_text())
        self.hit_menu = QToolButton(text="Chọn kết quả")
        self.hit_menu.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        choices = QMenu(self.hit_menu)
        choices.addAction("Dùng kết quả hiện tại", lambda: self._choose_hits("current"))
        choices.addAction("Chọn tất cả kết quả", lambda: self._choose_hits("all"))
        choices.addAction("Chọn tùy chỉnh", self._toggle_hit_list)
        choices.addAction("Bỏ chọn tất cả", lambda: self._choose_hits("clear"))
        self.hit_menu.setMenu(choices)
        self.hit_menu.setEnabled(False)
        search_word_row.addWidget(self.hit_menu)
        center.addLayout(search_word_row)
        self.hit_count = _label()
        self.hit_count.hide()
        center.addWidget(self.hit_count)
        self.hit_list = QListWidget()
        self.hit_list.setAccessibleName("Kết quả tìm kiếm trong tài liệu")
        self.hit_list.setMaximumHeight(112)
        self.hit_list.setUniformItemSizes(True)
        self.hit_list.hide()
        self.hit_list.itemChanged.connect(self._hit_checked)
        self.hit_list.currentRowChanged.connect(self._show_hit)
        center.addWidget(self.hit_list)
        self.hit_debounce = QTimer(self, singleShot=True, interval=250)
        self.hit_debounce.timeout.connect(self._start_word_search)
        self.hit_poll = QTimer(self, interval=30)
        self.hit_poll.timeout.connect(self._poll_word_search)
        self.preview = QTextEdit(readOnly=True)
        self.preview.setAccessibleName("Xem trước văn bản trích xuất")
        self.preview.document().setDocumentMargin(22)
        center.addWidget(self.preview, 1)
        self.location_label = _label()
        center.addWidget(self.location_label)

        right = _panel(splitter, "Cấu hình ánh xạ", scroll=True)
        form = QFormLayout()
        form.setRowWrapPolicy(QFormLayout.RowWrapPolicy.WrapLongRows)
        self.field_name = QComboBox(editable=True)
        self.field_name.addItems(self.catalog)
        self.source = QComboBox(editable=True)
        self.source.addItem("Thông tin chung")
        self.formatter = QComboBox(editable=True)
        self.formatter.addItem("")
        for name, formatter in FORMATTERS.items():
            self.formatter.addItem(formatter.syntax or name)
        for combo in (self.field_name, self.source, self.formatter):
            combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
            combo.setMinimumContentsLength(14)
        self.formatter.setToolTip('Nhập tham số hoặc chuỗi formatter, ví dụ trim | title')
        self.positions = QComboBox()
        self.positions.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.positions.setMinimumContentsLength(18)
        self.date_mode = QComboBox()
        self.date_mode.addItems(("Cả cụm ngày tháng", "Ngày / tháng / năm"))
        self.tag = _label()
        self.tag.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        form.addRow("Trường dữ liệu", self.field_name)
        form.addRow("Nguồn dữ liệu", self.source)
        form.addRow("Formatter", self.formatter)
        form.addRow("Vị trí", self.positions)
        form.addRow("Cụm ngày tháng", self.date_mode)
        form.addRow("Placeholder", self.tag)
        right.addLayout(form)
        self.original_tag = _label()
        self.original_tag.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        right.addWidget(self.original_tag)
        self.remember_alias = QCheckBox("Ghi nhớ nhãn cho lần sau")
        self.remember_alias.setEnabled(False)
        right.addWidget(self.remember_alias)
        self.confirm_button = _button(right, "Xác nhận ánh xạ", self.confirm, primary=True)
        self.manual_button = _button(right, "Dùng vùng chọn", self.use_selection)
        self.manual_button.setToolTip("Dùng nội dung bôi đen, các kết quả đã chọn hoặc kết quả đang xem.")
        more = QToolButton(text="Tùy chọn ánh xạ")
        more.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(more)
        menu.addAction("Xác nhận các vị trí rõ ràng…", self.confirm_clear_positions)
        menu.addAction("Tìm ứng viên trong đoạn đang xem", self.find_position)
        menu.addAction("Phạm vi nguồn dữ liệu", self.set_range)
        menu.addAction("Sao chép placeholder", self.copy_placeholder)
        menu.addAction("Dùng tên trường chuẩn đã ánh xạ", self._use_canonical_name)
        menu.addAction("Đề xuất trường mới…", self._propose_registry_field)
        menu.addAction("Mở danh mục trường…", self.window._show_field_registry)
        menu.addAction("Trường bắt buộc và kiểm tra dữ liệu", self.configure_validation)
        if template_name:
            menu.addAction("Quy tắc ánh xạ", self.manage_aliases)
            menu.addAction("Giá trị mặc định…", self.edit_default)
            menu.addAction("Tên hiển thị của trường…", self.edit_field_label)
        more.setMenu(menu)
        self.window.field_registry_changed.connect(self._refresh_registry)
        right.addWidget(more)
        self.feedback = _label()
        right.addWidget(self.feedback)
        right.addStretch()
        splitter.setSizes((250, 570, 330))

        footer = QHBoxLayout()
        self.status = _label("Bản gốc được giữ nguyên.")
        self.dirty_label = _label()
        self.keep_open = QCheckBox("Tiếp tục sau khi lưu")
        status_row = QHBoxLayout() if template_name else footer
        status_row.addWidget(self.dirty_label)
        status_row.addWidget(self.status, 1)
        if template_name:
            status_row.addWidget(self.keep_open)
            layout.addLayout(status_row)
            footer.addStretch()
        _button(footer, "Hủy", self.reject)
        _button(footer, "Kiểm tra" if template_name else "Kiểm tra biểu mẫu", self.check)
        if template_name:
            _button(footer, "Xuất thử…", self.trial)
        self.save_button = _button(footer, "Lưu thay đổi…" if template_name else "Lưu biểu mẫu",
                                   self.save, primary=True)
        if template_name:
            _button(footer, "Lưu bản mới…", lambda: self.save(as_new=True)).setAccessibleName("Lưu thành biểu mẫu mới")
        self.save_button.setEnabled(False)
        layout.addLayout(footer)

        self.results.currentRowChanged.connect(self.select_field)
        self.search.textChanged.connect(self.filter_fields)
        self.pending_only.toggled.connect(self.filter_fields)
        self.search.returnPressed.connect(lambda: self.results.setFocus())
        self.word_search.returnPressed.connect(self.find_text)
        self.word_search.textChanged.connect(self._word_query_changed)
        QShortcut(QKeySequence(QKeySequence.StandardKey.Find), self, self.word_search.setFocus)
        QShortcut(QKeySequence("F3"), self, self.find_text)
        QShortcut(QKeySequence("Shift+F3"), self, lambda: self.find_text(-1))
        QShortcut(QKeySequence("Ctrl+Return"), self, self.confirm)
        self.field_input.textChanged.connect(self._list_modified)
        self.preview.cursorPositionChanged.connect(self._location)
        self.preview.cursorPositionChanged.connect(self._clear_hit_cursor)
        self.preview.selectionChanged.connect(self._clear_hit_cursor)
        self.preview.verticalScrollBar().valueChanged.connect(self._highlight_hits)
        self.view_mode.currentIndexChanged.connect(self.render_preview)
        self.positions.currentIndexChanged.connect(self.position_changed)
        for control in (self.field_name, self.source, self.formatter, self.date_mode):
            control.currentTextChanged.connect(self._mapping_controls_changed)
        self.select_field(-1)
        self.redo_button.setEnabled(False)
        self.clean_state = self._state()
        self.finished.connect(self._close_word_copy)
        self.finished.connect(self._reset_word_search)

    def _state(self):
        return (self.field_input.toPlainText(), self.edits(), self.validation, self.aliases,
                frozenset(self.skipped), tuple(self.ranges.items()), deepcopy(self.metadata),
                self.snapshot if self.template_name else None)

    def _control_state(self):
        return (self._selection(), self.field_name.currentText(), self.source.currentText(),
                self.formatter.currentText(), self.date_mode.currentIndex())

    def _pending_controls(self):
        if self.template_name:
            return bool(self.control_drafts)
        if self.control_baseline is None or not self.confirm_button.isEnabled():
            return False
        current = self._control_state()
        return current[0] == self.control_baseline[0] and current != self.control_baseline

    def _mapping_controls_changed(self, _=None):
        baseline = self.control_baseline
        if self.template_name and baseline is not None and self.confirm_button.isEnabled():
            current = self._control_state()
            if current[0] == baseline[0]:
                if current != baseline:
                    self.control_drafts[current[0]] = current[1:]
                else:
                    self.control_drafts.pop(current[0], None)
        self.update_tag()

    def _restore_controls(self):
        self.control_baseline = self._control_state()
        owner = self.control_baseline[0]
        draft = self.control_drafts.get(owner)
        if draft == self.control_baseline[1:]:
            self.control_drafts.pop(owner)
        elif draft:
            for control, value in zip((self.field_name, self.source, self.formatter), draft[:3]):
                with QSignalBlocker(control):
                    control.setCurrentText(value)
            with QSignalBlocker(self.date_mode):
                self.date_mode.setCurrentIndex(draft[3])
        self.update_tag()

    def _focus_pending_controls(self):
        if self.control_drafts:
            owner = next(iter(self.control_drafts))
            self.search.clear()
            self.pending_only.setChecked(False)
            self._apply_filter(owner)

    def _unsaved(self):
        return self.clean_state != self._state() or self._pending_controls()

    def _update_dirty(self):
        self.dirty_label.setText("Chưa lưu" if self._unsaved() else "Đã lưu" if self.original else "")
        self.redo_button.setEnabled(bool(self.redo_history))

    def reject(self):
        if self._unsaved():
            choices = QMessageBox.StandardButton
            answer = QMessageBox.question(self, "Thay đổi chưa lưu", "Lưu thay đổi trước khi đóng?",
                                          choices.Save | choices.Discard | choices.Cancel, choices.Cancel)
            if answer == choices.Save:
                self.keep_open.setChecked(False)
                self.save()
                return
            if answer != choices.Discard:
                return
        super().reject()

    def _read_aliases(self):
        try:
            rows = json.loads(self.window.settings.value(_ALIAS_SETTING, "null"))
            if isinstance(rows, list) and all(isinstance(row, list) and len(row) == 3
                                              and all(isinstance(text, str) for text in row[:2])
                                              and isinstance(row[2], bool) for row in rows):
                return tuple(tuple(row) for row in rows)
        except (ValueError, TypeError):
            pass
        return DEFAULT_ALIASES

    def _refresh_registry(self):
        self.catalog = self.window.field_choices()
        self.declared = frozenset(self.window.declared_fields())
        old = self.field_name.currentText()
        with QSignalBlocker(self.field_name):
            self.field_name.clear()
            self.field_name.addItems(self.catalog)
            self.field_name.setEditText(old)
        self.refresh_fields()

    def _use_canonical_name(self):
        current = self.field_name.currentText().strip()
        canonical = self.window.field_catalog.canonical(current, active_only=True)
        if canonical == current:
            self.feedback.setText("Chọn trường chuẩn hoặc khai báo alias trong Danh mục trường.")
        else:
            self.field_name.setCurrentText(canonical)

    def _propose_registry_field(self):
        name = self.field_name.currentText().strip()
        if not name or any(char in name for char in "{}|\r\n"):
            self.feedback.setText("Nhập tên trường muốn bổ sung trước.")
            return
        registry = self.window.field_catalog
        if (entry := registry.resolve(name)) and entry.status == "active":
            self.feedback.setText(f"Trường đã có trong danh mục với tên {entry.canonical_name}.")
            return
        declaration = make_tag(name)
        show_report(self, "Đề xuất trường mới",
                    f"Thêm khai báo sau vào nhóm phù hợp trong tài liệu danh mục trường, rồi lưu và đồng bộ.\n\n{declaration}",
                    actions=(("Sao chép khai báo", lambda: QApplication.clipboard().setText(declaration)),
                             ("Mở tài liệu Word", self.window._open_field_catalog)))

    def _registry_status(self, source, formatter=""):
        registry = self.window.field_catalog
        if not registry.loaded:
            return ""
        try:
            expression = parse_expression(source + (f" | {formatter}" if formatter else ""), self.declared)
        except PlaceholderError:
            return ""
        if expression.system:
            return ""
        entry = registry.resolve(expression.source)
        if entry is None:
            return "Chưa khai báo"
        if entry.status == "retired":
            return "Ngừng sử dụng"
        canonical = registry.canonical(expression.source)
        return f"Đề xuất {canonical}" if canonical != expression.source else ""

    def _task(self, label, operation, *args):
        self.task_cancelled = False
        try:
            return self.window._run_task(label, operation, *args)
        except TaskCancelled:
            self.task_cancelled = True
            self.status.setText("Đã hủy tác vụ.")
        except _ERRORS as exc:
            self.status.setText("Không thể hoàn tất tác vụ.")
            QMessageBox.warning(self, "Template Studio", file_error_message(exc))
        return None

    def open_file(self):
        from src.services.converter_service import available_converters

        filters = ["Word Document (*.docx)", "Word Template (*.dotx)"]
        patterns = "*.docx *.dotx"
        if available_converters():
            filters.extend(("Word 97–2003 (*.doc)", "Rich Text Format (*.rtf)", "Word có macro (*.docm)"))
            patterns += " *.doc *.rtf *.docm"
        else:
            self.status.setText("DOC, RTF và DOCM cần Microsoft Word hoặc LibreOffice cài trên máy.")
        path, _ = QFileDialog.getOpenFileName(self, "Mở Word gốc", "", ";;".join([f"Tài liệu Word ({patterns})", *filters]))
        if path:
            self.load_source(path, replacement=bool(self.template_name))

    def load_source(self, path, *, after_save=False, replacement=False):
        original, agreed = path, False
        if Path(path).suffix.lower() in (".doc", ".docm"):
            original = self._task("Đang kiểm tra định dạng tệp…", inspect_input, path)
            if original is None:
                return False
            cached = self.snapshot
            unchanged = cached and cached.source == original.source and cached.digest == original.digest
            if not unchanged and original.kind != "docx":
                if original.kind == "doc":
                    notice = ("Biểu mẫu này sử dụng định dạng DOC. Word Support sẽ tạo bản sao DOCX để "
                              "chuẩn hóa. File gốc không bị thay đổi. Tiếp tục?")
                else:
                    notice = ("Tệp DOCM có thể chứa macro. Khi tiếp tục, Word Support sẽ tắt chạy macro và "
                              "tạo bản DOCX không chứa macro. Tiếp tục?")
                if not self._ask(notice):
                    self.status.setText("Đã hủy chuyển đổi.")
                    return False
            agreed = original.kind == "docm"
        snapshot = self._task("Đang kiểm tra định dạng tệp…", analyze, original, self.snapshot, agreed)
        if snapshot is None:
            if (not self.task_cancelled and self.template_name and self.snapshot is None
                    and list_template_versions(self._version_dir())):
                self.original = self._task("Đang đọc tệp để khôi phục…", recovery_snapshot, path)
                if self.original:
                    self.snapshot = self.original
                    self._load_settings()
                    self._update_title()
                    self.clean_state = self._state()
                    self.file_label.setText(self.original.source.name)
                    self.status.setText("Không đọc được DOCX. Hãy chọn khôi phục phiên bản hoặc thay tài liệu nguồn.")
                    self._update_dirty()
                    return True
            return False
        if after_save:
            self._close_word_copy()
        previous = self.snapshot
        if self.template_name and self.original and not after_save and (
            replacement or snapshot.source != self.original.source or snapshot.digest != self.original.digest
        ):
            return self._replace_source(snapshot, reload_library=not replacement and snapshot.source == self.original.source)
        same_document = (not after_save and previous is not None and previous.source == snapshot.source
                         and previous.digest == snapshot.digest and previous.locations == snapshot.locations)
        if not after_save and not same_document and previous is not None and self._unsaved() and not self._ask(
            "Tài liệu đã đổi. Các vùng đã chọn có thể ở vị trí khác. Mở tài liệu và chọn lại vùng điền?"
        ):
            return False
        self.snapshot = previous if same_document else snapshot
        self.prepared = None
        self.file_label.setText(snapshot.source.name)
        self.file_label.setToolTip("\n".join(filter(None, (str(snapshot.source), snapshot.conversion))))
        if not same_document:
            self.control_drafts.clear()
            self.control_baseline = None
            self.source_changes = ()
            self.confirmed.clear()
            self.history.clear()
            self.redo_history.clear()
            self.skipped.clear()
            self.ranges.clear()
            self.matches.clear()
            self.validation = (), {}, False
            if self.template_name:
                self.original = snapshot
                self._load_settings()
                self.field_input.blockSignals(True)
                self.field_input.clear()
                self.field_input.blockSignals(False)
                self.fields, self.issues, self.field_by_id, self.analyzed_text = (), (), {}, ""
        if self.template_name:
            self.occurrences = existing_occurrences(snapshot, self.declared)
            if not same_document:
                self._update_title()
                self.clean_state = self._state()
        self.manual = None
        self._reset_word_search()
        self.existing = existing_fields(snapshot, self.declared)
        self.save_button.setEnabled(True)
        self.render_preview()
        self.status.setText(" ".join(filter(None, (snapshot.conversion, *snapshot.warnings))) or "Đã đọc tệp Word gốc.")
        if self.field_input.toPlainText().strip():
            self.analyze_fields()
        else:
            self.refresh_fields()
        self._update_dirty()
        return True

    def _load_settings(self):
        self.saved_settings = self.window.store.template_settings(self.template_name)
        validation = self.saved_settings["validation"] or {}
        registry = self.window.field_catalog
        present = self.snapshot.report.scoped_fields
        required = registry.required_names(dict.fromkeys(self.saved_settings["required"] or ()), present)
        rules = registry.required_names(deepcopy(validation.get("fields", {})), present)
        self.validation = (tuple(required), rules,
                           validation.get("allow_shared_records", False))
        self.metadata = deepcopy(self.saved_settings["metadata"] or {})

    def _replace_source(self, snapshot, *, reload_library):
        previous = self.snapshot
        if snapshot.source == previous.source and snapshot.digest == previous.digest:
            return True
        before_report = self._report() if self.edits() else bind_report(previous.report, self.declared)
        if before_report is None:
            return False
        after_report = bind_report(snapshot.report, self.declared)

        def tags(report):
            result = defaultdict(Counter)
            for use, expression in report.expressions:
                result[expression.source][use.raw] += 1
            return result

        old_tags, new_tags = tags(before_report), tags(after_report)
        old_fields, new_fields = set(before_report.scoped_fields), set(after_report.scoped_fields)
        retained = [mapping for mapping in self.confirmed if all(
            edit.span.paragraph < len(snapshot.locations)
            and previous.locations[edit.span.paragraph] == snapshot.locations[edit.span.paragraph]
            for edit in mapping.edits
        )]
        lines = []
        for title, names in (
            ("Trường mới", new_fields - old_fields),
            ("Trường không còn", old_fields - new_fields),
            ("Trường thay đổi placeholder hoặc số lần xuất hiện",
             {name for name in old_fields & new_fields if old_tags[name] != new_tags[name]}),
        ):
            if names:
                lines.append(title + "\n" + "\n".join(sorted(names)))
        if lost := len(self.confirmed) - len(retained):
            lines.append(f"{lost} ánh xạ nháp đổi vị trí. Bạn sẽ cần xác nhận lại các vị trí này.")
        if self._pending_controls():
            lines.append("Thông tin ánh xạ đang nhập chưa được xác nhận và sẽ bị bỏ.")
        replace_word_copy = self.word_copy is not None and snapshot.source != self._word_copy_path()
        if replace_word_copy:
            lines.append("Thao tác này sẽ đóng bản làm việc Word cũ trong Studio. "
                         "Hãy hủy và nạp bản đó trước nếu cần giữ các thay đổi trong Word.")
        differences = [*lines, *(issue.message for issue in after_report.errors)]
        if not show_report(self, "Đối chiếu tài liệu nguồn", "\n\n".join(differences) or "Các placeholder tương thích.",
                           confirm=True, confirm_text="Dùng tài liệu này"):
            return False
        if replace_word_copy:
            self._close_word_copy()
        self.snapshot = snapshot
        self.control_drafts.clear()
        self.control_baseline = None
        if reload_library:
            was_unreadable = not self.original.report.readable
            self.original = snapshot
            baseline = list(self.clean_state)
            if not was_unreadable:
                baseline[-1] = snapshot
            self.clean_state = tuple(baseline)
        self.prepared = None
        self.confirmed = retained
        self.history.clear()
        self.redo_history.clear()
        self.ranges.clear()
        self.matches.clear()
        self.manual = None
        self.occurrences = existing_occurrences(snapshot, self.declared)
        self.existing = existing_fields(snapshot, self.declared)
        self.source_changes = lines
        self.file_label.setText(snapshot.source.name)
        self.file_label.setToolTip(str(snapshot.source))
        self._reset_word_search()
        self.analyze_fields()
        self.save_button.setEnabled(True)
        self.status.setText(" · ".join(filter(None, (
            f"{len(new_fields - old_fields)} trường mới, {len(old_fields - new_fields)} trường không còn",
            *snapshot.warnings,
        ))))
        return True

    def _update_title(self):
        title = self.metadata.get("title") or tpl_title(self.template_name)
        self.setWindowTitle(f"Template Studio — Chỉnh sửa {title}")

    def edit_metadata(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("Thông tin biểu mẫu")
        dialog.resize(500, 320)
        layout = QVBoxLayout(dialog)
        form = QFormLayout()
        entries = {
            "title": QLineEdit(self.metadata.get("title", tpl_title(self.template_name))),
            "code": QLineEdit(self.metadata.get("code", "")),
            "category": QLineEdit(self.metadata.get("category", tpl_group(self.template_name))),
            "description": QPlainTextEdit(self.metadata.get("description", "")),
        }
        for label, entry in zip(("Tên biểu mẫu", "Mã biểu mẫu", "Danh mục", "Mô tả"), entries.values()):
            form.addRow(label, entry)
        layout.addLayout(form)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            defaults = {"title": tpl_title(self.template_name), "category": tpl_group(self.template_name)}
            for key, entry in entries.items():
                value = (entry.toPlainText() if key == "description" else entry.text()).strip()
                if value == defaults.get(key, ""):
                    self.metadata.pop(key, None)
                else:
                    self.metadata[key] = value
            self._update_title()
            self._update_dirty()

    def edit_field_label(self):
        if self._selection() is None:
            return
        if self._pending_controls():
            self.feedback.setText("Xác nhận ánh xạ trước khi đổi tên hiển thị.")
            return
        try:
            field = self.current_field().source
        except ValueError as exc:
            self.feedback.setText(str(exc))
            return
        labels = self.metadata.get("labels", {}).copy()
        label, ok = QInputDialog.getText(self, "Tên hiển thị của trường", field, text=labels.get(field, field))
        if ok:
            if label.strip() and label.strip() != field:
                labels[field] = label.strip()
            else:
                labels.pop(field, None)
            if labels:
                self.metadata["labels"] = labels
            else:
                self.metadata.pop("labels", None)
            self.refresh_fields()

    def edit_default(self):
        if self._selection() is None:
            return
        try:
            segments = tuple(_split_formatters("Trường | " + self.formatter.currentText()))[1:] if (
                self.formatter.currentText().strip()
            ) else []
            segments = list(segments)
            index = next((i for i, segment in enumerate(segments)
                          if segment.partition("(")[0].strip().lower() == "default"), None)
            current = json.loads(segments[index].partition("(")[2].removesuffix(")").strip()) if index is not None else ""
            if not isinstance(current, str):
                raise ValueError("Giá trị mặc định phải là văn bản đặt trong dấu ngoặc kép.")
        except ValueError as exc:
            self.feedback.setText(str(exc))
            return
        value, ok = QInputDialog.getText(self, "Giá trị mặc định", "Để trống để bỏ giá trị mặc định", text=current)
        if ok:
            if index is not None:
                segments.pop(index)
            if value:
                segments.insert(index or 0, f"default({json.dumps(value, ensure_ascii=False)})")
            self.formatter.setCurrentText(" | ".join(segments))

    def _close_word_copy(self):
        if self.word_copy is not None:
            self.word_copy.cleanup()
            self.word_copy = None

    def _word_copy_path(self):
        return Path(self.word_copy.name).resolve() / "Ban-lam-viec.docx"

    def open_word_copy(self):
        if self.snapshot is None:
            return
        if self.word_copy is None:
            self.word_copy = TemporaryDirectory(prefix="word-support-edit-", ignore_cleanup_errors=True)
            path = self._word_copy_path()
            try:
                path.write_bytes(self.snapshot.payload)
            except OSError as exc:
                self._close_word_copy()
                QMessageBox.warning(self, "Không tạo được bản làm việc", file_error_message(exc))
                return
        open_path(self._word_copy_path())
        self.status.setText("Lưu và đóng bản làm việc trong Word, rồi chọn Nạp bản làm việc đã sửa.")

    def reload_word_copy(self):
        if self.word_copy is not None:
            self.load_source(self._word_copy_path(), replacement=True)

    def preview_original(self):
        if self.original:
            show_report(self, "Nội dung biểu mẫu đang lưu", "\n".join(location.text for location in self.original.locations))

    def _version_dir(self):
        return BACKUP_DIR / "Template Studio" / self.template_name

    def restore(self):
        if self.original is None:
            return
        versions = list_template_versions(self._version_dir())
        if not versions:
            self.status.setText("Chưa có phiên bản sao lưu cho biểu mẫu này.")
            return
        names = [f"{path.stem[:8]} {path.stem[9:11]}:{path.stem[11:13]}:{path.stem[13:15]} · {path.stem[16:]}"
                 for path in versions]
        name, ok = QInputDialog.getItem(self, "Khôi phục phiên bản", "Phiên bản sao lưu", names, editable=False)
        if not ok:
            return
        version = versions[names.index(name)]
        preview = self._task("Đang đọc phiên bản…", preview_template_version, version, self._version_dir(), self.declared)
        if preview is None:
            return
        digest, settings, report = preview
        lines = [name, f"Mã SHA-256 của mẫu Word · {digest}",
                 f"Trường bắt buộc đã lưu · {', '.join(settings['required'] or ()) or 'Chưa cấu hình'}"]
        lines.extend(f"{issue.location} — {issue.message}" for issue in report.errors)
        absent = set(settings["required"] or ()) - set(report.scoped_fields)
        if absent:
            lines.append("Trường bắt buộc không có trong mẫu · " + ", ".join(sorted(absent)))
        if not show_report(self, "Xem trước phiên bản khôi phục",
                           "\n\n".join(lines) + "\n\nKhôi phục tài liệu và cấu hình sẽ bỏ bản nháp hiện tại.",
                           confirm=True, confirm_text="Khôi phục"):
            return
        transaction = partial(TemplateSave, self.window.store, self.template_name, self.saved_settings)
        restore = partial(restore_template, make_transaction=transaction, expected_version=(digest, settings))
        restored = self._task("Đang khôi phục biểu mẫu…", restore, self.original, version,
                              self._version_dir(), self.saved_settings, None)
        if restored:
            self.template_saved.emit(self.template_name)
            self.load_source(tpl_path(self.template_name), after_save=True)

    def trial(self):
        if self._pending_controls():
            self._focus_pending_controls()
            self.feedback.setText("Xác nhận ánh xạ đang chỉnh sửa trước khi xuất thử.")
            return
        if self.analyzed_text != self.field_input.toPlainText() and not self.analyze_fields():
            return
        if self.issues:
            self.show_field_issues()
            return
        report = self._report()
        if report is None:
            return
        if report.errors:
            self._show_report(report)
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("Dữ liệu mẫu để xuất thử")
        dialog.resize(560, 480)
        layout = QVBoxLayout(dialog)
        area = QScrollArea(widgetResizable=True)
        panel = QWidget()
        form = QFormLayout(panel)
        entries = {}
        for field in report.scoped_fields:
            entry = entries[field] = QLineEdit()
            label = self.metadata.get("labels", {}).get(field, field)
            form.addRow(label if label == field else f"{label} ({field})", entry)
        area.setWidget(panel)
        layout.addWidget(area)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        while dialog.exec() == QDialog.DialogCode.Accepted:
            path, _ = QFileDialog.getSaveFileName(self, "Lưu DOCX xuất thử", "Xuat-thu.docx", "Word (*.docx)")
            if not path:
                return
            destination = Path(path).resolve()
            source_paths = {snapshot.source for snapshot in (self.snapshot, self.original) if snapshot is not None}
            if (destination.suffix.lower() != ".docx" or destination.is_relative_to(tpl_folder())
                    or destination in source_paths):
                self.status.setText("Hãy chọn một tệp DOCX khác ở ngoài thư mục biểu mẫu.")
                return
            values = {field: entry.text() for field, entry in entries.items()}
            trial = partial(export_trial, registry=self.window.field_catalog)
            if self._task("Đang xuất Word thử…", trial, self.prepared, values, destination, self.validation):
                open_path(destination)
                self.status.setText(f"Đã xuất thử {destination.name}.")
                return

    def _list_modified(self):
        self.summary.setText("Danh sách đã sửa · bấm Cập nhật danh sách.")
        self.issue_button.hide()
        self.issue_hint.hide()
        self.confirm_button.setEnabled(False)
        self._update_dirty()

    def show_field_issues(self):
        if not self.issues:
            return
        line = int(self.issues[0].split(" · ", 1)[0].removeprefix("Dòng "))
        block = self.field_input.document().findBlockByNumber(line - 1)
        self.field_input.setTextCursor(QTextCursor(block))
        self.field_input.setFocus()
        if len(self.issues) > 1:
            show_report(self, "Dòng cần sửa", "\n".join(self.issues))

    def _ask(self, message):
        buttons = QMessageBox.StandardButton
        return QMessageBox.question(self, "Template Studio", message,
                                    buttons.Yes | buttons.No, buttons.No) == buttons.Yes

    def add_catalog_field(self):
        if not self.catalog:
            self.status.setText("Danh mục hiện chưa có trường. Bạn có thể nhập tên trường ở ô danh sách.")
            self.field_input.setFocus()
            return
        text = self.field_input.toPlainText()
        fields, _ = parse_fields(text, self.catalog, self.declared)
        headers = tuple(field_list_groups(text))
        groups = tuple(dict.fromkeys((*[group for _, group in headers if group],
                                     *[field.record for field in fields if field.record])))
        cursor = self.field_input.textCursor()
        source = next((group for row, group in reversed(headers) if row <= cursor.blockNumber()), "")
        dialog = FieldCatalogDialog(self, self.catalog, self.declared, fields, groups, source,
                                    self.window.field_catalog)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        lines = []
        last_source = headers[-1][1] if headers else ""
        for source, names in dialog.checked.items():
            if not names:
                continue
            if source != last_source:
                lines.append(f"[{source or 'Thông tin chung'}]")
                last_source = source
            lines.extend(f"- {name}" for name in sorted(names, key=key))
        if lines:
            cursor.movePosition(QTextCursor.MoveOperation.End)
            cursor.insertText(("\n" if cursor.block().text() else "") + "\n".join(lines))
            self.field_input.setTextCursor(cursor)
            self.analyze_fields()

    def analyze_fields(self, *, reload=False):
        if reload and self.snapshot:
            return self.load_source(self.snapshot.source)
        selected = self.selected_field()
        text = self.field_input.toPlainText()
        fields, issues = parse_fields(text, self.catalog, self.declared)
        field_by_id = {field.identity: field for field in fields}
        if self.template_name and not issues:
            removed = {mapping.field.source for mapping in self.confirmed
                       if mapping.owner not in field_by_id and mapping.owner not in self.occurrences}
            removed_drafts = self.control_drafts.keys() - field_by_id.keys() - self.occurrences.keys()
            removed.update(self.field_by_id[owner].source for owner in removed_drafts if owner in self.field_by_id)
            if removed and not self._ask("Bỏ ánh xạ nháp của các trường đã xóa khỏi danh sách?\n\n"
                                         + "\n".join(sorted(removed))):
                return False
            for owner in removed_drafts:
                self.control_drafts.pop(owner, None)
        self.fields, self.issues = fields, issues
        self.field_by_id = field_by_id
        self.analyzed_text = text
        if not issues:
            self.confirmed = [mapping for mapping in self.confirmed if self._active(mapping.owner)]
            self._prune_history(self._active)
            self.skipped.intersection_update(self.field_by_id)
        self.issue_button.setVisible(bool(issues))
        self.issue_hint.setVisible(bool(issues))
        if issues:
            self.issue_button.setText(f"{len(issues)} lỗi danh sách" if self.template_name
                                      else f"{len(issues)} lỗi danh sách · Tới dòng cần sửa")
            self.issue_button.setToolTip("\n".join(issues[:10]))
            self.issue_hint.setText(issues[0])
        self.matches = {}
        if self.snapshot and fields:
            registry = self.window.field_catalog
            aliases = (*self.aliases, *((alias, field.name, True) for field in fields
                        if (definition := registry.resolve(field.name))
                        for alias in (definition.canonical_name, *definition.alternate_names) if alias != field.name))
            matches = self._task("Đang nhận diện nhãn…", find_candidates, self.snapshot, fields, aliases, self.ranges)
            if matches is not None:
                self.matches = matches
        self.manual = None
        self.source.clear()
        self.source.addItems(["Thông tin chung", *dict.fromkeys(f.record for f in fields if f.record)])
        self.render_preview()
        self._refresh_hit_conflicts()
        self.refresh_fields(selected.identity if selected else None)
        if not fields and not issues:
            self.status.setText("Nhập mỗi trường trên một dòng.")
        elif self.snapshot is None:
            self.status.setText("Đã cập nhật danh sách. Mở tệp Word để tìm vị trí.")
        elif self.matches:
            self.status.setText("Đã cập nhật danh sách. Chọn trường để xem vị trí.")
        return bool(self.matches) or self.snapshot is None or not fields

    def selected_field(self):
        return self.field_by_id.get(self._selection())

    def _selection(self):
        item = self.results.currentItem()
        return self._row_owner(item) if item and not item.isHidden() else None

    @staticmethod
    def _row_owner(item):
        value = item.data(_DATA)
        return value if isinstance(value, Span) else tuple(value)

    def _active(self, owner):
        return owner in self.field_by_id or owner in self.occurrences

    def _prune_history(self, active):
        for actions in (self.history, self.redo_history):
            actions[:] = [(current, previous if previous and active(previous.owner) else None, skipped)
                          for current, previous, skipped in actions if active(current.owner)]

    def filter_fields(self, _=None):
        self._apply_filter(self._selection())

    def _apply_filter(self, preferred):
        words = fold(self.search.text()).split()
        visible = []
        for index in range(self.results.count()):
            item = self.results.item(index)
            hidden = (not all(word in item.data(_SEARCH) for word in words)
                      or self.pending_only.isChecked() and item.data(_COMPLETE))
            item.setHidden(hidden)
            if not hidden:
                visible.append(index)
        choice = next((row for row in visible if self._row_owner(self.results.item(row)) == preferred),
                      visible[0] if visible else -1)
        if self.results.currentRow() == choice:
            self.select_field(choice)
        else:
            self.results.setCurrentRow(choice)
        if words or self.pending_only.isChecked():
            self.summary.setText(f"{len(visible)}/{self.results.count()} trường phù hợp")
        else:
            self.summary.setText(self.field_summary)

    def _pending_formatter(self, mapping):
        return self.field_by_id[mapping.owner].formatter != mapping.list_formatter

    def refresh_fields(self, preferred=None):
        if preferred is None:
            preferred = self._selection()
        counts = Counter()
        for mapping in self.confirmed:
            counts[mapping.owner] += len(mapping.edits) if mapping.candidate.mode == "search" else 1
        pending = {mapping.owner for mapping in self.confirmed
                   if mapping.owner in self.field_by_id and self._pending_formatter(mapping)}
        statuses = Counter()
        self.results.blockSignals(True)
        self.results.clear()
        changes = {mapping.owner: mapping.edits[0].value for mapping in self.confirmed
                   if mapping.owner in self.occurrences}
        labels = self.metadata.get("labels", {})
        original_occurrences = existing_occurrences(self.original, self.declared) if (
            self.original and self.original is not self.snapshot
        ) else self.occurrences
        old_tags = {occurrence.raw for occurrence in original_occurrences.values()}
        for span, occurrence in self.occurrences.items():
            current = changes.get(span)
            status = (("Đã sửa" if current else "Đã đánh dấu xóa") if current is not None
                      else "Vùng đặc biệt" if not occurrence.editable
                      else "Có lỗi" if occurrence.message
                      else "Mới hoặc đã đổi" if occurrence.raw not in old_tags else "Có placeholder")
            statuses[status] += 1
            label = self.snapshot.locations[span.paragraph].label
            tag = current or occurrence.raw
            field, _, formatter = tag_body(tag).partition("|")
            field = field.strip()
            title = f"{labels[field]} · {tag}" if field in labels else tag
            registry_status = self._registry_status(field, formatter.strip())
            item = QListWidgetItem(" · ".join(filter(None, (f"{title}\n{status}", label, registry_status))))
            item.setData(_DATA, span)
            item.setData(_SEARCH, fold(f"{item.text()} {occurrence.raw} {occurrence.message}"))
            item.setData(_COMPLETE, current is not None or not occurrence.message)
            if occurrence.message and current is None:
                item.setForeground(QColor("#bf3b3b" if self.palette().window().color().lightness() >= 128 else "#ff9d9d"))
            self.results.addItem(item)
        for field in self.fields:
            identity = field.identity
            candidates = self.matches.get(field, ())
            if identity in pending:
                status, color = "Cần xác nhận formatter", "#996000"
            elif counts[identity]:
                status, color = "Đã xác nhận", "#178344"
            elif identity in self.skipped:
                status, color = "Bỏ qua", "#657180"
            elif field.source in self.existing:
                status, color = "Có placeholder", "#178344"
            elif len(candidates) == 1 and self._clear_candidate(candidates[0]):
                status, color = "Xác định rõ", "#146ca5"
            elif candidates:
                status, color = "Cần xác nhận", "#996000"
            else:
                status, color = "Chưa tìm thấy", "#657180"
            statuses[status] += 1
            text = field.source + (f" | {field.formatter}" if field.formatter else "")
            if field.source in labels:
                text = f"{labels[field.source]} · {text}"
            details = f"{counts[identity]} đã chọn · {len(candidates)} gợi ý" if counts[identity] else (
                f"{len(candidates)} gợi ý"
            )
            item = QListWidgetItem(" · ".join(filter(None, (f"{text}\n{status}", details,
                                       self._registry_status(field.source, field.formatter)))))
            if self.palette().color(QPalette.ColorRole.Window).lightness() < 128:
                color = {"#178344": "#92d9a5", "#146ca5": "#a0ccff", "#996000": "#ffc979",
                         "#657180": "#c3cddb"}[color]
            item.setForeground(QColor(color))
            item.setData(_DATA, identity)
            candidate_labels = {candidate.label for candidate in candidates}
            candidate_labels.update(label for label, target, active in self.aliases if active and key(target) == key(field.name))
            item.setData(_SEARCH, fold(" ".join((item.text(), " ".join(candidate_labels), field.record or "Thông tin chung"))))
            item.setData(_COMPLETE, status in ("Đã xác nhận", "Có placeholder", "Bỏ qua"))
            self.results.addItem(item)
        self.results.blockSignals(False)
        self.field_summary = " · ".join(f"{count} {status.lower()}" for status, count in statuses.items())
        self.undo_button.setEnabled(any(self._active(entry.owner) for entry, _, _ in self.history))
        self._apply_filter(preferred)
        self._update_dirty()

    def _clear_candidate(self, candidate):
        return candidate.confidence >= 2 and self._candidate_unused(candidate)

    def _candidate_unused(self, candidate):
        return not any(
            overlaps(span, edit.span) for span in candidate.spans for edit in self.edits()
        )

    def confirm_clear_positions(self):
        if self.analyzed_text != self.field_input.toPlainText() or self.issues:
            self.status.setText("Cập nhật và sửa danh sách trường trước khi xác nhận.")
            return
        proposals = []
        for field, candidates in self.matches.items():
            if (field.source in self.existing or field.identity in self.skipped or len(candidates) != 1
                    or any(mapping.owner == field.identity for mapping in self.confirmed)):
                continue
            candidate = candidates[0]
            if (candidate.confidence != 3 or candidate.mode not in ("blank", "cell")
                    or any(overlaps(candidate.spans[0], other.spans[0])
                           for other_field, others in self.matches.items() if field != other_field for other in others)
                    or not self._candidate_unused(candidate)):
                continue
            edits = create_edits(field, candidate, self.declared)
            proposals.append(_Mapping(field.identity, field, candidate, edits, field.formatter, False))
        if not proposals:
            self.status.setText("Chưa có vị trí rõ ràng để xác nhận hàng loạt.")
            return
        lines = [f"{item.field.source} · {self.snapshot.locations[item.edits[0].span.paragraph].label}"
                 for item in proposals]
        if not show_report(self, "Xác nhận các vị trí rõ ràng", "\n".join(lines), confirm=True,
                           confirm_text="Xác nhận"):
            return
        self.confirmed.extend(proposals)
        self.history.extend((item, None, False) for item in proposals)
        self.redo_history.clear()
        self.update_preview({item.edits[0].span.paragraph for item in proposals})
        self.refresh_fields()
        self.status.setText(f"Đã xác nhận {len(proposals)} vị trí.")

    def select_field(self, row):
        self.control_baseline = None
        self.manual = None
        self.confirm_button.setText("Xác nhận ánh xạ")
        self.positions.clear()
        self.positions.addItem("Chọn vị trí…", None)
        occurrence = self.occurrences.get(self._selection()) if row >= 0 else None
        self.original_tag.setVisible(occurrence is not None)
        self.remove_button.setVisible(occurrence is not None)
        self.skip_button.setVisible(occurrence is None)
        if occurrence is not None:
            self._select_occurrence(occurrence)
            return
        field = self.selected_field() if row >= 0 else None
        for widget in (self.field_name, self.source, self.formatter, self.positions, self.skip_button):
            widget.setEnabled(field is not None)
        self.manual_button.setEnabled(self.snapshot is not None)
        self.confirm_button.setEnabled(field is not None and self.snapshot is not None
                                       and self.analyzed_text == self.field_input.toPlainText())
        if field is None:
            self.tag.clear()
            self.feedback.clear()
            self._update_dirty()
            return
        mappings = [mapping for mapping in self.confirmed if mapping.owner == field.identity]
        chosen = next((mapping for mapping in mappings if self._pending_formatter(mapping)),
                      mappings[-1] if mappings else None)
        applied = chosen.field if chosen else field
        formatter = field.formatter if chosen and self._pending_formatter(chosen) else applied.formatter
        self.field_name.setCurrentText(applied.name)
        self.source.setCurrentText(applied.record or "Thông tin chung")
        self.formatter.setCurrentText(formatter)
        self.date_mode.setCurrentIndex(int(bool(chosen and chosen.split_date)))
        self.skip_button.setText("Khôi phục trường" if field.identity in self.skipped else "Bỏ qua trường")
        candidates = tuple(dict.fromkeys((*self.matches.get(field, ()), *(item.candidate for item in mappings))))
        for candidate in candidates:
            span = candidate.spans[0]
            location = self.snapshot.locations[span.paragraph]
            excerpt = location.text[span.start:span.end].strip()
            context = f" · {excerpt[:45]}" if excerpt and candidate.mode in ("filled", "manual") else ""
            description = (f"Tìm kiếm · {len(candidate.spans)} vị trí" if candidate.mode == "search"
                           else f"{candidate.label} · {location.label}{context}")
            self.positions.addItem(description, candidate)
        if chosen is not None:
            self.positions.setCurrentIndex(candidates.index(chosen.candidate) + 1)
        elif len(candidates) == 1 and self._candidate_unused(candidates[0]):
            self.positions.setCurrentIndex(1)
        if self.word_candidate is not None:
            self._add_word_candidate()
        self._restore_controls()

    def _select_occurrence(self, occurrence):
        span = occurrence.span
        mapping = next((item for item in self.confirmed if item.owner == span), None)
        current = mapping.edits[0].value if mapping else (occurrence.suggestion or occurrence.raw)
        body = (tag_body(current) or current).strip()
        name, _, formatter = body.partition("|")
        record, name = split_record(name.strip())
        for widget, value in ((self.field_name, name), (self.source, record or "Thông tin chung"),
                              (self.formatter, formatter.strip())):
            widget.setEnabled(occurrence.editable)
            widget.setCurrentText(value)
        self.positions.setEnabled(False)
        self.positions.setItemText(0, self.snapshot.locations[span.paragraph].label)
        self.manual_button.setEnabled(False)
        self.confirm_button.setEnabled(occurrence.editable)
        self.remove_button.setEnabled(occurrence.editable and (mapping is None or bool(current)))
        self.remember_alias.setChecked(False)
        self.remember_alias.setEnabled(False)
        self.original_tag.setText("\n".join(filter(None, (
            occurrence.raw, occurrence.message, f"Đề xuất: {occurrence.suggestion}" if occurrence.suggestion else "",
        ))))
        self._restore_controls()
        if self.view_mode.currentIndex() == 0:
            self.go_to_span(span)
        else:
            self.go_to(span.paragraph)

    def focus_issue(self, issue):
        if issue is None:
            return
        for span, occurrence in self.occurrences.items():
            location = self.snapshot.locations[span.paragraph]
            if (issue.location, issue.excerpt, issue.start, issue.end, issue.raw) == (
                location.label, location.text, span.start, span.end, occurrence.raw
            ):
                self.view_mode.setCurrentIndex(0)
                self._apply_filter(span)
                return
        self.original_tag.show()
        self.original_tag.setText("\n".join(filter(None, (issue.location, issue.raw, issue.message, issue.suggestion))))
        if issue.category in ("syntax", "unsupported") and issue.raw:
            self.word_search.setText(issue.raw)

    def _stop_word_search(self, _=None):
        self.hit_debounce.stop()
        self.hit_poll.stop()
        self.hit_pending_index = None
        if self.hit_task is not None:
            future, task, _, _ = self.hit_task
            task.request_stop()
            future.cancel()
            self.hit_task = None

    def _reset_word_search(self, closing=None):
        self._stop_word_search()
        if self.word_index and (closing is not None or self.word_index.snapshot is not self.snapshot):
            self.word_index = None
        self._discard_word_candidate()
        if self.hit_cursor is not None:
            cursor = self.preview.textCursor()
            cursor.clearSelection()
            self.preview.setTextCursor(cursor)
            self.hit_cursor = None
        self.word_hits = ()
        self.hit_index = -1
        self.hit_query = ""
        self.hit_selection.clear()
        self.hit_excluded.clear()
        self.hit_explicit_scope = False
        self.hit_scope_all = False
        self.hit_conflicts.clear()
        self.hit_available = ()
        self.hit_all_excluded = {}
        self.hit_scope_counts = (0, 0)
        self.hit_highlights.clear()
        self.hit_offsets.clear()
        self.hit_list.clear()
        self.hit_list.hide()
        self.hit_menu.setEnabled(False)
        self.hit_count.hide()
        self._highlight_hits()

    def _word_query_changed(self):
        self._reset_word_search()
        if self.snapshot and self.word_search.text().strip():
            self.hit_debounce.start()

    def _start_word_search(self):
        query = self.word_search.text().strip()
        if not self.snapshot or not query or query == self.hit_query:
            return
        task = TaskContext()
        index = self._word_search_index()
        self.hit_task = self.window.executor.submit(index.search, query, task=task), task, index, query
        self.hit_count.setText("Đang tìm trong tài liệu…")
        self.hit_count.show()
        self.hit_poll.start()

    def _poll_word_search(self):
        if self.hit_task is None:
            return
        future, _, index, query = self.hit_task
        if not future.done():
            return
        self.hit_poll.stop()
        self.hit_task = None
        pending, self.hit_pending_index = self.hit_pending_index, None
        if index.snapshot is not self.snapshot or query != self.word_search.text().strip():
            return
        try:
            results = future.result()
        except (*_ERRORS, TaskCancelled):
            self.hit_count.setText("Không thể tìm trong tài liệu.")
            return
        self._set_word_hits(query, results)
        if results:
            self._show_hit((pending or 0) % len(results))

    def _word_search_index(self):
        if self.word_index is None or self.word_index.snapshot is not self.snapshot:
            self.word_index = WordSearchIndex(self.snapshot)
        return self.word_index

    def _set_word_hits(self, query, results):
        self.hit_query, self.word_hits = query, results
        self.hit_index = 0 if results else -1
        self.hit_highlights = defaultdict(list)
        for index, span in enumerate(results):
            self.hit_highlights[span.paragraph].append((index, span))
        self.hit_menu.setEnabled(bool(results))
        self._refresh_hit_conflicts()

    def _refresh_hit_conflicts(self):
        if not self.hit_query:
            return
        occupied = (edit.span for mapping in self.confirmed for edit in mapping.edits)
        previous_conflicts = self.hit_conflicts
        self.hit_conflicts = word_hit_conflicts(self.snapshot, self.word_hits, occupied)
        self.hit_available, self.hit_all_excluded = partition_word_hits(self.word_hits, self.hit_conflicts)
        if self.hit_list.count():
            with QSignalBlocker(self.hit_list):
                for row, span in enumerate(self.word_hits):
                    item = self.hit_list.item(row)
                    reason = self.hit_conflicts.get(span)
                    if reason != previous_conflicts.get(span):
                        text = self._hit_item_text(row + 1, span, reason)
                        item.setText(text)
                        item.setToolTip(text)
                    state = Qt.CheckState.Checked if span in self.hit_selection else Qt.CheckState.Unchecked
                    if item.checkState() != state:
                        item.setCheckState(state)
        self._update_hit_status()

    def _update_hit_status(self, *, scope_changed=True, plan=None):
        if scope_changed:
            if plan is not None:
                valid, excluded = plan
            elif self.hit_selection or self.hit_excluded:
                valid, excluded = partition_word_hits(sorted(self.hit_selection | self.hit_excluded), self.hit_conflicts)
            else:
                valid, excluded = self.hit_available, self.hit_all_excluded
            self.hit_scope_counts = len(valid), len(excluded)
            self.hit_count.setToolTip("\n".join(
                f"{self._hit_description(span)} · {reason}" for span, reason in islice(excluded.items(), 12)
            ))
        valid, excluded = self.hit_scope_counts
        self.hit_count.setText(
            f"{len(self.word_hits)} kết quả · Đang xem {self.hit_index + 1 if self.word_hits else '—'}"
            f" · {len(self.hit_selection)} đã chọn · {valid} hợp lệ · {excluded} xung đột"
        )
        self.hit_count.show()
        self._highlight_hits()

    def _hit_description(self, span):
        location = self.snapshot.locations[span.paragraph]
        text = location.text
        excerpt = text[max(0, span.start - 45):span.start]
        excerpt += f"«{text[span.start:min(span.end, span.start + 90)]}»{text[span.end:span.end + 45]}"
        return f"{span.paragraph + 1} · {location.label} · {' '.join(excerpt.split())}"

    def _populate_hit_list(self):
        with QSignalBlocker(self.hit_list):
            self.hit_list.clear()
            for number, span in enumerate(self.word_hits, 1):
                text = self._hit_item_text(number, span, self.hit_conflicts.get(span))
                item = QListWidgetItem(text)
                item.setToolTip(text)
                item.setCheckState(Qt.CheckState.Checked if span in self.hit_selection else Qt.CheckState.Unchecked)
                self.hit_list.addItem(item)
            self.hit_list.setCurrentRow(self.hit_index)

    def _hit_item_text(self, number, span, reason):
        text = f"{number}. {self._hit_description(span)}"
        return f"{text} · {reason}" if reason else text

    def _toggle_hit_list(self):
        if self.hit_list.isHidden():
            if not self.hit_list.count():
                self._populate_hit_list()
            self.hit_list.show()
        else:
            self.hit_list.hide()

    def _choose_hits(self, scope):
        self._discard_word_candidate()
        previous = self.hit_selection
        self.hit_explicit_scope = True
        self.hit_scope_all = scope == "all"
        self.hit_excluded.clear()
        if scope == "all":
            self.hit_selection = set(self.hit_available)
            self.hit_excluded = set(self.word_hits) - self.hit_selection
        elif scope == "current" and self.hit_index >= 0:
            self.hit_selection = {self.word_hits[self.hit_index]}
            self._show_hit(self.hit_index)
        else:
            self.hit_selection = set()
        if self.hit_list.count() and previous != self.hit_selection:
            with QSignalBlocker(self.hit_list.model()):
                for row, span in enumerate(self.word_hits):
                    if (span in previous) != (span in self.hit_selection):
                        self.hit_list.item(row).setCheckState(
                            Qt.CheckState.Checked if span in self.hit_selection else Qt.CheckState.Unchecked
                        )
            self.hit_list.viewport().update()
        plan = (self.hit_available, self.hit_all_excluded) if scope == "all" else None
        self._update_hit_status(plan=plan)

    def _hit_checked(self, item):
        self._discard_word_candidate()
        self.hit_explicit_scope = True
        self.hit_scope_all = False
        span = self.word_hits[self.hit_list.row(item)]
        self.hit_excluded.clear()
        if item.checkState() == Qt.CheckState.Checked:
            self.hit_selection.add(span)
        else:
            self.hit_selection.discard(span)
        self._update_hit_status()

    def _clear_hit_cursor(self):
        self.hit_cursor = None
        self.preview_navigation = False

    def _show_hit(self, index):
        if not 0 <= index < len(self.word_hits):
            return
        self.hit_index = index
        with QSignalBlocker(self.hit_list):
            self.hit_list.setCurrentRow(index)
        self.view_mode.setCurrentIndex(0)
        span = self.word_hits[index]
        self.go_to_span(span)
        self.hit_cursor = span
        self._update_hit_status(scope_changed=False)

    def _highlight_hits(self):
        highlights = []
        if self.view_mode.currentIndex() == 0 and self.word_hits:
            viewport = self.preview.viewport().rect()
            first = self.preview.cursorForPosition(viewport.topLeft())
            last = self.preview.cursorForPosition(viewport.bottomRight())
            for index in range(first.blockNumber(), last.blockNumber() + 1):
                hits = self.hit_highlights.get(index)
                if not hits:
                    continue
                block = self.preview.document().findBlockByNumber(index)
                offsets = self.hit_offsets.get(index)
                if offsets is None:
                    text = self.snapshot.locations[index].text
                    if _utf16(text) == len(text):
                        offsets = range(len(text) + 1)
                    else:
                        offsets = [0]
                        for char in text:
                            offsets.append(offsets[-1] + (2 if ord(char) > 0xFFFF else 1))
                    self.hit_offsets[index] = offsets
                if not block.isValid() or block.length() - 1 != offsets[-1]:
                    continue
                left = first.position() - block.position() if index == first.blockNumber() else 0
                right = last.position() - block.position() if index == last.blockNumber() else offsets[-1]
                left, right = bisect_right(offsets, left) - 1, bisect_left(offsets, right)
                first_hit = bisect_left(hits, left, key=lambda hit: hit[1].end)
                for row in range(first_hit, len(hits)):
                    number, span = hits[row]
                    if span.start > right:
                        break
                    selection = QTextEdit.ExtraSelection()
                    selection.cursor = QTextCursor(block)
                    start, end = offsets[span.start], offsets[span.end]
                    selection.cursor.setPosition(block.position() + start)
                    selection.cursor.setPosition(block.position() + end, _CURSOR)
                    color = ("#be4545" if span in self.hit_conflicts else "#237e95" if number == self.hit_index
                             else "#7c43b0" if span in self.hit_selection else "#bd791b")
                    selection.format.setUnderlineColor(QColor(color))
                    selection.format.setUnderlineStyle(QTextCharFormat.UnderlineStyle.SingleUnderline)
                    if span in self.hit_selection and span not in self.hit_conflicts:
                        selection.format.setBackground(QColor("#d9c7ff"))
                        selection.format.setForeground(QColor("#18283b"))
                    highlights.append(selection)
        self.preview.setExtraSelections(highlights)

    def find_text(self, direction=1):
        if self.snapshot is None:
            self.status.setText("Mở tệp Word để tìm nội dung.")
            return
        query = self.word_search.text().strip()
        if not query:
            self.word_search.setFocus()
            return
        if query != self.hit_query:
            index = self._word_search_index()
            if self.hit_task is not None and self.hit_task[2:] == (index, query):
                initial = -1 if direction > 0 else 0
                self.hit_pending_index = (initial if self.hit_pending_index is None else self.hit_pending_index) + direction
                return
            self._stop_word_search()
            results = self._task("Đang tìm trong tài liệu Word…", index.search, query)
            if results is None or index.snapshot is not self.snapshot or query != self.word_search.text().strip():
                return
            self._set_word_hits(query, results)
            self.hit_index = -1 if direction > 0 else 0
        if not self.word_hits:
            return
        if not self.hit_selection and not self.hit_excluded:
            self.hit_explicit_scope = False
        self._show_hit((self.hit_index + direction) % len(self.word_hits))

    def find_position(self):
        if not self.snapshot or not self.fields:
            return
        paragraph = self.preview.textCursor().blockNumber()
        options = [(row, candidate) for row, field in enumerate(self.fields)
                   for candidate in self.matches.get(field, ())
                   if candidate.spans[0].paragraph == paragraph]
        if not options:
            self.status.setText("Đoạn này chưa có ứng viên. Có thể chọn vùng trong bản gốc.")
            return
        row, candidate = options[0]
        if len(options) > 1:
            descriptions = [f"{number} · {self.fields[row].source} · {candidate.label}"
                            for number, (row, candidate) in enumerate(options, 1)]
            value, ok = QInputDialog.getItem(self, "Vị trí trong đoạn", "Ánh xạ", descriptions, editable=False)
            if not ok:
                return
            row, candidate = options[descriptions.index(value)]
        self.search.clear()
        self.pending_only.setChecked(False)
        self.results.setCurrentRow(row)
        for index in range(1, self.positions.count()):
            if self.positions.itemData(index) == candidate:
                self.positions.setCurrentIndex(index)
                break

    def position_changed(self):
        candidate = self.positions.currentData()
        self.remember_alias.setChecked(False)
        self.remember_alias.setEnabled(bool(candidate and candidate.mode in ("blank", "cell", "filled")))
        if candidate and self.snapshot and candidate.mode != "search":
            if self.view_mode.currentIndex() == 0:
                self.go_to_span(candidate.spans[0])
            else:
                self.go_to(candidate.spans[0].paragraph)
        self.update_tag()

    def current_field(self):
        name = self.field_name.currentText().strip()
        if not name:
            raise ValueError("Thiếu tên trường dữ liệu.")
        field = Field(name, record_name(self.source.currentText()), self.formatter.currentText().strip())
        if self._selection() not in self.occurrences:
            field.placeholder(self.declared)
        return field

    def update_tag(self):
        candidate = self.positions.currentData()
        self.date_mode.setEnabled(bool(candidate and candidate.mode == "date"))
        occurrence = self.occurrences.get(self._selection())
        self.confirm_button.setText("Xác nhận ánh xạ")
        if self.selected_field() is None and occurrence is None:
            self.tag.clear()
            return
        try:
            field = self.current_field()
            if occurrence:
                text = occurrence_placeholder(field, self.declared)
            elif candidate is None or candidate.mode == "search":
                text = field.placeholder(self.declared)
            else:
                text = "  ".join(
                    edit.value.strip() for edit in create_edits(field, candidate, self.declared,
                                                                split_date=self.date_mode.currentIndex() == 1)
                )
            self.tag.setText(text)
            self.feedback.clear()
            if candidate and candidate.mode == "search":
                conflicts = self.hit_conflicts if candidate is self.word_candidate else {}
                valid, excluded = self._word_plan(candidate, field, conflicts)
                self.confirm_button.setText(f"Ánh xạ {len(valid)} vị trí")
                self.positions.setItemText(self.positions.currentIndex(), f"Tìm kiếm · {len(valid)} vị trí")
                if excluded:
                    self.feedback.setText(f"{len(excluded)} vị trí bị loại. Xem lý do khi xác nhận.")
        except ValueError as exc:
            self.tag.clear()
            self.feedback.setText(str(exc) if self.field_name.currentText().strip() else "")
        self._update_dirty()

    def edits(self):
        return tuple(edit for mapping in self.confirmed if self._active(mapping.owner)
                     for edit in mapping.edits)

    def _check_mapping_revision(self):
        try:
            if source_revision(self.snapshot.source) == self.snapshot.revision:
                return
        except OSError:
            pass
        raise ValueError("Vùng chọn đã hết hiệu lực vì tệp Word đã thay đổi hoặc không còn truy cập được. Hãy mở lại tệp.")

    def confirm(self):
        if occurrence := self.occurrences.get(self._selection()):
            try:
                self._check_mapping_revision()
                field = self.current_field()
                value = occurrence_placeholder(field, self.declared)
                self._change_occurrence(occurrence, field, value)
            except ValueError as exc:
                self.feedback.setText(str(exc))
            return
        if self.analyzed_text != self.field_input.toPlainText():
            self.status.setText("Cập nhật danh sách trước khi xác nhận ánh xạ.")
            return
        listed = self.selected_field()
        candidate = self.positions.currentData()
        if (listed is not None and candidate is None and self.hit_cursor is None
                and self.preview.textCursor().hasSelection()):
            self.choose_manual()
            candidate = self.positions.currentData()
            if candidate is None:
                return
        if listed is None or candidate is None:
            self.feedback.setText("Chọn trường và vị trí trước khi xác nhận.")
            return
        if candidate.mode == "search":
            self._confirm_word_selection(listed, candidate)
            return
        try:
            self._check_mapping_revision()
            field = self.current_field()
            edits = create_edits(field, candidate, self.declared, split_date=self.date_mode.currentIndex() == 1)
            interval = candidate.spans[0]
            update = next((index for index, mapping in enumerate(self.confirmed)
                           if mapping.owner == listed.identity and mapping.candidate.mode != "search" and all(
                               interval.paragraph == item.span.paragraph
                               and interval.start <= item.span.start <= item.span.end <= interval.end
                               for item in mapping.edits)), None)
            if any(overlaps(edit.span, item.span) for index, mapping in enumerate(self.confirmed)
                   if index != update for edit in edits for item in mapping.edits):
                raise ValueError("Vùng chọn đã dùng trong một ánh xạ khác.")
            for edit in edits:
                span = edit.span
                self.snapshot.locations[span.paragraph].check(span.start, span.end, existing=edit.existing)
        except ValueError as exc:
            self.feedback.setText(str(exc))
            return
        if update is None and candidate.mode in ("manual", "filled"):
            span = candidate.spans[0]
            value = self.snapshot.locations[span.paragraph].text[span.start:span.end]
            if value.strip(" \t._…·"):
                message = f"Thay “{value.strip()[:120]}” bằng placeholder của {field.source}?"
                if warning := mapping_value_warning(self.snapshot, (span,), field):
                    message += f"\n{warning}"
                if not self._ask(message):
                    return
        interval = self.ranges.get(field.record)
        position = candidate.spans[0].paragraph
        if interval and not interval[0] <= position <= interval[1]:
            self.feedback.setText("Vị trí nằm ngoài phạm vi đã chọn cho nguồn dữ liệu.")
            return
        heading = self.snapshot.locations[position].heading_at(candidate.spans[0].start)
        if field.record and heading and heading != field.record and not interval:
            if not self._ask(f"Vị trí nằm trong phần {heading}. Gán cho {field.record}?"):
                return
        if field.source != listed.source and not self._ask(
            f"Dùng {field.source} cho trường đang chọn {listed.source}?"
        ):
            return
        if self.remember_alias.isChecked() and key(candidate.label) != key(field.name):
            identity = key(candidate.label), key(field.name)
            self.aliases = tuple((label, name, active) for label, name, active in self.aliases
                                 if (key(label), key(name)) != identity)
            self.aliases += (candidate.label, field.name, True),
        owner = self.field_by_id.get(field.identity, listed)
        entry = _Mapping(owner.identity, field, candidate, edits, owner.formatter, self.date_mode.currentIndex() == 1)
        self._commit_mapping(entry, update, listed.identity)
        self.status.setText(f"Đã xác nhận {field.source}.")

    def _commit_mapping(self, entry, update, listed, *, show_mapped=False):
        owner = entry.owner
        skipped = owner in self.skipped
        if update is None:
            self.history.append((entry, None, skipped))
            self.confirmed.append(entry)
        else:
            self.history.append((entry, self.confirmed[update], skipped))
            self.confirmed[update] = entry
        self.skipped.discard(owner)
        self.control_drafts.pop(listed, None)
        self.redo_history.clear()
        self.refresh_fields(owner)
        if show_mapped and self.view_mode.currentIndex() == 0:
            self.view_mode.setCurrentIndex(1)
            self._refresh_hit_conflicts()
        else:
            self.update_preview({edit.span.paragraph for edit in entry.edits})

    def _word_plan(self, candidate, field, conflicts):
        interval = self.ranges.get(field.record)
        if self.hit_scope_all and candidate is self.word_candidate and field.record and not interval:
            conflicts = dict(conflicts)
            for span in candidate.spans:
                if span not in conflicts:
                    heading = self.snapshot.locations[span.paragraph].heading_at(span.start)
                    if heading and heading != field.record:
                        source = "Thông tin chung" if heading == "shared" else heading
                        conflicts[span] = f"Vị trí thuộc nhóm {source}."
        return partition_word_hits(candidate.spans, conflicts, interval)

    def _confirm_word_selection(self, listed, candidate):
        # Chỉ sửa lại một nhóm khi người dùng chọn mục ánh xạ đã xác nhận.
        update = next((index for index, mapping in enumerate(self.confirmed)
                       if mapping.owner == listed.identity and mapping.candidate is candidate), None)
        occupied = (edit.span for index, mapping in enumerate(self.confirmed) if index != update
                    for edit in mapping.edits)
        try:
            field = self.current_field()
            conflicts = word_hit_conflicts(self.snapshot, candidate.spans, occupied)
            valid, excluded = self._word_plan(candidate, field, conflicts)
            if update is not None and excluded:
                raise ValueError("Cấu hình mới loại vị trí của nhóm đã xác nhận. Kiểm tra lại nguồn dữ liệu.")
            if not valid:
                if excluded:
                    show_report(self, "Vị trí bị loại", "\n".join(
                        f"{self._hit_description(span)} · {reason}" for span, reason in excluded.items()
                    ))
                self.feedback.setText("Không có vị trí hợp lệ để ánh xạ.")
                return
            accepted = Candidate(valid, candidate.label, mode="search")
            edits = create_edits(field, accepted, self.declared)
        except ValueError as exc:
            self.feedback.setText(str(exc))
            return
        headings = sorted({self.snapshot.locations[span.paragraph].heading_at(span.start) for span in valid}
                          - {"", field.record}) if field.record and field.record not in self.ranges else []
        message = f"Ánh xạ {len(valid)} vị trí cho {field.source} bằng {edits[0].value}?"
        if field.source != listed.source:
            message += f"\nTrường đang chọn: {listed.source}."
        if headings:
            message += f"\nCó vị trí thuộc nguồn {' / '.join(headings)}."
        warning = mapping_value_warning(self.snapshot, valid, field)
        if warning:
            message += f"\n{warning}"
        if excluded:
            details = "\n".join(f"{self._hit_description(span)} · {reason}" for span, reason in excluded.items())
            if not show_report(self, "Xác nhận phạm vi ánh xạ",
                               f"{message}\n\n{len(excluded)} vị trí bị loại\n{details}",
                               confirm=True, confirm_text=f"Ánh xạ {len(valid)} vị trí"):
                return
        elif (field.source != listed.source or headings or warning) and not self._ask(message):
            return
        owner = self.field_by_id.get(field.identity, listed)
        entry = _Mapping(owner.identity, field, accepted, edits, owner.formatter, False)
        mappings = list(self.confirmed)
        if update is None:
            mappings.append(entry)
        else:
            mappings[update] = entry
        proposed = tuple(edit for mapping in mappings if self._active(mapping.owner) for edit in mapping.edits)
        prepared = self._task("Đang kiểm tra ánh xạ trong bản sao Word…", prepare_word_mapping,
                              self.snapshot, proposed, self.declared)
        if prepared is False:
            self.word_index = None
            self._reset_word_search()
            self.feedback.setText("Tệp Word đã thay đổi hoặc không đọc được. Hãy mở lại tệp và tìm lại kết quả.")
            return
        if prepared is None:
            return
        self.prepared = prepared
        self._discard_word_candidate()
        self.hit_selection.clear()
        self.hit_excluded.clear()
        self.hit_explicit_scope = True
        self.hit_scope_all = False
        self._commit_mapping(entry, update, listed.identity, show_mapped=True)
        self.status.setText(f"Đã ánh xạ {len(valid)} vị trí cho {field.source}.")

    def remove_occurrence(self):
        occurrence = self.occurrences.get(self._selection())
        if occurrence and occurrence.editable and self._ask(f"Xóa {occurrence.raw} tại vị trí đã chọn?"):
            self._change_occurrence(occurrence, Field(""), "")

    def _change_occurrence(self, occurrence, field, value):
        if not occurrence.editable:
            raise ValueError("Vị trí Word cần xử lý bằng Microsoft Word.")
        span = occurrence.span
        previous = next((item for item in self.confirmed if item.owner == span), None)
        if previous is None and value == occurrence.raw:
            self.control_drafts.pop(span, None)
            self.control_baseline = self._control_state()
            self._update_dirty()
            return
        if any(overlaps(span, edit.span) for item in self.confirmed if item != previous for edit in item.edits):
            raise ValueError("Vùng chọn đã dùng trong một ánh xạ khác.")
        entry = _Mapping(span, field, Candidate((span,), occurrence.raw, mode="existing"),
                         (Edit(span, value, True),), "", False)
        if previous is None:
            self.confirmed.append(entry)
        else:
            self.confirmed[self.confirmed.index(previous)] = entry
        self.history.append((entry, previous, False))
        self.control_drafts.pop(span, None)
        self.redo_history.clear()
        self.update_preview({span.paragraph})
        self.refresh_fields(span)
        self.status.setText("Đã xác nhận thay đổi placeholder.")

    def undo(self):
        latest = next((index for index in range(len(self.history) - 1, -1, -1)
                       if self._active(self.history[index][0].owner)), None)
        if latest is None:
            return
        current, previous, skipped = action = self.history.pop(latest)
        self.redo_history.append(action)
        if previous is None:
            self.confirmed.remove(current)
        else:
            self.confirmed[self.confirmed.index(current)] = previous
        if skipped:
            self.skipped.add(current.owner)
        self.refresh_fields(previous.owner if previous else current.owner)
        self.update_preview({edit.span.paragraph for edit in current.edits})
        self.status.setText("Đã hoàn tác ánh xạ.")

    def redo(self):
        if not self.redo_history:
            return
        current, previous, _ = action = self.redo_history.pop()
        if previous is None:
            self.confirmed.append(current)
        else:
            self.confirmed[self.confirmed.index(previous)] = current
        self.history.append(action)
        self.skipped.discard(current.owner)
        self.refresh_fields(current.owner)
        self.update_preview({edit.span.paragraph for edit in current.edits})
        self.status.setText("Đã làm lại ánh xạ.")

    def toggle_skip(self):
        field = self.selected_field()
        if field is None:
            return
        identity = field.identity
        if identity in self.skipped:
            self.skipped.discard(identity)
        else:
            removed = [edit for mapping in self.confirmed if mapping.owner == identity for edit in mapping.edits]
            if removed and not self._ask("Bỏ qua trường này sẽ loại các ánh xạ của trường. Tiếp tục?"):
                return
            self.confirmed = [entry for entry in self.confirmed if entry.owner != identity]
            self.redo_history.clear()
            self._prune_history(lambda owner: owner != identity)
            self.skipped.add(identity)
            self.update_preview({edit.span.paragraph for edit in removed})
        self.refresh_fields()

    def _discard_word_candidate(self):
        candidate, self.word_candidate = self.word_candidate, None
        if candidate is None:
            return
        for index in range(1, self.positions.count()):
            if self.positions.itemData(index) is candidate:
                if index == self.positions.currentIndex():
                    self.positions.setCurrentIndex(0)
                self.positions.removeItem(index)
                break

    def _add_word_candidate(self):
        self.positions.addItem("Tìm kiếm", self.word_candidate)
        self.positions.setCurrentIndex(self.positions.count() - 1)

    def use_selection(self):
        requested = self.hit_selection | self.hit_excluded
        if not self.preview_navigation and (not requested or self.preview.textCursor().hasSelection()):
            self.choose_manual()
            return
        if not requested and self.hit_index >= 0 and not self.hit_explicit_scope:
            requested = {self.word_hits[self.hit_index]}
        if not requested:
            if self.hit_index >= 0:
                self.feedback.setText("Chọn kết quả hoặc bôi đen nội dung cần ánh xạ.")
            else:
                self.choose_manual()
            return
        self._discard_word_candidate()
        self.word_candidate = Candidate(tuple(sorted(requested)), "Tìm kiếm", mode="search")
        if self.selected_field() is not None:
            self._add_word_candidate()
        else:
            self.feedback.setText("Đã tiếp nhận vùng tìm kiếm. Chọn trường dữ liệu để tiếp tục.")

    def choose_manual(self):
        if self.snapshot is None:
            self.feedback.setText("Mở tệp Word trước khi chọn vị trí.")
            return
        if self.selected_field() is None:
            self.feedback.setText("Chọn một trường dữ liệu trước khi dùng vùng chọn.")
            return
        cursor = self.preview.textCursor()
        self._discard_word_candidate()
        self.positions.setCurrentIndex(0)
        # Mất vùng chọn sau khi điều hướng hoặc kết xuất lại bản xem trước.
        if not cursor.hasSelection() and self.preview_navigation:
            self.feedback.setText("Chưa có vùng chọn. Hãy bôi đen nội dung hoặc đặt con trỏ tại vị trí chèn.")
            return
        document = self.preview.document()
        block = document.findBlock(cursor.selectionStart())
        if not block.isValid() or not 0 <= block.blockNumber() < len(self.snapshot.locations):
            self.feedback.setText("Không xác định được vị trí trong DOCX. Hãy chọn lại trong bản xem trước.")
            return
        if cursor.selectionEnd() > block.position() + _utf16(block.text()):
            self.feedback.setText("Vùng chọn đi qua nhiều đoạn hoặc ô bảng. Hãy chọn từng vị trí.")
            return
        original = self.snapshot.locations[block.blockNumber()]
        display = block.text().encode("utf-16-le")
        try:
            start, end = (len(display[:2 * (position - block.position())].decode("utf-16-le"))
                          for position in (cursor.selectionStart(), cursor.selectionEnd()))
        except UnicodeDecodeError:
            self.feedback.setText("Chọn trọn vẹn ký tự trong vùng xem trước.")
            return
        paragraph = block.blockNumber()
        try:
            if self.view_mode.currentIndex() != 0:
                start, end = self._original_selection(paragraph, start, end)
            existing = any((start, end) == tag[:2] and original.text[start:end] == tag[2] for tag in original.tags)
            original.check(start, end, existing=existing)
        except ValueError as exc:
            self.feedback.setText(str(exc))
            return
        span = Span(paragraph, start, end)
        if self.manual is not None:
            for index in range(1, self.positions.count()):
                if self.positions.itemData(index) is self.manual:
                    self.positions.removeItem(index)
                    break
        prefix = " " if start == end and original.text[:start].endswith(":") else ""
        self.manual = Candidate((span,), "Chọn thủ công", mode="existing" if existing else "manual", prefix=prefix)
        self.positions.addItem(f"Chọn thủ công · {original.label}", self.manual)
        self.positions.setCurrentIndex(self.positions.count() - 1)

    def _original_selection(self, paragraph, start, end):
        delta = previous = 0
        selected = Span(paragraph, start, end)
        for edit in sorted(self.edits(), key=lambda item: item.span):
            span = edit.span
            if span.paragraph != paragraph:
                continue
            left = span.start + delta
            right = left + len(edit.value)
            if overlaps(selected, Span(paragraph, left, right)):
                raise ValueError("Vùng chọn đi qua thẻ đã chèn. Chọn vùng khác hoặc chuyển sang Bản gốc.")
            change = len(edit.value) - (span.end - span.start)
            delta += change
            if right <= start:
                previous += change
        return start - previous, end - previous

    def set_range(self):
        if not self.snapshot or not self.snapshot.locations:
            return
        try:
            source = record_name(self.source.currentText())
        except ValueError as exc:
            self.feedback.setText(str(exc))
            return
        key_name = source or "Thông tin chung"
        current = self.preview.textCursor().blockNumber() + 1
        dialog = QDialog(self)
        dialog.setWindowTitle(f"Phạm vi · {key_name}")
        layout = QFormLayout(dialog)
        labels = [f"{index + 1} · {location.label} · {location.text[:50]}"
                  for index, location in enumerate(self.snapshot.locations)]
        first, last = QComboBox(), QComboBox()
        for combo in (first, last):
            combo.setMinimumContentsLength(36)
            combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
            combo.addItems(labels)
        start, end = self.ranges.get(source, (current - 1, current - 1))
        first.setCurrentIndex(start)
        last.setCurrentIndex(end)
        clear = QCheckBox("Dùng phạm vi tự động")
        layout.addRow("Từ đoạn", first)
        layout.addRow("Đến đoạn", last)
        layout.addRow(clear)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addRow(buttons)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        if clear.isChecked():
            self.ranges.pop(source, None)
        else:
            start, end = first.currentIndex(), last.currentIndex()
            conflict = any(other != source and start <= stop and begin <= end
                           for other, (begin, stop) in self.ranges.items())
            existing = any(mapping.field.record == source
                           and any(not start <= edit.span.paragraph <= end for edit in mapping.edits)
                           for mapping in self.confirmed if mapping.owner in self.field_by_id)
            if start > end or conflict or existing:
                self.feedback.setText("Phạm vi bị đảo, chồng nguồn khác hoặc loại một ánh xạ đã xác nhận.")
                return
            self.ranges[source] = start, end
        self.analyze_fields()

    def copy_placeholder(self):
        if self.tag.text():
            raw = self.tag.text()
            body = tag_body(raw)
            QApplication.clipboard().setText(make_tag(body) if body else raw)
            self.status.setText("Đã sao chép placeholder.")

    def manage_aliases(self):
        dialog = AliasDialog(self, self.aliases)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.aliases = dialog.aliases
            if self.fields:
                self.analyze_fields()

    def go_to(self, index):
        block = self.preview.document().findBlockByNumber(index)
        if block.isValid():
            self.preview.setTextCursor(QTextCursor(block))
            self.preview_navigation = True
            self.preview.ensureCursorVisible()
            self._location()

    def go_to_span(self, span):
        block = self.preview.document().findBlockByNumber(span.paragraph)
        if block.isValid():
            cursor = QTextCursor(block)
            text = block.text()
            cursor.setPosition(block.position() + _utf16(text[:span.start]))
            cursor.setPosition(block.position() + _utf16(text[:span.end]), _CURSOR)
            self.preview.setTextCursor(cursor)
            self.preview_navigation = True
            self.preview.ensureCursorVisible()

    def _location(self):
        if self.snapshot:
            index = self.preview.textCursor().blockNumber()
            if index < len(self.snapshot.locations):
                self.location_label.setText(f"{index + 1} · {self.snapshot.locations[index].label}")

    def _preview_intervals(self, indexes=None):
        intervals = defaultdict(list)
        for index in range(len(self.snapshot.locations)) if indexes is None else indexes:
            location = self.snapshot.locations[index]
            for start, end, _, _, error, _ in location.tags:
                occurrence = self.occurrences.get(Span(index, start, end))
                color = "#ffd0d0" if error or occurrence and occurrence.message else "#c9eecf"
                intervals[index].append((start, end, None, color))
        for field, candidates in self.matches.items():
            for candidate in candidates:
                span = candidate.spans[0]
                if indexes is not None and span.paragraph not in indexes:
                    continue
                intervals[span.paragraph].append((span.start, span.end, None,
                                                 "#d8eafd" if len(candidates) == 1 and candidate.confidence >= 2
                                                 else "#ffebbd"))
        changes = defaultdict(list)
        for edit in self.edits():
            span = edit.span
            if indexes is not None and span.paragraph not in indexes:
                continue
            changes[span.paragraph].append(edit)
        for paragraph, edits in changes.items():
            confirmed = sorted(edits, key=lambda edit: edit.span)
            visible = []
            position = 0
            for segment in sorted(intervals[paragraph], key=lambda part: part[:2]):
                span = Span(paragraph, *segment[:2])
                while (position < len(confirmed) and confirmed[position].span.start < span.start
                       and confirmed[position].span.end <= span.start):
                    position += 1
                if position == len(confirmed) or not overlaps(confirmed[position].span, span):
                    visible.append(segment)
            visible.extend((edit.span.start, edit.span.end, edit.value if self.view_mode.currentIndex() else None,
                            "#c9eecf") for edit in confirmed)
            intervals[paragraph] = visible
        return intervals

    def _write_block(self, cursor, index, intervals):
        location = self.snapshot.locations[index]
        original = location.text.translate(str.maketrans("\n\r\u2028\u2029", "↵↵↵↵"))
        plain = QTextCharFormat()
        if location.style_id == "Title" or location.style_id.startswith("Heading"):
            plain.setFontWeight(QFont.Weight.Bold)
            plain.setFontPointSize(15 if location.style_id == "Title" else 11)
        position = 0
        for start, end, replacement, color in sorted(intervals, key=lambda part: part[:2]):
            if start < position:
                continue
            cursor.insertText(original[position:start], plain)
            colored = QTextCharFormat()
            colored.setForeground(QColor("#18283b"))
            colored.setBackground(QColor(color))
            cursor.insertText(original[start:end] if replacement is None else replacement, colored)
            position = end
        cursor.insertText(original[position:], plain)

    def render_preview(self):
        if self.snapshot is None:
            return
        old = self.preview.textCursor().blockNumber()
        self.preview.clear()
        cursor = self.preview.textCursor()
        intervals = self._preview_intervals()
        cursor.beginEditBlock()
        for index in range(len(self.snapshot.locations)):
            if index:
                cursor.insertBlock()
            self._write_block(cursor, index, intervals[index])
        cursor.endEditBlock()
        self.go_to(old)
        self._highlight_hits()

    def update_preview(self, indexes):
        self._discard_word_candidate()
        cursor = self.preview.textCursor()
        intervals = self._preview_intervals(indexes)
        cursor.beginEditBlock()
        try:
            for index in sorted(indexes):
                block = self.preview.document().findBlockByNumber(index)
                cursor.setPosition(block.position())
                cursor.movePosition(QTextCursor.MoveOperation.EndOfBlock, _CURSOR)
                cursor.removeSelectedText()
                self._write_block(cursor, index, intervals[index])
        finally:
            cursor.endEditBlock()
        self._refresh_hit_conflicts()

    def _report(self):
        if self.snapshot is None or not self.snapshot.report.readable:
            self.status.setText("Hãy mở một tài liệu Word đọc được trước.")
            return None
        edits = self.edits()
        if self.prepared is None or self.prepared.edits != edits:
            self.prepared = self._task("Đang kiểm tra biểu mẫu…", prepare_template, self.snapshot, edits, self.declared)
        return registry_report(self.prepared.report, self.window.field_catalog) if self.prepared else None

    def _unresolved(self, report):
        mapped = {mapping.owner for mapping in self.confirmed}
        return [field.source for field in self.fields
                if field.identity not in mapped | self.skipped and field.source not in report.scoped_fields]

    def _show_report(self, report):
        lines = ["\n".join(filter(None, (f"{issue.location} · {issue.message} {issue.raw}".strip(),
                                         f"Đề xuất: {issue.suggestion}" if issue.suggestion else "")))
                 for issue in report.issues]
        if unresolved := self._unresolved(report):
            lines.extend(("", "Trường chưa ánh xạ", *unresolved))
        if self.snapshot.warnings:
            lines.extend(("", *self.snapshot.warnings))
        if self.source_changes:
            lines.extend(("", "Đối chiếu nguồn", *self.source_changes))
        show_report(self, "Kiểm tra biểu mẫu", "\n".join(lines).strip() or "Biểu mẫu hợp lệ.")

    def check(self):
        if report := self._report():
            self._show_report(report)

    def configure_validation(self):
        report = self._report()
        if report is None:
            return
        if report.errors:
            self._show_report(report)
            return
        required, fields, shared = self.validation
        dialog = RequiredFieldsDialog(self, self.snapshot.source.name, report.scoped_fields,
                                      required, fields, allow_shared=shared)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.validation = dialog.selection
            self._update_dirty()
            self.status.setText("Cấu hình kiểm tra sẽ được ghi khi lưu biểu mẫu.")

    def save(self, *, as_new=False):
        if self.saving:
            return
        self.saving = True
        try:
            self._save(as_new=as_new)
        finally:
            self.saving = False

    def _save(self, *, as_new):
        if self._pending_controls():
            self._focus_pending_controls()
            self.feedback.setText("Xác nhận ánh xạ đang chỉnh sửa trước khi lưu.")
            return
        if self.analyzed_text != self.field_input.toPlainText() and not self.analyze_fields():
            return
        if self.issues:
            self.status.setText("Sửa các dòng được báo trong danh sách trường trước khi lưu.")
            self.show_field_issues()
            return
        pending = next((mapping for mapping in self.confirmed if mapping.owner in self.field_by_id
                        and self._pending_formatter(mapping)), None)
        if pending:
            self.search.clear()
            self.pending_only.setChecked(False)
            self._apply_filter(pending.owner)
            self.status.setText("Xác nhận lại formatter đã sửa trước khi lưu.")
            return
        report = self._report()
        if report is None:
            return
        if report.errors:
            self._show_report(report)
            return
        required, fields, shared = self.validation
        registry = self.window.field_catalog
        required = tuple(registry.required_names(dict.fromkeys(required), report.scoped_fields))
        fields = registry.required_names(fields, report.scoped_fields)
        stale_rules = (set(required) | fields.keys()) - set(report.scoped_fields)
        if stale_rules:
            self.feedback.setText("Cập nhật cấu hình kiểm tra cho các trường sau:\n" + "\n".join(sorted(stale_rules)))
            return
        unresolved = self._unresolved(report)
        if unresolved and not self._ask("Lưu biểu mẫu còn trường chưa ánh xạ?\n\n" + "\n".join(unresolved[:30])):
            return
        replacing = bool(self.template_name and not as_new)
        if not replacing and not report.scoped_fields and not self._ask("Biểu mẫu chưa có placeholder. Vẫn lưu bản sao?"):
            return
        try:
            allow_stale_copy = False
            if replacing:
                name = self.template_name
                if self.clean_state == self._state():
                    if self._task("Đang đối chiếu biểu mẫu…", source_unchanged, self.original):
                        self.status.setText("Biểu mẫu đã được lưu.")
                    else:
                        self.status.setText("Tệp trên đĩa đã thay đổi hoặc bị khóa. Hãy đọc lại tệp.")
                    return
                if not self._confirm_update(report):
                    return
            else:
                if as_new:
                    unchanged = self._task("Đang đối chiếu tệp Word…", source_unchanged, self.snapshot)
                    if unchanged is None or (not unchanged and not self._ask(
                        "Tệp trên đĩa đã đổi hoặc không thể đọc. Lưu bản mới từ phiên đang xem?"
                    )):
                        return
                    allow_stale_copy = not unchanged
                group = _group(self.window, tpl_group(self.template_name)) if as_new else _group(self.window)
                if group is None:
                    return
                stem, ok = QInputDialog.getText(self, "Lưu biểu mẫu", "Tên biểu mẫu",
                                               text=self.snapshot.source.stem + " - Biểu mẫu")
                if not ok:
                    return
                if not stem or stem.startswith("~$") or safe_filename(stem) != stem:
                    raise ValueError("Tên biểu mẫu không hợp lệ.")
                name = _name(group, stem + ".docx")
            target = tpl_path(name)
            store = self.window.store
            existing_settings = store.template_settings(name)
            if not replacing and any(value is not None for value in existing_settings.values()):
                raise ValueError("Tên biểu mẫu đã được sử dụng trong cấu hình. Hãy chọn tên khác.")
            settings = deepcopy(self.saved_settings or existing_settings)
            if not replacing or self.validation != self.clean_state[2]:
                required, fields = registry.encode_settings(required, fields, report.scoped_fields)
                settings = with_template_validation(settings, required, fields, shared)
            if self.template_name:
                settings["metadata"] = self.metadata or None
            transaction = TemplateSave(store, name, self.saved_settings if replacing else existing_settings, settings) if (
                replacing or any(value is not None for value in settings.values())
            ) else None
            publish = partial(publish_template, allow_stale_copy=allow_stale_copy, prepared=self.prepared,
                              transaction=transaction)
            if replacing:
                publish = partial(publish, original=self.original, backup_settings=self.saved_settings)
            saved = self._task("Đang lưu biểu mẫu…", publish, self.snapshot, self.edits(), self.declared, target,
                               self._version_dir() if replacing else None)
            if saved is None:
                return
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không lưu được biểu mẫu", file_error_message(exc))
            return
        self.window.settings.setValue(_ALIAS_SETTING, json.dumps(self.aliases, ensure_ascii=False))
        self.saved_name = name
        self.clean_state = self._state()
        self.template_saved.emit(name)
        if replacing and self.keep_open.isChecked():
            if self.load_source(target, after_save=True):
                self.status.setText(f"Đã cập nhật {name}.")
                return
        self.accept()

    def _confirm_update(self, report):
        lines = [self.template_name, "Phiên bản hiện tại sẽ được sao lưu trước khi cập nhật."]
        if self.original is not self.snapshot:
            lines.append(f"Cập nhật tài liệu nguồn từ {self.snapshot.source.name}.")
        if self.metadata != self.clean_state[-2]:
            lines.append("Cập nhật thông tin biểu mẫu và tên hiển thị của trường.")
        for edit in self.edits():
            span = edit.span
            location = self.snapshot.locations[span.paragraph]
            original = location.text[span.start:span.end]
            lines.append(f"{location.label} · {original or '(vị trí trống)'} → {edit.value or '(xóa)'}")
        if self.validation != self.clean_state[2]:
            lines.append("Cập nhật trường bắt buộc và kiểm tra dữ liệu.")
        removed = set(bind_report(self.original.report, self.declared).scoped_fields) - set(report.scoped_fields)
        if removed:
            lines.append("Trường không còn trong biểu mẫu: " + ", ".join(sorted(removed)))
        return show_report(self, "Xác nhận cập nhật biểu mẫu", "\n\n".join(lines), confirm=True,
                           confirm_text="Cập nhật", cancel_text="Tiếp tục chỉnh sửa")
