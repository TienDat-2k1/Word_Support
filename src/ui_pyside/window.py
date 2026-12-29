"""Giao diện hồ sơ, biểu mẫu và xuất Word bằng Qt Widgets."""
import sys
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from functools import partial
from pathlib import Path
from uuid import uuid4

from PySide6.QtCore import QByteArray, QEvent, QModelIndex, QSettings, QSignalBlocker, QSize, QStringListModel, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import QAction, QActionGroup, QDesktopServices, QFont, QKeySequence
from PySide6.QtWidgets import (
    QApplication, QComboBox, QCompleter, QDialog, QDockWidget, QFileDialog, QFrame, QGridLayout, QHBoxLayout,
    QHeaderView, QLabel, QLayout, QLineEdit, QListView, QListWidgetItem, QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar,
    QPushButton, QScrollArea, QSizePolicy, QSplitter, QToolButton, QTreeWidget, QTreeWidgetItem, QVBoxLayout, QWidget,
)

from src.config import APP_VERSION, BACKUP_DIR, DATA_FILE, FROZEN, LOGS_DIR, OUTPUT_DIR, TEMPLATE_DIR, WORK_DIR, prepare_workspace
from src.services.field_catalog_service import catalog_path
from src.services.form_layout import FormRepository, FormValidation
from src.services.placeholder_service import is_blank, split_record
from src.services.profile_identity import is_profile_cccd, profile_codes
from src.services.storage_service import Store
from src.services.task_service import TaskCancelled
from src.services.template_service import (
    load_template_catalog, pending_legacy_templates, template_digests, tpl_folder, tpl_group, tpl_path, validate_templates,
)
from src.ui_pyside import templates as template_actions
from src.ui_pyside.appearance import apply_palette, set_state, widget_styles
from src.ui_pyside.field_order import MULTILINE, PREFERRED_PAIRS, SHORT, business_rank, field_key, order_fields
from src.ui_pyside.icons import app_icon, icon
from src.ui_pyside.field_registry import FieldSync, RegistryDialog
from src.ui_pyside.form_renderer import (
    configure_editor, create_editor, field_card, label_position, place_group, plain_label,
    responsive_columns, set_editor_value,
)
from src.ui_pyside.messages import show_report
from src.ui_pyside.progress import ProgressDialog
from src.ui_pyside.record_model import RecordNames
from src.ui_pyside.selected_templates import SelectedTemplates
from src.ui_pyside.template_tree import TemplateTree
from src.utils.date_utils import is_date_field, normalize_date
from src.utils.file_utils import file_error_message
from src.utils.text_utils import fold


class FieldCompleter(QCompleter):
    def eventFilter(self, watched, event):
        if (event.type() == QEvent.Type.KeyPress and event.key() == Qt.Key.Key_Tab
                and event.modifiers() == Qt.KeyboardModifier.NoModifier):
            popup = self.popup()
            if popup.isVisible() and watched in (popup, self.widget()):
                index = popup.currentIndex()
                if not index.isValid():
                    index = popup.model().index(0, self.completionColumn())
                if index.isValid():
                    text = index.data(self.completionRole())
                    popup.hide()
                    self.activated[str].emit(text)
                    event.accept()
                    return True
        return super().eventFilter(watched, event)


class MainWindow(QMainWindow):
    field_registry_changed = Signal()

    def __init__(self, settings=None, *, store=None, template_root=None):
        app = QApplication.instance()
        # Kiểu vẽ Windows có thể chọn lại màu chữ của mục đang được chọn.
        if app.style().objectName() != "fusion":
            app.setStyle("Fusion")
        if sys.platform == "win32" and app.platformName() == "windows":
            app.setFont(QFont("Segoe UI", 9))
        super().__init__()
        if settings is None:
            settings = (QSettings(str(WORK_DIR / "settings.ini"), QSettings.Format.IniFormat)
                        if FROZEN else QSettings("WordSupport", "WordSupport"))
        self.settings = settings
        self.store = Store() if store is None else store
        self.form_repository = FormRepository(self.store.path.parent)
        self.form_groups = ()
        self.form_entries = {}
        self.form_headings = {}
        self.form_column_state = ()
        self.form_validation = None
        self.store.active_template_set = ""
        self.composition_open = False
        self.executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="word-support-qt")
        self.report_cache = {}
        self.catalog_loaded = False
        self.field_sync = FieldSync(self, tpl_folder() if template_root is None else template_root)
        self.field_catalog = self.field_sync.repo.registry
        self.store.field_registry = self.field_catalog
        self.field_sync.changed.connect(self._field_registry_updated)
        self.reports = {}
        self.template_items = {}
        self.template_groups = {}
        self.search_expansion = None
        self.template_keys = {}
        self.template_completion = {}
        self.selection_timer = QTimer(self)
        self.selection_timer.setSingleShot(True)
        self.selection_timer.timeout.connect(self._update_template_selection)
        self.validation_timer = QTimer(self)
        self.validation_timer.setSingleShot(True)
        self.validation_timer.setInterval(160)
        self.validation_timer.timeout.connect(self._flush_validation)
        self.validation_session = None
        self.changed_fields = set()
        self.field_feedback = {}
        self.field_marks = {}
        self.field_cards = {}
        self.field_labels = {}
        self.field_columns = 0
        self.paired_fields = set()
        self.field_spacer_row = 0
        self.short_fields = set()
        self.explicit_half_fields = set()
        self.field_order_mode = self.settings.value("window/fieldOrder", "business")
        self.field_sources = None
        self.field_plan = (), frozenset()
        self.touched_fields = set()
        self.field_layout_timer = QTimer(self)
        self.field_layout_timer.setSingleShot(True)
        self.field_layout_timer.timeout.connect(self._layout_fields)
        self.edits = {}
        self.record_index = None
        self.draft_values = {}
        self.saved = ("", {})
        self.setWindowTitle("Word Support")
        self.setWindowIcon(app_icon())
        screen = self.screen().availableGeometry()
        self.resize(min(1160, max(1, screen.width() - 32)),
                    min(730, max(1, screen.height() - 64)))
        self.legacy_template_count = QLabel()
        self.legacy_template_count.setToolTip("Mẫu .doc chưa có bản .docx cùng tên trong cùng thư mục.")
        self.statusBar().addPermanentWidget(self.legacy_template_count)
        self.legacy_template_count.hide()
        workspace = QLabel(f"Dữ liệu · {Path(WORK_DIR).name or WORK_DIR}")
        workspace.setTextFormat(Qt.TextFormat.PlainText)
        workspace.setToolTip(f"{WORK_DIR}\nBiểu mẫu · {TEMPLATE_DIR}")
        self.statusBar().addPermanentWidget(workspace)
        if APP_VERSION:
            self.statusBar().addPermanentWidget(QLabel(f"v{APP_VERSION}"))
        self._build_layout()
        self._build_toolbar()
        app.paletteChanged.connect(self._update_appearance_style)
        self.templates.currentItemChanged.connect(self._update_template_actions)
        self._update_record_list()
        if self.store.load_error:
            self.statusBar().showMessage("Lỗi đọc hồ sơ")
            self.save_action.setEnabled(False)
        geometry = self.settings.value("window/geometry")
        if isinstance(geometry, QByteArray):
            self.restoreGeometry(geometry)
        splitter_state = settings.value("window/recordSplitter")
        if isinstance(splitter_state, QByteArray):
            self.splitter.restoreState(splitter_state)
        self.resizeDocks([self.template_dock], [settings.value("window/templateWidth", int(self.width() * .35),
                                                              type=int)], Qt.Orientation.Horizontal)

    def _build_layout(self):
        self.search = QLineEdit(placeholderText="Tìm tên hoặc mã hồ sơ")
        self.search.setAccessibleName("Tìm tên hoặc mã hồ sơ")
        self.search.setToolTip("Tìm theo tên có dấu hoặc không dấu, CCCD hoặc mã tạm.")
        self.search.setClearButtonEnabled(True)
        self._add_search_icon(self.search)
        self.names = RecordNames(self)
        self.records = QListView()
        self.records.setUniformItemSizes(True)
        self.records.setAlternatingRowColors(True)
        self.records.setAccessibleName("Kết quả tìm hồ sơ")
        self.records.setModel(self.names)
        self.record_filter = self._choices("Lọc hồ sơ", [
            ("Tất cả hồ sơ", None), ("Có liên kết Excel", True), ("Không liên kết Excel", False),
        ])
        self.record_sort = self._choices("Sắp xếp hồ sơ", [
            ("Hồ sơ mới trước", "newest"), ("Thứ tự đã lưu", "stored"),
            ("Tên A–Z", "ascending"), ("Tên Z–A", "descending"),
        ])
        self.names.sort_by(self.record_sort.currentData())
        self.record_count = QLabel()
        self.record_count.setProperty("muted", True)
        self.record_filter.currentIndexChanged.connect(self._filter_records)
        self.record_sort.currentIndexChanged.connect(self._sort_records)
        self.search.textChanged.connect(self._filter_records)
        self.search.returnPressed.connect(self._open_first_result)
        move_to_list = self._action("Đi tới kết quả", self._focus_records, "Down")
        move_to_list.setShortcutContext(Qt.ShortcutContext.WidgetShortcut)
        self.search.addAction(move_to_list)
        self.records.clicked.connect(self._open_index)
        self.records.activated.connect(self._open_index)
        left = QWidget()
        left_layout = self._panel_layout(left)
        left_heading = self._heading_row("Hồ sơ đã lưu", "folder")
        left_heading.addWidget(self.record_count)
        left_layout.addLayout(left_heading)
        left_layout.addWidget(self.search)
        left_layout.addWidget(self.record_filter)
        left_layout.addWidget(self.record_sort)
        left_layout.addWidget(self.records)

        self.name = QLineEdit(placeholderText="Nhập tên hồ sơ")
        self.name.setAccessibleName("Tên hồ sơ")
        self.name.textChanged.connect(self._update_draft_status)
        self.name_error = QLabel()
        self.name_error.setProperty("validationError", True)
        self.name_error.setWordWrap(True)
        self.name_error.hide()
        self.hint = QLabel()
        self.hint.setWordWrap(True)
        self.hint.setText("Chọn biểu mẫu để hiện các trường cần nhập.")
        fields_widget = QWidget()
        fields_widget.setObjectName("fieldCanvas")
        self.fields = QGridLayout(fields_widget)
        self.fields.setContentsMargins(0, 2, 2, 2)
        self.fields.setHorizontalSpacing(10)
        self.fields.setVerticalSpacing(8)
        self.fields.setSizeConstraints(QLayout.SizeConstraint.SetDefaultConstraint,
                                       QLayout.SizeConstraint.SetMinimumSize)
        self.scroll = scroll = QScrollArea()
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setWidgetResizable(True)
        scroll.setWidget(fields_widget)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.viewport().installEventFilter(self)
        center = QWidget()
        center_layout = self._panel_layout(center)
        center_layout.setSpacing(5)
        heading = self._heading_row("Thông tin hồ sơ", "person")
        self.draft_badge = QLabel("Hồ sơ mới")
        self.draft_badge.setProperty("draftBadge", True)
        heading.addWidget(self.draft_badge)
        center_layout.addLayout(heading)
        name_label = QLabel("Tên hồ sơ")
        name_label.setBuddy(self.name)
        name_row = QHBoxLayout()
        name_row.addWidget(name_label)
        name_row.addWidget(self.name, 1)
        center_layout.addLayout(name_row)
        center_layout.addWidget(self.name_error)
        self.profile_details = QWidget()
        details_layout = QVBoxLayout(self.profile_details)
        details_layout.setContentsMargins(0, 0, 0, 0)
        details_layout.setSpacing(4)
        self.profile_code = QLabel()
        self.profile_code.setTextFormat(Qt.TextFormat.PlainText)
        self.profile_code.setProperty("muted", True)
        self.profile_code.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.profile_code.hide()
        details_layout.addWidget(self.profile_code)
        progress_row = QHBoxLayout()
        self.field_progress_label = QLabel("Không có trường bắt buộc")
        self.field_progress_label.setWordWrap(True)
        self.field_progress_label.setProperty("muted", True)
        self.field_percent = QLabel()
        self.field_percent.setProperty("muted", True)
        progress_row.addWidget(self.field_progress_label, 1)
        progress_row.addWidget(self.field_percent)
        details_layout.addLayout(progress_row)
        self.field_progress = QProgressBar()
        self.field_progress.setObjectName("fieldProgress")
        self.field_progress.setAccessibleName("Tiến độ trường bắt buộc")
        self.field_progress.setTextVisible(False)
        self.field_progress.hide()
        details_layout.addWidget(self.field_progress)
        self.field_order = self._choices("Thứ tự trường", [
            ("Theo bố cục nghiệp vụ", "business"), ("Theo thứ tự biểu mẫu", "template"),
            ("Theo danh mục trường Word", "catalog"),
        ])
        self.field_order.setCurrentIndex(max(0, self.field_order.findData(self.field_order_mode)))
        self.field_order_mode = self.field_order.currentData()
        self.field_order.currentIndexChanged.connect(self._change_field_order)
        details_layout.addWidget(self.field_order)
        self.profile_cases = QWidget()
        related = QVBoxLayout(self.profile_cases)
        related.setContentsMargins(0, 0, 0, 0)
        related.setSpacing(4)
        related_heading = QHBoxLayout()
        self.profile_cases_title = QLabel()
        self.profile_cases_title.setProperty("sectionHeading", True)
        related_heading.addWidget(self.profile_cases_title, 1)
        self.open_related_case = QPushButton("Mở vụ")
        self.open_related_case.clicked.connect(self._open_profile_case)
        related_heading.addWidget(self.open_related_case)
        related.addLayout(related_heading)
        self.profile_case_list = QTreeWidget()
        self.profile_case_list.setAccessibleName("Các vụ và vai trò của hồ sơ")
        self.profile_case_list.setHeaderLabels(["Mã vụ", "Tên vụ", "Vai trò trong vụ"])
        self.profile_case_list.setRootIsDecorated(False)
        self.profile_case_list.setUniformRowHeights(True)
        case_header = self.profile_case_list.header()
        case_header.setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        case_header.resizeSection(0, 90)
        case_header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        case_header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.profile_case_list.itemActivated.connect(self._open_profile_case)
        related.addWidget(self.profile_case_list)
        details_layout.addWidget(self.profile_cases)
        self.profile_cases.hide()
        center_layout.addWidget(self.profile_details)
        self.profile_details.hide()
        center_layout.addWidget(self.hint)
        center_layout.addWidget(scroll, 1)

        self.splitter = splitter = QSplitter()
        splitter.setChildrenCollapsible(False)
        splitter.setHandleWidth(6)
        splitter.addWidget(left)
        splitter.addWidget(center)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([250, 400])
        central = QWidget()
        central_layout = QHBoxLayout(central)
        central_layout.setContentsMargins(8, 8, 4, 8)
        central_layout.addWidget(splitter)
        self.setCentralWidget(central)

        self.templates = TemplateTree()
        self.templates.setMinimumHeight(96)
        self.templates.setAlternatingRowColors(True)
        self.templates.setHeaderLabels(["Tên tệp biểu mẫu", ""])
        self.templates.headerItem().setToolTip(1, "Trạng thái kiểm tra · Enter để xem chi tiết")
        self.templates.headerItem().setData(1, Qt.ItemDataRole.AccessibleTextRole, "Trạng thái kiểm tra")
        header = self.templates.header()
        header.setStretchLastSection(False)
        header.setMinimumSectionSize(0)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Fixed)
        self.templates.setColumnWidth(1, 32)
        self.templates.itemChanged.connect(self._schedule_template_selection)
        self.template_search = QLineEdit(placeholderText="Tìm mẫu hoặc nhóm")
        self.template_search.setAccessibleName("Tìm mẫu hoặc nhóm")
        self.template_search.setClearButtonEnabled(True)
        self._add_search_icon(self.template_search)
        self.template_filter = self._choices("Lọc biểu mẫu", [
            ("Tất cả mẫu", "all"), ("Mẫu đã chọn", "selected"), ("Mẫu có lỗi cấu trúc", "errors"),
        ])
        self.template_search.textChanged.connect(lambda: self._filter_templates(expand_matches=True))
        self.template_filter.currentIndexChanged.connect(self._filter_templates)
        panel = QWidget()
        panel_layout = self._panel_layout(panel)
        panel_layout.setSizeConstraints(QLayout.SizeConstraint.SetDefaultConstraint,
                                        QLayout.SizeConstraint.SetMinimumSize)
        set_row = QHBoxLayout()
        self.set_combo = QComboBox()
        self.set_combo.setAccessibleName("Bộ biểu mẫu theo quy trình")
        self.set_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.set_combo.setMinimumContentsLength(6)
        set_row.addWidget(self.set_combo, 1)
        self.set_menu_button = QToolButton()
        self.set_menu_button.setText("Bộ mẫu")
        self.set_menu_button.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        set_row.addWidget(self.set_menu_button)
        panel_layout.addLayout(set_row)
        self.set_notice = QLabel()
        self.set_notice.setWordWrap(True)
        self.set_notice.hide()
        panel_layout.addWidget(self.set_notice)
        panel_layout.addWidget(self.template_search)
        filters = QHBoxLayout()
        filters.addWidget(self.template_filter, 1)
        self.collapse_template_groups = QPushButton("Thu gọn")
        self.collapse_template_groups.setToolTip("Thu gọn hoặc mở rộng tất cả nhóm biểu mẫu")
        self.collapse_template_groups.clicked.connect(self._toggle_template_groups)
        filters.addWidget(self.collapse_template_groups)
        panel_layout.addLayout(filters)
        choices = QHBoxLayout()
        for label, state in (("Chọn tất cả", Qt.CheckState.Checked), ("Bỏ chọn", Qt.CheckState.Unchecked)):
            button = QPushButton(label)
            button.setToolTip("Chọn các mẫu khớp bộ lọc" if state == Qt.CheckState.Checked
                              else "Bỏ chọn tất cả biểu mẫu, kể cả mẫu đang ẩn")
            button.clicked.connect(lambda checked=False, state=state: self._set_template_checks(state))
            choices.addWidget(button)
        panel_layout.addLayout(choices)
        panel_layout.addWidget(self.templates, 1)
        self.delete_template_button = QPushButton("Xóa mẫu…")
        self.delete_template_button.setEnabled(False)
        self.delete_template_button.clicked.connect(self._delete_current_template)
        self.delete_template_button.setToolTip("Xóa tệp đang trỏ tới trong cây biểu mẫu.")
        panel_layout.addWidget(self.delete_template_button, 0, Qt.AlignmentFlag.AlignRight)
        selected_header = self._heading_row("Biểu mẫu đã chọn (0)", "layers")
        self.selected_template_heading = selected_header.itemAt(1).widget()
        panel_layout.addLayout(selected_header)
        self.selected_template_empty = QLabel("Chưa chọn biểu mẫu.")
        panel_layout.addWidget(self.selected_template_empty)
        self.selected_template_list = SelectedTemplates()
        self.selected_template_list.removeRequested.connect(self._uncheck_template)
        self.selected_template_list.setAccessibleName("Biểu mẫu đã chọn theo thứ tự xuất")
        self.selected_template_list.setAlternatingRowColors(True)
        self.selected_template_list.setUniformItemSizes(False)
        self.selected_template_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.selected_template_list.setResizeMode(QListView.ResizeMode.Adjust)
        self.selected_template_list.setTextElideMode(Qt.TextElideMode.ElideRight)
        self.selected_template_list.setMaximumHeight(self.fontMetrics().lineSpacing() * 5 + 8)
        self.selected_template_list.hide()
        panel_layout.addWidget(self.selected_template_list)
        self.templates.fileDoubleClicked.connect(lambda name: template_actions.open_template(self, name))
        self.templates.statusActivated.connect(self._inspect_template_status)
        self.template_dock = QDockWidget("Biểu mẫu Word", self)
        panel_scroll = QScrollArea()
        panel_scroll.setFrameShape(QFrame.Shape.NoFrame)
        panel_scroll.setWidgetResizable(True)
        panel_scroll.setMinimumSize(0, 0)
        panel_scroll.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Ignored)
        panel_scroll.setWidget(panel)
        self.template_dock.setWidget(panel_scroll)
        self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.template_dock)
        self.templates.itemExpanded.connect(self._update_group_button)
        self.templates.itemCollapsed.connect(self._update_group_button)

    @staticmethod
    def _add_search_icon(entry):
        action = QAction(icon("search"), "", entry)
        entry.addAction(action, QLineEdit.ActionPosition.LeadingPosition)

    @staticmethod
    def _panel_layout(panel):
        panel.setProperty("panel", True)
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(6)
        return layout

    def _heading_row(self, title, glyph):
        row = QHBoxLayout()
        image = QLabel()
        image.setPixmap(icon(glyph).pixmap(QSize(16, 16), self.devicePixelRatioF()))
        row.addWidget(image)
        row.addWidget(self._heading(title))
        row.addStretch(1)
        return row

    @staticmethod
    def _heading(text):
        label = QLabel(text)
        label.setProperty("sectionHeading", True)
        font = label.font()
        font.setWeight(QFont.Weight.DemiBold)
        if font.pointSizeF() > 0:
            font.setPointSizeF(font.pointSizeF() + 2)
        elif font.pixelSize() > 0:
            font.setPixelSize(font.pixelSize() + 3)
        label.setFont(font)
        return label

    @staticmethod
    def _choices(label, options):
        combo = QComboBox()
        combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        combo.setMinimumContentsLength(8)
        combo.setAccessibleName(label)
        combo.setToolTip(label)
        for title, value in options:
            combo.addItem(title, value)
        return combo

    def _action(self, text, callback, shortcut=None, glyph=None, color=None):
        action = QAction(text, self)
        if shortcut:
            action.setShortcut(QKeySequence(shortcut))
        if glyph is not None:
            action.setIcon(icon(glyph, color) if color else icon(glyph))
        action.setToolTip(f"{text} ({shortcut})" if shortcut else text)
        action.triggered.connect(lambda checked=False: callback())
        return action

    def _build_toolbar(self):
        bar = self.addToolBar("Hồ sơ và biểu mẫu")
        bar.setObjectName("mainActions")
        bar.setMovable(False)
        bar.setIconSize(QSize(16, 16))
        bar.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        records = self.menuBar().addMenu("Hồ sơ")
        cases = self.menuBar().addMenu("Vụ việc / Vụ án")
        open_cases = self._action("Vụ việc / Vụ án", self._show_cases, glyph="folder", color="#175A9D")
        cases.addAction(open_cases)
        templates = self.menuBar().addMenu("Biểu mẫu")
        data = self.menuBar().addMenu("Dữ liệu")
        self.save_action = self._action("Lưu hồ sơ", self.save_record, "Ctrl+S", "save")
        self.completion_action = self._action("Cần hoàn tất (0)", self._show_completion)
        self.completion_action.setEnabled(False)
        self.export_action = export_action = self._action("Xuất Word…", self.export, "Ctrl+E", "word", "#175A9D")
        records.addAction(self._action("Tìm hồ sơ", self.search.setFocus, "Ctrl+O"))
        for action in (self._action("Hồ sơ mới", self.new_record, "Ctrl+N", "new"),
                       self.save_action, export_action,
                       self._action("Nhập Excel/CSV…", self._import_records, "Ctrl+I", "folder", "#A96609")):
            records.addAction(action)
            if action is not self.save_action:
                bar.addAction(action)
        export_button = bar.widgetForAction(export_action)
        export_button.setProperty("primaryAction", True)
        export_button.setIcon(icon("word", "#FFFFFF"))
        records.addAction(self.completion_action)
        records.addAction(self._action("Xóa hồ sơ", self.delete_record))
        records.addAction(self._action("Cấu hình trường nhập…", self._configure_profile_fields))
        records.addAction(self._action("Tạo tệp Excel mẫu…", self._make_sample))
        update_excel = self._action("Xuất cập nhật Excel…", self._export_xlsx, glyph="excel", color="#15803D")
        records.addAction(update_excel)
        records.addAction(self._action("Xuất toàn bộ hồ sơ ra Excel…", self._export_all_records))
        composition = records.addMenu("Phiên soạn hồ sơ")
        composition.addAction(self._action("Lưu phiên…", self._save_composition))
        self.open_composition_action = self._action("Mở phiên đã lưu…", self._open_composition)
        self.open_composition_action.setEnabled(self.store.composition_session is not None)
        composition.addAction(self.open_composition_action)
        self.close_composition_action = self._action("Đóng phiên", self._close_composition)
        self.close_composition_action.setEnabled(False)
        composition.addAction(self.close_composition_action)
        records.addAction(self._action("Chuyển vùng", self._cycle_focus, "F6"))
        records.addAction(self._action("Về vùng trước", lambda: self._cycle_focus(-1), "Shift+F6"))
        for title, callback in (
            ("Thêm biểu mẫu…", self.add_template),
            ("Đồng bộ sang Docx", lambda: template_actions.sync_legacy_templates(self)),
            ("Mở để chỉnh sửa", self._open_current_template),
            ("Đổi tên mẫu…", lambda: template_actions.rename_template(self, self._current_template())),
            ("Chuyển nhóm…", lambda: template_actions.move_template(self, self._current_template())),
            ("Kiểm tra biểu mẫu đang chọn…", lambda: template_actions.check_templates(self)),
            ("Kiểm tra toàn bộ biểu mẫu…", lambda: template_actions.check_templates(self, all_templates=True)),
            ("Thiết kế trường nhập của mẫu…", self._configure_template_form),
            ("Cú pháp và định dạng placeholder…", self._show_formatter_help),
            ("Mở thư mục chứa mẫu", lambda: template_actions.open_template_folder(self, self._current_template())),
            ("Mở thư mục biểu mẫu", lambda: template_actions.open_template_folder(self)),
            ("Sao lưu biểu mẫu và hồ sơ…", self._save_backup),
        ):
            templates.addAction(self._action(title, callback))
        self.delete_template_action = self._action("Xóa mẫu…", self._delete_current_template)
        self.delete_template_action.setEnabled(False)
        templates.addAction(self.delete_template_action)
        self.required_fields_action = self._action("Trường bắt buộc của mẫu…", self._configure_required_fields)
        self.required_fields_action.setEnabled(False)
        templates.addAction(self.required_fields_action)
        templates.addAction(self._action("Làm mới mẫu", self.refresh_templates, "F5"))
        templates.addAction(self._action("Mở danh mục trường Word…", self._open_field_catalog))
        sets = templates.addMenu("Bộ biểu mẫu theo quy trình")
        sets.addAction(self._action("Tạo bộ…", self._edit_template_set))
        self.edit_set_action = self._action("Sửa bộ đang chọn…",
                                           lambda: self._edit_template_set(self.store.active_template_set))
        self.delete_set_action = self._action("Xóa bộ đang chọn…", self._delete_template_set)
        sets.addActions([self.edit_set_action, self.delete_set_action])
        self.set_menu_button.setMenu(sets)
        self._reload_template_sets()
        self.set_combo.currentIndexChanged.connect(self._choose_template_set)
        template_panel = self.template_dock.toggleViewAction()
        template_panel.setIcon(icon("layers"))
        templates.addAction(template_panel)
        data.addAction(self._action("Tạo bản sao lưu…", self._save_backup))
        data.addAction(self._action("Khôi phục từ bản sao…", self._restore_backup))
        data.addAction(self._action("Danh mục trường…", self._show_field_registry))
        data.addAction(self._action("Thiết kế giao diện nhập liệu…", self._configure_profile_fields))

        appearance = self.menuBar().addMenu("Giao diện")
        self.profile_details_action = QAction("Hiện chi tiết hồ sơ", self, checkable=True)
        self.profile_details_action.toggled.connect(self.profile_details.setVisible)
        appearance.addAction(self.profile_details_action)
        appearance.addSeparator()
        theme_group = QActionGroup(self)
        saved_theme = self.settings.value("appearance/theme", "system", type=str)
        themes = {"system": ("Theo hệ thống", Qt.ColorScheme.Unknown),
                  "light": ("Sáng", Qt.ColorScheme.Light),
                  "dark": ("Tối", Qt.ColorScheme.Dark)}
        saved_theme = saved_theme if saved_theme in themes else "system"
        for key, (title, scheme) in themes.items():
            action = self._action(title, lambda key=key, scheme=scheme: self._choose_theme(key, scheme))
            action.setCheckable(True)
            theme_group.addAction(action)
            appearance.addAction(action)
            action.setChecked(key == saved_theme)
        self._apply_theme(themes[saved_theme][1])

    def _import_records(self):
        from src.ui_pyside.import_dialog import import_records

        import_records(self)

    def _make_sample(self):
        from src.ui_pyside.import_dialog import make_sample

        make_sample(self)

    def _export_xlsx(self):
        from src.ui_pyside.xlsx_dialog import export_xlsx

        export_xlsx(self)

    def _export_all_records(self):
        from src.ui_pyside.xlsx_dialog import export_all_records

        export_all_records(self)

    def _show_formatter_help(self):
        from src.services.formatter_registry import FORMATTERS

        groups = ("Ngày tháng", "Số và tiền", "Thời gian", "Văn bản")
        lines = ["{{Trường [phép tính] | định dạng 1 | định dạng 2}}",
                 "{{today +7d | longday | capitalize}}",
                 "{{Ngày tiếp nhận +1m | longday}}",
                 "{{Họ và tên | trim | title}}",
                 "Đơn vị d, w, m, y dùng cho ngày, tuần, tháng, năm. Mặc định là d."]
        for kind, group in zip(("date", "number", "time", "text"), groups, strict=True):
            lines.extend(("", group))
            lines.extend(f"{name}    →    {formatter.example}"
                         + (f"    ({formatter.syntax})" if formatter.syntax else "")
                         for name, formatter in FORMATTERS.items()
                         if ("date" if formatter.date_parts else formatter.value_type) == kind)
        show_report(self, "Cú pháp và định dạng placeholder", "\n".join(lines))

    def _save_backup(self):
        from src.ui_pyside.backup_dialog import save_backup

        save_backup(self)

    def _restore_backup(self):
        from src.ui_pyside.backup_dialog import restore_from_backup

        restore_from_backup(self)

    def _choose_theme(self, key, scheme):
        self._apply_theme(scheme)
        self.settings.setValue("appearance/theme", key)

    def _apply_theme(self, scheme):
        apply_palette(QApplication.instance(), scheme)
        self._update_appearance_style()

    def _update_appearance_style(self):
        style = widget_styles(QApplication.palette())
        if self.styleSheet() != style:
            self.setStyleSheet(style)

    def _cycle_focus(self, step=1):
        focused = self.focusWidget()
        if (focused in (self.search, self.records, self.record_filter, self.record_sort)
                or (focused and self.records.isAncestorOf(focused))):
            current = 0
        elif focused and self.template_dock.isAncestorOf(focused):
            current = 2
        else:
            current = 1
        target = (current + step) % 3
        if target == 2:
            self.template_dock.show()
        (self.search, self.name, self.template_search)[target].setFocus()

    def _run_task(self, label, function, *args, stop_after_file=False, cancellable=True):
        dialog = ProgressDialog(self, self.executor, label, function, args, stop_after_file, cancellable)
        try:
            return dialog.result_value()
        finally:
            dialog.deleteLater()

    def _filter_records(self):
        self.names.filter(self.search.text(), self.record_filter.currentData())
        self._update_record_results()

    def _sort_records(self):
        self.names.sort_by(self.record_sort.currentData())
        self._update_record_results()

    def _update_record_list(self):
        self.declared_record_fields = None
        affected = [name for name, report in self.reports.items() if report.ambiguous]
        if affected:
            self._update_template_statuses(self.template_completion, affected)
            if self.template_filter.currentData() == "errors":
                self._filter_templates()
        records = self.store.record_sources()
        self.profile_codes = profile_codes(records, self.field_catalog)
        def identifiers(record):
            code = self.profile_codes[record["profile_id"]]
            cccd = (value for field, value in record["values"].items() if is_profile_cccd(field, self.field_catalog))
            return " ".join((code, *cccd))

        self.names.refresh(records, search_label=identifiers)
        self._update_record_results()
        self._update_profile_cases()

    def _update_profile_cases(self):
        self.profile_case_list.clear()
        if self.record_index is None:
            self.profile_code.hide()
            self.profile_cases.hide()
            return
        profile_id = self.store.records[self.record_index].get("profile_id")
        code = self.profile_codes.get(profile_id)
        self.profile_code.setText(f"Mã hồ sơ · {code}" if code else "")
        self.profile_code.setVisible(bool(code))
        cases = self.store.cases_for_profile(profile_id)
        for case_id, case in sorted(cases, key=lambda entry: entry[1]["code"].casefold()):
            item = QTreeWidgetItem(self.profile_case_list, [
                case["code"], case["name"], case["participants"][profile_id],
            ])
            item.setData(0, Qt.ItemDataRole.UserRole, case_id)
        self.profile_cases_title.setText(f"Vụ tham gia ({len(cases)})")
        if cases:
            self.profile_case_list.setCurrentItem(self.profile_case_list.topLevelItem(0))
            header = self.profile_case_list.header()
            rows = min(len(cases), 3)
            self.profile_case_list.setFixedHeight(header.sizeHint().height()
                                                  + rows * self.profile_case_list.sizeHintForRow(0) + 6)
        self.profile_case_list.setVisible(bool(cases))
        self.open_related_case.setVisible(bool(cases))
        self.profile_cases.setVisible(bool(cases))

    def _open_profile_case(self):
        item = self.profile_case_list.currentItem()
        if item:
            self._show_cases(item.data(0, Qt.ItemDataRole.UserRole))

    def _show_cases(self, case_id=None):
        from src.ui_pyside.cases import CasesDialog

        dialog = CasesDialog(self, self.store, self._open_case_profile, case_id)
        try:
            dialog.exec()
        finally:
            dialog.deleteLater()
            self._update_profile_cases()

    def _open_case_profile(self, profile_id):
        for index, record in enumerate(self.store.records):
            if record.get("profile_id") == profile_id:
                if index == self.record_index:
                    return True
                if self._can_leave():
                    self._load_draft(index)
                    return True
                return False
        return False

    def _update_record_results(self):
        visible, total = self.names.rowCount(), len(self.store.records)
        count = f"{total:,} hồ sơ" if visible == total else f"{visible:,}/{total:,} hồ sơ"
        self.record_count.setText(count.replace(",", "."))
        self._sync_record_selection()

    def _sync_record_selection(self):
        index = QModelIndex()
        if self.record_index is not None:
            index = self.names.index_for_record(self.record_index)
        self.records.setCurrentIndex(index)
        if not index.isValid():
            self.records.clearSelection()

    def _focus_records(self):
        if self.names.rowCount():
            if not self.records.currentIndex().isValid():
                self.records.setCurrentIndex(self.names.index(0, 0))
            self.records.setFocus()

    def _open_first_result(self):
        if self.names.rowCount():
            self._open_index(self.names.index(0, 0))

    def _open_index(self, index):
        if not index.isValid():
            return
        row = self.names.source_row(index)
        if row == self.record_index:
            return
        if not self._can_leave():
            self._sync_record_selection()
            return
        self._load_draft(row)

    def _load_draft(self, index):
        self.touched_fields.clear()
        self.record_index = index
        record = self.store.records[index] if index is not None else {"name": "", "values": {}}
        self.name.setText(record["name"])
        self.draft_values = dict(record["values"])
        self.saved = (record["name"].strip(), dict(record["values"]))
        self._render_fields(apply_defaults=index is None)
        self.scroll.verticalScrollBar().setValue(0)
        self._sync_record_selection()
        self._update_profile_cases()
        self.name.setFocus()

    def new_record(self):
        if self._can_leave():
            self._load_draft(None)

    def _snapshot(self):
        return self.name.text().strip(), dict(self.draft_values)

    def _update_draft_status(self):
        self.name_error.hide()
        draft = self.name.text().strip(), self.draft_values
        dirty = draft != self.saved
        saved = self.record_index is not None and not dirty
        self.draft_badge.setText("Đã lưu" if saved else "Chưa lưu" if dirty else "Hồ sơ mới")
        set_state(self.draft_badge, "saved", saved)
        if dirty:
            self.statusBar().showMessage("Hồ sơ có thay đổi chưa lưu")
        else:
            self.statusBar().clearMessage()

    def _field_changed(self, field, value):
        if value:
            self.draft_values[field] = value
        else:
            self.draft_values.pop(field, None)
        self.changed_fields.add(field)
        self.touched_fields.add(field)
        self.validation_timer.start()
        self._update_draft_status()

    def _edit_field_changed(self, field, value):
        if is_profile_cccd(field, self.field_catalog):
            self._cccd_changed(field, value)
        else:
            self._field_changed(field, value)

    def _cccd_changed(self, field, value):
        previous = self.draft_values.get(field, "")
        registry = self.field_catalog
        source = registry.resolve(field)
        self._field_changed(field, value)
        for alias, entry in self.edits.items():
            if alias == field or not is_profile_cccd(alias, registry):
                continue
            target = registry.resolve(alias)
            if target and source != target:
                continue
            multiline = isinstance(entry, QPlainTextEdit)
            current = entry.toPlainText() if multiline else entry.text()
            if current == value or current and current != previous:
                continue
            with QSignalBlocker(entry):
                if multiline:
                    entry.setPlainText(value)
                else:
                    entry.setText(value)
            self._field_changed(alias, value)

    def _can_leave(self):
        if self._snapshot() == self.saved:
            return True
        buttons = QMessageBox.StandardButton
        answer = QMessageBox.question(self, "Hồ sơ chưa lưu", "Bạn có muốn lưu thay đổi?",
                                      buttons.Save | buttons.Discard | buttons.Cancel, buttons.Cancel)
        if answer == buttons.Save:
            return self.save_record()
        return answer == buttons.Discard

    def save_record(self, silent=False):
        name, values = self._snapshot()
        if not name:
            name = (self.field_catalog.value(values, "Họ và tên") or "").strip()
            name = name or next((value.strip() for field, value in values.items()
                                 if value.strip() and fold(field) in ("ho va ten", "ho ten")), "")
            name = name or next((value.strip() for value in values.values() if value.strip()), "")
        if not name:
            if not silent:
                self.name_error.setText("Nhập tên hoặc thông tin hồ sơ trước khi lưu.")
                self.name_error.show()
                self.name.setFocus()
            return False
        values = {field: normalize_date(value) if is_date_field(field) or
                  getattr(self.edits.get(field), "form_date_input", False) else value
                  for field, value in values.items()}
        index = self.record_index
        previous_name = self.store.records[index]["name"] if index is not None else None
        if name != previous_name and name in self.store.names():
            if silent:
                return False
            buttons = QMessageBox.StandardButton
            if index is not None:
                self.name_error.setText("Tên này đã được dùng. Hãy chọn tên khác.")
                self.name_error.show()
                self.name.setFocus()
                return False
            if QMessageBox.question(self, "Tên đã tồn tại", f"Cập nhật hồ sơ “{name}”?",
                                    buttons.Yes | buttons.No, buttons.No) != buttons.Yes:
                return False
            index = self.store.names().index(name)
            values = {**self.store.records[index]["values"], **values}
        try:
            record = {"name": name, "values": values}
            if index is None:
                record["profile_id"] = uuid4().hex
            self.record_index = self._run_task("Đang lưu hồ sơ…", self.store.save_record,
                                               record, index, cancellable=False)
        except (OSError, ValueError) as exc:
            if not silent:
                QMessageBox.warning(self, "Không lưu được hồ sơ", file_error_message(exc))
            return False
        self.name.setText(name)
        self.draft_values = values
        self.saved = (name, dict(values))
        self._update_record_list()
        if index is None and self.record_sort.currentData() == "newest" and self.records.currentIndex().isValid():
            self.records.scrollToTop()
        self._render_fields()
        self.statusBar().showMessage(f"Đã lưu hồ sơ “{name}”")
        return True

    def delete_record(self):
        index = self.record_index
        if index is None:
            QMessageBox.information(self, "Chưa mở hồ sơ", "Mở một hồ sơ trước khi xóa.")
            return
        name = self.store.records[index]["name"]
        profile_id = self.store.records[index].get("profile_id")
        linked_cases = self.store.cases_for_profile(profile_id)
        detail = f"Xóa “{name}” và bản nháp đang mở?"
        if linked_cases:
            detail += f" Thao tác này cũng gỡ liên kết hồ sơ khỏi {len(linked_cases)} vụ."
        buttons = QMessageBox.StandardButton
        if QMessageBox.question(self, "Xóa hồ sơ", detail,
                                buttons.Yes | buttons.No, buttons.No) != buttons.Yes:
            return
        try:
            self._run_task("Đang xóa hồ sơ…", self.store.delete_record, index, cancellable=False)
        except OSError as exc:
            QMessageBox.warning(self, "Không xóa được hồ sơ", file_error_message(exc))
            return
        self._load_draft(None)
        self._update_record_list()
        self.statusBar().showMessage("Đã xóa hồ sơ")

    def declared_fields(self):
        if self.declared_record_fields is None:
            self.declared_record_fields = {field for record in self.store.records for field in record["values"]}
        required = {
            field for fields in self.store.template_required_fields.values() for field in fields if not split_record(field)[0]
        }
        preferences = {self.field_catalog.canonical(field) for field in self.store.field_preferences}
        return (self.declared_record_fields | self.draft_values.keys() | preferences
                | set(self.field_catalog.fields) | required)

    def known_fields(self):
        from src.services.template_validation_service import bind_report

        declared = self.declared_fields()
        from_templates = (field for report in self.reports.values()
                          for field in bind_report(report, declared).profile_fields)
        return self.field_catalog.choices(from_templates)

    def field_choices(self):
        known = self.known_fields()
        extra = sorted(self.declared_fields() - set(known), key=lambda field: (fold(field), field))
        return self.field_catalog.choices((*known, *extra))

    def _show_field_registry(self):
        dialog = RegistryDialog(self)
        dialog.exec()
        dialog.deleteLater()

    def _field_registry_updated(self):
        registry = self.field_sync.repo.registry
        if registry is self.field_catalog:
            return
        definitions_changed = self.field_catalog.definitions != registry.definitions
        self.field_catalog = registry
        self.store.field_registry = registry
        if definitions_changed:
            self._update_record_list()
        self._render_fields()
        self._update_template_statuses(self.template_completion)
        self.field_registry_changed.emit()

    def _configure_profile_fields(self):
        self._open_form_designer()

    def _configure_template_form(self):
        if name := self._current_template():
            self._open_form_designer(name)
        else:
            QMessageBox.information(self, "Cấu hình trường nhập", "Chọn một biểu mẫu Word trong danh sách.")

    def _open_form_designer(self, template_name="", report=None, parent=None):
        from src.ui_pyside.form_designer import FormDesigner

        self.form_repository.reload()
        dialog = FormDesigner(self, template_name, report)
        if parent is not None:
            dialog.setParent(parent, dialog.windowFlags())
        try:
            dialog.exec()
        finally:
            dialog.deleteLater()
            self._render_fields(preserve_order=False)

    def _configure_legacy_profile_fields(self, parent=None):
        from src.ui_pyside.field_preferences import FieldPreferencesDialog

        dialog = FieldPreferencesDialog(parent or self, self.field_choices(), self.field_catalog, self.store)
        try:
            if dialog.exec() == QDialog.DialogCode.Accepted:
                self._render_fields(preserve_order=False)
        finally:
            dialog.deleteLater()

    def _rename_form_target(self, scope, old, new):
        try:
            self.form_repository.rename_target(scope, old, new)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Cấu hình trường nhập", file_error_message(exc))

    def _open_field_catalog(self):
        try:
            path = catalog_path(tpl_folder())
            opened = path.is_file() and not path.is_symlink() and QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))
        except OSError:
            opened = False
        if not opened:
            QMessageBox.warning(self, "Danh mục trường Word", "Không mở được tệp danh mục trường.")

    def template_fields(self):
        from src.services.template_validation_service import bind_report

        declared = self.declared_fields()
        return list(dict.fromkeys(field for name in self.selected_templates()
                                  for field in bind_report(self.reports[name], declared).profile_fields))

    def _current_template(self):
        item = self.templates.currentItem()
        return item.data(0, Qt.ItemDataRole.UserRole) if item and not item.isHidden() else None

    def _update_template_actions(self):
        has_file = bool(self._current_template())
        self.delete_template_button.setEnabled(has_file)
        self.delete_template_action.setEnabled(has_file)
        name = self._current_template()
        self.required_fields_action.setEnabled(bool(name and self.reports[name].checked
                                                   and self.reports[name].readable and not self.store.load_error))

    def _configure_required_fields(self, name=None, report=None):
        from src.services.template_validation_service import bind_report
        from src.ui_pyside.required_fields import RequiredFieldsDialog

        if report is None:
            name = self._current_template()
            if not name or not self.required_fields_action.isEnabled():
                return
            report = bind_report(self.reports[name], self.declared_fields())
        present = report.scoped_fields
        required = self.field_catalog.required_names(dict.fromkeys(self.store.template_required_fields.get(name, ())), present)
        configured = self.field_catalog.required_names(self.store.validation_for(name), present)
        dialog = RequiredFieldsDialog(self, name, present, required, configured,
                                      allow_shared=self.store.template_validation.get(name, {}).get("allow_shared_records", False))
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        try:
            required, fields, shared = dialog.selection
            required, fields = self.field_catalog.encode_settings(required, fields, present)
            self.store.save_template_validation(name, required, fields, shared)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không lưu được trường bắt buộc", file_error_message(exc))
            return
        self._rebuild_validation()

    def _rebuild_validation(self):
        from src.services.validation_session import ValidationSession

        self.validation_timer.stop()
        self.changed_fields.clear()
        self.validation_session = ValidationSession(self.reports, self.selected_templates(), self.store.active_validation(),
                                                    self.draft_values, self.declared_fields(), self.field_catalog)
        self.form_validation = self._form_validation(self.selected_templates())
        session = self.validation_session
        self.required_completion = {field: False for field, rules in session.rules.items()
                                    if session.selected.intersection(rules)}
        self.form_required_completion = {}
        self._render_validation(self.edits)

    def _form_validation(self, names):
        from src.services.template_validation_service import bind_report

        registry = self.field_catalog
        library = self.form_repository.library
        if not library.active:
            return None
        declared = self.declared_fields()
        fields = {
            name: {registry.identity(field)[1]: field for field in bind_report(report, declared).fields}
            for name in names if (report := self.reports.get(name))
        }
        return FormValidation(library, registry, names, self.store.active_template_set, fields)

    def _flush_validation(self):
        if not self.changed_fields or self.validation_session is None:
            return
        self.validation_timer.stop()
        affected = self.validation_session.update(self.changed_fields, self.draft_values)
        self.changed_fields.clear()
        self._render_validation(affected)

    def _render_validation(self, fields):
        session = self.validation_session
        registry = self.field_catalog
        index = registry.value_index(self.draft_values)
        edit_index = registry.value_index(self.edits)
        edited = set(fields)
        candidates = defaultdict(set)
        for name in (*session.rules, *session.triggered, *edited):
            key = registry.storage_key(self.draft_values, name, index=index)
            if key not in self.edits:
                key = registry.storage_key(self.edits, key, index=edit_index)
            candidates[key].add(name)
        for field, entry in self.edits.items():
            names = candidates[field] | {field}
            if edited.isdisjoint(names):
                continue
            label = self.field_feedback[field]
            value = self.draft_values.get(field)
            results = {name: session.feedback(name, value) for name in sorted(names)}
            messages = dict.fromkeys(message for message, _ in results.values() if message)
            if (definition := registry.resolve(field)) and (message := definition.validate(value)):
                messages[message] = None
                data_error = True
            else:
                data_error = False
            form_required, form_errors = (self.form_validation.profile(field, value)
                                          if self.form_validation else (False, ()))
            if form_required or form_errors:
                messages.pop("Không bắt buộc", None)
            messages.update(dict.fromkeys(form_errors))
            data_error |= bool(form_errors)
            message = "\n".join(messages)
            error = data_error or any(flag for _, flag in results.values())
            visible_error = error and (not names.isdisjoint(session.conflicts) or (
                not entry.hasFocus() and (field in self.touched_fields or not is_blank(value))))
            required_names = names.intersection(self.required_completion)
            required = bool(required_names) or form_required
            valid = required and not is_blank(value) and not error
            for name in required_names:
                self.required_completion[name] = not is_blank(value) and not results[name][1] and not data_error
            if form_required and not required_names:
                self.form_required_completion[field] = valid
            else:
                self.form_required_completion.pop(field, None)
            self.field_marks[field].setVisible(required)
            entry.setAccessibleDescription("Trường bắt buộc" if required else "")
            set_state(entry, "validationState", "error" if visible_error else "valid" if valid else "")
            config = self.form_entries.get(field)
            if config and entry.isReadOnly() and error:
                configure_editor(entry, config, definition, entry.placeholderText(), allow_correction=True)
            entry.setToolTip("\n".join(filter(None, (config.tooltip if config else "", message))))
            label.setText(message.partition(" · ")[2] or message)
            label.setVisible(visible_error)
        complete = sum(self.required_completion.values()) + sum(self.form_required_completion.values())
        total = len(self.required_completion) + len(self.form_required_completion)
        if total:
            self.field_progress_label.setText(f"{complete}/{total} trường bắt buộc hoàn tất")
            self.field_percent.setText(f"{round(complete * 100 / total)}%")
            self.field_progress.setRange(0, total)
            self.field_progress.setValue(complete)
        else:
            self.field_progress_label.setText("Không có trường bắt buộc")
            self.field_percent.clear()
        self.field_progress.setVisible(bool(total))
        issues = self._completion_issues()
        count = sum(len(issues.get(name, ())) for name in session.selected)
        self.completion_action.setText(f"Cần hoàn tất ({count})")
        self.completion_action.setEnabled(bool(count))
        counts = {name: len(items) for name, items in issues.items()}
        changed = [name for name in counts.keys() | self.template_completion.keys()
                   if counts.get(name) != self.template_completion.get(name) and name in self.template_items]
        self.template_completion = counts
        if changed:
            self._update_template_statuses(counts, changed)

    def _update_template_statuses(self, required_counts, names=None):
        from src.services.template_validation_service import bind_report, registry_report

        names = tuple(self.template_items if names is None else names)
        declared = self.declared_fields() if any(self.reports[name].ambiguous for name in names) else ()
        with QSignalBlocker(self.templates):
            for name in names:
                item = self.template_items[name]
                report = registry_report(bind_report(self.reports[name], declared), self.field_catalog)
                if not report.checked:
                    status, color = "Chưa kiểm tra", "pending"
                elif not report.readable:
                    status, color = "Không đọc được", "error"
                elif report.errors:
                    status, color = f"Có lỗi · {len(report.errors)}", "error"
                elif name in required_counts:
                    status, color = f"Cần sửa {required_counts[name]}", "warning"
                elif report.issues:
                    status, color = f"Cảnh báo · {len(report.issues)}", "warning"
                else:
                    status, color = f"Hợp lệ · {len(report.scoped_fields)} trường", "valid"
                item.setData(1, Qt.ItemDataRole.UserRole, color)
                item.setData(1, Qt.ItemDataRole.AccessibleTextRole, status)
                item.setData(0, Qt.ItemDataRole.AccessibleDescriptionRole, status)
                item.setToolTip(1, f"{status}\nNhấp hoặc nhấn Enter để xem chi tiết.")

    def _inspect_template_status(self, name):
        if self._validate_templates([name]):
            template_actions.show_template_details(self, name)

    def _show_completion(self):
        self._flush_validation()
        issues = self._completion_issues()
        selected = {name: issues[name] for name in self.selected_templates() if name in issues}
        if selected:
            self._open_completion(selected, self.reports)

    def _completion_issues(self):
        from src.services.template_validation_service import TemplateIssue

        issues = self.validation_session.completion()
        if self.form_validation is not None:
            registry = self.field_catalog
            index = registry.value_index(self.draft_values)
            for name, fields in self.form_validation.template_fields.items():
                for field in fields.values():
                    value = registry.value(self.draft_values, field, index=index)
                    messages = self.form_validation.word(name, field, value)
                    if messages:
                        issues[name].extend(TemplateIssue(field, message, category="form") for message in messages)
            issues = {name: entries for name, entries in issues.items() if entries}
        return issues

    def _open_completion(self, issues, reports, *, skip=False):
        from src.services.template_validation_service import bind_report
        from src.ui_pyside.required_fields import CompletionDialog

        declared = self.declared_fields()
        reports = {name: bind_report(reports[name], declared) for name in issues}
        dialog = CompletionDialog(self, issues, reports, skip=skip)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return False
        if dialog.field:
            key = self.field_catalog.storage_key(self.edits, dialog.field)
            if key not in self.edits:
                self._validate_templates([name for name, report in reports.items() if dialog.field in report.fields])
                key = self.field_catalog.storage_key(self.edits, dialog.field)
            entry = self.edits.get(key)
            if entry:
                self.scroll.ensureWidgetVisible(entry)
                entry.setFocus()
                entry.selectAll()
        return dialog.skip

    def _delete_current_template(self):
        template_actions.remove_template(self, self._current_template())

    def _open_current_template(self):
        template_actions.open_template(self, self._current_template(), word=True)

    def _filter_templates(self, *, expand_matches=False):
        from src.services.template_validation_service import bind_report

        query = fold(self.template_search.text().strip())
        if query and self.search_expansion is None:
            self.search_expansion = {name: group.isExpanded() for name, group in self.template_groups.items()}
        mode = self.template_filter.currentData()
        declared = self.declared_fields() if mode == "errors" and any(
            report.ambiguous for report in self.reports.values()) else ()
        for name, item in self.template_items.items():
            hidden = (query not in self.template_keys[name]
                      or (mode == "selected" and item.checkState(0) != Qt.CheckState.Checked)
                      or (mode == "errors" and not bind_report(self.reports[name], declared).errors))
            if item.isHidden() != hidden:
                item.setHidden(hidden)
        with QSignalBlocker(self.templates):
            for name, group in reversed(self.template_groups.items()):
                has_match = any(not group.child(row).isHidden() for row in range(group.childCount()))
                folder_match = mode == "all" and query in fold(name)
                group.setHidden(not (has_match or folder_match))
                if expand_matches and query and not group.isHidden():
                    group.setExpanded(True)
                elif not query and self.search_expansion is not None and name in self.search_expansion:
                    group.setExpanded(self.search_expansion[name])
        if not query:
            self.search_expansion = None
        self._update_group_button()
        self._update_template_actions()

    def _update_group_button(self):
        expanded = any(group.isExpanded() for group in self.template_groups.values() if not group.isHidden())
        self.collapse_template_groups.setText("Thu gọn" if expanded else "Mở rộng")
        self.collapse_template_groups.setEnabled(bool(self.template_groups))

    def _toggle_template_groups(self):
        expanded = any(group.isExpanded() for group in self.template_groups.values() if not group.isHidden())
        with QSignalBlocker(self.templates):
            if expanded:
                self.templates.collapseAll()
            else:
                self.templates.expandAll()
        if self.search_expansion is not None:
            self.search_expansion = {name: not expanded for name in self.template_groups}
        self._update_group_button()

    def _reload_template_sets(self):
        with QSignalBlocker(self.set_combo):
            self.set_combo.clear()
            self.set_combo.addItem("Chọn mẫu thủ công", "")
            for name in sorted(self.store.template_sets, key=str.casefold):
                self.set_combo.addItem(name, name)
            self.set_combo.setCurrentIndex(self.set_combo.findData(self.store.active_template_set))
        self._update_template_set_notice()

    def _active_template_paths(self):
        return self.store.template_sets.get(self.store.active_template_set, [])

    def _update_template_set_notice(self):
        has_set = bool(self.store.active_template_set)
        self.set_combo.setToolTip(self.set_combo.currentText() if has_set else
                                  "Tự tích từng tệp Word trong danh sách để chọn các mẫu cần xuất.")
        self.edit_set_action.setEnabled(has_set)
        self.delete_set_action.setEnabled(has_set)
        missing = sum(path not in self.reports for path in self._active_template_paths()) if self.catalog_loaded else 0
        self.set_notice.setText("Đang dùng phiên soạn hồ sơ" if self.composition_open else
                                f"Bộ đang thiếu {missing} mẫu. Mở Sửa bộ đang chọn để xem." if missing else "")
        self.set_notice.setVisible(self.composition_open or bool(missing))
        self._refresh_selected_template_list()

    def _choose_template_set(self):
        self._close_composition()
        self.store.active_template_set = self.set_combo.currentData()
        if self.store.active_template_set:
            self.template_search.clear()
            self.template_filter.setCurrentIndex(0)
            self._apply_template_set()
        if self.form_repository.library.active:
            self._render_fields(preserve_order=False)
        self._update_template_set_notice()

    def _apply_template_set(self):
        paths = set(self._active_template_paths())
        with QSignalBlocker(self.templates):
            for name, item in self.template_items.items():
                item.setCheckState(0, Qt.CheckState.Checked if name in paths else Qt.CheckState.Unchecked)
        self._update_template_selection()

    def _edit_template_set(self, name=""):
        from src.ui_pyside.template_sets import TemplateSetDialog

        paths = self.store.template_sets[name] if name else self.selected_templates()
        dialog = TemplateSetDialog(self, self.reports, self.store.template_sets, name, paths)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        updated_name = dialog.name.text().strip()
        sets = self.store.template_sets.copy()
        if name:
            del sets[name]
        sets[updated_name] = dialog.paths()
        if self._save_template_sets(sets, updated_name):
            self._rename_form_target("set", name, updated_name)
            self._close_composition()
            self.template_search.clear()
            self._apply_template_set()

    def _delete_template_set(self):
        name = self.store.active_template_set
        if not name:
            return
        buttons = QMessageBox.StandardButton
        if QMessageBox.question(self, "Xóa bộ biểu mẫu", f"Xóa bộ “{name}”? Các tệp Word vẫn được giữ.",
                                buttons.Yes | buttons.No, buttons.No) == buttons.Yes:
            sets = self.store.template_sets.copy()
            del sets[name]
            self._save_template_sets(sets, "")

    def _save_template_sets(self, sets, active):
        try:
            self.store.save_template_sets(sets, active)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không lưu được bộ biểu mẫu", file_error_message(exc))
            return False
        self._reload_template_sets()
        return True

    def _set_template_checks(self, state):
        clearing = state == Qt.CheckState.Unchecked
        if clearing:
            self.set_combo.setCurrentIndex(0)
        with QSignalBlocker(self.templates):
            for item in self.template_items.values():
                if clearing or not item.isHidden():
                    item.setCheckState(0, state)
        self._update_template_selection()

    def _checked_template_paths(self):
        return [name for name, item in self.template_items.items() if item.checkState(0) == Qt.CheckState.Checked]

    def selected_templates(self):
        checked = self._checked_template_paths()
        paths = self._active_template_paths()
        if paths:
            selected = set(checked)
            return [path for path in paths if path in selected]
        if self.composition_open:
            saved = self.store.composition_session["templates"]
            return [path for path in saved if path in checked] + [path for path in checked if path not in saved]
        return checked

    def _refresh_selected_template_list(self):
        paths = self.selected_templates()
        view = self.selected_template_list
        role = Qt.ItemDataRole.UserRole
        current = {view.item(row).data(role): view.item(row) for row in range(view.count())}
        for path, item in current.items():
            item.setText(self._template_title(path))
        if paths == list(current):
            return
        selected = view.currentItem()
        scroll = view.verticalScrollBar()
        position = scroll.value()
        wanted = set(paths)
        for path in current.keys() - wanted:
            view.takeItem(view.row(current[path]))
        for row, path in enumerate(paths):
            item = current.get(path)
            if item is None:
                item = QListWidgetItem(self._template_title(path))
                item.setData(role, path)
                item.setToolTip(f"{path}\nNhấn × hoặc Delete để bỏ chọn.")
                item.setIcon(icon("word"))
                view.insertItem(row, item)
            elif view.row(item) != row:
                view.takeItem(view.row(item))
                view.insertItem(row, item)
        if selected is not None and selected.data(role) in wanted:
            view.setCurrentItem(selected)
        scroll.setValue(position)
        self.selected_template_heading.setText(f"Biểu mẫu đã chọn ({len(paths)})")
        self.selected_template_empty.setVisible(not paths)
        view.setVisible(bool(paths))

    def _uncheck_template(self, path):
        item = self.template_items.get(path)
        if item is not None:
            item.setCheckState(0, Qt.CheckState.Unchecked)

    def _schedule_template_selection(self, item, column):
        if column != 0:
            return
        if item.data(0, Qt.ItemDataRole.UserRole) is None:
            state = item.checkState(0)
            with QSignalBlocker(self.templates):
                pending = [item]
                while pending:
                    parent = pending.pop()
                    for index in range(parent.childCount()):
                        child = parent.child(index)
                        if child.data(0, Qt.ItemDataRole.CheckStateRole) is not None:
                            child.setCheckState(0, state)
                            pending.append(child)
        with QSignalBlocker(self.templates):
            parent = item.parent()
            while parent is not None:
                self._sync_template_group(parent)
                parent = parent.parent()
        self.selection_timer.start(0)

    @staticmethod
    def _sync_template_group(group):
        states = set()
        for index in range(group.childCount()):
            child = group.child(index)
            if child.data(0, Qt.ItemDataRole.CheckStateRole) is not None:
                states.add(child.checkState(0))
        if states:
            state = next(iter(states)) if len(states) == 1 else Qt.CheckState.PartiallyChecked
            group.setCheckState(0, state)

    def _sync_template_groups(self):
        with QSignalBlocker(self.templates):
            for group in reversed(self.template_groups.values()):
                self._sync_template_group(group)

    def _update_template_selection(self):
        self.selection_timer.stop()
        self._sync_template_groups()
        if self.store.active_template_set:
            available = {path for path in self._active_template_paths() if path in self.template_items}
            if available != set(self._checked_template_paths()):
                self.set_combo.setCurrentIndex(0)
        self._render_fields()
        self._refresh_selected_template_list()
        multi_record = any(self.reports[name].record_fields for name in self.selected_templates())
        self.export_action.setText("Chọn nguồn và xuất Word…" if multi_record else "Xuất Word…")
        if self.template_filter.currentData() == "selected":
            self._filter_templates()

    def _change_field_order(self):
        self.field_order_mode = self.field_order.currentData()
        self.settings.setValue("window/fieldOrder", self.field_order_mode)
        self._render_fields(preserve_order=False, rebuild_validation=bool(self.form_entries))

    def _render_fields(self, *, preserve_order=True, rebuild_validation=True, apply_defaults=False):
        from src.services.template_validation_service import bind_report

        selected = tuple(self.reports[name] for name in self.selected_templates())
        declared = self.declared_fields() if any(report.ambiguous for report in selected) else ()
        sources = selected, declared
        previous_template_fields = set(self.field_plan[0])
        if sources != self.field_sources:
            bound = [bind_report(report, declared) for report in selected]
            self.field_plan = (tuple(dict.fromkeys(field for report in bound for field in report.profile_fields)),
                               frozenset(field for report in bound for field in report.date_fields))
            self.field_sources = sources
        template_fields, date_fields = self.field_plan
        # Hồ sơ cũ vẫn có thể sửa các giá trị đã lưu khi biểu mẫu tương ứng bị bỏ chọn.
        registry = self.field_catalog
        draft_index = registry.value_index(self.draft_values)
        preferences = {registry.canonical(field): config for field, config in self.store.field_preferences.items()}
        for field, config in self.store.field_preferences.items():
            if registry.canonical(field) != field and not field.startswith("@field:"):
                preferences[field] = config
        pinned = (field for field, config in preferences.items() if config.get("pinned"))
        template_keys = (registry.storage_key(self.draft_values, field, index=draft_index) for field in template_fields)
        pinned_keys = (registry.storage_key(self.draft_values, field, index=draft_index) for field in pinned)
        visible = dict.fromkeys((*template_keys, *self.draft_values, *pinned_keys))
        if self.record_index is not None and not any(is_profile_cccd(field, registry) for field in visible):
            visible[registry.canonical("CCCD", active_only=True)] = None
        previous = (tuple(field for field in self.field_cards if field in previous_template_fields)
                    if preserve_order and len(selected) > 1 else ())
        if self.field_order_mode == "catalog" and self.field_catalog.fields:
            ordered = dict.fromkeys(field for field in self.field_catalog.fields if field in visible)
            ordered.update(visible)
            fields = list(ordered)
        else:
            fields = order_fields(visible, self.field_order_mode, previous)
        old_groups, old_entries = self.form_groups, self.form_entries
        self.form_groups, self.form_entries = self._form_plan(fields, template_fields, draft_index)
        if self.form_groups:
            fields = [*self.form_entries, *(field for field in fields if field not in self.form_entries)]
        if apply_defaults:
            for field, config in self.form_entries.items():
                definition = registry.resolve(field)
                default = config.default or (definition.default_value if definition else "")
                if default and field not in self.draft_values:
                    self.draft_values[field] = default
        self.hint.setVisible(not template_fields and not self.draft_values and not any(
            config.get("pinned") for config in preferences.values()
        ) and not any(
            config.pinned for config in self.form_entries.values()
        ))
        date_fields = {registry.storage_key(self.draft_values, field, index=draft_index) for field in
                       date_fields | set(self.field_catalog.date_fields)}
        multiline = {field for field in fields if preferences.get(field, {}).get("input", "auto") == "multiline"
                     or (preferences.get(field, {}).get("input", "auto") == "auto" and field_key(field) in MULTILINE)}
        for field, config in self.form_entries.items():
            multiline.discard(field)
            if config.input_kind(registry.resolve(field)) == "multiline":
                multiline.add(field)
        short_fields = set()
        explicit_half = set()
        for field in fields:
            choice = preferences.get(field, {}).get("width", "auto")
            if choice == "half":
                explicit_half.add(field)
            if choice == "half" or (choice == "auto" and field not in multiline and
                                    (field in date_fields or is_date_field(field) or field_key(field) in SHORT)):
                short_fields.add(field)
        visible = set(fields)
        rebuild = {field for field in visible & self.edits.keys()
                   if isinstance(self.edits[field], QPlainTextEdit) != (field in multiline)}
        relayout = (tuple(fields) != tuple(self.field_cards) or short_fields != self.short_fields
                    or explicit_half != self.explicit_half_fields or bool(rebuild)
                    or old_groups != self.form_groups or old_entries != self.form_entries)
        self.short_fields = short_fields
        self.explicit_half_fields = explicit_half
        for field in (self.field_cards.keys() - visible) | rebuild:
            card = self.field_cards.pop(field)
            self.fields.removeWidget(card)
            self.edits.pop(field)
            self.field_labels.pop(field)
            self.field_feedback.pop(field)
            self.field_marks.pop(field)
            card.hide()
            card.deleteLater()
        for field in fields:
            if field not in self.edits:
                self._add_field(field, field in multiline)
            entry = self.edits[field]
            config = preferences.get(field, preferences.get(registry.canonical(field), {}))
            definition = registry.resolve(field)
            display_name = (definition.display_name if definition and definition.status == "active"
                            and draft_index.get(definition.field_id, "") is not None else field)
            design = self.form_entries.get(field)
            label = (design.label if design else "") or config.get("label") or display_name
            relayout |= self.field_labels[field].text() != label
            self.field_labels[field].setText(label)
            entry.setAccessibleName(label)
            hint = config.get("hint", "")
            if is_profile_cccd(field, registry) and not config.get("hint"):
                hint = "12 chữ số, có thể để trống"
            configure_editor(entry, design, definition, hint, date_field=field in date_fields or is_date_field(field))
            label_position(self.field_cards[field], entry, design and design.side_label)
            set_editor_value(entry, self.draft_values.get(field, ""))
        if relayout:
            self.field_cards = {field: self.field_cards[field] for field in fields}
            self._layout_fields(force=True)
        if rebuild_validation:
            self._rebuild_validation()
        self._update_draft_status()

    def _form_plan(self, fields, template_fields, draft_index):
        library = self.form_repository.library
        if not library.active:
            return (), {}
        registry = self.field_catalog
        from src.services.template_validation_service import bind_report

        selected = self.selected_templates()
        needed = {registry.identity(field)[1] for field in template_fields}
        per_template = {}
        declared = self.declared_fields()
        for layout in library.applicable(selected, self.store.active_template_set):
            if layout.scope == "template" and (report := self.reports.get(layout.scope_id)):
                per_template[layout.scope_id] = {
                    registry.identity(field)[1] for field in bind_report(report, declared).profile_fields
                }
        stored = set(fields)
        groups, configs, assigned = [], {}, set()
        for layout in library.applicable(selected, self.store.active_template_set):
            allowed = per_template.get(layout.scope_id, needed) if layout.scope == "template" else needed
            for group in layout.groups:
                keys = []
                for item in group.fields:
                    definition = registry.by_id.get(item.field_id)
                    if not definition or definition.status != "active" or item.field_id in assigned:
                        continue
                    key = registry.storage_key(self.draft_values, definition.canonical_name, index=draft_index)
                    if key not in stored and not item.pinned:
                        continue
                    if layout.scope == "template" and item.field_id not in allowed and not item.pinned:
                        continue
                    keys.append(key)
                    assigned.add(item.field_id)
                    configs[key] = item
                if keys:
                    groups.append(((layout.form_id, group.group_id), group.title, group.columns, tuple(keys)))
        return tuple(groups), configs

    def _add_field(self, field, multiline):
        change = self._edit_field_changed
        entry = create_editor(multiline, partial(change, field))
        if not multiline:
            entry.editingFinished.connect(partial(self._finish_field, field))
            entry.returnPressed.connect(self.focusNextChild)
        entry.installEventFilter(self)
        self._add_suggestions(field, entry, change)
        card, label, mark, feedback = field_card(entry, field)
        entry.setAccessibleName(field)
        entry.setProperty("profileField", field)
        self.field_feedback[field] = feedback
        self.field_marks[field] = mark
        self.field_labels[field] = label
        self.field_cards[field] = card
        self.edits[field] = entry

    def _finish_field(self, field):
        if field in self.edits:
            if self.changed_fields:
                self._flush_validation()
            elif self.validation_session is not None:
                self._render_validation((field,))

    def _layout_fields(self, *, force=False):
        metrics = self.fontMetrics()
        width = self.scroll.viewport().width()
        columns = 2 if width >= metrics.horizontalAdvance("0") * 48 else 1
        available = (width - self.fields.horizontalSpacing() - 2) // 2
        explicit_half = self.explicit_half_fields
        paired = {field for field in self.short_fields
                  if columns == 2 and (field in explicit_half
                                       or metrics.horizontalAdvance(self.field_labels[field].text() + " *") + 8 <= available)}
        form_columns = tuple(responsive_columns(self, width, count) for _, _, count, _ in self.form_groups)
        if (columns == self.field_columns and paired == self.paired_fields
                and form_columns == self.form_column_state and not force):
            return
        self.form_column_state = form_columns
        self.field_columns = columns
        self.paired_fields = paired
        while self.fields.count():
            self.fields.takeAt(0)
        self.fields.setRowStretch(self.field_spacer_row, 0)
        tracks = 6 if self.form_groups else columns
        stride = tracks // columns
        for track in range(6):
            self.fields.setColumnStretch(track, int(track < tracks))
        previous = self.name
        row = column = 0
        ordered = tuple(field for field in self.field_cards if field not in self.form_entries)
        show_headings = len(self.form_groups) > 1 or bool(ordered)
        active_headings = {key for key, title, _, _ in self.form_groups if show_headings or title != "Mặc định"}
        if self.form_groups and ordered:
            active_headings.add(("", ""))
        for key in self.form_headings.keys() - active_headings:
            label = self.form_headings.pop(key)
            label.hide()
            label.deleteLater()
        for key, title, count, keys in self.form_groups:
            if key in active_headings:
                if key not in self.form_headings:
                    label = plain_label()
                    label.setProperty("sectionHeading", True)
                    self.form_headings[key] = label
                label = self.form_headings[key]
                label.setText(title)
                self.fields.addWidget(label, row, 0, 1, tracks)
                row += 1
            row = place_group(self.fields, self, row, width, count,
                              [(self.form_entries[field], self.field_cards[field]) for field in keys], grid_columns=tracks)
            for field in keys:
                QWidget.setTabOrder(previous, self.edits[field])
                previous = self.edits[field]
        if self.form_groups and ordered:
            key = ("", "")
            if key not in self.form_headings:
                label = plain_label("Trường bổ sung")
                label.setProperty("sectionHeading", True)
                self.form_headings[key] = label
            self.fields.addWidget(self.form_headings[key], row, 0, 1, tracks)
            row += 1
        business = self.field_order_mode == "business"
        for index, field in enumerate(ordered):
            card = self.field_cards[field]
            following, successor = (ordered[index + 1:index + 3] + ("", ""))[:2]
            same_group = not business or business_rank(field)[0] == business_rank(following)[0]
            prefer_next = (field_key(following), field_key(successor)) in PREFERRED_PAIRS and successor in paired
            if column or (field in paired and following in paired and same_group and not prefer_next):
                self.fields.addWidget(card, row, column * stride, 1, stride)
                column += 1
                if column == columns:
                    column = 0
                    row += 1
            else:
                span = 1 if field in explicit_half else columns
                self.fields.addWidget(card, row, 0, 1, span * stride)
                row += 1
            entry = self.edits[field]
            QWidget.setTabOrder(previous, entry)
            previous = entry
        self.field_spacer_row = row
        self.fields.setRowStretch(row, 1)

    def eventFilter(self, watched, event):
        if (event.type() == QEvent.Type.Resize and hasattr(self, "profile_details")
                and watched is self.scroll.viewport()):
            self.field_layout_timer.start(0)
        elif event.type() == QEvent.Type.FocusIn and watched in self.edits.values():
            self.scroll.ensureWidgetVisible(watched)
        elif event.type() == QEvent.Type.FocusOut and isinstance(watched, QPlainTextEdit):
            self._finish_field(watched.property("profileField"))
        return super().eventFilter(watched, event)

    def _add_suggestions(self, field, entry, change):
        model = QStringListModel(entry)
        completer = FieldCompleter(model, entry)
        completer.setCompletionMode(QCompleter.CompletionMode.UnfilteredPopupCompletion)

        def update_query(text):
            model.setStringList(self.store.suggestions(field, text))
            if model.rowCount():
                completer.setCompletionPrefix("")
                completer.complete()
            else:
                completer.popup().hide()

        if isinstance(entry, QLineEdit):
            entry.setCompleter(completer)
            entry.textEdited.connect(update_query)
        else:
            completer.setWidget(entry)

            def complete_multiline(text):
                with QSignalBlocker(entry):
                    entry.selectAll()
                    entry.insertPlainText(text)
                change(field, entry.toPlainText())

            def suggest_multiline():
                if entry.hasFocus():
                    update_query(entry.toPlainText())

            completer.activated[str].connect(complete_multiline)
            entry.textChanged.connect(suggest_multiline)

    def refresh_templates(self, selected=None):
        if selected is None:
            selected = self.selected_templates()
        selected = set(self._active_template_paths() or selected)
        try:
            folders, reports, cache, legacy = self._run_task(
                "Đang quét thư mục biểu mẫu…", load_template_catalog, self.report_cache)
        except TaskCancelled:
            self.statusBar().showMessage("Đã hủy đọc biểu mẫu")
            return
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không đọc được biểu mẫu", file_error_message(exc))
            return
        self.reports, self.report_cache = reports, cache
        pending_doc_count = len(pending_legacy_templates(legacy, reports))
        self.legacy_template_count.setText(f"Word 97–2003 chờ chuẩn hóa: {pending_doc_count}")
        self.legacy_template_count.show()
        self.catalog_loaded = True
        current = self._current_template()
        collapsed_groups = {name for name, group in self.template_groups.items() if not group.isExpanded()}
        by_folder = defaultdict(list)
        for name in reports:
            by_folder[tpl_group(name)].append(name)
        with QSignalBlocker(self.templates):
            self.templates.clear()
            self.template_items.clear()
            self.template_keys.clear()
            self.template_groups.clear()
            for name in by_folder[""]:
                self._add_template_item(self.templates, name, selected)
            for folder in folders:
                parent = self.template_groups.get(tpl_group(folder), self.templates)
                group = self.template_groups[folder] = QTreeWidgetItem(parent, [folder.rsplit("/", 1)[-1]])
                group.setIcon(0, icon("folder", "#A96609"))
                group.setToolTip(0, folder)
                for name in by_folder[folder]:
                    self._add_template_item(group, name, selected)
            for group in reversed(self.template_groups.values()):
                if any(group.child(row).data(0, Qt.ItemDataRole.CheckStateRole) is not None
                       for row in range(group.childCount())):
                    group.setCheckState(0, Qt.CheckState.Unchecked)
            for name, group in self.template_groups.items():
                group.setExpanded(name not in collapsed_groups)
            if current in self.template_items:
                self.templates.setCurrentItem(self.template_items[current])
        self._update_group_button()
        self._filter_templates()
        self._update_template_selection()
        self._update_template_statuses(self.template_completion)
        self._update_template_set_notice()
        pending = [name for name, report in reports.items() if not report.checked or report.retryable]
        if pending and not self._validate_templates(pending):
            return
        self.field_sync.refresh()

    def _add_template_item(self, parent, name, selected):
        item = QTreeWidgetItem(parent, [self._template_title(name)])
        item.setIcon(0, icon("word"))
        item.setCheckState(0, Qt.CheckState.Checked if name in selected else Qt.CheckState.Unchecked)
        item.setToolTip(0, name)
        item.setData(0, Qt.ItemDataRole.UserRole, name)
        self.template_items[name] = item
        self.template_keys[name] = self._template_search_key(name)

    def _template_title(self, name):
        return self.store.template_metadata.get(name, {}).get("title") or name.rsplit("/", 1)[-1]

    def _template_search_key(self, name):
        metadata = self.store.template_metadata.get(name, {})
        return fold(" ".join((name, self._template_title(name), metadata.get("code", ""), metadata.get("category", ""))))

    def _validate_templates(self, names, *, cancellable=True):
        try:
            reports, cache = self._run_task("Đang kiểm tra biểu mẫu…", validate_templates,
                                            names, self.report_cache, cancellable=cancellable)
        except TaskCancelled:
            self.statusBar().showMessage("Đã hủy kiểm tra biểu mẫu")
            return False
        if all(self.reports.get(name) is report for name, report in reports.items()):
            return True
        for name in reports:
            self.report_cache.pop(name, None)
        self.report_cache.update(cache)
        self.reports.update(reports)
        self._filter_templates()
        self._update_template_selection()
        self._update_template_statuses(self.template_completion, names)
        return True

    def _studio_template_saved(self, name):
        from src.services.template_validation_service import TemplateReport

        scroll = self.templates.verticalScrollBar()
        offset = scroll.value()
        if name not in self.template_items:
            parent = self.templates
            group = ""
            for part in tpl_group(name).split("/") if tpl_group(name) else ():
                group = f"{group}/{part}" if group else part
                if group not in self.template_groups:
                    folder = QTreeWidgetItem(parent, [part])
                    folder.setIcon(0, icon("folder", "#A96609"))
                    folder.setToolTip(0, group)
                    folder.setExpanded(True)
                    self.template_groups[group] = folder
                parent = self.template_groups[group]
            self.reports[name] = TemplateReport(checked=False)
            select = [name] if not self.store.active_template_set else []
            with QSignalBlocker(self.templates):
                self._add_template_item(parent, name, select)
        self.report_cache.pop(name, None)
        with QSignalBlocker(self.templates):
            self.template_items[name].setText(0, self._template_title(name))
        self.template_keys[name] = self._template_search_key(name)
        self._validate_templates([name], cancellable=False)
        scroll.setValue(offset)
        self.statusBar().showMessage(f"Đã lưu biểu mẫu {name}")

    def add_template(self):
        template_actions.add_templates(self)

    def _set_composition_open(self, opened):
        self.composition_open = opened
        self.close_composition_action.setEnabled(opened)
        if opened:
            self.store.active_template_set = ""
            with QSignalBlocker(self.set_combo):
                self.set_combo.setCurrentIndex(0)
        self._update_template_set_notice()

    def _close_composition(self):
        if self.composition_open:
            self._set_composition_open(False)

    def _composition_digests(self, paths):
        try:
            return self._run_task("Đang đối chiếu biểu mẫu…", template_digests, paths)
        except TaskCancelled:
            return None

    def _saved_role_choices(self, digests):
        if not self.composition_open:
            return {}
        session = self.store.composition_session
        return {path: session["bindings"].get(path, {}) if digest == session["templates"][path] else {}
                for path, digest in digests.items() if path in session["templates"]}

    def _save_composition(self):
        from src.services.export_service import check_export
        from src.ui_pyside.multi_record import MultiRecordDialog

        paths = self.selected_templates()
        if not paths:
            QMessageBox.information(self, "Lưu phiên", "Chọn ít nhất một biểu mẫu trước khi lưu phiên.")
            return
        if self._snapshot() != self.saved:
            buttons = QMessageBox.StandardButton
            answer = QMessageBox.question(self, "Hồ sơ chưa lưu", "Lưu hồ sơ hiện tại trước khi lưu phiên?",
                                          buttons.Save | buttons.Cancel, buttons.Cancel)
            if answer != buttons.Save or not self.save_record():
                return
        if self.store.composition_session and not self.composition_open and not show_report(
                self, "Thay phiên đã lưu", "Kho này đã có một phiên soạn hồ sơ. Lưu thay phiên đó?",
                confirm=True, confirm_text="Thay phiên"):
            return
        digests = self._composition_digests(paths)
        if digests is None:
            return
        unreadable = [path for path, digest in digests.items() if digest is None]
        if unreadable:
            show_report(self, "Không đọc được biểu mẫu", "\n".join(unreadable))
            return
        today = datetime.now()
        _, values = self._snapshot()
        declared = self.declared_fields()
        required = self.store.active_validation()
        current_id = (self.store.record_sources()[self.record_index]["profile_id"]
                      if self.record_index is not None else None)
        try:
            preview = partial(check_export, today=today, declared=declared, preview_sources=True,
                              registry=self.field_catalog, form_validation=self._form_validation(paths))
            reports = self._run_task("Đang kiểm tra biểu mẫu…", preview, paths, values, required, self.report_cache)
            unreadable = [path for path, report in reports.items() if not report.readable]
            if unreadable:
                show_report(self, "Không đọc được biểu mẫu", "\n".join(unreadable))
                return
            merge = {path: report for path, report in reports.items() if report.record_fields}
            bindings = {}
            if merge:
                dialog = MultiRecordDialog(self, merge, required, values, declared, today, self.store, current_id,
                                           None, self._shared_record_templates(),
                                           initial_bindings=self._saved_role_choices(digests), save_session=True,
                                           registry=self.field_catalog, form_validation=self._form_validation(merge))
                if dialog.exec() != QDialog.DialogCode.Accepted:
                    return
                bindings = {path: {slot: profile_id for slot, profile_id in slots.items() if profile_id in dialog.by_id}
                            for path, slots in dialog.bindings.items()}
            session = {"templates": digests, "bindings": bindings, "current_profile_id": current_id}
            self._run_task("Đang lưu phiên…", self.store.save_composition_session, session, cancellable=False)
        except TaskCancelled:
            return
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không lưu được phiên", file_error_message(exc))
            return
        self.open_composition_action.setEnabled(True)
        self._set_composition_open(True)
        self.statusBar().showMessage("Đã lưu phiên soạn hồ sơ")

    def _open_composition(self):
        session = self.store.composition_session
        if session is None:
            return
        if not self.catalog_loaded:
            self.refresh_templates()
            if not self.catalog_loaded:
                return
        digests = self._composition_digests(session["templates"])
        if digests is None:
            return
        unavailable = [path for path, digest in digests.items() if digest is None or path not in self.template_items]
        available = digests.keys() - unavailable
        if not available:
            show_report(self, "Không mở được phiên", "Không đọc được các biểu mẫu sau.\n\n" + "\n".join(unavailable))
            return
        if not self._can_leave():
            return
        ids = {record["profile_id"]: index for index, record in enumerate(self.store.record_sources())}
        current = session["current_profile_id"]
        self._set_composition_open(True)
        self.template_search.clear()
        self.template_filter.setCurrentIndex(0)
        with QSignalBlocker(self.templates):
            for path, item in self.template_items.items():
                item.setCheckState(0, Qt.CheckState.Checked if path in available else Qt.CheckState.Unchecked)
        self._update_template_selection()
        self._load_draft(ids.get(current))
        notices = [f"{path} — Thiếu tệp hoặc không đọc được." for path in unavailable]
        notices.extend(f"{path} — Mẫu đã thay đổi. Kiểm tra lại trước khi xuất."
                       for path, digest in digests.items() if path in available and digest != session["templates"][path])
        notices.extend(f"{path} · {slot.capitalize()} — Hồ sơ đã bị xóa hoặc không còn trong kho."
                       for path, slots in session["bindings"].items() if path in available
                       for slot, profile_id in slots.items() if profile_id not in ids)
        if current is not None and current not in ids:
            notices.append("Hồ sơ chứa thông tin chung không còn trong kho. Hãy chọn hồ sơ trước khi xuất.")
        if notices:
            show_report(self, "Kiểm tra phiên soạn hồ sơ", "\n".join(notices))
        self.statusBar().showMessage("Đã mở phiên soạn hồ sơ")

    def _shared_record_templates(self):
        return frozenset(path for path, config in self.store.template_validation.items()
                         if config.get("allow_shared_records", False))

    def export(self):
        from src.services.export_service import ExportResult, export_batch
        from src.ui_pyside.export_dialog import BatchPreflightDialog

        checked = self.selected_templates()
        active = self._active_template_paths()
        pending = checked
        if active:
            def selected_or_missing(path):
                if path in checked or path not in self.reports:
                    return True
                try:
                    return not tpl_path(path).is_file()
                except (OSError, ValueError):
                    return True

            pending = [path for path in active if selected_or_missing(path)]
        if not pending:
            QMessageBox.information(self, "Chọn biểu mẫu", "Chọn ít nhất một mẫu để xuất Word.")
            return

        session = self.store.composition_session if self.composition_open else None
        versions, assignments = (session["templates"], session["bindings"]) if session else ({}, {})
        export_order = pending
        today = datetime.now()
        results, output, notice = {}, None, ""
        while pending:
            dialog = BatchPreflightDialog(self, pending, today, versions, assignments)
            try:
                if not dialog.recheck(pending) or dialog.exec() != QDialog.DialogCode.Accepted:
                    return
                selected = dialog.ready()
                if not selected:
                    return
                try:
                    record_bindings = dialog.export_sources(selected)
                except OSError as exc:
                    QMessageBox.warning(self, "Kho hồ sơ đã thay đổi", file_error_message(exc))
                    return
                approved = {path: dialog.reports[path].missing for path in selected}
                versions, assignments = dialog.versions, dialog.assignments
                write_versions = {path: versions[path] for path in selected}
                for path in pending:
                    if path not in approved:
                        results[path] = ExportResult(path, error="Đã bỏ qua. " + dialog.skipped_reason(path))
            finally:
                dialog.deleteLater()
            name, values = self._snapshot()
            declared = self.declared_fields()
            if output is None:
                saved_dir = Path(self.store.out_dir) if self.store.out_dir else OUTPUT_DIR
                if not saved_dir.is_absolute():
                    saved_dir = WORK_DIR / saved_dir
                output = QFileDialog.getExistingDirectory(
                    self, "Thư mục xuất Word", str(saved_dir if saved_dir.is_dir() else OUTPUT_DIR))
                if not output:
                    return
                if any(path not in record_bindings for path in selected) and (
                        self._snapshot() != self.saved or self.record_index is None):
                    if self.save_record(silent=True):
                        name = self.saved[0]
                    elif name or values:
                        notice = "Hồ sơ chưa được lưu. Dùng Lưu hồ sơ để xem chi tiết."
            write_batch = partial(export_batch, today=today, declared=declared,
                                  record_bindings=record_bindings, allow_shared=self._shared_record_templates(),
                                  template_versions=write_versions, registry=self.field_catalog,
                                  form_validation=self._form_validation(selected))
            attempt = self._run_task("Đang xuất Word…", write_batch, selected, values, name or "HoSo",
                                     output, approved, self.store.active_validation(), stop_after_file=True)
            self.store.out_dir = "Output" if Path(output).resolve() == OUTPUT_DIR else output
            results.update((row.name, row) for row in attempt)
            pending = self._show_export_results([results[path] for path in export_order if path in results],
                                                output, notice)

    def _show_export_results(self, rows, output, notice=""):
        from src.ui_pyside.export_dialog import show_export_results

        return show_export_results(self, rows, output, notice)

    def closeEvent(self, event):
        if not self._can_leave():
            event.ignore()
            return
        if self.catalog_loaded:
            self.store.ticked = self.selected_templates()
        if not self.store.load_error:
            try:
                self.store.save()
            except OSError as exc:
                buttons = QMessageBox.StandardButton
                answer = QMessageBox.question(self, "Không lưu được thiết lập",
                                              f"{file_error_message(exc)}\nThoát ứng dụng?", buttons.Yes | buttons.No,
                                              buttons.No)
                if answer != buttons.Yes:
                    event.ignore()
                    return
        self.settings.setValue("window/geometry", self.saveGeometry())
        self.settings.setValue("window/recordSplitter", self.splitter.saveState())
        if self.template_dock.isVisible() and not self.template_dock.isFloating():
            self.settings.setValue("window/templateWidth", self.template_dock.width())
        self.settings.sync()
        self.field_sync.stop()
        self.executor.shutdown(wait=False)
        event.accept()


def run_gui(verbose=False, diagnostics=None):
    if sys.platform == "win32":
        from ctypes import WinDLL

        WinDLL("shell32").SetCurrentProcessExplicitAppUserModelID("WordSupport.Portable")
    app = QApplication([])
    app.setWindowIcon(app_icon())
    try:
        created_templates = prepare_workspace()
        if FROZEN and verbose:
            import logging
            from logging.handlers import RotatingFileHandler

            logging.basicConfig(level=logging.INFO, format="%(levelname)s %(name)s %(message)s",
                                handlers=[RotatingFileHandler(LOGS_DIR / "Word_Support.log", encoding="utf-8",
                                                              maxBytes=512 * 1024, backupCount=2)], force=True)
    except OSError as exc:
        QMessageBox.critical(None, "Không mở được thư mục làm việc",
                             f"{exc.filename or WORK_DIR}\n{file_error_message(exc)}\n"
                             "Hãy chuyển ứng dụng đến thư mục có quyền đọc và ghi.")
        return 1
    if (DATA_FILE.parent / ".template-studio-pending.json").exists():
        from zipfile import BadZipFile
        from src.services.template_studio_transaction import recover_pending_template

        try:
            recover_pending_template(DATA_FILE, BACKUP_DIR / "Template Studio")
        except (OSError, ValueError, KeyError, TypeError, BadZipFile) as exc:
            if diagnostics is None:
                QMessageBox.critical(None, "Chưa thể khôi phục biểu mẫu",
                                     f"{file_error_message(exc)}\n"
                                     "Giữ lại nhật ký lưu và các bản sao lưu, rồi mở lại chương trình.")
            return 1
    window = MainWindow()
    window.show()
    if window.store.load_error and diagnostics is None:
        QMessageBox.warning(window, "Không đọc được dữ liệu", window.store.load_error)
    def load_templates():
        window.refresh_templates()
        if created_templates:
            window.statusBar().showMessage(f"Đã tạo thư mục biểu mẫu tại {TEMPLATE_DIR}")
        if diagnostics is not None:
            from src.diagnostics import write_diagnostics

            try:
                ok = write_diagnostics(diagnostics, window, app, created_templates)
            except (OSError, ValueError, RuntimeError) as exc:
                import logging

                logging.getLogger(__name__).warning("Không ghi được chẩn đoán (%s)", type(exc).__name__)
                ok = False
            app.exit(0 if ok else 1)

    QTimer.singleShot(0, load_templates)
    return app.exec()
