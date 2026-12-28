"""Giao diện hồ sơ, biểu mẫu và xuất Word bằng Qt Widgets."""
import sys
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from functools import partial
from pathlib import Path

from PySide6.QtCore import QByteArray, QEvent, QModelIndex, QSettings, QSignalBlocker, QSize, QStringListModel, Qt, QTimer
from PySide6.QtGui import QAction, QActionGroup, QFont, QKeySequence
from PySide6.QtWidgets import (
    QApplication, QComboBox, QCompleter, QDialog, QDockWidget, QFileDialog, QFrame, QGridLayout, QHBoxLayout,
    QHeaderView, QLabel, QLayout, QLineEdit, QListView, QListWidgetItem, QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar,
    QPushButton, QScrollArea, QSizePolicy, QSplitter, QToolButton, QTreeWidgetItem, QVBoxLayout, QWidget,
)

from src.config import APP_VERSION, BACKUP_DIR, DATA_FILE, FROZEN, LOGS_DIR, OUTPUT_DIR, TEMPLATE_DIR, WORK_DIR, prepare_workspace
from src.services.placeholder_service import is_blank, split_record
from src.services.storage_service import Store
from src.services.task_service import TaskCancelled
from src.services.template_service import load_template_catalog, template_digests, tpl_group, tpl_path, validate_templates
from src.ui_pyside import templates as template_actions
from src.ui_pyside.appearance import apply_palette, set_state, widget_styles
from src.ui_pyside.field_order import MULTILINE, PREFERRED_PAIRS, SHORT, business_rank, field_key, order_fields
from src.ui_pyside.icons import app_icon, icon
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
    def __init__(self, settings=None):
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
        self.store = Store()
        self.store.active_template_set = ""
        self.composition_open = False
        self.executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="word-support-qt")
        self.report_cache = {}
        self.catalog_loaded = False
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
        self.field_columns = 0
        self.paired_fields = set()
        self.field_spacer_row = 0
        self.short_fields = set()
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
        self.search = QLineEdit(placeholderText="Tìm tên hồ sơ")
        self.search.setAccessibleName("Tìm tên hồ sơ")
        self.search.setToolTip("Có thể tìm bằng tên có dấu hoặc không dấu.")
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
        self.fields.setHorizontalSpacing(12)
        self.fields.setVerticalSpacing(10)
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
        heading = self._heading_row("Thông tin hồ sơ", "person")
        self.draft_badge = QLabel("Hồ sơ mới")
        self.draft_badge.setProperty("draftBadge", True)
        heading.addWidget(self.draft_badge)
        center_layout.addLayout(heading)
        name_label = QLabel("Tên hồ sơ")
        name_label.setBuddy(self.name)
        center_layout.addWidget(name_label)
        center_layout.addWidget(self.name)
        center_layout.addWidget(self.name_error)
        progress_row = QHBoxLayout()
        self.field_progress_label = QLabel("Không có trường bắt buộc")
        self.field_progress_label.setWordWrap(True)
        self.field_progress_label.setProperty("muted", True)
        self.field_percent = QLabel()
        self.field_percent.setProperty("muted", True)
        progress_row.addWidget(self.field_progress_label, 1)
        progress_row.addWidget(self.field_percent)
        center_layout.addLayout(progress_row)
        self.field_progress = QProgressBar()
        self.field_progress.setObjectName("fieldProgress")
        self.field_progress.setAccessibleName("Tiến độ trường bắt buộc")
        self.field_progress.setTextVisible(False)
        self.field_progress.hide()
        center_layout.addWidget(self.field_progress)
        center_layout.addWidget(self.hint)
        self.field_order = self._choices("Thứ tự trường", [
            ("Theo bố cục nghiệp vụ", "business"), ("Theo thứ tự biểu mẫu", "template"),
        ])
        self.field_order.setCurrentIndex(max(0, self.field_order.findData(self.field_order_mode)))
        self.field_order_mode = self.field_order.currentData()
        self.field_order.currentIndexChanged.connect(self._change_field_order)
        center_layout.addWidget(self.field_order)
        center_layout.addWidget(scroll, 1)
        self.completion_button = QPushButton("Cần hoàn tất")
        self.completion_button.setToolTip("Xem các trường cần hoàn tất để xuất Word")
        self.completion_button.setEnabled(False)
        self.completion_button.clicked.connect(self._show_completion)
        footer = QGridLayout()
        footer.addWidget(self.completion_button, 0, 0)
        footer.setColumnStretch(1, 1)
        self.save_button = QToolButton()
        self.save_button.setProperty("primaryAction", True)
        self.save_button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        footer.addWidget(self.save_button, 0, 2)
        center_layout.addLayout(footer)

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
        self.selected_template_list.setWordWrap(False)
        self.selected_template_list.setUniformItemSizes(True)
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
        bar.setMovable(False)
        bar.setIconSize(QSize(16, 16))
        bar.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        records = self.menuBar().addMenu("Hồ sơ")
        templates = self.menuBar().addMenu("Biểu mẫu")
        data = self.menuBar().addMenu("Dữ liệu")
        self.save_action = self._action("Lưu hồ sơ", self.save_record, "Ctrl+S", "save")
        self.save_button.setDefaultAction(self.save_action)
        self.save_button.setText("Lưu")
        self.export_action = export_action = self._action("Xuất Word…", self.export, "Ctrl+E", "word", "#175A9D")
        records.addAction(self._action("Tìm hồ sơ", self.search.setFocus, "Ctrl+O"))
        for action in (self._action("Hồ sơ mới", self.new_record, "Ctrl+N", "new"),
                       self.save_action, export_action,
                       self._action("Nhập Excel/CSV…", self._import_records, "Ctrl+I", "folder", "#A96609")):
            records.addAction(action)
            bar.addAction(action)
        export_button = bar.widgetForAction(export_action)
        export_button.setProperty("primaryAction", True)
        export_button.setIcon(icon("word", "#FFFFFF"))
        self.save_button.setIcon(icon("save", "#FFFFFF"))
        records.addAction(self._action("Xóa hồ sơ", self.delete_record))
        records.addAction(self._action("Tạo tệp Excel mẫu…", self._make_sample))
        update_excel = self._action("Xuất cập nhật Excel…", self._export_xlsx, glyph="excel", color="#15803D")
        records.addAction(update_excel)
        bar.addAction(update_excel)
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
            ("Mở để chỉnh sửa", self._open_current_template),
            ("Đổi tên mẫu…", lambda: template_actions.rename_template(self, self._current_template())),
            ("Chuyển nhóm…", lambda: template_actions.move_template(self, self._current_template())),
            ("Kiểm tra biểu mẫu đang chọn…", lambda: template_actions.check_templates(self)),
            ("Kiểm tra toàn bộ biểu mẫu…", lambda: template_actions.check_templates(self, all_templates=True)),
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
        bar.addAction(template_panel)
        data.addAction(self._action("Tạo bản sao lưu…", self._save_backup))
        data.addAction(self._action("Khôi phục từ bản sao…", self._restore_backup))

        appearance = self.menuBar().addMenu("Giao diện")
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
        self.names.refresh(self.store.records)
        self._update_record_results()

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
        self._render_fields()
        self.scroll.verticalScrollBar().setValue(0)
        self._sync_record_selection()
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
            name = next((value.strip() for field, value in values.items()
                         if value.strip() and fold(field) in ("ho va ten", "ho ten")), "")
            name = name or next((value.strip() for value in values.values() if value.strip()), "")
        if not name:
            if not silent:
                self.name_error.setText("Nhập tên hoặc thông tin hồ sơ trước khi lưu.")
                self.name_error.show()
                self.name.setFocus()
            return False
        values = {field: normalize_date(value) if is_date_field(field) else value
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
            self.record_index = self._run_task("Đang lưu hồ sơ…", self.store.save_record,
                                               {"name": name, "values": values}, index, cancellable=False)
        except OSError as exc:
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
        buttons = QMessageBox.StandardButton
        if QMessageBox.question(self, "Xóa hồ sơ", f"Xóa “{name}” và bản nháp đang mở?",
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
        return self.declared_record_fields | self.draft_values.keys() | {
            field for fields in self.store.template_required_fields.values() for field in fields if not split_record(field)[0]
        }

    def known_fields(self):
        from src.services.template_validation_service import bind_report

        declared = self.declared_fields()
        return list(dict.fromkeys(field for report in self.reports.values()
                                  for field in bind_report(report, declared).profile_fields))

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
        dialog = RequiredFieldsDialog(self, name, report.scoped_fields, self.store.template_required_fields.get(name, ()),
                                      self.store.validation_for(name),
                                      allow_shared=self.store.template_validation.get(name, {}).get("allow_shared_records", False))
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        try:
            self.store.save_template_validation(name, *dialog.selection)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không lưu được trường bắt buộc", file_error_message(exc))
            return
        self._rebuild_validation()

    def _rebuild_validation(self):
        from src.services.validation_session import ValidationSession

        self.validation_timer.stop()
        self.changed_fields.clear()
        self.validation_session = ValidationSession(self.reports, self.selected_templates(), self.store.active_validation(),
                                                    self.draft_values, self.declared_fields())
        session = self.validation_session
        self.required_completion = {field: False for field, rules in session.rules.items()
                                    if session.selected.intersection(rules)}
        for field, marker in self.field_marks.items():
            required = field in self.required_completion
            marker.setVisible(required)
            self.edits[field].setAccessibleDescription("Trường bắt buộc" if required else "")
        self._render_validation(self.edits)

    def _flush_validation(self):
        if not self.changed_fields or self.validation_session is None:
            return
        self.validation_timer.stop()
        affected = self.validation_session.update(self.changed_fields, self.draft_values)
        self.changed_fields.clear()
        self._render_validation(affected)

    def _render_validation(self, fields):
        session = self.validation_session
        for field in fields:
            label = self.field_feedback.get(field)
            if label is None:
                continue
            value = self.draft_values.get(field)
            message, error = session.feedback(field, value)
            entry = self.edits[field]
            visible_error = error and (field in session.conflicts or (
                not entry.hasFocus() and (field in self.touched_fields or not is_blank(value))))
            required = field in self.required_completion
            valid = required and not is_blank(value) and not error
            if required:
                self.required_completion[field] = valid
            set_state(entry, "validationState", "error" if visible_error else "valid" if valid else "")
            entry.setToolTip(message)
            label.setText(message.partition(" · ")[2] or message)
            label.setVisible(visible_error)
        complete = sum(self.required_completion.values())
        total = len(self.required_completion)
        if total:
            self.field_progress_label.setText(f"{complete}/{total} trường bắt buộc hoàn tất")
            self.field_percent.setText(f"{round(complete * 100 / total)}%")
            self.field_progress.setRange(0, total)
            self.field_progress.setValue(complete)
        else:
            self.field_progress_label.setText("Không có trường bắt buộc")
            self.field_percent.clear()
        self.field_progress.setVisible(bool(total))
        issues = session.completion()
        count = sum(len(issues.get(name, ())) for name in session.selected)
        self.completion_button.setText(f"Cần hoàn tất ({count})")
        self.completion_button.setEnabled(bool(count))
        counts = {name: len(items) for name, items in issues.items()}
        changed = [name for name in counts.keys() | self.template_completion.keys()
                   if counts.get(name) != self.template_completion.get(name) and name in self.template_items]
        self.template_completion = counts
        if changed:
            self._update_template_statuses(counts, changed)

    def _update_template_statuses(self, required_counts, names=None):
        from src.services.template_validation_service import bind_report

        names = tuple(self.template_items if names is None else names)
        declared = self.declared_fields() if any(self.reports[name].ambiguous for name in names) else ()
        with QSignalBlocker(self.templates):
            for name in names:
                item = self.template_items[name]
                report = bind_report(self.reports[name], declared)
                if not report.checked:
                    status, color = "Chưa kiểm tra", "pending"
                elif not report.readable:
                    status, color = "Không đọc được", "error"
                elif report.errors:
                    status, color = f"Có lỗi · {len(report.errors)}", "error"
                elif report.issues:
                    status, color = f"Cảnh báo · {len(report.issues)}", "warning"
                elif name in required_counts:
                    status, color = f"Cần sửa {required_counts[name]}", "warning"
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
        issues = self.validation_session.completion()
        selected = {name: issues[name] for name in self.selected_templates() if name in issues}
        if selected:
            self._open_completion(selected, self.reports)

    def _open_completion(self, issues, reports, *, skip=False):
        from src.services.template_validation_service import bind_report
        from src.ui_pyside.required_fields import CompletionDialog

        declared = self.declared_fields()
        reports = {name: bind_report(reports[name], declared) for name in issues}
        dialog = CompletionDialog(self, issues, reports, skip=skip)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return False
        if dialog.field:
            if dialog.field not in self.edits:
                self._validate_templates([name for name, report in reports.items() if dialog.field in report.fields])
            entry = self.edits.get(dialog.field)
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
            self.set_combo.addItem("Thủ công", "")
            for name in sorted(self.store.template_sets, key=str.casefold):
                self.set_combo.addItem(name, name)
            self.set_combo.setCurrentIndex(self.set_combo.findData(self.store.active_template_set))
        self._update_template_set_notice()

    def _active_template_paths(self):
        return self.store.template_sets.get(self.store.active_template_set, [])

    def _update_template_set_notice(self):
        has_set = bool(self.store.active_template_set)
        self.set_combo.setToolTip(self.set_combo.currentText())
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
        self._render_fields(preserve_order=False, rebuild_validation=False)

    def _render_fields(self, *, preserve_order=True, rebuild_validation=True):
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
        visible = dict.fromkeys((*template_fields, *self.draft_values))
        previous = (tuple(field for field in self.field_cards if field in previous_template_fields)
                    if preserve_order and len(selected) > 1 else ())
        fields = order_fields(visible, self.field_order_mode, previous)
        self.hint.setVisible(not fields)
        short_fields = {field for field in fields if field_key(field) not in MULTILINE
                        and (field in date_fields or is_date_field(field) or field_key(field) in SHORT)}
        relayout = tuple(fields) != tuple(self.field_cards) or short_fields != self.short_fields
        self.short_fields = short_fields
        for field in self.field_cards.keys() - visible.keys():
            card = self.field_cards.pop(field)
            self.fields.removeWidget(card)
            self.edits.pop(field)
            self.field_feedback.pop(field)
            self.field_marks.pop(field)
            card.hide()
            card.deleteLater()
        for field in fields:
            if field not in self.edits:
                self._add_field(field)
            entry = self.edits[field]
            value = self.draft_values.get(field, "")
            if isinstance(entry, QPlainTextEdit):
                if entry.toPlainText() != value:
                    with QSignalBlocker(entry):
                        entry.setPlainText(value)
            else:
                if entry.text() != value:
                    with QSignalBlocker(entry):
                        entry.setText(value)
                entry.setPlaceholderText("dd/mm/yyyy" if field in date_fields else "")
        if relayout:
            self.field_cards = {field: self.field_cards[field] for field in fields}
            self._layout_fields(force=True)
        if rebuild_validation:
            self._rebuild_validation()
        self._update_draft_status()

    def _add_field(self, field):
        multiline = field_key(field) in MULTILINE
        if multiline:
            entry = QPlainTextEdit()
            entry.setTabChangesFocus(True)
            entry.setFixedHeight(self.fontMetrics().lineSpacing() * 3 + 12)
            entry.textChanged.connect(lambda: self._field_changed(field, entry.toPlainText()))
        else:
            entry = QLineEdit()
            entry.textChanged.connect(partial(self._field_changed, field))
            entry.editingFinished.connect(partial(self._finish_field, field))
            entry.returnPressed.connect(self.focusNextChild)
        entry.setMinimumWidth(0)
        entry.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        entry.installEventFilter(self)
        self._add_suggestions(field, entry)
        label = QLabel(field)
        label.setTextFormat(Qt.TextFormat.PlainText)
        label.setWordWrap(True)
        label.setBuddy(entry)
        entry.setAccessibleName(field)
        card = QWidget()
        layout = QVBoxLayout(card)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(3)
        title = QHBoxLayout()
        title.setSpacing(4)
        title.addWidget(label)
        mark = QLabel("*")
        mark.setProperty("requiredMark", True)
        title.addWidget(mark, 0, Qt.AlignmentFlag.AlignTop)
        title.addStretch(1)
        layout.addLayout(title)
        layout.addWidget(entry)
        feedback = QLabel()
        feedback.setTextFormat(Qt.TextFormat.PlainText)
        feedback.setWordWrap(True)
        feedback.setProperty("validationError", True)
        layout.addWidget(feedback)
        self.field_feedback[field] = feedback
        self.field_marks[field] = mark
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
        paired = {field for field in self.short_fields
                  if columns == 2 and metrics.horizontalAdvance(field + " *") + 8 <= available}
        if columns == self.field_columns and paired == self.paired_fields and not force:
            return
        self.field_columns = columns
        self.paired_fields = paired
        while self.fields.count():
            self.fields.takeAt(0)
        self.fields.setRowStretch(self.field_spacer_row, 0)
        self.fields.setColumnStretch(0, 1)
        self.fields.setColumnStretch(1, int(columns == 2))
        previous = self.name
        row = column = 0
        ordered = tuple(self.field_cards)
        business = self.field_order_mode == "business"
        for index, field in enumerate(ordered):
            card = self.field_cards[field]
            following, successor = (ordered[index + 1:index + 3] + ("", ""))[:2]
            same_group = not business or business_rank(field)[0] == business_rank(following)[0]
            prefer_next = (field_key(following), field_key(successor)) in PREFERRED_PAIRS and successor in paired
            if column or (field in paired and following in paired and same_group and not prefer_next):
                self.fields.addWidget(card, row, column)
                column += 1
                if column == columns:
                    column = 0
                    row += 1
            else:
                self.fields.addWidget(card, row, 0, 1, columns)
                row += 1
            entry = self.edits[field]
            QWidget.setTabOrder(previous, entry)
            previous = entry
        QWidget.setTabOrder(previous, self.completion_button)
        QWidget.setTabOrder(self.completion_button, self.save_button)
        self.field_spacer_row = row
        self.fields.setRowStretch(row, 1)

    def eventFilter(self, watched, event):
        if (event.type() == QEvent.Type.Resize and hasattr(self, "save_button")
                and watched is self.scroll.viewport()):
            self.field_layout_timer.start(0)
        elif event.type() == QEvent.Type.FocusIn and watched in self.edits.values():
            self.scroll.ensureWidgetVisible(watched)
        elif event.type() == QEvent.Type.FocusOut and isinstance(watched, QPlainTextEdit):
            self._finish_field(watched.accessibleName())
        return super().eventFilter(watched, event)

    def _add_suggestions(self, field, entry):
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
                self._field_changed(field, entry.toPlainText())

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
        if legacy:
            self.statusBar().showMessage(f"Có {len(legacy)} mẫu DOC cần chuyển sang DOCX")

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
            preview = partial(check_export, today=today, declared=declared, preview_sources=True)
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
                                           initial_bindings=self._saved_role_choices(digests), save_session=True)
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
                                  template_versions=write_versions)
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
