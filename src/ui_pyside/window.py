"""Giao diện hồ sơ, biểu mẫu và xuất Word bằng Qt Widgets."""
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from PySide6.QtCore import QAbstractListModel, QByteArray, QEvent, QModelIndex, QPointF, QRect, QSettings, QSignalBlocker, QSortFilterProxyModel, QStringListModel, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import QAction, QActionGroup, QColor, QDesktopServices, QKeySequence, QPalette, QTextLayout, QTextOption
from PySide6.QtWidgets import (
    QApplication, QComboBox, QCompleter, QDialog, QDockWidget, QFileDialog, QFormLayout, QFrame, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
    QListView, QMainWindow, QMessageBox, QPushButton, QScrollArea, QSplitter, QStyle, QStyledItemDelegate, QStyleOptionViewItem, QTreeWidget,
    QToolButton, QTreeWidgetItem, QVBoxLayout, QWidget,
)

from src.config import WORK_DIR
from src.services.export_service import check_export, export_batch
from src.services.storage_service import Store
from src.services.task_service import TaskCancelled
from src.services.template_service import scan_template_reports, tpl_group, tpl_path
from src.services.template_validation_service import check_required_fields
from src.services.word_service import normalize_date, is_date_field, parse_date
from src.ui_pyside import backup_dialog, import_dialog, templates as template_actions, xlsx_dialog
from src.ui_pyside.export_dialog import show_export_results
from src.ui_pyside.progress import ProgressDialog
from src.ui_pyside.required_fields import CompletionDialog, RequiredFieldsDialog
from src.ui_pyside.template_sets import TemplateSetDialog
from src.utils.text_utils import fold


class TemplateNameDelegate(QStyledItemDelegate):
    """Dùng cùng cách ngắt dòng khi đo chiều cao và khi vẽ tên mẫu."""

    def _layout(self, option, width):
        text_option = QTextOption()
        text_option.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        layout = QTextLayout(option.text, option.font)
        layout.setTextOption(text_option)
        layout.beginLayout()
        height = 0
        while True:
            line = layout.createLine()
            if not line.isValid():
                break
            line.setLineWidth(max(1, width))
            line.setPosition(QPointF(0, height))
            height += line.height()
        layout.endLayout()
        return layout, height

    def _text_rect(self, option):
        return self.parent().style().subElementRect(QStyle.SubElement.SE_ItemViewItemText,
                                                   option, self.parent())

    def sizeHint(self, option, index):
        styled = QStyleOptionViewItem(option)
        self.initStyleOption(styled, index)
        view = self.parent()
        levels = int(view.rootIsDecorated())
        ancestor = index.parent()
        while ancestor.isValid():
            levels += 1
            ancestor = ancestor.parent()
        size = super().sizeHint(option, index)
        styled.rect = QRect(0, 0, max(1, view.columnWidth(0) - levels * view.indentation()), size.height())
        _, height = self._layout(styled, self._text_rect(styled).width() - 4)
        size.setHeight(max(size.height(), round(height) + 6))
        return size

    def paint(self, painter, option, index):
        styled = QStyleOptionViewItem(option)
        self.initStyleOption(styled, index)
        rect = self._text_rect(styled).adjusted(2, 0, -2, 0)
        layout, height = self._layout(styled, rect.width())
        styled.text = ""
        view = self.parent()
        view.style().drawControl(QStyle.ControlElement.CE_ItemViewItem, styled, painter, view)
        role = (QPalette.ColorRole.HighlightedText if styled.state & QStyle.StateFlag.State_Selected
                else QPalette.ColorRole.Text)
        painter.save()
        painter.setClipRect(rect, Qt.ClipOperation.IntersectClip)
        painter.setPen(styled.palette.color(role))
        layout.draw(painter, QPointF(rect.x(), rect.y() + max(0, (rect.height() - height) / 2)))
        painter.restore()


class TemplateTree(QTreeWidget):
    fileDoubleClicked = Signal(str)

    def mouseDoubleClickEvent(self, event):
        position = event.position().toPoint()
        index = self.indexAt(position)
        name = index.data(Qt.ItemDataRole.UserRole) if index.column() == 0 else None
        if name and event.button() == Qt.MouseButton.LeftButton:
            option = QStyleOptionViewItem()
            self.initViewItemOption(option)
            self.itemDelegateForIndex(index).initStyleOption(option, index)
            option.rect = self.visualRect(index)
            style = self.style()
            checkbox = style.subElementRect(QStyle.SubElement.SE_ItemViewItemCheckIndicator, option, self)
            text = style.subElementRect(QStyle.SubElement.SE_ItemViewItemText, option, self)
            if text.contains(position) and not checkbox.contains(position):
                super().mouseDoubleClickEvent(event)
                self.fileDoubleClicked.emit(name)
                return
        super().mouseDoubleClickEvent(event)


class RecordNames(QAbstractListModel):
    SearchRole = Qt.ItemDataRole.UserRole + 1

    def __init__(self, parent):
        super().__init__(parent)
        self.names = []
        self.keys = []

    def refresh(self, records):
        self.beginResetModel()
        self.names = [record["name"] for record in records]
        self.keys = [fold(name) for name in self.names]
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.names)

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        if role == Qt.ItemDataRole.DisplayRole:
            return self.names[index.row()]
        if role == self.SearchRole:
            return self.keys[index.row()]
        return None


class MainWindow(QMainWindow):
    def __init__(self, settings=None):
        super().__init__()
        self.settings = settings if settings is not None else QSettings("WordSupport", "WordSupport")
        self.store = Store()
        self.executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="word-support-qt")
        self.report_cache = {}
        self.catalog_loaded = False
        self.reports = {}
        self.template_items = {}
        self.edits = {}
        self.record_index = None
        self.draft_values = {}
        self.saved = ("", {})
        self.setWindowTitle("Word Support · PySide6")
        screen = self.screen().availableGeometry()
        self.resize(min(1160, max(1, screen.width() - 32)),
                    min(730, max(1, screen.height() - 64)))
        workspace = QLabel(f"Dữ liệu · {Path(WORK_DIR).name or WORK_DIR}")
        workspace.setTextFormat(Qt.TextFormat.PlainText)
        workspace.setToolTip(WORK_DIR)
        self.statusBar().addPermanentWidget(workspace)
        self._build_layout()
        self._build_toolbar()
        self.templates.currentItemChanged.connect(self._update_template_actions)
        self._update_record_list()
        if self.store.load_error:
            self.statusBar().showMessage("Lỗi đọc hồ sơ")
            self.save_action.setEnabled(False)
        geometry = self.settings.value("window/geometry")
        if isinstance(geometry, QByteArray):
            self.restoreGeometry(geometry)

    def _build_layout(self):
        self.search = QLineEdit(placeholderText="Tìm tên hồ sơ, có thể gõ không dấu")
        self.names = RecordNames(self)
        self.filtered = QSortFilterProxyModel(self)
        self.filtered.setSourceModel(self.names)
        self.filtered.setFilterRole(RecordNames.SearchRole)
        self.records = QListView()
        self.records.setUniformItemSizes(True)
        self.records.setModel(self.filtered)
        self.search.textChanged.connect(self._filter_records)
        self.search.returnPressed.connect(self._open_first_result)
        move_to_list = self._action("Đi tới kết quả", self._focus_records, "Down")
        move_to_list.setShortcutContext(Qt.ShortcutContext.WidgetShortcut)
        self.search.addAction(move_to_list)
        self.records.clicked.connect(self._open_index)
        self.records.activated.connect(self._open_index)
        left = QWidget()
        left_layout = QVBoxLayout(left)
        left_layout.addWidget(QLabel("Hồ sơ đã lưu"))
        left_layout.addWidget(self.search)
        left_layout.addWidget(self.records)

        self.name = QLineEdit(placeholderText="Nhập tên hồ sơ")
        self.name.setAccessibleName("Tên hồ sơ")
        self.name.textChanged.connect(self._update_draft_status)
        self.name_error = QLabel()
        self.name_error.setStyleSheet("font-weight: bold")
        self.name_error.hide()
        self.hint = QLabel()
        self.hint.setWordWrap(True)
        self.fields = QFormLayout()
        self.fields.setRowWrapPolicy(QFormLayout.RowWrapPolicy.WrapLongRows)
        self.fields.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        fields_widget = QWidget()
        fields_widget.setLayout(self.fields)
        self.scroll = scroll = QScrollArea()
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setWidgetResizable(True)
        scroll.setWidget(fields_widget)
        center = QWidget()
        center_layout = QVBoxLayout(center)
        center_layout.addWidget(QLabel("Thông tin hồ sơ"))
        center_layout.addWidget(self.name)
        center_layout.addWidget(self.name_error)
        center_layout.addWidget(self.hint)
        self.completion_button = QPushButton("Trường cần hoàn tất")
        self.completion_button.setEnabled(False)
        self.completion_button.clicked.connect(self._show_completion)
        center_layout.addWidget(self.completion_button)
        center_layout.addWidget(scroll, 1)

        splitter = QSplitter()
        splitter.addWidget(left)
        splitter.addWidget(center)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([270, 550])
        self.setCentralWidget(splitter)

        self.templates = TemplateTree()
        self.templates.setHeaderLabels(["Tên tệp biểu mẫu", "Kiểm tra"])
        self.templates.setItemDelegateForColumn(0, TemplateNameDelegate(self.templates))
        self.templates.setTextElideMode(Qt.TextElideMode.ElideNone)
        header = self.templates.header()
        header.setStretchLastSection(False)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.sectionResized.connect(self.templates.scheduleDelayedItemsLayout)
        self.templates.itemChanged.connect(self._template_selection_changed)
        self.template_search = QLineEdit(placeholderText="Tìm mẫu hoặc nhóm")
        self.template_search.textChanged.connect(self._filter_templates)
        panel = QWidget()
        panel_layout = QVBoxLayout(panel)
        set_row = QHBoxLayout()
        self.set_combo = QComboBox()
        self.set_combo.setAccessibleName("Bộ biểu mẫu theo quy trình")
        self.set_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.set_combo.setMinimumContentsLength(12)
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
        choices = QHBoxLayout()
        for label, state in (("Chọn tất cả", Qt.CheckState.Checked), ("Bỏ chọn", Qt.CheckState.Unchecked)):
            button = QPushButton(label)
            button.clicked.connect(lambda checked=False, state=state: self._select_visible(state))
            choices.addWidget(button)
        panel_layout.addLayout(choices)
        panel_layout.addWidget(self.templates, 1)
        self.delete_template_button = QPushButton("Xóa mẫu…")
        self.delete_template_button.setEnabled(False)
        self.delete_template_button.clicked.connect(self._delete_current_template)
        panel_layout.addWidget(self.delete_template_button)
        self.templates.fileDoubleClicked.connect(lambda name: template_actions.open_template(self, name))
        self.template_dock = QDockWidget("Biểu mẫu Word", self)
        self.template_dock.setWidget(panel)
        self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.template_dock)
        self.resizeDocks([self.template_dock], [375], Qt.Orientation.Horizontal)

    def _action(self, text, callback, shortcut=None):
        action = QAction(text, self)
        if shortcut:
            action.setShortcut(QKeySequence(shortcut))
        action.triggered.connect(lambda checked=False: callback())
        return action

    def _build_toolbar(self):
        bar = self.addToolBar("Hồ sơ và biểu mẫu")
        bar.setMovable(False)
        records = self.menuBar().addMenu("Hồ sơ")
        templates = self.menuBar().addMenu("Biểu mẫu")
        data = self.menuBar().addMenu("Dữ liệu")
        self.save_action = self._action("Lưu hồ sơ", self.save_record, "Ctrl+S")
        for action in (self._action("Tìm hồ sơ", self.search.setFocus, "Ctrl+O"),
                       self._action("Hồ sơ mới", self.new_record, "Ctrl+N"), self.save_action,
                       self._action("Xuất Word…", self.export, "Ctrl+E"),
                       self._action("Nhập Excel/CSV…", lambda: import_dialog.import_records(self), "Ctrl+I")):
            records.addAction(action)
            bar.addAction(action)
        records.addAction(self._action("Xóa hồ sơ", self.delete_record))
        records.addAction(self._action("Tạo tệp Excel mẫu…", lambda: import_dialog.make_sample(self)))
        records.addAction(self._action("Xuất cập nhật Excel…", lambda: xlsx_dialog.export_linked_xlsx(self)))
        records.addAction(self._action("Chuyển vùng", self._cycle_focus, "F6"))
        records.addAction(self._action("Về vùng trước", lambda: self._cycle_focus(-1), "Shift+F6"))
        for title, callback in (
            ("Thêm biểu mẫu…", self.add_template),
            ("Mở mẫu", self._open_current_template),
            ("Chuyển nhóm…", lambda: template_actions.move_template(self, self._current_template())),
            ("Kiểm tra biểu mẫu…", lambda: template_actions.check_templates(self)),
            ("Mở thư mục mẫu", lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(str(Path(WORK_DIR) / "Templates")))),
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
        templates.addAction(self.template_dock.toggleViewAction())
        bar.addAction(self.template_dock.toggleViewAction())
        data.addAction(self._action("Tạo bản sao lưu…", lambda: backup_dialog.save_backup(self)))
        data.addAction(self._action("Khôi phục từ bản sao…", lambda: backup_dialog.restore_from_backup(self)))

        appearance = self.menuBar().addMenu("Giao diện")
        theme_group = QActionGroup(self)
        saved_theme = self.settings.value("appearance/theme", "system", type=str)
        themes = {"system": ("Theo hệ thống", Qt.ColorScheme.Unknown),
                  "light": ("Sáng", Qt.ColorScheme.Light),
                  "dark": ("Tối", Qt.ColorScheme.Dark)}
        self._fallback_palette = False
        saved_theme = saved_theme if saved_theme in themes else "system"
        for key, (title, scheme) in themes.items():
            action = self._action(title, lambda key=key, scheme=scheme: self._choose_theme(key, scheme))
            action.setCheckable(True)
            theme_group.addAction(action)
            appearance.addAction(action)
            action.setChecked(key == saved_theme)
        self._apply_theme(themes[saved_theme][1])

    def _choose_theme(self, key, scheme):
        self._apply_theme(scheme)
        self.settings.setValue("appearance/theme", key)

    def _apply_theme(self, scheme):
        app = QApplication.instance()
        if self._fallback_palette:
            app.setPalette(QPalette())
            self._fallback_palette = False
        hints = app.styleHints()
        hints.setColorScheme(scheme)
        if scheme != Qt.ColorScheme.Unknown and hints.colorScheme() != scheme:
            palette = app.style().standardPalette()
            if scheme == Qt.ColorScheme.Dark:
                roles = QPalette.ColorRole
                for role, color in (
                    (roles.Window, "#23262c"), (roles.Base, "#191c21"),
                    (roles.AlternateBase, "#30343c"), (roles.Button, "#30343c"),
                    (roles.WindowText, "#f1f3f5"), (roles.Text, "#f1f3f5"),
                    (roles.ButtonText, "#f1f3f5"), (roles.PlaceholderText, "#b8bec7"),
                    (roles.ToolTipBase, "#30343c"), (roles.ToolTipText, "#f1f3f5"),
                    (roles.Highlight, "#215ca0"), (roles.HighlightedText, "#ffffff"),
                ):
                    palette.setColor(role, QColor(color))
                for role in (roles.WindowText, roles.Text, roles.ButtonText):
                    palette.setColor(QPalette.ColorGroup.Disabled, role, QColor("#8b929e"))
            app.setPalette(palette)
            self._fallback_palette = True

    def _cycle_focus(self, step=1):
        focused = self.focusWidget()
        if focused in (self.search, self.records) or (focused and self.records.isAncestorOf(focused)):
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

    def _filter_records(self, query):
        self.filtered.setFilterFixedString(fold(query.strip()))
        self._sync_record_selection()

    def _update_record_list(self):
        self.names.refresh(self.store.records)
        self._sync_record_selection()

    def _sync_record_selection(self):
        index = QModelIndex()
        if self.record_index is not None:
            index = self.filtered.mapFromSource(self.names.index(self.record_index, 0))
        self.records.setCurrentIndex(index)
        if not index.isValid():
            self.records.clearSelection()

    def _focus_records(self):
        if self.filtered.rowCount():
            if not self.records.currentIndex().isValid():
                self.records.setCurrentIndex(self.filtered.index(0, 0))
            self.records.setFocus()

    def _open_first_result(self):
        if self.filtered.rowCount():
            self._open_index(self.filtered.index(0, 0))

    def _open_index(self, index):
        source = self.filtered.mapToSource(index)
        if not source.isValid() or source.row() == self.record_index:
            return
        row = source.row()
        if not self._can_leave():
            self._sync_record_selection()
            return
        self._load_draft(row)

    def _load_draft(self, index):
        self.record_index = index
        record = self.store.records[index] if index is not None else {"name": "", "values": {}}
        self.name.setText(record["name"])
        self.draft_values = dict(record["values"])
        self.saved = (record["name"].strip(), dict(record["values"]))
        self._render_fields()
        self._sync_record_selection()
        self.name.setFocus()

    def new_record(self):
        if self._can_leave():
            self._load_draft(None)

    def _snapshot(self):
        values = dict(self.draft_values)
        for field, entry in self.edits.items():
            value = entry.text().strip()
            if value:
                values[field] = value
            else:
                values.pop(field, None)
        return self.name.text().strip(), values

    def _update_draft_status(self):
        self.name_error.hide()
        draft = self._snapshot()
        if draft != self.saved:
            self.statusBar().showMessage("Hồ sơ có thay đổi chưa lưu")
        else:
            self.statusBar().clearMessage()
        self._update_completion_status(draft[1])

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
            name = next((value for field, value in values.items() if fold(field) in ("ho va ten", "ho ten")), "")
            name = name or next(iter(values.values()), "")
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
            self.record_index = self.store.save_record({"name": name, "values": values}, index)
        except OSError as exc:
            if not silent:
                QMessageBox.warning(self, "Không lưu được hồ sơ", str(exc))
            return False
        self.name.setText(name)
        self.draft_values = values
        self.saved = (name, dict(values))
        self._render_fields()
        self._update_record_list()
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
            self.store.delete_record(index)
        except OSError as exc:
            QMessageBox.warning(self, "Không xóa được hồ sơ", str(exc))
            return
        self._load_draft(None)
        self._update_record_list()
        self.statusBar().showMessage("Đã xóa hồ sơ")

    def known_fields(self):
        return list(dict.fromkeys(field for report in self.reports.values() for field in report.fields))

    def template_fields(self):
        return list(dict.fromkeys(field for name in self.selected_templates() for field in self.reports[name].fields))

    def _current_template(self):
        item = self.templates.currentItem()
        return item.data(0, Qt.ItemDataRole.UserRole) if item and not item.isHidden() else None

    def _update_template_actions(self):
        has_file = bool(self._current_template())
        self.delete_template_button.setEnabled(has_file)
        self.delete_template_action.setEnabled(has_file)
        name = self._current_template()
        self.required_fields_action.setEnabled(bool(name and self.reports[name].readable and not self.store.load_error))

    def _configure_required_fields(self):
        name = self._current_template()
        if not name or not self.reports[name].readable or self.store.load_error:
            return
        rules = self.store.template_required_fields.copy()
        dialog = RequiredFieldsDialog(self, name, self.reports[name].fields, rules.get(name, ()))
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        fields = dialog.required_fields()
        if fields:
            rules[name] = fields
        else:
            rules.pop(name, None)
        try:
            self.store.save_required_fields(rules)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không lưu được trường bắt buộc", str(exc))
            return
        self._update_completion_status(self._snapshot()[1])

    def _completion_issues(self, values):
        return {name: issues for name, fields in self.store.template_required_fields.items()
                if name in self.reports and (issues := check_required_fields(self.reports[name], values, fields))}

    def _update_completion_status(self, values):
        issues = self._completion_issues(values)
        selected = self.selected_templates()
        count = sum(len(issues.get(name, ())) for name in selected)
        self.completion_button.setText(f"Trường cần hoàn tất ({count})")
        self.completion_button.setEnabled(bool(count))
        with QSignalBlocker(self.templates):
            for name, item in self.template_items.items():
                report = self.reports[name]
                if name in issues:
                    status = f"Cần sửa {len(issues[name])}"
                else:
                    status = "Có lỗi" if report.errors else f"{len(report.fields)} trường"
                if item.text(1) != status:
                    item.setText(1, status)

    def _show_completion(self):
        issues = self._completion_issues(self._snapshot()[1])
        selected = {name: issues[name] for name in self.selected_templates() if name in issues}
        if selected:
            self._open_completion(selected, self.reports)

    def _open_completion(self, issues, reports):
        dialog = CompletionDialog(self, issues, reports)
        if dialog.exec() == QDialog.DialogCode.Accepted and dialog.field:
            if dialog.field not in self.edits:
                self.refresh_templates()
            entry = self.edits.get(dialog.field)
            if entry:
                self.scroll.ensureWidgetVisible(entry)
                entry.setFocus()
                entry.selectAll()

    def _delete_current_template(self):
        template_actions.remove_template(self, self._current_template())

    def _open_current_template(self):
        template_actions.open_template(self, self._current_template())

    def _filter_templates(self, text):
        query = fold(text.strip())
        for name, item in self.template_items.items():
            item.setHidden(bool(query) and query not in fold(name))
        for index in range(self.templates.topLevelItemCount()):
            group = self.templates.topLevelItem(index)
            if group.childCount():
                group.setHidden(all(group.child(row).isHidden() for row in range(group.childCount())))
                if query:
                    group.setExpanded(True)
        self._update_template_actions()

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
        self.edit_set_action.setEnabled(has_set)
        self.delete_set_action.setEnabled(has_set)
        missing = sum(path not in self.reports for path in self._active_template_paths()) if self.catalog_loaded else 0
        self.set_notice.setText(f"Bộ đang thiếu {missing} mẫu. Mở Sửa bộ đang chọn để xem." if missing else "")
        self.set_notice.setVisible(bool(missing))

    def _choose_template_set(self):
        self.store.active_template_set = self.set_combo.currentData()
        if self.store.active_template_set:
            self.template_search.clear()
            self._apply_template_set()
        self._update_template_set_notice()

    def _apply_template_set(self):
        paths = set(self._active_template_paths())
        with QSignalBlocker(self.templates):
            for name, item in self.template_items.items():
                item.setCheckState(0, Qt.CheckState.Checked if name in paths else Qt.CheckState.Unchecked)
        self._template_selection_changed(None, 0)

    def _edit_template_set(self, name=""):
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
            QMessageBox.warning(self, "Không lưu được bộ biểu mẫu", str(exc))
            return False
        self._reload_template_sets()
        return True

    def _select_visible(self, state):
        with QSignalBlocker(self.templates):
            for item in self.template_items.values():
                if not item.isHidden():
                    item.setCheckState(0, state)
        self._template_selection_changed(None, 0)

    def _checked_template_paths(self):
        return [name for name, item in self.template_items.items() if item.checkState(0) == Qt.CheckState.Checked]

    def selected_templates(self):
        checked = self._checked_template_paths()
        paths = self._active_template_paths()
        if paths:
            selected = set(checked)
            return [path for path in paths if path in selected]
        return checked

    def _template_selection_changed(self, _item, _column):
        if self.store.active_template_set:
            available = {path for path in self._active_template_paths() if path in self.template_items}
            if available != set(self._checked_template_paths()):
                self.set_combo.setCurrentIndex(0)
        _, self.draft_values = self._snapshot()
        self._render_fields()

    def _render_fields(self):
        self.edits.clear()
        while self.fields.rowCount():
            self.fields.removeRow(0)
        required_dates = {field for name in self.selected_templates() for field in self.reports[name].date_fields}
        fields = list(dict.fromkeys([*self.template_fields(), *self.draft_values]))
        self.hint.setText("" if fields else "Chọn biểu mẫu để hiện các trường cần nhập.")
        for field in fields:
            entry = QLineEdit(self.draft_values.get(field, ""))
            entry.textChanged.connect(self._update_draft_status)
            entry.returnPressed.connect(self.focusNextChild)
            entry.installEventFilter(self)
            label = QLabel(field)
            label.setTextFormat(Qt.TextFormat.PlainText)
            label.setWordWrap(True)
            entry.setAccessibleName(field)
            if field in required_dates:
                row = QWidget()
                layout = QVBoxLayout(row)
                layout.setContentsMargins(0, 0, 0, 0)
                layout.addWidget(entry)
                error = QLabel("Nhập ngày hợp lệ theo dạng dd/mm/yyyy.")
                error.setStyleSheet("font-weight: bold")
                error.setWordWrap(True)
                layout.addWidget(error)
                entry.textChanged.connect(lambda value, error=error: error.setVisible(
                    bool(value.strip()) and parse_date(value) is None))
                error.setVisible(bool(entry.text().strip()) and parse_date(entry.text()) is None)
                self.fields.addRow(label, row)
            else:
                self.fields.addRow(label, entry)
            self.edits[field] = entry
            self._add_suggestions(field, entry)
        self._update_draft_status()

    def eventFilter(self, watched, event):
        if event.type() == QEvent.Type.FocusIn and watched in self.edits.values():
            self.scroll.ensureWidgetVisible(watched)
        return super().eventFilter(watched, event)

    def _add_suggestions(self, field, entry):
        model = QStringListModel(entry)
        completer = QCompleter(model, entry)
        completer.setCompletionMode(QCompleter.CompletionMode.UnfilteredPopupCompletion)
        entry.setCompleter(completer)

        def update_query(text):
            model.setStringList(self.store.suggestions(field, text))
            if model.rowCount():
                completer.setCompletionPrefix("")
                completer.complete()

        entry.textEdited.connect(update_query)

    def refresh_templates(self, selected=None):
        if selected is None:
            selected = self.selected_templates() if self.catalog_loaded else self.store.ticked
        selected = set(self._active_template_paths() or selected)
        try:
            reports, cache, legacy = self._run_task("Đang đọc biểu mẫu…", scan_template_reports,
                                                    self.report_cache)
        except TaskCancelled:
            self.statusBar().showMessage("Đã hủy đọc biểu mẫu")
            return
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không đọc được biểu mẫu", str(exc))
            return
        self.reports, self.report_cache = reports, cache
        self.catalog_loaded = True
        with QSignalBlocker(self.templates):
            self.templates.clear()
            self.template_items.clear()
            groups = {}
            for name, report in reports.items():
                group = tpl_group(name)
                if group and group not in groups:
                    header = groups[group] = QTreeWidgetItem(self.templates, [group])
                    header.setFlags(header.flags() | Qt.ItemFlag.ItemIsAutoTristate)
                    header.setCheckState(0, Qt.CheckState.Unchecked)
                status = "Có lỗi" if report.errors else f"{len(report.fields)} trường"
                item = QTreeWidgetItem(groups.get(group, self.templates), [name.rsplit("/", 1)[-1], status])
                item.setCheckState(0, Qt.CheckState.Checked if name in selected else Qt.CheckState.Unchecked)
                item.setToolTip(0, name)
                item.setData(0, Qt.ItemDataRole.UserRole, name)
                self.template_items[name] = item
            self.templates.expandAll()
        self._filter_templates(self.template_search.text())
        self._template_selection_changed(None, 0)
        self._update_template_set_notice()
        if legacy:
            self.statusBar().showMessage(f"Có {len(legacy)} mẫu DOC cần chuyển sang DOCX")

    def add_template(self):
        template_actions.add_templates(self)

    def _approve_export(self, reports):
        details = []
        for name, report in reports.items():
            for issue in report.issues:
                details.append(f"{name} · {issue.location} — {issue.message}")
            if report.missing:
                details.append(f"{name} · Trường để trống — {', '.join(report.missing)}")
        if not details:
            return True
        dialog = QMessageBox(QMessageBox.Icon.Warning, "Kiểm tra trước khi xuất",
                             "Xem chi tiết các trường trống và lỗi biểu mẫu.", parent=self)
        dialog.setDetailedText("\n".join(details))
        proceed = dialog.addButton("Tiếp tục xuất", QMessageBox.ButtonRole.AcceptRole)
        cancel = dialog.addButton(QMessageBox.StandardButton.Cancel)
        dialog.setDefaultButton(cancel)
        dialog.exec()
        return dialog.clickedButton() == proceed

    def export(self):
        missing = []
        for path in self._active_template_paths():
            try:
                present = path in self.reports and tpl_path(path).is_file()
            except (OSError, ValueError):
                present = False
            if not present:
                missing.append(path)
        if missing:
            dialog = QMessageBox(QMessageBox.Icon.Warning, "Bộ biểu mẫu thiếu tệp",
                                 "Mở Sửa bộ đang chọn để thay hoặc bỏ mẫu bị thiếu.", parent=self)
            dialog.setDetailedText("\n".join(missing))
            dialog.exec()
            return
        pending = self.selected_templates()
        if not pending:
            QMessageBox.information(self, "Chọn biểu mẫu", "Chọn ít nhất một mẫu để xuất Word.")
            return
        name, values = self._snapshot()
        required_fields = self.store.template_required_fields
        results, output, notice = {}, None, ""
        while pending:
            try:
                reports = self._run_task("Đang kiểm tra biểu mẫu…", check_export, pending, values, required_fields)
            except TaskCancelled:
                self.statusBar().showMessage("Đã hủy kiểm tra trước khi xuất")
                return
            incomplete = {template: report.required_issues for template, report in reports.items()
                          if report.required_issues}
            if incomplete:
                self._open_completion(incomplete, reports)
                return
            if not self._approve_export(reports):
                return
            if output is None:
                output = QFileDialog.getExistingDirectory(self, "Thư mục xuất Word",
                                                           self.store.out_dir or str(Path.home()))
                if not output:
                    return
                if self._snapshot() != self.saved or self.record_index is None:
                    if self.save_record(silent=True):
                        name, values = self.saved
                    elif name or values:
                        notice = "Hồ sơ chưa được lưu. Dùng Lưu hồ sơ để xem chi tiết."
            approved = {template: report.missing for template, report in reports.items()}
            attempt = self._run_task("Đang xuất Word…", export_batch, pending, values, name or "HoSo",
                                     output, approved, required_fields, stop_after_file=True)
            self.store.out_dir = output
            results.update((row.name, row) for row in attempt)
            pending = self._show_export_results(list(results.values()), output, notice)

    def _show_export_results(self, rows, output, notice=""):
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
                                              f"{exc}\nThoát ứng dụng?", buttons.Yes | buttons.No, buttons.No)
                if answer != buttons.Yes:
                    event.ignore()
                    return
        self.settings.setValue("window/geometry", self.saveGeometry())
        self.settings.sync()
        self.executor.shutdown(wait=False)
        event.accept()


def run_gui():
    app = QApplication([])
    window = MainWindow()
    window.show()
    if window.store.load_error:
        QMessageBox.warning(window, "Không đọc được dữ liệu", window.store.load_error)
    QTimer.singleShot(0, window.refresh_templates)
    return app.exec()
