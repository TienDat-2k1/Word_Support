"""Interactive designer for the input form used by the profile window."""
from dataclasses import replace
from uuid import uuid4

from PySide6.QtCore import QByteArray, QEvent, QSignalBlocker, Qt, QTimer
from PySide6.QtGui import QAction, QKeySequence, QPalette, QShortcut, QUndoCommand, QUndoStack
from PySide6.QtWidgets import (
    QComboBox, QDialog, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QInputDialog, QLabel, QLineEdit,
    QMenu, QMessageBox, QPushButton, QScrollArea, QSplitter, QStackedWidget, QStatusBar,
    QToolButton, QTreeWidgetItem, QVBoxLayout, QWidget,
)

from src.services.data_validation import check_rule
from src.services.form_layout import (
    SCOPES, FormField, FormGroup, export_layout, layout_fields, new_layout, read_layout, suggested_groups,
)
from src.services.placeholder_service import split_record
from src.services.template_validation_service import bind_report
from src.ui_pyside.appearance import set_state, widget_styles
from src.ui_pyside.form_field_properties import FieldProperties
from src.ui_pyside.form_layout_view import (
    CURRENT, INPUT, KEY, NAME, OPTIONS, PROPERTIES, REQUIRED, WIDTH, CatalogTree, LayoutTree, widget_options,
)
from src.ui_pyside.form_renderer import (
    configure_editor, create_editor, field_card, label_position, place_group, plain_label, set_editor_value,
)
from src.ui_pyside.icons import icon
from src.utils.file_utils import file_error_message
from src.utils.text_utils import fold

ALL_RECORDS = "*"
LEGACY_PREFIX = "legacy:"


def button(layout, title, callback, *, primary=False):
    widget = QPushButton(title)
    widget.setAutoDefault(False)
    if primary:
        widget.setProperty("primaryAction", True)
    widget.clicked.connect(callback)
    layout.addWidget(widget)
    return widget


def heading(title=""):
    label = plain_label(title)
    label.setProperty("sectionHeading", True)
    return label


def scroll_area(widget):
    scroll = QScrollArea()
    scroll.setWidgetResizable(True)
    scroll.setFrameShape(QFrame.Shape.NoFrame)
    scroll.setWidget(widget)
    return scroll


def combo(values):
    widget = QComboBox()
    for key, label in values.items():
        widget.addItem(label, key)
    return widget


class LayoutChange(QUndoCommand):
    def __init__(self, dialog, before, after, selection, description):
        super().__init__(description)
        self.dialog, self.before, self.after = dialog, before, after
        self.old_selection = dialog.selection
        self.selection = selection

    def undo(self):
        self.dialog.show_layout(self.before, self.old_selection)

    def redo(self):
        self.dialog.show_layout(self.after, self.selection)


class FormDesigner(QDialog):
    def __init__(self, window, template_name="", report=None):
        super().__init__(window)
        self.window, self.repository = window, window.form_repository
        self.registry = window.field_catalog
        self.origin = template_name
        self.origin_report = report
        self.selection = ("", "")
        self.preview_values = {}
        self.catalog_items = {}
        self.catalog_search_keys = {}
        self.catalog_groups = {}
        self.catalog_selection = None
        self.layout_groups = {}
        self.layout_rows = {}
        self.row_state = {}
        self.removed = {}
        self.collapsed = set()
        self.preview_grids = []
        self.group_widgets = {}
        self.inheritance_key = None
        self.inherited = {}
        self.canvas_timer = QTimer(self, singleShot=True, interval=0)
        self.canvas_timer.timeout.connect(self.render_canvas)
        self.search_timer = QTimer(self, singleShot=True, interval=100)
        self.search_timer.timeout.connect(self.filter_catalog)
        self.history = QUndoStack(self)
        self.setWindowTitle("Word Support — Cấu hình trường nhập")
        self.setWindowFlag(Qt.WindowType.WindowMaximizeButtonHint, True)
        self.setStyleSheet(widget_styles(self.palette()))
        screen = self.screen().availableGeometry()
        self.resize(min(1100, screen.width() - 24), min(700, screen.height() - 42))
        root = QVBoxLayout(self)
        root.setContentsMargins(8, 8, 8, 5)
        self.build_toolbar(root)
        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.splitter.setChildrenCollapsible(False)
        root.addWidget(self.splitter, 1)
        self.build_catalog_panel()
        self.build_layout_panel()
        self.status = QStatusBar()
        self.status.setSizeGripEnabled(False)
        self.status_count = plain_label()
        self.status_detail = plain_label()
        self.status.addPermanentWidget(self.status_count, 1)
        self.status.addPermanentWidget(self.status_detail)
        root.addWidget(self.status)
        self.splitter.setSizes([300, 700])
        self.splitter.setStretchFactor(1, 1)
        stored = window.settings.value("forms/splitterTwoPane")
        if isinstance(stored, QByteArray):
            self.splitter.restoreState(stored)
        window.field_registry_changed.connect(self.refresh_registry)
        self.build_catalog()
        self.load_scope("template" if template_name else "shared", template_name)

    def build_toolbar(self, root):
        toolbar = QHBoxLayout()
        root.addLayout(toolbar)
        self.scope = combo(SCOPES)
        self.scope.setAccessibleName("Phạm vi áp dụng")
        self.scope_id = QComboBox()
        self.scope_id.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.scope_id.setMinimumContentsLength(10)
        self.scope_id.setAccessibleName("Biểu mẫu hoặc bộ biểu mẫu")
        self.configs = QComboBox()
        self.configs.setMinimumContentsLength(11)
        self.configs.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.configs.setAccessibleName("Cấu hình")
        toolbar.addWidget(QLabel("Phạm vi"))
        toolbar.addWidget(self.scope)
        toolbar.addWidget(self.scope_id, 1)
        toolbar.addWidget(QLabel("Cấu hình"))
        toolbar.addWidget(self.configs, 1)
        self.scope.activated.connect(self.change_scope)
        self.scope_id.activated.connect(self.change_scope_target)
        self.configs.activated.connect(self.switch_configuration)
        for title, action, key, glyph in (
            ("Hoàn tác", self.history.createUndoAction(self), QKeySequence.StandardKey.Undo, "undo"),
            ("Làm lại", self.history.createRedoAction(self), QKeySequence.StandardKey.Redo, "redo"),
        ):
            control = QToolButton()
            action.setText(title)
            action.setIcon(icon(glyph))
            action.setShortcut(key)
            control.setDefaultAction(action)
            control.setAccessibleName(title)
            toolbar.addWidget(control)
            self.addAction(action)
        toolbar.addStretch(1)
        self.preview_button = button(toolbar, "Xem trước", self.toggle_preview)
        self.preview_button.setCheckable(True)
        more = QToolButton(text="Quản lý")
        more.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(more)
        menu.addAction("Tạo cấu hình…", self.create_new)
        menu.addAction("Đổi tên cấu hình…", self.rename_configuration)
        menu.addAction("Đổi phạm vi của cấu hình này…", self.move_configuration)
        menu.addAction("Nhân bản và lưu…", lambda: self.save(copy=True))
        self.delete_config = menu.addAction("Xóa cấu hình đã lưu…", self.delete_configuration)
        self.activate = QAction("Dùng cho phạm vi này", menu, checkable=True)
        menu.addAction(self.activate)
        self.activate.toggled.connect(self.update_status)
        menu.addSeparator()
        menu.addAction("Nhập cấu hình JSON…", self.import_layout)
        menu.addAction("Xuất cấu hình JSON…", self.export_layout)
        menu.addAction("Khôi phục bố cục mặc định", self.restore_default)
        menu.addAction("Khôi phục kho cấu hình trước…", self.restore_library)
        menu.addAction("Kiểm tra tham chiếu trường", self.check_references)
        more.setMenu(menu)
        toolbar.addWidget(more)
        self.save_button = button(toolbar, "Lưu cấu hình", self.save, primary=True)

    def build_catalog_panel(self):
        left = self.panel("Chọn trường dữ liệu")
        self.catalog_panel = left.parentWidget()
        self.search = QLineEdit(placeholderText="Tìm trường…", clearButtonEnabled=True)
        self.search.setAccessibleName("Tìm trường theo tên hoặc alias")
        self.search.textChanged.connect(lambda: self.search_timer.start())
        left.addWidget(self.search)
        label = plain_label("Danh mục chuẩn")
        label.setProperty("muted", True)
        left.addWidget(label)
        self.catalog = CatalogTree(headerHidden=True, dragEnabled=True, uniformRowHeights=True)
        self.catalog.itemChanged.connect(self.catalog_checked)
        left.addWidget(self.catalog, 1)
        bulk = QHBoxLayout()
        left.addLayout(bulk)
        select_all = button(bulk, "Chọn tất cả", lambda: self.select_all(True))
        clear = button(bulk, "Bỏ chọn", lambda: self.select_all(False))
        select_all.setToolTip("Chọn tất cả trường đang hoạt động, kể cả trường bị lọc")
        clear.setToolTip("Bỏ chọn toàn bộ danh mục, kể cả trường bị lọc")

    def build_layout_panel(self):
        right = self.panel("Sắp xếp trường nhập")
        title_bar = QHBoxLayout()
        right.addLayout(title_bar)
        self.design_hint = plain_label("Kéo thả để đổi thứ tự")
        self.design_hint.setProperty("muted", True)
        title_bar.addWidget(self.design_hint)
        title_bar.addStretch(1)
        self.properties_button = button(title_bar, "Thuộc tính…", self.open_properties)
        self.properties_button.setIcon(icon("gear"))
        self.context = combo({"": "Hồ sơ hiện tại"})
        self.context.activated.connect(self.render_canvas)
        title_bar.addWidget(self.context)
        self.context.hide()
        self.pages = QStackedWidget()
        right.addWidget(self.pages, 1)
        self.tree = LayoutTree()
        self.tree.choice.changed.connect(self.quick_edit)
        self.tree.itemChanged.connect(self.required_changed)
        self.tree.currentItemChanged.connect(self.tree_selection)
        self.tree.itemClicked.connect(self.row_clicked)
        self.tree.itemDoubleClicked.connect(self.row_double_clicked)
        self.tree.field_dropped.connect(self.place_field)
        self.tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self.context_menu)
        self.tree.itemExpanded.connect(self.group_expansion_changed)
        self.tree.itemCollapsed.connect(self.group_expansion_changed)
        self.pages.addWidget(self.tree)
        for key, action in (("Alt+Up", lambda: self.shift_selection(-1)), ("Alt+Down", lambda: self.shift_selection(1)),
                            ("Delete", self.remove_field), ("Alt+Return", self.open_properties)):
            shortcut = QShortcut(QKeySequence(key), self.tree)
            shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
            shortcut.activated.connect(action)
        self.canvas = QWidget()
        self.canvas_layout = QVBoxLayout(self.canvas)
        self.canvas_layout.setContentsMargins(5, 5, 5, 5)
        self.canvas_scroll = scroll_area(self.canvas)
        self.canvas_scroll.viewport().installEventFilter(self)
        self.pages.addWidget(self.canvas_scroll)
        self.design_buttons = QWidget()
        group_bar = QHBoxLayout(self.design_buttons)
        group_bar.setContentsMargins(0, 0, 0, 0)
        right.addWidget(self.design_buttons)
        button(group_bar, "Thêm nhóm", self.add_group).setIcon(icon("new"))
        button(group_bar, "Gợi ý từ mẫu", self.suggest)
        group_bar.addStretch()

    def panel(self, title):
        panel = QFrame()
        panel.setProperty("panel", True)
        self.splitter.addWidget(panel)
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.addWidget(heading(title))
        return layout

    def build_catalog(self):
        self.catalog_selection = None
        expanded = {name: item.isExpanded() for name, item in self.catalog_groups.items()}
        scroll = self.catalog.verticalScrollBar().value()
        with QSignalBlocker(self.catalog):
            self.catalog.clear()
            self.catalog_groups.clear()
            self.catalog_items.clear()
            self.catalog_search_keys.clear()
            for entry in self.registry.definitions:
                if entry.group not in self.catalog_groups:
                    group = QTreeWidgetItem(self.catalog, [entry.group])
                    group.setFlags((group.flags() | Qt.ItemFlag.ItemIsUserCheckable) & ~Qt.ItemFlag.ItemIsDragEnabled)
                    font = group.font(NAME)
                    font.setBold(True)
                    group.setFont(NAME, font)
                    group.setBackground(NAME, self.palette().alternateBase())
                    self.catalog_groups[entry.group] = group
                    group.setExpanded(expanded.get(entry.group, True))
                name = entry.display_name + (" · Ngừng sử dụng" if entry.status != "active" else "")
                item = QTreeWidgetItem(self.catalog_groups[entry.group], [name])
                item.setData(0, KEY, entry.field_id)
                description = " · ".join(dict.fromkeys((entry.display_name, entry.canonical_name,
                                                        *entry.alternate_names)))
                item.setToolTip(0, description)
                self.catalog_search_keys[entry.field_id] = fold(description)
                self.catalog_items[entry.field_id] = item
        self.filter_catalog()
        self.catalog.verticalScrollBar().setValue(scroll)

    def filter_catalog(self):
        query = fold(self.search.text().strip())
        for key, item in self.catalog_items.items():
            hidden = query not in self.catalog_search_keys[key]
            if item.isHidden() != hidden:
                item.setHidden(hidden)
        for group in self.catalog_groups.values():
            group.setHidden(all(group.child(i).isHidden() for i in range(group.childCount())))
            if query and not group.isHidden():
                group.setExpanded(True)

    def sync_catalog(self, present):
        self.catalog_selection = frozenset(present)
        checked, unchecked = Qt.CheckState.Checked, Qt.CheckState.Unchecked
        with QSignalBlocker(self.catalog):
            for key, item in self.catalog_items.items():
                live = self.registry.by_id[key].status == "active"
                flags = item.flags()
                if live:
                    flags |= Qt.ItemFlag.ItemIsDragEnabled | Qt.ItemFlag.ItemIsUserCheckable
                elif key in present:
                    flags = (flags | Qt.ItemFlag.ItemIsUserCheckable) & ~Qt.ItemFlag.ItemIsDragEnabled
                else:
                    flags &= ~(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsDragEnabled)
                if item.flags() != flags:
                    item.setFlags(flags)
                state = checked if key in present else unchecked
                if item.checkState(0) != state or item.data(0, Qt.ItemDataRole.CheckStateRole) is None:
                    item.setCheckState(0, state)
            for group in self.catalog_groups.values():
                children = [group.child(i) for i in range(group.childCount())
                            if group.child(i).flags() & Qt.ItemFlag.ItemIsUserCheckable]
                total = sum(child.checkState(0) == checked for child in children)
                state = checked if children and total == len(children) else (
                    Qt.CheckState.PartiallyChecked if total else unchecked)
                group.setCheckState(0, state)
                group.setFlags(group.flags() | Qt.ItemFlag.ItemIsUserCheckable if children else
                               group.flags() & ~Qt.ItemFlag.ItemIsUserCheckable)

    def catalog_checked(self, item, column):
        if column != 0:
            return
        ids = [item.data(0, KEY)] if item.parent() else [
            item.child(i).data(0, KEY) for i in range(item.childCount())]
        self.set_catalog_selection(ids, item.checkState(0) == Qt.CheckState.Checked)

    def select_all(self, checked):
        self.set_catalog_selection(self.catalog_items, checked)

    def set_catalog_selection(self, ids, checked):
        groups = self.layout_data.groups
        present = layout_fields(self.layout_data)
        if not checked:
            remove = set(ids)
            result = [replace(group, fields=tuple(item for item in group.fields if item.field_id not in remove))
                      for group in groups]
            if tuple(result) != groups:
                self.change_groups(result, "Bỏ chọn trường")
            else:
                self.sync_catalog(present)
            return
        fields = {group.group_id: list(group.fields) for group in groups}
        by_title = {}
        for group in groups:
            by_title.setdefault(group.title, group.group_id)
        group_list = list(groups)
        first = None
        for key in ids:
            definition = self.registry.by_id.get(key)
            if key in present or not definition or definition.status != "active":
                continue
            previous = self.removed.get(key)
            if previous and previous[0] in fields:
                group_id, index, entry = previous
                fields[group_id].insert(min(index, len(fields[group_id])), entry)
            else:
                group_id = by_title.get(definition.group)
                if group_id is None:
                    group = FormGroup(uuid4().hex, definition.group)
                    group_list.append(group)
                    fields[group.group_id] = []
                    by_title[definition.group] = group_id = group.group_id
                entry = previous[2] if previous else FormField(
                    key, span=2 if definition.effective_type == "text" else 1)
                fields[group_id].append(entry)
            first = first or (group_id, key)
        if first:
            self.change_groups((replace(group, fields=tuple(fields[group.group_id])) for group in group_list),
                               "Chọn trường", self.selection if self.selected_field() else first)
        else:
            self.sync_catalog(present)

    def refresh_registry(self):
        self.registry = self.window.field_catalog
        self.inheritance_key = None
        self.build_catalog()
        self.show_layout(self.layout_data, self.selection)

    def load_layout(self, layout, activate, *, dirty=False):
        self.preview_values.clear()
        self.collapsed.clear()
        self.removed.clear()
        self.history.clear()
        self.baseline = layout if not dirty else None
        self.initially_active = activate
        with QSignalBlocker(self.activate):
            self.activate.setChecked(activate)
        first = next((group for group in layout.groups if group.fields), None)
        self.show_layout(layout, (first.group_id, first.fields[0].field_id) if first else ("", ""), loading=True)

    def show_layout(self, layout, selection, *, loading=False):
        old = getattr(self, "layout_data", None)
        self.layout_data = layout
        present = layout_fields(layout)
        if old and not loading and old.groups != layout.groups:
            for group in old.groups:
                for index, item in enumerate(group.fields):
                    if item.field_id not in present:
                        self.removed[item.field_id] = group.group_id, index, item
        if selection[1] not in present:
            selection = (selection[0], "") if self.group(selection[0]) else ("", "")
        self.selection = selection
        if loading or old is None or (old.scope, old.scope_id, old.form_id, old.form_name) != (
                layout.scope, layout.scope_id, layout.form_id, layout.form_name):
            self.sync_toolbar()
        if self.catalog_selection != present.keys():
            self.sync_catalog(present)
        self.sync_tree()
        if self.preview_button.isChecked():
            self.load_contexts()
            self.canvas_timer.start()
        self.update_status()

    def sync_toolbar(self):
        layout = self.layout_data
        self.scope.setCurrentIndex(self.scope.findData(layout.scope))
        self.load_scope_choices(layout.scope_id)
        with QSignalBlocker(self.configs):
            self.configs.clear()
            for saved in self.layouts_for(layout.scope, layout.scope_id):
                name = layout.form_name if saved.form_id == layout.form_id else saved.form_name
                self.configs.addItem(name, saved.form_id)
            if self.configs.findData(layout.form_id) < 0:
                self.configs.insertItem(0, layout.form_name, layout.form_id)
            self.configs.setCurrentIndex(self.configs.findData(layout.form_id))
        self.delete_config.setEnabled(layout.form_id in self.repository.library.layouts)

    def layouts_for(self, scope, scope_id):
        return [layout for layout in self.repository.library.layouts.values()
                if (layout.scope, layout.scope_id) == (scope, scope_id)]

    def load_scope(self, scope, scope_id):
        library = self.repository.library
        available = self.layouts_for(scope, scope_id)
        active = next((layout for layout in available if layout.form_id in library.active), None)
        seed = active or (available[0] if available else None)
        if seed is None:
            if scope in ("set", "template") and not scope_id:
                groups = ()
            elif scope == "set":
                reports = (self.report_for(name) for name in self.window.store.template_sets.get(scope_id, ()))
                groups = suggested_groups(self.registry, (field for report in reports if report
                                                           for field in report.profile_fields))
            else:
                groups = self.suggestions(scope_id)
            seed = new_layout(form_name="Mặc định", scope=scope, scope_id=scope_id, groups=groups)
        self.load_layout(seed, seed.form_id in library.active or not available)

    def change_scope(self):
        scope = self.scope.currentData()
        if self.can_leave():
            self.load_scope(scope, "")
        else:
            self.sync_toolbar()

    def change_scope_target(self):
        scope, target = self.scope.currentData(), self.scope_id.currentData() or ""
        if self.can_leave():
            self.load_scope(scope, target)
        else:
            self.sync_toolbar()

    def switch_configuration(self):
        selected = self.configs.currentData()
        if selected == self.layout_data.form_id:
            return
        if not self.can_leave():
            self.sync_toolbar()
            return
        library = self.repository.library
        if layout := library.layouts.get(selected):
            self.load_layout(layout, selected in library.active)
        else:
            self.sync_toolbar()

    def load_scope_choices(self, selected):
        scope = self.scope.currentData()
        options = (self.window.reports if scope == "template"
                   else self.window.store.template_sets if scope == "set" else ())
        self.scope_id.clear()
        if scope in ("set", "template"):
            self.scope_id.addItem("Chọn phạm vi…", "")
        for key in sorted(set(options) | ({selected} if selected else set()), key=fold):
            self.scope_id.addItem(self.window._template_title(key) if scope == "template" and key in options else key, key)
        self.scope_id.setCurrentIndex(max(0, self.scope_id.findData(selected)))
        self.scope_id.setVisible(scope in ("set", "template"))

    def load_contexts(self):
        previous = self.context.currentData()
        self.context.clear()
        roles = sorted({slot for report in self.scope_reports() for slot, _ in report.record_fields})
        if roles:
            self.context.addItem("Tất cả hồ sơ", ALL_RECORDS)
        self.context.addItem("Hồ sơ hiện tại", "")
        for role in roles:
            self.context.addItem(f"Hồ sơ {role.removeprefix('record')}", role)
        self.context.setCurrentIndex(max(0, self.context.findData(previous)))
        self.context.setVisible(self.preview_button.isChecked() and self.context.count() > 1)

    def change(self, layout, description, selection=None):
        if layout != self.layout_data:
            self.history.push(LayoutChange(self, self.layout_data, layout, selection or self.selection, description))

    def change_groups(self, groups, description, selection=None):
        self.change(replace(self.layout_data, groups=tuple(groups)), description, selection)

    def group(self, key=None):
        return next((group for group in self.layout_data.groups if group.group_id == (key or self.selection[0])), None)

    def selected_field(self):
        group = self.group()
        return next((item for item in group.fields if item.field_id == self.selection[1]), None) if group else None

    def select(self, group, field_id=""):
        self.selection = group, field_id
        row = self.layout_rows.get(field_id) if field_id else self.layout_groups.get(group)
        if self.tree.currentItem() is not row:
            with QSignalBlocker(self.tree):
                self.tree.setCurrentItem(row)
        self.properties_button.setEnabled(bool(self.selected_field()))

    def tree_selection(self, current, _previous):
        parent = current.parent() if current else None
        self.selection = ((parent.data(NAME, KEY), current.data(NAME, KEY)) if parent
                          else (current.data(NAME, KEY), "") if current else ("", ""))
        self.properties_button.setEnabled(bool(parent))

    def group_expansion_changed(self, item):
        if item.isExpanded():
            self.collapsed.discard(item.data(NAME, KEY))
        else:
            self.collapsed.add(item.data(NAME, KEY))

    def row_clicked(self, row, column):
        if column == PROPERTIES:
            if row.parent():
                self.open_properties()
            else:
                self.context_menu(self.tree.visualItemRect(row).center())
        elif row.parent() and column in (INPUT, WIDTH):
            self.tree.editItem(row, column)

    def row_double_clicked(self, row, column):
        if row.parent() and column == NAME:
            self.open_properties()

    def width_options(self, group, item):
        current = ("custom" if item.width else
                   "full" if item.span >= group.columns else
                   "half" if group.columns == 2 else
                   "group" if item.span == 1 else "custom")
        options = [("full", "Cả dòng")]
        if group.columns == 2:
            options.append(("half", "Nửa dòng"))
        else:
            options.append(("group", "Theo nhóm"))
        if current == "custom":
            options.append(("custom", "Tùy chỉnh"))
        return current, tuple(options)

    def sync_tree(self):
        scroll = self.tree.verticalScrollBar().value()
        group_ids = {group.group_id for group in self.layout_data.groups}
        field_ids = set(layout_fields(self.layout_data))
        inherited_ids = {field_id for _, field_id in self.inherited_rules()}
        with QSignalBlocker(self.tree):
            for key in self.layout_rows.keys() - field_ids:
                row = self.layout_rows.pop(key)
                row.parent().takeChild(row.parent().indexOfChild(row))
                self.row_state.pop(key, None)
            for order, group in enumerate(self.layout_data.groups):
                key = group.group_id
                row = self.layout_groups.get(key)
                if row is None:
                    row = QTreeWidgetItem()
                    row.setData(NAME, KEY, key)
                    row.setIcon(PROPERTIES, icon("gear"))
                    row.setToolTip(PROPERTIES, "Tùy chọn nhóm")
                    font = row.font(NAME)
                    font.setBold(True)
                    row.setFont(NAME, font)
                    for column in range(self.tree.columnCount()):
                        row.setBackground(column, self.palette().brush(QPalette.ColorRole.AlternateBase))
                    self.layout_groups[key] = row
                index = self.tree.indexOfTopLevelItem(row)
                if index != order:
                    if index >= 0:
                        self.tree.takeTopLevelItem(index)
                    self.tree.insertTopLevelItem(order, row)
                row.setExpanded(key not in self.collapsed)
                if row.text(NAME) != group.title:
                    row.setText(NAME, group.title)
                    row.setToolTip(NAME, group.title)
                for index, item in enumerate(group.fields):
                    self.sync_row(row, group, index, item, item.field_id in inherited_ids)
            for key in self.layout_groups.keys() - group_ids:
                row = self.layout_groups.pop(key)
                self.tree.takeTopLevelItem(self.tree.indexOfTopLevelItem(row))
            self.select(*self.selection)
        self.tree.verticalScrollBar().setValue(scroll)

    def sync_row(self, parent, group, order, item, inherited):
        key = item.field_id
        row = self.layout_rows.get(key)
        if row is None:
            row = QTreeWidgetItem()
            row.setData(NAME, KEY, key)
            row.setFlags(row.flags() | Qt.ItemFlag.ItemIsEditable | Qt.ItemFlag.ItemIsUserCheckable)
            row.setIcon(NAME, icon("drag"))
            row.setIcon(PROPERTIES, icon("gear"))
            row.setToolTip(PROPERTIES, "Thuộc tính trường")
            row.setTextAlignment(REQUIRED, Qt.AlignmentFlag.AlignCenter)
            self.layout_rows[key] = row
        previous = row.parent()
        if previous != parent or parent.indexOfChild(row) != order:
            if previous:
                previous.takeChild(previous.indexOfChild(row))
            parent.insertChild(order, row)
        definition = self.registry.by_id.get(key)
        state = (item, group.columns, definition, inherited)
        if self.row_state.get(key) == state:
            return
        self.row_state[key] = state
        name = item.label or (definition.display_name if definition else "Trường chưa ánh xạ")
        row.setText(NAME, f"{name} · Ngừng sử dụng" if definition and definition.status != "active" else name)
        details = definition.canonical_name if definition else "Tham chiếu không có trong danh mục"
        if definition and definition.status != "active":
            details += " · Ngừng sử dụng"
        row.setToolTip(NAME, name + (" · " + details if details != name else ""))
        inputs = widget_options(definition, item.widget)
        width, widths = self.width_options(group, item)
        for column, value, options in ((INPUT, item.widget, inputs), (WIDTH, width, widths)):
            row.setText(column, dict(options)[value])
            row.setData(column, CURRENT, value)
            row.setData(column, OPTIONS, options)
        row.setToolTip(INPUT, "Sửa danh sách trong Thuộc tính → Chung."
                       if item.input_kind(definition) == "choice" else "")
        row.setCheckState(REQUIRED, Qt.CheckState.Checked if item.required else
                          Qt.CheckState.PartiallyChecked if inherited else Qt.CheckState.Unchecked)
        row.setToolTip(REQUIRED, "Bắt buộc theo biểu mẫu Word" if inherited else "Bắt buộc trong cấu hình này")

    def required_changed(self, row, column):
        if column == REQUIRED and row.parent():
            self.select(row.parent().data(NAME, KEY), row.data(NAME, KEY))
            inherited = any(key == self.selection[1] for _, key in self.inherited_rules())
            checked = row.checkState(REQUIRED) == Qt.CheckState.Checked
            self.change_field("required", checked)
            if inherited and not checked:
                with QSignalBlocker(self.tree):
                    row.setCheckState(REQUIRED, Qt.CheckState.PartiallyChecked)

    def quick_edit(self, field_id, column, value):
        row = self.layout_rows[field_id]
        self.select(row.parent().data(NAME, KEY), field_id)
        if column == INPUT:
            if value == "choice":
                self.open_properties(choose_options=True)
            else:
                self.change_field("widget", value)
        elif value == "custom":
            self.open_properties(advanced=True)
        else:
            item = self.selected_field()
            span = self.group().columns if value == "full" else 1
            self.replace_field(replace(item, span=span, width=0))

    def change_field(self, key, value):
        if item := self.selected_field():
            definition = self.registry.by_id.get(item.field_id)
            if key == "widget" and value not in dict(widget_options(definition, item.widget)):
                return
            self.replace_field(replace(item, **{key: value}))

    def replace_field(self, updated):
        group = self.group()
        if group:
            fields = tuple(updated if item.field_id == updated.field_id else item for item in group.fields)
            self.change_groups((replace(group, fields=fields) if value == group else value
                                for value in self.layout_data.groups), "Đổi thuộc tính trường")

    def field_properties(self):
        group, item = self.group(), self.selected_field()
        if item is None:
            return None
        definition = self.registry.by_id.get(item.field_id)
        rules = tuple(dict.fromkeys(rule for (_, key), values in self.inherited_rules().items()
                                    if key == item.field_id for rule in values))
        return FieldProperties(self, item, definition, self.layout_data.groups,
                               (group.group_id, group.fields.index(item)), rules)

    def open_properties(self, _checked=False, *, advanced=False, choose_options=False):
        if not (dialog := self.field_properties()):
            return
        try:
            if advanced:
                dialog.tabs.setCurrentIndex(2)
            if choose_options:
                widget = dialog.controls["widget"]
                index = widget.findData("choice")
                if index < 0:
                    return
                widget.setCurrentIndex(index)
                dialog.widget_changed()
                dialog.controls["choices"].setFocus()
            if not dialog.exec():
                return
            old, target = self.group().group_id, dialog.group.currentData()
            updated = dialog.result_field
            groups = []
            for group in self.layout_data.groups:
                fields = list(group.fields)
                if group.group_id == old:
                    fields.remove(dialog.original)
                if group.group_id == target:
                    fields.insert(dialog.position.value() - 1, updated)
                groups.append(replace(group, fields=tuple(fields)))
            self.change_groups(groups, "Đổi thuộc tính trường", (target, updated.field_id))
        finally:
            dialog.deleteLater()

    @staticmethod
    def problem(item, definition, value):
        return (definition.validate(value) if definition else "") or item.problem(value, definition)

    def inherited_rules(self):
        names = tuple(self.scope_template_names())
        cache_key = self.registry, tuple((name, id(self.window.reports.get(name))) for name in names)
        if cache_key == self.inheritance_key:
            return self.inherited
        result = {}
        active = self.window.store.active_validation()
        for name in names:
            if report := self.report_for(name):
                configured = self.registry.required_names(active.get(name, {}), report.scoped_fields)
                for field, rule in configured.items():
                    slot, field_name = split_record(field)
                    definition = self.registry.resolve(field_name)
                    key = (definition.field_id if definition and definition.status == "active"
                           else LEGACY_PREFIX + field_name)
                    result.setdefault((slot, key), []).append(rule)
        self.inheritance_key = cache_key
        self.inherited = {key: tuple(dict.fromkeys(rules)) for key, rules in result.items()}
        return self.inherited

    def toggle_preview(self):
        preview = self.preview_button.isChecked()
        self.preview_button.setText("Sắp xếp" if preview else "Xem trước")
        self.pages.setCurrentWidget(self.canvas_scroll if preview else self.tree)
        self.catalog_panel.setEnabled(not preview)
        self.design_buttons.setVisible(not preview)
        self.design_hint.setVisible(not preview)
        self.properties_button.setVisible(not preview)
        self.load_contexts()
        if preview:
            if self.context.itemData(0) == ALL_RECORDS:
                self.context.setCurrentIndex(0)
            self.render_canvas()
        else:
            self.clear_preview()
            self.tree.setFocus()

    def clear_preview(self):
        self.preview_grids.clear()
        self.group_widgets.clear()
        while self.canvas_layout.count():
            child = self.canvas_layout.takeAt(0).widget()
            if child is not None:
                child.hide()
                child.deleteLater()

    def render_canvas(self, *_args):
        if not self.preview_button.isChecked():
            return
        self.clear_preview()
        width = self.canvas_scroll.viewport().width() - 24
        role = self.context.currentData() or ""
        slots = tuple(self.context.itemData(i) for i in range(1, self.context.count())) if role == ALL_RECORDS else (role,)
        inherited = self.inherited_rules()
        for slot in slots:
            for group in self.preview_groups(slot):
                if not group.fields:
                    continue
                frame = QFrame()
                frame.setProperty("formGroup", True)
                self.canvas_layout.addWidget(frame)
                layout = QVBoxLayout(frame)
                caption = f"Hồ sơ {slot.removeprefix('record')} · {group.title}" if slot else group.title
                label = heading(caption)
                label.setProperty("formGroupHeader", True)
                layout.addWidget(label)
                grid = QGridLayout()
                layout.addLayout(grid)
                entries = [(item, self.render_field(item, slot, inherited.get((slot, item.field_id), ())))
                           for item in group.fields]
                place_group(grid, self, 0, width, group.columns, entries, grid_columns=6)
                for index in range(6):
                    grid.setColumnStretch(index, 1)
                self.preview_grids.append((grid, group.columns, entries))
                self.group_widgets[slot, group.group_id] = entries
        if not self.group_widgets:
            self.canvas_layout.addWidget(plain_label("Chọn trường để xem trước bố cục."))
        self.canvas_layout.addStretch(1)

    def preview_groups(self, slot):
        groups = self.layout_data.groups
        reports = self.scope_reports()
        if not reports:
            return groups
        names = dict.fromkeys(field for report in reports
                              for field in (dict(report.record_fields).get(slot, ()) if slot else report.fields))
        fields = {name: self.registry.resolve(name) for name in names}
        needed = {entry.field_id for entry in fields.values() if entry and entry.status == "active"}
        if slot or self.layout_data.scope in ("template", "set"):
            groups = tuple(replace(group, fields=tuple(item for item in group.fields
                                                       if item.pinned or item.field_id in needed)) for group in groups)
        placed = {item.field_id for group in groups for item in group.fields}
        extra = tuple(FormField(entry.field_id) for entry in self.registry.active
                      if entry.field_id in needed - placed)
        extra += tuple(FormField(LEGACY_PREFIX + name) for name, entry in fields.items()
                       if not entry or entry.status != "active")
        return (*groups, FormGroup("fallback", "Trường bổ sung", fields=extra)) if extra else groups

    def render_field(self, item, role, inherited):
        definition = self.registry.by_id.get(item.field_id)
        legacy = item.field_id.startswith(LEGACY_PREFIX)
        name = (item.field_id.removeprefix(LEGACY_PREFIX) if legacy else
                item.label or (definition.display_name if definition else item.field_id))
        if not legacy and (not definition or definition.status != "active"):
            name += " · Cần kiểm tra tham chiếu"
        value_key = role, item.field_id

        def changed(value):
            self.preview_values[value_key] = value
            error = self.problem(item, definition, value)
            if not error:
                error = next((message for rule in inherited if (message := check_rule(rule, value))), "")
            if error and entry.isReadOnly():
                configure_editor(entry, item, definition, allow_correction=True)
            set_state(entry, "validationState", "error" if error else "")
            feedback.setText(error)
            feedback.setVisible(bool(error))

        entry = create_editor(item.input_kind(definition) == "multiline", changed)
        configure_editor(entry, item, definition)
        entry.setToolTip(item.tooltip)
        entry.setAccessibleName(name)
        card, label, mark, feedback = field_card(entry, name)
        label_position(card, entry, item.side_label)
        mark.setVisible(item.required or bool(inherited))
        value = self.preview_values.get(value_key, item.default or (definition.default_value if definition else ""))
        set_editor_value(entry, value)
        changed(value)
        return card

    def eventFilter(self, watched, event):
        if (event.type() == QEvent.Type.Resize and hasattr(self, "canvas_scroll")
                and watched is self.canvas_scroll.viewport() and self.preview_grids):
            width = event.size().width() - 24
            for grid, columns, entries in self.preview_grids:
                for _, card in entries:
                    grid.removeWidget(card)
                place_group(grid, self, 0, width, columns, entries, grid_columns=6)
        return super().eventFilter(watched, event)

    def context_menu(self, point):
        row = self.tree.itemAt(point)
        if not row:
            return
        self.tree.setCurrentItem(row)
        menu = QMenu(self)
        key, field_id = self.selection
        if field_id:
            menu.addAction("Thuộc tính…", self.open_properties)
            menu.addAction("Đưa trường lên", lambda: self.shift_field(-1))
            menu.addAction("Đưa trường xuống", lambda: self.shift_field(1))
            target = menu.addMenu("Chuyển sang nhóm")
            for group in self.layout_data.groups:
                if group.group_id != key:
                    target.addAction(group.title, lambda checked=False, gid=group.group_id:
                                     self.place_field(field_id, gid))
            target.setEnabled(bool(target.actions()))
            menu.addSeparator()
            menu.addAction("Bỏ trường khỏi bố cục", self.remove_field)
        else:
            menu.addAction("Đổi tên nhóm…", lambda: self.rename_group(key))
            for count in (1, 2, 3):
                action = menu.addAction(f"{count} cột")
                action.setCheckable(True)
                action.setChecked(self.group(key).columns == count)
                action.triggered.connect(lambda checked=False, count=count: self.edit_group(key, columns=count))
            menu.addSeparator()
            menu.addAction("Đưa nhóm lên", lambda: self.shift_group(key, -1))
            menu.addAction("Đưa nhóm xuống", lambda: self.shift_group(key, 1))
            menu.addAction("Xóa nhóm…", lambda: self.delete_group(key))
        menu.exec(self.tree.viewport().mapToGlobal(point))
        menu.deleteLater()

    def shift_selection(self, delta):
        if self.selected_field():
            self.shift_field(delta)
        elif self.selection[0]:
            self.shift_group(self.selection[0], delta)

    def place_field(self, field_id, group_id, before="", *, move_existing=True):
        if before == field_id:
            return
        groups = list(self.layout_data.groups)
        source = next((group for group in groups if any(item.field_id == field_id for item in group.fields)), None)
        definition = self.registry.by_id.get(field_id)
        if source is not None and not move_existing:
            self.select(source.group_id, field_id)
            return
        if source is None and (not definition or definition.status != "active"):
            return
        target = self.group(group_id)
        if target is None:
            target = source or (groups[0] if groups else FormGroup(uuid4().hex, definition.group))
            if not groups:
                groups.append(target)
        item = next((item for item in source.fields if item.field_id == field_id), None) if source else self.removed.get(field_id, (None, None, FormField(field_id)))[2]
        for index, group in enumerate(groups):
            fields = [entry for entry in group.fields if entry.field_id != field_id]
            if group.group_id == target.group_id:
                position = next((index for index, entry in enumerate(fields) if entry.field_id == before), len(fields))
                fields.insert(position, item)
            groups[index] = replace(group, fields=tuple(fields))
        self.collapsed.discard(target.group_id)
        self.change_groups(groups, "Di chuyển trường" if source else "Thêm trường", (target.group_id, field_id))

    def shift_field(self, delta):
        if item := self.selected_field():
            self.move_index(self.group().fields.index(item) + delta)

    def move_index(self, index):
        if not (item := self.selected_field()):
            return
        group = self.group()
        fields = list(group.fields)
        if 0 <= index < len(fields):
            fields.remove(item)
            fields.insert(index, item)
            self.edit_group(group.group_id, fields=tuple(fields))

    def remove_field(self):
        if item := self.selected_field():
            group = self.group()
            self.change_groups((replace(entry, fields=tuple(field for field in entry.fields if field != item))
                                if entry == group else entry for entry in self.layout_data.groups),
                               "Xóa trường", (group.group_id, ""))

    def add_group(self):
        name, accepted = QInputDialog.getText(self, "Thêm nhóm", "Tên nhóm", text="Nhóm mới")
        if accepted and name.strip():
            group = FormGroup(uuid4().hex, name.strip())
            self.change_groups((*self.layout_data.groups, group), "Thêm nhóm", (group.group_id, ""))

    def edit_group(self, key, **kwargs):
        self.change_groups((replace(group, **kwargs) if group.group_id == key else group
                            for group in self.layout_data.groups), "Đổi bố cục nhóm")

    def rename_group(self, key):
        name, accepted = QInputDialog.getText(self, "Đổi tên nhóm", "Tên nhóm", text=self.group(key).title)
        if accepted and name.strip():
            self.edit_group(key, title=name.strip())

    def shift_group(self, key, delta):
        groups = list(self.layout_data.groups)
        index = groups.index(self.group(key))
        target = index + delta
        if 0 <= target < len(groups):
            groups[index], groups[target] = groups[target], groups[index]
            self.change_groups(groups, "Di chuyển nhóm")

    def delete_group(self, key):
        group = self.group(key)
        remaining = [value for value in self.layout_data.groups if value != group]
        remove = "Bỏ trường khỏi bố cục"
        options = [remove, *(f"{index + 1}. {value.title}" for index, value in enumerate(remaining))]
        if group.fields:
            choice, accepted = QInputDialog.getItem(self, "Xóa nhóm", "Xử lý các trường trong nhóm", options, 0, False)
            if not accepted:
                return
            if choice != remove:
                index = options.index(choice) - 1
                target = remaining[index]
                remaining[index] = replace(target, fields=(*target.fields, *group.fields))
        elif QMessageBox.question(self, "Xóa nhóm", f"Xóa nhóm “{group.title}”?") != QMessageBox.StandardButton.Yes:
            return
        self.change_groups(remaining, "Xóa nhóm", ("", ""))

    def report_for(self, name):
        report = self.origin_report if name == self.origin and self.origin_report is not None else self.window.reports.get(name)
        return bind_report(report, self.window.declared_fields()) if report else None

    def scope_template_names(self):
        layout = self.layout_data
        if layout.scope == "template":
            return (layout.scope_id,) if layout.scope_id else ()
        if layout.scope == "set":
            return self.window.store.template_sets.get(layout.scope_id, ())
        return self.window.selected_templates()

    def scope_reports(self):
        return [report for name in self.scope_template_names() if (report := self.report_for(name))]

    def suggestions(self, template_name=""):
        reports = [report for name in (template_name,) if (report := self.report_for(name))] if template_name else []
        fields = [field for report in reports for field in report.profile_fields]
        return suggested_groups(self.registry, fields if template_name else None)

    def suggest(self):
        reports = self.scope_reports()
        if not reports:
            QMessageBox.information(self, "Gợi ý bố cục", "Chọn một biểu mẫu Word hoặc một bộ biểu mẫu đã được đọc.")
            return
        existing = layout_fields(self.layout_data)
        names = [name for report in reports for name in report.profile_fields]
        extra = suggested_groups(self.registry, names)
        groups = list(self.layout_data.groups)
        for new_group in extra:
            missing = tuple(item for item in new_group.fields if item.field_id not in existing)
            if not missing:
                continue
            index = next((i for i, group in enumerate(groups) if group.title == new_group.title), None)
            if index is None:
                groups.append(replace(new_group, fields=missing))
            else:
                group = groups[index]
                groups[index] = replace(group, fields=(*group.fields, *missing))
        self.change_groups(groups, "Bổ sung trường từ mẫu")
        self.check_references()

    def problems(self):
        notes = []
        fields = layout_fields(self.layout_data)
        for key, entry in fields.items():
            definition = self.registry.by_id.get(key)
            if not definition or definition.status != "active":
                notes.append(f"Tham chiếu cần kiểm tra · {definition.canonical_name if definition else key}")
            elif entry.widget not in ("auto", "text", "multiline") and definition.effective_type == "identifier":
                notes.append(f"Kiểu nhập sẽ dùng văn bản · {definition.canonical_name}")
        names = dict.fromkeys(field for report in self.scope_reports() for field in report.profile_fields)
        notes.extend(f"Hiển thị theo bố cục mặc định · {name}" for name in names
                     if self.registry.identity(name)[1] not in fields)
        return notes

    def check_references(self):
        notes = self.problems()
        QMessageBox.information(self, "Tham chiếu trường", "\n".join(notes) if notes else "Các tham chiếu hợp lệ.")

    def dirty(self):
        if self.baseline is None or self.activate.isChecked() != self.initially_active:
            return True
        return replace(self.layout_data, created_at=self.baseline.created_at,
                       updated_at=self.baseline.updated_at) != self.baseline

    def can_leave(self):
        if not self.dirty():
            return True
        buttons = QMessageBox.StandardButton
        message = QMessageBox(QMessageBox.Icon.Question, "Cấu hình chưa lưu", "Lưu thay đổi trước khi tiếp tục?",
                              buttons.Save | buttons.Discard | buttons.Cancel, self)
        for code, text in ((buttons.Save, "Lưu"), (buttons.Discard, "Không lưu"), (buttons.Cancel, "Hủy")):
            message.button(code).setText(text)
        message.setDefaultButton(buttons.Save)
        choice = message.exec()
        return self.save() if choice == buttons.Save else choice == buttons.Discard

    def create_new(self):
        if self.can_leave():
            current = self.layout_data
            self.load_layout(new_layout(scope=current.scope, scope_id=current.scope_id), False, dirty=True)

    def rename_configuration(self):
        title, accepted = QInputDialog.getText(self, "Đổi tên cấu hình", "Tên cấu hình",
                                               text=self.layout_data.form_name)
        if accepted and title.strip():
            self.change(replace(self.layout_data, form_name=title.strip()), "Đổi tên cấu hình")

    def move_configuration(self):
        keys = tuple(SCOPES)
        label, accepted = QInputDialog.getItem(self, "Đổi phạm vi cấu hình", "Phạm vi",
                                               list(SCOPES.values()), keys.index(self.layout_data.scope), False)
        if not accepted:
            return
        scope = keys[list(SCOPES.values()).index(label)]
        targets = self.window.reports if scope == "template" else self.window.store.template_sets if scope == "set" else ()
        target = ""
        if scope in ("template", "set"):
            options = sorted(targets, key=fold)
            if not options:
                self.notify_error("Chưa có biểu mẫu hoặc bộ biểu mẫu cho phạm vi đã chọn.")
                return
            target, accepted = QInputDialog.getItem(self, "Đổi phạm vi cấu hình", "Biểu mẫu hoặc bộ biểu mẫu",
                                                    options, 0, False)
            if not accepted:
                return
        self.change(replace(self.layout_data, scope=scope, scope_id=target), "Đổi phạm vi cấu hình")

    def delete_configuration(self):
        if self.layout_data.form_id not in self.repository.library.layouts or not self.can_leave():
            return
        item = self.layout_data
        if QMessageBox.question(self, "Xóa cấu hình", f"Xóa cấu hình “{item.form_name}”?",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        try:
            self.repository.delete(item.form_id)
        except (OSError, ValueError) as exc:
            self.notify_error(file_error_message(exc))
            return
        self.load_scope(item.scope, item.scope_id)
        self.window._render_fields(preserve_order=False)

    def restore_default(self):
        if self.layout_data.scope == "template":
            groups = self.suggestions(self.layout_data.scope_id)
        elif self.layout_data.scope == "set":
            names = (field for report in self.scope_reports() for field in report.profile_fields)
            groups = suggested_groups(self.registry, names)
        else:
            groups = self.suggestions()
        self.change_groups(groups, "Khôi phục bố cục mặc định", ("", ""))

    def restore_library(self):
        if not self.can_leave():
            return
        answer = QMessageBox.question(self, "Khôi phục kho cấu hình",
                                      "Thay các bố cục đã lưu bằng bản sao trước gần nhất?",
                                      QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                      QMessageBox.StandardButton.No)
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            self.repository.restore()
        except (OSError, ValueError) as exc:
            self.notify_error(file_error_message(exc))
            return
        active = self.repository.library.active
        layouts = self.repository.library.layouts
        layout = layouts.get(self.layout_data.form_id) or next(iter(layouts.values()), None)
        layout = layout or new_layout()
        self.load_layout(layout, layout.form_id in active)
        self.window._render_fields(preserve_order=False)

    def import_layout(self):
        if not self.can_leave():
            return
        path, _ = QFileDialog.getOpenFileName(self, "Nhập cấu hình", filter="JSON (*.json)")
        if not path:
            return
        try:
            layout, names = read_layout(path)
        except (OSError, ValueError) as exc:
            self.notify_error(file_error_message(exc))
            return
        used = set(layout_fields(layout)) & self.registry.by_id.keys()
        groups = []
        for group in layout.groups:
            fields = []
            for item in group.fields:
                if item.field_id not in self.registry.by_id:
                    name = names.get(item.field_id) or item.label or item.field_id
                    match = self.registry.resolve(names[item.field_id]) if item.field_id in names else None
                    if match and match.status == "active" and match.field_id not in used:
                        used.add(match.field_id)
                        fields.append(replace(item, field_id=match.field_id))
                        continue
                    targets = [entry for entry in self.registry.active if entry.field_id not in used]
                    options = ["Giữ tham chiếu để kiểm tra sau", *(f"{i + 1}. {entry.canonical_name}"
                               for i, entry in enumerate(targets))]
                    choice, accepted = QInputDialog.getItem(self, "Ánh xạ trường", name, options, 0, False)
                    if not accepted:
                        return
                    if choice != options[0]:
                        item = replace(item, field_id=targets[options.index(choice) - 1].field_id)
                        used.add(item.field_id)
                fields.append(item)
            groups.append(replace(group, fields=tuple(fields)))
        self.load_layout(replace(layout, form_id=uuid4().hex, groups=tuple(groups),
                                 created_at="", updated_at=""), False, dirty=True)

    def export_layout(self):
        path, _ = QFileDialog.getSaveFileName(self, "Xuất cấu hình", "form-layout.json", "JSON (*.json)")
        if path:
            try:
                names = {key: entry.canonical_name for key in layout_fields(self.layout_data)
                         if (entry := self.registry.by_id.get(key))}
                export_layout(path, self.layout_data, names)
            except (OSError, ValueError) as exc:
                self.notify_error(file_error_message(exc))

    def save(self, _checked=False, *, copy=False):
        layout, apply = self.layout_data, self.activate.isChecked()
        if existing := self.repository.library.layouts.get(layout.form_id):
            layout = replace(layout, created_at=existing.created_at)
        if copy:
            name, accepted = QInputDialog.getText(self, "Lưu cấu hình mới", "Tên cấu hình",
                                                  text=f"{layout.form_name} (bản sao)")
            if not accepted or not name.strip():
                return False
            layout = replace(layout, form_id=uuid4().hex, form_name=name.strip(), created_at="", updated_at="")
            apply = False
        try:
            saved = self.repository.save(layout, apply)
        except (OSError, ValueError) as exc:
            self.notify_error(file_error_message(exc))
            return False
        self.baseline = saved
        self.initially_active = apply
        self.activate.setChecked(apply)
        if copy:
            self.history.clear()
        self.show_layout(saved, self.selection)
        self.sync_toolbar()
        self.window._render_fields(preserve_order=False)
        self.status_detail.setText("Đã lưu · Đang dùng" if apply else "Đã lưu · Chưa áp dụng")
        return True

    def notify_error(self, message):
        QMessageBox.warning(self, "Cấu hình trường nhập", message)

    def update_status(self):
        if not hasattr(self, "layout_data"):
            return
        layout = self.layout_data
        status = f"{len(layout_fields(layout))} trường đã chọn · {len(layout.groups)} nhóm"
        if self.dirty():
            state = "Chưa lưu"
        elif layout.form_id in self.repository.library.active:
            state = "Đang dùng"
        elif layout.form_id in self.repository.library.layouts:
            state = "Chưa áp dụng"
        else:
            state = "Bố cục mặc định"
        self.status_detail.setText(state)
        if self.repository.warning:
            status += " · " + self.repository.warning
        elif self.registry.warning:
            status += " · " + self.registry.warning
        self.status_count.setText(status)

    def done(self, result):
        if self.can_leave():
            self.window.settings.setValue("forms/splitterTwoPane", self.splitter.saveState())
            super().done(result)
