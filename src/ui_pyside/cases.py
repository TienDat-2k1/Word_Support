"""Quản lý vụ và người tham gia từ kho hồ sơ cá nhân."""
from datetime import datetime
from html import escape

from PySide6.QtCore import QSignalBlocker, Qt
from PySide6.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QFormLayout, QFrame, QHBoxLayout, QHeaderView,
    QInputDialog, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox,
    QPlainTextEdit, QPushButton, QSizePolicy, QSplitter, QTabWidget, QTreeWidget,
    QTreeWidgetItem, QVBoxLayout, QWidget,
)

from src.services.multi_record_service import profile_label, profile_name
from src.services.profile_identity import profile_codes
from src.services.storage_service import CASE_KINDS, CASE_STATUSES
from src.ui_pyside.appearance import set_state
from src.ui_pyside.icons import icon
from src.ui_pyside.multi_record import ProfilePicker
from src.ui_pyside.record_model import RecordNames
from src.utils.file_utils import file_error_message
from src.utils.text_utils import fold


def _label(message="", **properties):
    label = QLabel(message)
    label.setTextFormat(Qt.TextFormat.PlainText)
    for key, value in properties.items():
        label.setProperty(key, value)
    return label


def _panel():
    panel = QFrame()
    panel.setProperty("panel", True)
    layout = QVBoxLayout(panel)
    layout.setContentsMargins(14, 12, 14, 12)
    layout.setSpacing(8)
    return panel, layout


def _save_buttons(dialog):
    buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
    save = buttons.button(QDialogButtonBox.StandardButton.Save)
    save.setText("Lưu")
    save.setProperty("primaryAction", True)
    buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("Hủy")
    buttons.rejected.connect(dialog.reject)
    return buttons


class CaseEditor(QDialog):
    def __init__(self, parent, store, case_id):
        super().__init__(parent)
        self.store, self.case_id = store, case_id
        self.setWindowTitle("Đổi tên / Sửa thông tin vụ" if case_id else "Vụ mới")
        self.resize(480, 300)
        case = store.cases.get(case_id, {})
        self.code = QLineEdit(case.get("code", ""))
        self.name = QLineEdit(case.get("name", ""))
        self.kind = QComboBox()
        self.kind.addItems(CASE_KINDS)
        self.kind.setCurrentText(case.get("kind", CASE_KINDS[0]))
        self.status = QComboBox()
        self.status.addItems(CASE_STATUSES)
        self.status.setCurrentText(case.get("status", CASE_STATUSES[0]))
        self.note = QPlainTextEdit(case.get("note", ""))
        form = QFormLayout(self)
        for label, field in (("Mã vụ", self.code), ("Tên vụ", self.name), ("Loại", self.kind),
                             ("Trạng thái", self.status), ("Ghi chú", self.note)):
            form.addRow(label, field)
        self.error = _label(validationError=True)
        self.error.setWordWrap(True)
        self.error.hide()
        form.addRow(self.error)
        buttons = _save_buttons(self)
        buttons.accepted.connect(self._save)
        form.addRow(buttons)

    def _save(self):
        try:
            self.case_id = self.store.save_case(
                code=self.code.text(), name=self.name.text(), kind=self.kind.currentText(),
                status=self.status.currentText(), note=self.note.toPlainText(), case_id=self.case_id,
            )
        except (ValueError, OSError) as exc:
            self.error.setText(file_error_message(exc))
            self.error.show()
            return
        self.accept()


class CasesDialog(QDialog):
    def __init__(self, parent, store, open_profile, case_id=None):
        super().__init__(parent)
        self.store = store
        self.open_profile = open_profile
        self.setWindowTitle("Vụ việc / Vụ án")
        self.setWindowFlag(Qt.WindowType.WindowMaximizeButtonHint, True)
        screen = self.screen().availableGeometry()
        self.resize(min(1140, screen.width() - 36), min(650, screen.height() - 80))
        layout = QVBoxLayout(self)
        splitter = QSplitter()
        splitter.setChildrenCollapsible(False)
        layout.addWidget(splitter, 1)

        sidebar, side = _panel()
        side_heading = QHBoxLayout()
        side_heading.addWidget(_label("Vụ việc / Vụ án", sectionHeading=True), 1)
        new = QPushButton("Vụ mới")
        new.setIcon(icon("new", "#FFFFFF"))
        new.setProperty("primaryAction", True)
        new.setEnabled(not store.load_error)
        new.clicked.connect(lambda: self._edit_case(None))
        side_heading.addWidget(new)
        side.addLayout(side_heading)
        self.search = QLineEdit(placeholderText="Tìm mã vụ, tên vụ hoặc tên người")
        self.search.setAccessibleName("Tìm mã vụ, tên vụ hoặc tên người")
        self.search.setClearButtonEnabled(True)
        self.search.addAction(icon("search"), QLineEdit.ActionPosition.LeadingPosition)
        side.addWidget(self.search)
        self.status_filter = QComboBox()
        self.status_filter.setAccessibleName("Lọc theo trạng thái")
        self.status_filter.addItems(("Tất cả trạng thái", *CASE_STATUSES))
        side.addWidget(self.status_filter)
        self.count = _label(muted=True)
        side.addWidget(self.count)
        self.case_list = QListWidget()
        self.case_list.setObjectName("caseList")
        self.case_list.setSpacing(4)
        self.case_list.setAccessibleName("Danh sách vụ")
        self.case_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        side.addWidget(self.case_list, 1)
        splitter.addWidget(sidebar)

        right = QWidget()
        right_layout = QVBoxLayout(right)
        right_layout.setContentsMargins(8, 0, 0, 0)
        right_layout.setSpacing(10)
        self.empty = _label(store.load_error or "Chưa có vụ nào. Chọn Vụ mới để tạo vụ.", muted=True)
        self.empty.setWordWrap(True)
        self.empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
        right_layout.addWidget(self.empty, 1)
        self.detail = QWidget()
        detail_layout = QVBoxLayout(self.detail)
        detail_layout.setContentsMargins(0, 0, 0, 0)
        detail_layout.setSpacing(10)
        hero, hero_layout = _panel()
        heading = QHBoxLayout()
        heading.setAlignment(Qt.AlignmentFlag.AlignTop)
        folder = _label()
        folder.setPixmap(icon("folder").pixmap(28, 28))
        heading.addWidget(folder, 0, Qt.AlignmentFlag.AlignTop)
        title_layout = QVBoxLayout()
        self.code = _label(sectionHeading=True)
        self.code.setWordWrap(True)
        self.title = _label(sectionHeading=True)
        font = self.title.font()
        font.setPointSize(max(18, font.pointSize() + 7))
        self.title.setFont(font)
        self.title.setWordWrap(True)
        self.title.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        title_layout.addWidget(self.code)
        title_layout.addWidget(self.title)
        heading.addLayout(title_layout, 1)
        edit = QPushButton("Đổi tên / Sửa…")
        edit.clicked.connect(lambda: self._edit_case(self.case_id))
        delete = QPushButton("Xóa vụ…")
        delete.clicked.connect(self._delete_case)
        case_actions = QVBoxLayout()
        case_actions.addWidget(edit)
        case_actions.addWidget(delete)
        heading.addLayout(case_actions)
        hero_layout.addLayout(heading)
        meta = QHBoxLayout()
        self.status = _label(draftBadge=True)
        meta.addWidget(self.status)
        self.compact_kind = _label(muted=True)
        meta.addWidget(self.compact_kind)
        self.updated = _label(muted=True)
        meta.addWidget(self.updated, 1)
        hero_layout.addLayout(meta)
        detail_layout.addWidget(hero)

        self.tabs = QTabWidget()
        self.tabs.setObjectName("caseTabs")
        self.note = QPlainTextEdit(readOnly=True)
        self.note.setAccessibleName("Ghi chú vụ")
        self.note.setPlaceholderText("Chưa có ghi chú.")
        self.tabs.addTab(self.note, "Tổng quan")
        people_page, people_layout = _panel()
        add = QPushButton("Thêm người")
        add.setIcon(icon("new", "#FFFFFF"))
        add.setProperty("primaryAction", True)
        add.clicked.connect(self._add_person)
        people_heading = QHBoxLayout()
        people_heading.addWidget(_label("Người tham gia", sectionHeading=True), 1)
        people_heading.addWidget(add)
        people_layout.addLayout(people_heading)
        self.people = QTreeWidget()
        self.people.setObjectName("casePeople")
        self.people.setAccessibleName("Người tham gia và vai trò")
        self.people.setHeaderLabels(["Hồ sơ cá nhân", "Mã hồ sơ", "Vai trò trong vụ"])
        self.people.setRootIsDecorated(False)
        self.people.setAlternatingRowColors(True)
        self.people.setUniformRowHeights(True)
        header = self.people.header()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive)
        header.resizeSection(1, 90)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        people_layout.addWidget(self.people, 1)
        self.people_count = _label(muted=True)
        people_layout.addWidget(self.people_count)
        actions = QHBoxLayout()
        self.open_button = QPushButton("Mở hồ sơ")
        self.role_button = QPushButton("Sửa vai trò")
        self.remove_button = QPushButton("Gỡ liên kết")
        for button, callback in ((self.open_button, self._open_person), (self.role_button, self._edit_role),
                                 (self.remove_button, self._remove_person)):
            button.clicked.connect(callback)
            actions.addWidget(button)
        actions.addStretch(1)
        people_layout.addLayout(actions)
        self.tabs.addTab(people_page, "Người tham gia")
        self.tabs.setCurrentWidget(people_page)
        self.info, info_layout = _panel()
        info_layout.addWidget(_label("Thông tin vụ", sectionHeading=True))
        self.info_code = _label()
        self.info_code.setWordWrap(True)
        self.info_kind = _label()
        info_form = QFormLayout()
        info_form.addRow("Mã vụ", self.info_code)
        info_form.addRow("Loại", self.info_kind)
        info_layout.addLayout(info_form)
        detail_body = QHBoxLayout()
        detail_body.addWidget(self.tabs, 1)
        detail_body.addWidget(self.info, 0, Qt.AlignmentFlag.AlignTop)
        detail_layout.addLayout(detail_body, 1)
        right_layout.addWidget(self.detail, 1)
        splitter.addWidget(right)
        splitter.setStretchFactor(1, 1)
        sidebar_width = min(275, max(200, self.width() // 4))
        splitter.setSizes([sidebar_width, self.width() - sidebar_width])
        close = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        close.button(QDialogButtonBox.StandardButton.Close).setText("Đóng")
        close.rejected.connect(self.reject)
        layout.addWidget(close)

        self.case_list.currentItemChanged.connect(self._show_case)
        self.search.textChanged.connect(lambda: self.refresh(self.case_id))
        self.status_filter.currentIndexChanged.connect(lambda: self.refresh(self.case_id))
        self.people.itemSelectionChanged.connect(self._update_actions)
        self.people.itemActivated.connect(self._open_person)
        self.refresh(case_id)
        self.search.setFocus()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        compact = event.size().width() < 850
        self.info.setVisible(not compact)
        self.compact_kind.setVisible(compact)

    @property
    def case_id(self):
        item = self.case_list.currentItem()
        return item.data(Qt.ItemDataRole.UserRole) if item else None

    def refresh(self, selected=None):
        self.profiles = {record["profile_id"]: record for record in self.store.records if "profile_id" in record}
        self.profile_codes = profile_codes(self.profiles.values(), self.store.field_registry)
        query = fold(self.search.text().strip())
        status = self.status_filter.currentText() if self.status_filter.currentIndex() else None
        with QSignalBlocker(self.case_list):
            self.case_list.clear()
            for case_id, case in sorted(self.store.cases.items(), key=lambda entry: entry[1]["updated_at"], reverse=True):
                if status and case["status"] != status:
                    continue
                if query:
                    people = (self.profiles[key] for key in case["participants"])
                    case_match = query in fold(case["code"]) or query in fold(case["name"])
                    if not case_match and not any(
                        query in fold(record["name"]) or query in fold(profile_name(record, self.store.field_registry))
                        for record in people
                    ):
                        continue
                caption = f'{case["code"]}\n{case["name"]}\n{case["status"]} · {len(case["participants"])} người'
                item = QListWidgetItem(caption, self.case_list)
                item.setData(Qt.ItemDataRole.UserRole, case_id)
                item.setToolTip(escape(caption).replace("\n", "<br>"))
                if case_id == selected:
                    self.case_list.setCurrentItem(item)
            if self.case_list.currentRow() < 0 and self.case_list.count():
                self.case_list.setCurrentRow(0)
        self.count.setText(f"{self.case_list.count()} vụ")
        self._show_case()

    def _show_case(self):
        case = self.store.cases.get(self.case_id)
        self.detail.setVisible(case is not None)
        self.empty.setVisible(case is None)
        if case is None:
            self.empty.setText(self.store.load_error or (
                "Không tìm thấy vụ khớp bộ lọc." if self.store.cases
                else "Chưa có vụ nào. Chọn Vụ mới để tạo vụ."
            ))
            return
        self.code.setText(case["code"])
        self.title.setText(case["name"])
        self.status.setText(case["status"])
        set_state(self.status, "saved", case["status"] == CASE_STATUSES[0])
        set_state(self.status, "caseWaiting", case["status"] == CASE_STATUSES[1])
        date = datetime.fromisoformat(case["updated_at"]).astimezone()
        self.updated.setText(f'Cập nhật {date:%d/%m/%Y %H:%M}')
        self.info_code.setText(case["code"])
        self.info_kind.setText(case["kind"])
        self.compact_kind.setText(case["kind"])
        self.note.setPlainText(case["note"])
        selected = self._selected_person()
        self.people.clear()
        for profile_id, role in case["participants"].items():
            name = profile_name(self.profiles[profile_id], self.store.field_registry)
            code = self.profile_codes[profile_id]
            item = QTreeWidgetItem(self.people, [name, code, role])
            item.setData(0, Qt.ItemDataRole.UserRole, profile_id)
            for column, value in enumerate((name, profile_id, role)):
                item.setToolTip(column, f"<span>{escape(value)}</span>")
            if profile_id == selected:
                self.people.setCurrentItem(item)
        count = self.people.topLevelItemCount()
        if count and self.people.currentItem() is None:
            self.people.setCurrentItem(self.people.topLevelItem(0))
        self.tabs.setTabText(1, f"Người tham gia ({count})")
        self.people_count.setText(f"Đã liên kết {count} hồ sơ cá nhân." if count else "Chưa có người tham gia.")
        self._update_actions()

    def _update_actions(self):
        selected = bool(self.people.selectedItems())
        for button in (self.open_button, self.role_button, self.remove_button):
            button.setEnabled(selected)

    def _selected_person(self):
        selected = self.people.selectedItems()
        return selected[0].data(0, Qt.ItemDataRole.UserRole) if selected else None

    def _edit_case(self, case_id):
        editor = CaseEditor(self, self.store, case_id)
        try:
            if editor.exec() == QDialog.DialogCode.Accepted:
                with QSignalBlocker(self.search), QSignalBlocker(self.status_filter):
                    self.search.clear()
                    self.status_filter.setCurrentIndex(0)
                self.refresh(editor.case_id)
        finally:
            editor.deleteLater()

    def _add_person(self):
        participants = self.store.cases[self.case_id]["participants"]
        profiles = self.store.record_sources()
        available = [record for record in profiles if record["profile_id"] not in participants]
        if not available:
            QMessageBox.information(self, "Thêm người", "Không còn hồ sơ cá nhân đã lưu để liên kết.")
            return
        codes = profile_codes(profiles, self.store.field_registry)
        model = RecordNames(self)
        model.sort_by("ascending")

        model.refresh(available, lambda record: profile_label(record, codes[record["profile_id"]], self.store.field_registry))
        picker = ProfilePicker(self, available, model)
        try:
            if picker.exec() == QDialog.DialogCode.Accepted:
                self._prompt_role(picker.profile_id, "")
        finally:
            picker.deleteLater()
            model.deleteLater()

    def _delete_case(self):
        case_id = self.case_id
        case = self.store.cases[case_id]
        count = len(case["participants"])
        confirm = QMessageBox(QMessageBox.Icon.Warning, "Xóa vụ", "", parent=self)
        confirm.setTextFormat(Qt.TextFormat.PlainText)
        confirm.setText(f'Xóa vĩnh viễn vụ {case["code"]} · {case["name"]}?')
        confirm.setInformativeText(
            f"Thao tác này xóa vụ và {count} lượt tham gia trong vụ. Hồ sơ cá nhân vẫn được giữ."
        )
        cancel = confirm.addButton("Hủy", QMessageBox.ButtonRole.RejectRole)
        delete = confirm.addButton("Xóa vụ", QMessageBox.ButtonRole.DestructiveRole)
        confirm.setDefaultButton(cancel)
        confirm.setEscapeButton(cancel)
        try:
            confirm.exec()
            if confirm.clickedButton() != delete:
                return
        finally:
            confirm.deleteLater()
        try:
            self.store.delete_case(case_id)
        except OSError as exc:
            QMessageBox.warning(self, "Không xóa được vụ", file_error_message(exc))
            return
        self.refresh()

    def _edit_role(self):
        profile_id = self._selected_person()
        if profile_id:
            self._prompt_role(profile_id, self.store.cases[self.case_id]["participants"][profile_id])

    def _prompt_role(self, profile_id, role):
        case_id = self.case_id
        dialog = QInputDialog(self)
        dialog.setWindowTitle("Vai trò trong vụ")
        dialog.setLabelText("Vai trò trong vụ")
        dialog.setComboBoxItems(["Người liên quan", "Người làm chứng", "Người cung cấp thông tin"])
        dialog.setComboBoxEditable(True)
        dialog.setTextValue(role)
        dialog.setOkButtonText("Lưu")
        dialog.setCancelButtonText("Hủy")
        try:
            while dialog.exec() == QDialog.DialogCode.Accepted:
                try:
                    self.store.set_case_role(case_id, profile_id, dialog.textValue())
                except ValueError as exc:
                    QMessageBox.warning(self, "Kiểm tra vai trò", str(exc))
                    continue
                except OSError as exc:
                    QMessageBox.warning(self, "Không lưu được vai trò", file_error_message(exc))
                    return
                self.refresh(case_id)
                return
        finally:
            dialog.deleteLater()

    def _open_person(self):
        profile_id = self._selected_person()
        if profile_id and self.open_profile(profile_id):
            self.accept()

    def _remove_person(self):
        profile_id = self._selected_person()
        if not profile_id:
            return
        name = profile_name(self.profiles[profile_id], self.store.field_registry)
        code = self.profile_codes[profile_id]
        buttons = QMessageBox.StandardButton
        if QMessageBox.question(self, "Gỡ liên kết", f"Gỡ {name} ({code}) khỏi vụ này?",
                                buttons.Yes | buttons.No, buttons.No) != buttons.Yes:
            return
        case_id = self.case_id
        try:
            self.store.remove_case_participant(case_id, profile_id)
        except OSError as exc:
            QMessageBox.warning(self, "Không gỡ được liên kết", file_error_message(exc))
            return
        self.refresh(case_id)
