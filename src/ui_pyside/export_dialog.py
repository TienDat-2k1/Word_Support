"""Xem kết quả xuất, mở tài liệu đã tạo hoặc thử lại mẫu lỗi."""
from pathlib import Path
from PySide6.QtCore import Qt, QSignalBlocker, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox, QDialog, QHBoxLayout, QHeaderView, QInputDialog, QLabel, QMessageBox, QPlainTextEdit, QPushButton,
    QTreeWidget, QTreeWidgetItem, QVBoxLayout,
)

from src.services.export_service import check_export
from src.services.multi_record_service import RecordSource, profile_label
from src.services.placeholder_service import split_record
from src.services.profile_identity import profile_codes
from src.services.task_service import TaskCancelled
from src.services.template_service import template_digests
from src.services.template_validation_service import TemplateIssue
from src.ui_pyside import templates as template_actions
from src.ui_pyside.file_name_delegate import FileNameDelegate
from src.utils.date_utils import is_date_field, normalize_date
from src.utils.file_utils import file_error_message


class BatchPreflightDialog(QDialog):
    def __init__(self, window, names, today, versions, assignments):
        super().__init__(window)
        self.window = window
        self.names = names
        self.today = today
        self.versions = versions.copy()
        self.assignments = assignments.copy()
        self.reports = {}
        self.changed_versions = set()
        self.setWindowTitle("Kiểm tra cả lô trước khi xuất Word")
        self.resize(850, 540)
        layout = QVBoxLayout(self)
        self.summary = QLabel()
        layout.addWidget(self.summary)
        self.tree = QTreeWidget()
        self.tree.setAccessibleName("Trạng thái từng biểu mẫu")
        self.tree.setHeaderLabels(["Biểu mẫu / Vị trí", "Trạng thái / Vấn đề"])
        self.tree.setItemDelegateForColumn(0, FileNameDelegate(self.tree))
        self.tree.header().sectionResized.connect(self.tree.scheduleDelayedItemsLayout)
        self.tree.header().setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        self.tree.setColumnWidth(0, 320)
        layout.addWidget(self.tree, 3)
        self.detail = QPlainTextEdit(readOnly=True)
        self.detail.setAccessibleName("Chi tiết vấn đề")
        layout.addWidget(self.detail, 1)
        self.allow_empty = QCheckBox("Cho phép để trống trường tùy chọn")
        layout.addWidget(self.allow_empty)
        buttons = QHBoxLayout()
        self.fix = QPushButton()
        self.fix.clicked.connect(self._fix_issue)
        buttons.addWidget(self.fix)
        self.recheck_button = QPushButton("Kiểm tra lại mẫu đang chọn")
        self.recheck_button.clicked.connect(self._recheck_selected)
        buttons.addWidget(self.recheck_button)
        buttons.addStretch()
        self.proceed = QPushButton()
        self.proceed.setProperty("primaryAction", True)
        self.proceed.clicked.connect(self.accept)
        buttons.addWidget(self.proceed)
        close = QPushButton("Đóng")
        close.clicked.connect(self.reject)
        buttons.addWidget(close)
        layout.addLayout(buttons)
        self.tree.currentItemChanged.connect(self._update_actions)
        self.tree.itemActivated.connect(lambda *_: self._fix_issue() if self.fix.isEnabled() else None)
        self.allow_empty.toggled.connect(self._update_summary)

    def _profiles(self, *, identify=False):
        records = self.window.store.record_sources() if identify else self.window.store.records
        index = self.window.record_index
        current = records[index].get("profile_id") if index is not None else None
        return current, {record["profile_id"]: record for record in records if "profile_id" in record}

    def _sources(self, assignments):
        current, profiles = self._profiles()
        registry = self.window.field_catalog
        codes = profile_codes(profiles.values(), registry)
        snapshots = {}
        for profile_id in {value for slots in assignments.values() for value in slots.values()} & profiles.keys():
            record = profiles[profile_id]
            if profile_id == current:
                record = {**record, "values": self.window._snapshot()[1]}
            snapshots[profile_id] = RecordSource.snapshot(record, codes[profile_id], registry)
        return {name: {slot: snapshots[value] for slot, value in slots.items() if value in snapshots}
                for name, slots in assignments.items()}

    def recheck(self, names, *, cancellable=True):
        window = self.window
        known = (self.reports.get(name) or window.reports.get(name) for name in names)
        current, _ = self._profiles(identify=any(report and report.record_fields for report in known))
        values = window._snapshot()[1]
        required = window.store.active_validation()
        declared = window.declared_fields()
        shared = window._shared_record_templates()
        registry = window.field_catalog
        form_validation = window._form_validation(names)
        if self.allow_empty.isChecked():
            self.allow_empty.setChecked(False)
        choices = {name: self.assignments.get(name, {"record1": current} if current else {}) for name in names}
        sources = self._sources(choices)

        def inspect(*, task=None):
            versions = template_digests(names, task=task)
            changed = {name for name, digest in versions.items() if name in self.versions
                       and self.versions[name] != digest}
            bindings = {name: slots for name, slots in sources.items() if name not in changed}
            reports = check_export(names, values, required, window.report_cache, today=self.today, declared=declared,
                                   record_bindings=bindings, allow_shared=shared, registry=registry,
                                   form_validation=form_validation, task=task)
            return versions, changed, reports

        try:
            versions, changed, reports = window._run_task("Đang kiểm tra cả lô…", inspect, cancellable=cancellable)
        except TaskCancelled:
            return False
        self.versions.update(versions)
        self.changed_versions.update(changed)
        self.reports.update(reports)
        for name, report in reports.items():
            slots = dict(report.record_fields)
            self.assignments[name] = {slot: profile_id for slot, profile_id in choices[name].items()
                                      if slot in slots and name not in changed}
        self._refresh()
        return True

    def _optional(self, name):
        required = self.window.store.template_required_fields.get(name, ())
        required = self.window.field_catalog.required_names(dict.fromkeys(required), self.reports[name].scoped_fields)
        return tuple(field for field in self.reports[name].missing if field not in required)

    def _issues(self, name):
        report = self.reports[name]
        issues = tuple(dict.fromkeys((*report.issues, *report.required_issues)))
        if name in self.changed_versions and report.readable:
            issues += (TemplateIssue(name, "Mẫu đã thay đổi. Kiểm tra lại nội dung và nguồn hồ sơ.",
                                     error=False, category="revision"),)
        return issues + tuple(TemplateIssue(field, "Trường tùy chọn đang trống.", error=False, category="optional")
                              for field in self._optional(name))

    def ready(self):
        return [name for name in self.names if self.versions.get(name)
                and not (self.reports[name].errors or self.reports[name].required_issues)
                and (not self._optional(name) or self.allow_empty.isChecked())]

    def _status(self, name):
        report = self.reports[name]
        if not report.readable or not self.versions[name]:
            return "Không đọc được tệp"
        if any(issue.category not in ("data", "source", "required") for issue in report.errors):
            return "Mẫu có lỗi"
        if any(issue.error for issue in report.source_issues):
            return "Cần chọn nguồn hồ sơ"
        if report.value_issues or report.required_issues:
            return "Cần sửa dữ liệu"
        if self._optional(name):
            return "Có trường tùy chọn trống"
        return "Có cảnh báo" if report.issues or name in self.changed_versions else "Sẵn sàng"

    def skipped_reason(self, name):
        report = self.reports[name]
        issues = report.errors or report.required_issues
        return issues[0].message if issues else self._status(name)

    def _refresh(self):
        selected, selected_issue = self._selected()
        target = first_problem = None
        with QSignalBlocker(self.tree):
            self.tree.clear()
            for name in self.names:
                status = self._status(name)
                group = QTreeWidgetItem(self.tree, [name, status])
                group.setData(0, Qt.ItemDataRole.UserRole, name)
                group.setToolTip(0, name)
                if name == selected:
                    target = group
                if first_problem is None and status != "Sẵn sàng":
                    first_problem = group
                for issue in self._issues(name):
                    item = QTreeWidgetItem(group, [issue.location, issue.message])
                    item.setData(0, Qt.ItemDataRole.UserRole, issue)
                    item.setToolTip(1, issue.message)
                    if name == selected and issue == selected_issue:
                        target = item
            target = target or first_problem or self.tree.topLevelItem(0)
            self.tree.setCurrentItem(target)
            (target.parent() or target).setExpanded(True)
        self.allow_empty.setVisible(any(self._optional(name) for name in self.names))
        self._update_actions()
        self._update_summary()

    def _selected(self):
        item = self.tree.currentItem()
        if item is None:
            return None, None
        role = Qt.ItemDataRole.UserRole
        group = item.parent()
        return (group.data(0, role), item.data(0, role)) if group else (item.data(0, role), None)

    def _action(self, name, issue):
        if not self.versions.get(name) or not self.reports[name].readable:
            return "Mở thư mục mẫu", "folder"
        report = self.reports[name]
        if issue is None:
            issue = next((item for item in self._issues(name) if item.error), None)
        if issue is None:
            return ("Chọn nguồn hồ sơ", "sources") if report.record_fields else ("Mở biểu mẫu", "template")
        if issue.category == "source":
            return "Chọn nguồn hồ sơ", "sources"
        if issue.category in ("data", "required", "optional", "form"):
            if issue.location in report.scoped_fields:
                return "Sửa trường hồ sơ", "field"
            if issue.category == "required":
                return "Sửa cấu hình trường", "rules"
        return "Mở biểu mẫu", "template"

    def _update_actions(self, *_):
        name, issue = self._selected()
        self.fix.setEnabled(bool(name))
        self.recheck_button.setEnabled(bool(name))
        if name:
            self.fix.setText(self._action(name, issue)[0])
            if issue:
                lines = (issue.location, issue.message, issue.raw, issue.excerpt, issue.suggestion)
            else:
                bindings = self._sources({name: self.assignments[name]})[name] if self.assignments[name] else {}
                roles = (f"{slot.capitalize()} · {bindings[slot].label if slot in bindings else 'Chưa chọn hồ sơ'}"
                         for slot, _ in self.reports[name].record_fields)
                lines = (name, self._status(name), *roles,
                         *(f"{item.location} — {item.message}" for item in self._issues(name)))
            self.detail.setPlainText("\n\n".join(filter(None, lines)))

    def _update_summary(self, *_):
        count = len(self.ready())
        self.summary.setText(f"{len(self.names)} mẫu · {count} có thể xuất · {len(self.names) - count} sẽ bỏ qua")
        self.proceed.setText(f"Xuất {count} mẫu đã đạt")
        self.proceed.setEnabled(bool(count))

    def _recheck_selected(self):
        name, _ = self._selected()
        if name:
            self.recheck([name])

    def _fix_issue(self):
        name, issue = self._selected()
        if not name:
            return
        if issue is None:
            issue = next((item for item in self._issues(name) if item.error), None)
        action = self._action(name, issue)[1]
        if action == "folder":
            template_actions.open_template_folder(self.window, name)
        elif action == "sources":
            self._choose_sources(name, issue.location if issue else None)
        elif action == "field":
            self._edit_field(name, issue.location)
        elif action == "rules":
            self.window._configure_required_fields(name, self.reports[name])
            self.recheck([name], cancellable=False)
        elif self.window._validate_templates([name]):
            dialog = template_actions.TemplateDetailsDialog(self.window, name)
            dialog.edit(issue=issue)
            dialog.deleteLater()
            self.recheck([name], cancellable=False)

    def _choose_sources(self, name, slot=None):
        from src.ui_pyside.multi_record import MultiRecordDialog

        window = self.window
        current, _ = self._profiles(identify=True)
        values = window._snapshot()[1]
        reports = {path: report for path, report in self.reports.items() if report.record_fields}
        draft = values if current and window._snapshot() != window.saved else None
        dialog = MultiRecordDialog(self, reports, window.store.active_validation(), values, window.declared_fields(),
                                   self.today, window.store, current, draft,
                                   window._shared_record_templates(), initial_bindings=self.assignments,
                                   review_template=name, review_slot=slot, registry=window.field_catalog,
                                   form_validation=window._form_validation(reports))
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        updated = {path: {slot: value for slot, value in slots.items() if value}
                   for path, slots in dialog.bindings.items()}
        changed = [path for path in updated if updated[path] != self.assignments[path]]
        self.assignments.update(updated)
        self.recheck(changed or [name], cancellable=False)

    def _edit_field(self, name, scoped_field):
        window = self.window
        slot, field = split_record(scoped_field)
        current, profiles = self._profiles()
        profile_id = self.assignments[name].get(slot) if slot else current
        if slot and profile_id not in profiles:
            self._choose_sources(name, slot)
            return
        record = profiles.get(profile_id)
        draft = not slot or profile_id == current
        values = window._snapshot()[1] if draft else dict(record["values"])
        field = window.field_catalog.storage_key(values, field)
        code = profile_codes(profiles.values(), window.field_catalog).get(profile_id)
        label = f"{profile_label(record, code, window.field_catalog)}\n{field}" if record else field
        value, ok = QInputDialog.getMultiLineText(self, "Sửa trường hồ sơ", label, values.get(field, ""))
        if not ok:
            return
        if is_date_field(field):
            value = normalize_date(value)
        if value == values.get(field, ""):
            return
        if draft:
            entry = window.edits.get(field)
            if isinstance(entry, QPlainTextEdit):
                entry.setPlainText(value)
            elif entry is not None:
                entry.setText(value)
            else:
                window._field_changed(field, value)
        else:
            if value:
                values[field] = value
            else:
                values.pop(field, None)
            index = next(index for index, item in enumerate(window.store.records) if item.get("profile_id") == profile_id)
            try:
                window._run_task("Đang lưu hồ sơ…", window.store.save_record,
                                 {**record, "values": values}, index, cancellable=False)
            except (OSError, ValueError) as exc:
                QMessageBox.warning(self, "Không lưu được hồ sơ", file_error_message(exc))
                return
            window._update_record_list()
        registry = window.field_catalog
        identity = registry.identity(field)
        affected = [path for path, report in self.reports.items()
                    if (draft and any(registry.identity(key) == identity for key in report.fields))
                    or any(profile_id is not None and self.assignments[path].get(role) == profile_id
                           and any(registry.identity(key) == identity for key in fields)
                           for role, fields in report.record_fields)]
        self.recheck(affected or [name], cancellable=False)

    def accept(self):
        if self.ready():
            super().accept()

    def export_sources(self, names):
        assignments = {name: self.assignments[name] for name in names if self.reports[name].record_fields}
        if assignments:
            self.window.store.verify_records_current()
        return self._sources(assignments) if assignments else {}


def show_export_results(window, rows, output, notice=""):
    dialog = QDialog(window)
    dialog.setWindowTitle("Kết quả xuất Word")
    dialog.resize(940, 520)
    layout = QVBoxLayout(dialog)
    success = sum(row.path is not None for row in rows)
    pending = []
    failed = [row.name for row in rows if row.error]
    stopped = [row.name for row in rows if row.stopped]
    title = f"Đã xuất {success}/{len(rows)} mẫu · {len(failed)} lỗi · {len(stopped)} chưa xuất"
    window.statusBar().showMessage(title)
    label = QLabel(title + "\n" + output + ("\n" + notice if notice else ""))
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setWordWrap(True)
    layout.addWidget(label)

    tree = QTreeWidget()
    tree.setHeaderLabels(["Biểu mẫu", "Kết quả", "Tệp xuất", "Trường còn thiếu"])
    for column in (0, 2):
        tree.setItemDelegateForColumn(column, FileNameDelegate(tree))
    tree.header().sectionResized.connect(tree.scheduleDelayedItemsLayout)
    tree.setSelectionMode(QTreeWidget.SelectionMode.ExtendedSelection)
    tree.setColumnWidth(0, 235)
    tree.setColumnWidth(1, 95)
    tree.setColumnWidth(2, 280)
    tree.setRootIsDecorated(False)
    layout.addWidget(tree, 2)
    detail = QPlainTextEdit()
    detail.setAccessibleName("Chi tiết xuất Word")
    detail.setReadOnly(True)
    layout.addWidget(detail, 1)
    for row in rows:
        status = "Đã xuất" if row.path else "Chưa xuất" if row.stopped else "Lỗi"
        filename = Path(row.path).name if row.path else ""
        missing = ", ".join(row.missing)
        item = QTreeWidgetItem(tree, [row.name, status, filename, missing])
        item.setToolTip(0, row.name)
        item.setToolTip(2, row.path or "")
        item.setToolTip(3, missing)

    def selected():
        indexes = sorted(tree.indexOfTopLevelItem(item) for item in tree.selectedItems())
        return [rows[index] for index in indexes]

    def remember(names):
        if names:
            pending.extend(names)
            dialog.accept()

    def update_details():
        current = selected()
        details = []
        for row in current:
            status = f"Tệp xuất: {row.path}" if row.path else row.error or "Chưa xuất"
            lines = [row.name, status]
            if row.template_digest:
                lines.append(f"Mã SHA-256 của mẫu Word · {row.template_digest}")
            if row.missing:
                lines.append("Trường còn thiếu: " + ", ".join(row.missing))
            details.append("\n".join(lines))
        detail.setPlainText("\n\n".join(details))
        retry_one.setEnabled(any(row.error for row in current))
        open_file.setEnabled(len(current) == 1 and bool(current[0].path))

    tools = QHBoxLayout()
    layout.addLayout(tools)
    open_folder = QPushButton("Mở thư mục")
    open_folder.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(output)))
    tools.addWidget(open_folder)

    def open_output():
        current = selected()
        if len(current) != 1 or not current[0].path:
            return
        path = Path(current[0].path)
        if not path.is_file() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path.resolve()))):
            QMessageBox.warning(dialog, "Không mở được tệp đã xuất",
                                f"Kiểm tra tệp và ứng dụng đọc tài liệu Word.\n{path}")

    open_file = QPushButton("Mở tệp đã xuất")
    open_file.clicked.connect(open_output)
    tools.addWidget(open_file)
    retry_one = QPushButton("Thử lại mẫu lỗi đã chọn")
    retry_one.clicked.connect(lambda: remember([row.name for row in selected() if row.error]))
    retry_one.setVisible(bool(failed))
    tools.addWidget(retry_one)
    if failed:
        retry = QPushButton("Thử lại tất cả mẫu lỗi")
        retry.clicked.connect(lambda: remember(failed))
        tools.addWidget(retry)
    if stopped:
        resume = QPushButton("Tiếp tục mẫu chưa xuất")
        resume.clicked.connect(lambda: remember(stopped))
        tools.addWidget(resume)
    tools.addStretch()
    close = QPushButton("Đóng")
    close.clicked.connect(dialog.reject)
    tools.addWidget(close)
    tree.itemSelectionChanged.connect(update_details)
    if rows:
        first = next((i for i, row in enumerate(rows) if row.error or row.stopped), 0)
        tree.setCurrentItem(tree.topLevelItem(first))
    update_details()
    tree.setFocus()
    dialog.exec()
    return pending
