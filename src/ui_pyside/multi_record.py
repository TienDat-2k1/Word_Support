"""Chọn các hồ sơ theo vai trò trước khi xuất một hoặc nhiều mẫu."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QHBoxLayout, QLabel, QLineEdit, QListView, QMessageBox,
    QPushButton, QScrollArea, QSizePolicy, QVBoxLayout, QWidget,
)

from src.services.multi_record_service import RecordSource, profile_label, slot_report
from src.services.profile_identity import profile_codes
from src.services.placeholder_service import VariableResolver, split_record
from src.services.template_validation_service import check_values
from src.ui_pyside.messages import show_report
from src.ui_pyside.record_model import RecordNames


class ProfilePicker(QDialog):
    def __init__(self, parent, records, model):
        super().__init__(parent)
        self.setWindowTitle("Chọn hồ sơ đã lưu")
        self.resize(550, 420)
        self.profile_id = None
        layout = QVBoxLayout(self)
        search = QLineEdit(placeholderText="Tìm theo tên, ngày sinh hoặc mã hồ sơ")
        search.setAccessibleName("Tìm hồ sơ")
        search.setClearButtonEnabled(True)
        layout.addWidget(search)
        view = QListView()
        model.filter("", None)
        view.setModel(model)
        view.setUniformItemSizes(True)
        layout.addWidget(view)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        choose = buttons.button(QDialogButtonBox.StandardButton.Ok)
        choose.setText("Chọn hồ sơ")
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("Hủy")
        layout.addWidget(buttons)

        def select():
            index = view.currentIndex()
            if index.isValid():
                self.profile_id = records[model.source_row(index)]["profile_id"]
                self.accept()

        def filter_results(query):
            model.filter(query, None)
            view.setCurrentIndex(model.index(0, 0))
            choose.setEnabled(view.currentIndex().isValid())

        view.doubleClicked.connect(select)
        view.activated.connect(select)
        buttons.accepted.connect(select)
        buttons.rejected.connect(self.reject)
        search.textChanged.connect(filter_results)
        search.returnPressed.connect(select)
        filter_results("")
        search.setFocus()


class MultiRecordDialog(QDialog):
    def __init__(self, parent, reports, required, values, declared, today, store, current_id,
                 draft, allow_shared, *, initial_bindings=None, save_session=False, review_template=None, review_slot=None,
                 registry=None, form_validation=None):
        super().__init__(parent)
        self.setWindowTitle("Chọn nguồn dữ liệu")
        self.resize(850, 525)
        self.reports = reports
        self.required = required
        self.values = values
        self.declared = declared
        self.registry = registry
        self.form_validation = form_validation
        self.today = today
        self.store = store
        self.current_id = current_id
        self.draft = draft
        self.allow_shared = allow_shared
        self.save_session = save_session
        self.review_template = review_template
        self.open_id = None
        self.result_bindings = None
        self.bindings = {name: ({"record1": current_id} if current_id and "record1" in dict(report.record_fields)
                                else {}) for name, report in reports.items()}
        for name, slots in (initial_bindings or {}).items():
            if name in reports:
                self.bindings[name] = {slot: slots[slot] for slot, _ in reports[name].record_fields if slot in slots}
        self.model = RecordNames(self)
        self.records = []
        self.by_id = {}
        self.snapshots = {}
        self.slot_checks = {}
        self.dependencies = {}
        for name, report in reports.items():
            for slot, _ in report.record_fields:
                self.dependencies[name, slot] = {slot}
            for _, expression in report.expressions:
                slots = {record for field in (expression.source, *expression.references)
                         if (record := split_record(field)[0])}
                for slot in slots:
                    self.dependencies[name, slot].update(slots)
        self.rows = {}
        layout = QVBoxLayout(self)
        self.templates = QComboBox()
        self.templates.setAccessibleName("Biểu mẫu")
        self.templates.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        for name in reports:
            self.templates.addItem(name)
        layout.addWidget(self.templates)
        note = QLabel("Các trường chung dùng dữ liệu trên màn hình chính. Mỗi vai trò lấy dữ liệu từ hồ sơ được chọn.")
        note.setWordWrap(True)
        layout.addWidget(note)
        self.scroll = QScrollArea(widgetResizable=True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        layout.addWidget(self.scroll, 1)
        tools = QHBoxLayout()
        self.swap = QPushButton("Hoán đổi Record1 và Record2")
        self.swap.clicked.connect(self._swap)
        tools.addWidget(self.swap)
        self.share = QPushButton("Dùng nguồn này cho mẫu khác")
        self.share.clicked.connect(self._share)
        tools.addWidget(self.share)
        refresh = QPushButton("Làm mới hồ sơ")
        refresh.clicked.connect(self._refresh)
        tools.addWidget(refresh)
        tools.addStretch()
        layout.addLayout(tools)
        self.warning = QLabel()
        self.warning.setTextFormat(Qt.TextFormat.PlainText)
        self.warning.setWordWrap(True)
        self.warning.setProperty("validationError", True)
        layout.addWidget(self.warning)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Cancel)
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("Hủy")
        buttons.addButton("Kiểm tra dữ liệu", QDialogButtonBox.ButtonRole.ActionRole).clicked.connect(self._check)
        label = "Xác nhận nguồn" if review_template else "Lưu phiên" if save_session else "Tiếp tục xuất Word"
        proceed = buttons.addButton(label, QDialogButtonBox.ButtonRole.AcceptRole)
        proceed.setProperty("primaryAction", True)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        if review_template:
            self.templates.setCurrentText(review_template)
        self.templates.currentIndexChanged.connect(self._show_template)
        self._refresh()
        if review_slot in self.rows:
            self.rows[review_slot][0].setFocus()

    def _refresh(self):
        try:
            self.store.verify_records_current()
        except OSError:
            fresh = type(self.store)(self.store.path)
            if fresh.load_error:
                self.warning.setText(fresh.load_error)
                return
            self.store = fresh
        self.records = self.store.record_sources()
        self.by_id = {record["profile_id"]: record for record in self.records}
        self.codes = profile_codes(self.records, self.registry)
        self.model.refresh(self.records, lambda record: profile_label(record, self.codes[record["profile_id"]], self.registry))
        self.snapshots.clear()
        self.slot_checks.clear()
        self._show_template()

    def _show_template(self):
        name = self.templates.currentText()
        body = QWidget()
        layout = QVBoxLayout(body)
        self.rows.clear()
        for slot, fields in self.reports[name].record_fields:
            row = QHBoxLayout()
            role = QLabel(slot.capitalize())
            role.setProperty("sectionHeading", True)
            row.addWidget(role)
            pick = QPushButton()
            pick.setAccessibleName(f"Chọn hồ sơ cho {slot}")
            pick.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            pick.clicked.connect(lambda checked=False, slot=slot: self._pick(slot))
            row.addWidget(pick, 1)
            edit = QPushButton("Mở hồ sơ")
            edit.setAccessibleName(f"Mở hồ sơ của {slot}")
            edit.clicked.connect(lambda checked=False, slot=slot: self._open(slot))
            row.addWidget(edit)
            clear = QPushButton("Bỏ chọn")
            clear.setAccessibleName(f"Bỏ chọn hồ sơ của {slot}")
            clear.clicked.connect(lambda checked=False, slot=slot: self._assign(slot, None))
            row.addWidget(clear)
            layout.addLayout(row)
            status = QLabel()
            status.setTextFormat(Qt.TextFormat.PlainText)
            status.setWordWrap(True)
            status.setToolTip(", ".join(fields))
            layout.addWidget(status)
            self.rows[slot] = pick, edit, clear, status
        layout.addStretch()
        self.scroll.setWidget(body)
        self.swap.setVisible({"record1", "record2"} <= self.rows.keys())
        self.share.setVisible(bool(self._matching_templates(name)))
        self._update()

    def _sources(self, name):
        sources = {}
        for slot, profile_id in self.bindings[name].items():
            if profile_id not in self.by_id:
                continue
            if profile_id not in self.snapshots:
                record = self.by_id[profile_id]
                if profile_id == self.current_id and self.draft is not None:
                    record = {**record, "values": self.draft}
                self.snapshots[profile_id] = RecordSource.snapshot(record, self.codes[profile_id], self.registry)
            sources[slot] = self.snapshots[profile_id]
        return sources

    def _update(self):
        name = self.templates.currentText()
        sources = self._sources(name)
        for slot, (pick, edit, clear, status) in self.rows.items():
            source = sources.get(slot)
            profile_id = self.bindings[name].get(slot)
            pick.setText(source.label.replace("&", "&&") if source else "Chọn hồ sơ…")
            pick.setToolTip(source.label if source else "")
            edit.setEnabled(bool(source) and not (self.save_session or self.review_template))
            clear.setEnabled(bool(profile_id))
            if source is None:
                status.setText("Hồ sơ đã thay đổi hoặc bị xóa. Hãy chọn lại." if profile_id else "Chưa chọn nguồn")
                continue
            key = tuple((dep, sources[dep].profile_id if dep in sources else None)
                        for dep in sorted(self.dependencies[name, slot]))
            cached = self.slot_checks.get((name, slot))
            if cached is None or cached[0] != key:
                checked = slot_report(self.reports[name], slot, self.values, self.declared,
                                      self.required.get(name, {}), sources, self.today, registry=self.registry,
                                      form_check=self.form_check(name))
                self.slot_checks[name, slot] = key, checked
            else:
                checked = cached[1]
            issues = {issue.location for issue in (*checked.value_issues, *checked.required_issues)
                      if split_record(issue.location)[0] == slot}
            missing = sum(split_record(field)[0] == slot for field in checked.missing)
            origin = "Dữ liệu đang nhập" if source.profile_id == self.current_id and self.draft is not None else "Đã lưu"
            status.setText(f"{origin} · {missing} trường còn thiếu · {len(issues)} trường cần sửa")
        duplicate = len({source.profile_id for source in sources.values()}) < len(sources)
        self.warning.setText(("Nhiều vai trò đang dùng cùng một hồ sơ. Hãy xác nhận trước khi xuất."
                              if name in self.allow_shared else "Mẫu này yêu cầu hồ sơ khác nhau cho mỗi vai trò.")
                             if duplicate else "")

    def _pick(self, slot):
        picker = ProfilePicker(self, self.records, self.model)
        if picker.exec() == QDialog.DialogCode.Accepted:
            self._assign(slot, picker.profile_id)
        picker.deleteLater()

    def _assign(self, slot, profile_id):
        self.bindings[self.templates.currentText()][slot] = profile_id
        self._update()

    def _swap(self):
        bindings = self.bindings[self.templates.currentText()]
        bindings["record1"], bindings["record2"] = bindings.get("record2"), bindings.get("record1")
        self._update()

    def _open(self, slot):
        self.open_id = self.bindings[self.templates.currentText()][slot]
        self.reject()

    def _matching_templates(self, name):
        slots = dict(self.reports[name].record_fields).keys()
        return [other for other, report in self.reports.items()
                if other != name and dict(report.record_fields).keys() == slots]

    def _share(self):
        name = self.templates.currentText()
        targets = self._matching_templates(name)
        if show_report(self, "Dùng chung nguồn dữ liệu",
                       "Áp dụng các lựa chọn đang hiển thị cho các mẫu sau?\n\n" + "\n".join(targets), confirm=True):
            for other in targets:
                self.bindings[other] = dict(self.bindings[name])

    def _check(self, *, continuing=False):
        try:
            self.store.verify_records_current()
        except OSError:
            self.warning.setText("Kho hồ sơ đã thay đổi. Hãy làm mới hồ sơ và kiểm tra lại nguồn dữ liệu.")
            return False
        result = {name: self._sources(name) for name in self.reports}
        details = []
        blocked = False
        for name, report in self.reports.items():
            resolver = VariableResolver(self.values, self.today, self.declared, records=result[name], registry=self.registry)
            checked = check_values(report, self.values, self.required.get(name, {}), resolver=resolver,
                                   allow_shared=name in self.allow_shared, form_check=self.form_check(name))
            issues = (*checked.source_issues, *checked.value_issues, *checked.required_issues)
            source_error = any(issue.error for issue in checked.source_issues)
            blocked |= source_error
            if continuing and not source_error:
                continue
            lines = list(dict.fromkeys(f"{issue.location} — {issue.message}" for issue in issues))
            if checked.missing:
                lines.append("Trường còn thiếu — " + ", ".join(checked.missing))
            details.append(name + "\n" + ("\n".join(lines) if lines else "Dữ liệu hợp lệ."))
        if details:
            show_report(self, "Kiểm tra nguồn dữ liệu", "\n\n".join(details))
        if not blocked:
            self.result_bindings = result
        return not blocked

    def form_check(self, name):
        return (lambda field, value: self.form_validation.word(name, field, value)) if self.form_validation else None

    def accept(self):
        if self.save_session or self.review_template or self._check(continuing=True):
            super().accept()
