"""Modal editing for the properties that do not fit in a layout row."""
from dataclasses import replace

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFormLayout, QLabel, QLineEdit,
    QPlainTextEdit, QScrollArea, QSpinBox, QTabWidget, QToolButton, QVBoxLayout, QWidget,
)

from src.services.data_validation import NUMERIC_RULES, RULES, check_rule, compile_rule
from src.ui_pyside.appearance import set_state
from src.ui_pyside.form_layout_view import widget_options
from src.ui_pyside.form_renderer import plain_label


def choice(items, current):
    widget = QComboBox()
    for key, title in items:
        widget.addItem(title, key)
    widget.setCurrentIndex(widget.findData(current))
    return widget


def number(low, high, value, automatic=""):
    widget = QSpinBox()
    widget.setRange(low, high)
    if automatic:
        widget.setSpecialValueText(automatic)
    widget.setValue(value)
    return widget


class FieldProperties(QDialog):
    def __init__(self, parent, field, definition, groups, location, inherited):
        super().__init__(parent)
        self.original = self.result_field = field
        self.definition = definition
        self.inherited = inherited
        self.groups = groups
        self.controls = {}
        self.setWindowTitle("Thuộc tính trường nhập")
        screen = self.screen().availableGeometry()
        self.resize(min(500, screen.width() - 24), min(470, screen.height() - 56))
        root = QVBoxLayout(self)
        title = plain_label(definition.canonical_name if definition else "Trường chưa có trong danh mục")
        title.setWordWrap(True)
        title.setProperty("sectionHeading", True)
        root.addWidget(title)
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        general = self.page("Chung")
        for key, text in (("label", "Nhãn hiển thị"), ("default", "Giá trị mặc định"),
                          ("hint", "Gợi ý nhập"), ("tooltip", "Chú thích")):
            self.add_control(general, key, text, QLineEdit(getattr(field, key)))
        self.add_control(general, "widget", "Kiểu nhập", choice(widget_options(definition, field.widget), field.widget))
        self.choice_text = "\n".join(field.choices)
        options = QPlainTextEdit(self.choice_text)
        options.setPlaceholderText("Mỗi lựa chọn một dòng")
        options.setTabChangesFocus(True)
        options.setFixedHeight(options.fontMetrics().lineSpacing() * 3 + 16)
        options.setToolTip("Để trống để dùng lựa chọn đã khai báo trong Danh mục trường.")
        self.add_control(general, "choices", "Danh sách lựa chọn", options)
        self.general_form = general
        self.add_check(general, "read_only", "Chỉ đọc")
        self.add_check(general, "pinned", "Luôn hiển thị trong phạm vi")

        validation = self.page("Kiểm tra")
        rules_text = []
        if definition and definition.rule_kind:
            rules_text.append("Danh mục · " + RULES[definition.rule_kind].label)
            if definition.rule_parameters:
                rules_text.append(", ".join(definition.rule_parameters))
        if inherited:
            rules_text.append("Bắt buộc theo biểu mẫu Word")
        summary = plain_label(" · ".join(rules_text))
        summary.setWordWrap(True)
        if rules_text:
            validation.addRow(summary)
        self.add_check(validation, "required", "Bắt buộc trong cấu hình này")
        options = [("", "Không thêm quy tắc")]
        options.extend((key, spec.label) for key, spec in RULES.items()
                       if key == field.rule or key != "required" and not (
                           key in NUMERIC_RULES and definition and definition.effective_type == "identifier"))
        self.rule = choice(options, field.rule)
        validation.addRow("Quy tắc bổ sung", self.rule)
        self.parameter_rows = [(QLabel(), QLineEdit(field.parameters[i] if i < len(field.parameters) else ""))
                               for i in range(2)]
        for label, editor in self.parameter_rows:
            validation.addRow(label, editor)
            editor.textChanged.connect(self.validate_trial)
        self.rule.activated.connect(self.rule_changed)
        self.add_control(validation, "error", "Thông báo lỗi", QLineEdit(field.error))
        self.trial = QLineEdit()
        self.trial.setAccessibleName("Kiểm tra thử")
        validation.addRow("Kiểm tra thử", self.trial)
        self.trial.textChanged.connect(self.validate_trial)
        self.trial_result = plain_label()
        self.trial_result.setWordWrap(True)
        self.trial_result.setProperty("validationError", True)
        validation.addRow(self.trial_result)
        self.controls_connect()

        advanced = self.page("Nâng cao")
        self.group = choice(((group.group_id, group.title) for group in groups), location[0])
        self.position = number(1, len(self.current_group().fields), location[1] + 1)
        self.group.activated.connect(self.group_changed)
        advanced.addRow("Nhóm", self.group)
        advanced.addRow("Thứ tự", self.position)
        self.add_control(advanced, "span", "Số cột chiếm", number(1, 3, field.span))
        self.add_control(advanced, "column", "Cột bắt đầu", choice(
            ((-1, "Tự động"), (0, "1"), (1, "2"), (2, "3")), field.column))
        self.add_control(advanced, "width", "Rộng tối đa (px)", number(0, 2000, field.width, "Tự động"))
        self.add_control(advanced, "height", "Cao (số dòng)", number(2, 30, field.height))
        self.add_check(advanced, "new_row", "Bắt đầu hàng mới")
        self.add_check(advanced, "side_label", "Nhãn bên trái")
        technical = QToolButton(text="Chi tiết kỹ thuật", checkable=True)
        technical.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
        advanced.addRow(technical)
        types = {"identifier": "Mã định danh", "text": "Văn bản", "date": "Ngày tháng",
                 "time": "Thời gian", "number": "Số", "choice": "Lựa chọn"}
        kind = types[definition.effective_type] if definition else "Chưa ánh xạ"
        identity = plain_label(f"Mã trường · {field.field_id}\nKiểu dữ liệu · {kind}")
        identity.setWordWrap(True)
        identity.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        advanced.addRow(identity)
        identity.hide()
        technical.toggled.connect(identity.setVisible)

        self.error = plain_label()
        self.error.setWordWrap(True)
        self.error.setProperty("validationError", True)
        self.error.hide()
        root.addWidget(self.error)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.button(QDialogButtonBox.StandardButton.Save).setText("Lưu")
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("Hủy")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)
        self.rule_changed(reset=False)

    def page(self, title):
        page = QWidget()
        form = QFormLayout(page)
        form.setRowWrapPolicy(QFormLayout.RowWrapPolicy.WrapLongRows)
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        scroll = QScrollArea()
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        scroll.setWidgetResizable(True)
        scroll.setWidget(page)
        self.tabs.addTab(scroll, title)
        return form

    def add_control(self, form, key, title, widget):
        self.controls[key] = widget
        form.addRow(title, widget)

    def add_check(self, form, key, title):
        check = QCheckBox(title)
        check.setChecked(getattr(self.original, key))
        self.controls[key] = check
        form.addRow(check)

    def controls_connect(self):
        self.controls["widget"].activated.connect(self.widget_changed)
        self.controls["required"].toggled.connect(self.validate_trial)
        self.controls["choices"].textChanged.connect(self.validate_trial)
        self.controls["error"].textChanged.connect(self.validate_trial)
        self.widget_changed()

    def widget_changed(self, *_args):
        widget = self.controls["widget"].currentData()
        field = replace(self.original, widget=widget)
        self.general_form.setRowVisible(self.controls["choices"],
                                        field.input_kind(self.definition) == "choice" or bool(field.choices))
        self.validate_trial()

    def current_group(self):
        return next(group for group in self.groups if group.group_id == self.group.currentData())

    def group_changed(self):
        group = self.current_group()
        count = len(group.fields) + int(self.original not in group.fields)
        self.position.setMaximum(count)
        self.position.setValue(count)

    def rule_changed(self, *_args, reset=True):
        kind = self.rule.currentData()
        labels = RULES[kind].parameters if kind else ()
        for i, (label, editor) in enumerate(self.parameter_rows):
            label.setText(labels[i] if i < len(labels) else "")
            label.setVisible(i < len(labels))
            editor.setVisible(i < len(labels))
            if reset:
                editor.clear()
        self.validate_trial()

    def draft(self):
        values = {}
        for key, editor in self.controls.items():
            if isinstance(editor, QComboBox):
                values[key] = editor.currentData()
            elif isinstance(editor, QCheckBox):
                values[key] = editor.isChecked()
            elif isinstance(editor, QSpinBox):
                values[key] = editor.value()
            elif isinstance(editor, QPlainTextEdit):
                values[key] = editor.toPlainText()
            else:
                values[key] = editor.text()
        choices = values["choices"]
        values["choices"] = self.original.choices if choices == self.choice_text else tuple(
            dict.fromkeys(value.strip() for value in choices.splitlines() if value.strip()))
        kind = self.rule.currentData() or ""
        params = tuple(editor.text() for _, editor in self.parameter_rows[:len(RULES[kind].parameters)]) if kind else ()
        if kind:
            compile_rule(kind, params)
        return replace(self.original, **values, rule=kind, parameters=params)

    def validate_trial(self, *_args):
        value = self.trial.text()
        try:
            field = self.draft()
            message = (self.definition.validate(value) if self.definition else "") or field.problem(value, self.definition)
            if not message:
                message = next((error for rule in self.inherited if (error := check_rule(rule, value))), "")
        except ValueError as exc:
            message = str(exc)
        set_state(self.trial, "validationState", "error" if message else "valid" if value else "")
        self.trial_result.setText(message or ("Hợp lệ" if value else "Có thể để trống"))

    def accept(self):
        try:
            self.result_field = self.draft()
        except ValueError as exc:
            self.error.setText(str(exc))
            self.error.show()
            self.tabs.setCurrentIndex(1)
            return
        super().accept()
