"""Shared string-backed field editors and responsive group layout."""
from PySide6.QtCore import QSignalBlocker, Qt, QTimer
from PySide6.QtWidgets import (
    QHBoxLayout, QLabel, QLineEdit, QMenu, QPlainTextEdit, QSizePolicy, QStyle, QVBoxLayout, QWidget,
)

from src.services.form_layout import placements
from src.utils.date_utils import normalize_date, parse_date


def editor_value(entry):
    return entry.toPlainText() if isinstance(entry, QPlainTextEdit) else entry.text()


def set_editor_value(entry, value):
    if editor_value(entry) == value:
        return
    with QSignalBlocker(entry):
        if isinstance(entry, QPlainTextEdit):
            entry.setPlainText(value)
        else:
            entry.setText(value)


def create_editor(multiline, change):
    if multiline:
        entry = QPlainTextEdit()
        entry.setTabChangesFocus(True)
        entry.textChanged.connect(lambda: change(entry.toPlainText()))
    else:
        entry = QLineEdit()
        entry.textChanged.connect(change)
        entry.textEdited.connect(lambda value: _format_compact_date(entry, value))
        entry.editingFinished.connect(lambda: _finish_date(entry))
    entry.setMinimumWidth(0)
    entry.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
    return entry


def _finish_date(entry):
    if not getattr(entry, "form_date_input", False) or entry.isReadOnly():
        return
    value = entry.text()
    if parse_date(value) and (formatted := normalize_date(value)) != value:
        entry.setText(formatted)


def _format_compact_date(entry, value):
    if getattr(entry, "form_date_input", False) and len(value) == 8 and value.isdecimal():
        QTimer.singleShot(0, entry, lambda: _finish_date(entry) if entry.text() == value else None)


def configure_editor(entry, config, definition, fallback_hint="", *, allow_correction=False, date_field=None):
    kind = config.input_kind(definition) if config else ""
    options = config.options(definition) if config else ()
    read_only = bool(config and config.read_only and not allow_correction)
    if date_field is None:
        date_field = bool(definition and definition.effective_type == "date") or (
            allow_correction and getattr(entry, "form_date_input", False))
    entry.form_date_input = kind == "date" or ((not config or config.widget == "auto") and date_field)
    hint = (config.hint if config else "") or fallback_hint or (
        "ddmmyyyy hoặc dd/mm/yyyy" if entry.form_date_input else "hh:mm" if kind == "time" else "")
    entry.setPlaceholderText(hint)
    entry.setReadOnly(read_only)
    entry.setMaximumWidth(config.width if config and config.width else 16777215)
    if isinstance(entry, QPlainTextEdit):
        entry.setFixedHeight(entry.fontMetrics().lineSpacing() * (config.height if config else 3) + 12)
        return
    state = (kind, options, read_only)
    if getattr(entry, "form_picker_state", None) == state:
        return
    entry.form_picker_state = state
    if previous := getattr(entry, "form_picker", None):
        entry.removeAction(previous)
        previous.deleteLater()
        entry.form_menu.deleteLater()
        entry.form_picker = None
    if read_only or kind not in ("choice", "boolean") or not options:
        return
    menu = QMenu(entry)
    for value in options:
        menu.addAction(value.replace("&", "&&"), lambda checked=False, value=value: entry.setText(value))
    menu.addAction("Xóa giá trị", entry.clear)
    picker = entry.addAction(entry.style().standardIcon(QStyle.StandardPixmap.SP_ArrowDown),
                             QLineEdit.ActionPosition.TrailingPosition)
    picker.setToolTip("Chọn giá trị")
    picker.triggered.connect(lambda: menu.popup(entry.mapToGlobal(entry.rect().bottomLeft())))
    entry.form_picker, entry.form_menu = picker, menu


def plain_label(text=""):
    label = QLabel(text)
    label.setTextFormat(Qt.TextFormat.PlainText)
    return label


def field_card(entry, name):
    card = QWidget()
    layout = QVBoxLayout(card)
    layout.setContentsMargins(0, 0, 0, 0)
    layout.setSpacing(3)
    title = QWidget()
    title_layout = QHBoxLayout(title)
    title_layout.setContentsMargins(0, 0, 0, 0)
    title_layout.setSpacing(4)
    label = plain_label(name)
    label.setWordWrap(True)
    label.setBuddy(entry)
    mark = QLabel("*")
    mark.setProperty("requiredMark", True)
    title_layout.addWidget(label)
    title_layout.addWidget(mark, 0, Qt.AlignmentFlag.AlignTop)
    title_layout.addStretch(1)
    row = QHBoxLayout()
    row.addWidget(title)
    layout.addLayout(row)
    layout.addWidget(entry)
    feedback = plain_label()
    feedback.setWordWrap(True)
    feedback.setProperty("validationError", True)
    feedback.hide()
    layout.addWidget(feedback)
    card.entry_row = row
    return card, label, mark, feedback


def label_position(card, entry, side):
    row, layout = card.entry_row, card.layout()
    side = bool(side)
    if (row.indexOf(entry) >= 0) == side:
        return
    if side:
        layout.removeWidget(entry)
        row.addWidget(entry, 2)
    else:
        row.removeWidget(entry)
        layout.insertWidget(1, entry)


def responsive_columns(widget, width, requested):
    minimum = widget.fontMetrics().horizontalAdvance("0") * 24
    return max(1, min(requested, width // max(1, minimum)))


def place_group(grid, widget, row, width, columns, entries, *, grid_columns=None):
    """Place cards inside a shared grid, reserving equal widths within each group."""
    count = responsive_columns(widget, width, columns)
    tracks = count if grid_columns is None else grid_columns
    stride = tracks // count
    bottom = row
    configs = (config for config, _ in entries)
    for (offset, column, span), (_, card) in zip(placements(configs, count), entries):
        grid.addWidget(card, row + offset, column * stride, 1, span * stride)
        bottom = max(bottom, row + offset + 1)
    return bottom
