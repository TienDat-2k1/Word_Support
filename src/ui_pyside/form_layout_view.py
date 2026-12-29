"""Model-backed rows for editing a form layout without persistent editors."""
from PySide6.QtCore import QMimeData, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QDrag, QPainter
from PySide6.QtWidgets import (
    QComboBox, QFrame, QHeaderView, QStyle, QStyledItemDelegate, QStyleOptionComboBox, QTreeWidget,
)

from src.services.form_layout import WIDGETS

KEY = Qt.ItemDataRole.UserRole
OPTIONS = KEY + 1
CURRENT = KEY + 2
FIELD_MIME = "application/x-word-support-form-field"
NAME, INPUT, WIDTH, REQUIRED, PROPERTIES = range(5)
INPUT_LABELS = {**WIDGETS, "auto": "Mặc định", "text": "Văn bản", "multiline": "Nhiều dòng",
                "date": "Ngày tháng", "choice": "Lựa chọn"}


def widget_options(definition, current):
    options = INPUT_LABELS
    if definition and definition.effective_type == "identifier":
        options = {key: INPUT_LABELS[key] for key in ("auto", "text", "multiline")}
    if current not in options:
        options = {current: "Thiết lập cũ · " + INPUT_LABELS[current], **options}
    return tuple(options.items())


def drag_field(view, field_id):
    mime = QMimeData()
    mime.setData(FIELD_MIME, field_id.encode("utf-8"))
    drag = QDrag(view)
    drag.setMimeData(mime)
    drag.exec(Qt.DropAction.MoveAction)


class CatalogTree(QTreeWidget):
    def startDrag(self, _actions):
        item = self.currentItem()
        if item and item.parent() and item.flags() & Qt.ItemFlag.ItemIsDragEnabled:
            drag_field(self, item.data(0, KEY))


class ChoiceDelegate(QStyledItemDelegate):
    changed = Signal(str, int, object)

    def paint(self, painter, option, index):
        if not index.parent().isValid():
            super().paint(painter, option, index)
            return
        style = option.widget.style()
        painter.save()
        style.drawPrimitive(QStyle.PrimitiveElement.PE_PanelItemViewItem, option, painter, option.widget)
        box = QStyleOptionComboBox()
        box.rect = option.rect.adjusted(3, 2, -3, -2)
        box.state = QStyle.StateFlag.State_Enabled
        box.palette = option.palette
        box.currentText = index.data(Qt.ItemDataRole.DisplayRole)
        arrow = style.subControlRect(QStyle.ComplexControl.CC_ComboBox, box,
                                     QStyle.SubControl.SC_ComboBoxArrow, option.widget)
        box.currentText = option.fontMetrics.elidedText(
            box.currentText, Qt.TextElideMode.ElideRight, max(0, box.rect.width() - arrow.width() - 7))
        style.drawComplexControl(QStyle.ComplexControl.CC_ComboBox, box, painter, option.widget)
        style.drawControl(QStyle.ControlElement.CE_ComboBoxLabel, box, painter, option.widget)
        painter.restore()

    def sizeHint(self, option, index):
        return QSize(0, max(24, option.fontMetrics.height() + 8))

    def createEditor(self, parent, option, index):
        if not index.parent().isValid() or not index.data(OPTIONS):
            return None
        editor = QComboBox(parent)
        for value, text in index.data(OPTIONS) or ():
            editor.addItem(text, value)
        editor.activated.connect(lambda: self._finish(editor))
        return editor

    def _finish(self, editor):
        self.commitData.emit(editor)
        self.closeEditor.emit(editor)

    def setEditorData(self, editor, index):
        editor.setCurrentIndex(editor.findData(index.data(CURRENT)))

    def setModelData(self, editor, _model, index):
        value = editor.currentData()
        if value is not None and value != index.data(CURRENT):
            self.changed.emit(index.siblingAtColumn(NAME).data(KEY), index.column(), value)

    def updateEditorGeometry(self, editor, option, index):
        editor.setGeometry(option.rect.adjusted(2, 1, -2, -1))


class LayoutTree(QTreeWidget):
    field_dropped = Signal(str, str, str)

    def __init__(self):
        super().__init__()
        self.setHeaderLabels(("Tên trường", "Kiểu nhập", "Độ rộng", "Bắt buộc", ""))
        self.setUniformRowHeights(True)
        self.setAlternatingRowColors(True)
        self.setAllColumnsShowFocus(True)
        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDragDropMode(self.DragDropMode.DragDrop)
        self.setEditTriggers(self.EditTrigger.NoEditTriggers)
        self.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.header().setStretchLastSection(False)
        self.header().setSectionResizeMode(NAME, QHeaderView.ResizeMode.Stretch)
        self.header().setSectionResizeMode(PROPERTIES, QHeaderView.ResizeMode.Fixed)
        scale = self.fontMetrics().horizontalAdvance("0")
        for column, units in ((INPUT, 18), (WIDTH, 17), (REQUIRED, 11), (PROPERTIES, 5)):
            self.setColumnWidth(column, scale * units)
        self.choice = ChoiceDelegate(self)
        self.setItemDelegateForColumn(INPUT, self.choice)
        self.setItemDelegateForColumn(WIDTH, self.choice)
        self._guide = None
        self._drag_point = None
        self._scroll_step = 0
        self._scroll_timer = QTimer(self, interval=55)
        self._scroll_timer.timeout.connect(self._scroll_drag)

    def startDrag(self, _actions):
        item = self.currentItem()
        if item and item.parent():
            drag_field(self, item.data(NAME, KEY))

    def keyPressEvent(self, event):
        item = self.currentItem()
        if (item and item.parent() and self.currentColumn() in (INPUT, WIDTH)
                and event.key() in (Qt.Key.Key_F2, Qt.Key.Key_Return, Qt.Key.Key_Enter)):
            self.editItem(item, self.currentColumn())
            event.accept()
            return
        super().keyPressEvent(event)

    def _destination(self, point):
        hit = self.itemAt(point)
        if hit is None:
            group = self.topLevelItem(self.topLevelItemCount() - 1) if self.topLevelItemCount() else None
            return (group.data(NAME, KEY) if group else "", "", None)
        group = hit.parent()
        if group is None:
            return hit.data(NAME, KEY), "", self.visualItemRect(hit).bottom()
        rect = self.visualItemRect(hit)
        below = point.y() >= rect.center().y()
        next_item = group.child(group.indexOfChild(hit) + 1) if below else hit
        before = next_item.data(NAME, KEY) if next_item else ""
        return group.data(NAME, KEY), before, rect.bottom() if below else rect.top()

    def dragEnterEvent(self, event):
        if event.mimeData().hasFormat(FIELD_MIME):
            event.acceptProposedAction()

    def dragMoveEvent(self, event):
        if event.mimeData().hasFormat(FIELD_MIME):
            point = event.position().toPoint()
            self._drag_point = point
            self._guide = self._destination(point)[2]
            margin = self.autoScrollMargin()
            self._scroll_step = (-1 if point.y() < margin else
                                 1 if point.y() >= self.viewport().height() - margin else 0)
            if self._scroll_step and not self._scroll_timer.isActive():
                self._scroll_timer.start()
            elif not self._scroll_step:
                self._scroll_timer.stop()
            self.viewport().update()
            event.acceptProposedAction()

    def dragLeaveEvent(self, event):
        self._clear_guide()
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        self._clear_guide()
        try:
            field = bytes(event.mimeData().data(FIELD_MIME)).decode("utf-8")
        except UnicodeError:
            return
        if field:
            group, before, _ = self._destination(event.position().toPoint())
            self.field_dropped.emit(field, group, before)
            event.acceptProposedAction()

    def _clear_guide(self):
        self._scroll_timer.stop()
        self._drag_point = None
        self._guide = None
        self.viewport().update()

    def _scroll_drag(self):
        scroll = self.verticalScrollBar()
        scroll.setValue(scroll.value() + self._scroll_step * scroll.singleStep())
        self._guide = self._destination(self._drag_point)[2]
        self.viewport().update()

    def paintEvent(self, event):
        super().paintEvent(event)
        if self._guide is not None:
            painter = QPainter(self.viewport())
            painter.setPen(self.palette().highlight().color())
            painter.drawLine(0, self._guide, self.viewport().width(), self._guide)
            painter.end()
