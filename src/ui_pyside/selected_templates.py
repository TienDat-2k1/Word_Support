"""Danh sách mẫu đã chọn và thao tác bỏ chọn theo đường dẫn."""
from PySide6.QtCore import QEvent, QRect, Qt, Signal
from PySide6.QtWidgets import QListWidget, QStyledItemDelegate, QStyleOptionViewItem

from src.ui_pyside.icons import icon


class RemoveTemplateDelegate(QStyledItemDelegate):
    def initStyleOption(self, option, index):
        super().initStyleOption(option, index)
        path = index.data(Qt.ItemDataRole.UserRole)
        if path:
            option.text = path.rsplit("/", 1)[-1]

    @staticmethod
    def _remove_rect(option):
        return QRect(option.rect.right() - 25, option.rect.top(), 26, option.rect.height())

    def sizeHint(self, option, index):
        content = QStyleOptionViewItem(option)
        content.rect.adjust(0, 0, -26, 0)
        return super().sizeHint(content, index)

    def paint(self, painter, option, index):
        content = QStyleOptionViewItem(option)
        content.rect.adjust(0, 0, -26, 0)
        super().paint(painter, content, index)
        icon("close", "#64748B").paint(painter, self._remove_rect(option).adjusted(5, 0, -5, 0))

    def editorEvent(self, event, model, option, index):
        if (event.type() == QEvent.Type.MouseButtonRelease
                and event.button() == Qt.MouseButton.LeftButton
                and self._remove_rect(option).contains(event.position().toPoint())):
            self.parent().removeRequested.emit(index.data(Qt.ItemDataRole.UserRole))
            return True
        return super().editorEvent(event, model, option, index)


class SelectedTemplates(QListWidget):
    removeRequested = Signal(str)

    def __init__(self):
        super().__init__()
        self.setItemDelegate(RemoveTemplateDelegate(self))
        self.setToolTip("Nhấn × hoặc phím Delete để bỏ chọn biểu mẫu.")

    def keyPressEvent(self, event):
        item = self.currentItem()
        if event.key() == Qt.Key.Key_Delete and item is not None:
            self.removeRequested.emit(item.data(Qt.ItemDataRole.UserRole))
            event.accept()
            return
        super().keyPressEvent(event)
