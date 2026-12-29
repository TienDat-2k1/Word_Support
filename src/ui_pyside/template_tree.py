"""Cây biểu mẫu và delegate vẽ trạng thái kiểm tra."""
from functools import lru_cache

from PySide6.QtCore import QPointF, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPalette
from PySide6.QtWidgets import QAbstractItemView, QStyle, QStyledItemDelegate, QStyleOptionViewItem, QTreeWidget

from src.ui_pyside.appearance import contrast_ratio
from src.ui_pyside.file_name_delegate import FileNameDelegate


_STATUS_COLORS = {
    "error": ("#a1192d", "#ffb5c0"),
    "warning": ("#994600", "#ffbe80"),
    "valid": ("#20643b", "#8be0a9"),
    "pending": ("#586574", "#adb8c5"),
}


@lru_cache(maxsize=32)
def _dot_color(status, background_rgb):
    background = QColor.fromRgb(background_rgb)
    return max(map(QColor, _STATUS_COLORS[status]), key=lambda candidate: contrast_ratio(candidate, background))


class TemplateStatusDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index):
        super().paint(painter, option, index)
        status = index.data(Qt.ItemDataRole.UserRole)
        if status not in _STATUS_COLORS:
            return
        role = QPalette.ColorRole.Base
        if option.state & QStyle.StateFlag.State_Selected:
            role = QPalette.ColorRole.Highlight
        elif option.features & QStyleOptionViewItem.ViewItemFeature.Alternate:
            role = QPalette.ColorRole.AlternateBase
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(_dot_color(status, option.palette.color(role).rgb()))
        painter.drawEllipse(QPointF(option.rect.center()) + QPointF(.5, .5), 4.5, 4.5)
        painter.restore()


class TemplateTree(QTreeWidget):
    fileDoubleClicked = Signal(str)
    statusActivated = Signal(str)

    def __init__(self):
        super().__init__()
        self.setObjectName("templateTree")
        self.setIndentation(13)
        self.setIconSize(QSize(14, 14))
        self.setUniformRowHeights(False)
        self.setTextElideMode(Qt.TextElideMode.ElideRight)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setItemDelegateForColumn(0, FileNameDelegate(self))
        self.setItemDelegateForColumn(1, TemplateStatusDelegate(self))
        self.header().sectionResized.connect(self.scheduleDelayedItemsLayout)

    def mouseReleaseEvent(self, event):
        index = self.indexAt(event.position().toPoint())
        name = index.siblingAtColumn(0).data(Qt.ItemDataRole.UserRole)
        super().mouseReleaseEvent(event)
        if name and index.column() == 1 and event.button() == Qt.MouseButton.LeftButton:
            self.statusActivated.emit(name)

    def keyPressEvent(self, event):
        name = self.currentIndex().siblingAtColumn(0).data(Qt.ItemDataRole.UserRole)
        if name and event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not event.isAutoRepeat():
            self.statusActivated.emit(name)
            event.accept()
            return
        super().keyPressEvent(event)

    def mouseDoubleClickEvent(self, event):
        position = event.position().toPoint()
        index = self.indexAt(position)
        name = index.siblingAtColumn(0).data(Qt.ItemDataRole.UserRole)
        if name and event.button() == Qt.MouseButton.LeftButton and index.column() == 0:
            option = QStyleOptionViewItem()
            self.initViewItemOption(option)
            self.itemDelegateForIndex(index).initStyleOption(option, index)
            option.rect = self.visualRect(index)
            style = self.style()
            checkbox = style.subElementRect(QStyle.SubElement.SE_ItemViewItemCheckIndicator, option, self)
            label = style.subElementRect(QStyle.SubElement.SE_ItemViewItemText, option, self)
            if label.contains(position) and not checkbox.contains(position):
                super().mouseDoubleClickEvent(event)
                self.fileDoubleClicked.emit(name)
                return
        super().mouseDoubleClickEvent(event)
