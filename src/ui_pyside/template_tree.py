"""Hiển thị tên dài và phân biệt mở tệp với đánh dấu mẫu."""
from PySide6.QtCore import QPointF, QRect, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPalette, QTextLayout, QTextOption
from PySide6.QtWidgets import QAbstractItemView, QStyle, QStyledItemDelegate, QStyleOptionViewItem, QTreeWidget

from src.ui_pyside.appearance import contrast_ratio


_STATUS_COLORS = {
    "error": ("#a1192d", "#ffb5c0"),
    "warning": ("#994600", "#ffbe80"),
    "valid": ("#20643b", "#8be0a9"),
    "pending": ("#586574", "#adb8c5"),
}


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
        group = QPalette.ColorGroup.Inactive
        if not styled.state & QStyle.StateFlag.State_Enabled:
            group = QPalette.ColorGroup.Disabled
        elif styled.state & QStyle.StateFlag.State_Active:
            group = QPalette.ColorGroup.Active
        painter.save()
        painter.setClipRect(rect, Qt.ClipOperation.IntersectClip)
        painter.setPen(styled.palette.color(group, role))
        layout.draw(painter, QPointF(rect.x(), rect.y() + max(0, (rect.height() - height) / 2)))
        painter.restore()


class TemplateStatusDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index):
        variants = _STATUS_COLORS.get(index.data(Qt.ItemDataRole.UserRole))
        if variants is None:
            super().paint(painter, option, index)
            return
        content = QStyleOptionViewItem(option)
        content.rect.adjust(14, 0, 0, 0)
        super().paint(painter, content, index)
        role = QPalette.ColorRole.Base
        if option.state & QStyle.StateFlag.State_Selected:
            role = QPalette.ColorRole.Highlight
        elif option.features & QStyleOptionViewItem.ViewItemFeature.Alternate:
            role = QPalette.ColorRole.AlternateBase
        background = option.palette.color(role)
        color = max(map(QColor, variants), key=lambda candidate: contrast_ratio(candidate, background))
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        painter.drawEllipse(QPointF(option.rect.left() + 8, option.rect.center().y()), 3, 3)
        painter.restore()

    def sizeHint(self, option, index):
        size = super().sizeHint(option, index)
        if index.data(Qt.ItemDataRole.UserRole):
            size.setWidth(size.width() + 14)
        return size


class TemplateTree(QTreeWidget):
    fileDoubleClicked = Signal(str)
    statusDoubleClicked = Signal(str)

    def __init__(self):
        super().__init__()
        self.name_minimum = 0
        self.setIndentation(14)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setItemDelegateForColumn(1, TemplateStatusDelegate(self))
        self.header().sectionResized.connect(self._resize_name_column)

    def set_folder_depth(self, levels):
        self.name_minimum = (levels + 1) * self.indentation() + 60
        self._resize_name_column()

    def _resize_name_column(self, column=1, *_):
        if column == 1 and self.columnCount() == 2:
            width = max(self.name_minimum, self.viewport().width() - self.columnWidth(1))
            self.setColumnWidth(0, width)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._resize_name_column()

    def mouseDoubleClickEvent(self, event):
        position = event.position().toPoint()
        index = self.indexAt(position)
        name = index.siblingAtColumn(0).data(Qt.ItemDataRole.UserRole)
        if name and event.button() == Qt.MouseButton.LeftButton:
            if index.column() == 1:
                self.setCurrentIndex(index)
                self.statusDoubleClicked.emit(name)
                return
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
