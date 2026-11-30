"""Hiển thị tên dài và phân biệt mở tệp với đánh dấu mẫu."""
from PySide6.QtCore import QPointF, QRect, Qt, Signal
from PySide6.QtGui import QPalette, QTextLayout, QTextOption
from PySide6.QtWidgets import QStyle, QStyledItemDelegate, QStyleOptionViewItem, QTreeWidget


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


class TemplateTree(QTreeWidget):
    fileDoubleClicked = Signal(str)

    def mouseDoubleClickEvent(self, event):
        position = event.position().toPoint()
        index = self.indexAt(position)
        name = index.data(Qt.ItemDataRole.UserRole) if index.column() == 0 else None
        if name and event.button() == Qt.MouseButton.LeftButton:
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
