"""Vẽ tên tệp trên tối đa hai dòng, theo chiều rộng hiện có."""
from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QPalette, QTextLayout, QTextOption
from PySide6.QtWidgets import QStyle, QStyledItemDelegate, QStyleOptionViewItem, QTreeWidget


class FileNameDelegate(QStyledItemDelegate):
    reserved_width = 0

    def _lines(self, option, width):
        text = option.text
        metrics = option.fontMetrics
        if metrics.horizontalAdvance(text) <= width:
            return (text,)
        layout = QTextLayout(text, option.font)
        wrap = QTextOption()
        wrap.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        layout.setTextOption(wrap)
        layout.beginLayout()
        line = layout.createLine()
        line.setLineWidth(width)
        end = line.textLength()
        layout.endLayout()
        if metrics.horizontalAdvance(text[end:].lstrip()) > width:
            wrap.setWrapMode(QTextOption.WrapMode.WrapAnywhere)
            layout.setTextOption(wrap)
            layout.beginLayout()
            line = layout.createLine()
            line.setLineWidth(width)
            end = line.textLength()
            layout.endLayout()
        return (text[:end].rstrip(),
                metrics.elidedText(text[end:].lstrip(), Qt.TextElideMode.ElideMiddle, width))

    def _text_rect(self, option):
        widget = option.widget or self.parent()
        style = widget.style()
        text = style.subElementRect(QStyle.SubElement.SE_ItemViewItemText, option, widget)
        margin = style.pixelMetric(QStyle.PixelMetric.PM_FocusFrameHMargin, option, widget) + 1
        return text.adjusted(margin, 0, -margin, 0)

    def sizeHint(self, option, index):
        size = super().sizeHint(option, index)
        display = QStyleOptionViewItem(option)
        self.initStyleOption(display, index)
        if not display.text:
            return size
        view = self.parent()
        width = view.viewport().width()
        if isinstance(view, QTreeWidget):
            index_parent = index.parent()
            indent = 0
            if index.column() == 0:
                indent = int(view.rootIsDecorated())
                while index_parent.isValid():
                    indent += 1
                    index_parent = index_parent.parent()
            width = view.columnWidth(index.column()) - indent * view.indentation()
        display.rect.setWidth(max(1, width - self.reserved_width))
        display.rect.setHeight(size.height())
        if len(self._lines(display, max(1, self._text_rect(display).width()))) == 2:
            size.setHeight(size.height() + display.fontMetrics.lineSpacing())
        return size

    def paint(self, painter, option, index):
        display = QStyleOptionViewItem(option)
        display.rect.adjust(0, 0, -self.reserved_width, 0)
        self.initStyleOption(display, index)
        text = self._text_rect(display)
        lines = self._lines(display, max(1, text.width()))
        display.text = ""
        widget = display.widget or self.parent()
        style = widget.style()
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, display, painter, widget)
        palette = display.palette
        color = QPalette.ColorRole.HighlightedText if display.state & QStyle.StateFlag.State_Selected else QPalette.ColorRole.Text
        group = QPalette.ColorGroup.Active if display.state & QStyle.StateFlag.State_Enabled else QPalette.ColorGroup.Disabled
        metrics = display.fontMetrics
        y = text.center().y() - (len(lines) * metrics.lineSpacing()) // 2 + metrics.ascent()
        painter.save()
        painter.setClipRect(text)
        painter.setFont(display.font)
        painter.setPen(palette.color(group, color))
        for line in lines:
            painter.drawText(QPoint(text.left(), y), line)
            y += metrics.lineSpacing()
        painter.restore()
