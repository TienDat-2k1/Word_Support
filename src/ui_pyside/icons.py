"""Biểu tượng outline vẽ bằng Qt, dùng được trong bản đóng gói offline."""
from functools import lru_cache
from pathlib import Path

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap, QPolygonF


_FILE = [[(4, 2), (10, 2), (14, 6), (14, 14), (4, 14), (4, 2)], [(10, 2), (10, 6), (14, 6)]]
_PATHS = {
    "file": _FILE,
    "new": _FILE + [[(6, 10), (11, 10)], [(8.5, 7.5), (8.5, 12.5)]],
    "word": _FILE + [[(5.5, 8), (7, 12), (8.5, 9), (10, 12), (12, 8)]],
    "excel": _FILE + [[(6, 8), (11, 12)], [(11, 8), (6, 12)]],
    "folder": [[(2, 4), (7, 4), (9, 6), (14, 6), (14, 13), (2, 13), (2, 4)],
               [(2, 7), (14, 7)]],
    "save": [[(2, 2), (12, 2), (14, 4), (14, 14), (2, 14), (2, 2)],
             [(5, 2), (5, 6), (11, 6), (11, 2)], [(5, 14), (5, 9), (11, 9), (11, 14)]],
    "search": [[(10.7, 10.7), (14, 14)]],
    "person": [[(2, 14), (3, 11), (6, 9.5), (10, 9.5), (13, 11), (14, 14), (2, 14)]],
    "close": [[(5, 5), (11, 11)], [(11, 5), (5, 11)]],
    "layers": [[(2, 5), (8, 2), (14, 5), (8, 8), (2, 5)],
               [(2, 8), (8, 11), (14, 8)], [(2, 11), (8, 14), (14, 11)]],
    "drag": [[(5, y), (5.4, y)] for y in (4, 8, 12)] + [[(10, y), (10.4, y)] for y in (4, 8, 12)],
    "calendar": [[(2, 4), (14, 4), (14, 14), (2, 14), (2, 4)], [(2, 7), (14, 7)],
                 [(5, 2), (5, 5)], [(11, 2), (11, 5)]],
    "clock": [[(8, 4), (8, 8), (11, 9)]],
    "identifier": [[(2, 4), (14, 4), (14, 12), (2, 12), (2, 4)],
                   [(5, 7), (6, 7)], [(5, 9), (6, 9)], [(8, 7), (12, 7)], [(8, 9), (12, 9)]],
    "choice": [[(2, 4), (14, 4), (14, 12), (2, 12), (2, 4)], [(9, 7), (11, 9), (13, 7)]],
    "undo": [[(7, 3), (3, 7), (7, 11)], [(3, 7), (10, 7), (13, 9), (13, 12)]],
    "redo": [[(9, 3), (13, 7), (9, 11)], [(13, 7), (6, 7), (3, 9), (3, 12)]],
    "gear": [[(6, 2), (10, 2), (10.5, 4), (12.5, 4), (14, 7), (13, 8),
              (14, 9), (12.5, 12), (10.5, 12), (10, 14), (6, 14), (5.5, 12),
              (3.5, 12), (2, 9), (3, 8), (2, 7), (3.5, 4), (5.5, 4), (6, 2)]],
}


@lru_cache(maxsize=1)
def app_icon():
    return QIcon(str(Path(__file__).with_name("app_icon.ico")))


@lru_cache(maxsize=32)
def icon(name, color="#3076BD"):
    result = QIcon()
    for ratio in (1, 2, 3):
        for mode, stroke in ((QIcon.Mode.Normal, color), (QIcon.Mode.Disabled, "#8795A4")):
            pixels = QPixmap(16 * ratio, 16 * ratio)
            pixels.setDevicePixelRatio(ratio)
            pixels.fill(Qt.GlobalColor.transparent)
            painter = QPainter(pixels)
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(QPen(QColor(stroke), 1.3, Qt.PenStyle.SolidLine,
                                Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            for points in _PATHS[name]:
                painter.drawPolyline(QPolygonF([QPointF(*point) for point in points]))
            if name == "search":
                painter.drawEllipse(QPointF(6.75, 6.75), 4.5, 4.5)
            elif name == "person":
                painter.drawEllipse(QPointF(8, 5), 2.7, 2.7)
            elif name == "clock":
                painter.drawEllipse(QPointF(8, 8), 6, 6)
            elif name == "gear":
                painter.drawEllipse(QPointF(8, 8), 2, 2)
            painter.end()
            result.addPixmap(pixels, mode)
    return result
