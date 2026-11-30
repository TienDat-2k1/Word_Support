"""Bảng màu chữ và nền cho các chế độ giao diện."""
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QPalette


Role = QPalette.ColorRole
_COLORS = {
    Qt.ColorScheme.Light: {
        Role.Window: "#f4f6f8", Role.WindowText: "#172433",
        Role.Base: "#ffffff", Role.AlternateBase: "#edf2f6", Role.Text: "#172433",
        Role.Button: "#f9fafb", Role.ButtonText: "#172433",
        Role.PlaceholderText: "#566575", Role.ToolTipBase: "#f4f6f8", Role.ToolTipText: "#172433",
        Role.Highlight: "#15578e", Role.HighlightedText: "#ffffff", Role.Accent: "#15578e",
        Role.Link: "#15578e", Role.LinkVisited: "#613d8e",
    },
    Qt.ColorScheme.Dark: {
        Role.Window: "#23262c", Role.WindowText: "#f1f3f5",
        Role.Base: "#191c21", Role.AlternateBase: "#272c34", Role.Text: "#f1f3f5",
        Role.Button: "#303740", Role.ButtonText: "#f1f3f5",
        Role.PlaceholderText: "#b8c2ce", Role.ToolTipBase: "#303740", Role.ToolTipText: "#f1f3f5",
        Role.Highlight: "#22588e", Role.HighlightedText: "#ffffff", Role.Accent: "#22588e",
        Role.Link: "#a0ccff", Role.LinkVisited: "#dbc0fc",
    },
}
_DISABLED_TEXT = {Qt.ColorScheme.Light: "#586574", Qt.ColorScheme.Dark: "#adb8c5"}


def apply_palette(app, scheme):
    app.styleHints().setColorScheme(scheme)
    if scheme == Qt.ColorScheme.Unknown:
        app.setPalette(QPalette())
        return
    palette = app.style().standardPalette()
    for role, color in _COLORS[scheme].items():
        palette.setColor(role, QColor(color))
    for role in (Role.WindowText, Role.Text, Role.ButtonText, Role.PlaceholderText):
        palette.setColor(QPalette.ColorGroup.Disabled, role, QColor(_DISABLED_TEXT[scheme]))
    app.setPalette(palette)


def _luminance(color):
    channels = (color.redF(), color.greenF(), color.blueF())
    linear = [(value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4) for value in channels]
    return sum(weight * channel for weight, channel in zip((0.2126, 0.7152, 0.0722), linear, strict=True))


def contrast_ratio(foreground, background):
    low, high = sorted((_luminance(foreground), _luminance(background)))
    return (high + 0.05) / (low + 0.05)


def widget_styles(palette):
    background = palette.color(Role.Window)
    candidates = ("#a1192d", "#ffb5c0")
    error_color = max(candidates, key=lambda color: contrast_ratio(QColor(color), background))
    if contrast_ratio(QColor(error_color), background) < 4.5:
        error_color = palette.color(Role.WindowText).name()
    return f"""
        QLabel[validationError="true"] {{ color: {error_color}; font-weight: 600; }}
        QLineEdit, QComboBox, QPushButton {{ min-height: 23px; }}
        QToolBar {{ spacing: 3px; padding: 4px; }}
        QToolButton[primaryAction="true"]:enabled {{
            background-color: palette(highlight);
            color: palette(highlighted-text);
            border-radius: 4px;
            padding: 5px 9px;
            font-weight: 600;
        }}
        QToolButton[primaryAction="true"]:enabled:hover,
        QToolButton[primaryAction="true"]:enabled:focus {{
            border: 1px solid palette(highlighted-text);
            padding: 4px 8px;
        }}
        QListView::item {{ padding: 3px; }}
    """
