"""Màu, QSS và trạng thái dùng chung cho giao diện Qt Widgets."""
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QPalette


Role = QPalette.ColorRole
_LIGHT = {
    "primary": "#175A9D", "pressed": "#0E3D6C", "hover": "#124C86",
    "background": "#F1F5F9", "surface": "#FFFFFF", "secondary": "#F8FAFC",
    "border": "#DCE3EB", "text": "#172033", "muted": "#566579",
    "disabled": "#586574", "success": "#15803D", "warning": "#D97706",
    "error": "#DC2626", "error_text": "#B91C1C", "selection": "#E0ECFA", "saved": "#DCFCE7",
    "waiting": "#FFF0DA", "waiting_text": "#87480C",
}
_DARK = {
    "primary": "#2565A6", "pressed": "#1C4979", "hover": "#286099",
    "background": "#191F29", "surface": "#232B37", "secondary": "#283342",
    "border": "#435266", "text": "#F1F5F9", "muted": "#B8C5D5",
    "disabled": "#ADB8C5", "success": "#86DEAA", "warning": "#FFBE80",
    "error": "#FFB5C0", "error_text": "#FFB5C0", "selection": "#334E6F", "saved": "#214536",
    "waiting": "#473523", "waiting_text": "#FFBE80",
}


def apply_palette(app, scheme):
    app.styleHints().setColorScheme(scheme)
    if scheme == Qt.ColorScheme.Unknown:
        app.setPalette(QPalette())
        return
    colors = _DARK if scheme == Qt.ColorScheme.Dark else _LIGHT
    palette = app.style().standardPalette()
    for role, key in {
        Role.Window: "background", Role.WindowText: "text",
        Role.Base: "surface", Role.AlternateBase: "secondary", Role.Text: "text",
        Role.Button: "secondary", Role.ButtonText: "text", Role.PlaceholderText: "muted",
        Role.ToolTipBase: "surface", Role.ToolTipText: "text", Role.Highlight: "selection",
        Role.HighlightedText: "text", Role.Accent: "primary", Role.Link: "primary",
    }.items():
        palette.setColor(role, QColor(colors[key]))
    if scheme == Qt.ColorScheme.Dark:
        palette.setColor(Role.Link, QColor("#A0CCFF"))
    palette.setColor(Role.LinkVisited, QColor("#DBC0FC" if scheme == Qt.ColorScheme.Dark else "#613D8E"))
    for role in (Role.WindowText, Role.Text, Role.ButtonText, Role.PlaceholderText):
        palette.setColor(QPalette.ColorGroup.Disabled, role, QColor(colors["disabled"]))
    app.setPalette(palette)


def _luminance(color):
    channels = (color.redF(), color.greenF(), color.blueF())
    linear = [value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4 for value in channels]
    return sum(weight * channel for weight, channel in zip((0.2126, 0.7152, 0.0722), linear, strict=True))


def contrast_ratio(foreground, background):
    low, high = sorted((_luminance(foreground), _luminance(background)))
    return (high + 0.05) / (low + 0.05)


def set_state(widget, property_name, value):
    if widget.property(property_name) != value:
        widget.setProperty(property_name, value)
        widget.style().unpolish(widget)
        widget.style().polish(widget)
        widget.update()


def widget_styles(palette):
    colors = _DARK if palette.color(Role.Window).lightness() < 128 else _LIGHT
    return """
    QMainWindow, QDialog { background: %(background)s; color: %(text)s; }
    QMainWindow::separator, QSplitter::handle { background: %(background)s; width: 6px; }
    QMainWindow::separator:hover, QSplitter::handle:hover { background: %(border)s; }
    QWidget[panel="true"], QDockWidget::title {
        background: %(surface)s; border: 1px solid %(border)s; border-radius: 8px;
    }
    QDockWidget { color: %(text)s; font-weight: 600; }
    QDockWidget::title { text-align: left; padding: 8px; }
    QMenuBar, QToolBar, QStatusBar { background: %(secondary)s; color: %(text)s; }
    QToolBar { border: none; border-bottom: 1px solid %(border)s; spacing: 4px; padding: 4px 8px; }
    QMenu { background: %(surface)s; color: %(text)s; border: 1px solid %(border)s; }
    QMenuBar::item:selected, QMenu::item:selected { background: %(selection)s; color: %(text)s; }
    QMenu::item:disabled { color: %(disabled)s; }
    QScrollArea, QWidget#fieldCanvas { background: %(surface)s; }
    QListView, QTreeView, QTableView, QPlainTextEdit, QTextEdit {
        background: %(surface)s; color: %(text)s; border: 1px solid %(border)s;
        border-radius: 6px; alternate-background-color: %(secondary)s;
        selection-background-color: %(selection)s; selection-color: %(text)s;
    }
    QListView::item { padding: 4px; }
    QTreeView#templateTree::item { padding: 2px 0; }
    QListView::item:hover, QTreeView::item:hover { background: %(secondary)s; }
    QListView::item:selected, QTreeView::item:selected { background: %(selection)s; color: %(text)s; }
    QListView#caseList { background: %(surface)s; border: none; }
    QListView#caseList::item { border: 1px solid %(border)s; border-radius: 6px; padding: 8px; }
    QListView#caseList::item:selected { border-color: %(primary)s; }
    QTreeView#casePeople::item { height: 28px; padding-left: 4px; }
    QTabWidget#caseTabs::pane { border: none; }
    QTabWidget#caseTabs QTabBar::tab {
        color: %(muted)s; padding: 8px 12px; border-bottom: 2px solid transparent; margin-bottom: 3px;
    }
    QTabWidget#caseTabs QTabBar::tab:selected { color: %(text)s; border-bottom-color: %(primary)s; }
    QTabWidget#caseTabs QTabBar::tab:hover { background: %(selection)s; }
    QHeaderView::section {
        background: %(secondary)s; color: %(muted)s; padding: 4px 6px;
        border: none; border-bottom: 1px solid %(border)s;
    }
    QLineEdit, QComboBox, QSpinBox, QDateEdit {
        background: %(surface)s; color: %(text)s; border: 1px solid %(border)s;
        border-radius: 5px; padding: 3px 6px; min-height: 18px;
        selection-background-color: %(selection)s; selection-color: %(text)s;
    }
    QLineEdit:hover, QComboBox:hover, QSpinBox:hover { border-color: %(muted)s; }
    QLineEdit[validationState="valid"], QPlainTextEdit[validationState="valid"] { border-color: %(success)s; }
    QLineEdit[validationState="error"], QPlainTextEdit[validationState="error"] { border-color: %(error)s; }
    QLineEdit:focus, QPlainTextEdit:focus, QComboBox:focus, QSpinBox:focus, QDateEdit:focus {
        border-color: %(primary)s;
    }
    QPushButton, QToolButton {
        background: %(secondary)s; color: %(text)s; border: 1px solid %(border)s;
        border-radius: 6px; padding: 3px 8px; min-height: 18px;
    }
    QToolBar QToolButton { background: transparent; border-color: transparent; }
    QToolButton[popupMode="2"] { padding-right: 16px; }
    QPushButton:hover, QToolButton:hover, QToolButton:checked {
        background: %(selection)s; border-color: %(border)s;
    }
    QPushButton:pressed, QToolButton:pressed { border-color: %(primary)s; }
    QPushButton:focus, QToolButton:focus { border-color: %(primary)s; }
    QPushButton[primaryAction="true"]:enabled, QToolButton[primaryAction="true"]:enabled {
        background: %(primary)s; color: white; font-weight: 600;
    }
    QPushButton[primaryAction="true"]:enabled:hover, QToolButton[primaryAction="true"]:enabled:hover {
        background: %(hover)s;
    }
    QPushButton[primaryAction="true"]:enabled:pressed, QToolButton[primaryAction="true"]:enabled:pressed {
        background: %(pressed)s;
    }
    QPushButton[primaryAction="true"]:enabled:focus, QToolButton[primaryAction="true"]:enabled:focus {
        border-color: white;
    }
    QPushButton:disabled, QToolButton:disabled, QLineEdit:disabled, QComboBox:disabled, QSpinBox:disabled {
        color: %(disabled)s; background: %(secondary)s;
    }
    QLabel[sectionHeading="true"] { color: %(text)s; font-weight: 600; }
    QWidget[formGroup="true"] { background: %(surface)s; border: 1px solid %(border)s; border-radius: 5px; }
    QWidget[formGroupHeader="true"] { background: %(selection)s; border-radius: 3px; }
    QWidget[formFieldSelected="true"] { border: 1px solid %(primary)s; border-radius: 3px; }
    QLabel[muted="true"], QStatusBar { color: %(muted)s; }
    QLabel[draftBadge="true"] {
        background: %(secondary)s; color: %(muted)s; font-weight: 600; border-radius: 8px; padding: 2px 8px;
    }
    QLabel[draftBadge="true"][saved="true"] { background: %(saved)s; color: %(success)s; }
    QLabel[caseWaiting="true"] { background: %(waiting)s; color: %(waiting_text)s; }
    QLabel[validationError="true"], QLabel[requiredMark="true"] { color: %(error_text)s; }
    QProgressBar#fieldProgress {
        background: %(border)s; border: none; border-radius: 4px; min-height: 7px; max-height: 7px;
    }
    QProgressBar#fieldProgress::chunk { background: %(primary)s; border-radius: 4px; }
    """ % colors
