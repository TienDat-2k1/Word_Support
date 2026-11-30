"""Hộp thoại chung để xem báo cáo dài."""
from PySide6.QtWidgets import QDialog, QDialogButtonBox, QPlainTextEdit, QVBoxLayout


def show_report(parent, title, text, confirm=False):
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.resize(720, 450)
    layout = QVBoxLayout(dialog)
    content = QPlainTextEdit(text)
    content.setReadOnly(True)
    layout.addWidget(content)
    choices = QDialogButtonBox.StandardButton
    box = QDialogButtonBox(choices.Ok | choices.Cancel if confirm else choices.Close)
    box.accepted.connect(dialog.accept)
    box.rejected.connect(dialog.reject)
    if confirm:
        box.button(choices.Ok).setText("Tiếp tục")
        box.button(choices.Cancel).setText("Hủy")
        box.button(choices.Cancel).setDefault(True)
    else:
        box.button(choices.Close).setText("Đóng")
    layout.addWidget(box)
    return dialog.exec() == QDialog.DialogCode.Accepted
