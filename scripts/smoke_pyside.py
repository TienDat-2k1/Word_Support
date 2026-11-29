"""Kiểm tra bản PySide6 bằng hồ sơ và biểu mẫu tổng hợp."""
import json
import os
import statistics
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
from time import perf_counter
from unittest.mock import patch

from docx import Document
from openpyxl import load_workbook
from PySide6.QtCore import QPoint, QSettings, Qt, QTimer
from PySide6.QtGui import QDesktopServices, QPalette
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog, QInputDialog, QMessageBox, QPushButton, QStyle, QStyleOptionViewItem, QTreeWidget


def _measure_filter(window, app):
    test = [{"name": f"Đặng Nguyễn {number:05d}"} for number in range(10000)]
    window.names.refresh(test)
    timings = []
    for number in range(30):
        start = perf_counter()
        window.search.setText(f"dang nguyen 0{number:02d}")
        app.processEvents()
        timings.append((perf_counter() - start) * 1000)
    assert window.filtered.rowCount() == 100
    window.search.clear()
    window._update_record_list()
    timings.sort()
    return statistics.median(timings), timings[28]


def _check_cancel(window, app):
    from src.services.task_service import TaskCancelled
    from src.ui_pyside.progress import ProgressDialog

    release = Event()
    pressed = []

    def work(*, task):
        assert release.wait(5)
        task.checkpoint()

    def cancel():
        dialog = app.activeModalWidget()
        if isinstance(dialog, ProgressDialog):
            pressed.append(True)
            dialog.stop.click()
        release.set()

    QTimer.singleShot(50, cancel)
    try:
        window._run_task("Thử hủy kiểm tra", work)
    except TaskCancelled:
        assert pressed
    else:
        raise AssertionError("Yêu cầu hủy phải kết thúc tác vụ chuẩn bị.")


def _check_import(window, work):
    from src.services.import_service import build_records, norm, read_table
    from src.ui_pyside import import_dialog

    path = work / "hồ sơ.csv"
    path.write_text("Tên hồ sơ,Họ và tên,Mã bên ngoài\nHồ sơ Châu,Châu,00003\nHồ sơ Dũng,Dũng,00004\n",
                    encoding="utf-8-sig")

    def map_columns(dialog):
        combo = dialog.controls[2]
        combo.setCurrentIndex(combo.findData("Mã riêng"))
        dialog.accept()
        return dialog.result()

    def confirm_first(dialog):
        index = dialog.model.index(1, 0)
        assert dialog.model.setData(index, Qt.CheckState.Unchecked, Qt.ItemDataRole.CheckStateRole)
        dialog.accept()
        return dialog.result()

    with (
        patch.object(QFileDialog, "getOpenFileName", return_value=(str(path), "")),
        patch.object(import_dialog.MappingDialog, "exec", map_columns),
        patch.object(import_dialog.ImportDialog, "exec", confirm_first),
        patch.object(import_dialog, "show_report") as report,
    ):
        import_dialog.import_records(window)
        report.assert_called_once()
    assert window.store.records[-1]["values"] == {"Họ và tên": "Châu", "Mã riêng": "00003"}
    assert window.store.aliases[norm("Mã bên ngoài")] == "Mã riêng"
    assert "Hồ sơ Dũng" not in window.store.names()
    assert list(work.glob("data.json.before-import*.bak"))
    before = window.store.path.read_bytes()
    with (
        patch.object(QFileDialog, "getOpenFileName", return_value=(str(path), "")),
        patch.object(import_dialog.ImportDialog, "exec", return_value=0),
    ):
        import_dialog.import_records(window)
    assert window.store.path.read_bytes() == before

    sample = work / "mẫu.xlsx"
    with (
        patch.object(QFileDialog, "getSaveFileName", return_value=(str(sample), "")),
        patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No),
    ):
        import_dialog.make_sample(window)
    with sample.open("rb") as stream:
        workbook = load_workbook(stream, read_only=True)
        try:
            headers = next(workbook.active.values)
            assert "Tên hồ sơ" in headers and "Họ và tên" in headers
        finally:
            workbook.close()

    workbook = load_workbook(sample)
    try:
        workbook.active.append(["Hồ sơ Excel", "Tên từ Excel", "00005"])
        workbook.save(sample)
    finally:
        workbook.close()
    result = build_records(read_table(sample), window.known_fields())
    assert result.records[0]["name"] == "Hồ sơ Excel"
    assert result.records[0]["values"]["Mã riêng"] == "00005"
    result.scope_notice = "Chỉ đọc phần đầu của bảng"
    preview = import_dialog.ImportDialog(window, result, window.store.names(), window.store.revision, sample.name)
    preview.accept()
    assert preview.batch is None
    preview.scope.setChecked(True)
    preview.accept()
    assert preview.batch is not None



def _check_templates(window, work, templates, doc):
    from src.ui_pyside import templates as actions

    extra = work / "Bổ sung.docx"
    doc.save(str(extra))
    with (
        patch.object(QFileDialog, "getOpenFileNames", return_value=([str(extra)], "")),
        patch.object(QInputDialog, "getItem", return_value=("Nhóm thử", True)),
    ):
        window.add_template()
        target = templates / "Nhóm thử" / extra.name
        assert target.read_bytes() == extra.read_bytes()
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No) as ask:
            window.add_template()
        ask.assert_called_once()
        assert list(target.parent.iterdir()) == [target]
    with patch.object(QInputDialog, "getItem", return_value=("Nhóm mới", True)):
        actions.move_template(window, "Nhóm thử/Bổ sung.docx")
    assert not target.exists()
    assert (templates / "Nhóm mới" / extra.name).is_file()
    assert set(window.selected_templates()) == {"Mẫu.docx", "Nhóm mới/Bổ sung.docx"}


def _check_template_double_click(window):
    from src.ui_pyside import templates as actions

    tree = window.templates
    item = window.template_items["Mẫu.docx"]
    index = tree.indexFromItem(item)
    option = QStyleOptionViewItem()
    tree.initViewItemOption(option)
    tree.itemDelegateForIndex(index).initStyleOption(option, index)
    option.rect = tree.visualRect(index)
    checkbox = tree.style().subElementRect(QStyle.SubElement.SE_ItemViewItemCheckIndicator, option, tree)
    label = tree.style().subElementRect(QStyle.SubElement.SE_ItemViewItemText, option, tree)
    expected = item.checkState(0)
    with patch.object(actions, "open_template") as opened:
        QTest.mouseClick(tree.viewport(), Qt.MouseButton.LeftButton, pos=checkbox.center())
        assert item.checkState(0) != expected
        QTest.mouseDClick(tree.viewport(), Qt.MouseButton.LeftButton, pos=checkbox.center())
        opened.assert_not_called()
        QTest.mouseDClick(tree.viewport(), Qt.MouseButton.LeftButton, pos=label.center())
        opened.assert_called_once_with(window, "Mẫu.docx")
    item.setCheckState(0, expected)


def _check_long_template_name(window, app, templates, doc):
    group = templates / "Nhóm tên dài"
    group.mkdir()
    filename = "Mẫu biên bản có tên dài " + "KhongCoKhoangTrang" * 5 + " phiên bản cuối.docx"
    path = group / filename
    doc.save(path)
    window.refresh_templates()
    tree = window.templates
    short = window.template_items["Mẫu.docx"]
    name = window.template_items[f"{group.name}/{filename}"]
    assert name.text(0) == filename
    assert name.toolTip(0) == f"{group.name}/{filename}"
    dock = window.template_dock
    dock.setFloating(True)
    dock.resize(450, 500)
    app.processEvents()
    wide = tree.visualItemRect(name).height()
    wide_column = tree.columnWidth(0)
    dock.resize(245, 500)
    app.processEvents()
    tree.scrollToItem(name, tree.ScrollHint.PositionAtBottom)
    rect = tree.visualItemRect(name)
    short_height = tree.visualItemRect(short).height()
    assert rect.height() > wide > short_height, (wide_column, tree.columnWidth(0), wide, rect.height(), short_height)
    QTest.mouseClick(tree.viewport(), Qt.MouseButton.LeftButton,
                     pos=QPoint(rect.left() + 70, rect.bottom() - 3))
    assert window._current_template() == f"{group.name}/{filename}"
    def confirm(*args):
        assert args[-1] == QMessageBox.StandardButton.No
        assert filename in args[2]
        return QMessageBox.StandardButton.Yes

    assert window.delete_template_button.isEnabled()
    with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No):
        window.delete_template_button.click()
    assert path.is_file()
    window.template_search.setText("khong trung voi ten mau")
    assert not window.delete_template_button.isEnabled()
    window.template_search.clear()
    tree.setCurrentItem(name)
    with patch.object(QMessageBox, "question", side_effect=confirm):
        window.delete_template_button.click()
    assert not path.exists()
    assert f"{group.name}/{filename}" not in window.template_items
    dock.setFloating(False)
    window.refresh_templates()


def _check_backup(window, work):
    from src.services.backup_service import BACKUP_EXTENSION, preview_backup
    from src.ui_pyside import backup_dialog

    archive = work / ("Bản sao" + BACKUP_EXTENSION)
    with (
        patch.object(QFileDialog, "getSaveFileName", return_value=(str(archive), "")),
        patch.object(QMessageBox, "information") as info,
    ):
        backup_dialog.save_backup(window)
        info.assert_called_once()
    preview = preview_backup(archive)
    assert (preview.records, preview.templates, preview.selections) == (3, 2, 2)
    original = window.store.path.read_bytes()
    with (
        patch.object(QFileDialog, "getOpenFileName", return_value=(str(archive), "")),
        patch.object(QFileDialog, "getExistingDirectory", return_value=str(work)),
        patch.object(QInputDialog, "getText", return_value=("Phục hồi", True)),
        patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes),
        patch.object(QMessageBox, "information") as info,
    ):
        backup_dialog.restore_from_backup(window)
        info.assert_called_once()
    restored = work / "Phục hồi"
    assert (restored / "data.json").read_bytes() == original
    assert (restored / "Templates" / "Nhóm mới" / "Bổ sung.docx").is_file()
    assert window.store.path.read_bytes() == original


def _check_export_results(window, app, output, exported):
    from src.services.export_service import ExportResult

    rows = [ExportResult("Mẫu nguồn.docx", path=exported),
            ExportResult("Có lỗi.docx", error="Lỗi trong mẫu"),
            ExportResult("Chưa xuất.docx", stopped=True)]
    for label, expected in (("Thử lại mẫu lỗi đã chọn", "Có lỗi.docx"),
                            ("Tiếp tục mẫu chưa xuất", "Chưa xuất.docx")):
        def click():
            dialog = app.activeModalWidget()
            for button in dialog.findChildren(QPushButton):
                if button.text() == label and button.isEnabled():
                    button.click()
                    return
            dialog.reject()

        QTimer.singleShot(0, click)
        assert window._show_export_results(rows, str(output)) == [expected]


    observed = []

    def open_exported():
        dialog = app.activeModalWidget()
        tree = dialog.findChild(QTreeWidget)
        button = next(button for button in dialog.findChildren(QPushButton)
                      if button.text() == "Mở tệp đã xuất")
        observed.append(button.isEnabled())
        tree.setCurrentItem(tree.topLevelItem(0))
        observed.append(button.isEnabled())
        button.click()
        dialog.reject()

    with patch.object(QDesktopServices, "openUrl", return_value=True) as opened:
        QTimer.singleShot(0, open_exported)
        window._show_export_results(rows, str(output))
        opened.assert_called_once()
        assert Path(opened.call_args.args[0].toLocalFile()) == Path(exported)
    assert observed == [False, True]


def _check_theme(window, app, settings_file):
    menu = next(action.menu() for action in window.menuBar().actions() if action.text() == "Giao diện")
    system, light, dark = menu.actions()
    background = QPalette.ColorRole.Window
    assert dark.isChecked()
    assert app.palette().color(background).lightness() < 128
    light.trigger()
    assert light.isChecked() and not dark.isChecked()
    assert app.palette().color(background).lightness() >= 128
    dark.trigger()
    window.settings.sync()
    assert QSettings(str(settings_file), QSettings.Format.IniFormat).value("appearance/theme") == "dark"
    system.trigger()
    assert system.isChecked()
    assert window.settings.value("appearance/theme") == "system"


def main():
    with TemporaryDirectory(prefix="word-support-qt-") as directory:
        work = Path(directory)
        templates = work / "Templates"
        templates.mkdir()
        output = work / "output"
        output.mkdir()
        data = {"records": [
            {"name": "Hồ sơ Ánh", "values": {"Họ và tên": "Ánh", "Mã riêng": "00001"}},
            {"name": "Hồ sơ Bình", "values": {"Họ và tên": "Bình"}},
        ]}
        legacy = work / "du_lieu.json"
        original = json.dumps(data, ensure_ascii=False).encode("utf-8")
        legacy.write_bytes(original)
        doc = Document()
        doc.add_paragraph("Họ và tên {{Họ và tên}}")
        doc.add_paragraph("Mã {{Mã riêng}}")
        doc.save(str(templates / "Mẫu.docx"))
        with patch.dict(os.environ, WORD_SUPPORT_HOME=str(work)):
            from src.services.storage_service import Store
            from src.ui_pyside.window import MainWindow

            app = QApplication([])
            settings_file = work / "appearance.ini"
            settings = QSettings(str(settings_file), QSettings.Format.IniFormat)
            settings.setValue("appearance/theme", "dark")
            settings.sync()
            window = MainWindow(settings=settings)
            assert window.store.path == work / "data.json"
            window.show()
            window.refresh_templates()
            try:
                window.search.setText("ho so anh")
                assert window.filtered.rowCount() == 1
                window.search.returnPressed.emit()
                assert window.name.text() == "Hồ sơ Ánh"
                window.template_items["Mẫu.docx"].setCheckState(0, Qt.CheckState.Checked)
                window.edits["Họ và tên"].setText("Nguyễn Ánh")
                window.search.setText("binh")
                with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Cancel):
                    window.search.returnPressed.emit()
                assert window.name.text() == "Hồ sơ Ánh"
                assert window.edits["Họ và tên"].text() == "Nguyễn Ánh"
                assert window.save_record()
                assert legacy.read_bytes() == original
                reopened = Store()
                assert reopened.records[0]["values"] == {"Họ và tên": "Nguyễn Ánh", "Mã riêng": "00001"}

                existing = output / "Mẫu - Hồ sơ Ánh.docx"
                existing.write_bytes(b"existing output")
                with (
                    patch.object(QFileDialog, "getExistingDirectory", return_value=str(output)),
                    patch.object(window, "_show_export_results", return_value=[]) as result,
                ):
                    window.export()
                rows = result.call_args.args[0]
                assert len(rows) == 1 and not rows[0].error, rows
                assert Document(rows[0].path).paragraphs[0].text == "Họ và tên Nguyễn Ánh"
                assert existing.read_bytes() == b"existing output"

                _check_theme(window, app, settings_file)
                _check_export_results(window, app, output, rows[0].path)
                _check_import(window, work)
                _check_templates(window, work, templates, doc)
                _check_template_double_click(window)
                _check_long_template_name(window, app, templates, doc)
                _check_backup(window, work)
                assert window.template_dock.isVisible() and window.name.isVisible()
                assert window.name.width() >= 90
                assert window.name.mapTo(window, window.name.rect().bottomRight()).x() < window.width()
                _check_cancel(window, app)
                median, p95 = _measure_filter(window, app)
                assert window.close()
                assert set(Store().ticked) == {"Mẫu.docx", "Nhóm mới/Bổ sung.docx"}
            finally:
                window.executor.shutdown(wait=True)
            from main import main as launch

            with (
                patch.object(sys, "argv", ["main.py", "--workspace", str(work / "Phục hồi")]),
                patch("src.ui_pyside.window.run_gui", return_value=0) as gui,
            ):
                assert launch() == 0
                gui.assert_called_once()
                assert os.environ["WORD_SUPPORT_HOME"] == str(work / "Phục hồi")
        print(f"OK PySide6: mở dữ liệu cũ, tìm, giữ bản nháp, nhập CSV, tạo Excel mẫu, quản lý biểu mẫu, "
              f"sao lưu, khôi phục, hủy chuẩn bị và xuất Word. "
              f"Lọc 10.000 tên: trung vị {median:.1f} ms, p95 {p95:.1f} ms.")


if __name__ == "__main__":
    main()
