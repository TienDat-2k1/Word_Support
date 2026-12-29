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
from openpyxl import Workbook, load_workbook
from PySide6.QtCore import QPoint, QSettings, Qt, QTimer
from PySide6.QtGui import QAction, QColor, QDesktopServices, QFont, QFontDatabase, QPalette
from PySide6.QtTest import QTest
from PySide6.QtWidgets import (
    QApplication, QCompleter, QDialog, QFileDialog, QInputDialog, QLabel, QMessageBox, QPlainTextEdit,
    QPushButton, QStyle, QStyleOptionViewItem, QTreeWidget,
)


def _measure_filter(window, app):
    test = [{"name": f"Đặng Nguyễn {number:05d}"} for number in range(10000)]
    window.names.refresh(test)
    timings = []
    for number in range(30):
        start = perf_counter()
        window.search.setText(f"dang nguyen 0{number:02d}")
        app.processEvents()
        timings.append((perf_counter() - start) * 1000)
    assert window.names.rowCount() == 100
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
            assert dialog.bar.maximumHeight() > window.field_progress.maximumHeight()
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


def _check_configuration_menu(window):
    menu_actions = {action.text(): action.menu().actions() for action in window.menuBar().actions()}
    designer_labels = {"Cấu hình trường nhập…", "Thiết kế trường nhập của mẫu…",
                       "Thiết kế giao diện nhập liệu…"}
    matches = [(menu, action) for menu, actions in menu_actions.items()
               for action in actions if action.text() in designer_labels]
    (menu, designer), = matches
    assert menu == "Hồ sơ" and designer.text() == "Cấu hình trường nhập…"
    assert not any("Chuyển đổi cú pháp placeholder" in action.text() for action in menu_actions["Biểu mẫu"])
    with patch("src.ui_pyside.form_designer.FormDesigner") as dialog:
        designer.trigger()
        dialog.assert_called_once_with(window, "", None)
        dialog.return_value.exec.assert_called_once_with()


def _check_doc_conversion_progress(window, app, work, doc):
    from src.services.template_import_service import add_template_batch
    from src.ui_pyside.progress import ProgressDialog

    source = work / "Mẫu cũ.doc"
    source.write_bytes(b"Synthetic DOC")
    folder = work / "doc-stage"
    folder.mkdir()
    converted = folder / "Mẫu cũ.docx"
    doc.save(converted)
    release = Event()
    observed = []

    def convert(path):
        assert path == source and release.wait(5)
        return str(converted)

    def inspect_progress():
        dialog = app.activeModalWidget()
        if isinstance(dialog, ProgressDialog) and "Đang chuyển DOC sang DOCX" in dialog.message.text():
            observed.append((dialog.bar.minimum(), dialog.bar.maximum(), source.name in dialog.message.text()))
            release.set()
        elif not release.is_set():
            QTimer.singleShot(20, inspect_progress)

    QTimer.singleShot(25, inspect_progress)
    with patch("src.services.template_import_service.convert_doc_to_docx", side_effect=convert):
        result = window._run_task("Đang thêm biểu mẫu Word…", add_template_batch,
                                  [(source, converted.name, False)], stop_after_file=True)
    release.set()
    assert observed == [(0, 0, True)]
    assert result.added == [converted.name] and not result.errors
    assert not folder.exists()
    (work / "Templates" / converted.name).unlink()

    group = work / "Templates" / "Đồng bộ DOC"
    group.mkdir()
    pending = group / "Cần chuyển.doc"
    pending.write_bytes(b"Synthetic DOC")
    window.refresh_templates()
    assert window.legacy_template_count.text() == "Word 97–2003 chờ chuẩn hóa: 1"
    window.statusBar().showMessage("Danh mục đã đồng bộ.")
    assert window.legacy_template_count.isVisible()
    staged_dir = work / "doc-sync-stage"
    staged_dir.mkdir()
    staged = staged_dir / "Cần chuyển.docx"
    doc.save(staged)
    menu = next(action.menu() for action in window.menuBar().actions() if action.text() == "Biểu mẫu")
    action = next(action for action in menu.actions() if action.text() == "Đồng bộ sang Docx")
    with patch("src.services.template_import_service.convert_doc_to_docx", return_value=str(staged)) as engine:
        action.trigger()
    engine.assert_called_once_with(pending)
    assert pending.read_bytes() == b"Synthetic DOC"
    assert "Đồng bộ DOC/Cần chuyển.docx" in window.template_items
    assert window.legacy_template_count.text() == "Word 97–2003 chờ chuẩn hóa: 0"
    pending.unlink()
    pending.with_suffix(".docx").unlink()
    group.rmdir()
    window.refresh_templates()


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
    preview = import_dialog.ImportDialog(window, result, window.store.records, window.store.revision, sample.name)
    preview.accept()
    assert preview.batch is None
    preview.scope.setChecked(True)
    preview.accept()
    assert preview.batch is not None



def _check_xlsx_update(window, work):
    from src.ui_pyside import xlsx_dialog

    source, output = work / "Bảng đích.xlsx", work / "Bảng đã cập nhật.xlsx"
    workbook = Workbook()
    sheet = workbook.create_sheet("Danh sách")
    sheet.append(["Danh sách kiểm thử"])
    sheet.append(["Ho va ten", "Mã hồ sơ", "Tên hồ sơ", "Công thức"])
    sheet.append(["Người khác", "00002", "Hồ sơ khác", "=2+3"])
    sheet.append(["Tên cũ", "00001", "Hồ sơ Ánh", "=1+1"])
    workbook.save(source)
    workbook.close()
    assert window.store.records[window.record_index]["name"] == "Hồ sơ Ánh"
    assert "xlsx_source" not in window.store.records[window.record_index]

    def configure(dialog):
        dialog._browse()
        dialog.sheet.setCurrentText("Danh sách")
        dialog.header.setValue(2)
        assert dialog.mapping in ({1: "Họ và tên", 3: ""}, {1: "Họ và tên", 2: "Mã riêng", 3: ""})
        combo = dialog.columns[2]
        combo.setCurrentIndex(combo.findData("Mã riêng"))
        assert dialog.continue_button.isEnabled()
        dialog.continue_button.click()
        return dialog.result()

    def approve(dialog):
        changes = dialog.findChild(xlsx_dialog.QTableView).model().changes
        assert [(change.address, change.after) for change in changes] == [("A4", "Nguyễn Ánh")]
        assert dialog.findChild(QLabel).text().endswith("Cập nhật dòng 4 · 1 ô")
        copy = next(button for button in dialog.findChildren(QPushButton) if button.text() == "Xuất bản sao…")
        copy.click()
        return dialog.result()

    before = source.read_bytes()
    with (
        patch.object(QFileDialog, "getOpenFileName", return_value=(str(source), "")),
        patch.object(QFileDialog, "getSaveFileName", return_value=(str(output), "")),
        patch.object(xlsx_dialog.XlsxTargetDialog, "exec", configure),
        patch.object(xlsx_dialog.XlsxPreview, "exec", approve),
        patch.object(QInputDialog, "getItem", side_effect=AssertionError("Mã hồ sơ khớp duy nhất")),
        patch.object(QMessageBox, "information") as result,
    ):
        action = next(item for item in window.findChildren(QAction) if item.text() == "Xuất cập nhật Excel…")
        action.trigger()
        result.assert_called_once()
    assert source.read_bytes() == before
    workbook = load_workbook(output)
    try:
        assert [cell.value for cell in workbook["Danh sách"][4]] == ["Nguyễn Ánh", "00001", "Hồ sơ Ánh", "=1+1"]
    finally:
        workbook.close()
    reopened = xlsx_dialog.XlsxTargetDialog(window, window.store.records[window.record_index])
    reopened.load(source, "Danh sách", 2)
    assert reopened.mapping == {1: "Họ và tên", 2: "Mã riêng", 3: ""}
    reopened.load(output, "Danh sách", 2)
    assert reopened.mapping == {1: "Họ và tên", 2: "Mã riêng", 3: ""}
    reopened.deleteLater()

    def update_original(dialog):
        button = next(button for button in dialog.findChildren(QPushButton)
                      if button.text() == "Cập nhật tệp gốc")
        assert button.isDefault()
        button.click()
        return dialog.result()

    with (
        patch.object(QFileDialog, "getOpenFileName", return_value=(str(source), "")),
        patch.object(QFileDialog, "getSaveFileName") as choose_output,
        patch.object(xlsx_dialog.XlsxTargetDialog, "exec", configure),
        patch.object(xlsx_dialog.XlsxPreview, "exec", update_original),
        patch.object(QMessageBox, "question") as confirm,
        patch.object(QMessageBox, "information") as result,
    ):
        action.trigger()
        result.assert_called_once()
        choose_output.assert_not_called()
        confirm.assert_not_called()
    assert source.read_bytes() != before
    assert not list(work.glob("*.truoc-khi-cap-nhat.xlsx"))
    if os.name == "nt":
        assert not list(work.glob("*.xlsx.lock"))


def _check_xlsx_all(window, work):
    from src.services.import_service import read_table

    filename = work / "Tất cả hồ sơ.xlsx"
    stored_rows = list(window.store.records)
    before = window.store.path.read_bytes()
    search = window.search.text()
    window.search.setText("Không có hồ sơ khớp bộ lọc này")
    menu = next(action.menu() for action in window.menuBar().actions() if action.text() == "Hồ sơ")
    actions = menu.actions()
    action = next(action for action in actions if action.text() == "Xuất toàn bộ hồ sơ ra Excel…")
    assert actions[actions.index(action) - 1].text() == "Xuất cập nhật Excel…"
    try:
        with (
            patch.object(QFileDialog, "getSaveFileName", return_value=(str(filename), "")),
            patch("src.ui_pyside.messages.show_report") as result,
        ):
            action.trigger()
        _, title, message = result.call_args.args
        assert title == "Đã xuất toàn bộ hồ sơ" and f"{len(stored_rows)} hồ sơ" in message
        table = read_table(filename)
        assert [row[1] for row in table.rows] == [record["name"] for record in stored_rows]
        assert window.store.path.read_bytes() == before
    finally:
        window.search.setText(search)


def _check_templates(window, work, templates, doc):
    from src.ui_pyside import templates as actions

    execute = QMessageBox.exec

    def select_direct(dialog):
        QTimer.singleShot(0, dialog.defaultButton().click)
        return execute(dialog)

    extra = work / "Bổ sung.docx"
    doc.save(str(extra))
    with (
        patch.object(QMessageBox, "exec", select_direct),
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
    source_name = "Nhóm thử/Bổ sung.docx"
    window.store.save_required_fields({source_name: ["Mã riêng"]})
    with (
        patch.object(QInputDialog, "getItem", return_value=("Nhóm mới", True)),
        patch.object(window.store, "save", side_effect=OSError("Không ghi được")),
        patch.object(QMessageBox, "warning") as warning,
    ):
        actions.move_template(window, source_name)
        warning.assert_called_once()
    assert target.is_file()
    assert window.store.template_required_fields == {source_name: ["Mã riêng"]}
    with patch.object(QInputDialog, "getItem", return_value=("Nhóm mới", True)):
        actions.move_template(window, source_name)
    assert window.store.template_required_fields == {"Nhóm mới/Bổ sung.docx": ["Mã riêng"]}
    assert not target.exists()
    assert (templates / "Nhóm mới" / extra.name).is_file()
    assert set(window.selected_templates()) == {"Mẫu.docx", "Nhóm mới/Bổ sung.docx"}
    with patch.object(QInputDialog, "getText", return_value=("Tên mới", True)):
        actions.rename_template(window, "Nhóm mới/Bổ sung.docx")
    assert (templates / "Nhóm mới" / "Tên mới.docx").read_bytes() == extra.read_bytes()
    assert window.store.template_required_fields == {"Nhóm mới/Tên mới.docx": ["Mã riêng"]}
    with patch.object(QInputDialog, "getText", return_value=("Bổ sung", True)):
        actions.rename_template(window, "Nhóm mới/Tên mới.docx")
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


def _check_template_status(item, status, color):
    assert not item.text(1)
    assert item.data(1, Qt.ItemDataRole.UserRole) == color
    assert item.data(1, Qt.ItemDataRole.AccessibleTextRole) == status
    assert item.toolTip(1).splitlines()[0] == status


def _check_nested_template_validation(window, app, templates, doc, output):
    from src.ui_pyside.export_dialog import BatchPreflightDialog
    from src.services.task_service import TaskCancelled
    from src.services.template_service import validate_templates
    from src.ui_pyside import templates as actions

    selected = window.selected_templates()
    root = "Mẫu thử đa cấp"
    branch = "/".join([root, *(f"Cấp {n}" for n in range(2, 11))])
    deep = f"{branch}/Trùng tên.docx"
    bad = f"{root}/Trùng tên.docx"
    empty = f"{root}/Trống"
    (templates / empty).mkdir(parents=True)
    (templates / branch).mkdir(parents=True)
    doc.save(templates / deep)
    broken = Document()
    broken.add_paragraph("Mốc: <<thời gian>")
    broken.save(templates / bad)
    with patch("src.ui_pyside.window.validate_templates", side_effect=TaskCancelled):
        window.refresh_templates()
    _check_template_status(window.template_items[bad], "Chưa kiểm tra", "pending")
    assert window.template_groups[empty].childCount() == 0
    assert window._validate_templates([bad, deep])

    group = window.template_groups[root]
    bad_item, deep_item = window.template_items[bad], window.template_items[deep]
    assert deep_item.parent() == window.template_groups[branch]
    states = Qt.CheckState
    group.setCheckState(0, states.Checked)
    assert deep_item.checkState(0) == bad_item.checkState(0) == states.Checked
    deep_item.setCheckState(0, states.Unchecked)
    assert group.checkState(0) == states.PartiallyChecked
    group.setCheckState(0, states.Unchecked)
    assert deep_item.checkState(0) == bad_item.checkState(0) == states.Unchecked

    tree = window.templates
    window.template_filter.setCurrentIndex(window.template_filter.findData("errors"))
    assert not bad_item.isHidden() and deep_item.isHidden()
    _check_template_status(bad_item, "Có lỗi · 1", "error")
    index = tree.indexFromItem(bad_item, 1)
    tree.scrollTo(index)
    app.processEvents()
    opened_dialogs = []

    def inspect_details(dialog):
        opened_dialogs.append(dialog)
        assert bad in dialog.message and "<<thời gian>" in dialog.message and "Mốc:" in dialog.message
        assert "Nội dung, đoạn 1" in dialog.message and "<<thời gian>>" in dialog.message
        buttons = {button.text(): button for button in dialog.findChildren(QPushButton)}
        buttons["Sao chép"].click()
        assert app.clipboard().text() == dialog.message
        with patch.object(actions, "open_template") as opened, patch.object(actions, "open_template_folder") as folder:
            buttons["Mở bằng Word"].click()
            buttons["Mở thư mục chứa mẫu"].click()
        opened.assert_called_once_with(window, bad, word=True)
        folder.assert_called_once_with(window, bad)

    with patch.object(actions.TemplateDetailsDialog, "exec", inspect_details):
        QTest.mouseClick(tree.viewport(), Qt.MouseButton.LeftButton, pos=tree.visualRect(index).center())
        assert len(opened_dialogs) == 1
        assert bad_item.checkState(0) == states.Unchecked
        QTest.keyClick(tree, Qt.Key.Key_Return)
        assert len(opened_dialogs) == 2

    window.template_filter.setCurrentIndex(0)
    window.refresh_templates([bad, deep])
    output = output / "Bỏ qua mẫu lỗi"
    output.mkdir()

    def cancel_preflight(dialog):
        assert dialog._status(bad) == "Mẫu có lỗi"
        assert bad not in dialog.ready()
        return QDialog.DialogCode.Rejected

    with (
        patch.object(BatchPreflightDialog, "exec", cancel_preflight),
        patch.object(QFileDialog, "getExistingDirectory") as choose,
    ):
        window.export()
    choose.assert_not_called()
    with (
        patch.object(window, "save_record", return_value=False),
        patch.object(QFileDialog, "getExistingDirectory", return_value=str(output)),
        patch.object(window, "_show_export_results", return_value=[]) as summary,
    ):
        window.export()
    skipped, exported = summary.call_args.args[0]
    assert skipped.name == bad and skipped.error.startswith("Đã bỏ qua")
    assert exported.name == deep and exported.path and len(list(output.glob("*.docx"))) == 1

    doc.save(templates / bad)

    def recheck_details(dialog):
        assert "Cú pháp hợp lệ · 2 trường" in dialog.message
        dialog.recheck()
        assert "Cú pháp hợp lệ · 2 trường" in dialog.message

    with (
        patch.object(actions.TemplateDetailsDialog, "exec", recheck_details),
        patch("src.ui_pyside.window.validate_templates", wraps=validate_templates) as validate,
    ):
        window._inspect_template_status(bad)
    assert validate.call_count == 2
    assert all(call.args[0] == [bad] for call in validate.call_args_list)
    _check_template_status(window.template_items[bad], "Hợp lệ · 2 trường", "valid")
    (templates / deep).unlink()
    (templates / bad).unlink()
    window.refresh_templates(selected)


def _check_long_template_name(window, app, templates, doc):
    group = templates / "Nhóm tên dài"
    group.mkdir()
    filename = "Mẫu biên bản có tên dài " + "KhongCoKhoangTrang" * 5 + " phiên bản cuối.docx"
    path = group / filename
    doc.save(path)
    window.refresh_templates()
    tree = window.templates
    long_path = f"{group.name}/{filename}"
    grouped_path = "Nhóm mới/Bổ sung.docx"
    selected = window.selected_templates()
    assert all(window.template_items[key].parent().isExpanded() for key in (long_path, grouped_path))
    window.collapse_template_groups.click()
    assert all(not window.template_items[key].parent().isExpanded() for key in (long_path, grouped_path))
    assert not tree.visualItemRect(window.template_items["Mẫu.docx"]).isEmpty()
    assert window.selected_templates() == selected
    window.template_search.setText("nhom ten dai")
    assert window.template_items[long_path].parent().isExpanded()
    window.collapse_template_groups.click()
    window.template_filter.setCurrentIndex(window.template_filter.findData("selected"))
    window.template_filter.setCurrentIndex(window.template_filter.findData("all"))
    window.refresh_templates()
    assert all(not window.template_items[key].parent().isExpanded() for key in (long_path, grouped_path))
    assert window.selected_templates() == selected
    window.template_search.clear()
    tree.expandAll()
    short = window.template_items["Mẫu.docx"]
    name = window.template_items[long_path]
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
    assert rect.height() == wide > short_height
    assert tree.columnWidth(0) < wide_column and tree.columnWidth(1) == 32
    assert tree.textElideMode() == Qt.TextElideMode.ElideRight
    visible = tree.visualRect(tree.indexFromItem(name)).intersected(tree.viewport().rect())
    assert not visible.isEmpty()
    QTest.mouseClick(tree.viewport(), Qt.MouseButton.LeftButton,
                     pos=QPoint(visible.center().x(), visible.bottom() - 3))
    assert window._current_template() == f"{group.name}/{filename}"
    name.setCheckState(0, Qt.CheckState.Checked)
    app.processEvents()
    selected_list = window.selected_template_list
    long_item = next(selected_list.item(row) for row in range(selected_list.count())
                     if selected_list.item(row).text() == filename)
    assert selected_list.visualItemRect(long_item).height() > short_height
    name.setCheckState(0, Qt.CheckState.Unchecked)
    app.processEvents()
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
    assert (templates.parent / "Backups" / "Deleted Templates" / group.name / filename).is_file()
    assert f"{group.name}/{filename}" not in window.template_items
    dock.setFloating(False)
    window.refresh_templates()


def _check_field_order(window, app, templates):
    from PySide6.QtWidgets import QPlainTextEdit

    first = "Thứ tự 1.docx"
    second = "Thứ tự 2.docx"
    doc = Document()
    doc.add_paragraph("<<Ghi chú>> <<Mã Z>>")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "<<Ngày sinh>> <<Giờ>> <<Phút>>"
    doc.add_paragraph("<<Mã A>> <<Ngày sinh>>")
    doc.save(templates / first)
    doc = Document()
    doc.add_paragraph("<<Mã A>> <<Số hồ sơ>> <<Mã mới rất dài cần toàn bộ chiều rộng của cột nhập liệu>>")
    doc.save(templates / second)
    old_selection = window.selected_templates()
    draft = dict(window.draft_values)
    try:
        window.refresh_templates([first])
        expected = ["Giờ", "Phút", "Ngày sinh", "Ghi chú", "Mã Z", "Mã A"]

        def shown(keys):
            return [field for field in window.field_cards if field in keys]

        assert shown(expected) == expected
        window.field_order.setCurrentIndex(window.field_order.findData("template"))
        assert shown(expected) == ["Ghi chú", "Mã Z", "Ngày sinh", "Giờ", "Phút", "Mã A"]
        note = window.edits["Ghi chú"]
        assert isinstance(note, QPlainTextEdit)
        note.setPlainText("Dòng một\nDòng hai")
        window.activateWindow()
        app.processEvents()
        note.setFocus()
        assert note.hasFocus(), (note.isVisible(), note.isEnabled(), app.activeWindow(), window.focusWidget())
        cursor = note.textCursor()
        cursor.setPosition(4)
        note.setTextCursor(cursor)
        window.template_items[second].setCheckState(0, Qt.CheckState.Checked)
        window._update_template_selection()
        window._flush_validation()
        assert shown(expected) == ["Ghi chú", "Mã Z", "Ngày sinh", "Giờ", "Phút", "Mã A"]
        assert window.edits["Ghi chú"] is note and note.textCursor().position() == 4
        assert note.hasFocus()
        assert window.draft_values["Ghi chú"] == "Dòng một\nDòng hai"
        window.field_order.setCurrentIndex(window.field_order.findData("business"))
        assert list(window.field_cards).index("Số hồ sơ") < list(window.field_cards).index("Giờ")
        assert shown(expected) == expected
        assert window.edits["Ghi chú"] is note and note.textCursor().position() == 4
        assert window.settings.value("window/fieldOrder") == "business"
        for field, row in (("Giờ", None), ("Ghi chú", 1)):
            entry = window.edits[field]
            window.activateWindow()
            app.processEvents()
            entry.setFocus()
            entry.clear()
            choices = ["09", "10"] if row is None else ["Ghi nhận", "Ghi nhận\nDòng thứ hai"]
            with patch.object(window.store, "suggestions", return_value=choices):
                QTest.keyClicks(entry, "g")
                completer = entry.findChild(QCompleter)
                popup = completer.popup()
                assert popup.isVisible()
                if row is not None:
                    popup.setCurrentIndex(popup.model().index(row, 0))
                QTest.keyClick(entry if row is None else popup, Qt.Key.Key_Tab)
                assert window.draft_values[field] == choices[row or 0]
                assert not popup.isVisible() and entry.hasFocus()
            with patch.object(window.store, "suggestions", return_value=[]):
                QTest.keyClicks(entry, "x")
                assert not popup.isVisible()
        original = window.scroll.viewport().size()
        try:
            # Kiểm tra ngưỡng responsive mà không phụ thuộc kích thước desktop thử nghiệm.
            window.scroll.viewport().resize(740, original.height())
            window._layout_fields()
            hour = window.fields.getItemPosition(window.fields.indexOf(window.field_cards["Giờ"]))
            minute = window.fields.getItemPosition(window.fields.indexOf(window.field_cards["Phút"]))
            long_field = next(field for field in window.field_cards if field.startswith("Mã mới rất dài"))
            assert hour[:2] == (hour[0], 0) and minute[:2] == (hour[0], 1)
            assert window.fields.getItemPosition(window.fields.indexOf(window.field_cards[long_field]))[3] == 2
            window.edits["Giờ"].setFocus()
            QTest.keyClick(window.edits["Giờ"], Qt.Key.Key_Tab)
            assert window.edits["Phút"].hasFocus()
            window.scroll.viewport().resize(180, original.height())
            window._layout_fields()
            assert window.field_columns == 1 and window.edits["Phút"].hasFocus()
        finally:
            window.scroll.viewport().resize(original)
            app.processEvents()
    finally:
        (templates / first).unlink()
        (templates / second).unlink()
        window.draft_values = draft
        window.refresh_templates(old_selection)


def _check_template_sets(window, work, output):
    from src.ui_pyside.export_dialog import BatchPreflightDialog
    from src.services.storage_service import Store
    from src.ui_pyside.template_sets import TemplateSetDialog

    short, grouped = "Mẫu.docx", "Nhóm mới/Bổ sung.docx"

    def create(dialog):
        assert dialog.paths() == [short, grouped]
        dialog.name.setText("Tiếp nhận")
        dialog.template_search.setText("NHOM MOI")
        assert not dialog.add.isEnabled()
        dialog.order.setCurrentRow(1)
        dialog.remove.click()
        assert dialog.choices.count() == 1 and dialog.choices.currentData() == grouped
        dialog.add.click()
        assert not dialog.add.isEnabled()
        dialog.order.setCurrentRow(1)
        dialog.up.click()
        assert dialog.paths() == [grouped, short]
        dialog.save.click()
        return dialog.result()

    with patch.object(TemplateSetDialog, "exec", create):
        window.set_menu_button.menu().actions()[0].trigger()
    assert window.set_combo.currentText() == "Tiếp nhận"
    assert window.selected_templates() == [grouped, short]

    def edit(dialog):
        dialog.name.setText("Tiếp nhận hồ sơ")
        dialog.order.setCurrentRow(1)
        dialog.remove.click()
        dialog.template_search.setText("không tìm thấy")
        assert not dialog.add.isEnabled() and dialog.paths() == [grouped]
        dialog.template_search.setText("  mau  ")
        assert dialog.choices.count() == 1 and dialog.choices.currentData() == short
        dialog.template_search.clear()
        assert dialog.choices.currentData() == short
        dialog.add.click()
        assert dialog.paths() == [grouped, short]
        dialog.save.click()
        return dialog.result()

    with patch.object(TemplateSetDialog, "exec", edit):
        window.edit_set_action.trigger()
    active = "Tiếp nhận hồ sơ"
    assert Store().template_sets == {active: [grouped, short]}
    assert Store().active_template_set == active
    window.template_items[short].setCheckState(0, Qt.CheckState.Unchecked)
    QApplication.processEvents()
    assert window.set_combo.currentIndex() == 0
    assert window.selected_templates() == [grouped]
    window.template_filter.setCurrentIndex(window.template_filter.findData("selected"))
    assert window.template_items[short].isHidden()
    assert not window.template_items[grouped].isHidden()
    window.set_combo.setCurrentIndex(window.set_combo.findData(active))
    assert not window.template_items[short].isHidden()
    assert window.selected_templates() == [grouped, short]

    window.template_search.setText("bo sung")
    assert window.template_items[short].isHidden()
    selected_list = window.selected_template_list
    assert selected_list.isVisible()
    assert window.selected_template_heading.text() == "Biểu mẫu đã chọn (2)"
    assert [selected_list.item(row).text() for row in range(selected_list.count())] == ["Bổ sung.docx", short]
    assert [selected_list.item(row).data(Qt.ItemDataRole.UserRole)
            for row in range(selected_list.count())] == [grouped, short]
    selected_list.setCurrentRow(1)
    QTest.keyClick(selected_list, Qt.Key.Key_Delete)
    window._update_template_selection()
    assert window.selected_templates() == [grouped]
    assert (work / "Templates" / short).is_file()
    window.set_combo.setCurrentIndex(window.set_combo.findData(active))
    app = QApplication.instance()
    app.processEvents()
    rect = selected_list.visualItemRect(selected_list.item(0))
    QTest.mouseClick(selected_list.viewport(), Qt.MouseButton.LeftButton,
                     pos=QPoint(rect.right() - 12, rect.center().y()))
    window._update_template_selection()
    assert window.selected_templates() == [short]
    assert (work / "Templates" / grouped).is_file()
    window.set_combo.setCurrentIndex(window.set_combo.findData(active))
    window.template_search.setText("bo sung")
    panel = window.template_dock.widget()
    clear = next(button for button in panel.findChildren(QPushButton) if button.text() == "Bỏ chọn")
    clear.click()
    assert window.selected_templates() == []
    assert selected_list.count() == 0 and window.selected_template_empty.isVisible()
    assert window.set_combo.currentIndex() == 0
    window.refresh_templates()
    assert window.selected_templates() == []
    select = next(button for button in panel.findChildren(QPushButton) if button.text() == "Chọn tất cả")
    select.click()
    assert window.selected_templates() == [grouped]
    assert selected_list.item(0).data(Qt.ItemDataRole.UserRole) == grouped
    window.set_combo.setCurrentIndex(window.set_combo.findData(active))
    assert window.selected_templates() == [grouped, short]

    with (
        patch.object(QFileDialog, "getExistingDirectory", return_value=str(output)),
        patch.object(window, "_show_export_results", return_value=[]) as report,
    ):
        window.export()
    rows = report.call_args.args[0]
    assert [row.name for row in rows] == [grouped, short]
    assert all(row.path and Path(row.path).is_file() for row in rows)

    path = work / "Templates" / grouped
    moved = path.with_suffix(".tmp")
    path.rename(moved)
    try:
        window.refresh_templates()
        assert window.set_notice.isVisible()
        assert window.selected_templates() == [short]
        def inspect_missing(dialog):
            assert dialog._status(grouped) == "Không đọc được tệp"
            assert short in dialog.ready()
            return QDialog.DialogCode.Rejected

        with patch.object(BatchPreflightDialog, "exec", inspect_missing):
            window.export()
    finally:
        moved.rename(path)
    window.refresh_templates()
    assert not window.set_notice.isVisible()
    assert window.selected_templates() == [grouped, short]

    def create_extra(dialog):
        dialog.name.setText("Bộ thử xóa")
        dialog.save.click()
        return dialog.result()

    with patch.object(TemplateSetDialog, "exec", create_extra):
        window.set_menu_button.menu().actions()[0].trigger()
    with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
        window.delete_set_action.trigger()
    assert window.set_combo.currentIndex() == 0
    assert path.is_file() and (work / "Templates" / short).is_file()
    assert Store().template_sets == {active: [grouped, short]}
    window.set_combo.setCurrentIndex(window.set_combo.findData(active))


def _check_required_fields(window, app, output):
    from src.services.storage_service import Store
    from src.ui_pyside.required_fields import CompletionDialog, RequiredFieldsDialog

    short, grouped = "Mẫu.docx", "Nhóm mới/Bổ sung.docx"
    window.templates.setCurrentItem(window.template_items[short])

    def configure(dialog):
        item, choice, parameters = dialog.rows["Mã riêng"]
        assert not choice.isEnabled()
        dialog.search.setText("ma rieng")
        select = next(button for button in dialog.findChildren(QPushButton) if button.text() == "Chọn tất cả")
        select.click()
        assert item.checkState() == Qt.CheckState.Checked
        assert dialog.rows["Họ và tên"][0].checkState() == Qt.CheckState.Unchecked
        choice.setCurrentIndex(choice.findData("digits"))
        parameters[0].setText("0")
        dialog.accept()
        assert dialog.error.text() and dialog.selection is None
        parameters[0].setText("5")
        dialog.accept()
        return dialog.result()

    assert window.required_fields_action.isEnabled()

    before = window.store.path.read_bytes()

    def cancel(dialog):
        item, _, _ = dialog.rows["Mã riêng"]
        item.setCheckState(Qt.CheckState.Checked)
        dialog.reject()
        return dialog.result()

    with patch.object(RequiredFieldsDialog, "exec", cancel):
        window.required_fields_action.trigger()
    assert window.store.path.read_bytes() == before
    with patch.object(RequiredFieldsDialog, "exec", configure):
        window.required_fields_action.trigger()
    assert Store().template_required_fields == {short: ["Mã riêng"], grouped: ["Mã riêng"]}
    assert Store().validation_for(short)["Mã riêng"] == {"kind": "digits", "parameters": ["5"]}
    original = window.edits["Mã riêng"].text()
    assert original
    window.edits["Mã riêng"].clear()
    window._flush_validation()
    assert window.completion_action.isEnabled()
    assert window.field_progress.maximum() == 1 and window.field_progress.value() == 0
    assert window.field_marks["Mã riêng"].isVisible()
    assert window.completion_action.text() == "Cần hoàn tất (2)"
    _check_template_status(window.template_items[short], "Cần sửa 1", "warning")

    def jump(dialog):
        assert dialog.tree.topLevelItemCount() == 2
        assert dialog.tree.topLevelItem(0).text(0) == grouped
        assert dialog.tree.currentItem().text(0) == "Mã riêng"
        assert dialog.go.isEnabled()
        dialog.go.click()
        return dialog.result()

    window.activateWindow()
    app.processEvents()
    with patch.object(CompletionDialog, "exec", jump):
        window.completion_action.trigger()
    assert window.focusWidget() is window.edits["Mã riêng"]

    with (
        patch.object(QFileDialog, "getExistingDirectory") as choose_folder,
        patch("src.ui_pyside.export_dialog.BatchPreflightDialog.exec", return_value=0) as checklist,
    ):
        window.export()
        checklist.assert_called_once()
        choose_folder.assert_not_called()

    window.edits["Mã riêng"].setText(original)
    window._flush_validation()
    assert not window.completion_action.isEnabled()
    assert window.field_progress.value() == 1 and window.field_percent.text() == "100%"
    assert window.completion_action.text() == "Cần hoàn tất (0)"
    with (
        patch.object(QFileDialog, "getExistingDirectory", return_value=str(output)),
        patch.object(window, "_show_export_results", return_value=[]) as result,
    ):
        window.export()
    assert all(row.path for row in result.call_args.args[0])
    assert len(original) == 5
    window.edits["Mã riêng"].setText(original + " ")
    assert window.validation_timer.isActive()
    from PySide6.QtTest import QTest

    deadline = perf_counter() + 2.0
    while window.validation_timer.isActive() and perf_counter() < deadline:
        QTest.qWait(20)
    assert not window.validation_timer.isActive()
    assert "ASCII" in window.field_feedback["Mã riêng"].text()
    assert window._snapshot()[1]["Mã riêng"] == original + " "
    window.edits["Mã riêng"].setText(original)
    window._flush_validation()

    conflict = {"Mã riêng": {"kind": "digits", "parameters": ["4"]}}
    window.store.save_template_validation(grouped, ["Mã riêng"], conflict)
    window._rebuild_validation()
    assert "Xung đột" in window.field_feedback["Mã riêng"].text()
    assert grouped in window.field_feedback["Mã riêng"].text()

    with (
        patch.object(QFileDialog, "getExistingDirectory", return_value=str(output)),
        patch.object(window, "_show_export_results", return_value=[]) as result,
    ):
        window.export()
    outcome = {row.name: row for row in result.call_args.args[0]}
    assert outcome[short].path and not outcome[grouped].path
    window.store.save_template_validation(grouped, ["Mã riêng"], {})
    window._rebuild_validation()


def _check_cases(window, app):
    from PySide6.QtWidgets import QDialogButtonBox, QListView

    from src.ui_pyside.cases import CaseEditor, CasesDialog
    from src.ui_pyside.multi_record import ProfilePicker
    from src.services.profile_identity import profile_codes

    store = window.store
    a, b, *_ = (record["profile_id"] for record in store.record_sources())
    records = store.records
    for index in (0, 1):
        record = records[index]
        store.save_record({"name": record["name"], "values": {**record["values"], "Họ và tên": "Nguyễn Văn An"}}, index)
    window._load_draft(0)
    window._update_record_list()

    def save_case(dialog, code, name, kind="Vụ án", status="Đang xử lý"):
        dialog.code.setText(code)
        dialog.name.setText(name)
        dialog.kind.setCurrentText(kind)
        dialog.status.setCurrentText(status)
        dialog.note.setPlainText("Ghi chú vụ thử")
        dialog.findChild(QDialogButtonBox).button(QDialogButtonBox.StandardButton.Save).click()
        return dialog.result()

    def choose_profile(dialog, profile_id):
        view = dialog.findChild(QListView)
        model = view.model()
        choices = [model.index(row, 0) for row in range(model.rowCount())]
        picked = next(index for index in choices if profile_id[:8] in index.data())
        assert "Nguyễn Văn An" in picked.data()
        view.setCurrentIndex(picked)
        dialog.findChild(QDialogButtonBox).button(QDialogButtonBox.StandardButton.Ok).click()
        return dialog.result()

    def fill_role(dialog, role):
        from PySide6.QtWidgets import QComboBox

        combo = dialog.findChild(QComboBox)
        assert combo and combo.isEditable()
        combo.lineEdit().setText(role)
        assert dialog.textValue() == role
        return QDialog.DialogCode.Accepted

    def add_person(dialog, profile_id, role):
        with (
            patch.object(ProfilePicker, "exec", lambda picker: choose_profile(picker, profile_id)),
            patch.object(QInputDialog, "exec", lambda prompt: fill_role(prompt, role)),
        ):
            next(button for button in dialog.findChildren(QPushButton) if button.text() == "Thêm người").click()

    exercised = []

    def exercise(dialog):
        dialog.show()
        app.processEvents()
        create = next(button for button in dialog.findChildren(QPushButton) if button.text() == "Vụ mới")
        with patch.object(CaseEditor, "exec", lambda editor: save_case(editor, "VA-0007", "Vụ án minh họa")):
            create.click()
        first = dialog.case_id
        assert dialog.title.text() == "Vụ án minh họa" and dialog.note.toPlainText() == "Ghi chú vụ thử"
        assert dialog.updated.text().startswith("Cập nhật ")
        add_person(dialog, a, "Người liên quan")
        add_person(dialog, b, "Người làm chứng")
        codes = profile_codes(store.records)
        assert [dialog.people.topLevelItem(i).text(1) for i in (0, 1)] == [codes[a], codes[b]]
        dialog.people.setCurrentItem(dialog.people.topLevelItem(1))
        with patch.object(QInputDialog, "exec", lambda prompt: fill_role(prompt, "Người chứng kiến")):
            dialog.role_button.click()
        assert dialog.people.topLevelItem(1).text(2) == "Người chứng kiến"
        rename = next(button for button in dialog.findChildren(QPushButton) if button.text() == "Đổi tên / Sửa…")
        with patch.object(CaseEditor, "exec", lambda editor: save_case(editor, "VA-0007", "Vụ án đã đổi tên")):
            rename.click()
        assert dialog.case_id == first and dialog.title.text() == "Vụ án đã đổi tên"
        assert dialog.people.topLevelItem(1).text(2) == "Người chứng kiến"
        with patch.object(CaseEditor, "exec", lambda editor: save_case(
            editor, "VV-0014", "Tiếp nhận thông tin", "Vụ việc", "Chờ bổ sung"
        )):
            create.click()
        second = dialog.case_id
        add_person(dialog, a, "Người cung cấp thông tin")
        for query in ("nguyen van an", "Nguyễn Văn An"):
            dialog.search.setText(query)
            assert dialog.case_list.count() == 2
        dialog.status_filter.setCurrentText("Chờ bổ sung")
        assert dialog.case_list.count() == 1 and dialog.case_id == second
        dialog.search.setText("tiep nhan thong tin")
        assert dialog.case_list.count() == 1
        dialog.status_filter.setCurrentIndex(0)
        dialog.search.setText("VA-0007")
        assert dialog.case_list.count() == 1 and dialog.case_id == first
        dialog.people.setCurrentItem(dialog.people.topLevelItem(1))
        dialog.open_button.click()
        assert window.record_index == 1
        assert dialog.result() == QDialog.DialogCode.Accepted
        exercised.append(True)

    with patch.object(CasesDialog, "exec", exercise):
        action = next(action for action in window.findChildren(QAction) if action.text() == "Vụ việc / Vụ án"
                      and action.menu() is None)
        action.trigger()
    assert exercised
    first = next(case_id for case_id, case in store.cases.items() if case["code"] == "VA-0007")
    assert window.profile_case_list.topLevelItem(0).text(2) == "Người chứng kiến"
    window._load_draft(0)
    assert window.profile_case_list.topLevelItemCount() == 2

    def unlink(dialog):
        assert dialog.case_id == first
        dialog.people.setCurrentItem(dialog.people.topLevelItem(0))
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
            dialog.remove_button.click()
        assert dialog.people.topLevelItemCount() == 1

    with patch.object(CasesDialog, "exec", unlink):
        window.open_related_case.click()
    assert window.profile_case_list.topLevelItemCount() == 1
    assert window.profile_case_list.topLevelItem(0).text(2) == "Người cung cấp thông tin"
    assert store.records[0]["profile_id"] == a

    def check_delete(dialog):
        create = next(button for button in dialog.findChildren(QPushButton) if button.text() == "Vụ mới")
        delete = next(button for button in dialog.findChildren(QPushButton) if button.text() == "Xóa vụ…")
        with patch.object(CaseEditor, "exec", lambda editor: save_case(editor, "VV-0099", "Vụ thử xóa")):
            create.click()
        disposable = dialog.case_id
        add_person(dialog, a, "Người liên quan")

        for role in (QMessageBox.ButtonRole.RejectRole, QMessageBox.ButtonRole.DestructiveRole):
            def answer(role=role):
                prompt = app.activeModalWidget()
                assert isinstance(prompt, QMessageBox) and "VV-0099" in prompt.text()
                button = next(button for button in prompt.buttons() if prompt.buttonRole(button) == role)
                button.click()

            QTimer.singleShot(0, answer)
            delete.click()
            assert (disposable in store.cases) == (role == QMessageBox.ButtonRole.RejectRole)
        assert store.records[0]["profile_id"] == a
        assert store.cases_for_profile(a)[0][1]["participants"][a] == "Người cung cấp thông tin"
        exercised.append(True)

    with patch.object(CasesDialog, "exec", check_delete):
        window._show_cases()
    assert len(exercised) == 2
    assert window.profile_code.text() == f"Mã hồ sơ · TẠM-{a[:8]}"
    window.edits["CCCD"].setText("001234567890")
    assert window.save_record()
    window.search.setText("001234567890")
    assert window.names.rowCount() == 1 and window.names.source_row(window.names.index(0, 0)) == 0
    assert window.profile_code.text() == "Mã hồ sơ · 001234567890"
    window.search.clear()
    assert window.profile_case_list.topLevelItem(0).text(2) == "Người cung cấp thông tin"


def _check_field_catalog(window, templates):
    from PySide6.QtWidgets import QDialogButtonBox

    from src.services.field_catalog_service import FIELD_CATALOG_NAME
    from src.ui_pyside.field_preferences import FieldPreferencesDialog
    from src.ui_pyside.field_registry import RegistryDialog
    from src.ui_pyside.import_dialog import make_sample
    from src.ui_pyside.template_studio import TemplateStudioDialog

    first, second = "Z trường danh mục", "A trường sau"
    catalog = Document()
    catalog.add_paragraph(f"<<{first}>> <<{second}>> <<today>>")
    catalog.save(templates / FIELD_CATALOG_NAME)
    window.refresh_templates()
    assert FIELD_CATALOG_NAME not in window.template_items
    assert window.known_fields()[:2] == [first, second]
    assert {first, second} <= window.declared_fields()
    studio = TemplateStudioDialog(window)
    assert studio.catalog[:2] == [first, second]
    studio.deleteLater()

    def configure(dialog):
        assert dialog.list.currentItem().text() == first
        dialog.label.setText("Nội dung xác minh")
        dialog.label.textEdited.emit(dialog.label.text())
        dialog.input.setCurrentIndex(dialog.input.findData("multiline"))
        dialog.input.activated.emit(dialog.input.currentIndex())
        dialog.pinned.click()
        assert dialog.preview_label.text() == "Nội dung xác minh"
        dialog.findChild(QDialogButtonBox).button(QDialogButtonBox.StandardButton.Save).click()
        return dialog.result()

    with patch.object(FieldPreferencesDialog, "exec", configure):
        window._configure_legacy_profile_fields()
    assert window.field_labels[first].text() == "Nội dung xác minh"
    assert isinstance(window.edits[first], QPlainTextEdit)
    window.edits[first].setPlainText("Dữ liệu dòng 1\nDòng 2")
    assert window.save_record()
    assert window.store.records[window.record_index]["values"][first] == "Dữ liệu dòng 1\nDòng 2"
    sample = templates.parent / "Danh mục nhập.xlsx"
    with (
        patch.object(window, "template_fields", return_value=[]),
        patch.object(QFileDialog, "getSaveFileName", return_value=(str(sample), "")),
        patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No),
    ):
        make_sample(window)
    workbook = load_workbook(sample, read_only=True)
    try:
        assert tuple(next(workbook.active.values)) == ("Tên hồ sơ", first, second)
    finally:
        workbook.close()

    edit_studio = TemplateStudioDialog(window, "Mẫu.docx")
    assert edit_studio.catalog[:2] == [first, second]
    settings = RegistryDialog(window)
    settings.search.setText(second)
    assert settings.table.rowCount() == 1
    field_id = window.field_catalog.resolve(first).field_id
    draft = window.edits[first]
    draft.setPlainText("Nội dung đang nhập")
    snapshot = window._snapshot()
    added = "Trường đồng bộ trực tiếp"
    catalog.add_paragraph(added, style="List Bullet")
    with patch("src.ui_pyside.window.load_template_catalog", side_effect=AssertionError("Quét lại biểu mẫu")):
        catalog.save(templates / FIELD_CATALOG_NAME)
        deadline = perf_counter() + 5
        while added not in window.field_catalog.fields and perf_counter() < deadline:
            QTest.qWait(75)
    assert added in edit_studio.catalog
    assert window.field_catalog.resolve(first).field_id == field_id
    assert window.edits[first] is draft and window._snapshot() == snapshot
    settings.deleteLater()
    edit_studio.deleteLater()
    draft.setPlainText("Dữ liệu dòng 1\nDòng 2")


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
    assert (preview.cases, preview.participants) == (2, 2)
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
    from src.services.field_catalog_service import FIELD_CATALOG_NAME

    assert (restored / "Templates" / FIELD_CATALOG_NAME).is_file()
    assert window.store.path.read_bytes() == original


def _check_export_results(window, app, output, exported):
    from src.services.export_service import ExportResult
    from src.services.template_validation_service import TemplateReport
    from src.ui_pyside.export_dialog import BatchPreflightDialog

    missing, complete = "Mẫu nguồn.docx", "Mẫu đủ.docx"
    preflight = BatchPreflightDialog(window, [missing, complete], None, dict.fromkeys((missing, complete), "0" * 64), {})
    preflight.reports = {missing: TemplateReport(missing=("Địa chỉ", "Ngày sinh")), complete: TemplateReport()}
    preflight.assignments = {missing: {}, complete: {}}
    preflight._refresh()
    assert preflight.ready() == [complete]
    assert "Địa chỉ" in preflight.detail.toPlainText()
    preflight.allow_empty.click()
    assert preflight.ready() == [missing, complete]
    preflight.deleteLater()
    rows = [ExportResult("Mẫu nguồn.docx", path=exported, missing=("Địa chỉ", "Ngày sinh")),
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
    details = []

    def open_exported():
        dialog = app.activeModalWidget()
        tree = dialog.findChild(QTreeWidget)
        button = next(button for button in dialog.findChildren(QPushButton)
                      if button.text() == "Mở tệp đã xuất")
        observed.append(button.isEnabled())
        row = tree.topLevelItem(0)
        details.extend((row.text(2), row.text(3)))
        tree.setCurrentItem(tree.topLevelItem(0))
        observed.append(button.isEnabled())
        details.append(dialog.findChild(QPlainTextEdit).toPlainText())
        button.click()
        dialog.reject()

    with patch.object(QDesktopServices, "openUrl", return_value=True) as opened:
        QTimer.singleShot(0, open_exported)
        window._show_export_results(rows, str(output))
        opened.assert_called_once()
        assert Path(opened.call_args.args[0].toLocalFile()) == Path(exported)
    assert observed == [False, True]
    assert details[:2] == [Path(exported).name, "Địa chỉ, Ngày sinh"]
    assert exported in details[2] and "Trường còn thiếu: Địa chỉ, Ngày sinh" in details[2]


def _check_theme(window, app, settings_file):
    from src.ui_pyside.appearance import contrast_ratio, widget_styles

    menu = next(action.menu() for action in window.menuBar().actions() if action.text() == "Giao diện")
    system, light, dark = (action for action in menu.actions() if action.actionGroup() is not None)
    roles = QPalette.ColorRole

    def check_colors():
        palette = app.palette()
        pairs = (
            (roles.WindowText, roles.Window), (roles.Text, roles.Base), (roles.Text, roles.AlternateBase),
            (roles.PlaceholderText, roles.Base), (roles.ButtonText, roles.Button),
            (roles.HighlightedText, roles.Highlight), (roles.ToolTipText, roles.ToolTipBase),
        )
        for group in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive, QPalette.ColorGroup.Disabled):
            for text, background in pairs:
                assert contrast_ratio(palette.color(group, text), palette.color(group, background)) >= 4.5
        window.name_error.ensurePolished()
        error_color = window.name_error.palette().color(roles.WindowText)
        assert error_color != palette.color(roles.WindowText)
        assert contrast_ratio(error_color, palette.color(roles.Window)) >= 4.5
        assert window.name.font().family() == app.font().family()

    assert dark.isChecked()
    assert app.palette().color(roles.Window).lightness() < 128
    check_colors()
    light.trigger()
    assert light.isChecked() and not dark.isChecked()
    assert app.palette().color(roles.Window).lightness() >= 128
    check_colors()
    dark.trigger()
    window.settings.sync()
    assert QSettings(str(settings_file), QSettings.Format.IniFormat).value("appearance/theme") == "dark"
    system.trigger()
    assert system.isChecked()
    assert window.settings.value("appearance/theme") == "system"
    assert window.styleSheet() == widget_styles(app.palette())

    native = app.palette()
    changed = QPalette(native)
    switched_background = "#111111" if native.color(roles.Window).lightness() >= 128 else "#f8f8f8"
    changed.setColor(roles.Window, QColor(switched_background))
    try:
        app.setPalette(changed)
        app.processEvents()
        assert window.styleSheet() == widget_styles(changed)
    finally:
        app.setPalette(QPalette())


def _check_compact_layout(window, app):
    original_size = window.size()
    panel = window.template_dock.widget()
    original_scroll = panel.verticalScrollBar().value()
    try:
        window.resize(665, 348)
        app.processEvents()
        assert window.templates.geometry().bottom() < window.delete_template_button.geometry().top()
        button = window.delete_template_button
        panel.ensureWidgetVisible(button)
        position = button.mapTo(panel.viewport(), button.rect().center())
        assert panel.viewport().rect().contains(position)
    finally:
        window.resize(original_size)
        app.processEvents()
        panel.verticalScrollBar().setValue(original_scroll)


def main():
    with TemporaryDirectory(prefix="word-support-qt-") as directory:
        work = Path(directory)
        templates = work / "Templates"
        templates.mkdir()
        output = work / "output"
        output.mkdir()
        data = {"records": [
            {"name": "Hồ sơ Ánh", "values": {"Họ và tên": "Ánh", "Mã riêng": "00001"}},
            {"name": "Hồ sơ Bình", "values": {"Họ và tên": "Bình"},
             "xlsx_source": {"path": str(work / "nguon.xlsx"), "sheet": "Dữ liệu", "row": 2,
                             "revision": "0" * 64, "columns": {"Họ và tên": 1}, "edited": []}},
        ]}
        data["ticked"] = ["Mẫu.docx"]
        legacy = work / "du_lieu.json"
        original = json.dumps(data, ensure_ascii=False).encode("utf-8")
        legacy.write_bytes(original)
        doc = Document()
        doc.add_paragraph("Họ và tên <<Họ và tên>>")
        doc.add_paragraph("Mã <<Mã riêng>>")
        doc.save(str(templates / "Mẫu.docx"))
        with patch.dict(os.environ, WORD_SUPPORT_HOME=str(work)):
            from src.services.storage_service import Store
            from src.ui_pyside.export_dialog import BatchPreflightDialog
            from src.ui_pyside.window import MainWindow

            def accept_preflight(dialog):
                dialog.allow_empty.setChecked(True)
                dialog.accept()
                return dialog.result()

            app = QApplication([])
            if os.name == "nt" and app.platformName() == "offscreen" and not QFontDatabase.families():
                fonts = Path(os.environ["WINDIR"]) / "Fonts"
                for filename in ("segoeui.ttf", "segoeuib.ttf"):
                    QFontDatabase.addApplicationFont(str(fonts / filename))
                if "Segoe UI" in QFontDatabase.families():
                    app.setFont(QFont("Segoe UI", 9))
            settings_file = work / "appearance.ini"
            settings = QSettings(str(settings_file), QSettings.Format.IniFormat)
            settings.setValue("appearance/theme", "dark")
            settings.sync()
            window = MainWindow(settings=settings)
            assert window.store.path == work / "data.json"
            resets = []
            on_reset = lambda: resets.append(True)
            window.names.modelReset.connect(on_reset)
            window._update_record_list()
            window.names.modelReset.disconnect(on_reset)
            assert not resets
            window.show()
            window.refresh_templates()
            _check_configuration_menu(window)
            preflight_patch = patch.object(BatchPreflightDialog, "exec", accept_preflight)
            preflight_patch.start()
            try:
                assert window.selected_templates() == []
                window.new_record()
                assert "CCCD" not in window.edits
                assert window.hint.isVisible()
                assert window.names.index(0, 0).data() == "Hồ sơ Bình"
                window.record_sort.setCurrentIndex(window.record_sort.findData("descending"))
                window.search.returnPressed.emit()
                assert window.name.text() == "Hồ sơ Bình"
                from PySide6.QtWidgets import QToolBar

                bar = window.findChild(QToolBar, "mainActions")
                assert [action.text() for action in bar.actions()] == ["Hồ sơ mới", "Xuất Word…", "Nhập Excel/CSV…"]
                assert window.profile_details.isHidden()
                assert not window.profile_code.isVisible() and not window.field_order.isVisible()
                window.profile_details_action.trigger()
                assert window.field_order.isVisible() and window.profile_code.isVisible()
                window.profile_details_action.trigger()
                assert window.profile_details.isHidden()
                assert window.save_action.isEnabled() and window.save_action.shortcut().toString() == "Ctrl+S"
                window.record_filter.setCurrentIndex(1)
                assert window.names.rowCount() == 1
                window.record_filter.setCurrentIndex(2)
                assert window.names.rowCount() == 1
                window.search.returnPressed.emit()
                assert window.name.text() == "Hồ sơ Ánh"
                window.record_filter.setCurrentIndex(0)
                window.record_sort.setCurrentIndex(0)
                window.search.setText("ho so anh")
                assert window.names.rowCount() == 1
                window.search.returnPressed.emit()
                assert window.name.text() == "Hồ sơ Ánh"
                window.template_items["Mẫu.docx"].setCheckState(0, Qt.CheckState.Checked)
                app.processEvents()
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
                _check_compact_layout(window, app)
                _check_export_results(window, app, output, rows[0].path)
                _check_import(window, work)
                _check_xlsx_update(window, work)
                _check_xlsx_all(window, work)
                _check_templates(window, work, templates, doc)
                _check_doc_conversion_progress(window, app, work, doc)
                _check_template_double_click(window)
                _check_long_template_name(window, app, templates, doc)
                _check_nested_template_validation(window, app, templates, doc, output)
                _check_field_order(window, app, templates)
                _check_template_sets(window, work, output)
                _check_required_fields(window, app, output)
                _check_cases(window, app)
                _check_field_catalog(window, templates)
                _check_backup(window, work)
                assert window.template_dock.isVisible() and window.name.isVisible()
                assert window.name.width() >= 90
                assert window.name.mapTo(window, window.name.rect().bottomRight()).x() < window.width()
                _check_cancel(window, app)
                median, p95 = _measure_filter(window, app)
                window.record_sort.setCurrentIndex(0)
                window.new_record()
                window.name.setText("Hồ sơ mới nhất")
                assert window.save_record()
                assert window.names.index(0, 0).data() == "Hồ sơ mới nhất"
                assert window.records.currentIndex().row() == 0
                window.search.setText("ho so")
                assert window.names.index(0, 0).data() == "Hồ sơ mới nhất"
                window.record_sort.setCurrentIndex(window.record_sort.findData("stored"))
                assert window.names.index(0, 0).data() == window.store.records[0]["name"]
                assert window.names.index(window.names.rowCount() - 1, 0).data() == "Hồ sơ mới nhất"
                assert window.records.currentIndex().data() == "Hồ sơ mới nhất"
                window.search.clear()
                assert window.close()
                assert Store().ticked == ["Nhóm mới/Bổ sung.docx", "Mẫu.docx"]
                assert Store().active_template_set == "Tiếp nhận hồ sơ"
                restored = Store(work / "Phục hồi" / "data.json")
                assert restored.cases == Store().cases
                assert restored.field_preferences == Store().field_preferences
                assert restored.template_sets == Store().template_sets
                assert restored.template_required_fields == Store().template_required_fields
                assert restored.template_validation == Store().template_validation
                assert restored.active_template_set == Store().active_template_set
                reopened_window = MainWindow(settings=settings)
                try:
                    a = reopened_window.store.records[0]["profile_id"]
                    b = reopened_window.store.records[1]["profile_id"]
                    case_roles = {case["code"]: case["participants"] for case in reopened_window.store.cases.values()}
                    assert case_roles == {"VA-0007": {b: "Người chứng kiến"}, "VV-0014": {a: "Người cung cấp thông tin"}}
                    reopened_window.refresh_templates()
                    assert reopened_window.names.index(0, 0).data() == "Hồ sơ mới nhất"
                    assert reopened_window.selected_templates() == []
                    assert reopened_window.set_combo.currentIndex() == 0
                    assert reopened_window.set_combo.findData("Tiếp nhận hồ sơ") > 0
                    assert reopened_window.close()
                finally:
                    reopened_window.executor.shutdown(wait=True)
            finally:
                preflight_patch.stop()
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
              f"cập nhật Excel, xuất toàn bộ hồ sơ, quản lý vụ, danh mục trường Word, sao lưu, khôi phục và xuất Word. "
              f"Lọc 10.000 tên: trung vị {median:.1f} ms, p95 {p95:.1f} ms.")


if __name__ == "__main__":
    main()
