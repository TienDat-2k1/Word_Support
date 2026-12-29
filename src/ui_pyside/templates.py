"""Chọn nhóm, kiểm tra và cập nhật các tệp biểu mẫu."""
import os
from pathlib import Path
from subprocess import list2cmdline

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QApplication, QDialog, QDialogButtonBox, QFileDialog, QInputDialog, QLabel, QListWidget, QListWidgetItem,
    QMessageBox, QPlainTextEdit, QVBoxLayout,
)

from src.config import BACKUP_DIR
from src.services.template_service import tpl_folder, tpl_group, tpl_path
from src.services.task_service import TaskCancelled
from src.ui_pyside.messages import show_report
from src.utils.file_utils import file_error_message, reserve_path, safe_filename


def _group(window, current=""):
    choices = ["", *window.template_groups]
    value, accepted = QInputDialog.getItem(window, "Nhóm biểu mẫu",
                                          "Chọn hoặc nhập đường dẫn nhóm (dùng / giữa các cấp). "
                                          "Để trống để lưu ở thư mục chính.",
                                          choices, choices.index(current) if current in choices else 0, True)
    if not accepted:
        return None
    value = value.strip()
    if value and value not in choices and any(safe_filename(part) != part for part in value.split("/")):
        raise ValueError("Tên nhóm không hợp lệ.")
    return value


def _name(group, filename):
    return f"{group}/{filename}" if group else filename


def add_templates(window):
    choice = QMessageBox(window)
    choice.setWindowTitle("Thêm biểu mẫu")
    choice.setText("Chọn cách thêm biểu mẫu Word.")
    direct = choice.addButton("Thêm biểu mẫu trực tiếp", QMessageBox.ButtonRole.AcceptRole)
    studio = choice.addButton("Chuẩn hóa bằng Template Studio", QMessageBox.ButtonRole.ActionRole)
    choice.addButton(QMessageBox.StandardButton.Cancel).setText("Hủy")
    choice.setDefaultButton(direct)
    choice.exec()
    if choice.clickedButton() is studio:
        from src.ui_pyside.template_studio import TemplateStudioDialog

        dialog = TemplateStudioDialog(window)
        dialog.template_saved.connect(window._studio_template_saved)
        dialog.exec()
        dialog.deleteLater()
    elif choice.clickedButton() is direct:
        _add_direct_templates(window)


def sync_legacy_templates(window):
    from src.services.template_import_service import sync_legacy_templates as convert_batch

    try:
        result = window._run_task("Đang đồng bộ mẫu Word 97–2003…", convert_batch, stop_after_file=True)
    except TaskCancelled:
        window.statusBar().showMessage("Đã hủy đồng bộ biểu mẫu")
        return
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không đồng bộ được biểu mẫu", file_error_message(exc))
        return
    window.refresh_templates()
    attempted = len(result.added) + len(result.errors) + result.stopped
    if attempted:
        summary = f"Đã đồng bộ {len(result.added)}/{attempted} mẫu DOC sang DOCX"
    else:
        summary = "Không có mẫu Word 97–2003 chờ đồng bộ"
    if result.stopped:
        summary += f" · Còn {result.stopped} mẫu chưa xử lý"
    window.statusBar().showMessage(summary)
    details = [summary, *result.errors]
    if result.warnings:
        details.extend(("", "Dùng Kiểm tra biểu mẫu để xem chi tiết các mẫu cần xem lại.", *result.warnings))
    if result.errors or result.warnings:
        show_report(window, "Kết quả đồng bộ DOC sang DOCX", "\n".join(details))


def _add_direct_templates(window):
    paths, _ = QFileDialog.getOpenFileNames(window, "Thêm biểu mẫu Word", "", "Word (*.docx *.doc)")
    if not paths:
        return
    try:
        group = _group(window)
        if group is None:
            return
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không mở được nhóm", file_error_message(exc))
        return
    jobs, planned, errors = [], set(), []
    buttons = QMessageBox.StandardButton
    for filename in paths:
        source = Path(filename)
        try:
            basename = source.with_suffix(".docx").name if source.suffix.lower() == ".doc" else source.name
            name = _name(group, basename)
            target = tpl_path(name)
            overwrite = target in planned or (target.exists() and not target.samefile(source))
            if overwrite and QMessageBox.question(
                window, "Tệp cùng tên", f"Thay mẫu “{target.name}” bằng tệp vừa chọn?",
                buttons.Yes | buttons.No, buttons.No,
            ) != buttons.Yes:
                continue
            planned.add(target)
            jobs.append((source, name, overwrite))
        except (OSError, ValueError) as exc:
            errors.append(f"{source.name} · {file_error_message(exc)}")
    if jobs:
        from src.services.template_import_service import add_template_batch

        result = window._run_task("Đang thêm biểu mẫu Word…", add_template_batch, jobs, stop_after_file=True)
        if result.added:
            window.refresh_templates([*window.selected_templates(), *result.added])
        summary = f"Đã thêm {len(result.added)}/{len(jobs)} mẫu"
        if result.stopped:
            summary += f" · Còn {result.stopped} mẫu chưa xử lý"
        window.statusBar().showMessage(summary)
        errors.extend(result.errors)
        if result.warnings:
            errors.append("Dùng Kiểm tra biểu mẫu để xem chi tiết các mẫu cần xem lại.")
            errors.extend(result.warnings)
    if errors:
        show_report(window, "Kết quả thêm biểu mẫu", "\n".join(errors))


def open_template_folder(window, name=None):
    try:
        folder = tpl_path(name).parent if name else tpl_folder()
        if not name:
            folder.mkdir(parents=True, exist_ok=True)
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder))):
            raise OSError("Không mở được thư mục trong trình quản lý tệp.")
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không mở được thư mục biểu mẫu", file_error_message(exc))


def move_template(window, name):
    if not name:
        return
    old = tpl_group(name)
    try:
        group = _group(window, old)
        if group is None or group == old:
            return
        _relocate_template(window, name, _name(group, Path(name).name))
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không chuyển được mẫu", file_error_message(exc))


def rename_template(window, name):
    if not name:
        return
    stem, accepted = QInputDialog.getText(window, "Đổi tên biểu mẫu", "Tên mới", text=Path(name).stem)
    if not accepted:
        return
    try:
        if not stem or stem.startswith("~$") or safe_filename(stem) != stem:
            raise ValueError("Tên biểu mẫu không hợp lệ.")
        renamed = _name(tpl_group(name), stem + Path(name).suffix)
        if renamed != name:
            _relocate_template(window, name, renamed)
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không đổi được tên mẫu", file_error_message(exc))


def _relocate_template(window, name, renamed):
    selected = window.selected_templates()
    source, target = tpl_path(name), tpl_path(renamed)
    if source == target:
        # Windows nhận cùng tệp khi chỉ đổi chữ hoa/thường.
        source.rename(target)
        try:
            window.store.rename_template_references(name, renamed)
        except (OSError, ValueError):
            target.rename(source)
            raise
    else:
        target.parent.mkdir(parents=True, exist_ok=True)
        if target.exists():
            raise FileExistsError("Nhóm đích đã có mẫu cùng tên.")
        with reserve_path(target.parent, target.name) as reserved:
            if reserved.name != target.name:
                raise FileExistsError("Nhóm đích vừa nhận mẫu cùng tên.")
            source.replace(reserved)
            try:
                window.store.rename_template_references(name, renamed)
            except (OSError, ValueError) as exc:
                try:
                    reserved.rename(source)
                except OSError as rollback:
                    # Thoát khối giữ chỗ bình thường để giữ lại tệp ở vị trí mới.
                    error = ValueError(f"Tệp đang ở {reserved}. {file_error_message(rollback)}")
                else:
                    error = exc
            else:
                error = None
        if error:
            window.refresh_templates()
            raise error
    window._rename_form_target("template", name, renamed)
    window.refresh_templates([renamed if item == name else item for item in selected])


def remove_template(window, name):
    if not name:
        return
    buttons = QMessageBox.StandardButton
    message = f"Chuyển mẫu “{name}” vào thư mục Backups/Deleted Templates?"
    linked = sum(name in paths for paths in window.store.template_sets.values())
    if linked:
        message += f"\nMẫu này thuộc {linked} bộ. Cần sửa các bộ đó trước khi xuất lại."
    answer = QMessageBox.question(window, "Xóa biểu mẫu", message, buttons.Yes | buttons.No, buttons.No)
    if answer != buttons.Yes:
        return
    try:
        source = tpl_path(name)
        folder = BACKUP_DIR / "Deleted Templates" / tpl_group(name)
        folder.mkdir(parents=True, exist_ok=True)
        with reserve_path(folder, source.name) as reserved:
            source.replace(reserved)
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không xóa được mẫu", file_error_message(exc))
        return
    window.refresh_templates([item for item in window.selected_templates() if item != name])
    window.statusBar().showMessage(f"Đã chuyển mẫu vào {reserved.parent}")


def open_template(window, name, *, word=False):
    if not name:
        return
    try:
        path = tpl_path(name)
        if not path.is_file():
            raise OSError("Kiểm tra lại tệp và ứng dụng Word trên máy.")
        if word and os.name == "nt":
            os.startfile("winword.exe", "open", list2cmdline([str(path)]))
        elif not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            raise OSError("Kiểm tra lại tệp và ứng dụng Word trên máy.")
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không mở được mẫu", file_error_message(exc))


def _report_text(name, report, required=()):
    lines = [f"Biểu mẫu: {name.rsplit('/', 1)[-1]}", f"Đường dẫn: {name}"]
    if not report.checked:
        lines.append("Chưa kiểm tra.")
    elif not report.readable:
        lines.append("Không thể đọc file.")
    if report.checked:
        warnings = sum(not issue.error for issue in report.issues)
        lines.extend((f"{len(report.scoped_fields)} trường dữ liệu · {len(report.errors)} lỗi · {warnings} cảnh báo",
                      f"{len(report.required_issues)} trường bắt buộc cần hoàn tất"))
        if report.readable and not report.issues:
            lines.append(f"Cú pháp hợp lệ · {len(report.scoped_fields)} trường")
        systems = tuple(dict.fromkeys(use.raw for use, expression in report.expressions if expression.system))
        if systems:
            lines.append("Biến hệ thống · " + ", ".join(systems))
        lines.extend(f"{record.capitalize()} — {', '.join(fields)}" for record, fields in report.record_fields)
    for index, issue in enumerate(report.issues, 1):
        kind = "Lỗi" if issue.error else "Cảnh báo"
        lines.extend(("", f"{kind} {index:02d}", f"Loại: {issue.message}", f"Vị trí: {issue.location}"))
        if issue.raw:
            lines.extend((f"Nội dung: {issue.raw}", f"Đoạn văn: {issue.excerpt}"))
        if issue.suggestion:
            lines.append(f"Đề xuất: {issue.suggestion}")
    lines.extend(f"Bắt buộc · {issue.location} — {issue.message}" for issue in report.required_issues)
    optional = [field for field in report.missing if field not in required]
    if optional:
        lines.append("Trường trống — " + ", ".join(optional))
    return "\n".join(lines)


class TemplateDetailsDialog(QDialog):
    def __init__(self, window, name):
        super().__init__(window)
        self.window, self.name = window, name
        self.setWindowTitle("Chi tiết kiểm tra biểu mẫu")
        self.resize(950, 540)
        layout = QVBoxLayout(self)
        self.summary = QLabel()
        self.summary.setTextFormat(Qt.TextFormat.PlainText)
        self.summary.setWordWrap(True)
        self.summary.setProperty("sectionHeading", True)
        layout.addWidget(self.summary)
        self.issues = QListWidget()
        self.issues.setAccessibleName("Lỗi và cảnh báo biểu mẫu")
        layout.addWidget(self.issues, 2)
        self.detail = QPlainTextEdit(readOnly=True)
        self.detail.setAccessibleName("Nội dung chi tiết")
        layout.addWidget(self.detail, 2)
        box = QDialogButtonBox()
        buttons = (
            ("Kiểm tra lại", self.recheck),
            ("Chỉnh sửa biểu mẫu", self.edit),
            ("Mở bằng Word", lambda: open_template(window, name, word=True)),
            ("Mở thư mục chứa mẫu", lambda: open_template_folder(window, name)),
            ("Sao chép", lambda: QApplication.clipboard().setText(self.message)),
            ("Đóng", self.reject),
        )
        for label, action in buttons:
            button = box.addButton(label, QDialogButtonBox.ButtonRole.ActionRole)
            button.setAutoDefault(False)
            button.clicked.connect(action)
            if action == self.edit:
                button.setProperty("primaryAction", True)
        layout.addWidget(box)
        self.issues.currentItemChanged.connect(self.show_issue)
        self.refresh()

    def refresh(self):
        from src.services.placeholder_service import VariableResolver
        from src.services.template_validation_service import SCOPE, bind_report, check_values

        window, name = self.window, self.name
        report = bind_report(window.reports[name], window.declared_fields())
        registry = window.field_catalog
        required = registry.required_names(window.store.active_validation().get(name, {}), report.scoped_fields)
        if report.checked:
            values = window._snapshot()[1]
            report = check_values(report, values, required, preview_sources=True,
                                  resolver=VariableResolver(values, declared=window.declared_fields(), registry=registry))
        metadata = window.store.template_metadata.get(name, {})
        title = metadata.get("title") or name
        attributes = "\n".join(f"{label} · {metadata[key]}" for key, label in (
            ("code", "Mã"), ("category", "Danh mục"), ("description", "Mô tả")
        ) if metadata.get(key))
        self.message = "\n\n".join(filter(None, (_report_text(title, report, required), attributes, SCOPE)))
        warnings = len(report.issues) - len(report.errors)
        empty = tuple(field for field in report.missing if field not in required)
        self.summary.setText(f"{title}\n{len(report.scoped_fields)} trường · {len(report.errors)} lỗi · "
                             f"{warnings} cảnh báo · {len(required)} trường bắt buộc · "
                             f"{len(empty)} trường tùy chọn đang trống")
        self.issues.clear()
        for issue in (*report.issues, *report.required_issues):
            label = {"unsupported": "Vùng Word đặc biệt", "data": "Dữ liệu hồ sơ", "required": "Trường bắt buộc",
                     "formatter": "Formatter", "registry": "Danh mục trường",
                     "source": "Nguồn hồ sơ"}.get(issue.category, "Lỗi" if issue.error else "Cảnh báo")
            item = QListWidgetItem(f"{label} · {issue.location} · {issue.message}")
            item.setData(Qt.ItemDataRole.UserRole, issue)
            self.issues.addItem(item)
        self.detail.setPlainText(self.message)

    def show_issue(self, item, _previous):
        if item is None:
            self.detail.setPlainText(self.message)
            return
        issue = item.data(Qt.ItemDataRole.UserRole)
        self.detail.setPlainText("\n\n".join(filter(None, (
            issue.location, issue.message, issue.raw, issue.excerpt,
            f"Đề xuất: {issue.suggestion}" if issue.suggestion else "",
        ))))

    def recheck(self):
        if self.window._validate_templates([self.name]):
            self.refresh()

    def edit(self, *, issue=None):
        from src.ui_pyside.template_studio import TemplateStudioDialog

        window, name = self.window, self.name
        studios = window.__dict__.setdefault("_edit_studios", {})
        if name in studios:
            studios[name].raise_()
            studios[name].activateWindow()
            return
        try:
            path = tpl_path(name)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không mở được biểu mẫu", file_error_message(exc))
            return
        dialog = studios[name] = TemplateStudioDialog(window, name)
        dialog.template_saved.connect(self._template_saved)
        try:
            item = self.issues.currentItem()
            if dialog.load_source(path):
                dialog.focus_issue(issue if issue is not None else item.data(Qt.ItemDataRole.UserRole) if item else None)
                dialog.exec()
        finally:
            studios.pop(name, None)
            dialog.deleteLater()

    def _template_saved(self, name):
        self.window._studio_template_saved(name)
        if name == self.name:
            self.refresh()


def show_template_details(window, name):
    if name in window.reports:
        dialog = TemplateDetailsDialog(window, name)
        dialog.exec()
        dialog.deleteLater()


def check_templates(window, *, all_templates=False):
    from src.services.placeholder_service import VariableResolver
    from src.services.template_validation_service import SCOPE, check_values

    names = list(window.reports) if all_templates else window.selected_templates()
    if not names and not all_templates and (current := window._current_template()):
        names = [current]
    if not names:
        QMessageBox.information(window, "Chưa chọn mẫu", "Chọn biểu mẫu hoặc nhấn F5 để cập nhật danh sách.")
        return
    if not window._validate_templates(names):
        return
    if len(names) == 1:
        show_template_details(window, names[0])
        return
    values = window._snapshot()[1]
    resolver = VariableResolver(values, declared=window.declared_fields(), registry=window.field_catalog)
    rules = window.store.active_validation()
    lines = [SCOPE]
    for name in names:
        required = window.field_catalog.required_names(rules.get(name, {}), window.reports[name].scoped_fields)
        lines.append(_report_text(name, check_values(window.reports[name], values, required, resolver=resolver,
                                                    preview_sources=True), required))
    message = "\n\n".join(lines)
    show_report(window, "Kiểm tra biểu mẫu", message,
                actions=(("Sao chép", lambda: QApplication.clipboard().setText(message)),))
