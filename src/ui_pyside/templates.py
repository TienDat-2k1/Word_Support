"""Chọn nhóm, kiểm tra và cập nhật các tệp biểu mẫu."""
from pathlib import Path

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QFileDialog, QInputDialog, QMessageBox

from src.config import BACKUP_DIR
from src.services.task_service import TaskCancelled
from src.services.template_service import all_groups, tpl_folder, tpl_group, tpl_path
from src.ui_pyside.messages import show_report
from src.utils.file_utils import file_error_message, reserve_path, safe_filename


def _group(window, current=""):
    choices = ["", *all_groups()]
    value, accepted = QInputDialog.getItem(window, "Nhóm biểu mẫu",
                                          "Chọn hoặc nhập nhóm. Để trống để lưu ở thư mục chính.",
                                          choices, choices.index(current) if current in choices else 0, True)
    if not accepted:
        return None
    value = value.strip()
    if value and safe_filename(value) != value:
        raise ValueError("Tên nhóm không hợp lệ.")
    return value


def _name(group, filename):
    return f"{group}/{filename}" if group else filename


def add_templates(window):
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


def open_template_folder(window):
    try:
        folder = tpl_folder()
        folder.mkdir(parents=True, exist_ok=True)
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder))):
            raise OSError("Không mở được thư mục trong trình quản lý tệp.")
    except OSError as exc:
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


def open_template(window, name):
    if not name:
        return
    try:
        path = tpl_path(name)
        if not path.is_file() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            raise OSError("Kiểm tra lại tệp và ứng dụng Word trên máy.")
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không mở được mẫu", file_error_message(exc))


def check_templates(window):
    from src.services.export_service import check_export
    from src.services.template_validation_service import SCOPE

    names = window.selected_templates() or list(window.reports)
    if not names:
        QMessageBox.information(window, "Chưa có mẫu", "Thêm một tệp Word để kiểm tra.")
        return
    try:
        reports = window._run_task("Đang kiểm tra biểu mẫu…", check_export, names, window._snapshot()[1],
                                   window.store.template_required_fields, window.report_cache)
    except TaskCancelled:
        return
    lines = [SCOPE, ""]
    for name, report in reports.items():
        lines.append(name)
        lines.extend(f"  {'Lỗi' if issue.error else 'Lưu ý'} · {issue.location} — {issue.message}"
                     for issue in report.issues)
        lines.extend(f"  Bắt buộc · {issue.location} — {issue.message}" for issue in report.required_issues)
        optional = [field for field in report.missing if field not in window.store.template_required_fields.get(name, ())]
        if optional:
            lines.append("  Trường trống — " + ", ".join(optional))
        if not report.issues and not report.missing and not report.required_issues:
            lines.append("  Hợp lệ")
        lines.append("")
    show_report(window, "Kiểm tra biểu mẫu", "\n".join(lines))
