"""Chọn nhóm, kiểm tra và cập nhật các tệp biểu mẫu."""
import shutil
from pathlib import Path

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QFileDialog, QInputDialog, QMessageBox

from src.services.converter_service import convert_doc_to_docx
from src.services.export_service import check_export
from src.services.task_service import TaskCancelled
from src.services.template_service import all_groups, tpl_folder, tpl_group, tpl_path
from src.services.template_validation_service import SCOPE, inspect_template
from src.ui_pyside.import_dialog import show_report
from src.utils.file_utils import reserve_path, safe_filename, staged_file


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


def _check_add(source):
    report = inspect_template(source)
    if not report.readable:
        raise ValueError(report.errors[0].message)
    return report


def _copy_template(window, source, target):
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        if target.samefile(source):
            return True
        buttons = QMessageBox.StandardButton
        chosen = QMessageBox.question(window, "Tệp cùng tên", f"Thay mẫu “{target.name}” bằng tệp vừa chọn?",
                                      buttons.Yes | buttons.No, buttons.No)
        if chosen != buttons.Yes:
            return False
        with staged_file(target) as temporary:
            shutil.copyfile(source, temporary)
        return True
    with reserve_path(target.parent, target.name) as reserved:
        if reserved.name != target.name:
            raise FileExistsError("Một phiên khác đã thêm mẫu cùng tên. Hãy làm mới rồi thử lại.")
        with staged_file(reserved) as temporary:
            shutil.copyfile(source, temporary)
    return True


def add_templates(window):
    paths, _ = QFileDialog.getOpenFileNames(window, "Thêm biểu mẫu Word", "", "Word (*.docx *.doc)")
    if not paths:
        return
    try:
        group = _group(window)
        if group is None:
            return
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không mở được nhóm", str(exc))
        return
    added, warnings = [], []
    for filename in paths:
        temporary = None
        try:
            source = Path(filename)
            if source.suffix.lower() == ".doc":
                source = Path(window._run_task("Đang chuyển DOC sang DOCX…", convert_doc_to_docx,
                                               source, cancellable=False))
                temporary = source.parent
            name = _name(group, source.name)
            report = window._run_task("Đang đọc mẫu Word…", _check_add, source, cancellable=False)
            if _copy_template(window, source, tpl_path(name)):
                added.append(name)
                if report.issues:
                    warnings.append(name)
        except (OSError, RuntimeError, ValueError) as exc:
            QMessageBox.warning(window, "Không thêm được biểu mẫu", f"{Path(filename).name}\n{exc}")
        finally:
            if temporary is not None:
                shutil.rmtree(temporary, ignore_errors=True)
    if added:
        window.refresh_templates([*window.selected_templates(), *added])
        window.statusBar().showMessage(f"Đã thêm {len(added)} mẫu")
    if warnings:
        QMessageBox.information(window, "Có lưu ý về mẫu",
                                "Dùng Kiểm tra biểu mẫu để xem chi tiết.\n" + "\n".join(warnings))


def _clear_group(group):
    if group:
        try:
            tpl_folder(group).rmdir()
        except OSError:
            pass


def move_template(window, name):
    if not name:
        return
    old = tpl_group(name)
    rule_error = None
    try:
        group = _group(window, old)
        if group is None or group == old:
            return
        renamed = _name(group, name.split("/")[-1])
        source, target = tpl_path(name), tpl_path(renamed)
        target.parent.mkdir(parents=True, exist_ok=True)
        if target.exists():
            raise FileExistsError("Nhóm đích đã có mẫu cùng tên.")
        with reserve_path(target.parent, target.name) as reserved:
            if reserved.name != target.name:
                raise FileExistsError("Nhóm đích vừa nhận mẫu cùng tên.")
            source.replace(reserved)
            rules = window.store.template_required_fields.copy()
            if name in rules:
                rules[renamed] = rules.pop(name)
                try:
                    window.store.save_required_fields(rules)
                except (OSError, ValueError) as exc:
                    rule_error = str(exc)
                    try:
                        reserved.rename(source)
                    except OSError as error:
                        rule_error += f"\nTệp đang ở {reserved}. Không thể chuyển lại. {error}"
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không chuyển được mẫu", str(exc))
        return
    if rule_error is not None:
        QMessageBox.warning(window, "Không chuyển được cấu hình trường bắt buộc", rule_error)
        window.refresh_templates()
        return
    _clear_group(old)
    window.refresh_templates([renamed if item == name else item for item in window.selected_templates()])


def remove_template(window, name):
    if not name:
        return
    buttons = QMessageBox.StandardButton
    message = f"Xóa vĩnh viễn mẫu “{name}”?"
    linked = sum(name in paths for paths in window.store.template_sets.values())
    if linked:
        message += f"\nMẫu này thuộc {linked} bộ. Cần sửa các bộ đó trước khi xuất lại."
    answer = QMessageBox.question(window, "Xóa biểu mẫu", message, buttons.Yes | buttons.No, buttons.No)
    if answer != buttons.Yes:
        return
    try:
        tpl_path(name).unlink()
        _clear_group(tpl_group(name))
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không xóa được mẫu", str(exc))
        return
    window.refresh_templates([item for item in window.selected_templates() if item != name])
    window.statusBar().showMessage(f"Đã xóa mẫu “{name}”")


def open_template(window, name):
    if not name:
        return
    try:
        path = tpl_path(name)
        if not path.is_file() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            raise OSError("Kiểm tra lại tệp và ứng dụng Word trên máy.")
    except (OSError, ValueError) as exc:
        QMessageBox.warning(window, "Không mở được mẫu", str(exc))


def check_templates(window):
    names = window.selected_templates() or list(window.reports)
    if not names:
        QMessageBox.information(window, "Chưa có mẫu", "Thêm một tệp Word để kiểm tra.")
        return
    try:
        reports = window._run_task("Đang kiểm tra biểu mẫu…", check_export, names, window._snapshot()[1],
                                   window.store.template_required_fields)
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
