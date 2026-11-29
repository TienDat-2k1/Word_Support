"""Quản lý thư mục biểu mẫu và các nhóm (thư mục con của templates/)."""
import os
from pathlib import Path

from src.config import TEMPLATE_DIR
from src.services.template_validation_service import inspect_template, unreadable_report


def _files_in(folder, suffix):
    with os.scandir(folder) as entries:
        return sorted(entry.name for entry in entries if entry.name.lower().endswith(suffix)
                      and not entry.name.startswith("~$") and entry.is_file(follow_symlinks=False))


def _group_dirs():
    with os.scandir(TEMPLATE_DIR) as entries:
        return sorted(entry.name for entry in entries if not entry.name.startswith((".", "_"))
                      and entry.is_dir(follow_symlinks=False)
                      and Path(entry.path).resolve() == Path(TEMPLATE_DIR).resolve() / entry.name)


def list_templates():
    """Đường dẫn tương đối: 'Tên.docx' (không nhóm) hoặc 'Nhóm/Tên.docx'."""
    return _list_files(".docx")


def legacy_docs():
    """File .doc (Word cũ) nằm sẵn trong thư mục mẫu."""
    return _list_files(".doc")


def _list_files(suffix):
    os.makedirs(TEMPLATE_DIR, exist_ok=True)
    names = _files_in(TEMPLATE_DIR, suffix)
    for group in _group_dirs():
        names.extend(f"{group}/{filename}" for filename in _files_in(tpl_folder(group), suffix))
    return names


def tpl_folder(group=""):
    root = Path(TEMPLATE_DIR).resolve()
    if not group:
        return root
    if group.startswith((".", "_")) or any(c in group for c in "/\\:"):
        raise ValueError("Tên nhóm biểu mẫu không hợp lệ.")
    folder = root / group
    if folder.resolve() != folder or folder.is_symlink():
        raise ValueError("Nhóm biểu mẫu phải nằm trong thư mục Templates.")
    return folder


def tpl_path(rel):
    parts = rel.split("/")
    if len(parts) > 2 or any(not part or part in {".", ".."} or
                             any(c in part for c in "\\\\:") for part in parts):
        raise ValueError("Đường dẫn biểu mẫu không hợp lệ.")
    folder = tpl_folder(parts[0] if len(parts) == 2 else "")
    path = folder / parts[-1]
    if path.suffix.lower() != ".docx" or path.is_symlink() or not path.resolve().is_relative_to(folder):
        raise ValueError("Đường dẫn biểu mẫu phải trỏ đến file .docx trong Templates.")
    return path


def tpl_group(rel):
    return rel.split("/")[0] if "/" in rel else ""


def tpl_title(rel):
    return os.path.splitext(rel.split("/")[-1])[0]


def all_groups():
    return _group_dirs() if os.path.isdir(TEMPLATE_DIR) else []


def inspect_named_template(name):
    try:
        return inspect_template(tpl_path(name))
    except (OSError, ValueError) as exc:
        return unreadable_report(exc)


def scan_template_reports(previous, *, task=None):
    names = list_templates()
    legacy = legacy_docs()
    reports, cache = {}, {}
    for index, name in enumerate(names):
        if task is not None:
            task.checkpoint()
            task.report(index, len(names), f"Đang đọc {name}")
        try:
            path = tpl_path(name)
            stat = path.stat()
            version = stat.st_mtime_ns, stat.st_ctime_ns, stat.st_size
            cached = previous.get(name)
            report = cached[1] if cached and cached[0] == version else inspect_template(path)
            if report.readable:
                cache[name] = (version, report)
        except (OSError, ValueError) as exc:
            report = unreadable_report(exc)
        reports[name] = report
    if task is not None:
        task.checkpoint()
    return reports, cache, legacy
