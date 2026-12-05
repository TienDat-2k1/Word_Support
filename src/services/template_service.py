"""Quản lý thư mục biểu mẫu và các nhóm (thư mục con của templates/)."""
import os
from pathlib import Path

from src.config import TEMPLATE_DIR


def _files_in(folder, suffixes):
    with os.scandir(folder) as entries:
        return sorted(entry.name for entry in entries if entry.name.lower().endswith(suffixes)
                      and not entry.name.startswith("~$") and entry.is_file(follow_symlinks=False))


def _group_dirs():
    root = Path(TEMPLATE_DIR).resolve()
    with os.scandir(TEMPLATE_DIR) as entries:
        return sorted(entry.name for entry in entries if not entry.name.startswith((".", "_"))
                      and entry.is_dir(follow_symlinks=False)
                      and Path(entry.path).resolve() == root / entry.name)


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


def tpl_path(rel, *, folders=None):
    parts = rel.split("/")
    if len(parts) > 2 or any(not part or part in {".", ".."} or
                             any(c in part for c in "\\\\:") for part in parts):
        raise ValueError("Đường dẫn biểu mẫu không hợp lệ.")
    group = parts[0] if len(parts) == 2 else ""
    if folders is None:
        folder = tpl_folder(group)
    else:
        folder = folders.get(group)
        if folder is None:
            folder = folders[group] = tpl_folder(group)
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


def _read_report(name, previous, folders=None):
    from src.services.template_validation_service import inspect_template, unreadable_report

    try:
        path = tpl_path(name, folders=folders)
        if previous is None:
            return inspect_template(path), None
        stat = path.stat()
        version = stat.st_dev, stat.st_ino, stat.st_mtime_ns, stat.st_ctime_ns, stat.st_size
        cached = previous.get(name)
        report = cached[1] if cached and cached[0] == version else inspect_template(path)
        return report, version
    except (OSError, ValueError) as exc:
        return unreadable_report(exc), None


def inspect_named_template(name, previous=None):
    return _read_report(name, previous)[0]


def scan_template_reports(previous, *, task=None):
    files = _list_files((".doc", ".docx"))
    names = [name for name in files if name.lower().endswith(".docx")]
    legacy = [name for name in files if name.lower().endswith(".doc")]
    reports, cache, folders = {}, {}, {}
    for index, name in enumerate(names):
        if task is not None:
            task.checkpoint()
            task.report(index, len(names), f"Đang đọc mẫu {index + 1}/{len(names)}")
        report, version = _read_report(name, previous, folders)
        if report.readable:
            cache[name] = (version, report)
        reports[name] = report
    if task is not None:
        task.checkpoint()
        task.report(len(names), len(names), "Đã đọc danh sách biểu mẫu")
    return reports, cache, legacy
