"""Quét thư mục biểu mẫu và quản lý kết quả kiểm tra theo đường dẫn tương đối."""
import os
import stat
from pathlib import Path

from src.config import TEMPLATE_DIR
from src.services.field_catalog_service import is_field_catalog
from src.utils.file_utils import MAX_OFFICE_BYTES, file_digest


def _is_reparse(info):
    return bool(getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT)


def iter_template_folders(root, *, task=None):
    """Duyệt cây thật theo thứ tự tên, kể cả các thư mục rỗng."""
    pending = [root]
    while pending:
        if task is not None:
            task.checkpoint()
        folder = pending.pop()
        with os.scandir(folder) as entries:
            entries = sorted(entries, key=lambda entry: entry.name)
        children, files = [], []
        for entry in entries:
            if task is not None:
                task.checkpoint()
            if entry.is_symlink() or entry.is_junction():
                continue
            if entry.is_dir(follow_symlinks=False):
                children.append(Path(entry.path))
            elif (not entry.name.startswith("~$") and entry.name.lower().endswith((".doc", ".docx"))
                  and entry.is_file(follow_symlinks=False)):
                files.append(Path(entry.path))
        yield folder, files
        pending.extend(reversed(children))


def _discover_templates(task=None):
    root = tpl_folder()
    root.mkdir(parents=True, exist_ok=True)
    folders, names, legacy = [], [], []
    if task is not None:
        task.report(0, None, "Đang quét thư mục biểu mẫu…")
    for folder, files in iter_template_folders(root, task=task):
        if folder != root:
            folders.append(folder.relative_to(root).as_posix())
        for path in files:
            relative = path.relative_to(root).as_posix()
            if is_field_catalog(relative):
                continue
            target = names if path.suffix.lower() == ".docx" else legacy
            target.append(relative)
    return folders, names, legacy


def list_templates():
    return _discover_templates()[1]


def legacy_docs():
    return _discover_templates()[2]


def pending_legacy_templates(legacy, docx):
    """Return the source and destination of each DOC that has no DOCX sibling."""
    existing = {name.casefold() for name in docx}
    pending = []
    for name in legacy:
        target = Path(name).with_suffix(".docx").as_posix()
        if target.casefold() not in existing and not is_field_catalog(target):
            pending.append((name, target))
    return pending


def scan_pending_legacy_templates(*, task=None):
    _, docx, legacy = _discover_templates(task)
    return pending_legacy_templates(legacy, docx)


def _valid_parts(path):
    return all(part not in {"", ".", ".."} and not any(c in part for c in "\\:\x00")
               for part in path.split("/"))


def valid_template_path(path):
    return isinstance(path, str) and path.lower().endswith(".docx") and _valid_parts(path)


def _local_path(path):
    if path.resolve() != path or (path.exists() and _is_reparse(path.lstat())):
        raise ValueError("Đường dẫn biểu mẫu phải nằm trong thư mục Templates.")
    return path


def tpl_folder(group=""):
    root = Path(TEMPLATE_DIR).resolve()
    if not group:
        return root
    if not _valid_parts(group):
        raise ValueError("Tên nhóm biểu mẫu không hợp lệ.")
    return _local_path(root / group)


def tpl_path(rel):
    return _template_path(rel)


def legacy_tpl_path(rel):
    if not rel.lower().endswith(".doc") or not _valid_parts(rel) or is_field_catalog(rel):
        raise ValueError("Đường dẫn biểu mẫu phải trỏ đến tệp DOC trong Templates.")
    return _local_path(tpl_folder() / rel)


def _template_path(rel, root=None):
    if not valid_template_path(rel) or is_field_catalog(rel):
        raise ValueError("Đường dẫn biểu mẫu phải trỏ đến file .docx trong Templates.")
    return _local_path((root if root is not None else tpl_folder()) / rel)


def template_digests(names, *, task=None):
    """Đọc phiên bản nội dung theo thứ tự mẫu, báo None nếu tệp không đọc được."""
    result = {}
    for index, name in enumerate(names):
        if task is not None:
            task.checkpoint()
            task.report(index, len(names), f"Đang đối chiếu mẫu {index + 1}/{len(names)}")
        try:
            with tpl_path(name).open("rb") as stream:
                result[name] = file_digest(stream) if os.fstat(stream.fileno()).st_size <= MAX_OFFICE_BYTES else None
        except (OSError, ValueError):
            result[name] = None
    if task is not None:
        task.checkpoint()
    return result


def tpl_group(rel):
    return rel.rpartition("/")[0]


def tpl_title(rel):
    return os.path.splitext(rel.rsplit("/", 1)[-1])[0]


def all_groups():
    return _discover_templates()[0] if os.path.isdir(TEMPLATE_DIR) else []


def _read_report(name, previous, *, root=None, cached_only=False):
    from src.services.template_validation_service import TemplateReport, inspect_template, unreadable_report

    try:
        path = _template_path(name, root)
        info = path.stat()
        version = info.st_dev, info.st_ino, info.st_mtime_ns, info.st_ctime_ns, info.st_size
        cached = previous.get(name)
        if cached and cached[0] == version:
            return cached[1], version
        if cached_only:
            return TemplateReport(checked=False), None
        return inspect_template(path), version
    except (OSError, ValueError) as exc:
        return unreadable_report(exc), None


def inspect_named_template(name, previous=None, *, root=None):
    return _read_report(name, previous or {}, root=root)[0]


def _read_reports(names, previous, task, *, cached_only=False):
    reports, cache = {}, {}
    try:
        root = tpl_folder()
    except OSError:
        root = None  # Let _read_report return the per-template error.
    for index, name in enumerate(names):
        if task is not None:
            task.checkpoint()
            if not cached_only:
                task.report(index, len(names), f"Đang kiểm tra mẫu {index + 1}/{len(names)}")
        report, version = _read_report(name, previous, root=root, cached_only=cached_only)
        if version is not None and not report.retryable:
            cache[name] = (version, report)
        reports[name] = report
    if task is not None:
        task.checkpoint()
        task.report(len(names), len(names), "Đã đọc danh sách biểu mẫu")
    return reports, cache


def load_template_catalog(previous, *, task=None):
    folders, names, legacy = _discover_templates(task)
    reports, cache = _read_reports(names, previous, task, cached_only=True)
    return folders, reports, cache, legacy


def load_workspace_templates(previous, *, task=None):
    from src.services.field_catalog_service import read_field_catalog

    templates = load_template_catalog(previous, task=task)
    return (*templates, read_field_catalog(tpl_folder(), task=task, legacy=False))


def validate_templates(names, previous, *, task=None):
    return _read_reports(names, previous, task)


def scan_template_reports(previous, *, task=None):
    _, names, legacy = _discover_templates(task)
    reports, cache = validate_templates(names, previous, task=task)
    return reports, cache, legacy
