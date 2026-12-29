"""Tạo, kiểm tra và khôi phục bản sao lưu Word Support."""
import hashlib
import json
import os
import stat
import unicodedata
import zlib
from dataclasses import dataclass
from datetime import datetime, timezone
from itertools import islice
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from src.config import DATA_FILENAME, LEGACY_DATA_FILENAME, TEMPLATE_FOLDER
from src.services.storage_service import decode_data
from src.services.field_catalog_service import is_field_catalog
from src.services.field_registry import REGISTRY_PATH, decode_registry
from src.services.form_layout import FORMS_PATH, decode_library
from src.services.template_service import iter_template_folders
from src.utils.file_utils import reserve_path, safe_filename, staged_file

BACKUP_EXTENSION = ".wsbackup"
FORMAT_VERSION = 1
MANIFEST = "manifest.json"
MAX_FILES = 4096
MAX_MANIFEST_BYTES = 1024 * 1024
MAX_FILE_BYTES = 128 * 1024 * 1024
MAX_BACKUP_BYTES = 1024 * 1024 * 1024
CHUNK = 1024 * 1024


class BackupError(ValueError):
    """Bản sao lưu hoặc thư mục đích không đáp ứng yêu cầu khôi phục."""


@dataclass(frozen=True)
class Entry:
    path: str
    size: int
    sha256: str


@dataclass(frozen=True)
class BackupPreview:
    version: int
    created_at: str
    records: int
    selections: int
    entries: tuple[Entry, ...]
    cases: int = 0
    participants: int = 0

    @property
    def templates(self):
        prefix = TEMPLATE_FOLDER + "/"
        return sum(entry.path.startswith(prefix) and not is_field_catalog(entry.path.removeprefix(prefix))
                   for entry in self.entries)


def _source_info(path):
    info = path.lstat()
    reparse = getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
    return (info, reparse)


def _templates(root, *, task=None):
    if not root.exists():
        return
    info, reparse = _source_info(root)
    if reparse or not stat.S_ISDIR(info.st_mode):
        raise BackupError("Thư mục Templates phải là thư mục cục bộ.")
    for _, files in iter_template_folders(root, task=task):
        for path in files:
            info, reparse = _source_info(path)
            if not reparse and stat.S_ISREG(info.st_mode):
                yield path


def _safe_archive_name(name):
    if name in {DATA_FILENAME, REGISTRY_PATH, FORMS_PATH}:
        return
    parts = name.split("/")
    if (len(parts) < 2 or parts[0] != TEMPLATE_FOLDER
            or not all((clean := part.lstrip(" .")) and safe_filename(clean) == clean for part in parts)
            or parts[-1].startswith("~$")
            or PurePosixPath(parts[-1]).suffix.lower() not in {".doc", ".docx"}):
        raise BackupError("Bản sao lưu chứa đường dẫn không hợp lệ.")


def _source_data(root):
    for filename in (DATA_FILENAME, LEGACY_DATA_FILENAME):
        path = root / filename
        try:
            info, reparse = _source_info(path)
        except FileNotFoundError:
            continue
        if reparse or not stat.S_ISREG(info.st_mode):
            raise BackupError(f"Tệp {filename} phải là tệp cục bộ.")
        with path.open("rb") as stream:
            raw = stream.read(MAX_FILE_BYTES + 1)
        if len(raw) > MAX_FILE_BYTES:
            raise BackupError(f"Tệp {filename} vượt giới hạn sao lưu.")
        try:
            decode_data(raw)
        except (ValueError, RecursionError) as exc:
            raise BackupError(f"Tệp {filename} hỏng. Hãy giữ nguyên tệp để đối chiếu.") from exc
        return raw
    return b"{}"


def _configuration_files(root):
    resolved_root = root.resolve()
    for relative in (REGISTRY_PATH, FORMS_PATH):
        path = root / relative
        try:
            info, reparse = _source_info(path)
        except FileNotFoundError:
            continue
        if reparse or not stat.S_ISREG(info.st_mode) or path.resolve() != resolved_root / relative:
            raise BackupError(f"Tệp cấu hình {relative} phải nằm trong kho làm việc.")
        yield path


def _copy_entry(source, output, max_size, task):
    digest = hashlib.sha256()
    total = 0
    while chunk := source.read(CHUNK):
        if task is not None:
            task.checkpoint()
        total += len(chunk)
        if total > max_size:
            raise BackupError("Tệp vượt giới hạn kích thước khai báo hoặc giới hạn sao lưu.")
        digest.update(chunk)
        if output is not None:
            output.write(chunk)
    return total, digest.hexdigest()


def _write_template(archive, path, name, limit, task):
    _safe_archive_name(name)
    with path.open("rb") as source, archive.open(name, "w") as output:
        before = os.fstat(source.fileno())
        size, checksum = _copy_entry(source, output, min(limit, MAX_FILE_BYTES), task)
        after = os.fstat(source.fileno())
    if before.st_size != size or after.st_size != size or before.st_mtime_ns != after.st_mtime_ns:
        raise BackupError(f"Biểu mẫu {path.name} đã thay đổi trong lúc sao lưu. Hãy thử lại.")
    return {"path": name, "size": size, "sha256": checksum}


def create_backup(work_dir, output, *, task=None):
    """Chụp hồ sơ đã ghi và mẫu Word. Trả về đường dẫn bản sao đã kiểm tra."""
    root, target = Path(work_dir), Path(output)
    if target.suffix.lower() != BACKUP_EXTENSION:
        raise BackupError(f"Bản sao lưu cần có đuôi {BACKUP_EXTENSION}.")
    if task is not None:
        task.checkpoint()
    templates = list(islice(_templates(root / TEMPLATE_FOLDER, task=task), MAX_FILES))
    files = [*templates, *_configuration_files(root)]
    if len(files) >= MAX_FILES:
        raise BackupError("Bản sao lưu vượt giới hạn số tệp.")
    raw = _source_data(root)
    total = len(raw)
    entries = [{"path": DATA_FILENAME, "size": total, "sha256": hashlib.sha256(raw).hexdigest()}]
    with reserve_path(target.parent, target.name) as reserved:
        with staged_file(reserved) as staging:
            with ZipFile(staging, "w", compression=ZIP_DEFLATED) as archive:
                if task is not None:
                    task.checkpoint()
                    task.report(0, len(templates) + 1, "Đang sao lưu hồ sơ…")
                archive.writestr(DATA_FILENAME, raw)
                for index, path in enumerate(files, 1):
                    if task is not None:
                        task.checkpoint()
                        task.report(index, len(files) + 1, f"Đang sao lưu tệp {index}/{len(files)}")
                    name = path.relative_to(root).as_posix()
                    entry = _write_template(archive, path, name, MAX_BACKUP_BYTES - total, task)
                    entries.append(entry)
                    total += entry["size"]
                manifest = {
                    "version": FORMAT_VERSION,
                    "created_at": datetime.now(timezone.utc).isoformat(),
                    "files": entries,
                }
                archive.writestr(MANIFEST, json.dumps(manifest, ensure_ascii=False).encode("utf-8"))
            preview_backup(staging, task=task)
    return reserved


def _manifest_entries(archive):
    infos = archive.infolist()
    if (len(infos) > MAX_FILES + 1
            or sum(info.file_size for info in infos if info.filename != MANIFEST) > MAX_BACKUP_BYTES):
        raise BackupError("Bản sao lưu vượt giới hạn kích thước hoặc số tệp.")
    members = {}
    spellings = {}
    for info in infos:
        name = info.filename
        if (name != info.orig_filename or name in members or info.is_dir()
                or stat.S_ISLNK(info.external_attr >> 16)):
            raise BackupError("Bản sao lưu chứa mục trùng hoặc kiểu tệp không hợp lệ.")
        members[name] = info
        if name == MANIFEST:
            continue
        _safe_archive_name(name)
        parts = name.split("/")
        for position in range(1, len(parts) + 1):
            prefix = "/".join(parts[:position])
            key = unicodedata.normalize("NFC", prefix).casefold()
            if spellings.setdefault(key, prefix) != prefix:
                raise BackupError("Bản sao lưu chứa đường dẫn xung đột trên Windows.")
        if info.file_size > MAX_FILE_BYTES:
            raise BackupError("Một tệp trong bản sao lưu vượt giới hạn kích thước.")

    manifest_info = members.pop(MANIFEST, None)
    if manifest_info is None or manifest_info.file_size > MAX_MANIFEST_BYTES:
        raise BackupError("Thiếu danh mục sao lưu hợp lệ.")
    manifest = json.loads(archive.read(manifest_info).decode("utf-8"))
    if (not isinstance(manifest, dict)
            or type(manifest.get("version")) is not int
            or manifest["version"] != FORMAT_VERSION):
        raise BackupError("Phiên bản bản sao lưu chưa được hỗ trợ.")
    created_at = manifest.get("created_at")
    if not isinstance(created_at, str) or datetime.fromisoformat(created_at).utcoffset() is None:
        raise BackupError("Ngày tạo bản sao lưu không hợp lệ.")
    items = manifest.get("files")
    if not isinstance(items, list) or len(items) != len(members) or DATA_FILENAME not in members:
        raise BackupError("Danh mục sao lưu không khớp với các tệp bên trong.")
    entries = []
    unmatched = set(members)
    for item in items:
        if not isinstance(item, dict):
            raise BackupError("Một mục trong danh mục sao lưu không hợp lệ.")
        name, size, checksum = item.get("path"), item.get("size"), item.get("sha256")
        if (not isinstance(name, str) or name not in unmatched or type(size) is not int
                or size != members[name].file_size or not isinstance(checksum, str)
                or len(checksum) != 64 or any(c not in "0123456789abcdef" for c in checksum)):
            raise BackupError("Kích thước hoặc mã SHA-256 trong danh mục không hợp lệ.")
        entries.append(Entry(name, size, checksum))
        unmatched.remove(name)
    return created_at, tuple(sorted(entries, key=lambda entry: entry.path))


def _read_backup(path, staging=None, expected=None, *, task=None):
    try:
        if task is not None:
            task.checkpoint()
        with Path(path).open("rb") as stream:
            if os.fstat(stream.fileno()).st_size > MAX_BACKUP_BYTES + MAX_MANIFEST_BYTES:
                raise BackupError("Tệp bản sao lưu vượt giới hạn kích thước.")
            with ZipFile(stream) as archive:
                created_at, entries = _manifest_entries(archive)
                data = archive.read(DATA_FILENAME)
                payload = decode_data(data)
                if REGISTRY_PATH in archive.namelist():
                    decode_registry(archive.read(REGISTRY_PATH))
                if FORMS_PATH in archive.namelist():
                    decode_library(archive.read(FORMS_PATH))
                cases = payload.get("cases", {})
                preview = BackupPreview(FORMAT_VERSION, created_at, len(payload.get("records", [])),
                                        len(payload.get("ticked", [])), entries, len(cases),
                                        sum(len(case["participants"]) for case in cases.values()))
                if expected is not None and preview != expected:
                    raise BackupError("Bản sao lưu đã thay đổi sau khi xem trước. Hãy kiểm tra lại.")

                operation = "Đang kiểm tra" if staging is None else "Đang khôi phục"
                for index, entry in enumerate(entries):
                    if task is not None:
                        task.checkpoint()
                        task.report(index, len(entries), f"{operation} tệp {index + 1}/{len(entries)}")
                    with archive.open(entry.path) as item:
                        if staging is None:
                            size, checksum = _copy_entry(item, None, entry.size, task)
                        else:
                            destination = staging.joinpath(*entry.path.split("/"))
                            destination.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
                            with destination.open("xb") as output:
                                size, checksum = _copy_entry(item, output, entry.size, task)
                    if size != entry.size or checksum != entry.sha256:
                        raise BackupError("Mã kiểm tra SHA-256 không khớp với danh mục sao lưu.")
                if task is not None:
                    task.checkpoint()
                return preview
    except BackupError:
        raise
    except (BadZipFile, ValueError, RuntimeError, EOFError, TypeError, KeyError, AttributeError, zlib.error) as exc:
        raise BackupError("Bản sao lưu hỏng hoặc có định dạng không hợp lệ.") from exc


def preview_backup(path, *, task=None):
    """Xác minh toàn vẹn mà không ghi dữ liệu ra đĩa."""
    return _read_backup(path, task=task)


def restore_backup(path, destination, expected, *, task=None):
    """Khôi phục vào thư mục mới sau khi xác minh lại bản đã xem trước."""
    if not isinstance(expected, BackupPreview):
        raise BackupError("Hãy xem trước và kiểm tra bản sao lưu trước khi khôi phục.")
    target = Path(destination)
    if safe_filename(target.name) != target.name:
        raise BackupError("Tên thư mục đích không hợp lệ.")
    if target.exists() or target.is_symlink():
        raise BackupError("Hãy chọn tên thư mục mới. Dữ liệu hiện hành được giữ nguyên.")
    with TemporaryDirectory(prefix=".word-support-restore-", dir=target.parent) as temporary:
        staging = Path(temporary) / "payload"
        staging.mkdir(mode=0o700)
        (staging / TEMPLATE_FOLDER).mkdir(mode=0o700)
        _read_backup(path, staging, expected, task=task)
        if target.exists() or target.is_symlink():
            raise BackupError("Thư mục đích vừa được tạo. Hãy chọn tên khác.")
        if task is not None:
            task.checkpoint()
        staging.rename(target)
    return target
