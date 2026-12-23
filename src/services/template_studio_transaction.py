"""Phục hồi lần lưu Studio bị gián đoạn giữa DOCX và kho cấu hình."""
import json
import os
from contextlib import contextmanager, suppress
from dataclasses import dataclass
from pathlib import Path
from shutil import copyfileobj
from zipfile import ZipFile

from src.services.storage_service import Store
from src.services.template_service import tpl_path
from src.utils.file_utils import file_digest, staged_file, write_lock


def _journal_path(store_path):
    return Path(store_path).with_name(".template-studio-pending.json")


@dataclass(frozen=True)
class TemplateSave:
    store: Store
    name: str
    before: dict
    after: dict

    @contextmanager
    def lock(self):
        path = _journal_path(self.store.path)
        path.parent.mkdir(parents=True, exist_ok=True)
        with write_lock(path, temporary=True):
            if path.exists():
                raise ValueError("Còn lần lưu đang chờ khôi phục. Hãy mở lại Word Support.")
            if self.store.template_settings(self.name) != self.before:
                raise ValueError("Cấu hình biểu mẫu đã thay đổi. Hãy mở lại biểu mẫu.")
            self.store.verify_records_current()
            yield

    def begin(self, original, staging, backup, digest):
        data = {
            "name": self.name,
            "old_digest": original.digest if original else None,
            "new_digest": digest,
            "before": self.before,
            "after": self.after,
            "backup": backup.name if backup else None,
            "staging": staging.name,
        }
        with staged_file(_journal_path(self.store.path)) as path, path.open("w", encoding="utf-8") as stream:
            json.dump(data, stream, ensure_ascii=False)
            stream.flush()
            os.fsync(stream.fileno())

    def save(self):
        self.store.save_template_settings(self.name, self.after, expected=self.before)

    def finish(self):
        # Nếu hệ thống giữ nhật ký, lần khởi động sau có thể xác nhận trạng thái đã lưu.
        with suppress(OSError):
            _journal_path(self.store.path).unlink(missing_ok=True)


def _digest(path):
    try:
        with path.open("rb") as stream:
            return file_digest(stream)
    except FileNotFoundError:
        return None


def _local_child(directory, name):
    if not isinstance(name, str) or Path(name).name != name or name in ("", ".", ".."):
        raise ValueError("Đường dẫn trong nhật ký lưu biểu mẫu không hợp lệ.")
    child = directory / name
    if child.resolve() != child:
        raise ValueError("Đường dẫn trong nhật ký lưu biểu mẫu đã thay đổi.")
    return child


def recover_pending_template(store_path, backup_root):
    """Hoàn tất hoặc hoàn tác giao dịch trước khi ứng dụng nạp thư viện."""
    journal = _journal_path(store_path)
    if not journal.exists():
        return False
    with write_lock(journal, temporary=True):
        if not journal.exists():
            return False
        record = json.loads(journal.read_text(encoding="utf-8"))
        name = record["name"]
        target = tpl_path(name)
        old_digest, new_digest = record["old_digest"], record["new_digest"]
        staged = _local_child(target.parent, record["staging"])
        if not staged.name.startswith(".word-support-") or staged.suffix != ".tmp":
            raise ValueError("Tệp tạm trong nhật ký lưu biểu mẫu không hợp lệ.")
        with write_lock(target, temporary=True):
            store = Store(store_path)
            store.verify_records_current()
            settings = store.template_settings(name)
            actual = _digest(target)
            if settings == record["after"] and actual == new_digest:
                pass
            elif settings == record["before"] and actual in (old_digest, new_digest):
                if actual != old_digest:
                    if old_digest is None:
                        store.verify_records_current()
                        target.unlink()
                    else:
                        directory = Path(backup_root).resolve() / name
                        backup = _local_child(directory, record["backup"])
                        with ZipFile(backup) as archive, staged_file(target) as path:
                            with archive.open("template.docx") as saved, path.open("wb") as output:
                                copyfileobj(saved, output)
                                output.flush()
                                os.fsync(output.fileno())
                            if _digest(path) != old_digest or _digest(target) != actual:
                                raise ValueError("Tài liệu hoặc bản sao lưu đã thay đổi khi khôi phục.")
                            store.verify_records_current()
            else:
                raise ValueError(f"Không thể xác định phiên bản nhất quán của {name}. Giữ lại {journal}.")
            with suppress(OSError):
                staged.unlink(missing_ok=True)
            journal.unlink()
    return True
