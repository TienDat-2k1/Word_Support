"""Lưu hồ sơ, lịch sử nhập (để gợi ý), lựa chọn lần trước."""
import hashlib
import json
import os
import tempfile
from contextlib import contextmanager
from dataclasses import dataclass
from itertools import chain
from pathlib import Path

from src.config import DATA_FILE, LEGACY_DATA_FILENAME
from src.utils.file_utils import reserve_path, staged_file
from src.utils.text_utils import fold


# Cách xử lý khi tên hồ sơ nhập vào trùng với hồ sơ đã có
DUP_SKIP = "skip"        # bỏ qua
DUP_UPDATE = "update"    # cập nhật hồ sơ cũ (ghi đè các trường có trong file, giữ nguyên trường khác)
DUP_RENAME = "rename"    # giữ cả hai: hồ sơ mới đổi tên thành "Tên (2)", "Tên (3)"...


class ImportConflict(OSError):
    """Dữ liệu đã thay đổi sau khi lập kế hoạch nhập."""


@dataclass(frozen=True)
class ImportRow:
    source_name: str
    values: tuple[tuple[str, str], ...]
    action: str
    target_name: str


@dataclass(frozen=True)
class ImportBatch:
    revision: tuple[bytes | None, bytes | None]
    rows: tuple[ImportRow, ...]

    @property
    def updated_names(self):
        return {row.target_name for row in self.rows if row.action == "update"}


def plan_import(existing_names, records, mode):
    """Lập kế hoạch nhập, theo đúng thứ tự dòng. Trả về list[(hành động, tên cuối cùng)]
    với hành động: add | skip | update | rename. Trùng trong cùng lô cũng được coi là trùng."""
    names = set(existing_names)
    out = []
    next_suffix = {}
    for rec in records:
        n = rec["name"]
        if n not in names:
            out.append(("add", n))
            names.add(n)
        elif mode == DUP_UPDATE:
            out.append(("update", n))
        elif mode == DUP_RENAME:
            k = next_suffix.get(n, 2)
            while f"{n} ({k})" in names:
                k += 1
            new = f"{n} ({k})"
            names.add(new)
            next_suffix[n] = k + 1
            out.append(("rename", new))
        else:
            out.append(("skip", n))
    return out


def _fingerprint(raw):
    return hashlib.sha256(raw).digest() if raw is not None else None


def _read_bytes(path):
    try:
        return path.read_bytes()
    except FileNotFoundError:
        return None


@contextmanager
def _write_lock(path):
    """Khóa giữa các tiến trình. Hệ điều hành nhả khóa khi tiến trình thoát."""
    with open(str(path) + ".lock", "a+b") as lock:
        if os.name == "nt":
            import msvcrt

            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(lock.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield


def _valid_data(data):
    def strings(items):
        return isinstance(items, list) and all(isinstance(x, str) for x in items)

    def string_map(items):
        return isinstance(items, dict) and all(isinstance(v, str) for v in items.values())

    if not isinstance(data, dict):
        return False
    records = data.get("records", [])
    history = data.get("history", {})
    return (
        isinstance(records, list)
        and all(isinstance(r, dict) and isinstance(r.get("name"), str)
                and string_map(r.get("values")) for r in records)
        and isinstance(history, dict) and all(strings(v) for v in history.values())
        and strings(data.get("ticked", []))
        and isinstance(data.get("out_dir", ""), str)
        and string_map(data.get("aliases", {}))
        and strings(data.get("ignored_cols", []))
    )


def decode_data(raw):
    """Đọc và kiểm tra JSON hồ sơ trước khi dùng hoặc khôi phục."""
    data = json.loads(raw.decode("utf-8-sig"))
    if not _valid_data(data):
        raise ValueError("Cấu trúc dữ liệu hồ sơ không hợp lệ.")
    return data


class Store:
    def __init__(self, path=None):
        self.path = Path(DATA_FILE if path is None else path)
        self.load_error = None
        self._revision = None
        self._legacy_revision = None
        self._legacy_path = (self.path.with_name(LEGACY_DATA_FILENAME)
                             if self.path == Path(DATA_FILE) else None)
        self._original = {}
        self.records = []   # [{"name": str, "values": {trường: giá trị}}]
        self.history = {}   # {trường: [giá trị mới nhất ở đầu]}
        self.ticked = []    # tên file mẫu đang được tick
        self.out_dir = ""
        self.aliases = {}      # {tên cột chuẩn hóa: trường} - cách ghép cột đã nhớ khi nhập Excel/CSV
        self.ignored_cols = [] # tên cột chuẩn hóa mà người dùng đã chủ động bỏ qua
        self.load()

    def load(self):
        try:
            source = self.path
            raw = _read_bytes(source)
            self._revision = _fingerprint(raw)
            if raw is None and self._legacy_path is not None:
                source = self._legacy_path
                raw = _read_bytes(source)
                self._legacy_revision = _fingerprint(raw)
            data = decode_data(raw) if raw is not None else {}
        except (OSError, ValueError, RecursionError) as exc:
            self.load_error = (
                f"Không đọc được dữ liệu từ {source.name}. {exc}\n"
                "Hãy giữ lại tệp này, kiểm tra bản sao lưu và mở lại ứng dụng sau khi khôi phục."
            )
            return

        self._original = data
        self.records = data.get("records", [])
        self.history = data.get("history", {})
        self.ticked = data.get("ticked", [])
        self.out_dir = data.get("out_dir", "")
        self.aliases = data.get("aliases", {})
        self.ignored_cols = data.get("ignored_cols", [])

    @property
    def revision(self):
        return self._revision, self._legacy_revision

    def _read_current(self):
        raw = _read_bytes(self.path)
        if _fingerprint(raw) != self._revision:
            raise ImportConflict("Dữ liệu đã thay đổi trên đĩa. Hãy mở lại ứng dụng trước khi lưu.")
        if raw is None and self._legacy_path is not None:
            raw = _read_bytes(self._legacy_path)
            if _fingerprint(raw) != self._legacy_revision:
                raise ImportConflict("Tệp hồ sơ cũ đã thay đổi. Hãy mở lại ứng dụng trước khi lưu.")
        return raw

    def save(self, *, before_import=False):
        if self.load_error:
            raise OSError(self.load_error)
        data = {**self._original, "records": self.records, "history": self.history,
                "ticked": self.ticked, "out_dir": self.out_dir,
                "aliases": self.aliases, "ignored_cols": self.ignored_cols}
        raw = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        revision = _fingerprint(raw)
        if not before_import and revision == self._revision:
            return
        self.path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
        backup_path = None
        with _write_lock(self.path):
            previous = self._read_current()
            if before_import:
                filename = self.path.name + ".before-import.bak"
                with reserve_path(self.path.parent, filename) as reserved:
                    with staged_file(reserved) as staging, staging.open("wb") as backup:
                        backup.write(previous if previous is not None else b"{}")
                        backup.flush()
                        os.fsync(backup.fileno())
                backup_path = reserved
            if revision != self._revision:
                self._replace_file(raw)
                self._revision, self._legacy_revision = revision, None
        return backup_path

    def _replace_file(self, raw):
        temp_path = None
        try:
            with tempfile.NamedTemporaryFile(dir=self.path.parent, prefix=".word-support-",
                                             suffix=".tmp", delete=False) as temp:
                temp_path = Path(temp.name)
                temp.write(raw)
                temp.flush()
                os.fsync(temp.fileno())
            os.replace(temp_path, self.path)
        finally:
            if temp_path is not None:
                temp_path.unlink(missing_ok=True)

    def save_record(self, record, index=None):
        records, history = self.records, self.history
        self.records = records.copy()
        self.history = {field: values.copy() for field, values in history.items()}
        if index is None:
            index = len(records)
            self.records.append(record)
        else:
            self.records[index] = record
        for field, value in record["values"].items():
            self.add_history(field, value)
        try:
            self.save()
        except OSError:
            self.records, self.history = records, history
            raise
        return index

    def delete_record(self, index):
        records = self.records
        self.records = records[:index] + records[index + 1:]
        try:
            self.save()
        except OSError:
            self.records = records
            raise

    def add_history(self, field, value):
        value = (value or "").strip()
        if not value:
            return
        lst = self.history.setdefault(field, [])
        if value in lst:
            lst.remove(value)
        lst.insert(0, value)
        del lst[200:]

    def suggestions(self, field, text, limit=8):
        if limit <= 0:
            return []
        text = text.strip()
        query = fold(text)
        prefix, contains, seen = [], [], set()
        pool = chain(self.history.get(field, ()), (r["values"].get(field, "") for r in self.records))
        for value in pool:
            value = value.strip()
            if not value or value == text or value in seen:
                continue
            seen.add(value)
            key = fold(value)
            if key.startswith(query):
                prefix.append(value)
                if len(prefix) == limit:
                    return prefix
            elif len(contains) < limit and query in key:
                contains.append(value)
        return (prefix + contains)[:limit]

    # ---- nhập hàng loạt
    def backup(self):
        """Tạo bản sao của file hồ sơ hiện tại trước khi nhập hàng loạt."""
        if self.load_error:
            return False
        try:
            with _write_lock(self.path):
                raw = self._read_current()
                if raw is not None:
                    with staged_file(str(self.path) + ".bak") as staging:
                        staging.write_bytes(raw)
            return True
        except OSError:
            return False

    def names(self):
        return [r.get("name") for r in self.records]

    def plan(self, records, mode):
        return plan_import(self.names(), records, mode)

    def commit_import(self, batch, aliases, ignored):
        """Ghi đúng kế hoạch đã xác nhận và cách ghép cột trong cùng lần lưu."""
        if batch.revision != self.revision:
            raise ImportConflict("Dữ liệu đã thay đổi sau khi xem trước. Hãy xem lại kế hoạch nhập.")
        records = [{"name": row.source_name, "values": dict(row.values)} for row in batch.rows]
        plan = [(row.action, row.target_name) for row in batch.rows]
        return self._apply_import(records, plan, aliases, ignored, before_import=True)

    def apply_import(self, records, plan):
        return self._apply_import(records, plan, {}, (), before_import=False)

    def _apply_import(self, records, plan, aliases, ignored, *, before_import):
        """Chuẩn bị thay đổi trong bộ nhớ, chỉ giữ lại khi ghi thành công."""
        if self.load_error:
            raise OSError(self.load_error)
        old_records, old_aliases, old_ignored = self.records, self.aliases, self.ignored_cols
        work = [{**record, "values": dict(record["values"])} for record in old_records]
        positions = {}
        for i, record in enumerate(work):
            positions.setdefault(record["name"], i)
        out = {"added": 0, "updated": 0, "renamed": 0, "skipped": [], "updated_names": []}
        for rec, (action, name) in zip(records, plan, strict=True):
            if action == "skip":
                out["skipped"].append(rec["name"])
            elif action == "update":
                if name not in positions:
                    raise ImportConflict("Hồ sơ cần cập nhật đã thay đổi. Hãy xem lại kế hoạch nhập.")
                work[positions[name]]["values"].update(rec["values"])
                out["updated"] += 1
                out["updated_names"].append(name)
            elif action in ("add", "rename"):
                if name in positions:
                    raise ImportConflict("Tên đích đã tồn tại. Hãy xem lại kế hoạch nhập.")
                positions[name] = len(work)
                work.append({"name": name, "values": dict(rec["values"])})
                out["renamed" if action == "rename" else "added"] += 1
            else:
                raise ValueError(f"Hành động nhập không hợp lệ: {action}")
        if not (out["added"] or out["updated"] or out["renamed"]):
            return out

        self.records = work
        self.aliases, self.ignored_cols = self._merge_columns(aliases, ignored)
        try:
            if before_import:
                out["backup_path"] = self.save(before_import=True)
            else:
                self.save()
        except (OSError, ValueError):
            self.records, self.aliases, self.ignored_cols = old_records, old_aliases, old_ignored
            raise
        return out

    def add_records(self, records):
        """Tương thích giai đoạn 1: thêm hồ sơ mới, bỏ qua trùng tên. Trả về (số đã thêm, tên bị bỏ qua)."""
        out = self.apply_import(records, self.plan(records, DUP_SKIP))
        return out["added"], out["skipped"]

    def _merge_columns(self, aliases, ignored):
        ignored = set(ignored)
        learned = {key: value for key, value in self.aliases.items() if key not in ignored}
        learned.update(aliases)
        return learned, sorted((set(self.ignored_cols) | ignored) - set(aliases))

    def remember_columns(self, aliases, ignored):
        """Nhớ cách ghép cột để lần nhập sau không phải hỏi lại. Trả về False nếu không lưu được."""
        old_aliases, old_ignored = self.aliases, self.ignored_cols
        self.aliases, self.ignored_cols = self._merge_columns(aliases, ignored)
        try:
            self.save()
            return True
        except OSError:
            self.aliases, self.ignored_cols = old_aliases, old_ignored
            return False