"""Lưu hồ sơ, lịch sử nhập (để gợi ý), lựa chọn lần trước."""
import hashlib
import json
import os
import tempfile
from contextlib import contextmanager
from itertools import chain
from pathlib import Path

from src.config import DATA_FILE
from src.utils.file_utils import staged_file
from src.utils.text_utils import fold


# Cách xử lý khi tên hồ sơ nhập vào trùng với hồ sơ đã có
DUP_SKIP = "skip"        # bỏ qua
DUP_UPDATE = "update"    # cập nhật hồ sơ cũ (ghi đè các trường có trong file, giữ nguyên trường khác)
DUP_RENAME = "rename"    # giữ cả hai: hồ sơ mới đổi tên thành "Tên (2)", "Tên (3)"...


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


class Store:
    def __init__(self, path=DATA_FILE):
        self.path = Path(path)
        self.load_error = None
        self._revision = None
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
            if raw is None and self.path == Path(DATA_FILE):
                source = self.path.with_name("data.json")
                raw = _read_bytes(source)
            data = json.loads(raw.decode("utf-8-sig")) if raw is not None else {}
            if not _valid_data(data):
                raise ValueError("Cấu trúc dữ liệu hồ sơ không hợp lệ.")
        except (OSError, ValueError, RecursionError) as exc:
            self.load_error = f"Không đọc được dữ liệu từ {source.name}. {exc}"
            return

        self._original = data
        self.records = data.get("records", [])
        self.history = data.get("history", {})
        self.ticked = data.get("ticked", [])
        self.out_dir = data.get("out_dir", "")
        self.aliases = data.get("aliases", {})
        self.ignored_cols = data.get("ignored_cols", [])

    def save(self):
        if self.load_error:
            raise OSError(self.load_error)
        data = {**self._original, "records": self.records, "history": self.history,
                "ticked": self.ticked, "out_dir": self.out_dir,
                "aliases": self.aliases, "ignored_cols": self.ignored_cols}
        raw = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        revision = _fingerprint(raw)
        if revision == self._revision:
            return
        with _write_lock(self.path):
            if _fingerprint(_read_bytes(self.path)) != self._revision:
                raise OSError("Dữ liệu đã thay đổi trên đĩa. Hãy mở lại ứng dụng trước khi lưu.")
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
            self._revision = revision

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
                raw = _read_bytes(self.path)
                if _fingerprint(raw) != self._revision:
                    return False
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

    def apply_import(self, records, plan):
        """Thực hiện kế hoạch nhập, ghi file MỘT lần. Lưu lỗi thì khôi phục danh sách cũ.
        Trả về dict: added, updated, renamed, skipped (tên), updated_names."""
        old = self.records
        work = [{"name": r.get("name", ""), "values": dict(r.get("values", {}))} for r in old]
        pos = {}
        for i, r in enumerate(work):
            pos.setdefault(r["name"], i)
        out = {"added": 0, "updated": 0, "renamed": 0, "skipped": [], "updated_names": []}
        for rec, (action, name) in zip(records, plan):
            if action == "skip":
                out["skipped"].append(rec["name"])
            elif action == "update":
                work[pos[name]]["values"].update(rec["values"])
                out["updated"] += 1
                out["updated_names"].append(name)
            else:  # add | rename
                work.append({"name": name, "values": dict(rec["values"])})
                pos[name] = len(work) - 1
                out["renamed" if action == "rename" else "added"] += 1
        if not (out["added"] or out["updated"] or out["renamed"]):
            return out
        self.records = work
        try:
            self.save()
        except OSError:
            self.records = old
            raise
        return out

    def add_records(self, records):
        """Tương thích giai đoạn 1: thêm hồ sơ mới, bỏ qua trùng tên. Trả về (số đã thêm, tên bị bỏ qua)."""
        out = self.apply_import(records, self.plan(records, DUP_SKIP))
        return out["added"], out["skipped"]

    def remember_columns(self, aliases, ignored):
        """Nhớ cách ghép cột để lần nhập sau không phải hỏi lại. Trả về False nếu không lưu được."""
        old_aliases, old_ignored = self.aliases, self.ignored_cols
        self.aliases = {key: value for key, value in old_aliases.items() if key not in ignored}
        self.aliases.update(aliases)
        self.ignored_cols = sorted((set(old_ignored) | set(ignored)) - set(aliases))
        try:
            self.save()
            return True
        except OSError:
            self.aliases, self.ignored_cols = old_aliases, old_ignored
            return False