"""Lưu hồ sơ, lịch sử nhập, lựa chọn và bộ biểu mẫu."""
import hashlib
import json
import logging
import os
from dataclasses import dataclass
from copy import deepcopy
from datetime import datetime, timezone
from itertools import chain
from pathlib import Path
from uuid import uuid4

from src.config import DATA_FILE, LEGACY_DATA_FILENAME
from src.services.profile_identity import require_unique_cccd, require_unique_record_cccd
from src.services.template_service import valid_template_path
from src.utils.file_utils import file_error_message, reserve_path, staged_file, write_lock
from src.utils.text_utils import fold

logger = logging.getLogger(__name__)

_STORED_FIELDS = (
    "records", "history", "ticked", "out_dir", "template_sets", "active_template_set",
    "template_required_fields", "template_validation", "template_metadata", "aliases", "ignored_cols", "xlsx_writebacks",
    "composition_session", "cases", "field_preferences",
)

CASE_KINDS = ("Vụ việc", "Vụ án")
CASE_STATUSES = ("Đang xử lý", "Chờ bổ sung", "Đã lưu trữ")
FIELD_INPUT_TYPES = ("auto", "line", "multiline")
FIELD_WIDTHS = ("auto", "half", "full")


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
    source_line: int | None = None
    target_index: int | None = None


@dataclass(frozen=True)
class ImportBatch:
    revision: tuple[bytes | None, bytes | None]
    rows: tuple[ImportRow, ...]

    @property
    def updated_names(self):
        return {row.target_name for row in self.rows if row.action == "update"}

    def updates_record(self, index, name):
        return any(row.action == "update" and (
            row.target_index == index if row.target_index is not None else row.target_name == name
        ) for row in self.rows)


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


def _valid_required_fields(rules):
    return isinstance(rules, dict) and all(
        valid_template_path(path) and isinstance(fields, list) and bool(fields)
        and all(isinstance(field, str) and field.strip() and field == field.strip() for field in fields)
        and len(fields) == len(set(fields))
        for path, fields in rules.items()
    )


def _valid_validation(config):
    if not isinstance(config, dict):
        return False
    if not config:
        return True
    from src.services.data_validation import configured_rule
    from src.services.placeholder_service import split_record

    for path, entry in config.items():
        if not valid_template_path(path) or not isinstance(entry, dict) or entry.get("version") != 1:
            return False
        fields = entry.get("fields")
        shared = entry.get("allow_shared_records", False)
        if not isinstance(shared, bool) or not isinstance(fields, dict) or not (fields or shared):
            return False
        for field, rule in fields.items():
            if not isinstance(field, str) or not field or field.strip() != field or not isinstance(rule, dict):
                return False
            if not isinstance(rule.get("kind"), str) or not isinstance(rule.get("parameters"), list):
                return False
            try:
                configured_rule(split_record(field)[1], rule["kind"], rule["parameters"])
            except (ValueError, TypeError):
                return False
    return True


def _valid_template_sets(sets, active):
    if not isinstance(sets, dict) or not isinstance(active, str) or (active and active not in sets):
        return False
    names = set()
    for name, paths in sets.items():
        if not isinstance(name, str) or not name or name != name.strip() or name.casefold() in names:
            return False
        names.add(name.casefold())
        if not isinstance(paths, list) or not paths:
            return False
        if not all(valid_template_path(path) for path in paths) or len(paths) != len(set(paths)):
            return False
    return True


def _valid_digest(value):
    return (isinstance(value, str) and len(value) == 64
            and all(char in "0123456789abcdef" for char in value))


def _valid_profile_id(value):
    return isinstance(value, str) and len(value) == 32 and all(char in "0123456789abcdef" for char in value)


def _case_timestamp():
    return datetime.now(timezone.utc).isoformat()


def _valid_cases(cases, profile_ids):
    if not isinstance(cases, dict):
        return False
    codes = set()
    for case_id, case in cases.items():
        if not _valid_profile_id(case_id) or not isinstance(case, dict):
            return False
        code, name = case.get("code"), case.get("name")
        people = case.get("participants")
        if (not all(isinstance(value, str) and value.strip() for value in (code, name))
                or code.casefold() in codes or case.get("kind") not in CASE_KINDS
                or case.get("status") not in CASE_STATUSES or not isinstance(case.get("note"), str)
                or not isinstance(people, dict) or not people.keys() <= profile_ids
                or not all(isinstance(role, str) and role.strip() for role in people.values())):
            return False
        try:
            if datetime.fromisoformat(case.get("updated_at")).utcoffset() is None:
                return False
        except (TypeError, ValueError):
            return False
        codes.add(code.casefold())
    return True


def _valid_composition_session(session):
    if session is None:
        return True
    if not isinstance(session, dict):
        return False
    templates = session.get("templates")
    bindings = session.get("bindings")
    current = session.get("current_profile_id")
    if (not isinstance(templates, dict) or not templates or not isinstance(bindings, dict)
            or not all(valid_template_path(path) and _valid_digest(digest) for path, digest in templates.items())
            or not bindings.keys() <= templates.keys()
            or (current is not None and not _valid_profile_id(current))):
        return False
    from src.services.placeholder_service import split_record

    return all(isinstance(slots, dict) and all(
        isinstance(slot, str) and bool(slot) and split_record(slot + ".x")[0] == slot
        and _valid_profile_id(profile_id)
        for slot, profile_id in slots.items()
    ) for slots in bindings.values())


def _valid_xlsx_source(source):
    if not isinstance(source, dict):
        return False
    path, sheet, row = (source.get(key) for key in ("path", "sheet", "row"))
    columns, edited = source.get("columns"), source.get("edited")
    return (isinstance(path, str) and "\x00" not in path and Path(path).is_absolute()
            and Path(path).suffix.lower() == ".xlsx"
            and isinstance(sheet, str) and bool(sheet)
            and type(row) is int and 1 <= row <= 1048576
            and _valid_digest(source.get("revision"))
            and isinstance(columns, dict) and bool(columns)
            and all(type(column) is int and 1 <= column <= 16384 for column in columns.values())
            and len(columns) == len(set(columns.values()))
            and isinstance(edited, list) and all(isinstance(key, str) and key in columns for key in edited))


def _valid_xlsx_writebacks(writebacks):
    return isinstance(writebacks, dict) and all(
        isinstance(entry, dict) and all(_valid_digest(entry.get(key)) for key in ("origin", "before", "after"))
        for entry in writebacks.values()
    )


def _valid_data(data):
    def strings(items):
        return isinstance(items, list) and all(isinstance(x, str) for x in items)

    def string_map(items):
        return isinstance(items, dict) and all(isinstance(v, str) for v in items.values())

    if not isinstance(data, dict):
        return False
    records = data.get("records", [])
    history = data.get("history", {})
    if not isinstance(records, list):
        return False
    ids = [record["profile_id"] for record in records if isinstance(record, dict) and "profile_id" in record]
    return (
        all(_valid_profile_id(value) for value in ids)
        and len(set(ids)) == len(ids)
        and all(isinstance(r, dict) and isinstance(r.get("name"), str) and string_map(r.get("values"))
                and ("xlsx_source" not in r or _valid_xlsx_source(r["xlsx_source"])) for r in records)
        and isinstance(history, dict) and all(strings(v) for v in history.values())
        and strings(data.get("ticked", []))
        and isinstance(data.get("out_dir", ""), str)
        and string_map(data.get("aliases", {}))
        and strings(data.get("ignored_cols", []))
        and _valid_template_sets(data.get("template_sets", {}), data.get("active_template_set", ""))
        and _valid_required_fields(data.get("template_required_fields", {}))
        and _valid_validation(data.get("template_validation", {}))
        and _valid_template_metadata(data.get("template_metadata", {}))
        and _valid_xlsx_writebacks(data.get("xlsx_writebacks", {}))
        and _valid_composition_session(data.get("composition_session"))
        and _valid_cases(data.get("cases", {}), set(ids))
        and _valid_field_preferences(data.get("field_preferences", {}))
    )


def _valid_field_preferences(preferences):
    return isinstance(preferences, dict) and all(
        isinstance(field, str) and bool(field.strip()) and isinstance(entry, dict)
        and all(isinstance(entry.get(key, ""), str) for key in ("label", "hint"))
        and entry.get("input", "auto") in FIELD_INPUT_TYPES
        and entry.get("width", "auto") in FIELD_WIDTHS
        and isinstance(entry.get("pinned", False), bool)
        for field, entry in preferences.items()
    )


def _valid_template_metadata(metadata):
    return isinstance(metadata, dict) and all(
        valid_template_path(path) and isinstance(entry, dict)
        and all(isinstance(entry.get(key, ""), str) for key in ("title", "code", "category", "description"))
        and isinstance(entry.get("labels", {}), dict)
        and all(isinstance(label, str) for label in entry.get("labels", {}).values())
        for path, entry in metadata.items()
    )


def with_template_validation(settings, required, fields, allow_shared_records):
    if not isinstance(fields, dict) or any(not isinstance(rule, dict) for rule in fields.values()):
        raise ValueError("Cấu hình kiểm tra dữ liệu không hợp lệ.")
    updated = deepcopy(settings)
    validation = updated["validation"] or {}
    previous_fields = validation.get("fields", {})
    validation.update(version=1, fields={
        field: {**previous_fields.get(field, {}), **deepcopy(rule)} for field, rule in fields.items()
    })
    if allow_shared_records:
        validation["allow_shared_records"] = True
    else:
        validation.pop("allow_shared_records", None)
    updated.update(required=list(required) if required else None,
                   validation=validation if fields or allow_shared_records else None)
    return updated


def decode_data(raw):
    """Đọc và kiểm tra JSON hồ sơ trước khi dùng hoặc khôi phục."""
    data = json.loads(raw.decode("utf-8-sig"))
    if not _valid_data(data):
        raise ValueError("Cấu trúc dữ liệu hồ sơ không hợp lệ.")
    return data


class Store:
    def __init__(self, path=None):
        self.field_registry = None
        self.path = Path(DATA_FILE if path is None else path)
        self.load_error = None
        self._revision = None
        self._legacy_revision = None
        self._legacy_path = (self.path.with_name(LEGACY_DATA_FILENAME)
                             if self.path == Path(DATA_FILE) else None)
        self._extra_data = {}
        self.records = []   # [{"name": str, "values": {trường: giá trị}}]
        self.history = {}   # {trường: [giá trị mới nhất ở đầu]}
        self.ticked = []    # tên file mẫu đang được tick
        self.template_sets = {}
        self.active_template_set = ""
        self.template_required_fields = {}
        self.template_validation = {}
        self.template_metadata = {}
        self.out_dir = ""
        self.aliases = {}      # {tên cột chuẩn hóa: trường} - cách ghép cột đã nhớ khi nhập Excel/CSV
        self.ignored_cols = [] # tên cột chuẩn hóa mà người dùng đã chủ động bỏ qua
        self.xlsx_writebacks = {}
        self.composition_session = None
        self.cases = {}
        self.field_preferences = {}
        self.load()

    def load(self):
        try:
            source = self.path
            raw = _read_bytes(source)
            self._revision = _fingerprint(raw)
            self._legacy_revision = None
            if raw is None and self._legacy_path is not None:
                source = self._legacy_path
                raw = _read_bytes(source)
                self._legacy_revision = _fingerprint(raw)
            data = decode_data(raw) if raw is not None else {}
        except (OSError, ValueError, RecursionError) as exc:
            logger.warning("Không đọc được kho hồ sơ (%s)", type(exc).__name__)
            detail = ("Tệp JSON bị lỗi hoặc có cấu trúc quá sâu."
                      if isinstance(exc, (json.JSONDecodeError, UnicodeError, RecursionError)) else file_error_message(exc))
            self.load_error = (
                f"Không đọc được dữ liệu từ {source.name}. {detail}\n"
                "Hãy giữ lại tệp này, kiểm tra bản sao lưu và mở lại ứng dụng sau khi khôi phục."
            )
            return

        self.load_error = None
        self._extra_data = {key: value for key, value in data.items() if key not in _STORED_FIELDS}
        self.records = data.get("records", [])
        self.history = data.get("history", {})
        self.ticked = data.get("ticked", [])
        self.template_sets = data.get("template_sets", {})
        self.active_template_set = data.get("active_template_set", "")
        self.template_required_fields = data.get("template_required_fields", {})
        self.template_validation = data.get("template_validation", {})
        self.template_metadata = data.get("template_metadata", {})
        self.out_dir = data.get("out_dir", "")
        self.aliases = data.get("aliases", {})
        self.ignored_cols = data.get("ignored_cols", [])
        self.xlsx_writebacks = data.get("xlsx_writebacks", {})
        self.composition_session = data.get("composition_session")
        self.cases = data.get("cases", {})
        self.field_preferences = data.get("field_preferences", {})

    @property
    def revision(self):
        return self._revision, self._legacy_revision

    @staticmethod
    def _read_version(path, retain):
        if retain:
            raw = _read_bytes(path)
            return _fingerprint(raw), raw
        try:
            with path.open("rb") as stream:
                return hashlib.file_digest(stream, "sha256").digest(), None
        except FileNotFoundError:
            return None, None

    def _read_current(self, *, retain=True):
        revision, raw = self._read_version(self.path, retain)
        if revision != self._revision:
            raise ImportConflict("Dữ liệu đã thay đổi trên đĩa. Hãy mở lại ứng dụng trước khi lưu.")
        if revision is None and self._legacy_path is not None:
            revision, raw = self._read_version(self._legacy_path, retain)
            if revision != self._legacy_revision:
                raise ImportConflict("Tệp hồ sơ cũ đã thay đổi. Hãy mở lại ứng dụng trước khi lưu.")
        return raw

    def record_sources(self):
        """Cấp ID cho hồ sơ cũ trong phiên; lần ghi kho kế tiếp sẽ lưu các ID."""
        for record in self.records:
            if "profile_id" not in record:
                record["profile_id"] = uuid4().hex
        return self.records

    def verify_records_current(self):
        if self.load_error:
            raise OSError(self.load_error)
        self._read_current(retain=False)

    def save(self, *, before_import=False):
        if self.load_error:
            raise OSError(self.load_error)
        data = {**self._extra_data, **{name: getattr(self, name) for name in _STORED_FIELDS}}
        raw = json.dumps(data, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        revision = _fingerprint(raw)
        if not before_import and revision == self._revision:
            return
        backup_path = None
        try:
            self.path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
            with write_lock(self.path):
                previous = self._read_current(retain=before_import)
                if before_import:
                    filename = self.path.name + ".before-import.bak"
                    with reserve_path(self.path.parent, filename) as reserved:
                        self._write_bytes(reserved, previous if previous is not None else b"{}")
                    backup_path = reserved
                if revision != self._revision:
                    self._replace_file(raw)
                    self._revision, self._legacy_revision = revision, None
        except OSError as exc:
            logger.warning("Không ghi được kho hồ sơ (%s)", type(exc).__name__)
            raise
        return backup_path

    def save_template_sets(self, sets, active):
        """Ghi tên, thứ tự và bộ đang dùng trong cùng giao dịch với kho hồ sơ."""
        if not _valid_template_sets(sets, active):
            raise ValueError("Tên bộ phải khác nhau và mỗi bộ cần ít nhất một mẫu Word hợp lệ.")
        previous = self.template_sets, self.active_template_set
        self.template_sets = {name: paths.copy() for name, paths in sets.items()}
        self.active_template_set = active
        try:
            self.save()
        except OSError:
            self.template_sets, self.active_template_set = previous
            raise

    def save_composition_session(self, session):
        """Ghi phiên và ID hồ sơ trong cùng lần thay tệp JSON."""
        if not _valid_composition_session(session):
            raise ValueError("Phiên soạn hồ sơ không hợp lệ.")
        previous = self.composition_session
        self.composition_session = deepcopy(session)
        try:
            self.save()
        except OSError:
            self.composition_session = previous
            raise

    def cases_for_profile(self, profile_id):
        return [(case_id, case) for case_id, case in self.cases.items()
                if profile_id in case["participants"]]

    def save_case(self, *, code, name, kind, status, note, case_id=None):
        code, name = code.strip(), name.strip()
        if not code or not name:
            raise ValueError("Nhập mã vụ và tên vụ.")
        if kind not in CASE_KINDS or status not in CASE_STATUSES:
            raise ValueError("Chọn loại và trạng thái hợp lệ.")
        if any(other_id != case_id and case["code"].casefold() == code.casefold()
               for other_id, case in self.cases.items()):
            raise ValueError("Mã vụ này đã được sử dụng.")
        if case_id is None:
            case_id = uuid4().hex
            previous = {"participants": {}}
        else:
            previous = self.cases[case_id]
        case = {**previous, "code": code, "name": name, "kind": kind, "status": status, "note": note.strip()}
        if case != previous:
            self._save_cases({**self.cases, case_id: {**case, "updated_at": _case_timestamp()}})
        return case_id

    def set_case_role(self, case_id, profile_id, role):
        role = role.strip()
        if not role:
            raise ValueError("Nhập vai trò trong vụ.")
        if not any(record.get("profile_id") == profile_id for record in self.records):
            raise ValueError("Không tìm thấy hồ sơ cá nhân.")
        self._update_case_participant(case_id, profile_id, role)

    def delete_case(self, case_id):
        cases = self.cases.copy()
        del cases[case_id]
        self._save_cases(cases)

    def remove_case_participant(self, case_id, profile_id):
        self._update_case_participant(case_id, profile_id, None)

    def _update_case_participant(self, case_id, profile_id, role):
        case = self.cases[case_id]
        people = case["participants"].copy()
        if role is None:
            people.pop(profile_id, None)
        else:
            people[profile_id] = role
        if people != case["participants"]:
            self._save_cases({**self.cases, case_id: {**case, "participants": people,
                                                     "updated_at": _case_timestamp()}})

    def _save_cases(self, cases):
        previous = self.cases
        self.cases = cases
        try:
            self.save()
        except OSError:
            self.cases = previous
            raise

    def save_field_preferences(self, preferences):
        if not _valid_field_preferences(preferences):
            raise ValueError("Cấu hình trường nhập không hợp lệ.")
        previous = self.field_preferences
        self.field_preferences = deepcopy(preferences)
        try:
            self.save()
        except OSError:
            self.field_preferences = previous
            raise

    def save_required_fields(self, rules):
        if not _valid_required_fields(rules):
            raise ValueError("Cấu hình trường bắt buộc không hợp lệ.")
        previous = self.template_required_fields
        self.template_required_fields = {path: fields.copy() for path, fields in rules.items()}
        try:
            self.save()
        except OSError:
            self.template_required_fields = previous
            raise

    def validation_for(self, path):
        return self.template_validation.get(path, {}).get("fields", {})

    def active_validation(self):
        from src.services.data_validation import REQUIRED, configured_rule
        from src.services.placeholder_service import split_record

        return {
            path: {
                field: configured_rule(split_record(field)[1], config[field]["kind"], config[field]["parameters"])
                if field in config else REQUIRED for field in fields
            }
            for path, fields in self.template_required_fields.items()
            for config in (self.validation_for(path),)
        }

    def save_template_validation(self, path, required, fields, allow_shared_records=False):
        settings = with_template_validation(self.template_settings(path), required, fields, allow_shared_records)
        self.save_template_settings(path, settings)

    def template_settings(self, path):
        return deepcopy({
            "required": self.template_required_fields.get(path),
            "validation": self.template_validation.get(path),
            "metadata": self.template_metadata.get(path),
        })

    def save_template_settings(self, path, settings, *, expected=None):
        if expected is not None and self.template_settings(path) != expected:
            raise ValueError("Cấu hình biểu mẫu đã thay đổi. Hãy mở lại biểu mẫu.")
        if expected is not None:
            self.verify_records_current()
        attributes = ("template_required_fields", "template_validation", "template_metadata")
        previous = tuple(getattr(self, attribute) for attribute in attributes)
        updated = []
        for current, key in zip(previous, ("required", "validation", "metadata")):
            entries = current.copy()
            if settings[key] is None:
                entries.pop(path, None)
            else:
                entries[path] = deepcopy(settings[key])
            updated.append(entries)
        if not valid_template_path(path) or not all(
            validate(entries) for validate, entries in zip(
                (_valid_required_fields, _valid_validation, _valid_template_metadata), updated
            )
        ):
            raise ValueError("Cấu hình biểu mẫu không hợp lệ.")
        for attribute, entries in zip(attributes, updated):
            setattr(self, attribute, entries)
        try:
            self.save()
        except Exception:
            for attribute, entries in zip(attributes, previous):
                setattr(self, attribute, entries)
            raise

    def rename_template_references(self, old, new):
        """Đổi các tham chiếu đến mẫu trong một lần ghi hồ sơ."""
        previous = (self.ticked, self.template_sets, self.template_required_fields, self.template_validation,
                    self.template_metadata, self.composition_session)
        composition = self.composition_session
        session_templates = composition["templates"] if composition else {}
        configured = self.template_required_fields.keys() | self.template_validation.keys() | self.template_metadata.keys()
        if any(old in paths and new in paths for paths in self.template_sets.values()) or (
            old in configured and new in configured
        ) or (
            old in session_templates and new in session_templates
        ):
            raise ValueError("Tên đích đã được sử dụng trong cấu hình biểu mẫu.")
        self.ticked = list(dict.fromkeys(new if path == old else path for path in self.ticked))
        self.template_sets = {name: [new if path == old else path for path in paths]
                              for name, paths in self.template_sets.items()}
        self.template_required_fields = {new if path == old else path: fields
                                         for path, fields in self.template_required_fields.items()}
        self.template_validation = {new if path == old else path: entry
                                    for path, entry in self.template_validation.items()}
        self.template_metadata = {new if path == old else path: entry for path, entry in self.template_metadata.items()}
        if old in session_templates:
            self.composition_session = {
                **composition,
                **{key: {new if path == old else path: entry for path, entry in composition[key].items()}
                   for key in ("templates", "bindings")},
            }
        if previous == (self.ticked, self.template_sets, self.template_required_fields, self.template_validation,
                        self.template_metadata, self.composition_session):
            return
        try:
            self.save()
        except OSError:
            (self.ticked, self.template_sets, self.template_required_fields, self.template_validation,
             self.template_metadata, self.composition_session) = previous
            raise

    def _replace_file(self, raw):
        self._write_bytes(self.path, raw)

    @staticmethod
    def _write_bytes(path, raw):
        with staged_file(path) as staging, staging.open("wb") as stream:
            stream.write(raw)
            stream.flush()
            os.fsync(stream.fileno())

    def save_record(self, record, index=None):
        records, history = self.records, self.history
        updated = records.copy()
        previous = None
        if index is None:
            index = len(records)
            updated.append(record)
        else:
            previous = records[index]
            record = {**previous, **record}
            if "profile_id" in previous:
                record["profile_id"] = previous["profile_id"]
            source = previous.get("xlsx_source")
            if source:
                edited = set(source["edited"])
                for key in source["columns"]:
                    old = previous["values"].get(key, "") if key else previous["name"]
                    new = record["values"].get(key, "") if key else record["name"]
                    if old != new:
                        edited.add(key)
                record = {**record, "xlsx_source": {**source, "edited": sorted(edited)}}
            updated[index] = record
        require_unique_record_cccd(records, record, previous, self.field_registry)
        self.records = updated
        self.history = history.copy()
        for field, value in record["values"].items():
            if field in history:
                self.history[field] = history[field].copy()
            self.add_history(field, value)
        try:
            self.save()
        except OSError:
            self.records, self.history = records, history
            raise
        return index

    def delete_record(self, index):
        records = self.records
        cases = self.cases
        profile_id = records[index].get("profile_id")
        linked_cases = self.cases_for_profile(profile_id)
        if linked_cases:
            self.cases = cases.copy()
            updated_at = _case_timestamp()
            for case_id, case in linked_cases:
                people = case["participants"].copy()
                del people[profile_id]
                self.cases[case_id] = {**case, "participants": people, "updated_at": updated_at}
        self.records = records[:index] + records[index + 1:]
        try:
            self.save()
        except OSError:
            self.records, self.cases = records, cases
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
            with write_lock(self.path):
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

    def commit_import(self, batch, aliases, ignored, xlsx_source=None):
        """Ghi đúng kế hoạch đã xác nhận và cách ghép cột trong cùng lần lưu."""
        if batch.revision != self.revision:
            raise ImportConflict("Dữ liệu đã thay đổi sau khi xem trước. Hãy xem lại kế hoạch nhập.")
        records = [{"name": row.source_name, "values": dict(row.values)} for row in batch.rows]
        if xlsx_source:
            path = xlsx_source["path"]
            revision = self.xlsx_origin(path, xlsx_source["revision"])
            for record, row in zip(records, batch.rows, strict=True):
                if row.source_line is not None:
                    record["xlsx_source"] = {**xlsx_source, "revision": revision,
                                             "row": row.source_line, "edited": []}
        plan = [(row.action, row.target_name) for row in batch.rows]
        targets = {i: row.target_index for i, row in enumerate(batch.rows) if row.target_index is not None}
        return self._apply_import(records, plan, aliases, ignored, before_import=True, targets=targets)

    def apply_import(self, records, plan):
        return self._apply_import(records, plan, {}, (), before_import=False)

    def _apply_import(self, records, plan, aliases, ignored, *, before_import, targets=None):
        """Chuẩn bị thay đổi trong bộ nhớ, chỉ giữ lại khi ghi thành công."""
        if self.load_error:
            raise OSError(self.load_error)
        old_records, old_aliases, old_ignored = self.records, self.aliases, self.ignored_cols
        work = old_records.copy()
        targets = targets or {}
        positions = {}
        source_positions = {}
        for i, record in enumerate(work):
            positions.setdefault(record["name"], i)
            if source := record.get("xlsx_source"):
                source_positions[(source["path"], source["sheet"], source["row"])] = i
        out = {"added": 0, "updated": 0, "renamed": 0, "skipped": [], "updated_names": [], "updated_indices": []}
        for row, (rec, (action, name)) in enumerate(zip(records, plan, strict=True)):
            if action == "skip":
                out["skipped"].append(rec["name"])
                continue
            elif action == "update":
                index = targets.get(row, positions.get(name))
                limit = len(old_records) if row in targets else len(work)
                if type(index) is not int or not 0 <= index < limit or work[index]["name"] != name:
                    raise ImportConflict("Hồ sơ cần cập nhật đã thay đổi. Hãy xem lại kế hoạch nhập.")
                current = work[index]
                work[index] = {**current, "values": {**current["values"], **rec["values"]}}
                out["updated"] += 1
                out["updated_names"].append(name)
                out["updated_indices"].append(index)
            elif action in ("add", "rename"):
                if name in positions:
                    raise ImportConflict("Tên đích đã tồn tại. Hãy xem lại kế hoạch nhập.")
                index = positions[name] = len(work)
                work.append({"name": name, "values": dict(rec["values"])})
                out["renamed" if action == "rename" else "added"] += 1
            else:
                raise ValueError(f"Hành động nhập không hợp lệ: {action}")

            previous_source = work[index].pop("xlsx_source", None)
            if previous_source:
                key = (previous_source["path"], previous_source["sheet"], previous_source["row"])
                source_positions.pop(key, None)
            if source := rec.get("xlsx_source"):
                key = (source["path"], source["sheet"], source["row"])
                if key in source_positions:
                    previous_index = source_positions[key]
                    work[previous_index] = work[previous_index].copy()
                    work[previous_index].pop("xlsx_source", None)
                source_positions[key] = index
                work[index]["xlsx_source"] = source
        if not (out["added"] or out["updated"] or out["renamed"]):
            return out

        require_unique_cccd(old_records, work, self.field_registry)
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

    def xlsx_origin(self, path, revision):
        writeback = self.xlsx_writebacks.get(path)
        if writeback and revision in (writeback["before"], writeback["after"]):
            return writeback["origin"]
        return revision

    def register_xlsx_writeback(self, path, origin, before, after):
        """Chấp nhận cả phiên bản trước và sau nếu việc thay tệp bị gián đoạn."""
        previous = self.xlsx_writebacks
        self.xlsx_writebacks = {**previous, path: {"origin": origin, "before": before, "after": after}}
        try:
            self.save()
        except (OSError, ValueError):
            self.xlsx_writebacks = previous
            raise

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
