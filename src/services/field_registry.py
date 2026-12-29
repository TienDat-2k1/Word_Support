"""Workspace registry, compatibility resolution and transactional synchronization."""
import json
import os
from collections import defaultdict
from dataclasses import asdict, dataclass, replace
from pathlib import Path
from types import MappingProxyType
from uuid import uuid4

from src.services.data_validation import NUMERIC_RULES, check_rule, configured_rule
from src.services.field_catalog_service import (
    FIELD_CATALOG_NAME, FieldCatalog, catalog_path, field_key, normalize_field, read_field_catalog,
)
from src.services.number_format import is_identifier
from src.services.placeholder_service import parse_expression, split_record
from src.utils.file_utils import staged_file, write_lock

REGISTRY_PATH = "config/field_registry.json"
SCHEMA_VERSION = 1
DATA_TYPES = ("text", "identifier", "date", "time", "number", "choice")
_REFERENCE = "@field:"


@dataclass(frozen=True)
class FieldDefinition:
    field_id: str
    canonical_name: str
    display_name: str
    group: str
    sort_order: int
    source_type: str = "text"
    data_type: str = ""
    aliases: tuple[str, ...] = ()
    former_names: tuple[str, ...] = ()
    default_value: str = ""
    rule_kind: str = ""
    rule_parameters: tuple[str, ...] = ()
    choices: tuple[str, ...] = ()
    description: str = ""
    status: str = "active"

    @property
    def effective_type(self):
        return self.data_type or self.source_type

    @property
    def alternate_names(self):
        return tuple(dict.fromkeys((*self.aliases, *self.former_names)))

    def validate(self, value):
        if value is None or not str(value).strip():
            return ""
        if self.choices and str(value) not in self.choices:
            return "Chọn một giá trị trong danh sách đã cấu hình."
        kind = self.rule_kind or {"date": "date", "time": "time", "number": "number"}.get(self.data_type)
        if kind:
            return check_rule(configured_rule(self.canonical_name, kind, self.rule_parameters), value)
        return ""


def _valid_name(value):
    expression = parse_expression(value)
    if (not normalize_field(value) or any(char in value for char in "{}|\r\n")
            or expression.system or expression.offset is not None or split_record(value)[0]
            or value.startswith(_REFERENCE)):
        raise ValueError(f"Tên trường hoặc alias không hợp lệ: {value}")


class FieldRegistry:
    """An immutable snapshot shared by UI and each background operation."""

    filename = FIELD_CATALOG_NAME

    def __init__(self, definitions=(), *, warning="", loaded=False):
        self.definitions = tuple(definitions)
        self.warning = warning
        self.loaded = loaded
        self.active = tuple(entry for entry in self.definitions if entry.status == "active")
        self.fields = tuple(entry.canonical_name for entry in self.active)
        self.date_fields = tuple(entry.canonical_name for entry in self.active if entry.effective_type == "date")
        by_id, by_name = {}, {}
        for entry in self.definitions:
            _valid_name(entry.canonical_name)
            if (not entry.field_id or "." in entry.field_id or entry.field_id in by_id
                    or entry.status not in {"active", "retired"}
                    or entry.effective_type not in DATA_TYPES or not entry.group):
                raise ValueError("Cấu hình trường không hợp lệ hoặc trùng mã định danh.")
            identifiers = entry.effective_type == "identifier" or any(
                map(is_identifier, (entry.canonical_name, *entry.alternate_names)))
            if identifiers and (entry.effective_type == "number" or entry.rule_kind in NUMERIC_RULES):
                raise ValueError("Mã định danh phải được lưu dạng văn bản.")
            if entry.rule_kind:
                configured_rule(entry.canonical_name, entry.rule_kind, entry.rule_parameters)
            for name in (entry.canonical_name, *entry.alternate_names):
                _valid_name(name)
                key = field_key(name)
                if key in by_name and by_name[key] != entry:
                    raise ValueError(f"Tên trường hoặc alias đã được sử dụng: {name}")
                by_name[key] = entry
            by_id[entry.field_id] = entry
        self.by_id = MappingProxyType(by_id)
        self._by_name = MappingProxyType(by_name)

    def resolve(self, name):
        _, field = split_record(name)
        if field.startswith(_REFERENCE):
            field_id, _, fallback = field.removeprefix(_REFERENCE).partition(":")
            return self.by_id.get(field_id) or self._by_name.get(field_key(fallback))
        return self._by_name.get(field_key(field))

    def canonical(self, name, *, active_only=False):
        record, field = split_record(name)
        entry = self.resolve(name)
        if entry is not None and (not active_only or entry.status == "active"):
            field = entry.canonical_name
        elif field.startswith(_REFERENCE):
            field = field.removeprefix(_REFERENCE).partition(":")[2] or field
        return f"{record}.{field}" if record else field

    def reference(self, name):
        record, field = split_record(name)
        entry = self.resolve(name)
        if entry is None or field.startswith(_REFERENCE):
            return name
        key = f"{_REFERENCE}{entry.field_id}:{field}"
        return f"{record}.{key}" if record else key

    def identity(self, name):
        record, _ = split_record(name)
        entry = self.resolve(name)
        return record, entry.field_id if entry else self.canonical(name)

    def value_index(self, values):
        index = {}
        for key in values:
            if not split_record(key)[0] and (entry := self.resolve(key)):
                index[entry.field_id] = None if entry.field_id in index else key
        return index

    def storage_key(self, values, name, *, index=None):
        """Prefer an exact stored key. Resolve only a unique compatibility match."""
        if name in values:
            return name
        entry = self.resolve(name)
        if entry is not None:
            if index is None:
                index = self.value_index(values)
            return index.get(entry.field_id) or name
        return name

    def value(self, values, name, *, index=None):
        return values.get(self.storage_key(values, name, index=index))

    def choices(self, legacy=()):
        return list(dict.fromkeys((*self.fields, *(self.canonical(name, active_only=True) for name in legacy))))

    def required_names(self, configured, present):
        """Bind stable references to the actual placeholder in each template."""
        by_id = defaultdict(list)
        for name in present:
            by_id[self.identity(name)].append(name)
        result = {}
        for name, rule in configured.items():
            record, raw = split_record(name)
            fallback = raw.removeprefix(_REFERENCE).partition(":")[2] if raw.startswith(_REFERENCE) else raw
            original = f"{record}.{fallback}" if record else fallback
            resolved = original if original in present else self.canonical(name)
            matches = by_id.get(self.identity(name), ())
            if original not in present and len(matches) == 1:
                resolved = matches[0]
            if resolved in result and rule != result[resolved]:
                resolved = name
            result[resolved] = rule
        return result

    def encode_settings(self, required, configured, present):
        from collections import Counter

        counts = Counter(self.identity(name) for name in present)
        keys = {name: self.reference(name) if counts[self.identity(name)] <= 1 else name
                for name in (*required, *configured)}
        return tuple(dict.fromkeys(keys[name] for name in required)), {keys[name]: value for name, value in configured.items()}


@dataclass(frozen=True)
class SyncPreview:
    catalog: FieldCatalog
    stamp: tuple | None
    revision: bytes | None
    added: tuple
    removed: tuple
    changed: tuple

    @property
    def pending(self):
        return bool(self.added or self.removed or self.changed)

    def summary(self):
        return "\n".join(filter(None, (
            "Thêm: " + ", ".join(self.added) if self.added else "",
            "Ngừng sử dụng: " + ", ".join(self.removed) if self.removed else "",
            "Cập nhật tên hiển thị, nhóm, kiểu hoặc thứ tự: " + ", ".join(self.changed) if self.changed else "",
            self.catalog.warning,
        )))


def _stamp(path):
    try:
        info = path.lstat()
    except FileNotFoundError:
        return None
    return path.name, info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns, info.st_ctime_ns


def _read(path):
    try:
        return path.read_bytes()
    except FileNotFoundError:
        return None


def decode_registry(raw):
    try:
        payload = json.loads(raw)
    except RecursionError as exc:
        raise ValueError("Cấu trúc JSON của Field Registry quá sâu.") from exc
    if not isinstance(payload, dict) or type(payload.get("version")) is not int or payload["version"] != SCHEMA_VERSION:
        raise ValueError("Phiên bản Field Registry chưa được hỗ trợ.")
    if not isinstance(payload.get("fields"), list):
        raise ValueError("Danh sách trường của Field Registry không hợp lệ.")
    definitions = []
    for entry in payload["fields"]:
        if not isinstance(entry, dict) or any(
            name in entry and not isinstance(entry[name], str) for name in (
                "field_id", "canonical_name", "display_name", "group", "source_type", "data_type",
                "default_value", "rule_kind", "description", "status",
            )
        ) or type(entry.get("sort_order")) is not int or entry["sort_order"] < 0:
            raise ValueError("Thuộc tính danh mục trường không hợp lệ.")
        for name in ("aliases", "former_names", "rule_parameters", "choices"):
            if name in entry and (not isinstance(entry[name], list) or not all(isinstance(v, str) for v in entry[name])):
                raise ValueError("Thuộc tính danh mục trường không hợp lệ.")
            if name in entry:
                entry[name] = tuple(entry[name])
        try:
            definitions.append(FieldDefinition(**entry))
        except TypeError as exc:
            raise ValueError("Thuộc tính danh mục trường không hợp lệ.") from exc
    return FieldRegistry(definitions, loaded=True)


class FieldRegistryRepository:
    def __init__(self, root):
        self.root = Path(root)
        self.path = self.root.parent / REGISTRY_PATH
        self.backup = self.root.parent / "Backups" / "field_registry.previous.json"
        self.raw = None
        self.registry = FieldRegistry()
        self.stamp = None
        self.catalog = None
        self._preview_cache = None
        self.reload()

    def reload(self):
        try:
            raw = _read(self.path)
            self.raw = raw
            self.registry = decode_registry(raw) if raw is not None else FieldRegistry()
        except (OSError, ValueError, TypeError, KeyError, AttributeError):
            try:
                backup = _read(self.backup)
                recovered = decode_registry(backup) if backup is not None else self.registry
            except (OSError, ValueError, TypeError, KeyError, AttributeError):
                recovered = self.registry
            self.registry = FieldRegistry(recovered.definitions, loaded=recovered.loaded,
                                          warning="Không đọc được cấu hình. Khôi phục bản hợp lệ trong Danh mục trường.")

    def preview(self, *, force=False, task=None):
        if task is not None:
            task.checkpoint()
        try:
            stamp = _stamp(catalog_path(self.root))
        except OSError:
            stamp = None
        if force or self.catalog is None or stamp != self.stamp or not self.catalog.valid:
            catalog = read_field_catalog(self.root, legacy=False, previous=self.catalog, task=task)
            try:
                unchanged = stamp == _stamp(catalog_path(self.root))
            except OSError:
                unchanged = False
            if not unchanged:
                catalog = replace(catalog, valid=False, warning="Word đang lưu danh mục. Hãy đồng bộ lại.")
            self.stamp, self.catalog = stamp, catalog
        catalog = self.catalog
        registry, revision = self.registry, self.raw
        if not catalog.valid:
            return SyncPreview(catalog, stamp, revision, (), (), ())
        if self._preview_cache is not None:
            cached_registry, cached = self._preview_cache
            if cached_registry is registry and cached.catalog is catalog and cached.stamp == stamp:
                return cached
        active = {field_key(entry.canonical_name): entry for entry in registry.active}
        declared = {field_key(entry.name) for entry in catalog.declarations}
        added, changed = [], []
        for order, entry in enumerate(catalog.declarations):
            current = active.get(field_key(entry.name))
            source_type = self._type(entry, current)
            if current is None:
                added.append(entry.name)
            elif (current.canonical_name, current.display_name, current.group, current.sort_order, current.source_type) != (
                    entry.name, entry.display_name, entry.group, order, source_type):
                changed.append(entry.name)
        removed = tuple(entry.canonical_name for key, entry in active.items() if key not in declared)
        preview = SyncPreview(catalog, stamp, revision, tuple(added), removed, tuple(changed))
        self._preview_cache = registry, preview
        return preview

    @staticmethod
    def _type(entry, previous=None):
        if is_identifier(entry.name) or (previous and any(
                map(is_identifier, (previous.canonical_name, *previous.alternate_names)))):
            return "identifier"
        return entry.data_type or "text"

    def apply(self, preview, renames=None):
        if (not preview.catalog.valid or preview.revision != self.raw
                or preview.stamp != _stamp(catalog_path(self.root))):
            raise ValueError("Nguồn hoặc cấu hình vừa thay đổi. Hãy xem trước lại.")
        renames = renames or {}
        if (not renames.keys() <= set(preview.added) or not set(renames.values()) <= set(preview.removed)
                or len(renames.values()) != len(set(renames.values()))):
            raise ValueError("Ánh xạ đổi tên phải ghép một trường bị bỏ với một trường mới.")
        existing = {field_key(entry.canonical_name): entry for entry in self.registry.definitions}
        active = []
        for index, declaration in enumerate(preview.catalog.declarations):
            name = declaration.name
            old = existing.get(field_key(renames.get(name, name)))
            attributes = dict(canonical_name=name, display_name=declaration.display_name,
                              group=declaration.group, sort_order=index, source_type=self._type(declaration, old))
            if old:
                historical = old.former_names
                if field_key(old.canonical_name) != field_key(name):
                    historical = tuple(dict.fromkeys((*historical, old.canonical_name)))
                active.append(replace(old, **attributes, former_names=historical, status="active"))
            else:
                active.append(FieldDefinition(uuid4().hex, **attributes))
        active_ids = {entry.field_id for entry in active}
        retired = [replace(entry, status="retired") for entry in self.registry.definitions
                   if entry.field_id not in active_ids]
        return self._commit(FieldRegistry((*active, *retired), loaded=True))

    def configure(self, field_id, **changes):
        if changes.keys() - {"aliases", "data_type", "default_value", "rule_kind", "rule_parameters", "choices", "description"}:
            raise ValueError("Thuộc tính phải được khai báo trong tài liệu Word.")
        entry = self.registry.by_id[field_id]
        updated = replace(entry, **changes)
        if updated.validate(updated.default_value):
            raise ValueError("Giá trị mặc định không thỏa điều kiện của trường.")
        return self._commit(FieldRegistry(
            (updated if item.field_id == field_id else item for item in self.registry.definitions), loaded=True))

    def restore(self):
        raw = _read(self.backup)
        if raw is None:
            raise ValueError("Chưa có bản cấu hình trước đó.")
        restored = decode_registry(raw)
        # Keep references created since the backup addressable.
        definitions = []
        for entry in restored.definitions:
            current = self.registry.by_id.get(entry.field_id)
            if current is not None:
                historical = tuple(dict.fromkeys(name for name in
                    (*entry.former_names, current.canonical_name, *current.former_names)
                    if field_key(name) != field_key(entry.canonical_name)
                    and (restored.resolve(name) in (None, entry))))
                entry = replace(entry, former_names=historical)
            definitions.append(entry)
        for entry in self.registry.definitions:
            if entry.field_id not in restored.by_id and restored.resolve(entry.canonical_name) is None:
                aliases = tuple(name for name in entry.aliases if restored.resolve(name) is None)
                former = tuple(name for name in entry.former_names if restored.resolve(name) is None)
                definitions.append(replace(entry, aliases=aliases, former_names=former, status="retired"))
        return self._commit(FieldRegistry(definitions, loaded=True), preserve_backup=True)

    def _commit(self, registry, *, preserve_backup=False):
        raw = json.dumps({"version": SCHEMA_VERSION, "fields": [asdict(entry) for entry in registry.definitions]},
                         ensure_ascii=False, indent=2).encode("utf-8")
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with write_lock(self.path, temporary=True):
            if _read(self.path) != self.raw:
                raise ValueError("Một phiên khác vừa sửa danh mục. Hãy đồng bộ lại.")
            if raw != self.raw:
                if self.raw is not None and not preserve_backup and not self.registry.warning:
                    self.backup.parent.mkdir(parents=True, exist_ok=True)
                    self._write(self.backup, self.raw)
                self._write(self.path, raw)
            self.raw, self.registry = raw, registry
        return registry

    @staticmethod
    def _write(path, raw):
        with staged_file(path) as staging, staging.open("wb") as stream:
            stream.write(raw)
            stream.flush()
            os.fsync(stream.fileno())
