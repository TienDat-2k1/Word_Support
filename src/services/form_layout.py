"""Versioned input layouts and scope resolution for a workspace."""
import json
import os
from dataclasses import asdict, dataclass, field, replace
from datetime import datetime, timezone
from pathlib import Path
from uuid import uuid4

from src.services.data_validation import NUMERIC_RULES, check_rule, compile_rule
from src.services.placeholder_service import is_blank, split_record
from src.utils.file_utils import reserve_path, staged_file, write_lock

FORMS_PATH = "config/forms/layouts.json"
SCOPES = {"shared": "Dùng chung", "personal": "Hồ sơ cá nhân",
          "set": "Bộ biểu mẫu", "template": "Biểu mẫu Word"}
WIDGETS = {"auto": "Theo kiểu dữ liệu", "text": "Văn bản một dòng", "multiline": "Văn bản nhiều dòng",
           "date": "Ngày tháng", "choice": "Danh sách lựa chọn", "boolean": "Có / Không",
           "time": "Giờ", "integer": "Số nguyên", "number": "Số thập phân"}
WIDGET_RULES = {kind: kind for kind in ("date", "time", "integer", "number")}
SCHEMA_VERSION = 1
MAX_BYTES = 8 * 1024 * 1024


@dataclass(frozen=True)
class FormField:
    field_id: str
    label: str = ""
    widget: str = "auto"
    hint: str = ""
    tooltip: str = ""
    default: str = ""
    read_only: bool = False
    pinned: bool = False
    span: int = 1
    column: int = -1
    new_row: bool = False
    width: int = 0
    height: int = 3
    side_label: bool = False
    required: bool = False
    rule: str = ""
    parameters: tuple[str, ...] = ()
    choices: tuple[str, ...] = ()
    error: str = ""

    def input_kind(self, definition):
        data_type = definition.effective_type if definition else "text"
        if data_type == "identifier":
            return "multiline" if self.widget == "multiline" else "text"
        if self.widget != "auto":
            return self.widget
        return data_type if data_type in ("date", "choice", "time", "number") else "text"

    def options(self, definition):
        if self.input_kind(definition) == "boolean":
            return ("Có", "Không")
        return self.choices or (definition.choices if definition else ())

    def problem(self, value, definition):
        if is_blank(value):
            return check_rule(compile_rule("required"), value) if self.required else ""
        rules = []
        if self.widget != "auto" and (kind := WIDGET_RULES.get(self.input_kind(definition))):
            rules.append(compile_rule(kind))
        if self.rule and not (self.rule in NUMERIC_RULES and definition
                              and definition.effective_type == "identifier"):
            rules.append(compile_rule(self.rule, self.parameters))
        for rule in rules:
            if error := check_rule(rule, value):
                return self.error or error
        if self.input_kind(definition) in ("choice", "boolean") and self.options(definition):
            if value not in self.options(definition):
                return self.error or "Chọn một giá trị trong danh sách."
        return ""


@dataclass(frozen=True)
class FormGroup:
    group_id: str
    title: str
    columns: int = 2
    fields: tuple[FormField, ...] = ()


@dataclass(frozen=True)
class FormLayout:
    form_id: str
    form_name: str = "Cấu hình mới"
    scope: str = "shared"
    scope_id: str = ""
    groups: tuple[FormGroup, ...] = ()
    created_at: str = ""
    updated_at: str = ""
    schema_version: int = SCHEMA_VERSION


def new_layout(**kwargs):
    return FormLayout(uuid4().hex, **kwargs)


def suggested_groups(registry, names=None):
    """Use registry order and identities, including only resolvable template fields."""
    allowed = None if names is None else {registry.identity(name)[1] for name in names}
    groups = {}
    for definition in registry.active:
        if allowed is None or definition.field_id in allowed:
            span = 2 if definition.effective_type == "text" else 1
            groups.setdefault(definition.group, []).append(FormField(definition.field_id, span=span))
    return tuple(FormGroup(uuid4().hex, title, fields=tuple(items)) for title, items in groups.items())


def placements(items, columns):
    """Pack in reading order, wrapping spans and explicit column positions."""
    row = next_column = 0
    for item in items:
        span = min(item.span, columns)
        column = min(item.column, columns - span) if item.column >= 0 else next_column
        if column < next_column or column + span > columns or (item.new_row and next_column):
            row += 1
            column = min(item.column, columns - span) if item.column >= 0 else 0
        yield row, column, span
        next_column = column + span
        if next_column == columns:
            row += 1
            next_column = 0


def _decode(raw):
    if len(raw) > MAX_BYTES:
        raise ValueError("Tệp cấu hình vượt quá 8 MiB.")
    try:
        return json.loads(raw)
    except RecursionError as exc:
        raise ValueError("Cấu trúc JSON của cấu hình quá sâu.") from exc


def _read_file(path):
    try:
        with Path(path).open("rb") as stream:
            raw = stream.read(MAX_BYTES + 1)
    except FileNotFoundError:
        return None
    if len(raw) > MAX_BYTES:
        raise ValueError("Tệp cấu hình vượt quá 8 MiB.")
    return raw


def read_layout(path):
    raw = _read_file(path)
    if raw is None:
        raise FileNotFoundError(f"Không tìm thấy cấu hình: {path}")
    data = _decode(raw)
    if not isinstance(data, dict):
        raise ValueError("Cấu trúc biểu mẫu không hợp lệ.")
    names = data.pop("field_names", {})
    if not isinstance(names, dict) or not all(isinstance(value, str) for value in names.values()):
        raise ValueError("Tên tham chiếu trường trong tệp không hợp lệ.")
    return decode_layout(data), names


def export_layout(path, layout, field_names=None):
    data = asdict(layout)
    decode_layout(json.loads(json.dumps(data)))
    if field_names:
        data["field_names"] = field_names
    write_json(path, data)


def _strings(values):
    if not isinstance(values, list) or not all(isinstance(value, str) for value in values):
        raise ValueError("Danh sách giá trị trong cấu hình không hợp lệ.")
    return tuple(values)


def _decode_field(raw):
    entry = FormField(**{**raw, "parameters": _strings(raw.get("parameters", [])),
                        "choices": _strings(raw.get("choices", []))})
    for key in ("field_id", "label", "widget", "hint", "tooltip", "default", "rule", "error"):
        if not isinstance(getattr(entry, key), str):
            raise ValueError("Thuộc tính trường không hợp lệ.")
    for key in ("read_only", "pinned", "new_row", "side_label", "required"):
        if type(getattr(entry, key)) is not bool:
            raise ValueError("Thuộc tính bật/tắt không hợp lệ.")
    for key, low, high in (("span", 1, 3), ("column", -1, 2), ("width", 0, 2000), ("height", 2, 30)):
        if type(value := getattr(entry, key)) is not int or not low <= value <= high:
            raise ValueError("Kích thước hoặc vị trí trường không hợp lệ.")
    if not entry.field_id or entry.widget not in WIDGETS:
        raise ValueError("Mã trường hoặc kiểu nhập không hợp lệ.")
    if entry.rule:
        compile_rule(entry.rule, entry.parameters)
    return entry


def decode_layout(raw):
    try:
        if type(raw["schema_version"]) is not int or raw["schema_version"] != SCHEMA_VERSION:
            raise ValueError("Phiên bản cấu hình biểu mẫu chưa được hỗ trợ.")
        if not isinstance(raw["groups"], list):
            raise ValueError("Danh sách nhóm biểu mẫu không hợp lệ.")
        groups = []
        for group in raw["groups"]:
            if not isinstance(group["fields"], list):
                raise ValueError("Danh sách trường của nhóm không hợp lệ.")
            groups.append(FormGroup(**{**group, "fields": tuple(map(_decode_field, group["fields"]))}))
        layout = FormLayout(**{**raw, "groups": tuple(groups)})
        for key in ("form_id", "form_name", "scope", "scope_id", "created_at", "updated_at"):
            if not isinstance(getattr(layout, key), str):
                raise ValueError("Thuộc tính cấu hình không hợp lệ.")
        if (not layout.form_id or not layout.form_name.strip() or layout.scope not in SCOPES
                or bool(layout.scope_id) != (layout.scope in ("set", "template"))):
            raise ValueError("Tên hoặc phạm vi cấu hình không hợp lệ.")
        fields, identifiers = set(), set()
        for group in groups:
            if (not isinstance(group.group_id, str) or not group.group_id or group.group_id in identifiers
                    or not isinstance(group.title, str) or not group.title.strip()
                    or type(group.columns) is not int or not 1 <= group.columns <= 3):
                raise ValueError("Nhóm hoặc số cột không hợp lệ.")
            identifiers.add(group.group_id)
            for item in group.fields:
                if item.field_id in fields:
                    raise ValueError("Một trường chỉ được xuất hiện một lần trong bố cục.")
                fields.add(item.field_id)
        return layout
    except (AttributeError, KeyError, TypeError) as exc:
        raise ValueError("Cấu trúc biểu mẫu không hợp lệ.") from exc


@dataclass
class FormLibrary:
    layouts: dict[str, FormLayout] = field(default_factory=dict)
    active: frozenset[str] = frozenset()

    def applicable(self, templates=(), set_name=""):
        priority = {"template": 0, "set": 1, "personal": 2, "shared": 3}
        return tuple(sorted((layout for key, layout in self.layouts.items() if key in self.active and (
            layout.scope in ("shared", "personal")
            or layout.scope == "template" and layout.scope_id in templates
            or layout.scope == "set" and layout.scope_id == set_name
        )), key=lambda layout: (priority[layout.scope], layout.scope_id)))

    def with_layout(self, layout, activate):
        layouts = {**self.layouts, layout.form_id: layout}
        active = self.active - {layout.form_id}
        if activate:
            scope = layout.scope, layout.scope_id
            active = {key for key in active if (layouts[key].scope, layouts[key].scope_id) != scope}
            active = frozenset((*active, layout.form_id))
        return FormLibrary(layouts, active)


def decode_library(raw):
    try:
        data = _decode(raw)
        if type(data["schema_version"]) is not int or data["schema_version"] != SCHEMA_VERSION:
            raise ValueError("Phiên bản kho cấu hình chưa được hỗ trợ.")
        if not isinstance(data["layouts"], list):
            raise ValueError("Danh sách cấu hình biểu mẫu không hợp lệ.")
        entries = tuple(map(decode_layout, data["layouts"]))
        layouts = {layout.form_id: layout for layout in entries}
        active = frozenset(_strings(data["active"]))
        scopes = {(layouts[key].scope, layouts[key].scope_id) for key in active}
        if len(entries) != len(layouts) or len(scopes) != len(active):
            raise ValueError("Kho cấu hình chứa mã hoặc phạm vi đang dùng bị trùng.")
        return FormLibrary(layouts, active)
    except (AttributeError, KeyError, TypeError) as exc:
        raise ValueError("Kho cấu hình không hợp lệ.") from exc


def write_json(path, data):
    encoded = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
    if len(encoded) > MAX_BYTES:
        raise ValueError("Tệp cấu hình vượt quá 8 MiB.")
    _write_bytes(path, encoded)


def _write_bytes(path, raw):
    with staged_file(path) as staging, staging.open("wb") as stream:
        stream.write(raw)
        stream.flush()
        os.fsync(stream.fileno())


class FormRepository:
    def __init__(self, root):
        self.path = Path(root) / FORMS_PATH
        self.backup = self.path.with_suffix(".json.bak")
        self.reload()

    def reload(self):
        self.warning = ""
        self.library = FormLibrary()
        self.raw = None
        try:
            self.raw = _read_file(self.path)
            if self.raw is not None:
                self.library = decode_library(self.raw)
        except (OSError, ValueError):
            self.warning = "Không đọc được cấu hình trường nhập. Đang dùng bố cục dự phòng."

    def save(self, layout, activate):
        stamp = datetime.now(timezone.utc).isoformat(timespec="seconds")
        layout = replace(layout, created_at=layout.created_at or stamp, updated_at=stamp)
        library = self.library.with_layout(layout, activate)
        self._commit(library)
        return layout

    def delete(self, form_id):
        layouts = dict(self.library.layouts)
        if form_id not in layouts:
            raise ValueError("Cấu hình không còn trong kho.")
        del layouts[form_id]
        self._commit(FormLibrary(layouts, self.library.active - {form_id}))

    def rename_target(self, scope, old, new):
        if not old or old == new:
            return
        self.reload()
        layouts = self.library.layouts
        moving = {key: replace(layout, scope_id=new) for key, layout in layouts.items()
                  if (layout.scope, layout.scope_id) == (scope, old)}
        if not moving:
            return
        active = self.library.active
        if any((layouts[key].scope, layouts[key].scope_id) == (scope, new) for key in active):
            active = active - moving.keys()
        self._commit(FormLibrary({**layouts, **moving}, frozenset(active)))

    def restore(self):
        previous = _read_file(self.backup)
        if previous is None:
            raise ValueError("Chưa có bản sao cấu hình trường nhập.")
        self._commit(decode_library(previous), preserve_backup=True)

    def _commit(self, library, *, preserve_backup=False):
        data = {"schema_version": SCHEMA_VERSION, "active": sorted(library.active),
                "layouts": list(map(asdict, library.layouts.values()))}
        raw = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        decode_library(raw)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with write_lock(self.path, temporary=True):
            current = _read_file(self.path)
            if current != self.raw:
                raise OSError("Kho cấu hình đã thay đổi. Mở lại trình thiết kế trước khi lưu.")
            if current is not None:
                if self.warning:
                    with reserve_path(self.path.parent, "layouts.invalid.json") as saved:
                        _write_bytes(saved, current)
                elif not preserve_backup:
                    _write_bytes(self.backup, current)
            _write_bytes(self.path, raw)
        self.library, self.raw, self.warning = library, raw, ""


def layout_fields(layout):
    return {entry.field_id: entry for group in layout.groups for entry in group.fields}


class FormValidation:
    """Combines additional rules. The Word and registry rules remain in their existing engine."""

    def __init__(self, library, registry, names, set_name, template_fields):
        self.registry = registry
        applicable = library.applicable(tuple(names), set_name)
        self.shared = self._fields(layout for layout in applicable if layout.scope != "template")
        self.scoped = {layout.scope_id: self._fields((layout,)) for layout in applicable if layout.scope == "template"}
        self.profile_entries = {key: list(entries) for key, entries in self.shared.items()}
        self.template_fields = {}
        for name, fields in template_fields.items():
            specific = self.scoped.get(name, {})
            for key in fields.keys() & specific.keys():
                self.profile_entries.setdefault(key, []).extend(specific[key])
            checks = self.shared.keys() | specific.keys()
            self.template_fields[name] = {key: field for key, field in fields.items() if key in checks}

    def _fields(self, layouts):
        result = {}
        for layout in layouts:
            for key, entry in layout_fields(layout).items():
                definition = self.registry.by_id.get(key)
                if (definition and definition.status == "active" and
                        (entry.required or entry.rule or entry.widget in WIDGET_RULES
                         or entry.input_kind(definition) in ("choice", "boolean") and entry.options(definition))):
                    result.setdefault(key, []).append(entry)
        return result

    @staticmethod
    def _results(definition, value, entries):
        if definition is None or definition.status != "active":
            return False, ()
        return (any(entry.required for entry in entries),
                tuple(dict.fromkeys(error for entry in entries if (error := entry.problem(value, definition)))))

    def profile(self, field, value):
        definition = self.registry.resolve(field)
        entries = self.profile_entries.get(definition.field_id, ()) if definition else ()
        return self._results(definition, value, entries)

    def word(self, template, field, value):
        definition = self.registry.resolve(field)
        if definition is None:
            return ()
        key = definition.field_id
        entries = (*self.shared.get(key, ()), *self.scoped.get(template, {}).get(key, ()))
        return self._results(definition, value, entries)[1]
