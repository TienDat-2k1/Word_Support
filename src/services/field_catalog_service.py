"""Read field declarations from the Word document in the template root."""
import re
import unicodedata
from dataclasses import dataclass, replace
from functools import lru_cache
from hashlib import sha256
from io import BytesIO
from pathlib import Path

from src.services.formatter_registry import FORMATTERS
from src.services.placeholder_legacy import has_document_delimiter, scan_document_tags
from src.services.placeholder_service import PlaceholderError, parse_expression, split_record
from src.utils.date_utils import is_date_field
from src.utils.file_utils import read_office_bytes, validate_office_archive
from src.utils.text_utils import fold

FIELD_CATALOG_NAME = "Các trường.docx"
LEGACY_CATALOG_NAMES = ("Fields.docx", "Các trường.doc")
_CATALOG_NAMES = frozenset(name.casefold() for name in (FIELD_CATALOG_NAME, *LEGACY_CATALOG_NAMES))
DEFAULT_GROUP = "Mặc định"
_LIST_MARKER = re.compile(r"^\s*(?:[-–—•●▪]|\d+[.)])\s+")
_GROUP = re.compile(r"^\s*(?:\[([^\[\]]+)\]|(?:nhóm|group)\s*:\s*(.+))$", re.IGNORECASE)
_DATA_TYPES = {"text": "text", "van ban": "text", "date": "date", "ngay": "date",
               "number": "number", "so": "number", "choice": "choice", "lua chon": "choice",
               "time": "time", "gio": "time", "identifier": "identifier", "ma dinh danh": "identifier"}


def normalize_field(value):
    text = "".join(char for char in value if unicodedata.category(char) != "Cf")
    return unicodedata.normalize("NFC", " ".join(text.split()))


@lru_cache(maxsize=8192)
def field_key(value):
    return normalize_field(value).casefold()


def is_field_catalog(path):
    return unicodedata.normalize("NFC", str(path).replace("\\", "/")).casefold() in _CATALOG_NAMES


@dataclass(frozen=True)
class FieldDeclaration:
    name: str
    display_name: str
    group: str
    data_type: str = ""


@dataclass(frozen=True)
class FieldCatalog:
    filename: str = ""
    fields: tuple[str, ...] = ()
    date_fields: tuple[str, ...] = ()
    warning: str = ""
    declarations: tuple[FieldDeclaration, ...] = ()
    valid: bool = False
    digest: str = ""


def _table_lines(table, group):
    rows = iter(table.rows)
    first = next(rows, None)
    if first is None:
        return
    headers = [fold(normalize_field(cell.text)) for cell in first.cells]
    if "ten truong" in headers:
        for row in rows:
            cells = {key: cell.text.strip() for key, cell in zip(headers, row.cells)}
            if not any(cells.values()):
                continue
            yield cells.get("ten truong", ""), cells.get("nhom") or group, cells.get("kieu du lieu", "")
    else:
        # Existing documents can put explicit tags in layout tables.
        seen = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                for paragraph in cell.paragraphs:
                    if has_document_delimiter(paragraph.text):
                        yield paragraph.text, group, ""


def _lines(document):
    from docx.table import Table

    group = DEFAULT_GROUP
    classifications = {}
    for block in document.iter_inner_content():
        if isinstance(block, Table):
            yield from _table_lines(block, group)
            continue
        text = block.text.strip()
        style_id = block._p.style
        if style_id not in classifications:
            style = block.style
            classifications[style_id] = ("heading" if style and (
                style.style_id.startswith("Heading") or style.element.xpath("./w:pPr/w:outlineLvl"))
                else "title" if style and style.style_id in {"Title", "Subtitle"} else "")
        kind = classifications[style_id]
        if match := _GROUP.fullmatch(text):
            group = normalize_field(match[1] or match[2])
        elif kind == "heading":
            if text:
                group = normalize_field(text)
        elif kind == "title":
            continue
        elif text:
            for line in text.splitlines():
                yield _LIST_MARKER.sub("", line).strip(), group, ""


def parse_catalog(document, filename=FIELD_CATALOG_NAME):
    entries, issues = {}, []
    fatal = False
    for raw, group, kind in _lines(document):
        declared_type = _DATA_TYPES.get(fold(normalize_field(kind)), "")
        if kind and not declared_type:
            issues.append(f"Kiểu dữ liệu chưa hỗ trợ cho {raw}: {kind}")
            fatal = True
        candidates = []
        if has_document_delimiter(raw):
            for _, _, tag, body, error, _ in scan_document_tags(raw):
                try:
                    if error:
                        raise PlaceholderError(error)
                    expression = parse_expression(body)
                except PlaceholderError as exc:
                    issues.append(f"{tag}: {exc}")
                    fatal = True
                    continue
                if not expression.system:
                    candidates.append((split_record(expression.source)[1], expression.uses_date))
        else:
            try:
                expression = parse_expression(raw)
                if not expression.system and expression.offset is None and not expression.formatters and "|" not in raw:
                    candidates.append((split_record(expression.source)[1], False))
                elif not expression.system:
                    issues.append(f"Tên trường không hợp lệ: {raw}")
                    fatal = True
            except PlaceholderError as exc:
                issues.append(f"{raw}: {exc}")
                fatal = True
        for name, date in candidates:
            clean = normalize_field(name)
            if not clean or any(unicodedata.category(char) == "Cc" for char in clean):
                issues.append(f"Tên trường không hợp lệ: {name}")
                fatal = True
                continue
            key = field_key(clean)
            if key in FORMATTERS:
                continue
            inferred = declared_type or ("date" if date or is_date_field(clean) else "")
            if key in entries:
                issues.append(f"Trùng trường: {clean}")
                if inferred and not entries[key].data_type:
                    entries[key] = replace(entries[key], data_type=inferred)
            else:
                entries[key] = FieldDeclaration(clean, name, normalize_field(group) or DEFAULT_GROUP, inferred)
    declarations = tuple(entries.values())
    if not declarations and not issues:
        issues.append("Tệp danh mục chưa có khai báo trường dữ liệu.")
    return FieldCatalog(filename, tuple(entry.name for entry in declarations),
                        tuple(entry.name for entry in declarations if entry.data_type == "date"),
                        "\n".join(issues), declarations, not fatal)


def catalog_path(root, *, legacy=False):
    root = Path(root)
    path = root / FIELD_CATALOG_NAME
    if path.exists() or path.is_symlink():
        return path
    try:
        candidates = {field_key(item.name): item for item in sorted(root.iterdir()) if is_field_catalog(item.name)}
    except FileNotFoundError:
        return path
    names = (FIELD_CATALOG_NAME, *(LEGACY_CATALOG_NAMES if legacy else LEGACY_CATALOG_NAMES[:1]))
    return next((candidates[field_key(name)] for name in names if field_key(name) in candidates), path)


def read_field_catalog(root, *, task=None, legacy=True, previous=None):
    from src.services.task_service import TaskCancelled

    path = Path(root) / FIELD_CATALOG_NAME
    try:
        path = catalog_path(root, legacy=legacy)
        if task is not None:
            task.checkpoint()
        if path.is_symlink():
            raise ValueError("Tệp danh mục phải nằm trong thư mục biểu mẫu.")
        digest = ""
        if path.suffix.lower() == ".doc":
            from src.services.word_input_service import inspect_input, prepare_document

            _, document, _ = prepare_document(inspect_input(path, task=task), task=task)
        else:
            payload = read_office_bytes(path)
            digest = sha256(payload).hexdigest()
            if previous and previous.valid and previous.digest == digest and previous.filename == path.name:
                return previous

            from docx import Document

            with BytesIO(payload) as stream:
                validate_office_archive(stream)
                document = Document(stream)
        return replace(parse_catalog(document, path.name), digest=digest)
    except TaskCancelled:
        raise
    except FileNotFoundError:
        return FieldCatalog(path.name, warning=f"Thiếu {path.name} ở thư mục gốc biểu mẫu.")
    except PermissionError:
        return FieldCatalog(path.name, warning=f"{path.name} đang bị khóa hoặc thiếu quyền đọc. Hãy thử lại sau.")
    except Exception:
        return FieldCatalog(path.name, warning=f"Không đọc được danh mục trường {path.name}. Hãy kiểm tra định dạng DOCX.")
