"""Lập bản xem trước và cập nhật các ô Excel."""
import math
import re
import warnings
from collections import Counter
from contextlib import contextmanager
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, MergedCell
from openpyxl.styles.numbers import is_datetime, is_timedelta_format
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.exceptions import IllegalCharacterError

from src.services.import_service import LEADING_ZERO_KEYS, MAX_COLS, MAX_ROWS, NAME_HEADERS, TARGET_NAME, _cell_text, norm
from src.utils.date_utils import parse_date
from src.utils.file_utils import file_digest, staged_file, validate_office_archive, write_lock
from src.utils.text_utils import fold


class XlsxError(RuntimeError):
    """Không thể cập nhật tệp Excel theo thông tin đã nhập."""


@dataclass(frozen=True)
class XlsxChange:
    name: str
    sheet: str
    row: int
    column: int
    before: str
    after: str
    value: str | int | float | bool | date | time | timedelta | None = None

    @property
    def address(self):
        return f"{get_column_letter(self.column)}{self.row}"


@dataclass(frozen=True)
class XlsxPlan:
    path: Path
    origin: str | None
    revision: str
    changes: tuple[XlsxChange, ...]
    skipped: tuple[str, ...]
    append_row: int | None = None
    append_table: str = ""
    extend_filter: bool = False
    previous_row: int | None = None


@dataclass(frozen=True)
class XlsxTarget:
    path: Path
    revision: str
    sheets: tuple[str, ...]
    sheet: str
    header_row: int
    headers: tuple[str, ...]
    first_header_row: int


@dataclass(frozen=True)
class XlsxRows:
    last_row: int
    matches: tuple[tuple[int, str], ...]
    automatic: int | None
    key_header: str


RECORD_NAME = ""
_FIELD_ALIASES = (
    {"ma ho so", "ma hs", "so ho so", "so hs", "id ho so"},
    {"ho va ten", "ho ten", "ten day du", "ho va ten nguoi nhap"},
    {"cccd", "so cccd", "can cuoc", "so can cuoc", "can cuoc cong dan", "so can cuoc cong dan"},
    {"dien thoai", "so dien thoai", "sdt"},
)
MAX_XLSX_SCAN_ROWS = MAX_ROWS * 4
_ZERO_MASK = re.compile(r"[0 ()-]+\Z")
_FORMAT_LITERALS = re.compile(r'"[^"]*"|\[[^\]]*\]|[\\_*].')


def _source_changed():
    return XlsxError("Tệp Excel nguồn đã thay đổi. Hãy mở lại tệp và xem lại các ô trước khi ghi.")


@contextmanager
def _open_workbook(path, check_revision):
    unsupported = ("xl/activex/", "xl/ctrlprops/", "xl/drawings/", "xl/embeddings/",
                   "xl/slicer", "xl/pivot", "xl/vba", "customxml/", "_xmlsignatures/")
    with path.open("rb") as stream:
        try:
            validate_office_archive(stream)
            revision = file_digest(stream)
            check_revision(revision)
            with ZipFile(stream) as archive:
                if any(name.lower().startswith(unsupported) for name in archive.namelist()):
                    raise XlsxError("Tệp Excel chứa đối tượng nâng cao có thể bị mất khi lưu. "
                                    "Hãy dùng tệp .xlsx dạng bảng thông thường.")
            stream.seek(0)
            with warnings.catch_warnings(record=True) as captured:
                warnings.simplefilter("always", UserWarning)
                workbook = load_workbook(stream, rich_text=True)
        except (BadZipFile, ValueError, KeyError) as exc:
            raise XlsxError(f"Không đọc được cấu trúc tệp Excel: {exc}") from exc
        try:
            if any(issubclass(item.category, UserWarning) for item in captured):
                raise XlsxError("Tệp Excel có thành phần mà thư viện ghi Excel có thể làm mất.")
            if file_digest(stream) != revision:
                raise _source_changed()
            yield workbook, revision
        finally:
            workbook.close()


def read_xlsx_target(path, sheet=None, header_row=None, *, task=None):
    path = Path(path).resolve()
    if path.suffix.lower() != ".xlsx":
        raise XlsxError("Chọn bảng Excel có đuôi .xlsx.")
    with _open_workbook(path, lambda _: None) as (workbook, revision):
        names = tuple(item.title for item in workbook.worksheets if item.sheet_state == "visible")
        if not names:
            raise XlsxError("Tệp Excel không có trang tính đang hiển thị.")
        sheet = sheet if sheet in names else names[0]
        worksheet = workbook[sheet]
        if header_row is not None and not 1 <= header_row <= MAX_XLSX_SCAN_ROWS:
            raise XlsxError(f"Chọn dòng tiêu đề trong khoảng 1–{MAX_XLSX_SCAN_ROWS}.")
        first_row, first_headers = 1, ()
        for row in range(1, min(50, worksheet.max_row) + 1):
            if task is not None:
                task.checkpoint()
            if headers := _xlsx_headers(worksheet, row):
                first_row, first_headers = row, headers
                break
        row = header_row or first_row
        headers = first_headers if row == first_row else _xlsx_headers(worksheet, row)
        if len(headers) > MAX_COLS:
            raise XlsxError(f"Dòng tiêu đề có hơn {MAX_COLS} cột. Hãy chọn trang tính hoặc dòng tiêu đề khác.")
    return XlsxTarget(path, revision, names, sheet, row, headers, first_row)


def _xlsx_headers(sheet, row):
    values = [_cell_text(cell.value) for cell in sheet[row]]
    while values and not values[-1]:
        values.pop()
    return tuple(values)


def trusted_xlsx_source(store, target, source):
    return bool(source and str(target.path) == source["path"] and target.sheet == source["sheet"]
                and target.header_row == target.first_header_row
                and store.xlsx_origin(source["path"], target.revision) == source["revision"])


def match_xlsx_columns(headers, fields, aliases=None, remembered=None, *, linked=None, exact=None, registry=None):
    """Ưu tiên cách ghép đã xác nhận, rồi mới suy ra từ tiêu đề."""
    normalized = {field: norm(field) for field in fields}
    names = [norm(header) for header in headers]
    occurrences = Counter(names)
    proposed = {}
    for column, header in enumerate(names, 1):
        if not headers[column - 1]:
            continue
        unique = bool(header and occurrences[header] == 1)
        alias = (aliases or {}).get(header)
        if alias == TARGET_NAME:
            alias = RECORD_NAME
        saved = ((exact or {}).get(column), (remembered or {}).get(header) if unique else None,
                 (linked or {}).get(column), alias if unique else None)
        confirmed = next(((rank, field) for rank, field in enumerate(saved) if field in normalized), None)
        if confirmed is not None:
            proposed[column] = confirmed
            continue
        if not unique:
            continue
        candidates = ([RECORD_NAME] if header in NAME_HEADERS and RECORD_NAME in normalized else
                      [field for field, label in normalized.items() if label == header])
        if registry is not None and (definition := registry.resolve(headers[column - 1])):
            literal = headers[column - 1]
            candidates = [literal] if literal in normalized else [
                field for field in normalized if registry.resolve(field) == definition]
        if not candidates:
            group = next((group for group in _FIELD_ALIASES if header in group), ())
            candidates = [field for field, label in normalized.items() if label in group]
        if len(candidates) == 1:
            proposed[column] = 4, candidates[0]
    best = {}
    counts = Counter(proposed.values())
    for rank, field in proposed.values():
        best[field] = min(rank, best.get(field, rank))
    return {column: field for column, (rank, field) in proposed.items()
            if rank == best[field] and counts[rank, field] == 1}


def xlsx_record_values(record):
    return {**record["values"], RECORD_NAME: record["name"]}


def _target_revision(target):
    def check(revision):
        if revision != target.revision:
            raise _source_changed()
    return check


def _validate_mapping(target, values, mapping):
    if (not mapping or len(set(mapping.values())) != len(mapping)
            or any(not 1 <= column <= len(target.headers) or not target.headers[column - 1]
                   or field not in values for column, field in mapping.items())):
        raise XlsxError("Chọn ít nhất một cột có tiêu đề và ghép mỗi trường với đúng một cột.")


def _identifier_cell(cell):
    value = _cell_text(cell.value)
    width = _identifier_width(_format_pattern(cell.number_format))
    if cell.data_type == "n" and value.isascii() and value.isdigit() and width:
        return value.zfill(width)
    return value


def _record_code(target, column, field):
    return norm(field) in _FIELD_ALIASES[0] or norm(target.headers[column - 1]) in _FIELD_ALIASES[0]


def _last_data_row(sheet, header_row):
    # Excel có thể lưu nhiều hàng chỉ chứa định dạng. Bỏ qua các ô trống đã tạo sẵn.
    return max((cell.row for cell in sheet._cells.values() if cell.value is not None), default=header_row)


def find_xlsx_rows(target, record, mapping, linked_row=None, *, task=None):
    values = xlsx_record_values(record)
    _validate_mapping(target, values, mapping)
    codes = [(column, field) for column, field in mapping.items()
             if _record_code(target, column, field) and values[field].strip()]
    code = codes[0] if len(codes) == 1 else None
    name = next(((column, field) for column, field in mapping.items()
                 if norm(field) in _FIELD_ALIASES[1] and values[field].strip()), None)
    if name is None:
        name = next(((column, field) for column, field in mapping.items() if field == RECORD_NAME), None)
    if task is not None:
        task.checkpoint()
    with _open_workbook(target.path, _target_revision(target)) as (workbook, _):
        sheet = workbook[target.sheet]
        last = max(target.header_row, _last_data_row(sheet, target.header_row))
        if last > MAX_XLSX_SCAN_ROWS:
            raise XlsxError(f"Trang tính vượt quá {MAX_XLSX_SCAN_ROWS:,} dòng. Hãy chọn bảng nhỏ hơn.")
        if linked_row is not None and not target.header_row < linked_row <= last:
            linked_row = None
        lookup = code or name
        matches = []
        if lookup is not None:
            column, field = lookup
            wanted = values[field].strip()
            normalize = str.casefold if code else fold
            wanted = normalize(wanted)
            for row in range(target.header_row + 1, last + 1):
                if task is not None and row % 128 == 0:
                    task.checkpoint()
                cell = sheet.cell(row, column)
                if cell.data_type not in {"e", "f"}:
                    found = _identifier_cell(cell) if code else _cell_text(cell.value)
                    if wanted and normalize(found) == wanted:
                        matches.append(row)
        automatic = linked_row if code is None else None
        if code and len(matches) == 1:
            automatic = matches[0]
        if linked_row is not None and not matches:
            matches.append(linked_row)
        choices = tuple((row, _cell_text(sheet.cell(row, name[0]).value) if name else "") for row in matches)
    return XlsxRows(last, choices, automatic, target.headers[code[0] - 1] if code else "")


def _append_ranges(sheet, target, row, columns):
    table_name = ""
    ranges = [(table, table.ref) for table in sheet.tables.values()]
    if sheet.auto_filter.ref:
        ranges.append((None, sheet.auto_filter.ref))
    extend_filter = False
    for table, ref in ranges:
        left, first, right, last = range_boundaries(ref)
        if first != target.header_row or not any(left <= column <= right for column in columns):
            continue
        if row > last + 1 or any(not left <= column <= right for column in columns):
            raise XlsxError("Vùng bảng Excel không khớp với các cột đã ghép. Hãy thêm dòng trong Excel rồi cập nhật.")
        if table is None:
            extend_filter = row == last + 1
        elif (table.totalsRowCount or table.totalsRowShown
              or any(column.calculatedColumnFormula for column in table.tableColumns)):
            raise XlsxError("Bảng có dòng tổng cộng hoặc cột tính toán. Hãy thêm dòng trong Excel rồi cập nhật.")
        elif row == last + 1:
            table_name = table.name
    return table_name, extend_filter


def prepare_xlsx_target_export(store, target, record, mapping, row=None, *, registry=None, task=None):
    values = xlsx_record_values(record)
    _validate_mapping(target, values, mapping)
    appending = row is None
    table_name, extend_filter, previous_row = "", False, None
    changes, skipped = [], []
    with _open_workbook(target.path, _target_revision(target)) as (workbook, revision):
        sheet = workbook[target.sheet]
        if appending:
            if sheet.protection.sheet:
                raise XlsxError("Trang tính được bảo vệ. Hãy bỏ bảo vệ trước khi thêm dòng.")
            row = max(_last_data_row(sheet, target.header_row), target.header_row) + 1
            previous_row = row - 1 if row - 1 > target.header_row else None
            table_name, extend_filter = _append_ranges(sheet, target, row, mapping)
        if not target.header_row < row <= MAX_XLSX_SCAN_ROWS or (not appending and row > sheet.max_row):
            raise XlsxError("Chọn dòng dữ liệu nằm sau dòng tiêu đề và trong phạm vi trang tính.")
        for column, field in sorted(mapping.items()):
            if task is not None:
                task.checkpoint()
            text = values[field].strip()
            if not text:
                continue
            cell = sheet.cell(row, column)
            before = _cell_text(cell.value)
            address = f"{sheet.title}!{get_column_letter(column)}{row}"
            if reason := _skip_cell(sheet, cell):
                skipped.append(f"{address} · {reason}")
                continue
            labels = (norm(field), norm(target.headers[column - 1]))
            identifier = _record_code(target, column, field) or any(
                key in label for key in LEADING_ZERO_KEYS for label in labels
            )
            if registry is not None and (definition := registry.resolve(field)):
                identifier = identifier or definition.effective_type == "identifier"
            style = _format_source(sheet, cell, previous_row)
            old = cell.value
            if old is None and previous_row is not None and style.number_format == "General":
                sample = sheet.cell(previous_row, column).value
                if type(sample) in (int, float, bool):
                    old = sample
            try:
                value = _excel_value(text, style.number_format, old, identifier)
            except (ValueError, InvalidOperation, OverflowError) as exc:
                skipped.append(f"{address} · {exc}")
                continue
            if type(cell.value) is type(value) and cell.value == value:
                continue
            if cell.data_type == "n" and type(value) in (int, float) and cell.value == value:
                continue
            changes.append(XlsxChange(record["name"], sheet.title, row, column, before, text, value))
    origin = store.xlsx_origin(str(target.path), revision)
    has_links = any(link["path"] == str(target.path) and link["revision"] == origin
                    for item in store.records if (link := item.get("xlsx_source")))
    return XlsxPlan(target.path, origin if has_links else None, revision, tuple(changes), tuple(skipped),
                    row if appending else None, table_name, extend_filter, previous_row)


def _skip_cell(sheet, cell):
    if isinstance(cell, MergedCell) or (sheet.protection.sheet and cell.protection.locked):
        return "ô gộp hoặc bị khóa"
    if cell.data_type == "f":
        return "ô công thức"
    return ""


def _format_source(sheet, cell, previous_row):
    if cell.has_style:
        return cell
    column_style = sheet.column_dimensions.get(cell.column_letter)
    if previous_row is not None:
        previous = sheet.cell(previous_row, cell.column)
        if previous.has_style:
            return previous
    return column_style if column_style is not None and column_style.has_style else cell


def _format_pattern(fmt):
    return _FORMAT_LITERALS.sub("", fmt).split(";", 1)[0]


def _identifier_width(pattern):
    return pattern.count("0") if _ZERO_MASK.fullmatch(pattern) else 0


def _decimal_number(text, pattern):
    percent = text.endswith("%")
    if percent:
        if "%" not in pattern:
            raise ValueError("Định dạng ô không phải phần trăm.")
        text = text[:-1].strip()
    if not re.fullmatch(r"[+-]?[0-9.,]+(?:[eE][+-]?[0-9]+)?", text):
        raise ValueError("Cần nhập một số hợp lệ.")
    mantissa, *exponent = re.split("[eE]", text)
    separators = [sep for sep in (",", ".") if sep in mantissa]
    if len(separators) == 2:
        decimal = max(separators, key=mantissa.rfind)
        grouping = "," if decimal == "." else "."
        whole, fraction = mantissa.rsplit(decimal, 1)
        if decimal in whole or not re.fullmatch(r"[+-]?\d{1,3}(?:" + re.escape(grouping) + r"\d{3})+", whole):
            raise ValueError("Dấu phân cách hàng nghìn không hợp lệ.")
        mantissa = whole.replace(grouping, "") + "." + fraction
    elif separators:
        sep = separators[0]
        grouped = re.fullmatch(r"[+-]?\d{1,3}(?:" + re.escape(sep) + r"\d{3})+", mantissa)
        decimals = re.search(r"\.[0#?]+", pattern)
        if mantissa.count(sep) > 1:
            if not grouped:
                raise ValueError("Dấu phân cách hàng nghìn không hợp lệ.")
            mantissa = mantissa.replace(sep, "")
        elif (sep == "." and grouped and mantissa.lstrip("+-")[0] != "0"
              and re.search(r"[0#?],[0#?]", pattern) and (decimals is None or len(decimals[0]) <= 3)):
            mantissa = mantissa.replace(sep, "")
        else:
            mantissa = mantissa.replace(sep, ".")
    try:
        value = Decimal("e".join((mantissa, *exponent)))
        if percent:
            sign, digits, power = value.as_tuple()
            value = Decimal((sign, digits, power - 2))
        digits = "".join(map(str, value.as_tuple().digits)).rstrip("0")
        result = float(value)
    except (InvalidOperation, OverflowError, ValueError) as exc:
        raise ValueError("Cần nhập một số hợp lệ.") from exc
    if len(digits) > 15 or not math.isfinite(result) or (value and not result):
        raise ValueError("Giá trị vượt độ chính xác hoặc phạm vi số của Excel.")
    return result


def _clock(text):
    if re.match(r"^\d:", text):
        text = "0" + text
    value = time.fromisoformat(text)
    if ":" not in text or value.tzinfo is not None:
        raise ValueError
    return value


def _dated_value(text, old):
    day_text, _, time_text = text.replace("T", " ").partition(" ")
    parts = parse_date(text)
    if parts:
        time_text = ""
    else:
        parts = parse_date(day_text)
    if parts:
        day, month, year = parts
        value = date(year, month, day)
    else:
        value = date.fromisoformat(day_text)
    if time_text:
        return datetime.combine(value, _clock(time_text.strip()))
    return datetime.combine(value, old.time()) if isinstance(old, datetime) else value


def _excel_value(text, fmt, old, identifier):
    if len(text) > 32767 or ILLEGAL_CHARACTERS_RE.search(text):
        raise ValueError("Văn bản quá dài hoặc có ký tự Excel không hỗ trợ.")
    if fmt == "@":
        return text
    pattern = _format_pattern(fmt)
    if identifier:
        width = _identifier_width(pattern)
        if (width and text.isascii() and text.isdigit() and len(text) <= 15
                and (not text.startswith("0") or len(text) == width)):
            return int(text)
        return text
    kind = is_datetime(fmt)
    try:
        if is_timedelta_format(fmt):
            match = re.fullmatch(r"(\d+):([0-5]\d)(?::([0-5]\d))?", text)
            if not match:
                raise ValueError
            hours, minutes, seconds = match.groups()
            return timedelta(hours=int(hours), minutes=int(minutes), seconds=int(seconds or 0))
        if kind == "time" or isinstance(old, time):
            return _clock(text)
        if kind in ("date", "datetime") or isinstance(old, date):
            return _dated_value(text, old)
    except (ValueError, OverflowError) as exc:
        raise ValueError("Giá trị ngày hoặc giờ không hợp định dạng ô Excel.") from exc
    if isinstance(old, bool):
        if text.casefold() not in {"true", "false"}:
            raise ValueError("Cần nhập TRUE hoặc FALSE cho ô Excel.")
        return text.casefold() == "true"
    if type(old) in (int, float) or re.search(r"[0#?%]", pattern):
        return _decimal_number(text, pattern)
    return text


def prepare_xlsx_export(store, source, *, task=None):
    """Lập danh sách các ô sẽ đổi cho những hồ sơ đã lưu cùng nguồn."""
    path, origin = Path(source["path"]), source["revision"]

    def check_revision(revision):
        if store.xlsx_origin(source["path"], revision) != origin:
            raise _source_changed()

    changes, skipped, seen = [], [], set()
    with _open_workbook(path, check_revision) as (workbook, revision):
        for record in store.records:
            if task:
                task.checkpoint()
            link = record.get("xlsx_source")
            if not link or link["path"] != source["path"] or link["revision"] != origin:
                continue
            sheet = workbook[link["sheet"]]
            for field in link["edited"]:
                column = link["columns"][field]
                cell = sheet.cell(link["row"], column)
                new = record["values"].get(field, "") if field else record["name"]
                old = _cell_text(cell.value)
                if old == new:
                    continue
                address = f"{sheet.title}!{get_column_letter(column)}{link['row']}"
                if reason := _skip_cell(sheet, cell):
                    skipped.append(f"{address} · {reason}")
                    continue
                key = (sheet.title, link["row"], column)
                if key in seen:
                    raise XlsxError(f"Nhiều hồ sơ trỏ tới ô {address}. Hãy đối chiếu lại nguồn.")
                seen.add(key)
                changes.append(XlsxChange(record["name"], *key, old, new))
    changes.sort(key=lambda item: (item.sheet, item.row, item.column))
    if task is not None:
        task.checkpoint()
    return XlsxPlan(path, origin, revision, tuple(changes), tuple(skipped))


def _write_cell(cell, text):
    if not text:
        cell.value = None
        return
    if len(text) > 32767:
        raise XlsxError(f"Nội dung ô {cell.coordinate} vượt quá 32.767 ký tự.")
    old = cell.value
    try:
        if isinstance(old, datetime):
            cell.value = datetime.combine(datetime.strptime(text, "%d/%m/%Y").date(), old.time())
            return
        if isinstance(old, date):
            cell.value = datetime.strptime(text, "%d/%m/%Y").date()
            return
        if isinstance(old, time):
            cell.value = time.fromisoformat(text)
            return
        if isinstance(old, bool) and text in ("True", "False"):
            cell.value = text == "True"
            return
        if type(old) in (int, float):
            number = float(text)
            if math.isfinite(number) and _cell_text(number) == text:
                cell.value = number
                return
    except (ValueError, OverflowError):
        pass
    try:
        cell.value = text
    except IllegalCharacterError as exc:
        raise XlsxError(f"Ô {cell.coordinate} có ký tự Excel không hỗ trợ.") from exc
    cell.data_type = "s"


def _write_prepared_cell(sheet, item, previous_row):
    cell = sheet.cell(item.row, item.column)
    if item.value is None:
        _write_cell(cell, item.after)
        return
    source = _format_source(sheet, cell, previous_row)
    if source is not cell:
        cell._style = copy(source._style)
    number_format = cell.number_format
    cell.value = item.value
    if isinstance(item.value, str):
        cell.data_type = "s"
    if cell.number_format != number_format:
        cell.number_format = number_format


def write_xlsx_export(store, plan, destination, overwrite, *, task=None):
    """Ghi đúng bản xem trước và chỉ thay tệp đích khi đã ghi xong."""
    if task is not None:
        task.checkpoint()
    if not plan.changes:
        raise XlsxError("Chưa có ô nào cần cập nhật.")
    destination = Path(destination).resolve()
    if destination.suffix.lower() != ".xlsx":
        raise XlsxError("Chọn đường dẫn có đuôi .xlsx.")
    same_file = destination == plan.path or (destination.exists() and destination.samefile(plan.path))
    if (overwrite and destination != plan.path) or (not overwrite and same_file):
        raise XlsxError("Chọn đường dẫn khác để lưu bản sao.")

    def check_revision(revision):
        if revision != plan.revision:
            raise _source_changed()

    if overwrite:
        with write_lock(plan.path, temporary=True):
            return _write_export(store, plan, destination, check_revision, overwrite, task)
    return _write_export(store, plan, destination, check_revision, overwrite, task)


def _extend_range(ref, row):
    first = ref.split(":", 1)[0]
    _, _, column, _ = range_boundaries(ref)
    return f"{first}:{get_column_letter(column)}{row}"


def _write_export(store, plan, destination, check_revision, overwrite, task):
    with staged_file(destination) as staging:
        with _open_workbook(plan.path, check_revision) as (workbook, _):
            total = len(plan.changes)
            for index, item in enumerate(plan.changes):
                if task is not None:
                    task.checkpoint()
                    if index % 128 == 0:
                        task.report(index, total, f"Đang cập nhật ô {index + 1}/{total}")
                _write_prepared_cell(workbook[item.sheet], item, plan.previous_row)
            if plan.append_table or plan.extend_filter:
                sheet = workbook[plan.changes[0].sheet]
                if plan.append_table:
                    table = sheet.tables[plan.append_table]
                    table.ref = _extend_range(table.ref, plan.append_row)
                    if table.autoFilter and table.autoFilter.ref:
                        table.autoFilter.ref = _extend_range(table.autoFilter.ref, plan.append_row)
                if plan.extend_filter:
                    sheet.auto_filter.ref = _extend_range(sheet.auto_filter.ref, plan.append_row)
            if task is not None:
                task.checkpoint()
                task.report(total, total, "Đang tạo tệp Excel…")
            workbook.save(staging)

        if task is not None:
            task.checkpoint()
        if overwrite and plan.origin is not None:
            with plan.path.open("rb") as source:
                check_revision(file_digest(source))
            with staging.open("rb") as saved:
                after = file_digest(saved)
            store.register_xlsx_writeback(str(plan.path), plan.origin, plan.revision, after)

        with plan.path.open("rb") as source:
            check_revision(file_digest(source))
