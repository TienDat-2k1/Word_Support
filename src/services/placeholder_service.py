"""Phân tích và giải giá trị placeholder bằng dữ liệu cục bộ."""
import re
from dataclasses import dataclass
from datetime import datetime, time
from difflib import get_close_matches
from functools import lru_cache
from json import loads

from src.services.date_expression import CalendarDate, read_date, read_time, shift_date
from src.services.formatter_registry import ALIASES, FORMATTERS, formatter_name
from src.services.number_format import is_identifier, read_number
from src.utils.date_utils import is_date_field, normalize_date
from src.utils.text_utils import fold

_SYSTEM = {"today": "date", "longday": "longday", "day": "day", "month": "month", "year": "year",
           "longtime": "longtime"}
SYSTEM_FIELDS = frozenset(_SYSTEM)
PLACEHOLDER_OPEN = "<<"
PLACEHOLDER_CLOSE = ">>"
_OPEN_CHAR, _CLOSE_CHAR = PLACEHOLDER_OPEN[0], PLACEHOLDER_CLOSE[0]
_DELIMITER_CHARS = _OPEN_CHAR + _CLOSE_CHAR
_TAG_WIDTH = len(PLACEHOLDER_OPEN)
_QUOTED = r'"(?:[^"\\]|\\.)*"'
_DELIMITER_RUN = re.compile("|".join(
    re.escape(mark) + re.escape(mark[0]) + "*" for mark in (PLACEHOLDER_OPEN, PLACEHOLDER_CLOSE)
))
_TOKENS = re.compile(r'\(\s*@?\s*' + _QUOTED + "|" + _DELIMITER_RUN.pattern)
_PIPE = re.compile(_QUOTED + r"|\|")
_CALL = re.compile(r"([^()]+)\((.*)\)", re.DOTALL)
_INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_TEXT_BOUNDARY = re.compile(r"[:;!?…\n\t]|\.(?=\s)")
_OFFSET = re.compile(r"([0-9]+)\s*([a-zA-Z]*)")
_BAD_OFFSET = re.compile(r"\+|\s-\s*|-\s*(?:[0-9]|$)")
_SYSTEM_PREFIX = re.compile(r"(today|longday|day|month|year|longtime)\s*[+-]", re.IGNORECASE)
_RECORD = re.compile(r"record([+-]?[0-9]+)\s*\.\s*(.*)", re.DOTALL)


class PlaceholderError(ValueError):
    def __init__(self, message, suggestion="", *, category="syntax"):
        super().__init__(message)
        self.suggestion = suggestion
        self.category = category


class FieldValueError(ValueError):
    def __init__(self, field, message):
        super().__init__(message)
        self.field = field


@dataclass(frozen=True)
class FieldReference:
    name: str


@dataclass(frozen=True)
class FormatterCall:
    name: str
    argument: str | int | CalendarDate | FieldReference | None = None


@dataclass(frozen=True)
class Expression:
    source: str
    system: str
    offset: int | None
    unit: str
    formatters: tuple[FormatterCall, ...]

    @property
    def uses_date(self):
        return self.offset is not None or any(FORMATTERS[call.name].date_parts for call in self.formatters)

    @property
    def references(self):
        return tuple(call.argument.name for call in self.formatters if isinstance(call.argument, FieldReference))

    @property
    def has_fallback(self):
        return any(call.name == "default" for call in self.formatters)


def is_blank(value):
    return value is None or isinstance(value, str) and not value.strip()


def source_text(body):
    return body.split("|", 1)[0].strip()


@lru_cache(maxsize=4096)
def split_record(source, *, strict=False):
    """Trả về (nguồn, trường), giữ nguyên tên có dấu chấm thông thường."""
    match = _RECORD.fullmatch(source)
    if match is None:
        return "", source
    index, field = match.groups()
    digits = index.lstrip("0")
    if not digits or not index.isdecimal():
        if strict:
            raise PlaceholderError("Chỉ số record không hợp lệ. Dùng record1, record2, …")
        return "", source
    if not field.strip():
        if strict:
            raise PlaceholderError("Thiếu tên trường sau dấu chấm của record.")
        return "", source
    return f"record{digits}", field.strip()


def _split_formatters(body):
    start = 0
    for match in _PIPE.finditer(body):
        if match[0] == "|":
            yield body[start:match.start()].strip()
            start = match.end()
    yield body[start:].strip()


def canonical_formatters(body):
    """Giữ nguyên tham số gốc khi chuẩn hóa tên formatter."""
    for text in tuple(_split_formatters(body))[1:]:
        match = _CALL.fullmatch(text)
        if match:
            yield formatter_name(match[1]) + text[match.end(1):]
        else:
            yield formatter_name(text)


def _read_argument(formatter, argument):
    kind = formatter.argument
    if argument is None and kind != "fallback":
        return None
    if not kind or not argument:
        raise ValueError("Số lượng tham số không hợp lệ.")
    if kind == "precision":
        if not re.fullmatch(r"[0-9]{1,3}", argument) or int(argument) > 100:
            raise ValueError("Số chữ số thập phân phải là số nguyên từ 0 đến 100.")
        return int(argument)
    reference = kind == "reference" and argument.startswith("@")
    text = argument[1:].lstrip() if reference else argument
    if not re.fullmatch(_QUOTED, text):
        raise ValueError("Đặt tham số văn bản trong dấu ngoặc kép.")
    value = loads(text)
    if _INVALID_XML.search(value):
        raise ValueError("Tham số chứa ký tự Word không hỗ trợ.")
    if reference:
        if not value.strip() or value.strip().lower() in _SYSTEM or any(char in value for char in "{}|\r\n"):
            raise ValueError("Tên trường tham chiếu không hợp lệ.")
        record, field = split_record(value.strip(), strict=True)
        return FieldReference(f"{record}.{field}" if record else field)
    if kind == "reference":
        result = read_date(value)
        result.full_date()
        return result
    if kind == "unit" and not value.strip():
        raise ValueError("Đơn vị tiền phải có nội dung.")
    return value


@lru_cache(maxsize=4096)
def _calculation(source):
    split = max(source.rfind("+"), source.rfind("-"))
    if split > 0 and (match := _OFFSET.fullmatch(source[split + 1:].strip())):
        return source[:split].rstrip(), source[split], *match.groups()
    return None


def potential_declarations(source):
    if "." in source and _RECORD.fullmatch(source):
        # Chỉ dùng tên có tiền tố để phát hiện xung đột với trường cũ.
        calculation = _calculation(source)
        return (source, calculation[0]) if calculation else (source,)
    if calculation := _calculation(source):
        base = calculation[0]
        return (source, base) if _BAD_OFFSET.search(base) or _SYSTEM_PREFIX.match(base) else (source,)
    return (source,) if _BAD_OFFSET.search(source) or _SYSTEM_PREFIX.match(source) else ()


def parse_expression(body, declared=()):
    source = source_text(body)
    if "." in source and _RECORD.fullmatch(source):
        expression = _parse_expression(body, False, False)
        if source in declared or expression.source in declared:
            raise PlaceholderError("Cú pháp record xung đột với tên trường đã lưu: " + expression.source)
    else:
        names = potential_declarations(source)
        expression = _parse_expression(body, bool(names and source in declared),
                                       len(names) > 1 and names[1] in declared)
    for reference in expression.references:
        if reference in declared and split_record(reference)[0]:
            raise PlaceholderError("Tham chiếu record xung đột với tên trường đã lưu: " + reference)
    return expression


@lru_cache(maxsize=4096)
def _parse_expression(body, literal, declared_base):
    source, *names = _split_formatters(body)
    if not source:
        raise PlaceholderError("Tên trường không được để trống.", _suggest(""))
    if _INVALID_XML.search(source) or any(char in source for char in "{}\r\n"):
        raise PlaceholderError("Tên trường chứa ký tự không hợp lệ.")
    record, source = split_record(source, strict=True)
    offset, unit = None, "d"
    if not literal:
        if calculation := _calculation(source):
            source, sign, magnitude, suffix = calculation
            if not declared_base and potential_declarations(source):
                base = re.split(r"[+-]", source, maxsplit=1)[0].rstrip()
                raise PlaceholderError("Chỉ hỗ trợ một phép tính ngày tháng.", _correct_source(body, f"{base} +1d"))
            unit = suffix.lower() or "d"
            if unit not in ("d", "w", "m", "y"):
                raise PlaceholderError(f"Đơn vị thời gian “{suffix}” không được hỗ trợ.",
                                       _correct_source(body, f"{source} {sign}{magnitude}d"))
            # Một độ lệch lớn hơn mọi khoảng cách hợp lệ sẽ báo lỗi khi tính.
            offset = int(magnitude.lstrip("0")[:8] or "0")
            if sign == "-":
                offset = -offset
        elif potential_declarations(source):
            base = re.split(r"[+-]", source, maxsplit=1)[0].rstrip()
            raise PlaceholderError("Phép tính ngày tháng không hợp lệ.", _correct_source(body, f"{base} +1d"))
    if record and not source:
        raise PlaceholderError("Thiếu tên trường sau dấu chấm của record.")
    system = source.lower() if not record and source.lower() in _SYSTEM else ""
    if system == "longtime" and offset is not None:
        raise PlaceholderError("Phép tính ngày cần nguồn ngày tháng.", _suggest("today +1d"))
    formats = []
    converted = False
    for index, name in enumerate(names):
        match = _CALL.fullmatch(name)
        key = formatter_name(match[1] if match else name)
        if key not in FORMATTERS:
            close = get_close_matches(key, (*FORMATTERS, *ALIASES), n=1, cutoff=0.72)
            correction = names.copy()
            correction[index] = formatter_name(close[0]) if close else ""
            suggestion = _suggest(" | ".join([source_text(body), *filter(None, correction)]))
            message = f"Định dạng không hợp lệ. Không tồn tại formatter “{name}”." if name else "Thiếu formatter sau dấu |."
            raise PlaceholderError(message, suggestion, category="formatter")
        formatter = FORMATTERS[key]
        try:
            argument = _read_argument(formatter, match[2].strip() if match else None)
        except ValueError as exc:
            example = formatter.syntax or key
            fixed = [*names[:index], example, *names[index + 1:]]
            raise PlaceholderError(f"Tham số của {key}: {exc}",
                                   _suggest(" | ".join([source_text(body), *fixed])), category="formatter") from None
        if formatter.date_parts and system in ("day", "month", "year") and offset is None:
            alternative = make_tag("today|" + fold(name))
            raise PlaceholderError(f"Dùng {alternative} hoặc {make_tag(system)}.", _suggest(system))
        typed = formatter.date_parts or formatter.value_type != "text"
        if typed:
            date_source = (system and system != "longtime") or offset is not None
            if (converted or system == "longtime" and formatter.value_type != "time"
                    or date_source and formatter.value_type in ("number", "time")):
                raise PlaceholderError("Các kiểu dữ liệu của formatter không tương thích.",
                                       _suggest(" | ".join([source_text(body), *names[:index], *names[index + 1:]])),
                                       category="formatter")
            if formatter.value_type == "number" and is_identifier(source):
                raise PlaceholderError("Trường mã định danh phải được giữ dưới dạng văn bản.", _suggest(source))
            converted = True
        formats.append(FormatterCall(key, argument))
    return Expression(f"{record}.{source}" if record else source, system, offset, unit, tuple(formats))


class VariableResolver:
    """Tái sử dụng giá trị và chuyển đổi ngày trong một tác vụ."""

    def __init__(self, values, today=None, declared=(), *, records=None, registry=None):
        self.values = values
        moment = datetime.now() if today is None else today
        self.moment = moment
        self.today = CalendarDate.from_date(moment)
        self.clock = moment.time() if isinstance(moment, datetime) else time()
        self.declared = frozenset(values) | frozenset(declared)
        self.records = records or {}
        self.registry = registry
        self._resolved_fields = {}
        self._record_field_indexes = {}
        self._rendered = {}
        self._dates = {}
        self._numbers = {}

    def for_records(self, records):
        """Use the same draft and timestamp with a separate set of role sources."""
        return VariableResolver(self.values, self.moment, self.declared, records=records, registry=self.registry)

    def evaluate(self, expression):
        if expression not in self._rendered:
            try:
                result = self._render(expression)
                if _INVALID_XML.search(result):
                    raise ValueError("Dữ liệu chứa ký tự Word không hỗ trợ.")
                self._rendered[expression] = result
            except ValueError as exc:
                self._rendered[expression] = exc
        result = self._rendered[expression]
        if isinstance(result, FieldValueError):
            raise FieldValueError(result.field, str(result))
        if isinstance(result, ValueError):
            raise ValueError(str(result))
        return result

    def _date(self, text):
        if text not in self._dates:
            self._dates[text] = read_date(text)
        return self._dates[text]

    def _render(self, expression):
        value = self.get(expression.source)
        if expression.system:
            value = self.clock if expression.system == "longtime" else self.today
        if expression.offset is not None and not is_blank(value):
            value = shift_date(value if isinstance(value, CalendarDate) else self._date(str(value)),
                               expression.offset, expression.unit)
        default = _SYSTEM.get(expression.system, "date")
        for call in expression.formatters:
            formatter = FORMATTERS[call.name]
            if call.name == "default":
                value = formatter.apply(None if is_blank(value) else value, call.argument)
                continue
            if is_blank(value):
                continue
            if formatter.date_parts:
                value = value if isinstance(value, CalendarDate) else self._date(str(value))
                if getattr(value, formatter.date_parts) is None:
                    raise ValueError("Cần ngày đầy đủ (dd/mm/yyyy)." if formatter.date_parts == "day"
                                     else "Cần có tháng và năm (mm/yyyy).")
            if call.name == "age":
                value = formatter.apply(value, self._reference_date(call.argument))
            elif formatter.value_type == "number":
                key = str(value)
                if key not in self._numbers:
                    self._numbers[key] = read_number(key)
                amount = self._numbers[key]
                value = formatter.apply(amount, call.argument) if formatter.argument else formatter.apply(amount)
            elif formatter.value_type == "time":
                value = formatter.apply(value if isinstance(value, time) else read_time(str(value)))
            elif formatter.date_parts:
                value = formatter.apply(value)
            else:
                value = formatter.apply(self._as_text(value, default))
        value = self._as_text(value, default)
        if not expression.formatters and is_date_field(split_record(expression.source)[1]):
            return normalize_date(value)
        return value

    def _reference_date(self, argument):
        if isinstance(argument, FieldReference):
            try:
                raw = self.get(argument.name)
                if is_blank(raw):
                    raise ValueError("Chưa nhập ngày tham chiếu để tính tuổi.")
                value = self._date(str(raw))
                value.full_date()
                return value
            except ValueError as exc:
                raise FieldValueError(argument.name, str(exc)) from None
        return argument if argument is not None else self.today

    def get(self, name):
        record, field = split_record(name)
        source = self.records.get(record) if record else None
        values = source.values if source is not None else self.values if not record else {}
        if self.registry is None or field in values:
            return values.get(field)
        if name not in self._resolved_fields:
            if record not in self._record_field_indexes and self.registry.resolve(field):
                self._record_field_indexes[record] = self.registry.value_index(values)
            self._resolved_fields[name] = self.registry.value(values, field, index=self._record_field_indexes.get(record))
        return self._resolved_fields[name]

    @staticmethod
    def _as_text(value, default):
        if isinstance(value, (CalendarDate, time)):
            return FORMATTERS[default].apply(value)
        return "" if is_blank(value) else str(value)


def _delimiter_pairs(tokens):
    """Ghép các cụm ngoặc, giữ ngoặc đóng chung của các thẻ lồng nhau."""
    openings, pairs = [], {}
    for index, token in enumerate(tokens):
        if token[0][0] == _OPEN_CHAR:
            openings.append(index)
            continue
        start, end = token.span()
        while openings and start < end:
            opening = openings.pop()
            stop = min(start + _TAG_WIDTH, end) if openings else end
            pairs[opening] = (index, start, stop)
            start = stop
    return pairs


def _delimiter_tokens(text):
    if '"' not in text:
        yield from _DELIMITER_RUN.finditer(text)
        return
    depth = 0
    for token in _TOKENS.finditer(text):
        if token[0][0] in _DELIMITER_CHARS:
            candidates = (token,)
        elif depth == 0:
            candidates = _DELIMITER_RUN.finditer(text, token.start(), token.end())
        else:
            continue
        for candidate in candidates:
            depth = depth + 1 if candidate[0][0] == _OPEN_CHAR else max(0, depth - 1)
            yield candidate


def has_tag_char(text):
    """Kiểm tra nhanh cả ký tự đứng riêng ở ranh giới giữa các Word run."""
    return _OPEN_CHAR in text or _CLOSE_CHAR in text


def has_tag_delimiter(text):
    return PLACEHOLDER_OPEN in text or PLACEHOLDER_CLOSE in text


def make_tag(body):
    return PLACEHOLDER_OPEN + body + PLACEHOLDER_CLOSE


def tag_body(raw):
    tag = next(scan_tags(raw), None)
    return tag[3] if tag and tag[:2] == (0, len(raw)) and not tag[4] else ""


def _suggest(body):
    return make_tag(body.strip() or "tên trường")


def _correct_source(body, source):
    _, separator, rest = body.partition("|")
    return _suggest(source + (" | " + rest.strip() if separator else ""))


def scan_tags(text):
    """Trả về nội dung, tên thẻ thô hoặc lỗi và đề xuất theo thứ tự trong đoạn."""
    if not has_tag_delimiter(text):
        return
    tokens = list(_delimiter_tokens(text))
    pairs = _delimiter_pairs(tokens)
    index = boundary = 0
    while index < len(tokens):
        token = tokens[index]
        start, end = token.span()
        pair = pairs.get(index)
        if pair is not None:
            close_index, close_start, close_end = pair
            body = text[end:close_start]
            raw = text[start:close_end]
            if close_index > index + 1:
                inner = next((text[tokens[i].end():pairs[i][1]]
                              for i in range(index + 1, close_index)
                              if i in pairs and pairs[i][0] == i + 1
                              and tokens[i][0] == PLACEHOLDER_OPEN
                              and pairs[i][2] - pairs[i][1] == _TAG_WIDTH), "")
                suggestion = _suggest(inner) if inner.strip() else ""
                yield start, close_end, raw, "", "Placeholder lồng nhau sai cú pháp.", suggestion
            elif end - start > _TAG_WIDTH or close_end - close_start > _TAG_WIDTH:
                yield start, close_end, raw, "", "Thừa dấu ngoặc.", _suggest(body)
            elif not body.strip():
                yield start, close_end, raw, "", "Tên trường không được để trống.", _suggest("")
            else:
                yield start, close_end, raw, body, "", ""
            index = close_index + 1
            boundary = close_end
            continue
        if token[0][0] == _OPEN_CHAR:
            stop = tokens[index + 1].start() if index + 1 < len(tokens) else len(text)
            body = text[end:stop].rstrip()
            yield (start, end + len(body), text[start:end] + body, "",
                   f"Thiếu ký hiệu đóng {PLACEHOLDER_CLOSE} tại vị trí {start + 1}. Thẻ có thể bị ngắt.",
                   _suggest(body.removesuffix(_CLOSE_CHAR)))
            boundary = stop
        else:
            body = _TEXT_BOUNDARY.split(text[boundary:start])[-1].lstrip()
            first = start - len(body)
            yield (first, end, text[first:end], "",
                   f"Thiếu ký hiệu mở {PLACEHOLDER_OPEN} tại vị trí {start + 1}. Thẻ có thể bị ngắt.",
                   _suggest(body.removeprefix(_OPEN_CHAR)))
            boundary = end
        index += 1


