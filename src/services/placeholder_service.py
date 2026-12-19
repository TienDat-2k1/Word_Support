"""Phân tích và giải giá trị placeholder bằng dữ liệu cục bộ."""
import re
from dataclasses import dataclass
from datetime import date
from difflib import get_close_matches
from functools import lru_cache

from src.services.date_expression import CalendarDate, read_date, shift_date
from src.services.formatter_registry import ALIASES, FORMATTERS, formatter_name
from src.utils.date_utils import is_date_field, normalize_date
from src.utils.text_utils import fold

_SYSTEM = {"today": "date", "longday": "longday", "day": "day", "month": "month", "year": "year"}
_BRACES = re.compile(r"\{+|\}+")
_TEXT_BOUNDARY = re.compile(r"[:;!?…\n\t]|\.(?=\s)")
_INNER_TAG = re.compile(r"\{\{([^{}]+)\}\}")
_OFFSET = re.compile(r"([0-9]+)\s*([a-zA-Z]*)")
_BAD_OFFSET = re.compile(r"\+|\s-\s*|-\s*(?:[0-9]|$)")
_SYSTEM_PREFIX = re.compile(r"(today|longday|day|month|year)\s*[+-]", re.IGNORECASE)


class PlaceholderError(ValueError):
    def __init__(self, message, suggestion=""):
        super().__init__(message)
        self.suggestion = suggestion


@dataclass(frozen=True)
class Expression:
    source: str
    system: str
    offset: int | None
    unit: str
    formatters: tuple[str, ...]

    @property
    def uses_date(self):
        return self.offset is not None or any(FORMATTERS[name].date_parts for name in self.formatters)


def source_text(body):
    return body.split("|", 1)[0].strip()


@lru_cache(maxsize=4096)
def _calculation(source):
    split = max(source.rfind("+"), source.rfind("-"))
    if split > 0 and (match := _OFFSET.fullmatch(source[split + 1:].strip())):
        return source[:split].rstrip(), source[split], *match.groups()
    return None


def potential_declarations(source):
    if calculation := _calculation(source):
        base = calculation[0]
        return (source, base) if _BAD_OFFSET.search(base) or _SYSTEM_PREFIX.match(base) else (source,)
    return (source,) if _BAD_OFFSET.search(source) or _SYSTEM_PREFIX.match(source) else ()


def parse_expression(body, declared=()):
    source = source_text(body)
    names = potential_declarations(source)
    if not names:
        return _parse_expression(body, False, False)
    return _parse_expression(body, source in declared, len(names) > 1 and names[1] in declared)


@lru_cache(maxsize=4096)
def _parse_expression(body, literal, declared_base):
    source, *names = (part.strip() for part in body.split("|"))
    if not source:
        raise PlaceholderError("Placeholder thiếu tên trường.", _suggest(""))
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
    system = source.lower() if source.lower() in _SYSTEM else ""
    formats = []
    has_date_formatter = False
    for index, name in enumerate(names):
        key = formatter_name(name)
        if key not in FORMATTERS:
            close = get_close_matches(key, (*FORMATTERS, *ALIASES), n=1, cutoff=0.72)
            correction = names.copy()
            correction[index] = formatter_name(close[0]) if close else ""
            suggestion = _suggest(" | ".join([source_text(body), *filter(None, correction)]))
            message = f"Định dạng không hợp lệ. Không tồn tại formatter “{name}”." if name else "Thiếu formatter sau dấu |."
            raise PlaceholderError(message, suggestion)
        if FORMATTERS[key].date_parts:
            if system in ("day", "month", "year") and offset is None:
                raise PlaceholderError(f"Dùng {{{{today|{fold(name)}}}}} hoặc {{{{{system}}}}}.", _suggest(system))
            if has_date_formatter:
                raise PlaceholderError("Không thể dùng formatter ngày sau một formatter đã chuyển ngày thành văn bản.",
                                       _suggest(" | ".join([source_text(body), *formats, *names[index + 1:]])))
            has_date_formatter = True
        formats.append(key)
    return Expression(source, system, offset, unit, tuple(formats))


class VariableResolver:
    """Tái sử dụng giá trị và chuyển đổi ngày trong một tác vụ."""

    def __init__(self, values, today=None, declared=()):
        self.values = values
        self.today = CalendarDate.from_date(today if today is not None else date.today())
        self.declared = frozenset(values) | frozenset(declared)
        self._rendered = {}
        self._dates = {}

    def evaluate(self, expression):
        if expression not in self._rendered:
            try:
                self._rendered[expression] = self._render(expression)
            except ValueError as exc:
                self._rendered[expression] = exc
        result = self._rendered[expression]
        if isinstance(result, ValueError):
            raise ValueError(str(result))
        return result

    def _date(self, text):
        if text not in self._dates:
            self._dates[text] = read_date(text)
        return self._dates[text]

    def _render(self, expression):
        value = self.today if expression.system else self.values.get(expression.source, "")
        if isinstance(value, str) and not value.strip():
            return ""
        if expression.offset is not None:
            value = shift_date(self._date(value) if isinstance(value, str) else value,
                               expression.offset, expression.unit)
        default = _SYSTEM.get(expression.system, "date")
        for name in expression.formatters:
            formatter = FORMATTERS[name]
            if formatter.date_parts:
                value = self._date(value) if isinstance(value, str) else value
                if getattr(value, formatter.date_parts) is None:
                    raise ValueError("Cần ngày đầy đủ (dd/mm/yyyy)." if formatter.date_parts == "day"
                                     else "Cần có tháng và năm (mm/yyyy).")
            elif isinstance(value, CalendarDate):
                value = FORMATTERS[default].apply(value)
            value = formatter.apply(value)
        if isinstance(value, CalendarDate):
            return FORMATTERS[default].apply(value)
        if not expression.formatters and is_date_field(expression.source):
            return normalize_date(value)
        return value


def _brace_pairs(tokens):
    """Ghép các cụm ngoặc, giữ ngoặc đóng chung của các thẻ lồng nhau."""
    openings, pairs = [], {}
    for index, token in enumerate(tokens):
        if token[0][0] == "{":
            openings.append(index)
            continue
        start, end = token.span()
        while openings and start < end:
            opening = openings.pop()
            width = min(2, len(tokens[opening][0]))
            stop = min(start + width, end) if openings else end
            pairs[opening] = (index, start, stop)
            start = stop
    return pairs


def _suggest(body):
    field = body.strip()
    return "{{" + field + "}}" if field else "{{tên trường}}"


def _correct_source(body, source):
    _, separator, rest = body.partition("|")
    return _suggest(source + (" | " + rest.strip() if separator else ""))


def scan_tags(text):
    """Trả về nội dung, tên thẻ thô hoặc lỗi và đề xuất theo thứ tự trong đoạn."""
    tokens = list(_BRACES.finditer(text))
    pairs = _brace_pairs(tokens)
    index = boundary = 0
    while index < len(tokens):
        token = tokens[index]
        start, end = token.span()
        width = end - start
        pair = pairs.get(index)
        if pair is not None:
            close_index, close_start, close_end = pair
            close_width = close_end - close_start
            body = text[end:close_start]
            raw = text[start:close_end]
            if width == close_width == 1:
                index += 1
                continue
            nested = close_index > index + 1
            if nested:
                inner = _INNER_TAG.search(body)
                suggestion = _suggest(inner[1] if inner else body.replace("{", "").replace("}", ""))
                yield start, close_end, raw, "", "Placeholder lồng nhau sai cú pháp.", suggestion
            elif width > 2 or close_width > 2:
                yield start, close_end, raw, "", "Thừa dấu ngoặc.", _suggest(body)
            elif width == 1 or close_width == 1:
                side = "mở" if width == 1 else "đóng"
                yield start, close_end, raw, "", f"Thiếu một dấu ngoặc {side}.", _suggest(body)
            elif not body.strip():
                yield start, close_end, raw, "", "Placeholder rỗng, thiếu tên trường.", _suggest("")
            else:
                yield start, close_end, raw, body, "", ""
            index = close_index + 1
            boundary = close_end
            continue
        if width >= 2:
            if token[0][0] == "{":
                stop = tokens[index + 1].start() if index + 1 < len(tokens) else len(text)
                body = text[end:stop].rstrip()
                yield start, end + len(body), text[start:end] + body, "", "Thiếu dấu đóng }} hoặc thẻ bị ngắt.", _suggest(body)
                boundary = stop
            else:
                body = _TEXT_BOUNDARY.split(text[boundary:start])[-1].strip()
                yield start - len(body), end, body + token[0], "", "Thiếu dấu mở {{ hoặc thẻ bị ngắt.", _suggest(body)
                boundary = end
        index += 1


