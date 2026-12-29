"""Cấu hình và kiểm tra dữ liệu gốc của trường bắt buộc."""
import re
import unicodedata
from dataclasses import dataclass
from decimal import ROUND_CEILING, ROUND_FLOOR
from functools import lru_cache
from itertools import combinations

from src.services.date_expression import read_date, read_time
from src.services.number_format import is_identifier, number as format_number, read_number
from src.services.profile_identity import is_cccd_field
from src.utils.text_utils import fold


@dataclass(frozen=True)
class RuleSpec:
    label: str
    parameters: tuple[str, ...] = ()
    parameter_type: str = ""


RULES = {
    "required": RuleSpec("Chỉ kiểm tra bắt buộc"),
    "digits": RuleSpec("Chỉ chứa chữ số", ("Số chữ số (tùy chọn)",), "length"),
    "length": RuleSpec("Đúng số lượng ký tự", ("Số ký tự",), "length"),
    "min_length": RuleSpec("Độ dài tối thiểu", ("Tối thiểu",), "length"),
    "max_length": RuleSpec("Độ dài tối đa", ("Tối đa",), "length"),
    "length_range": RuleSpec("Khoảng độ dài", ("Tối thiểu", "Tối đa"), "length"),
    "letters": RuleSpec("Chỉ chứa chữ cái và dấu cách"),
    "date": RuleSpec("Ngày tháng hợp lệ"),
    "time": RuleSpec("Thời gian hợp lệ"),
    "number": RuleSpec("Số hợp lệ"),
    "integer": RuleSpec("Số nguyên"),
    "min_value": RuleSpec("Giá trị tối thiểu", ("Tối thiểu",), "number"),
    "max_value": RuleSpec("Giá trị tối đa", ("Tối đa",), "number"),
    "value_range": RuleSpec("Khoảng giá trị", ("Tối thiểu", "Tối đa"), "number"),
    "email": RuleSpec("Email hợp lệ về định dạng"),
}
NUMERIC_RULES = {"number", "integer", "min_value", "max_value", "value_range"}
_DIGITS = re.compile(r"[0-9]+")
_EMAIL = re.compile(r"[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+(?:\.[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+)*"
                    r"@[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?"
                    r"(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?)+")


@dataclass(frozen=True)
class Rule:
    kind: str = "required"
    parameters: tuple = ()


REQUIRED = Rule()


@lru_cache(maxsize=1024)
def compile_rule(kind, parameters=()):
    spec = RULES.get(kind)
    if spec is None or len(parameters) != len(spec.parameters) or not all(isinstance(p, str) for p in parameters):
        raise ValueError("Điều kiện hoặc số lượng tham số không hợp lệ.")
    if kind == "digits" and not parameters[0].strip():
        return Rule(kind)
    if spec.parameter_type == "length":
        if not all(re.fullmatch(r"[0-9]{1,9}", param.strip()) and int(param) > 0 for param in parameters):
            raise ValueError("Độ dài phải là số nguyên dương.")
        converted = tuple(int(param) for param in parameters)
    elif spec.parameter_type == "number":
        converted = tuple(read_number(param) for param in parameters)
    else:
        converted = ()
    if len(converted) == 2 and converted[0] > converted[1]:
        raise ValueError("Giá trị tối thiểu phải nhỏ hơn hoặc bằng giá trị tối đa.")
    return Rule(kind, converted)


def configured_rule(field, kind, parameters):
    if kind in NUMERIC_RULES and is_identifier(field):
        raise ValueError("Dùng điều kiện chữ số hoặc độ dài cho mã định danh.")
    return compile_rule(kind, tuple(parameters))


def suggested_rule(field):
    folded = " ".join(fold(field).split())
    if is_cccd_field(field):
        return "digits", ("12",)
    if "dien thoai" in folded or folded == "sdt":
        return "digits", ("10",)
    if folded.startswith(("ngay sinh", "ngay cap")):
        return "date", ()
    if folded in ("gio", "thoi gian", "gio phut"):
        return "time", ()
    if folded.startswith("so tien"):
        return "number", ()
    if folded.startswith("so luong"):
        return "integer", ()
    return None


def _bounds(rule, lower, upper, exact, interval):
    params = rule.parameters
    if rule.kind in exact and params:
        return params[0], params[0]
    if rule.kind == lower:
        return params[0], None
    if rule.kind == upper:
        return None, params[0]
    if rule.kind == interval:
        return params
    return None, None


def _length_bounds(rule):
    if rule.kind in {"date", "time", "email"}:
        return {"date": 8, "time": 4, "email": 5}[rule.kind], None
    return _bounds(rule, "min_length", "max_length", {"digits", "length"}, "length_range")


def _numeric_bounds(rule):
    return _bounds(rule, "min_value", "max_value", set(), "value_range")


def _range_error(rule, value, lower, upper, *, length=False):
    if lower == upper and lower is not None and value != lower:
        if rule.kind == "digits":
            difference = f"Thiếu {lower - value}" if value < lower else f"Thừa {value - lower}"
            return f"{value}/{lower} chữ số — {difference} chữ số."
        return (f"Cần đúng {lower} ký tự. Hiện có {value} ký tự." if length
                else f"Cần giá trị bằng {format_number(lower)}.")
    unit = " ký tự" if length else ""
    if lower is not None and value < lower:
        return f"Cần ít nhất {lower if length else format_number(lower)}{unit}."
    if upper is not None and value > upper:
        return f"Cần tối đa {upper if length else format_number(upper)}{unit}."
    return ""


def check_rule(rule, value):
    """Trả về thông báo lỗi cho một quy tắc đang bật."""
    if value is None or isinstance(value, str) and not value.strip():
        return "Chưa nhập giá trị bắt buộc."
    text = str(value)
    kind = rule.kind
    if kind == "digits" and not _DIGITS.fullmatch(text):
        return "Chỉ được chứa chữ số ASCII (0–9)."
    if kind == "letters" and not _only_letters(text):
        return "Chỉ được chứa chữ cái và dấu cách."
    lower, upper = _bounds(rule, "min_length", "max_length", {"digits", "length"}, "length_range")
    if lower is not None or upper is not None:
        return _range_error(rule, len(unicodedata.normalize("NFC", text)), lower, upper, length=True)
    try:
        if kind == "date":
            read_date(text).full_date()
        elif kind == "time":
            read_time(text)
        elif kind in NUMERIC_RULES:
            number = read_number(text)
            if kind == "integer" and number != number.to_integral_value():
                return "Cần nhập số nguyên."
            return _range_error(rule, number, *_numeric_bounds(rule))
        elif kind == "email" and not _valid_email(text):
            return "Nhập email hợp lệ, ví dụ ten@example.com."
    except ValueError as exc:
        return str(exc)
    return ""


def _only_letters(text):
    letter = False
    for char in unicodedata.normalize("NFC", text):
        if char.isalpha():
            letter = True
        elif char == " ":
            letter = False
        elif not (letter and unicodedata.category(char).startswith("M")):
            return False
    return letter or any(char.isalpha() for char in text)


def _valid_email(text):
    local, _, domain = text.rpartition("@")
    return (len(text) <= 254 and len(local) <= 64 and all(len(label) <= 63 for label in domain.split("."))
            and bool(_EMAIL.fullmatch(text)))


def conflicting_templates(entries):
    """Tìm các mẫu có tập điều kiện đã chọn không thể đồng thời thỏa mãn."""
    conflict = set()
    for bounds in (_length_bounds, _numeric_bounds):
        limits = [(name, *bounds(rule)) for name, rule in entries]
        lows = [(low, name) for name, low, _ in limits if low is not None]
        highs = [(high, name) for name, _, high in limits if high is not None]
        if bounds == _numeric_bounds:
            lows.extend((0, name) for name, rule in entries if rule.kind == "digits")
        if lows and highs:
            low, low_name = max(lows)
            high, high_name = min(highs)
            if low > high:
                conflict.update(name for limit, name in lows if limit > high)
                conflict.update(name for limit, name in highs if limit < low)
            elif bounds == _numeric_bounds:
                integral = {name for name, rule in entries if rule.kind in {"digits", "integer"}}
                low_int = read_number(low).to_integral_value(rounding=ROUND_CEILING)
                high_int = read_number(high).to_integral_value(rounding=ROUND_FLOOR)
                if integral and low_int > high_int:
                    conflict.update({low_name, high_name, *integral})
    lexical = {"digits", "letters", "date", "time", "email"}
    for (left, lhs), (right, rhs) in combinations(entries, 2):
        lhs_kind = "number" if lhs.kind in NUMERIC_RULES else lhs.kind
        rhs_kind = "number" if rhs.kind in NUMERIC_RULES else rhs.kind
        pair = {lhs_kind, rhs_kind}
        if len(pair) == 2 and pair <= lexical | {"number"} and not pair <= {"digits", "number", "date"}:
            conflict.update((left, right))
    return tuple(dict.fromkeys(name for name, _ in entries if name in conflict))
