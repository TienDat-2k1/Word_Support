"""Danh sách định dạng hiển thị dùng chung giữa bộ phân tích và giao diện."""
import re
import unicodedata
from dataclasses import dataclass
from typing import Callable

from src.services.date_expression import completed_years
from src.services.number_format import money, moneytext, number
from src.utils.text_utils import fold

_WORD = re.compile(r"[^\W\d_][^\W_]*", re.UNICODE)
_SPACE = re.compile(r"[^\S\r\n]+")
_WEEKDAYS = ("Thứ hai", "Thứ ba", "Thứ tư", "Thứ năm", "Thứ sáu", "Thứ bảy", "Chủ nhật")


def _change_first_letter(text, change_case):
    for index, char in enumerate(text):
        if char.isalpha():
            return text[:index] + change_case(char) + text[index + 1:]
    return text


def capitalize(text):
    return _change_first_letter(text, str.upper)


def title(text):
    return _WORD.sub(lambda word: capitalize(word[0].lower()), unicodedata.normalize("NFC", text))


def given_name(text):
    parts = text.rsplit(maxsplit=1)
    return parts[-1] if parts else ""


def longday(value):
    parts = [f"năm {value.year:04d}"]
    if value.month is not None:
        parts.insert(0, f"tháng {value.month:02d}")
    if value.day is not None:
        parts.insert(0, f"ngày {value.day:02d}")
    return " ".join(parts)


@dataclass(frozen=True)
class Formatter:
    apply: Callable
    example: str
    date_parts: str = ""
    value_type: str = "text"
    argument: str = ""
    syntax: str = ""


FORMATTERS = {
    "date": Formatter(lambda v: f"{v.day:02d}/{v.month:02d}/{v.year:04d}", "05/03/2001", "day"),
    "day": Formatter(lambda v: f"{v.day:02d}", "05", "day"),
    "month": Formatter(lambda v: f"{v.month:02d}", "03", "month"),
    "year": Formatter(lambda v: f"{v.year:04d}", "2001", "year"),
    "longday": Formatter(longday, "ngày 05 tháng 03 năm 2001", "year"),
    "weekday": Formatter(lambda v: _WEEKDAYS[v.full_date().weekday()], "Thứ hai", "day"),
    "daymonth": Formatter(lambda v: f"{v.day:02d}/{v.month:02d}", "05/03", "day"),
    "monthyear": Formatter(lambda v: f"{v.month:02d}/{v.year:04d}", "03/2001", "month"),
    "iso": Formatter(lambda v: v.full_date().isoformat(), "2001-03-05", "day"),
    "shortyear": Formatter(lambda v: f"{v.year % 100:02d}", "01", "year"),
    "upper": Formatter(str.upper, "NGUYỄN VĂN AN"),
    "lower": Formatter(str.lower, "nguyễn văn an"),
    "title": Formatter(title, "Nguyễn Văn An"),
    "capitalize": Formatter(capitalize, "Tôi đã gặp anh Nguyễn."),
    "lowerfirst": Formatter(lambda text: _change_first_letter(text, str.lower), "tôi đã gửi UBND."),
    "given_name": Formatter(given_name, "Nguyễn Văn An → An"),
    "trim": Formatter(str.strip, "Bỏ khoảng trắng ở hai đầu"),
    "normalize_space": Formatter(lambda text: _SPACE.sub(" ", text), "Gộp khoảng trắng, giữ xuống dòng"),
    "number": Formatter(number, "1.250,50", value_type="number", argument="precision", syntax="number(2)"),
    "money": Formatter(money, "1.250,5 đồng", value_type="number", argument="unit", syntax='money("VNĐ")'),
    "moneytext": Formatter(moneytext, "Một nghìn hai trăm năm mươi đồng", value_type="number"),
    "age": Formatter(completed_years, "Tuổi tròn tại ngày tham chiếu", "day", argument="reference",
                     syntax='age(@"Ngày xảy ra")'),
    "default": Formatter(lambda value, fallback: fallback if value is None else value, "Chưa xác định",
                         argument="fallback", syntax='default("Chưa xác định")'),
    "longtime": Formatter(lambda value: f"{value.hour:02d} giờ {value.minute:02d} phút", "08 giờ 30 phút",
                          value_type="time"),
}

ALIASES = {"ngay": "day", "thang": "month", "nam": "year", "d": "day", "m": "month", "y": "year",
           "capitalize each word": "title"}


def formatter_name(name):
    name = " ".join(fold(name).split())
    return ALIASES.get(name, name)
