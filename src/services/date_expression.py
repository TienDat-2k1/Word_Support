"""Ngày lịch cục bộ và giá trị ngày có độ chính xác tháng hoặc năm."""
import re
from calendar import monthrange
from dataclasses import dataclass
from datetime import date, time, timedelta

from src.utils.date_utils import parse_date

_ISO = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
_MONTH_YEAR = re.compile(r"([0-9]{1,2})/([0-9]{4})")
_YEAR = re.compile(r"[0-9]{4}")
_TIME = re.compile(r"([0-9]{1,2}):([0-9]{2})(?::([0-9]{2}))?")


def read_time(text):
    if match := _TIME.fullmatch(text.strip()):
        try:
            hour, minute, second = match.groups()
            return time(int(hour), int(minute), int(second or 0))
        except ValueError:
            pass
    raise ValueError("Nhập giờ hợp lệ theo dạng HH:mm hoặc HH:mm:ss.")


def completed_years(birth, reference):
    born = birth.full_date()
    at = reference.full_date()
    if born > at:
        raise ValueError("Ngày sinh lớn hơn ngày tham chiếu.")
    birthday = min(born.day, monthrange(at.year, born.month)[1])
    return at.year - born.year - ((at.month, at.day) < (born.month, birthday))


@dataclass(frozen=True)
class CalendarDate:
    year: int
    month: int | None = None
    day: int | None = None

    @classmethod
    def from_date(cls, value):
        return cls(value.year, value.month, value.day)

    def full_date(self):
        if self.day is None:
            raise ValueError("Cần ngày đầy đủ (dd/mm/yyyy).")
        return date(self.year, self.month, self.day)


def read_date(text):
    text = text.strip()
    parts = parse_date(text)
    if parts:
        day, month, year = parts
        return CalendarDate(year, month, day)
    if _ISO.fullmatch(text):
        try:
            return CalendarDate.from_date(date.fromisoformat(text))
        except ValueError:
            pass
    if match := _MONTH_YEAR.fullmatch(text):
        month, year = map(int, match.groups())
        if 1 <= month <= 12 and year:
            return CalendarDate(year, month)
    if _YEAR.fullmatch(text) and int(text):
        return CalendarDate(int(text))
    raise ValueError("Giá trị ngày không hợp lệ. Dùng dd/mm/yyyy, mm/yyyy hoặc yyyy.")


def shift_date(value, offset, unit):
    current = value.full_date()
    try:
        if unit in ("d", "w"):
            result = current + timedelta(days=offset * (7 if unit == "w" else 1))
        else:
            year, month = divmod(
                (current.year - 1) * 12 + current.month - 1 + offset * (12 if unit == "y" else 1), 12,
            )
            year, month = year + 1, month + 1
            result = date(year, month, min(current.day, monthrange(year, month)[1]))
    except (OverflowError, ValueError) as exc:
        raise ValueError("Kết quả phép tính vượt phạm vi năm 0001–9999.") from exc
    return CalendarDate.from_date(result)
