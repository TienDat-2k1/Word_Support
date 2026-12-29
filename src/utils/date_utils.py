"""Nhận diện, kiểm tra và chuẩn hóa ngày nhập trong hồ sơ."""
import re
from datetime import date

from src.config import DATE_KEYWORDS
from src.utils.text_utils import fold
_DATE_SEP = re.compile(r"^(\d{1,2})[/\-.\s](\d{1,2})[/\-.\s](\d{4})$")
_DATE_COMPACT = re.compile(r"^(\d{2})(\d{2})(\d{4})$")


def is_date_field(name):
    """Trường có tên chứa 'ngày' (không phân biệt dấu) được coi là trường ngày."""
    n = fold(name)
    return any(k in n for k in DATE_KEYWORDS)


def parse_date(s):
    """'11/2/2026' -> (11, 2, 2026). Không phải ngày hợp lệ -> None."""
    s = (s or "").strip()
    m = _DATE_SEP.match(s) or _DATE_COMPACT.match(s)
    if not m:
        return None
    d, mo, y = (int(x) for x in m.groups())
    try:
        date(y, mo, d)
    except ValueError:
        return None
    return d, mo, y


def normalize_date(s):
    """'11/2/2026' -> '11/02/2026'. Không phải ngày hợp lệ thì trả nguyên văn."""
    p = parse_date(s)
    return f"{p[0]:02d}/{p[1]:02d}/{p[2]:04d}" if p else (s or "").strip()
