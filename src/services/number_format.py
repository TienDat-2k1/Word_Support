"""Phân tích số tiếng Việt và hiển thị Decimal."""
import re
from decimal import Decimal, ROUND_HALF_UP, localcontext

from src.utils.text_utils import fold

_NUMBER = re.compile(r"[+-]?(?:[0-9]+|[0-9]{1,3}(?:\.[0-9]{3})+)(?:,[0-9]+)?")
_DIGITS = ("không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín")
_GROUPS = ("", "nghìn", "triệu", "tỷ", "nghìn tỷ", "triệu tỷ", "tỷ tỷ",
           "nghìn tỷ tỷ", "triệu tỷ tỷ", "tỷ tỷ tỷ", "nghìn tỷ tỷ tỷ", "triệu tỷ tỷ tỷ")


def is_identifier(field):
    name = " ".join(re.findall(r"[a-z0-9]+", fold(field)))
    if re.match(r"(?:ma|id|code)\b", name):
        return True
    return bool(re.search(r"\b(?:cccd|cmnd|sdt|dien thoai|phone|can cuoc|dinh danh|ho chieu|passport|tai khoan)\b", name))


def read_number(value):
    if isinstance(value, Decimal) and value.is_finite():
        return value
    text = str(value).strip()
    if not _NUMBER.fullmatch(text):
        raise ValueError("Nhập số hợp lệ. Dùng dấu chấm phân nhóm nghìn và dấu phẩy cho phần thập phân.")
    return Decimal(text.replace(".", "").replace(",", "."))


def number(value, places=None):
    if places is not None:
        with localcontext() as context:
            context.prec = max(28, value.adjusted() + places + 3, len(value.as_tuple().digits) + places + 3)
            value = value.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    integer, separator, fractional = format(value.copy_abs(), "f").partition(".")
    first = (len(integer) - 1) % 3 + 1
    groups = [integer[:first], *(integer[index:index + 3] for index in range(first, len(integer), 3))]
    return ("-" if value < 0 else "") + ".".join(groups) + ("," + fractional if separator else "")


def money(value, unit=None):
    return number(value) + " " + (unit or "đồng")


def _group_words(group, explicit_hundreds):
    hundreds, remainder = divmod(group, 100)
    tens, ones = divmod(remainder, 10)
    words = [_DIGITS[hundreds], "trăm"] if hundreds or explicit_hundreds else []
    if tens == 0 and ones and words:
        words.append("lẻ")
    elif tens == 1:
        words.append("mười")
    elif tens > 1:
        words.extend((_DIGITS[tens], "mươi"))
    if ones:
        special = {1: "mốt", 4: "tư", 5: "lăm"} if tens > 1 else {5: "lăm"} if tens == 1 else {}
        words.append(special.get(ones, _DIGITS[ones]))
    return words


def moneytext(value):
    integer, _, fraction = format(value.copy_abs(), "f").partition(".")
    if len(integer) > 3 * len(_GROUPS):
        raise ValueError("Số tiền bằng chữ hỗ trợ tối đa 36 chữ số ở phần nguyên.")
    words = ["âm"] if value < 0 else []
    if integer == "0":
        words.append("không")
    groups = "0" * (-len(integer) % 3) + integer
    for index in range(0, len(groups), 3):
        group = int(groups[index:index + 3])
        if group:
            words.extend(_group_words(group, index > 0))
            unit = _GROUPS[(len(groups) - index) // 3 - 1]
            if unit:
                words.append(unit)
    if fraction.strip("0"):
        words.append("phẩy")
        words.extend(_DIGITS[int(digit)] for digit in fraction)
    words.append("đồng")
    return " ".join(words).capitalize()
