"""Mã nghiệp vụ của hồ sơ và nhận diện trường CCCD."""
import re
from collections import Counter
from functools import lru_cache

from src.utils.text_utils import fold

_DUPLICATE_CCCD = "Số CCCD đã được dùng cho hồ sơ khác. Hãy kiểm tra các hồ sơ trước khi lưu."


@lru_cache(maxsize=8192)
def is_cccd_field(field):
    return " ".join(fold(field).split()) in {
        "cccd", "so cccd", "so can cuoc", "can cuoc cong dan", "so can cuoc cong dan",
        "so dinh danh ca nhan",
    }


def is_profile_cccd(field, registry=None):
    if is_cccd_field(field):
        return True
    entry = registry.resolve(field) if registry is not None else None
    return bool(entry and any(map(is_cccd_field, (entry.canonical_name, *entry.alternate_names))))


def profile_cccd(record, registry=None):
    values = {value.strip() for field, value in record["values"].items()
              if is_profile_cccd(field, registry) and value.strip()}
    if len(values) == 1:
        number = next(iter(values))
        if re.fullmatch(r"[0-9]{12}", number):
            return number
    return None


def profile_codes(records, registry=None):
    identities = {record["profile_id"]: profile_cccd(record, registry) for record in records if "profile_id" in record}
    numbers = Counter(identities.values())
    prefixes = Counter(key[:8] for key in identities)
    return {
        key: number if number and numbers[number] == 1 else f"TẠM-{key[:8] if prefixes[key[:8]] == 1 else key}"
        for key, number in identities.items()
    }


def require_unique_cccd(previous, updated, registry=None):
    old = Counter(number for record in previous if (number := profile_cccd(record, registry)))
    new = Counter(number for record in updated if (number := profile_cccd(record, registry)))
    if any(count > 1 and count > old[number] for number, count in new.items()):
        raise ValueError(_DUPLICATE_CCCD)


def require_unique_record_cccd(records, record, previous=None, registry=None):
    """Kiểm tra số mới khi lưu một hồ sơ, giữ nguyên quy tắc với dữ liệu cũ."""
    number = profile_cccd(record, registry)
    if not number or (previous is not None and profile_cccd(previous, registry) == number):
        return
    if any(profile_cccd(other, registry) == number for other in records):
        raise ValueError(_DUPLICATE_CCCD)
