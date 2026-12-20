"""Thứ tự và kích thước trường trên giao diện nhập hồ sơ."""
from functools import lru_cache

from src.utils.text_utils import fold


GROUPS = (
    (
        ("Tên hồ sơ",), ("Số hồ sơ",), ("Số văn bản",), ("Tên vụ việc",),
        ("Đơn vị",), ("Cơ quan",), ("Hệ điều tra/Ký hiệu văn bản",),
        ("Số KTVA",), ("Số KTBC",), ("Số LTG",), ("Số phê chuẩn KTBC",), ("Số phê chuẩn LTG",),
    ),
    (
        ("Ngày phát hiện/làm việc", "Ngày phát hiện", "Ngày làm việc", "Ngày tiếp nhận"),
        ("Ngày lập biên bản",), ("Giờ",), ("Phút",), ("Thời gian bắt đầu",),
        ("Thời gian kết thúc",), ("Địa điểm làm việc", "Nơi làm việc"),
    ),
    (
        ("Điều tra viên",), ("Cán bộ điều tra",), ("Cán bộ",), ("Chức vụ",),
        ("Người lập biên bản",), ("Người chứng kiến",),
    ),
    (
        ("Họ và tên", "Họ tên"), ("Họ và tên viết hoa",), ("Tên gọi khác",),
        ("Giới tính",), ("Ngày sinh", "Sinh ngày"), ("Nơi sinh",), ("Quê quán",),
        ("Quốc tịch",), ("Dân tộc",), ("Tôn giáo",), ("Nghề nghiệp",),
        ("Trình độ học vấn", "Trình độ"), ("CCCD", "Số CCCD"), ("Ngày cấp CCCD",),
        ("Nơi cấp CCCD",), ("Số điện thoại",), ("Cha",), ("Mẹ",),
    ),
    (("Nơi thường trú",), ("Nơi tạm trú",), ("Nơi ở hiện nay",), ("Địa chỉ",)),
    (
        ("Hành vi", "Hành vi vi phạm"), ("Hành vi phạm tội",), ("Nội dung làm việc",),
        ("Diễn biến sự việc",), ("Tài sản",), ("Số tiền",), ("Lời khai",),
        ("Kết quả xác minh",), ("Ý kiến",), ("Ghi chú",), ("Tiền án",), ("Tiền sự",),
    ),
)

RANK = {fold(alias): (group, priority)
        for group, entries in enumerate(GROUPS)
        for priority, aliases in enumerate(entries) for alias in aliases}

SHORT = frozenset(map(fold, (
    "Số hồ sơ", "Số văn bản", "Giờ", "Phút", "Thời gian bắt đầu", "Thời gian kết thúc",
    "Họ và tên", "Họ tên", "Tên gọi khác", "Giới tính", "Quốc tịch", "Dân tộc",
    "Tôn giáo", "CCCD", "Số CCCD", "Số điện thoại", "Số tiền",
)))
MULTILINE = frozenset(map(fold, (
    "Địa chỉ", "Nơi thường trú", "Nơi tạm trú", "Nơi ở hiện nay", "Hành vi",
    "Hành vi vi phạm", "Hành vi phạm tội", "Nội dung làm việc", "Diễn biến sự việc",
    "Lời khai", "Kết quả xác minh", "Ý kiến", "Ghi chú",
)))
PREFERRED_PAIRS = frozenset((fold(left), fold(right)) for left, right in (
    ("Giờ", "Phút"), ("Thời gian bắt đầu", "Thời gian kết thúc"),
    ("Họ và tên", "Ngày sinh"), ("Họ tên", "Ngày sinh"), ("Giới tính", "Quốc tịch"),
    ("Dân tộc", "Tôn giáo"), ("CCCD", "Ngày cấp CCCD"), ("Số CCCD", "Ngày cấp CCCD"),
))


@lru_cache(maxsize=2048)
def field_key(field):
    return fold(field)


def business_rank(field):
    return RANK.get(field_key(field), (len(GROUPS), 0))


def order_fields(fields, mode, previous=()):
    # Trên nhiều mẫu, giữ thứ tự tương đối của các trường đang hiện.
    wanted = set(fields)
    ordered = dict.fromkeys(field for field in previous if field in wanted)
    ordered.update(dict.fromkeys(fields))
    return list(ordered) if mode == "template" else sorted(ordered, key=business_rank)
