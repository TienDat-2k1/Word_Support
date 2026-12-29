"""Nhận diện thẻ cũ để báo lỗi."""
import re

from src.services.placeholder_service import (
    PLACEHOLDER_CLOSE, PLACEHOLDER_OPEN, has_tag_char, has_tag_delimiter, make_tag, scan_tags,
)

LEGACY_OPEN = "{{"
LEGACY_CLOSE = "}}"
_LEGACY_RUNS = re.compile(r"\{\{+|\}\}+")
_ANGLE = {LEGACY_OPEN[0]: PLACEHOLDER_OPEN[0], LEGACY_CLOSE[0]: PLACEHOLDER_CLOSE[0]}


def has_document_tag_char(text):
    return has_tag_char(text) or LEGACY_OPEN[0] in text or LEGACY_CLOSE[0] in text


def has_document_delimiter(text):
    return has_tag_delimiter(text) or LEGACY_OPEN in text or LEGACY_CLOSE in text


def scan_document_tags(text):
    if LEGACY_OPEN in text or LEGACY_CLOSE in text:
        return _scan_legacy(text)
    return scan_tags(text)


def _scan_legacy(text):
    # Chỉ tạo bản chiếu trong bộ nhớ, giữ nguyên chỉ số và nội dung tham số gốc.
    projected = _LEGACY_RUNS.sub(lambda match: _ANGLE[match[0][0]] * len(match[0]), text)
    for start, end, raw, body, message, suggestion in scan_tags(projected):
        original = text[start:end]
        if original == raw:
            yield start, end, raw, body, message, suggestion
            continue
        if not message:
            opened = original.startswith(LEGACY_OPEN)
            closed = original.endswith(LEGACY_CLOSE)
            body = text[start + len(PLACEHOLDER_OPEN):end - len(PLACEHOLDER_CLOSE)]
            if opened != closed:
                message = "Ký hiệu mở và đóng placeholder không tương ứng."
            elif opened:
                message = "Cú pháp placeholder cũ không còn được hỗ trợ. Hãy sửa thẻ thành cú pháp << >>."
            if message:
                suggestion = make_tag(body.strip())
        yield start, end, original, body if not message else "", message, suggestion
