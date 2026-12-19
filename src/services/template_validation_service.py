"""Kiểm tra cú pháp thẻ và dữ liệu trước khi tạo tài liệu Word."""
import logging
import re
from dataclasses import dataclass, replace
from pathlib import PurePosixPath

from docx.oxml.ns import qn
from lxml import etree

from src.config import AUTO_KEYS, TAG
from src.services.word_service import (
    group_text, iter_document_containers, iter_located_paragraphs, open_document,
    split_tag, text_groups,
)
from src.utils.date_utils import parse_date

logger = logging.getLogger(__name__)

SCOPE = ("Kiểm tra thẻ trong nội dung chính, bảng, đầu/chân trang và phần chữ của liên kết. "
         "Thẻ trong hộp chữ, hình vẽ và các vùng Word đặc biệt được báo để chuyển "
         "sang vùng có thể điền. Đặt trọn mỗi thẻ trong một đoạn.")

_TEXT_TAGS = tuple(qn(tag) for tag in ("w:t", "w:delText", "w:instrText", "a:t"))
_PARAGRAPHS = (qn("w:p"), qn("a:p"))
_TEXT_BOX = qn("w:txbxContent")
_EXTRA_PARTS = {"footnotes.xml": "Chú thích chân trang", "endnotes.xml": "Chú thích cuối tài liệu",
                "comments.xml": "Bình luận"}
_DATE_PARTS = {"ngay", "thang", "nam"}
_BRACES = re.compile(r"\{+|\}+")
_TEXT_BOUNDARY = re.compile(r"[:;!?…\n\t]|\.(?=\s)")


@dataclass(frozen=True)
class TemplateIssue:
    location: str
    message: str
    error: bool = True
    raw: str = ""
    excerpt: str = ""
    suggestion: str = ""


@dataclass(frozen=True)
class TemplateReport:
    fields: tuple[str, ...] = ()
    date_fields: tuple[str, ...] = ()
    issues: tuple[TemplateIssue, ...] = ()
    missing: tuple[str, ...] = ()
    readable: bool = True
    required_issues: tuple[TemplateIssue, ...] = ()
    checked: bool = True
    retryable: bool = False

    @property
    def errors(self):
        return tuple(issue for issue in self.issues if issue.error)


def unreadable_report(exc):
    logger.warning("Không đọc được biểu mẫu Word (%s)", type(exc).__name__)
    return TemplateReport(issues=(TemplateIssue(
        "Tệp Word", "Không đọc được mẫu. Kiểm tra tệp, quyền truy cập và định dạng DOCX.",
    ),), readable=False, retryable=isinstance(exc, OSError))


def inspect_template(path):
    try:
        return inspect_document(open_document(path))
    except Exception as exc:
        return unreadable_report(exc)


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


def _analyze_tags(text):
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
                inner = TAG.search(body)
                suggestion = _suggest(inner[1] if inner else body.replace("{", "").replace("}", ""))
                yield raw, "", "Placeholder lồng nhau sai cú pháp.", suggestion
            elif width > 2 or close_width > 2:
                yield raw, "", "Thừa dấu ngoặc.", _suggest(body)
            elif width == 1 or close_width == 1:
                side = "mở" if width == 1 else "đóng"
                yield raw, "", f"Thiếu một dấu ngoặc {side}.", _suggest(body)
            elif not body.strip():
                yield raw, "", "Placeholder rỗng, thiếu tên trường.", _suggest("")
            else:
                yield raw, body, "", ""
            index = close_index + 1
            boundary = close_end
            continue
        if width >= 2:
            if token[0][0] == "{":
                stop = tokens[index + 1].start() if index + 1 < len(tokens) else len(text)
                body = text[end:stop].rstrip()
                yield text[start:end] + body, "", "Thiếu dấu đóng }} hoặc thẻ bị ngắt.", _suggest(body)
                boundary = stop
            else:
                body = _TEXT_BOUNDARY.split(text[boundary:start])[-1].strip()
                yield body + token[0], "", "Thiếu dấu mở {{ hoặc thẻ bị ngắt.", _suggest(body)
                boundary = end
        index += 1


def _inspect_group(text, location, excerpt, fields, date_fields, issues, *, supported=True):
    found = False
    for raw, body, message, suggestion in _analyze_tags(text):
        if message:
            issues.append(TemplateIssue(location, message, raw=raw, excerpt=excerpt, suggestion=suggestion))
            continue
        name, fmt = split_tag(body)
        is_auto = name.lower() in AUTO_KEYS
        if not name:
            message, suggestion = "Placeholder thiếu tên trường.", _suggest("")
        elif "|" in body and (fmt not in _DATE_PARTS or body.count("|") != 1):
            message = "Định dạng sau dấu | không hợp lệ. Dùng ngày, tháng hoặc năm."
            suggestion = _suggest(name)
        elif fmt and is_auto and name.lower() != "today":
            message = "Dùng {{today|%s}} hoặc {{%s}}." % (fmt, name)
            suggestion = _suggest(name)
        elif not supported:
            message = "Có thẻ trong vùng Word chưa hỗ trợ điền dữ liệu."
            suggestion = f"Chuyển {raw} sang đoạn văn, bảng hoặc đầu/chân trang."
        if message:
            issues.append(TemplateIssue(location, message, raw=raw, excerpt=excerpt, suggestion=suggestion))
        else:
            found = True
            if not is_auto:
                fields.setdefault(name, None)
                if fmt:
                    date_fields.setdefault(name, None)
    return found


def _has_brace(node):
    value = node.text or ""
    return "{" in value or "}" in value


def _inspect_unsupported(root, label, covered, locations, issues):
    for number, paragraph in enumerate(root.iter(*_PARAGRAPHS), 1):
        nodes = [node for node in paragraph.iter(*_TEXT_TAGS)
                 if next(node.iterancestors(*_PARAGRAPHS), None) is paragraph]
        if not any(node not in covered and _has_brace(node) for node in nodes):
            continue
        location = locations.get(paragraph)
        if location is None:
            host = next((locations[p] for p in paragraph.iterancestors(*_PARAGRAPHS) if p in locations), label)
            if next(paragraph.iterancestors(_TEXT_BOX), None) is not None:
                location = f"{host}, hộp chữ, đoạn XML {number}"
            elif paragraph.tag == qn("a:p"):
                location = f"{host}, hình vẽ, đoạn XML {number}"
            else:
                location = f"{label}, đoạn XML {number}" if locations else label
        excerpt = "".join(node.text or "" for node in nodes)
        # Ngắt tại phần văn bản mà bộ điền đã kiểm tra.
        parts = []
        for node in nodes:
            if node in covered:
                if parts:
                    _inspect_group("".join(parts), location, excerpt, {}, {}, issues, supported=False)
                    parts.clear()
            else:
                parts.append(node.text or "")
        if parts:
            _inspect_group("".join(parts), location, excerpt, {}, {}, issues, supported=False)


def inspect_document(doc, *, tagged_paragraphs=None):
    fields, date_fields, issues = {}, {}, []
    found = False
    for label, container in iter_document_containers(doc):
        covered, locations = set(), {}
        for position, paragraph in iter_located_paragraphs(container):
            location = locations[paragraph._p] = f"{label}, {position}"
            if not any(map(_has_brace, paragraph._p.iter(*_TEXT_TAGS))):
                continue
            has_tag = False
            for nodes in text_groups(paragraph):
                covered.update(nodes)
                text = group_text(nodes)
                if "{" in text or "}" in text:
                    has_tag |= _inspect_group(text, location, paragraph.text, fields, date_fields, issues)
            if has_tag:
                found = True
                if tagged_paragraphs is not None:
                    tagged_paragraphs.append(paragraph)
        _inspect_unsupported(container._element, label, covered, locations, issues)

    for part in doc.part.package.parts:
        label = _EXTRA_PARTS.get(PurePosixPath(str(part.partname)).name)
        if label:
            root = etree.fromstring(part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True))
            _inspect_unsupported(root, label, set(), {}, issues)

    if not found and not issues:
        issues.append(TemplateIssue("Tệp Word", "Mẫu chưa có thẻ điền. Tệp xuất giữ nội dung mẫu.", error=False))
    return TemplateReport(tuple(fields), tuple(date_fields), tuple(issues))



def check_required_fields(report, values, required):
    if not report.readable:
        return ()
    issues = []
    for field in required:
        value = (values.get(field) or "").strip()
        if field not in report.fields:
            message = "Thẻ không còn trong mẫu. Hãy sửa cấu hình trường bắt buộc."
        elif not value:
            message = "Chưa nhập giá trị bắt buộc."
        elif field in report.date_fields and parse_date(value) is None:
            message = "Cần nhập ngày hợp lệ theo dạng dd/mm/yyyy."
        else:
            continue
        issues.append(TemplateIssue(field, message))
    return tuple(issues)


def check_values(report, values, required=()):
    missing = tuple(field for field in report.fields if not (values.get(field) or "").strip())
    invalid_dates = tuple(
        TemplateIssue(field, "Nhập ngày hợp lệ theo dạng dd/mm/yyyy để tách ngày, tháng hoặc năm.")
        for field in report.date_fields if field not in missing and parse_date(values[field]) is None
    )
    return replace(report, issues=report.issues + invalid_dates, missing=missing,
                   required_issues=check_required_fields(report, values, required))
