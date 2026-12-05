"""Kiểm tra cú pháp thẻ và dữ liệu trước khi tạo tài liệu Word."""
import logging
from dataclasses import dataclass, replace
from pathlib import PurePosixPath

from docx.oxml.ns import qn
from lxml import etree

from src.config import AUTO_KEYS, TAG
from src.services.word_service import (
    group_text, iter_document_containers, iter_paragraphs, open_document,
    split_tag, text_groups,
)
from src.utils.date_utils import parse_date

logger = logging.getLogger(__name__)

SCOPE = ("Hỗ trợ thẻ trong đoạn văn, bảng (kể cả ô gộp), đầu/chân trang và phần chữ của liên kết. "
         "Đặt trọn thẻ trong một đoạn. Chuyển thẻ trong hộp chữ, ghi chú, trường Word, "
         "vùng theo dõi thay đổi hoặc khối nội dung đặc biệt sang vùng được hỗ trợ.")

_TEXT_TAGS = tuple(qn(tag) for tag in ("w:t", "w:delText", "w:instrText", "a:t"))
_PARAGRAPH = qn("w:p")
_EXTRA_PARTS = {"footnotes.xml": "Chú thích chân trang", "endnotes.xml": "Chú thích cuối tài liệu",
                "comments.xml": "Bình luận"}
_DATE_PARTS = {"ngay", "thang", "nam"}


@dataclass(frozen=True)
class TemplateIssue:
    location: str
    message: str
    error: bool = True


@dataclass(frozen=True)
class TemplateReport:
    fields: tuple[str, ...] = ()
    date_fields: tuple[str, ...] = ()
    issues: tuple[TemplateIssue, ...] = ()
    missing: tuple[str, ...] = ()
    readable: bool = True
    required_issues: tuple[TemplateIssue, ...] = ()

    @property
    def errors(self):
        return tuple(issue for issue in self.issues if issue.error)


def unreadable_report(exc):
    logger.warning("Không đọc được biểu mẫu Word (%s)", type(exc).__name__)
    return TemplateReport(issues=(TemplateIssue(
        "Tệp Word", "Không đọc được mẫu. Kiểm tra tệp, quyền truy cập và định dạng DOCX.",
    ),), readable=False)


def inspect_template(path):
    try:
        return inspect_document(open_document(path))
    except Exception as exc:
        return unreadable_report(exc)


def _inspect_group(text, location, fields, date_fields, issues):
    matches = list(TAG.finditer(text))
    for match in matches:
        raw = match.group(1)
        name, fmt = split_tag(raw)
        is_auto = name.lower() in AUTO_KEYS
        if not name:
            issues.append(TemplateIssue(location, f"Thẻ {match.group()} thiếu tên trường."))
        elif "|" in raw and (fmt not in _DATE_PARTS or raw.count("|") != 1):
            issues.append(TemplateIssue(location, f"Định dạng của {match.group()} không hợp lệ. "
                                                  "Dùng ngày, tháng hoặc năm sau dấu |."))
        elif fmt and is_auto and name.lower() != "today":
            issues.append(TemplateIssue(location, "Dùng {{today|%s}} hoặc {{%s}}." % (fmt, name)))
        elif not is_auto:
            fields.setdefault(name, None)
            if fmt:
                date_fields.setdefault(name, None)
    remainder = TAG.sub(" ", text)
    if "{{" in remainder or "}}" in remainder or "{{{" in text or "}}}" in text:
        issues.append(TemplateIssue(location, "Thẻ thiếu dấu ngoặc, lồng thẻ hoặc bị ngắt. "
                                               "Đặt trọn thẻ, ví dụ {{Họ và tên}}, trong một đoạn."))
    return bool(matches)


def _has_brace(node):
    value = node.text or ""
    return "{" in value or "}" in value


def _inspect_unsupported(root, location, covered, issues):
    if not any(_has_brace(node) and node not in covered for node in root.iter(*_TEXT_TAGS)):
        return
    paragraphs = {}
    for node in root.iter(*_TEXT_TAGS):
        if node not in covered and node.text:
            paragraph = next(node.iterancestors(_PARAGRAPH), root)
            paragraphs.setdefault(paragraph, []).append(node.text)
    if any(("{{" in text or "}}" in text) for parts in paragraphs.values()
           if (text := "".join(parts))):
        issues.append(TemplateIssue(location, "Có dấu thẻ trong vùng Word chưa hỗ trợ. "
                                              "Chuyển thẻ sang đoạn văn, bảng hoặc đầu/chân trang."))


def inspect_document(doc, *, tagged_paragraphs=None):
    fields, date_fields, issues = {}, {}, []
    found = False
    for label, container in iter_document_containers(doc):
        covered = set()
        for number, paragraph in enumerate(iter_paragraphs(container), 1):
            # Chỉ các đoạn có dấu ngoặc mới cần ghép text qua nhiều run.
            if not any(map(_has_brace, paragraph._p.iter(*_TEXT_TAGS))):
                continue
            has_tag = False
            for nodes in text_groups(paragraph):
                covered.update(nodes)
                text = group_text(nodes)
                if "{{" in text or "}}" in text:
                    has_tag |= _inspect_group(text, f"{label}, đoạn {number}", fields, date_fields, issues)
            if has_tag:
                found = True
                if tagged_paragraphs is not None:
                    tagged_paragraphs.append(paragraph)
        _inspect_unsupported(container._element, label, covered, issues)

    for part in doc.part.package.parts:
        label = _EXTRA_PARTS.get(PurePosixPath(str(part.partname)).name)
        if label:
            root = etree.fromstring(part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True))
            _inspect_unsupported(root, label, set(), issues)

    if not found and not issues:
        issues.append(TemplateIssue("Tệp Word", "Mẫu chưa có thẻ điền. Tệp xuất giữ nội dung mẫu.", error=False))
    return TemplateReport(tuple(fields), tuple(date_fields), tuple(dict.fromkeys(issues)))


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
