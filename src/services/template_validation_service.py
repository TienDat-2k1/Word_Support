"""Kiểm tra cú pháp thẻ và dữ liệu trước khi tạo tài liệu Word."""
import logging
from collections.abc import Mapping
from dataclasses import dataclass, replace
from pathlib import PurePosixPath

from docx.oxml.ns import qn
from lxml import etree

from src.services.data_validation import REQUIRED, RULES, check_rule
from src.services.formatter_registry import FORMATTERS
from src.services.placeholder_legacy import has_document_tag_char, scan_document_tags
from src.services.placeholder_service import (
    Expression, FieldValueError, PlaceholderError, VariableResolver, is_blank, parse_expression,
    potential_declarations, source_text, split_record,
)
from src.services.word_service import (
    group_text, iter_document_containers, iter_located_paragraphs, open_document,
    text_groups,
)
from src.utils.text_utils import fold

logger = logging.getLogger(__name__)

SCOPE = ("Kiểm tra thẻ trong nội dung chính, bảng, đầu/chân trang và phần chữ của liên kết. "
         "Thẻ trong hộp chữ, hình vẽ và các vùng Word đặc biệt được báo để chuyển "
         "sang vùng có thể điền. Đặt trọn mỗi thẻ trong một đoạn.")

_TEXT_TAGS = tuple(qn(tag) for tag in ("w:t", "w:delText", "w:instrText", "a:t"))
_PARAGRAPHS = (qn("w:p"), qn("a:p"))
_TEXT_BOX = qn("w:txbxContent")
_EXTRA_PARTS = {"footnotes.xml": "Chú thích chân trang", "endnotes.xml": "Chú thích cuối tài liệu",
                "comments.xml": "Bình luận"}
@dataclass(frozen=True)
class TemplateIssue:
    location: str
    message: str
    error: bool = True
    raw: str = ""
    excerpt: str = ""
    suggestion: str = ""
    order: int = 0
    start: int | None = None
    end: int | None = None
    category: str = "syntax"


@dataclass(frozen=True)
class TagUse:
    raw: str
    body: str
    location: str
    excerpt: str
    order: int
    start: int | None = None
    end: int | None = None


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
    uses: tuple[TagUse, ...] = ()
    structural_issues: tuple[TemplateIssue, ...] = ()
    expressions: tuple[tuple[TagUse, Expression], ...] = ()
    ambiguous: frozenset[str] = frozenset()
    declarations: frozenset[str] = frozenset()
    value_issues: tuple[TemplateIssue, ...] = ()
    record_fields: tuple[tuple[str, tuple[str, ...]], ...] = ()
    source_issues: tuple[TemplateIssue, ...] = ()

    @property
    def errors(self):
        return tuple(issue for issue in self.issues if issue.error)

    @property
    def scoped_fields(self):
        if not self.record_fields:
            return self.fields
        return (*self.fields, *(f"{record}.{field}" for record, fields in self.record_fields for field in fields))

    @property
    def profile_fields(self):
        if not self.record_fields:
            return self.fields
        return tuple(dict.fromkeys((*self.fields, *(field for _, fields in self.record_fields for field in fields))))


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


def _inspect_group(text, location, excerpt, issues, uses=None):
    matches = []
    offset = excerpt.find(text) if uses is not None else -1
    if offset >= 0 and excerpt.find(text, offset + 1) >= 0:
        offset = -1
    for start, end, raw, body, message, suggestion in scan_document_tags(text):
        order = len(issues) + (len(uses) if uses is not None else 0)
        positioned = offset >= 0 and text[start:end] == raw
        first, last = (offset + start, offset + end) if positioned else (None, None)
        if not message and uses is None:
            message = "Có thẻ trong vùng Word chưa hỗ trợ điền dữ liệu."
            suggestion = f"Chuyển {raw} sang đoạn văn, bảng hoặc đầu/chân trang."
        if message:
            issues.append(TemplateIssue(location, message, raw=raw, excerpt=excerpt, suggestion=suggestion,
                                        order=order, start=first, end=last,
                                        category="unsupported" if uses is None else "syntax"))
        else:
            uses.append(TagUse(raw, body, location, excerpt, order, first, last))
            matches.append((start, end, body))
    return matches


def bind_report(report, declared):
    relevant = report.ambiguous.intersection(declared)
    if relevant == report.declarations:
        return report
    return _bind(report, relevant)


def _bind(report, declared):
    fields, date_fields, expressions = {}, {}, []
    record_fields = {}
    ambiguous = set(report.ambiguous)
    issues = list(report.structural_issues)
    parsed = {}

    def add_field(name, uses_date=False):
        record, field = split_record(name)
        if record:
            record_fields.setdefault(record, {}).setdefault(field, None)
            ambiguous.add(name)
        else:
            fields.setdefault(field, None)
            if uses_date:
                date_fields.setdefault(field, None)

    for use in report.uses:
        if use.body not in parsed:
            try:
                parsed[use.body] = parse_expression(use.body, declared)
            except PlaceholderError as exc:
                parsed[use.body] = str(exc), exc.suggestion, exc.category
        expression = parsed[use.body]
        if not isinstance(expression, Expression):
            message, suggestion, category = expression
            issues.append(TemplateIssue(use.location, message, raw=use.raw, excerpt=use.excerpt,
                                        suggestion=suggestion, order=use.order, start=use.start, end=use.end,
                                        category=category))
            continue
        expressions.append((use, expression))
        if not expression.system:
            add_field(expression.source, expression.uses_date)
        for reference in expression.references:
            add_field(reference, True)
    if record_fields:
        personal = {"ho va ten", "ho ten", "ngay sinh", "cccd", "cmnd", "so cccd", "ngay cap cccd",
                    "noi cap cccd", "so dinh danh ca nhan", "thuong tru", "noi thuong tru", "nghe nghiep"}
        for field in fields:
            if fold(field) in personal:
                issues.append(TemplateIssue(field, "Trường nhân thân dùng dữ liệu đang nhập trên màn hình chính.",
                                            error=False, order=len(report.uses) + len(issues)))
    return replace(report, fields=tuple(fields), date_fields=tuple(date_fields), issues=tuple(sorted(issues, key=lambda issue: issue.order)),
                   expressions=tuple(expressions), declarations=declared, ambiguous=frozenset(ambiguous),
                   record_fields=tuple((record, tuple(record_fields[record]))
                                       for record in sorted(record_fields, key=lambda key: (len(key), key))))


def _has_delimiter_char(node):
    return has_document_tag_char(node.text or "")


def _inspect_unsupported(root, label, covered, locations, issues):
    uncovered = {
        paragraph for node in root.iter(*_TEXT_TAGS)
        if node not in covered and _has_delimiter_char(node)
        if (paragraph := next(node.iterancestors(*_PARAGRAPHS), None)) is not None
    }
    if not uncovered:
        return
    for number, paragraph in enumerate(root.iter(*_PARAGRAPHS), 1):
        if paragraph not in uncovered:
            continue
        nodes = [node for node in paragraph.iter(*_TEXT_TAGS)
                 if next(node.iterancestors(*_PARAGRAPHS), None) is paragraph]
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
                    _inspect_group("".join(parts), location, excerpt, issues)
                    parts.clear()
            else:
                parts.append(node.text or "")
        if parts:
            _inspect_group("".join(parts), location, excerpt, issues)


def inspect_document(doc, *, plans=None, declared=()):
    issues, uses = [], []
    for label, container in iter_document_containers(doc):
        covered, locations = set(), {}
        for position, paragraph in iter_located_paragraphs(container):
            location = locations[paragraph._p] = f"{label}, {position}"
            if not any(map(_has_delimiter_char, paragraph._p.iter(*_TEXT_TAGS))):
                continue
            excerpt = paragraph.text
            for nodes in text_groups(paragraph):
                covered.update(nodes)
                matches = _inspect_group(group_text(nodes), location, excerpt, issues, uses)
                if matches and plans is not None:
                    plans.append((nodes, matches))
        _inspect_unsupported(container._element, label, covered, locations, issues)

    for part in doc.part.package.parts:
        label = _EXTRA_PARTS.get(PurePosixPath(str(part.partname)).name)
        if label:
            root = etree.fromstring(part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True))
            _inspect_unsupported(root, label, set(), {}, issues)

    if not uses and not issues:
        issues.append(TemplateIssue("Tệp Word", "Mẫu chưa có thẻ điền. Tệp xuất giữ nội dung mẫu.", error=False))
    ambiguous = frozenset(name for body in {use.body for use in uses}
                          for name in potential_declarations(source_text(body)))
    report = TemplateReport(uses=tuple(uses), structural_issues=tuple(issues), ambiguous=ambiguous)
    return bind_report(_bind(report, ambiguous.intersection(declared)), declared)


def expression_issue(use, expression, resolver):
    if resolver.registry is not None:
        fields = expression.references if expression.system else (expression.source, *expression.references)
        for field in fields:
            if entry := resolver.registry.resolve(field):
                if message := entry.validate(resolver.get(field)):
                    return TemplateIssue(field, f"{use.location}: {message}", category="data",
                                         raw=use.raw, excerpt=use.excerpt)
    try:
        resolver.evaluate(expression)
    except ValueError as exc:
        field = exc.field if isinstance(exc, FieldValueError) else expression.source
        return TemplateIssue(field, f"{use.location}: {exc}", raw=use.raw, excerpt=use.excerpt, category="data")
    return None


def _invalid_values(report, resolver, fields=None):
    invalid = {}
    seen = set()
    for use, expression in report.expressions:
        if expression in seen:
            continue
        seen.add(expression)
        if report.record_fields and any(record not in resolver.records for field in (expression.source, *expression.references)
                                        if (record := split_record(field)[0])):
            continue
        if fields is not None and not fields.intersection((expression.source, *expression.references)):
            continue
        if issue := expression_issue(use, expression, resolver):
            invalid.setdefault(issue.location, issue)
    return invalid


def required_issue(field, rule, fields, values):
    if field not in fields:
        return TemplateIssue(field, "Thẻ không còn trong mẫu. Hãy sửa cấu hình trường bắt buộc.", category="required")
    if message := check_rule(rule, values.get(field)):
        return TemplateIssue(field, message, category="required")
    return None


def check_required_fields(report, values, required, *, invalid=None, resolver=None):
    if not report.readable or not required:
        return ()
    if invalid is None:
        resolver = resolver or VariableResolver(values, declared=report.declarations.union(
            field for field in required if not split_record(field)[0]))
        report = bind_report(report, resolver.declared)
        invalid = _invalid_values(report, resolver, frozenset(required))
    rules = required if isinstance(required, Mapping) else dict.fromkeys(required, REQUIRED)
    get = resolver.get if resolver is not None else values.get
    fields = frozenset(report.scoped_fields)
    if resolver is not None and resolver.registry is not None:
        rules = resolver.registry.required_names(rules, fields)
    issues = []
    for field, rule in rules.items():
        record, _ = split_record(field)
        if record and record not in (resolver.records if resolver else {}) and field in fields:
            continue
        if field not in fields:
            issue = required_issue(field, rule, fields, values)
        elif message := check_rule(rule, get(field)):
            if record:
                message = f"{RULES[rule.kind].label} — {message}"
            issue = TemplateIssue(field, message, category="required")
        else:
            issue = invalid.get(field)
        if issue:
            issues.append(issue)
    return tuple(issues)


def registry_report(report, registry):
    if registry is None or not registry.loaded or not report.checked or not report.readable:
        return report
    issues = []
    seen = set()
    for use, expression in report.expressions:
        fields = expression.references if expression.system else (expression.source, *expression.references)
        definition = registry.resolve(expression.source) if not expression.system else None
        if (definition is not None and definition.effective_type == "identifier"
                and any(FORMATTERS[call.name].value_type == "number" for call in expression.formatters)):
            issues.append(TemplateIssue(use.location, "Trường mã định danh phải được giữ dưới dạng văn bản.",
                                        raw=use.raw, excerpt=use.excerpt, category="registry",
                                        order=use.order, start=use.start, end=use.end))
        for field in fields:
            entry = registry.resolve(field)
            if field not in seen and (entry is None or entry.status != "active"):
                seen.add(field)
                issues.append(TemplateIssue(use.location,
                    f"Trường “{field}” " + ("chưa khai báo trong danh mục." if entry is None else "đã ngừng sử dụng."),
                    error=False, raw=use.raw, excerpt=use.excerpt,
                    category="registry", order=use.order, start=use.start, end=use.end))
    return replace(report, issues=(*[issue for issue in report.issues if issue.category != "registry"], *issues))


def check_values(report, values, required=(), *, resolver=None, allow_shared=False, preview_sources=False,
                 form_check=None):
    resolver = resolver or VariableResolver(values, declared=report.declarations.union(
        field for field in required if not split_record(field)[0]))
    report = bind_report(report, resolver.declared)
    report = registry_report(report, resolver.registry)
    needed = {expression.source for _, expression in report.expressions
              if not expression.system and not expression.has_fallback}
    invalid = _invalid_values(report, resolver)
    # Một ngày tham chiếu chỉ cần nhập khi bộ định dạng thực sự dùng đến nó.
    needed.update(invalid)
    missing = tuple(field for field in report.fields if field in needed and is_blank(resolver.get(field)))
    if report.record_fields:
        missing += tuple(f"{record}.{field}" for record, fields in report.record_fields
                         if (source := resolver.records.get(record)) is not None for field in fields
                         if f"{record}.{field}" in needed and is_blank(resolver.get(f"{record}.{field}")))
    value_issues = tuple(invalid.values())
    required_issues = check_required_fields(report, values, required, invalid=invalid, resolver=resolver)
    if form_check is not None:
        form_issues = []
        for field in report.scoped_fields:
            slot, _ = split_record(field)
            if slot and slot not in resolver.records:
                continue
            for message in form_check(field, resolver.get(field)):
                if not any(issue.location == field and issue.message == message for issue in required_issues):
                    form_issues.append(TemplateIssue(field, message, category="form"))
        required_issues += tuple(form_issues)
    source_issues = []
    seen = {}
    for record, _ in report.record_fields:
        source = resolver.records.get(record)
        if source is None:
            source_issues.append(TemplateIssue(record, "Chưa chọn hồ sơ.", error=not preview_sources, category="source"))
        elif source.profile_id in seen:
            source_issues.append(TemplateIssue(record, f"Cùng hồ sơ với {seen[source.profile_id]} — {source.label}.",
                                               error=not allow_shared, category="source"))
        else:
            seen[source.profile_id] = record

    def identify(issue):
        record, _ = split_record(issue.location)
        source = resolver.records.get(record)
        return replace(issue, message=f"{source.label} — {issue.message}") if source is not None else issue

    if report.record_fields:
        value_issues = tuple(map(identify, value_issues))
        required_issues = tuple(map(identify, required_issues))
    syntax = report.issues
    if report.value_issues or report.source_issues:
        previous = set((*report.value_issues, *report.source_issues))
        syntax = tuple(issue for issue in syntax if issue not in previous)
    return replace(report, issues=syntax + value_issues + tuple(source_issues), missing=missing,
                   value_issues=value_issues, required_issues=required_issues, source_issues=tuple(source_issues))
