"""Phân tích, xác nhận và lưu biểu mẫu Word từ một bản chụp cục bộ."""
import json
import os
import re
import tempfile
from collections import Counter, defaultdict
from contextlib import contextmanager, nullcontext, suppress
from dataclasses import dataclass
from difflib import get_close_matches
from datetime import datetime
from hashlib import sha256
from itertools import groupby
from pathlib import Path
from unicodedata import category, normalize
from zipfile import ZipFile, BadZipFile
from io import BytesIO

from src.services.date_expression import read_date
from src.services.placeholder_service import (
    SYSTEM_FIELDS, canonical_formatters, make_tag, parse_expression, scan_tags, split_record, tag_body,
)
from src.services.template_studio_document import (
    Span, check_source, locate_document, open_snapshot, overlaps, rewrite_package,
)
from src.services.template_validation_service import TemplateReport, bind_report, inspect_document
from src.services.word_input_service import WordInput, inspect_input, prepare_document, source_revision
from src.utils.date_utils import is_date_field
from src.utils.file_utils import MAX_OFFICE_BYTES, read_office_bytes, validate_office_archive, write_lock
from src.utils.text_utils import fold


_BULLET = re.compile(r"^\s*(?:[-+*•▪◦‣–—]\s+|\(?\d+[.)]\s*)")
_GROUP = re.compile(r"\[([^\[\]]+)\]")
_RECORD = re.compile(r"record([0-9]+)", re.I)
_BLANK = r"(?:[.·…_]{2,}(?:[ \t]+[.·…_]{2,})*|\t+| {2,})"
_FILL = re.compile(rf"(?P<lead>[ \t]*?)(?P<blank>{_BLANK})[ \t]*")
_DATE_FILL = r"[.·…_]{2,}"
_DATE = re.compile(
    rf"(?i)(?<!\w)(?P<label>sinh)\s+(?P<date>ngày\s+(?P<day>{_DATE_FILL})\s+"
    rf"tháng\s+(?P<month>{_DATE_FILL})\s+năm\s+(?P<year>{_DATE_FILL}))(?!\w)"
)
_NON_TEXT = re.compile(r"[\x00-\x1f\ud800-\udfff\ufffe\uffff]")
_CONTEXT_LABELS = {"ngày cấp", "nơi cấp"}
_PERSON_ROLE = re.compile(r"^\s*(?:ông|bà)\s*:\s*([^;\r\n–—]{2,70}?)\s+[-–—]\s+([^;:\r\n]{2,80})(?:;|$)", re.I)
_PERSON_BIRTH = re.compile(r"^\s*(?:ông|bà)\s*:\s*([^;:\r\n()]{2,70}?)\s*\(\s*sinh\b", re.I)
_BIRTH_YEAR = re.compile(r"\bsinh\s+năm[\s:;]+([0-9]{4}|[._…]{2,})(?!\w)", re.I)
_DATE_PARTS = re.compile(
    r"\bngày\s+(?P<day>[.·…_]{2,}|[0-9]{1,2})\s+"
    r"tháng\s+(?P<month>[.·…_]{2,}|[0-9]{1,2})\s+năm\s+(?P<year>[.·…_]{2,}|[0-9]{4})(?!\w)",
    re.I,
)
_VALUE_BOUNDARY = re.compile(r"[;()\t]|\s+[–—-]\s+|[.!?](?=\s+\S)")
DEFAULT_ALIASES = (
    ("Họ tên", "Họ và tên", True),
    ("Số căn cước", "CCCD", True),
    ("Số CCCD", "CCCD", True),
    ("Sinh ngày", "Ngày sinh", True),
    ("Ngày tháng năm sinh", "Ngày sinh", True),
    ("Cán bộ lập biên bản", "Cán bộ", True),
    ("Nơi ở hiện nay", "Nơi ở hiện tại", True),
)


def key(value):
    return " ".join(normalize("NFC", value).split()).casefold()


def record_name(value):
    if not value or key(value) == "thông tin chung":
        return ""
    match = _RECORD.fullmatch(value.strip())
    digits = match[1].lstrip("0") if match else ""
    if not digits:
        raise ValueError("Nguồn dữ liệu phải là Thông tin chung hoặc record1, record2, …")
    return f"record{digits}"


def field_list_groups(lines):
    """Liệt kê nguồn của các dòng tiêu đề, kể cả nhóm đang trống."""
    for number, line in enumerate(lines.splitlines()):
        if heading := _GROUP.fullmatch(_BULLET.sub("", line.strip()).strip()):
            try:
                yield number, record_name(heading[1])
            except ValueError:
                yield number, None


@dataclass(frozen=True)
class Field:
    name: str
    record: str = ""
    formatter: str = ""

    @property
    def identity(self):
        return self.record, key(self.name)

    @property
    def source(self):
        return f"{self.record}.{self.name}" if self.record else self.name

    def placeholder(self, declared=()):
        body = self.source + (f" | {self.formatter}" if self.formatter else "")
        if any(char in self.name for char in "{}|") or _NON_TEXT.search(body):
            raise ValueError("Tên trường hoặc formatter chứa ký tự Word không hỗ trợ.")
        expression = parse_expression(body, declared)
        raw = make_tag(body)
        tags = tuple(scan_tags(raw))
        if expression.source != self.source or expression.offset is not None:
            raise ValueError("Dùng tên trường hoặc nguồn hệ thống như day, month, year. "
                             "Đặt formatter sau dấu |, ví dụ Ngày sinh | year.")
        if len(tags) != 1 or tags[0][:2] != (0, len(raw)) or tags[0][4]:
            raise ValueError("Placeholder có cấu trúc không hợp lệ.")
        return raw


def parse_fields(lines, catalog=(), declared=()):
    known = defaultdict(set)
    for name in catalog:
        known[key(name)].add(name)
    fields, seen, issues = [], set(), []
    group = ""
    for number, line in enumerate(lines.splitlines(), 1):
        line = _BULLET.sub("", line.strip()).strip()
        if not line:
            continue
        try:
            if heading := _GROUP.fullmatch(line):
                group = record_name(heading[1])
                continue
        except ValueError as exc:
            group = None
            issues.append(f"Dòng {number} · {exc}")
            continue
        if group is None:
            issues.append(f"Dòng {number} · Sửa tên nhóm phía trên để xác định nguồn của trường.")
            continue
        atoms = [part.strip() for part in line.split(",")]
        entries = atoms if not group and all(part.casefold() in SYSTEM_FIELDS for part in atoms) else (line,)
        for entry in entries:
            try:
                entry = tag_body(entry) or entry
                name, _, formatter = entry.partition("|")
                name = " ".join(normalize("NFC", name).split())
                record, name = split_record(name, strict=True)
                if group and record and record != group:
                    raise ValueError("Tiền tố record khác nhóm đang khai báo.")
                alternatives = known[key(name)]
                if name not in alternatives and len(alternatives) == 1:
                    name = next(iter(alternatives))
                if not (record or group) and name.casefold() in SYSTEM_FIELDS:
                    name = name.casefold()
                field = Field(name, record or group, formatter.strip())
                field.placeholder(declared)
                if field.identity in seen:
                    raise ValueError(f"Trường {field.source} xuất hiện nhiều lần.")
                seen.add(field.identity)
                fields.append(field)
            except ValueError as exc:
                issues.append(f"Dòng {number} · {exc}")
    return tuple(fields), tuple(issues)


@dataclass(frozen=True)
class Candidate:
    spans: tuple[Span, ...]
    label: str
    confidence: int = 0
    mode: str = "blank"
    prefix: str = ""
    formatter_hint: str = ""


@dataclass(frozen=True)
class Edit:
    span: Span
    value: str
    existing: bool = False


@dataclass(frozen=True)
class Snapshot:
    source: Path
    payload: bytes
    digest: str
    locations: tuple
    warnings: tuple[str, ...]
    report: TemplateReport
    revision: tuple[int, int, int]
    conversion: str


@dataclass(frozen=True)
class Occurrence:
    span: Span
    raw: str
    message: str
    suggestion: str
    editable: bool


def occurrence_placeholder(field, declared):
    """Cho phép sửa cả biểu thức ngày hiện có bằng bộ phân tích dùng khi xuất Word."""
    body = field.source + (f" | {field.formatter}" if field.formatter else "")
    if any(char in field.name for char in "{}|") or _NON_TEXT.search(body):
        raise ValueError("Tên trường hoặc formatter chứa ký tự Word không hỗ trợ.")
    parse_expression(body, declared)
    raw = make_tag(body)
    if not _single_tag(raw):
        raise ValueError("Placeholder có cấu trúc không hợp lệ.")
    return raw


def _single_tag(value):
    tags = tuple(scan_tags(value))
    return len(tags) == 1 and tags[0][:2] == (0, len(value)) and not tags[0][4]


def existing_occurrences(snapshot, declared):
    report = bind_report(snapshot.report, declared)
    issues = {(issue.location, issue.start, issue.end): issue for issue in report.issues
              if issue.start is not None and issue.category in {"syntax", "formatter"}}
    occurrences = {}
    for index, location in enumerate(snapshot.locations):
        for start, end, raw, body, error, proposal in location.tags:
            issue = issues.get((location.label, start, end))
            if issue:
                error, proposal = issue.message, issue.suggestion
            if not error:
                try:
                    parse_expression(body, declared)
                except ValueError as exc:
                    error, proposal = str(exc), getattr(exc, "suggestion", "")
                else:
                    name = body.split("|", 1)[0].strip()
                    if "|" not in body and name.casefold().endswith(" viết hoa") and name not in declared:
                        name = name[:-len(" viết hoa")].rstrip()
                        proposal = make_tag(name + " | upper")
                    elif "|" in body:
                        proposal = make_tag(" | ".join((name, *canonical_formatters(body))))
                    if proposal == raw:
                        proposal = ""
            span = Span(index, start, end)
            try:
                location.check(start, end, existing=True)
            except ValueError as exc:
                occurrences[span] = Occurrence(span, raw, str(exc), "", False)
            else:
                occurrences[span] = Occurrence(span, raw, error, proposal, True)
    return occurrences


def analyze(path, cached=None, allow_macros=False, *, task=None):
    original = path if isinstance(path, WordInput) else inspect_input(path, task=task)
    if source_revision(original.source) != original.revision:
        raise ValueError("Tệp gốc đã thay đổi trong lúc đọc. Hãy mở lại tệp.")
    if (cached is not None and cached.source == original.source
            and cached.digest == original.digest and cached.revision == original.revision):
        return cached
    payload, document, conversion = prepare_document(original, allow_macros=allow_macros, task=task)
    if task:
        task.checkpoint()
        task.report(1, 2, f"{conversion + ' ' if conversion else ''}Đang phân tích tài liệu…")
    locations, _, warnings = locate_document(document, task)
    report = inspect_document(document)
    if task:
        task.checkpoint()
    if source_revision(original.source) != original.revision:
        raise ValueError("Tệp gốc đã thay đổi trong lúc phân tích. Hãy mở lại tệp.")
    return Snapshot(original.source, payload, original.digest, locations, tuple(warnings), report,
                    original.revision, conversion)


def _normalized_offsets(value):
    # Ghép dấu tổ hợp với ký tự gốc và giữ chỉ số trong XML.
    pieces = list(re.finditer(r"\s+|.[\u0300-\u036f]*", value))
    chars, offsets = [], []
    for match in pieces:
        part = " " if match[0].isspace() else normalize("NFC", match[0]).casefold()
        chars.append(part)
        offsets.extend([match.start()] * len(part))
    return "".join(chars), (*offsets, len(value))


def _word_text(value):
    return " ".join((value.lower() if value.isascii() else fold(value).casefold()).split())


def _word_boundaries(value, folded, task=None):
    if value.isascii() and len(value) == len(folded):
        return range(len(value) + 1)
    # Chỉ các ranh giới trọn vẹn của ký tự gốc mới có tọa độ Word.
    offsets = [None]
    widths = {}
    index = 0
    next_checkpoint = 4096
    space = False
    while index < len(value):
        if task and index >= next_checkpoint:
            task.checkpoint()
            next_checkpoint = index + 4096
        if value[index].isspace():
            space = True
            index += 1
            continue
        end = index + 1
        while end < len(value) and category(value[end]).startswith("M"):
            end += 1
        unit = value[index:end]
        width = widths.get(unit)
        if width is None:
            width = widths[unit] = len(fold(unit).casefold())
        if width:
            if len(offsets) == 1:
                offsets[0] = index
            elif space:
                offsets.append(index)
            offsets.extend([None] * (width - 1))
            offsets.append(end)
            space = False
        index = end
    if len(offsets) != len(folded) + 1:
        raise ValueError("Không đối chiếu được vị trí Unicode với tài liệu Word.")
    return offsets


class WordSearchIndex:
    """Tái sử dụng văn bản tìm kiếm và ranh giới cho một bản chụp Word."""

    def __init__(self, snapshot):
        self.snapshot = snapshot
        self._folded = {}
        self._boundaries = {}

    def search(self, query, *, task=None):
        needle = _word_text(query)
        if not needle:
            return ()
        hits = []
        for index, location in enumerate(self.snapshot.locations):
            if task and index % 100 == 0:
                task.checkpoint()
            folded = self._folded.get(index)
            if folded is None:
                folded = self._folded[index] = _word_text(location.text)
            start = folded.find(needle)
            if start < 0:
                continue
            offsets = self._boundaries.get(index)
            if offsets is None:
                offsets = self._boundaries[index] = _word_boundaries(location.text, folded, task)
            next_checkpoint = 4096
            while start >= 0:
                if task and start >= next_checkpoint:
                    task.checkpoint()
                    next_checkpoint = start + 4096
                end = start + len(needle)
                left, right = offsets[start], offsets[end]
                if left is not None and right is not None:
                    hits.append(Span(index, left, right))
                start = folded.find(needle, start + 1)
        return tuple(hits)


def search_word(snapshot, query, *, task=None):
    return WordSearchIndex(snapshot).search(query, task=task)


def word_hit_conflicts(snapshot, hits, occupied=()):
    """Kiểm tra tọa độ gốc, cấu trúc Word và các ánh xạ đã xác nhận."""
    conflicts = {}
    edits = iter(sorted(occupied))
    current = next(edits, None)
    for span in hits:
        while current is not None and (current.paragraph < span.paragraph or (
            current.paragraph == span.paragraph and current.start < span.start and current.end <= span.start
        )):
            current = next(edits, None)
        try:
            if not 0 <= span.paragraph < len(snapshot.locations) or span.start >= span.end:
                raise ValueError("Vị trí tìm kiếm không còn hợp lệ.")
            snapshot.locations[span.paragraph].check(span.start, span.end)
            if current is not None and overlaps(current, span):
                raise ValueError("Vị trí chồng lên ánh xạ đã xác nhận.")
        except ValueError as exc:
            conflicts[span] = str(exc)
    return conflicts


def partition_word_hits(hits, conflicts, source_range=None):
    valid, excluded = [], {}
    for span in hits:
        if span in conflicts:
            excluded[span] = conflicts[span]
        elif source_range and not source_range[0] <= span.paragraph <= source_range[1]:
            excluded[span] = "Vị trí nằm ngoài phạm vi của nguồn dữ liệu."
        elif valid and overlaps(valid[-1], span):
            excluded[span] = "Vị trí chồng lên một kết quả được chọn trước đó."
        else:
            valid.append(span)
    return tuple(valid), excluded


def mapping_value_warning(snapshot, spans, field):
    name = fold(field.name)
    is_id = name in {"cccd", "so cccd", "so can cuoc", "so dinh danh ca nhan"}
    is_date = is_date_field(field.name)
    if not (is_id or is_date):
        return ""
    for span in spans:
        value = snapshot.locations[span.paragraph].text[span.start:span.end].strip()
        if not value.strip(".·…_ \t"):
            continue
        if is_id:
            if not re.fullmatch(r"[0-9]{12}", "".join(value.split())):
                return "Có vùng văn bản khác dạng CCCD 12 chữ số."
        elif not _DATE_PARTS.fullmatch(value):
            try:
                read_date(value)
            except ValueError:
                return "Có vùng văn bản khác dạng ngày."
    return ""


def _labels(value, names):
    normalized, offsets = _normalized_offsets(value)
    matches = []
    for label in names.finditer(normalized):
        if value[:offsets[label.start()]].strip():
            preceding = value[:offsets[label.start()]]
            # Nhãn sau một vùng điền, tab hoặc dấu phân cách giữa các trường.
            # Từ chối nhãn nằm giữa câu văn xuôi.
            if not re.search(r"(?:[.·…_]{2,}|\t| {2,}|[;(]|\}\})[ \t]*$", preceding):
                continue
        matches.append((label["name"], offsets[label.start()], offsets[label.end()], bool(label["colon"])))
    return matches


def _safe_candidate(locations, candidate):
    try:
        for span in candidate.spans:
            locations[span.paragraph].check(span.start, span.end, existing=candidate.mode == "existing")
    except ValueError:
        return False
    return True


def find_candidates(snapshot, fields, aliases=DEFAULT_ALIASES, ranges=None, *, task=None):
    ranges = ranges or {}
    by_name = defaultdict(list)
    for field in fields:
        by_name[key(field.name)].append(field)
    targets = {name: {name: 3} for name in by_name}
    for label, target, enabled in aliases:
        label, target = key(label), key(target)
        if enabled and label and target in by_name:
            targets.setdefault(label, {}).setdefault(target, 2)
    if not targets:
        return {}
    pattern = "|".join(map(re.escape, sorted(targets, key=len, reverse=True)))
    names = re.compile(rf"(?<!\w)(?P<name>{pattern})(?!\w)(?: *(?P<colon>:))?")
    # Cụm đứng trước dấu hai chấm chỉ được đề xuất khi có vùng trống rõ ràng.
    nearby = re.compile(r"^\s*([^:;.!?{}\t]{2,70}):")
    result = {field: [] for field in fields}
    seen = {field: set() for field in fields}
    locations = snapshot.locations

    def add(index, offset, label, candidate, destinations):
        location = locations[index]
        heading = location.heading_at(offset)
        spans = tuple(Span(index, span.start + offset, span.end + offset) if span.paragraph == index else span
                      for span in candidate.spans)
        for name, confidence in destinations.items():
            for field in by_name[name]:
                interval = ranges.get(field.record)
                if interval and not interval[0] <= index <= interval[1]:
                    continue
                if field.record and heading and not interval and heading != field.record:
                    continue
                if (not field.record and heading.startswith("record") and not interval
                        and any(other.record for other in by_name[name])):
                    continue
                uncertain = (len(destinations) > 1 or (not interval and not heading
                             and any(other.record for other in by_name[name]))
                             or key(label) in _CONTEXT_LABELS)
                value = Candidate(spans, label, 1 if uncertain else min(confidence, candidate.confidence or 3),
                                  candidate.mode, candidate.prefix, candidate.formatter_hint)
                if value not in seen[field] and _safe_candidate(locations, value):
                    seen[field].add(value)
                    result[field].append(value)

    for index, location in enumerate(locations):
        if task and index % 100 == 0:
            task.report(index, len(locations), "Đang đối chiếu nhãn và vùng điền…")
            task.checkpoint()
        if not location.editable:
            continue
        for line in re.finditer(r"[^\n]+", location.text):
            value, offset = line[0], line.start()
            in_record = location.heading_at(offset).startswith("record")
            labels = _labels(value, names)
            if role := _PERSON_ROLE.match(value):
                destinations = targets.get(key(role[2]), {})
                add(index, offset, role[2], Candidate((Span(index, *role.span(1)),), "", 1, "filled"), destinations)
            if key("Họ và tên") in by_name and (person := _PERSON_BIRTH.match(value)):
                add(index, offset, "Họ và tên · sau Ông/Bà", Candidate((Span(index, *person.span(1)),), "", 1, "filled"),
                    {key("Họ và tên"): 1})
            if key("Ngày sinh") in by_name:
                for birth in _BIRTH_YEAR.finditer(value):
                    add(index, offset, "Sinh năm", Candidate((Span(index, *birth.span(1)),), "", 1, "filled",
                                                       formatter_hint="year"), {key("Ngày sinh"): 1})
            if SYSTEM_FIELDS.intersection(by_name):
                for date in _DATE_PARTS.finditer(value):
                    for component, label in (("day", "Ngày"), ("month", "Tháng"), ("year", "Năm")):
                        if component in by_name:
                            add(index, offset, label, Candidate((Span(index, *date.span(component)),), "", 1, "filled"),
                                {component: 1})
            for match in _DATE.finditer(value):
                if key("Ngày sinh") in by_name and not value[:match.start()].strip() and not value[match.end():].strip(" \t.;"):
                    long = Span(index, *match.span("date"))
                    parts = tuple(Span(index, *match.span(part)) for part in ("day", "month", "year"))
                    add(index, offset, "Sinh ngày · cụm ngày tháng", Candidate((long, *parts), "", mode="date"),
                        {key("Ngày sinh"): 2})
            for position, (label, start, end, colon) in enumerate(labels):
                limit = labels[position + 1][1] if position + 1 < len(labels) else len(value)
                rest = value[end:limit]
                before_separator, separator, _ = rest.partition(";")
                if separator and _FILL.fullmatch(before_separator):
                    rest = before_separator
                actual_label = value[start:end].rstrip(": ")
                if blank := _FILL.fullmatch(rest):
                    first, last = blank.span("blank")
                    confidence = 0
                    if position + 1 < len(labels) and not blank["blank"].strip():
                        # Giữ dấu phân cách với nhãn kế tiếp. Một tab đơn có thể
                        # chỉ là căn lề nên đề xuất chèn ngay trước nó.
                        last = min(first + 1, last - 1) if "\t" in blank["blank"] else last - 1
                        confidence = 1
                    span = Span(index, end + first, end + last)
                    prefix = " " if colon and not blank["lead"] else ""
                    add(index, offset, actual_label, Candidate((span,), "", confidence, prefix=prefix), targets[label])
                elif (location.adjacent is not None and value == location.text
                      and not value[:start].strip() and not rest.strip()):
                    other = location.adjacent
                    span = Span(other, 0, len(locations[other].text))
                    add(index, offset, actual_label, Candidate((span,), "", mode="cell"), targets[label])
                elif colon and not rest.strip() and limit == len(value):
                    span = Span(index, len(value), len(value))
                    add(index, offset, actual_label, Candidate((span,), "", prefix="" if value[-1:].isspace() else " "),
                        targets[label])
                elif colon and (in_record or value[:start].strip()):
                    boundary = _VALUE_BOUNDARY.search(rest)
                    contents = rest[:boundary.start() if boundary else len(rest)]
                    selected = contents.strip().rstrip(".")
                    if selected and not re.match(r"[.·…_]{2,}", selected) and len(selected) <= 180 and not any(
                        char in selected for char in "{}:"
                    ):
                        first = end + len(contents) - len(contents.lstrip())
                        span = Span(index, first, first + len(selected))
                        add(index, offset, actual_label, Candidate((span,), "", 1, "filled"), targets[label])
            if (match := nearby.match(value)) and key(match[1]) not in targets:
                if blank := _FILL.fullmatch(value[match.end():]):
                    start, end = blank.span("blank")
                    span = Span(index, match.end() + start, match.end() + end)
                    destinations = dict.fromkeys(get_close_matches(key(match[1]), by_name, n=3, cutoff=0.75), 1)
                    add(index, offset, match[1].strip(), Candidate((span,), "", prefix="" if blank["lead"] else " "), destinations)
    return {field: tuple(items) for field, items in result.items()}


def existing_fields(snapshot, declared):
    return {expression.source for _, expression in bind_report(snapshot.report, declared).expressions}


def create_edits(field, candidate, declared=(), *, split_date=False):
    if candidate.mode == "search":
        value = field.placeholder(declared)
        return tuple(Edit(span, value) for span in candidate.spans)
    if candidate.mode != "date":
        if candidate.formatter_hint and not field.formatter:
            field = Field(field.name, field.record, candidate.formatter_hint)
        if candidate.formatter_hint:
            expression = parse_expression(f"{field.source} | {field.formatter}", declared)
            if expression.formatters[0].name != candidate.formatter_hint:
                raise ValueError("Vị trí này chỉ chứa năm. Dùng formatter year hoặc chọn vùng ngày sinh đầy đủ.")
        return (Edit(candidate.spans[0], candidate.prefix + field.placeholder(declared),
                     candidate.mode == "existing"),)
    if split_date:
        return tuple(Edit(span, Field(field.name, field.record, formatter).placeholder(declared))
                     for span, formatter in zip(candidate.spans[1:], ("day", "month", "year")))
    if not field.formatter:
        field = Field(field.name, field.record, "longday")
    calls = parse_expression(field.source + " | " + field.formatter, declared).formatters
    if calls[0].name != "longday":
        raise ValueError("Dùng longday trước các formatter khác hoặc chọn Ngày / tháng / năm.")
    return (Edit(candidate.spans[0], field.placeholder(declared)),)


def _checked_edits(snapshot, edits):
    previous = None
    checked_values = set()
    ordered = sorted(edits, key=lambda item: item.span)
    for edit in ordered:
        span = edit.span
        if not 0 <= span.paragraph < len(snapshot.locations):
            raise ValueError("Không tìm thấy đoạn Word đã chọn.")
        snapshot.locations[span.paragraph].check(span.start, span.end, existing=edit.existing)
        if previous is not None and overlaps(previous, span):
            raise ValueError("Hai ánh xạ sử dụng cùng một vùng Word.")
        previous = span
        if edit.value in checked_values or (edit.existing and not edit.value):
            continue
        if not _single_tag(edit.value.strip()) or _NON_TEXT.search(edit.value):
            raise ValueError("Vị trí xác nhận phải chứa đúng một placeholder hợp lệ.")
        checked_values.add(edit.value)
    return ordered


def _render(snapshot, edits, declared, task):
    ordered = _checked_edits(snapshot, edits)
    if task:
        task.checkpoint()
        task.report(0, 3, "Đang ghi các vị trí đã xác nhận vào bản sao…")
    document = open_snapshot(snapshot.payload)
    locations, paragraphs, _ = locate_document(document, task)
    if locations != snapshot.locations:
        raise ValueError("Vị trí Word khác kết quả phân tích. Hãy mở lại tệp.")
    changed = {}
    for index, group in groupby(reversed(ordered), key=lambda edit: edit.span.paragraph):
        paragraph = paragraphs[index]
        for edit in group:
            if task:
                task.checkpoint()
            paragraph.replace(edit.span, edit.value)
        paragraph.flush_text(task)
        part = paragraph.paragraph.part
        changed[str(part.partname).lstrip("/")] = part
    payload = (rewrite_package(snapshot.payload, {name: part.blob for name, part in changed.items()}, task)
               if changed else snapshot.payload)
    if task:
        task.report(1, 3, "Đang kiểm tra cấu trúc và cú pháp biểu mẫu…")
    validate_office_archive(BytesIO(payload))
    with ZipFile(BytesIO(payload)) as archive:
        if archive.testzip() is not None:
            raise BadZipFile("Gói DOCX tạo ra bị hỏng.")
    report = inspect_document(open_snapshot(payload), declared=declared)
    created = Counter(edit.value.strip() for edit in edits if edit.value)
    expected = Counter(use.raw for use, _ in bind_report(snapshot.report, declared).expressions)
    for edit in edits:
        if edit.existing:
            span = edit.span
            expected[snapshot.locations[span.paragraph].text[span.start:span.end]] -= 1
    actual = Counter(use.raw for use, _ in report.expressions)
    expected.update(created)
    if actual != +expected:
        raise ValueError("Bộ xuất Word nhận được danh sách placeholder khác dự kiến. Hãy kiểm tra vị trí chèn.")
    return payload, report


def check_template(snapshot, edits, declared, *, task=None):
    return prepare_template(snapshot, edits, declared, task=task).report


def source_unchanged(snapshot, *, task=None):
    if task:
        task.checkpoint()
    try:
        check_source(snapshot.source, snapshot.digest)
    except (ValueError, OSError):
        return False
    return True


@dataclass(frozen=True)
class PreparedTemplate:
    snapshot: Snapshot
    edits: tuple
    declared: frozenset
    payload: bytes
    report: TemplateReport


def prepare_template(snapshot, edits, declared, *, task=None):
    edits, declared = tuple(edits), frozenset(declared)
    if not edits:
        return PreparedTemplate(snapshot, edits, declared, snapshot.payload, bind_report(snapshot.report, declared))
    payload, report = _render(snapshot, edits, declared, task)
    return PreparedTemplate(snapshot, edits, declared, payload, report)


def prepare_word_mapping(snapshot, edits, declared, *, task=None):
    prepared = prepare_template(snapshot, edits, declared, task=task)
    return prepared if source_unchanged(snapshot, task=task) else False


def save_template(snapshot, edits, declared, destination, *, task=None):
    return publish_template(snapshot, edits, declared, destination, task=task)


def publish_template(snapshot, edits, declared, destination, backup_dir=None, save_validation=None,
                     *, allow_stale_copy=False, prepared=None, original=None, backup_settings=None,
                     transaction=None, task=None):
    target = Path(destination).resolve()
    replace_current = backup_dir is not None
    original = (original or snapshot) if replace_current else None
    if target.suffix.lower() != ".docx" or (original and target != original.source) or (
        not replace_current and target == snapshot.source
    ):
        raise ValueError("Đường dẫn lưu DOCX không phù hợp.")
    if not replace_current and target.exists():
        raise ValueError("Tên DOCX đã tồn tại. Hãy chọn tên khác.")
    if not allow_stale_copy:
        check_source(snapshot.source, snapshot.digest)
    if (prepared is None or prepared.snapshot is not snapshot
            or prepared.edits != tuple(edits) or prepared.declared != frozenset(declared)):
        prepared = prepare_template(snapshot, edits, declared, task=task)
    payload, report = prepared.payload, prepared.report
    if report.errors:
        raise ValueError("Biểu mẫu còn lỗi. Hãy mở Kiểm tra biểu mẫu để xem chi tiết.")
    _commit_template(target, payload, original, backup_dir, backup_settings, save_validation,
                     source=None if allow_stale_copy else snapshot, transaction=transaction, task=task)
    return report


def list_template_versions(directory):
    return sorted(Path(directory).glob("*.zip"), reverse=True)


def recovery_snapshot(path, *, task=None):
    """Chụp tệp hỏng để đối chiếu và giữ lại trước khi khôi phục."""
    source = Path(path).resolve(strict=True)
    if task:
        task.checkpoint()
    payload = read_office_bytes(source, size_error="Tệp vượt giới hạn 128 MiB.")
    report = TemplateReport(readable=False)
    return Snapshot(source, payload, sha256(payload).hexdigest(), (), (), report, source_revision(source), "")


def _read_template_version(version, backup_dir):
    directory = Path(backup_dir).resolve()
    version = Path(version).resolve()
    if version.parent != directory or version.suffix != ".zip":
        raise ValueError("Bản sao lưu không thuộc biểu mẫu này.")
    with ZipFile(version) as archive:
        if (archive.getinfo("template.docx").file_size > MAX_OFFICE_BYTES
                or archive.getinfo("settings.json").file_size > 16 * 1024 * 1024):
            raise ValueError("Bản sao lưu biểu mẫu vượt giới hạn kích thước.")
        payload = archive.read("template.docx")
        settings = json.loads(archive.read("settings.json"))
    if not isinstance(settings, dict) or settings.keys() != {"required", "validation", "metadata"}:
        raise ValueError("Cấu hình bản sao lưu không hợp lệ.")
    required = settings["required"]
    if required is not None and (not isinstance(required, list) or not all(isinstance(field, str) for field in required)):
        raise ValueError("Cấu hình bản sao lưu không hợp lệ.")
    validate_office_archive(BytesIO(payload))
    return payload, settings


def preview_template_version(version, backup_dir, declared, *, task=None):
    payload, settings = _read_template_version(version, backup_dir)
    if task:
        task.checkpoint()
    report = inspect_document(open_snapshot(payload), declared=declared)
    return sha256(payload).hexdigest(), settings, report


def restore_template(original, version, backup_dir, backup_settings, save_settings, *, make_transaction=None,
                     expected_version=None, task=None):
    payload, settings = _read_template_version(version, backup_dir)
    if expected_version is not None and (sha256(payload).hexdigest(), settings) != expected_version:
        raise ValueError("Bản sao lưu đã thay đổi sau khi xem trước. Hãy chọn lại phiên bản.")
    open_snapshot(payload)
    _commit_template(original.source, payload, original, Path(backup_dir).resolve(), backup_settings,
                     (lambda: save_settings(settings)) if save_settings else None,
                     transaction=make_transaction(settings) if make_transaction else None, task=task)
    return True


def export_trial(prepared, values, save_path, validation, *, registry=None, task=None):
    from src.services.data_validation import REQUIRED, configured_rule
    from src.services.multi_record_service import RecordSource
    from src.services.placeholder_service import VariableResolver
    from src.services.template_validation_service import check_values
    from src.services.word_service import fill_document
    from src.utils.file_utils import staged_file

    report = prepared.report
    records = {record: RecordSource.snapshot({
        "name": record, "profile_id": record,
        "values": {field: values.get(f"{record}.{field}", "") for field in fields},
    })
               for record, fields in report.record_fields}
    resolver = VariableResolver({key: value for key, value in values.items() if not split_record(key)[0]},
                                declared=prepared.declared, records=records, registry=registry)
    required, fields, _ = validation
    rules = {field: configured_rule(split_record(field)[1], fields[field]["kind"], fields[field]["parameters"])
             if field in fields else REQUIRED for field in required}
    document = open_snapshot(prepared.payload)
    plans = []
    report = inspect_document(document, plans=plans, declared=prepared.declared)
    report = check_values(report, values, rules, resolver=resolver)
    if errors := (*report.errors, *report.required_issues):
        raise ValueError("\n".join(f"{issue.location} · {issue.message}" for issue in errors))
    if task:
        task.checkpoint()
    with staged_file(save_path) as staging:
        fill_document(document, values, staging, plans=plans, report=report, resolver=resolver)
        if task:
            task.checkpoint()
    return True


@contextmanager
def _staging_file(folder, payload):
    with tempfile.NamedTemporaryFile(dir=folder, prefix=".word-support-", suffix=".tmp", delete=False) as file:
        path = Path(file.name)
        try:
            file.write(payload)
            file.flush()
            os.fsync(file.fileno())
        except BaseException:
            file.close()
            path.unlink(missing_ok=True)
            raise
    try:
        yield path
    finally:
        path.unlink(missing_ok=True)


def _commit_template(target, payload, original, backup_dir, backup_settings, save_settings, *,
                     source=None, transaction=None, task=None):
    if task:
        task.checkpoint()
        task.report(2, 3, "Đang lưu biểu mẫu đã kiểm tra…")
    target.parent.mkdir(parents=True, exist_ok=True)
    with (transaction.lock() if transaction else nullcontext(),
          write_lock(target, temporary=True),
          _staging_file(target.parent, payload) as staging):
        backup = None
        if original:
            if original.conversion:
                raise ValueError("Chỉ cập nhật trực tiếp biểu mẫu DOCX trong thư viện.")
            backup_dir = Path(backup_dir)
            backup_dir.mkdir(parents=True, exist_ok=True)
            check_source(target, original.digest)
            if backup_settings is None:
                with tempfile.NamedTemporaryFile(dir=backup_dir, prefix="template-", suffix=".docx", delete=False) as file:
                    backup = Path(file.name)
                    file.write(original.payload)
                    file.flush()
                    os.fsync(file.fileno())
            else:
                from time import time_ns
                from src.utils.file_utils import staged_file

                suffix = ".zip" if original.report.readable else ".damaged"
                backup = backup_dir / f"{datetime.now():%Y%m%d-%H%M%S}-{time_ns()}{suffix}"
                with staged_file(backup) as version:
                    with ZipFile(version, "w") as archive:
                        archive.writestr("template.docx", original.payload)
                        archive.writestr("settings.json", json.dumps(backup_settings, ensure_ascii=False))
                    with version.open("r+b") as stream:
                        os.fsync(stream.fileno())
        journaled = False
        try:
            if task:
                task.checkpoint()
            if transaction:
                transaction.begin(original, staging, backup, sha256(payload).hexdigest())
                journaled = True
            if source and source is not original:
                check_source(source.source, source.digest)
            if original:
                check_source(target, original.digest)
                if payload != original.payload:
                    staging.replace(target)
            elif os.name == "nt":
                staging.rename(target)
            else:
                os.link(staging, target)
        except Exception:
            if journaled:
                transaction.finish()
            if backup_settings is not None and backup:
                with suppress(OSError):
                    backup.unlink()
            raise
        if transaction or save_settings is not None:
            try:
                if transaction:
                    transaction.save()
                else:
                    save_settings()
            except Exception:
                try:
                    with target.open("rb") as current:
                        if current.read() != payload:
                            raise OSError("Tệp đã thay đổi trong khi lưu cấu hình.")
                    if original is None:
                        target.unlink()
                    elif payload != original.payload:
                        with _staging_file(target.parent, original.payload) as rollback:
                            rollback.replace(target)
                except OSError as exc:
                    raise ValueError(f"Không thể khôi phục tệp sau lỗi lưu cấu hình. Bản sao: {backup or target}") from exc
                if journaled:
                    transaction.finish()
                if backup_settings is not None and backup:
                    with suppress(OSError):
                        backup.unlink()
                raise
        if journaled:
            transaction.finish()
