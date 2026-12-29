"""Vị trí Word có thể sửa và ghi cục bộ trong gói DOCX."""
import logging
import re
from bisect import bisect_left, bisect_right
from dataclasses import dataclass, field, replace
from io import BytesIO
from operator import itemgetter
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from src.services.placeholder_legacy import scan_document_tags
from src.services.word_service import iter_document_containers, iter_located_paragraphs
from src.utils.file_utils import file_digest
from src.utils.text_utils import fold

_TEXT, _TAB, _RUN, _PARAGRAPH, _CELL = map(qn, ("w:t", "w:tab", "w:r", "w:p", "w:tc"))
_BREAKS = {qn("w:br"), qn("w:cr")}
_PARAGRAPH_MARKUP = {qn(f"w:{name}") for name in ("pPr", "proofErr", "bookmarkStart", "bookmarkEnd")}
_RUN_MARKUP = {qn(f"w:{name}") for name in ("rPr", "lastRenderedPageBreak")}
_BARRIERS = {qn(f"w:{name}") for name in ("bookmarkStart", "bookmarkEnd", "lastRenderedPageBreak")}
_PROTECTED = {qn(f"w:{name}") for name in (
    "sdt", "fldSimple", "fldChar", "instrText", "txbxContent", "drawing", "pict", "object",
    "ins", "del", "moveFrom", "moveTo", "hyperlink", "altChunk", "oMath",
)}
_RECORD_HEADING = re.compile(r"\[?record\s*([0-9]+)\]?(?:\s*[:–-].*)?", re.IGNORECASE)
_PERSON_HEADING = re.compile(r"nguoi\s+thu\s+(nhat|hai|ba|tu|[1-9][0-9]*)\s*[:.]?")
_ORDINALS = {"nhat": "1", "hai": "2", "ba": "3", "tu": "4"}
_FIELD_CHAR, _FIELD_TYPE = qn("w:fldChar"), qn("w:fldCharType")
_LOG = logging.getLogger(__name__)
_TAG_END = itemgetter(1)


def _source_heading(text):
    if match := _RECORD_HEADING.fullmatch(text):
        digits = match[1].lstrip("0")
        return f"record{digits}" if digits else ""
    normalized = " ".join(fold(text).split())
    if match := _PERSON_HEADING.fullmatch(normalized):
        return "record" + _ORDINALS.get(match[1], match[1])
    if normalized.strip("[]:") == "thong tin chung":
        return "shared"
    return None


@dataclass(frozen=True, order=True)
class Span:
    paragraph: int
    start: int
    end: int


def overlaps(left, right):
    if left.paragraph != right.paragraph:
        return False
    if left.start == right.start:
        return True
    first, second = sorted((left, right))
    return first.end > second.start


@dataclass(frozen=True)
class ParagraphLocation:
    label: str
    text: str
    editable: bool
    barriers: frozenset[int]
    tags: tuple
    adjacent: int | None = None
    heading: str = ""
    style_id: str = ""
    heading_changes: tuple[tuple[int, str], ...] = ()
    unsupported: str = ""

    def heading_at(self, offset):
        index = bisect_right(self.heading_changes, offset, key=lambda change: change[0])
        return self.heading_changes[index - 1][1] if index else self.heading

    def check(self, start, end, *, existing=False):
        if not 0 <= start <= end <= len(self.text):
            raise ValueError("Vùng chọn không còn khớp với vị trí trong DOCX. Hãy chọn lại.")
        if not self.editable:
            _LOG.debug("Studio mapping blocked by Word XML: %s", self.unsupported)
            raise ValueError(f"Đoạn chứa cấu trúc Word chưa được hỗ trợ ({self.unsupported}). Hãy chỉnh trong Word.")
        if "\n" in self.text[start:end]:
            raise ValueError("Vùng chọn đi qua dấu ngắt dòng, trang hoặc cột trong Word. Hãy chọn từng phần.")
        if any(start < offset < end or start == end == offset for offset in self.barriers):
            raise ValueError("Vùng chọn đi qua bookmark hoặc dấu phân cách Word.")
        if self.tags:
            # scan_tags ghi các khoảng rời nhau theo thứ tự tài liệu.
            index = bisect_right(self.tags, start, key=_TAG_END)
            if index < len(self.tags):
                first, last, raw, *_ = self.tags[index]
                if first < end:
                    if existing and (start, end) == (first, last) and self.text[start:end] == raw:
                        return
                    raise ValueError(f"Vùng chọn chồng lên thẻ {raw}. Chọn cả thẻ để chuẩn hóa thẻ cũ.")
        if existing:
            raise ValueError("Chọn chính xác toàn bộ một placeholder.")
        if any(char in self.text[start:end] for char in "{}"):
            raise ValueError("Vùng chọn chứa dấu ngoặc của placeholder.")


@dataclass
class _WordParagraph:
    paragraph: object
    nodes: list = field(default_factory=list)
    parts: list[str] = field(default_factory=list)
    offsets: list[int] = field(default_factory=list)
    barriers: set[int] = field(default_factory=set)
    unsupported: str = ""
    size: int = 0
    text_edits: dict = field(default_factory=dict)

    def add(self, node, value):
        self.nodes.append(node)
        self.parts.append(value)
        self.offsets.append(self.size)
        self.size += len(value)

    def replace(self, span, value):
        start, end = span.start, span.end
        if not self.nodes:
            runs = self.paragraph.runs
            run = runs[-1] if runs else self.paragraph.add_run()
            node = OxmlElement("w:t")
            run._r.append(node)
            _set_text(node, value)
            return
        if start == end:
            index = max(0, bisect_right(self.offsets, start) - 1)
            node = self.nodes[index]
            if node.tag == _TAB or node.tag in _BREAKS:
                new = OxmlElement("w:t")
                if start == self.offsets[index]:
                    node.addprevious(new)
                else:
                    node.addnext(new)
                _set_text(new, value)
            else:
                offset = start - self.offsets[index]
                self.text_edits.setdefault(index, []).append((offset, offset, value))
            return
        first = bisect_right(self.offsets, start) - 1
        last = bisect_left(self.offsets, end) - 1
        for index in range(first, last + 1):
            node = self.nodes[index]
            offset = self.offsets[index]
            if node.tag == _TAB:
                if index == first:
                    replacement = OxmlElement("w:t")
                    node.addprevious(replacement)
                    _set_text(replacement, value)
                node.getparent().remove(node)
            else:
                left = start - offset if index == first else 0
                right = end - offset if index == last else len(self.parts[index])
                self.text_edits.setdefault(index, []).append((left, right, value if index == first else ""))

    def flush_text(self, task=None):
        for index, edits in self.text_edits.items():
            if task:
                task.checkpoint()
            original = self.parts[index]
            pieces, previous = [], 0
            # Các vùng đến theo thứ tự ngược và luôn dùng tọa độ của văn bản gốc.
            for start, end, value in reversed(edits):
                pieces.extend((original[previous:start], value))
                previous = end
            pieces.append(original[previous:])
            _set_text(self.nodes[index], "".join(pieces))
        self.text_edits.clear()


def _set_text(node, value):
    node.text = value
    if value != value.strip():
        node.set(qn("xml:space"), "preserve")


def _paragraph_nodes(paragraph):
    located = _WordParagraph(paragraph)
    for child in paragraph._p:
        if not isinstance(child.tag, str):
            continue
        if child.tag in _BARRIERS:
            located.barriers.add(located.size)
        if child.tag in _PARAGRAPH_MARKUP:
            continue
        if child.tag != _RUN:
            located.unsupported = child.tag.rsplit("}", 1)[-1]
            continue
        for node in child:
            if not isinstance(node.tag, str):
                continue
            if node.tag == _TEXT and node.text:
                located.add(node, node.text)
            elif node.tag == _TAB:
                located.add(node, "\t")
            elif node.tag in _BREAKS:
                # Mỗi dấu ngắt có một tọa độ hiển thị và giữ nguyên phần tử XML.
                located.add(node, "\n")
            elif node.tag == _TEXT or node.tag in _RUN_MARKUP:
                if node.tag in _BARRIERS:
                    located.barriers.add(located.size)
            else:
                located.unsupported = node.tag.rsplit("}", 1)[-1]
    return located


def check_source(path, digest):
    with Path(path).open("rb") as stream:
        if file_digest(stream) != digest:
            raise ValueError("Tệp gốc đã thay đổi. Hãy mở và phân tích lại trước khi lưu.")


def locate_document(doc, task=None):
    locations, paragraphs, cells, warnings = [], [], {}, set()
    for label, container in iter_document_containers(doc):
        if any(node.tag in _PROTECTED for node in container._element.iter()):
            warnings.add("Có hình ảnh, hộp chữ, liên kết hoặc cấu trúc Word đặc biệt. Các đoạn chứa chúng cần xử lý trong Word.")
        heading = ""
        # Word có thể mở field ở đoạn này và đóng ở một đoạn khác.
        field_depth = 0
        protected_paragraphs = set()
        for node in container._element.iter(_PARAGRAPH, _FIELD_CHAR):
            if node.tag == _PARAGRAPH:
                if field_depth:
                    protected_paragraphs.add(node)
            elif node.get(_FIELD_TYPE) == "begin":
                field_depth += 1
            elif node.get(_FIELD_TYPE) == "end":
                field_depth = max(0, field_depth - 1)
        for index, (position, paragraph) in enumerate(iter_located_paragraphs(container)):
            if task is not None and index % 100 == 0:
                task.checkpoint()
            xml = _paragraph_nodes(paragraph)
            if paragraph._p in protected_paragraphs:
                xml.unsupported = "fldChar"
            value = paragraph.text if xml.unsupported else "".join(xml.parts)
            parent = paragraph._p.getparent()
            if parent.tag == _CELL:
                cells.setdefault(parent, []).append(len(locations))
            changes, tags = [], []
            first_heading = heading
            for line in re.finditer(r"[^\n]+", value):
                offset = line.start()
                tags.extend((offset + start, offset + end, *tag) for start, end, *tag in scan_document_tags(line[0]))
                source = _source_heading(line[0].strip()) if label == "Nội dung" else None
                if source is not None and source != heading:
                    changes.append((offset, source))
                    heading = source
                    if offset == 0:
                        first_heading = source
            properties = paragraph._p.pPr
            locations.append(ParagraphLocation(
                f"{label}, {position}", value, not xml.unsupported, frozenset(xml.barriers), tuple(tags),
                heading=first_heading, style_id=(properties.style or "") if properties is not None else "",
                heading_changes=tuple(changes), unsupported=xml.unsupported,
            ))
            paragraphs.append(xml)
    if not any(location.text.strip() for location in locations):
        warnings.add("Không tìm thấy chữ trong phạm vi hỗ trợ. Tài liệu dạng ảnh cần nhập thủ công trong Word.")
    for cell, indexes in cells.items():
        next_cell = cell.getnext()
        next_indexes = cells.get(next_cell, ())
        if (len(indexes) == len(next_indexes) == 1 and len(cell) - (cell.tcPr is not None) == 1
                and len(next_cell) - (next_cell.tcPr is not None) == 1):
            index, next_index = indexes[0], next_indexes[0]
            source, target = locations[index], locations[next_index]
            if source.editable and target.editable and source.text.strip() and not target.text.strip():
                locations[index] = replace(source, adjacent=next_index)
    return tuple(locations), paragraphs, sorted(warnings)


def open_snapshot(payload):
    return Document(BytesIO(payload))


def rewrite_package(payload, replacements, task=None):
    output = BytesIO()
    with ZipFile(BytesIO(payload)) as source, ZipFile(output, "w") as target:
        target.comment = source.comment
        for entry in source.infolist():
            if task is not None:
                task.checkpoint()
            contents = replacements.get(entry.filename)
            target.writestr(entry, source.read(entry) if contents is None else contents)
    return output.getvalue()
