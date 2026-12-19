"""Đọc thẻ {{...}} và điền dữ liệu vào file Word."""
import re
from bisect import bisect_right
from datetime import date

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.blkcntnr import BlockItemContainer
from docx.table import Table

from src.config import AUTO_KEYS, TAG
from src.utils.date_utils import is_date_field, normalize_date, parse_date
from src.utils.file_utils import validate_office_archive
from src.utils.text_utils import fold


# ------------------------------------------------------------ giá trị tự động
def auto_values():
    t = date.today()
    return {
        "today": f"{t:%d/%m/%Y}",
        "day": f"{t.day:02d}",
        "month": f"{t.month:02d}",
        "year": str(t.year),
    }


# Tách ngày/tháng/năm:  {{Ngày sinh|ngày}}  {{Ngày sinh|tháng}}  {{Ngày sinh|năm}}
_PART_ALIASES = {"ngay": "ngay", "day": "ngay", "d": "ngay",
                 "thang": "thang", "month": "thang", "m": "thang",
                 "nam": "nam", "year": "nam", "y": "nam"}


def split_tag(raw):
    """'Ngày sinh | năm' -> ('Ngày sinh', 'nam'). Không có phần sau '|' -> fmt = ''."""
    name, _, fmt = raw.partition("|")
    fmt = fold(fmt.strip())
    return name.strip(), _PART_ALIASES.get(fmt, fmt)


def date_part(value, part):
    """Lấy ngày / tháng / năm từ một chuỗi ngày. Không hợp lệ -> chuỗi rỗng."""
    p = parse_date(value)
    if not p:
        return ""
    return {"ngay": f"{p[0]:02d}", "thang": f"{p[1]:02d}", "nam": str(p[2])}.get(part, "")


# ------------------------------------------------------------ duyệt đoạn văn
def iter_paragraphs(container):
    """Duyệt mọi đoạn văn, kể cả trong bảng (lồng nhau)."""
    for _, paragraph in iter_located_paragraphs(container):
        yield paragraph


def iter_located_paragraphs(container, parent=""):
    paragraph_number = table_number = 0
    for item in container.iter_inner_content():
        if not isinstance(item, Table):
            paragraph_number += 1
            yield f"{parent}đoạn {paragraph_number}", item
            continue
        table_number += 1
        table = f"{parent}{'bảng' if parent else 'Bảng'} {table_number}"
        for row_number, row in enumerate(item._tbl.tr_lst, 1):
            column = row.grid_before + 1
            for cell in row.tc_lst:
                if cell.vMerge != "continue":
                    location = f"{table}, hàng {row_number}, cột {column}, "
                    yield from iter_located_paragraphs(BlockItemContainer(cell, item), location)
                column += cell.grid_span


def iter_document_containers(doc):
    yield "Nội dung", doc
    for index, section in enumerate(doc.sections, 1):
        parts = (
            ("Đầu trang", section.header), ("Chân trang", section.footer),
            ("Đầu trang đầu tiên", section.first_page_header),
            ("Chân trang đầu tiên", section.first_page_footer),
            ("Đầu trang chẵn", section.even_page_header),
            ("Chân trang chẵn", section.even_page_footer),
        )
        for label, part in parts:
            if not part.is_linked_to_previous:
                yield f"{label}, phần {index}", BlockItemContainer(part._element, part)


def iter_all_paragraphs(doc):
    for _, container in iter_document_containers(doc):
        yield from iter_paragraphs(container)


def template_fields(path):
    """Danh sách tên trường (theo thứ tự xuất hiện) trong 1 biểu mẫu."""
    doc = open_document(path)
    seen, out = set(), []
    for p in iter_all_paragraphs(doc):
        for m in (match for nodes in text_groups(p) for match in TAG.finditer(group_text(nodes))):
            name, _ = split_tag(m.group(1))
            if not name or name.lower() in AUTO_KEYS or name in seen:
                continue
            seen.add(name)
            out.append(name)
    return out


# ------------------------------------------------------------ thay thẻ
def _resolve(key, values, auto):
    name, fmt = split_tag(key)
    if name.lower() in AUTO_KEYS:
        base = auto[name.lower()]
    else:
        base = values.get(name, "")
        if is_date_field(name):
            base = normalize_date(base)
    if fmt in ("ngay", "thang", "nam"):
        return date_part(base, fmt)
    return base


def open_document(path):
    with open(path, "rb") as stream:
        validate_office_archive(stream)
        return Document(stream)


_TEXT = qn("w:t")
_RUN = qn("w:r")
_INVISIBLE_MARKUP = {qn(f"w:{name}") for name in (
    "pPr", "rPr", "proofErr", "bookmarkStart", "bookmarkEnd",
    "commentRangeStart", "commentRangeEnd", "permStart", "permEnd",
    "lastRenderedPageBreak",
)}
_HYPERLINK = qn("w:hyperlink")


def text_groups(paragraph):
    yield from _groups_in(paragraph._p)


def _groups_in(element):
    nodes = []
    for item in element:
        if item.tag == _RUN:
            for child in item:
                if child.tag == _TEXT:
                    if child.text:
                        nodes.append(child)
                elif child.tag not in _INVISIBLE_MARKUP and nodes:
                    yield nodes
                    nodes = []
        elif item.tag not in _INVISIBLE_MARKUP:
            if nodes:
                yield nodes
                nodes = []
            if item.tag == _HYPERLINK:
                yield from _groups_in(item)
    if nodes:
        yield nodes


def group_text(nodes):
    return "".join(node.text for node in nodes)


def _set_text(node, text):
    parts = re.split(r"([\t\n])", text.replace("\r\n", "\n").replace("\r", "\n"))
    node.text = parts[0]
    if parts[0] != parts[0].strip():
        node.set(qn("xml:space"), "preserve")
    cursor = node
    for part in parts[1:]:
        if not part:
            continue
        child = OxmlElement({"\t": "w:tab", "\n": "w:br"}.get(part, "w:t"))
        if child.tag == _TEXT:
            child.text = part
            if part != part.strip():
                child.set(qn("xml:space"), "preserve")
        cursor.addnext(child)
        cursor = child


def replace_in_paragraph(paragraph, values, auto):
    """Điền thẻ qua nhiều run, chỉ sửa các nút chứa văn bản."""
    for nodes in text_groups(paragraph):
        full = group_text(nodes)
        if "{{" not in full:
            continue
        matches = list(TAG.finditer(full))
        if not matches:
            continue
        offsets = []
        offset = 0
        texts = [node.text for node in nodes]
        for text in texts:
            offsets.append(offset)
            offset += len(text)
        affected = set()
        for match in reversed(matches):
            start, end = match.span()
            first = bisect_right(offsets, start) - 1
            last = bisect_right(offsets, end - 1) - 1
            replacement = _resolve(match.group(1), values, auto)
            before = texts[first][:start - offsets[first]]
            after = texts[last][end - offsets[last]:]
            if first == last:
                texts[first] = before + replacement + after
            else:
                texts[first], texts[last] = before + replacement, after
                texts[first + 1:last] = [""] * (last - first - 1)
            affected.update(range(first, last + 1))
        for index in sorted(affected):
            _set_text(nodes[index], texts[index])


def fill_template(template_path, values, out_path):
    fill_document(open_document(template_path), values, out_path)


def fill_document(doc, values, out_path, *, paragraphs=None):
    auto = auto_values()
    if paragraphs is None:
        paragraphs = iter_all_paragraphs(doc)
    for p in paragraphs:
        replace_in_paragraph(p, values, auto)
    doc.save(str(out_path))
