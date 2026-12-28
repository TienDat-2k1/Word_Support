"""Đọc thẻ {{...}} và điền dữ liệu vào file Word."""
import re
from bisect import bisect_right
from hashlib import sha256
from io import BytesIO

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.blkcntnr import BlockItemContainer
from docx.table import Table

from src.services.placeholder_service import VariableResolver
from src.utils.file_utils import MAX_OFFICE_BYTES, validate_office_archive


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
    from src.services.template_validation_service import inspect_document

    return list(inspect_document(open_document(path)).fields)


class TemplateRevisionChanged(ValueError):
    """Biểu mẫu đã đổi kể từ lần kiểm tra trước khi xuất."""


def open_document(path):
    with open(path, "rb") as stream:
        validate_office_archive(stream)
        return Document(stream)


def open_versioned_document(path, expected_digest):
    with open(path, "rb") as stream:
        payload = stream.read(MAX_OFFICE_BYTES + 1)
    if len(payload) > MAX_OFFICE_BYTES:
        raise ValueError("Tệp Office vượt quá 128 MiB.")
    digest = sha256(payload).hexdigest()
    if expected_digest is not None and digest != expected_digest:
        raise TemplateRevisionChanged
    with BytesIO(payload) as stream:
        validate_office_archive(stream)
        return Document(stream), digest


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
        if not isinstance(item.tag, str):
            continue
        if item.tag == _RUN:
            for child in item:
                if not isinstance(child.tag, str):
                    continue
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


def _replace_group(nodes, matches, resolver, expressions):
    offsets = []
    offset = 0
    texts = [node.text for node in nodes]
    for text in texts:
        offsets.append(offset)
        offset += len(text)
    affected = set()
    for start, end, body in reversed(matches):
        first = bisect_right(offsets, start) - 1
        last = bisect_right(offsets, end - 1) - 1
        replacement = resolver.evaluate(expressions[body])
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


def fill_document(doc, values, out_path, *, plans=None, report=None, resolver=None):
    if resolver is None:
        resolver = VariableResolver(values)
    if plans is None:
        from src.services.template_validation_service import check_values, inspect_document

        plans = []
        report = inspect_document(doc, plans=plans, declared=resolver.declared)
        report = check_values(report, values, resolver=resolver)
        if report.errors:
            raise ValueError(report.errors[0].message)
    expressions = {use.body: expression for use, expression in report.expressions}
    for nodes, matches in plans:
        _replace_group(nodes, matches, resolver, expressions)
    doc.save(str(out_path))
