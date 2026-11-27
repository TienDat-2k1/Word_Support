"""Đọc thẻ {{...}} và điền dữ liệu vào file Word."""
import re
from datetime import date, datetime

from docx import Document

from src.config import TAG, AUTO_KEYS, DATE_KEYWORDS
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


# ------------------------------------------------------------ chuẩn hóa ngày
_DATE_SEP = re.compile(r"^(\d{1,2})[/\-.\s](\d{1,2})[/\-.\s](\d{4})$")
_DATE_COMPACT = re.compile(r"^(\d{2})(\d{2})(\d{4})$")


def is_date_field(name):
    """Trường có tên chứa 'ngày' (không phân biệt dấu) được coi là trường ngày."""
    n = fold(name)
    return any(k in n for k in DATE_KEYWORDS)


def parse_date(s):
    """'11/2/2026' -> (11, 2, 2026). Không phải ngày hợp lệ -> None."""
    s = (s or "").strip()
    m = _DATE_SEP.match(s) or _DATE_COMPACT.match(s)
    if not m:
        return None
    d, mo, y = (int(x) for x in m.groups())
    try:
        datetime(y, mo, d)  # kiểm tra ngày có tồn tại không
    except ValueError:
        return None
    return d, mo, y


def normalize_date(s):
    """'11/2/2026' -> '11/02/2026'. Không phải ngày hợp lệ thì trả nguyên văn."""
    p = parse_date(s)
    return f"{p[0]:02d}/{p[1]:02d}/{p[2]}" if p else (s or "").strip()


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
def _iter_paragraphs(container):
    """Duyệt mọi đoạn văn, kể cả trong bảng (lồng nhau)."""
    for p in container.paragraphs:
        yield p
    for t in container.tables:
        for row in t.rows:
            for cell in row.cells:
                yield from _iter_paragraphs(cell)


def iter_all_paragraphs(doc):
    yield from _iter_paragraphs(doc)
    for s in doc.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                     s.even_page_header, s.even_page_footer):
            if not part.is_linked_to_previous:
                yield from _iter_paragraphs(part)


def template_fields(path):
    """Danh sách tên trường (theo thứ tự xuất hiện) trong 1 biểu mẫu."""
    doc = Document(path)
    seen, out = set(), []
    for p in iter_all_paragraphs(doc):
        for m in TAG.finditer(p.text):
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


def replace_in_paragraph(p, values, auto):
    """Thay thẻ trong đoạn văn, giữ định dạng; xử lý cả thẻ bị Word tách thành nhiều run."""
    runs = p.runs
    if not runs:
        return
    texts = [r.text for r in runs]
    full = "".join(texts)
    if "{{" not in full:
        return
    matches = list(TAG.finditer(full))
    if not matches:
        return
    chars = list(full)
    for m in matches:
        chars[m.start()] = _resolve(m.group(1), values, auto)
        for k in range(m.start() + 1, m.end()):
            chars[k] = ""
    pos = 0
    for run, old in zip(runs, texts):
        new = "".join(chars[pos:pos + len(old)])
        pos += len(old)
        if new != old:
            run.text = new


def fill_template(template_path, values, out_path):
    doc = Document(template_path)
    auto = auto_values()
    for p in iter_all_paragraphs(doc):
        replace_in_paragraph(p, values, auto)
    doc.save(out_path)
