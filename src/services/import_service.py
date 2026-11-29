"""Nhập hồ sơ từ CSV / Excel (.xlsx) và tạo file Excel mẫu.
Không phụ thuộc giao diện (không import tkinter) nên test được độc lập."""
import csv
import difflib
import io
import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, time

from src.services.storage_service import DUP_RENAME, DUP_SKIP, DUP_UPDATE, plan_import
from src.services.word_service import is_date_field, normalize_date
from src.utils.file_utils import staged_file, validate_office_archive
from src.utils.text_utils import fold

MAX_COLS = 256
MAX_CSV_BYTES = 16 * 1024 * 1024
MAX_ROWS = 5000                          # tối đa số dòng dữ liệu đọc một lần
NAME_HEADERS = {"ten ho so", "ho so"}    # cột đặt tên hồ sơ (không bắt buộc)
FULLNAME_KEYS = ("ho va ten", "ho ten")  # trường dùng để tự đặt tên hồ sơ
# cột thường chứa số có số 0 đầu -> cảnh báo nếu ô bị Excel lưu dạng số
LEADING_ZERO_KEYS = ("cccd", "cmnd", "can cuoc", "dien thoai", "sdt", "phone",
                     "so the", "ma so thue", "mst", "tai khoan", "bhxh", "bhyt")


@dataclass
class Table:
    headers: list
    rows: list                                   # list[list[str]]
    warnings: list = field(default_factory=list)


@dataclass
class ImportResult:
    records: list                                # [{"name": str, "values": {trường: giá trị}}]
    matched: list                                # [(tên cột, tên trường)]
    unmatched: list                              # tên cột không khớp trường nào
    empty_rows: int = 0                          # dòng có dữ liệu nhưng không khớp cột nào
    warnings: list = field(default_factory=list)


def _nfc(s):
    """Gộp chữ + dấu rời thành ký tự dựng sẵn (file cp1258 / Mac hay lưu dạng rời),
    để tên hồ sơ khớp với tên gõ tay và việc phát hiện trùng tên hoạt động đúng."""
    return unicodedata.normalize("NFC", s)


def norm(s):
    """Chuẩn hóa tên cột/trường để so khớp: bỏ dấu, hoa/thường, ký tự lạ, khoảng trắng thừa."""
    return re.sub(r"[^a-z0-9]+", " ", fold(str(s))).strip()


# ============================================================ ĐỌC FILE
def _cell_text(v):
    if v is None:
        return ""
    if isinstance(v, datetime) or isinstance(v, date):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, time):
        return v.strftime("%H:%M")
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v)
    return _nfc(str(v).replace("\xa0", " ").strip())


def _read_xlsx(path):
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise RuntimeError("Chưa cài thư viện openpyxl để đọc file Excel.\n"
                           "Chạy lệnh:  pip install openpyxl\n(hoặc lưu file thành .csv rồi nhập).")
    try:
        with open(path, "rb") as stream:
            validate_office_archive(stream)
        wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    except PermissionError:
        raise
    except Exception as e:
        raise RuntimeError(f"Không đọc được file Excel: {e}\n"
                           "File có thể đặt mật khẩu, bị hỏng, hoặc không phải .xlsx thật.")
    warnings, headers, rows, numeric_cols, truncated = [], None, [], set(), False
    try:
        if not wb.worksheets:
            raise RuntimeError("File Excel không có trang tính dữ liệu.")
        ws = wb.worksheets[0]
        if len(wb.worksheets) > 1:
            warnings.append(f"File có {len(wb.worksheets)} sheet, chỉ đọc sheet đầu tiên “{ws.title}”.")
        if ws.max_column is not None and ws.max_column > MAX_COLS:
            raise RuntimeError(f"Bảng vượt quá {MAX_COLS} cột.")
        ws.reset_dimensions()  # một số file khai báo thiếu vùng dữ liệu
        for row_number, r in enumerate(ws.iter_rows(values_only=True, max_col=MAX_COLS + 1), 1):
            if row_number > MAX_ROWS * 4:
                warnings.append(f"Chỉ quét {MAX_ROWS * 4} dòng đầu của trang tính.")
                break
            cells = list(r)
            if len(cells) > MAX_COLS and cells.pop() is not None:
                raise RuntimeError(f"Bảng vượt quá {MAX_COLS} cột.")
            while cells and cells[-1] is None:
                cells.pop()
            if all(c is None or str(c).strip() == "" for c in cells):
                continue
            if headers is None:
                headers = [_cell_text(c) for c in cells]
                continue
            if len(rows) >= MAX_ROWS:
                truncated = True
                break
            texts = []
            for i, c in enumerate(cells):
                if isinstance(c, (int, float)) and not isinstance(c, bool):
                    numeric_cols.add(i)
                texts.append(_cell_text(c))
            rows.append(texts)
    except RuntimeError:
        raise
    except Exception as exc:
        raise RuntimeError(f"Không đọc được nội dung trang tính: {exc}") from exc
    finally:
        wb.close()
    if headers is None:
        raise RuntimeError("File không có dữ liệu (không tìm thấy dòng tiêu đề).")
    for i in sorted(numeric_cols):
        h = headers[i] if i < len(headers) else ""
        if any(k in norm(h) for k in LEADING_ZERO_KEYS):
            warnings.append(f"Cột “{h}” có ô dạng số: số 0 ở đầu có thể đã bị mất. "
                            "Hãy định dạng cột là Text (hoặc dùng file mẫu) rồi nhập lại.")
    if truncated:
        warnings.append(f"File có hơn {MAX_ROWS} dòng, chỉ nhập {MAX_ROWS} dòng đầu.")
    return Table(headers, rows, warnings)


def _decode(raw):
    warnings = []
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), warnings
    for enc in ("utf-8-sig", "cp1258"):
        try:
            return raw.decode(enc), warnings
        except UnicodeDecodeError:
            continue
    warnings.append("Không nhận ra bảng mã của file CSV, tiếng Việt có thể bị lỗi. "
                    "Hãy lưu lại dạng “CSV UTF-8”.")
    return raw.decode("cp1252", errors="replace"), warnings


def _read_csv(path):
    with open(path, "rb") as f:
        raw = f.read(MAX_CSV_BYTES + 1)
    if len(raw) > MAX_CSV_BYTES:
        raise RuntimeError("File CSV vượt quá 16 MiB. Hãy chia file và nhập từng phần.")
    text, warnings = _decode(raw)
    delimiters = ",;\t|"
    try:
        delim = csv.Sniffer().sniff(text.lstrip()[:8192], delimiters=delimiters).delimiter
    except csv.Error:
        first = next((line for line in io.StringIO(text) if line.strip()), "")
        delim = max(delimiters, key=lambda d: len(next(csv.reader([first], delimiter=d), [])))
    headers, rows, truncated = None, [], False
    for cells in csv.reader(io.StringIO(text, newline=""), delimiter=delim, strict=True):
        if len(cells) > MAX_COLS:
            raise RuntimeError(f"Bảng vượt quá {MAX_COLS} cột.")
        texts = [_nfc(c.replace("\xa0", " ").strip()) for c in cells]
        if not any(texts):
            continue
        if headers is None:
            headers = texts
            continue
        if len(rows) >= MAX_ROWS:
            truncated = True
            break
        rows.append(texts)
    if headers is None:
        raise RuntimeError("File không có dữ liệu (không tìm thấy dòng tiêu đề).")
    if truncated:
        warnings.append(f"File có hơn {MAX_ROWS} dòng, chỉ nhập {MAX_ROWS} dòng đầu.")
    return Table(headers, rows, warnings)


def read_table(path):
    """Đọc .xlsx hoặc .csv -> Table. Lỗi dự kiến đều được đổi thành RuntimeError có lời nhắn dễ hiểu."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        raise RuntimeError("Chưa đọc được file .xls (Excel cũ).\nMở file bằng Excel → File → Save As → "
                           "chọn “Excel Workbook (*.xlsx)”, rồi nhập lại.")
    if ext in (".xlsx", ".xlsm"):
        reader = _read_xlsx
    elif ext in (".csv", ".txt", ".tsv"):
        reader = _read_csv
    else:
        raise RuntimeError("Chỉ nhập được file .xlsx hoặc .csv.")
    try:
        return reader(path)
    except PermissionError:
        raise RuntimeError("Không mở được file. Nếu file đang mở trong Excel, "
                           "hãy đóng lại rồi thử lại.")
    except (csv.Error, UnicodeError, ValueError) as exc:
        raise RuntimeError(f"Nội dung bảng không hợp lệ: {exc}") from exc
    except OSError as e:
        raise RuntimeError(f"Không mở được file: {e}") from e


# ============================================================ KHỚP CỘT -> TRƯỜNG
# mapping: {chỉ số cột: đích}. Đích là tên trường, TARGET_NAME (cột tên hồ sơ) hoặc None (bỏ qua cột).
TARGET_NAME = "__ten_ho_so__"


def auto_mapping(table, known_fields, aliases=None):
    """Tự ghép cột: lượt 1 theo tên (bỏ qua hoa/thường, dấu, ký tự lạ), lượt 2 theo các cách ghép đã nhớ."""
    known = list(known_fields)
    known_set = set(known)
    index = {}
    for f in known:
        index.setdefault(norm(f), f)
    mapping = {i: None for i, h in enumerate(table.headers) if h.strip()}
    used, name_taken = set(), False
    for i in mapping:
        n = norm(table.headers[i])
        if n in NAME_HEADERS and not name_taken:
            mapping[i] = TARGET_NAME
            name_taken = True
            continue
        f = index.get(n)
        if f and f not in used:
            mapping[i] = f
            used.add(f)
    for i in mapping:
        if mapping[i] is not None:
            continue
        f = (aliases or {}).get(norm(table.headers[i]))
        if f == TARGET_NAME and not name_taken:   # cột từng được ghép tay làm "Tên hồ sơ"
            mapping[i] = TARGET_NAME
            name_taken = True
        elif f in known_set and f not in used:
            mapping[i] = f
            used.add(f)
    return mapping


def unmapped_columns(table, mapping, ignored=()):
    """Tên các cột chưa ghép được và chưa từng được người dùng chủ động bỏ qua."""
    ig = set(ignored)
    return [table.headers[i] for i, t in mapping.items() if t is None and norm(table.headers[i]) not in ig]


def validate_mapping(mapping):
    """Danh sách lỗi: một trường (hoặc cột tên hồ sơ) bị chọn cho nhiều cột."""
    seen, errors = {}, []
    for i in sorted(mapping):
        t = mapping[i]
        if t is None:
            continue
        seen[t] = seen.get(t, 0) + 1
    for t, n in seen.items():
        if n > 1:
            errors.append(f"{'“Tên hồ sơ”' if t == TARGET_NAME else '“' + t + '”'} đang được chọn cho {n} cột")
    return errors


def _score(a, b):
    ta, tb = a.split(), b.split()
    r = difflib.SequenceMatcher(None, a, b).ratio()
    if min(len(ta), len(tb)) >= 2 and (set(ta) <= set(tb) or set(tb) <= set(ta)):
        r = max(r, 0.85)  # "ho ten" ⊂ "ho va ten"
    return r


def suggest_fields(table, mapping, known_fields, cutoff=0.6):
    """Gợi ý trường cho các cột chưa ghép: {chỉ số cột: tên trường}. Mỗi trường chỉ gợi ý cho một cột."""
    used = {t for t in mapping.values() if t not in (None, TARGET_NAME)}
    fields = [(f, norm(f)) for f in known_fields if f not in used]
    pairs = []
    for i, t in mapping.items():
        if t is not None:
            continue
        header = norm(table.headers[i])
        for f, key in fields:
            sc = _score(header, key)
            if sc >= cutoff:
                pairs.append((sc, i, f))
    pairs.sort(key=lambda x: (-x[0], x[1]))
    out, taken = {}, set()
    for sc, i, f in pairs:
        if i not in out and f not in taken:
            out[i] = f
            taken.add(f)
    return out


def apply_suggestions(mapping, suggestions):
    """Áp các gợi ý vào những cột đang bỏ qua, không đè lựa chọn có sẵn và không trùng trường."""
    new = dict(mapping)
    used = {t for t in new.values() if t is not None}
    for i, f in suggestions.items():
        if new.get(i) is None and f not in used:
            new[i] = f
            used.add(f)
    return new


def learn_columns(table, mapping):
    """Điều cần nhớ cho lần nhập sau: (cách ghép {tên cột chuẩn hóa: trường}, các cột chủ động bỏ qua)."""
    aliases, ignored = {}, set()
    for i, t in mapping.items():
        n = norm(table.headers[i])
        if t is None:
            ignored.add(n)
        elif t == TARGET_NAME:
            if n not in NAME_HEADERS:        # cột tên chuẩn ("Tên hồ sơ") tự nhận, không cần nhớ
                aliases[n] = TARGET_NAME
        elif n != norm(t):
            aliases[n] = t
    return aliases, ignored - set(aliases)


def sample_values(table, col, n=2, width=28):
    """Vài giá trị đầu tiên của một cột (để người dùng nhận ra cột đó là gì)."""
    out = []
    for row in table.rows:
        v = row[col].strip() if col < len(row) else ""
        if v and v not in out:
            out.append(v if len(v) <= width else v[:width - 1] + "…")
            if len(out) == n:
                break
    return " | ".join(out)


def build_records(table, known_fields, mapping=None, aliases=None):
    """Dựng hồ sơ từ bảng. Không truyền `mapping` thì tự ghép cột theo tên (và các cách ghép đã nhớ)."""
    if mapping is None:
        mapping = auto_mapping(table, known_fields, aliases)
    cols = sorted(mapping)
    name_col = next((i for i in cols if mapping[i] == TARGET_NAME), None)
    colmap = {i: mapping[i] for i in cols if mapping[i] not in (None, TARGET_NAME)}
    matched = [(table.headers[i], f) for i, f in colmap.items()]
    unmatched = [table.headers[i] for i in cols if mapping[i] is None]

    records, empty = [], 0
    for row in table.rows:
        vals = {}
        for i, f in colmap.items():
            v = row[i].strip() if i < len(row) else ""
            if v:
                vals[f] = normalize_date(v) if is_date_field(f) else v
        if not vals:
            empty += 1
            continue
        name = row[name_col].strip() if name_col is not None and name_col < len(row) else ""
        if not name:  # tự đặt tên: ưu tiên "Họ và tên", không có thì ô đầu tiên có dữ liệu
            pick = next((f for f in vals if fold(f) in FULLNAME_KEYS), None)
            name = vals[pick] if pick else next(iter(vals.values()))
        records.append({"name": name, "values": vals})
    return ImportResult(records, matched, unmatched, empty, list(table.warnings))


# ============================================================ CHỌN DÒNG TRƯỚC KHI NHẬP
MODE_LABELS = {
    DUP_SKIP: "Bỏ qua hồ sơ trùng tên",
    DUP_UPDATE: "Cập nhật hồ sơ cũ (ghi đè các trường có trong file, giữ nguyên trường khác)",
    DUP_RENAME: "Giữ cả hai (hồ sơ mới đổi tên thành “Tên (2)”)",
}


class ImportSelection:
    """Trạng thái tick từng dòng trong bảng xem trước (không phụ thuộc giao diện)."""

    def __init__(self, records, existing_names):
        self.records = records
        seen = set(existing_names)
        self.dup = []                       # dòng này trùng tên với hồ sơ cũ / dòng trước trong file
        for rec in records:
            self.dup.append(rec["name"] in seen)
            seen.add(rec["name"])
        self.checked = [True] * len(records)

    def __len__(self):
        return len(self.records)

    def toggle(self, i):
        self.checked[i] = not self.checked[i]

    def set_checked(self, indices, flag):
        for i in indices:
            self.checked[i] = flag

    def set_all(self, flag):
        self.checked = [flag] * len(self.records)

    def select_new_only(self):
        self.checked = [not d for d in self.dup]

    def selected_indices(self):
        return [i for i, c in enumerate(self.checked) if c]

    def selected_records(self):
        return [self.records[i] for i in self.selected_indices()]

    def plan(self, mode, existing_names):
        """Kế hoạch cho từng dòng: None nếu không tick, ngược lại (hành động, tên cuối cùng)."""
        idx = self.selected_indices()
        sub = plan_import(existing_names, [self.records[i] for i in idx], mode)
        out = [None] * len(self.records)
        for i, item in zip(idx, sub):
            out[i] = item
        return out

    @staticmethod
    def action_text(item):
        if item is None:
            return "—"
        action, name = item
        return {"add": "Thêm mới", "skip": "Bỏ qua (trùng tên)", "update": "Cập nhật hồ sơ cũ",
                "rename": f"Thêm mới với tên “{name}”"}[action]

    @staticmethod
    def counts(plan):
        c = {"add": 0, "update": 0, "rename": 0, "skip": 0}
        for item in plan:
            if item is not None:
                c[item[0]] += 1
        return c

    @classmethod
    def summary(cls, plan, total):
        c = cls.counts(plan)
        chosen = sum(c.values())
        parts = [f"thêm mới {c['add']}"]
        if c["update"]:
            parts.append(f"cập nhật {c['update']}")
        if c["rename"]:
            parts.append(f"thêm với tên mới {c['rename']}")
        parts.append(f"bỏ qua {c['skip']}")
        return f"Đã chọn {chosen}/{total} dòng:  " + " · ".join(parts)

    @classmethod
    def effective(cls, plan):
        c = cls.counts(plan)
        return c["add"] + c["update"] + c["rename"]


# ============================================================ THÔNG BÁO
def _join(items, limit=8):
    items = list(items)
    s = ", ".join(items[:limit])
    return s + f" (và {len(items) - limit} mục khác)" if len(items) > limit else s


def format_columns_info(result):
    """Tóm tắt cột khớp / bị bỏ qua / cảnh báo (hiện ở đầu bảng xem trước)."""
    lines = [f"Cột khớp ({len(result.matched)}): " + _join(h for h, _ in result.matched)]
    if result.unmatched:
        lines.append(f"Cột bị bỏ qua ({len(result.unmatched)}): " + _join(result.unmatched))
    if result.empty_rows:
        lines.append(f"Dòng không có dữ liệu ở cột nào khớp (đã loại): {result.empty_rows}")
    lines += ["⚠ " + w for w in result.warnings]
    return "\n".join(lines)


def format_nothing(result):
    lines = ["Không có dòng nào nhập được."]
    if not result.matched:
        lines.append("Không có tên cột nào khớp với trường của biểu mẫu."
                     + (f"\nCác cột trong file: {_join(result.unmatched)}" if result.unmatched else ""))
    lines.append("\nGợi ý: bấm “Tạo file Excel mẫu” để có đúng tên cột, điền dữ liệu rồi nhập lại.")
    lines += ["⚠ " + w for w in result.warnings]
    return "\n".join(lines)


def format_outcome(result, outcome):
    lines = []
    if outcome["added"]:
        lines.append(f"Đã thêm {outcome['added']} hồ sơ mới.")
    if outcome["updated"]:
        lines.append(f"Đã cập nhật {outcome['updated']} hồ sơ cũ.")
    if outcome["renamed"]:
        lines.append(f"Đã thêm {outcome['renamed']} hồ sơ với tên mới (do trùng tên).")
    if outcome["skipped"]:
        lines.append(f"Bỏ qua {len(outcome['skipped'])} hồ sơ trùng tên: " + _join(outcome["skipped"], 5))
    if not (outcome["added"] or outcome["updated"] or outcome["renamed"]):
        lines.insert(0, "Không có hồ sơ nào được thêm hoặc cập nhật.")
    if result.empty_rows:
        lines.append(f"Đã loại {result.empty_rows} dòng không có dữ liệu ở cột nào khớp.")
    if result.unmatched:
        lines.append("Cột không khớp trường nào: " + _join(result.unmatched))
    lines += ["⚠ " + w for w in result.warnings]
    return "\n".join(lines)


# ============================================================ FILE EXCEL MẪU
def export_sample_xlsx(path, fields):
    """Tạo file Excel mẫu: dòng 1 là tên cột đúng bằng tên trường; các ô đặt sẵn định dạng Text
    (giữ số 0 đầu của CCCD, số điện thoại)."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise RuntimeError("Chưa cài thư viện openpyxl.\nChạy lệnh:  pip install openpyxl")
    headers = ["Tên hồ sơ"] + [f for f in fields if norm(f) not in NAME_HEADERS]
    if len(headers) > MAX_COLS:
        raise RuntimeError(f"File mẫu vượt quá {MAX_COLS} cột. Hãy chọn ít biểu mẫu hơn.")
    wb = Workbook()
    ws = wb.active
    ws.title = "Hồ sơ"
    fill = PatternFill("solid", start_color="1F4E78")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.data_type = "s"
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        column = ws.column_dimensions[get_column_letter(c)]
        column.width = max(16, min(40, len(h) + 4))
        column.number_format = "@"
    ws.freeze_panes = "B2"
    ws.row_dimensions[1].height = 30

    guide = wb.create_sheet("Hướng dẫn")
    notes = [
        "HƯỚNG DẪN ĐIỀN FILE MẪU",
        "1. Mỗi dòng ở sheet “Hồ sơ” là một hồ sơ. Dòng 1 là tên cột, đừng đổi tên cột.",
        "2. Cột “Tên hồ sơ” có thể để trống: phần mềm tự lấy từ “Họ và tên” (hoặc ô đầu tiên có dữ liệu).",
        "3. Cột ngày: nhập dd/mm/yyyy (ví dụ 11/02/2026). Nhập 11/2/2026 cũng được, phần mềm tự chuẩn hóa.",
        "4. Các ô đã đặt định dạng Text để giữ số 0 ở đầu (CCCD, số điện thoại). Đừng đổi sang Number.",
        "5. Khi nhập, chọn cách xử lý hồ sơ trùng tên trong màn hình xem trước.",
        "6. Có thể xóa bớt cột không cần, hoặc thêm cột có tên đúng bằng tên trường trong biểu mẫu.",
    ]
    for i, t in enumerate(notes, 1):
        guide.cell(row=i, column=1, value=t)
    guide.cell(row=1, column=1).font = Font(bold=True, size=12)
    guide.column_dimensions["A"].width = 110
    try:
        with staged_file(path) as staging:
            wb.save(staging)
    except PermissionError:
        raise RuntimeError("Không ghi được file. Nếu file đang mở trong Excel, hãy đóng lại rồi thử lại.")
    except OSError as e:
        raise RuntimeError(f"Không ghi được file: {e}")
    return len(headers)