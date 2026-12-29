"""Đọc hồ sơ từ Excel hoặc CSV và tạo tệp Excel mẫu."""
import csv
import difflib
import io
import logging
import os
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, time

from src.services.storage_service import DUP_RENAME, DUP_SKIP, DUP_UPDATE, ImportBatch, ImportRow, plan_import
from src.services.task_service import TaskCancelled
from src.utils.date_utils import is_date_field, normalize_date
from src.utils.file_utils import file_digest, file_error_message, staged_file, validate_office_archive
from src.utils.text_utils import fold

logger = logging.getLogger(__name__)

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
    rows: list
    warnings: list = field(default_factory=list)
    row_numbers: list[int] = field(default_factory=list)
    numeric_cells: dict[int, tuple[int, ...]] = field(default_factory=dict)
    error_cells: dict[int, tuple[int, ...]] = field(default_factory=dict)
    scope_notice: str = ""
    xlsx_source: dict | None = None
    zero_padded_cells: dict[int, dict[int, str]] = field(default_factory=dict)


@dataclass(frozen=True)
class RowIssue:
    line: int
    columns: tuple[int, ...]
    message: str


@dataclass
class ImportResult:
    records: list
    matched: list
    unmatched: list
    empty_rows: int = 0
    warnings: list = field(default_factory=list)
    row_numbers: list[int] = field(default_factory=list)
    issues: list[RowIssue] = field(default_factory=list)
    scope_notice: str = ""
    mapped_columns: dict[str, tuple[int, str]] = field(default_factory=dict)
    numeric_cells: dict[int, tuple[int, ...]] = field(default_factory=dict)
    zero_padded_cells: dict[int, dict[int, str]] = field(default_factory=dict)


def column_label(index):
    """Đổi chỉ số cột bắt đầu từ 0 thành địa chỉ kiểu Excel."""
    letters = ""
    while index >= 0:
        index, remainder = divmod(index, 26)
        letters = chr(ord("A") + remainder) + letters
        index -= 1
    return letters


def _check_width(cells, line):
    if len(cells) > MAX_COLS:
        raise RuntimeError(f"Dòng {line}, cột {column_label(MAX_COLS)} vượt giới hạn {MAX_COLS} cột. "
                           "Hãy chuyển bảng về đúng số cột rồi nhập lại.")


def _row_limit(line):
    return (f"Đã đọc {MAX_ROWS} dòng dữ liệu. Còn nội dung chưa đọc từ dòng {line}. "
            "Chia tệp nếu cần nhập các dòng tiếp theo.")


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


def _read_xlsx(path, task):
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("Chưa cài openpyxl. Hãy cài các thư viện trong requirements.txt.") from exc
    path = os.path.realpath(path)
    link_source = os.path.splitext(path)[1].lower() == ".xlsx"
    try:
        with open(path, "rb") as stream:
            validate_office_archive(stream)
            if task is not None:
                task.checkpoint()
            revision = file_digest(stream) if link_source else None
            wb = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
            try:
                table = _read_sheet(wb.worksheets, task)
                if link_source:
                    if file_digest(stream) != revision:
                        raise RuntimeError("Tệp Excel đã thay đổi trong lúc đọc. Hãy nhập lại.")
                    table.xlsx_source = {"path": path, "sheet": wb.worksheets[0].title,
                                         "revision": revision}
                return table
            finally:
                wb.close()
    except (OSError, RuntimeError, TaskCancelled):
        raise
    except Exception as exc:
        raise RuntimeError(f"Không đọc được file Excel: {exc}\n"
                           "Kiểm tra định dạng, mật khẩu và trang tính rồi thử lại.") from exc


def _read_sheet(sheets, task):
    if not sheets:
        raise RuntimeError("File Excel không có trang tính dữ liệu.")
    sheet = sheets[0]
    table = Table([], [])
    if len(sheets) > 1:
        table.warnings.append(f"File có {len(sheets)} sheet, chỉ đọc sheet đầu tiên “{sheet.title}”.")
    sheet.reset_dimensions()
    scanned_lines = MAX_ROWS * 4
    for line, cells in enumerate(sheet.iter_rows(), 1):
        _read_progress(task, len(table.rows), line)
        if line > scanned_lines:
            table.scope_notice = (f"Đã quét {scanned_lines} dòng đầu trang tính. "
                                  f"Còn trang tính từ dòng {line} trở đi. "
                                  "Chia trang tính nếu cần nhập phần còn lại.")
            break
        values = [_cell_text(cell.value) for cell in cells]
        while values and not values[-1]:
            values.pop()
        if not values:
            continue
        _check_width(values, line)
        if not table.headers:
            table.headers = values
            continue
        if len(table.rows) >= MAX_ROWS:
            table.scope_notice = _row_limit(line)
            break
        table.rows.append(values)
        table.row_numbers.append(line)
        numeric = []
        for i, cell in enumerate(cells[:len(values)]):
            if cell.data_type != "n" or not isinstance(cell.value, (int, float)):
                continue
            numeric.append(i)
            fmt = cell.number_format or ""
            if values[i].isascii() and values[i].isdigit() and len(values[i]) <= 15 and re.fullmatch(r"0{2,255}", fmt):
                table.zero_padded_cells.setdefault(line, {})[i] = values[i].zfill(len(fmt))
        errors = tuple(i for i, cell in enumerate(cells[:len(values)]) if cell.data_type == "e")
        if numeric:
            table.numeric_cells[line] = tuple(numeric)
        if errors:
            table.error_cells[line] = errors
    if not table.headers:
        raise RuntimeError("File không có dữ liệu (không tìm thấy dòng tiêu đề trong phạm vi đọc).")
    return table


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


def _read_csv(path, task):
    with open(path, "rb") as f:
        raw = f.read(MAX_CSV_BYTES + 1)
    if task is not None:
        task.checkpoint()
    if len(raw) > MAX_CSV_BYTES:
        raise RuntimeError("File CSV vượt quá 16 MiB. Hãy chia file và nhập từng phần.")
    text, warnings = _decode(raw)
    delimiters = ",;\t|"
    try:
        delim = csv.Sniffer().sniff(text.lstrip()[:8192], delimiters=delimiters).delimiter
    except csv.Error:
        first = next((line for line in io.StringIO(text) if line.strip()), "")
        delim = max(delimiters, key=lambda d: len(next(csv.reader([first], delimiter=d), [])))
    table = Table([], [], warnings)
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delim, strict=True)
    while True:
        line = reader.line_num + 1
        _read_progress(task, len(table.rows), line)
        try:
            cells = next(reader)
        except StopIteration:
            break
        except csv.Error as exc:
            raise RuntimeError(f"Dòng {line}: cú pháp CSV không hợp lệ ({exc}). "
                               "Kiểm tra dấu phân cách và dấu ngoặc kép rồi nhập lại.") from exc
        _check_width(cells, line)
        values = [_nfc(cell.replace("\xa0", " ").strip()) for cell in cells]
        if not any(values):
            continue
        if not table.headers:
            table.headers = values
            continue
        if len(table.rows) >= MAX_ROWS:
            table.scope_notice = _row_limit(line)
            break
        table.rows.append(values)
        table.row_numbers.append(line)
    if not table.headers:
        raise RuntimeError("File không có dữ liệu (không tìm thấy dòng tiêu đề).")
    return table


def _read_progress(task, rows, line):
    if task is not None:
        task.checkpoint()
        if line == 1 or line % 128 == 0:
            task.report(rows, None, f"Đã đọc {rows} dòng dữ liệu")


def read_table(path, *, task=None):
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
        if task is not None:
            task.checkpoint()
        table = reader(path, task)
        if task is not None:
            task.checkpoint()
            task.report(len(table.rows), None, f"Đã đọc {len(table.rows)} dòng dữ liệu")
        logger.info("Đã đọc bảng nhập: %d dòng, %d cột", len(table.rows), len(table.headers))
        return table
    except RuntimeError as exc:
        logger.warning("Không đọc được bảng nhập (%s)", type(exc).__name__)
        raise
    except (csv.Error, UnicodeError, ValueError) as exc:
        logger.warning("Nội dung bảng nhập không hợp lệ (%s)", type(exc).__name__)
        raise RuntimeError(f"Nội dung bảng không hợp lệ: {exc}") from exc
    except OSError as exc:
        logger.warning("Không mở được bảng nhập (%s)", type(exc).__name__)
        raise RuntimeError(file_error_message(exc)) from exc


# ============================================================ KHỚP CỘT -> TRƯỜNG
# mapping: {chỉ số cột: đích}. Đích là tên trường, TARGET_NAME (cột tên hồ sơ) hoặc None (bỏ qua cột).
TARGET_NAME = "__ten_ho_so__"


def xlsx_source_mapping(table, mapping):
    if table.xlsx_source:
        columns = {"" if key == TARGET_NAME else key: column + 1
                   for column, key in mapping.items() if key is not None}
        return {**table.xlsx_source, "columns": columns}
    return None


def auto_mapping(table, known_fields, aliases=None, *, registry=None):
    """Tự ghép cột: lượt 1 theo tên (bỏ qua hoa/thường, dấu, ký tự lạ), lượt 2 theo các cách ghép đã nhớ."""
    known = list(known_fields)
    known_set = set(known)
    index = defaultdict(set)
    for f in known:
        index[norm(f)].add(f)
    mapping = {i: None for i, h in enumerate(table.headers) if h.strip()}
    used, name_taken = set(), False
    for i in mapping:
        n = norm(table.headers[i])
        if n in NAME_HEADERS and not name_taken:
            mapping[i] = TARGET_NAME
            name_taken = True
            continue
        entry = registry.resolve(table.headers[i]) if registry is not None else None
        matches = index[n]
        f = entry.canonical_name if entry and entry.status == "active" else (
            next(iter(matches)) if len(matches) == 1 else None)
        if f and f not in used:
            mapping[i] = f
            used.add(f)
    for i in mapping:
        if mapping[i] is not None:
            continue
        f = (aliases or {}).get(norm(table.headers[i]))
        if registry is not None and f and f != TARGET_NAME:
            f = registry.canonical(f, active_only=True)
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
    """Báo vị trí khi nhiều cột cùng ghép vào một trường."""
    positions = {}
    for index, target in sorted(mapping.items()):
        if target is not None:
            positions.setdefault(target, []).append(column_label(index))
    return [
        f"“{'Tên hồ sơ' if target == TARGET_NAME else target}” trùng ở cột {', '.join(columns)}"
        for target, columns in positions.items() if len(columns) > 1
    ]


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
    counts = Counter(norm(table.headers[i]) for i in mapping)
    for i, t in mapping.items():
        n = norm(table.headers[i])
        if not n or counts[n] > 1:
            continue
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


def build_records(table, known_fields, mapping=None, aliases=None, *, registry=None, task=None):
    """Dựng hồ sơ từ bảng. Không truyền `mapping` thì tự ghép cột theo tên (và các cách ghép đã nhớ)."""
    if mapping is None:
        mapping = auto_mapping(table, known_fields, aliases, registry=registry)
    errors = validate_mapping(mapping)
    if errors:
        raise ValueError(". ".join(errors))
    cols = sorted(mapping)
    name_col = next((i for i in cols if mapping[i] == TARGET_NAME), None)
    colmap = {i: mapping[i] for i in cols if mapping[i] not in (None, TARGET_NAME)}
    selected = set(colmap)
    if name_col is not None:
        selected.add(name_col)
    identifier_cols = set()
    definitions = {i: registry.resolve(field) for i, field in colmap.items()} if registry is not None else {}
    for i in selected:
        header, target = norm(table.headers[i]), norm(colmap.get(i, ""))
        entry = definitions.get(i)
        if (entry and entry.effective_type == "identifier") or any(key in header or key in target for key in LEADING_ZERO_KEYS):
            identifier_cols.add(i)
    missing_headers = {i for i, header in enumerate(table.headers) if not header}
    result = ImportResult([], [(table.headers[i], f) for i, f in colmap.items()],
                          [table.headers[i] for i in cols if mapping[i] is None],
                          warnings=list(table.warnings), scope_notice=table.scope_notice,
                          mapped_columns={name: (i, table.headers[i]) for i, name in colmap.items()},
                          numeric_cells=table.numeric_cells, zero_padded_cells=table.zero_padded_cells)
    if registry is not None and registry.loaded:
        for i, entry in definitions.items():
            if entry is None or entry.status != "active":
                result.warnings.append(f"Cột “{table.headers[i]}” ghép với trường chưa chuẩn hóa: {colmap[i]}.")
    counts = Counter(norm(table.headers[i]) for i in cols)
    duplicates = tuple(dict.fromkeys(table.headers[i] for i in cols if counts[norm(table.headers[i])] > 1))
    if duplicates:
        result.warnings.append("Tiêu đề cột trùng: " + ", ".join(duplicates))
    source_lines = table.row_numbers or range(2, len(table.rows) + 2)
    if task is not None:
        task.checkpoint()
    for index, (line, row) in enumerate(zip(source_lines, table.rows, strict=True)):
        if task is not None:
            task.checkpoint()
            if index % 128 == 0:
                task.report(index, len(table.rows), "Đang đối chiếu cột và dòng dữ liệu")
        unnamed = tuple(i for i, value in enumerate(row)
                        if value and (i in missing_headers or i >= len(table.headers)))
        if unnamed:
            result.issues.append(RowIssue(line, unnamed,
                                          "Bỏ giá trị ở cột thiếu tiêu đề. Thêm tiêu đề để ghép cột."))
        bad = tuple(i for i in table.error_cells.get(line, ()) if i in selected)
        if bad:
            result.issues.append(RowIssue(line, bad, "Bỏ dòng do ô Excel báo lỗi. Hãy sửa ô rồi nhập lại."))
            continue
        numeric = tuple(i for i in table.numeric_cells.get(line, ()) if i in identifier_cols)
        if numeric:
            result.issues.append(RowIssue(line, numeric, "Ô dạng số có thể mất số 0 đầu. "
                                          "Hãy kiểm tra dữ liệu gốc và dùng định dạng Text."))
        vals = {}
        for i, field_name in colmap.items():
            value = row[i].strip() if i < len(row) else ""
            if value:
                entry = definitions.get(i)
                if entry and (message := entry.validate(value)):
                    result.issues.append(RowIssue(line, (i,), message))
                date = entry.effective_type == "date" if entry else is_date_field(field_name)
                vals[field_name] = normalize_date(value) if date else value
        if not vals:
            result.empty_rows += 1
            result.issues.append(RowIssue(line, (), "Bỏ dòng vì các cột đã ghép đều trống. "
                                                    "Hãy kiểm tra cách ghép cột."))
            continue
        name = row[name_col].strip() if name_col is not None and name_col < len(row) else ""
        if not name and registry is not None:
            name = registry.value(vals, "Họ và tên") or ""
        if not name:
            pick = next((field_name for field_name in vals if fold(field_name) in FULLNAME_KEYS), None)
            name = vals[pick] if pick else next(iter(vals.values()))
        result.records.append({"name": name, "values": vals})
        result.row_numbers.append(line)
    if task is not None:
        task.checkpoint()
        task.report(len(table.rows), len(table.rows), "Đã chuẩn bị xem trước")
    return result


# ============================================================ CHỌN DÒNG TRƯỚC KHI NHẬP
MODE_LABELS = {
    DUP_SKIP: "Bỏ qua hồ sơ trùng tên",
    DUP_UPDATE: "Cập nhật trường có trong tệp, giữ các trường còn lại",
    DUP_RENAME: "Giữ cả hai (hồ sơ mới đổi tên thành “Tên (2)”)",
}


@dataclass(frozen=True)
class IdentifierDecision:
    action: str
    name: str
    target_index: int | None = None
    reason: str = ""
    candidates: tuple[int, ...] = ()
    identifier: tuple[str, str] | None = None


class IdentifierMatching:
    """Đối chiếu mỗi mã với các vị trí hồ sơ trong bản chụp kho của màn hình xem trước."""

    def __init__(self, result, field, existing_records):
        self.result = result
        self.field = field
        self.existing = existing_records
        self.names = [record["name"] for record in existing_records]
        column, _ = result.mapped_columns[field]
        padded = {index: cells[column] for index, line in enumerate(result.row_numbers)
                  if column in (cells := result.zero_padded_cells.get(line, {}))}
        self.keys = tuple(padded.get(index, self._key(record)) for index, record in enumerate(result.records))
        self.numeric_rows = {index for index, line in enumerate(result.row_numbers)
                             if column in result.numeric_cells.get(line, ()) and index not in padded}
        indexed = {}
        for index, record in enumerate(existing_records):
            key = self._key(record)
            if key:
                indexed.setdefault(key, []).append(index)
        self.indexed = {key: tuple(indices) for key, indices in indexed.items()}
        self.choices = {}

    def _key(self, record):
        return _nfc(record["values"].get(self.field, "").strip())

    def choose(self, row, target):
        if target not in self.indexed.get(self.keys[row], ()):
            raise ValueError("Hồ sơ được chọn phải khớp mã định danh.")
        self.choices[row] = target

    def plan(self, indices):
        counts = Counter(self.keys[i] for i in indices)
        decisions = [None] * len(self.keys)
        additions = []
        for row in indices:
            key = self.keys[row]
            candidates = self.indexed.get(key, ())
            if not key:
                reason = "Thiếu mã định danh."
            elif row in self.numeric_rows:
                reason = "Mã đang ở dạng số Excel. Kiểm tra số 0 đầu và lưu mã dưới dạng văn bản."
            elif counts[key] > 1:
                reason = "Mã trùng giữa các dòng đang chọn. Chỉ chọn một dòng cho mã này."
            elif len(candidates) > 1 and row not in self.choices:
                decisions[row] = IdentifierDecision("conflict", "", reason="Có nhiều hồ sơ khớp mã. Chọn hồ sơ cần cập nhật.",
                                                    candidates=candidates)
                continue
            elif candidates:
                target = self.choices.get(row, candidates[0])
                decisions[row] = IdentifierDecision("update", self.names[target], target, candidates=candidates,
                                                    identifier=(self.field, key))
                continue
            else:
                additions.append(row)
                continue
            decisions[row] = IdentifierDecision("conflict", "", reason=reason)
        additions_plan = plan_import(self.names, [self.result.records[i] for i in additions], DUP_RENAME)
        for row, (action, name) in zip(additions, additions_plan, strict=True):
            decisions[row] = IdentifierDecision(action, name, identifier=(self.field, self.keys[row]))
        return decisions


class ImportSelection:
    """Trạng thái tick từng dòng trong bảng xem trước (không phụ thuộc giao diện)."""

    def __init__(self, records, existing_names, row_numbers=None):
        self.records = records
        self.row_numbers = row_numbers or [None] * len(records)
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

    def confirm(self, plan, revision):
        """Đóng băng chính những dòng và hành động đã hiển thị ở bản xem trước."""
        if self.counts(plan)["conflict"]:
            raise ValueError("Xử lý hoặc bỏ chọn các dòng cần đối chiếu trước khi nhập.")
        rows = []
        for record, item, line in zip(self.records, plan, self.row_numbers, strict=True):
            if item is not None:
                values = record["values"]
                if isinstance(item, IdentifierDecision):
                    action, name, index = item.action, item.name, item.target_index
                    if item.identifier:
                        field, key = item.identifier
                        values = {**values, field: key}
                else:
                    action, name = item
                    index = None
                rows.append(ImportRow(record["name"], tuple(values.items()), action, name, line, index))
        return ImportBatch(revision, tuple(rows))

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
        if isinstance(item, IdentifierDecision):
            if item.action == "conflict":
                return item.reason
            if item.action == "update":
                return f"Cập nhật “{item.name}” · hồ sơ #{item.target_index + 1}"
            return "Thêm mới" if item.action == "add" else f"Thêm mới với tên “{item.name}”"
        action, name = item
        return {"add": "Thêm mới", "skip": "Bỏ qua (trùng tên)", "update": "Cập nhật hồ sơ cùng tên",
                "rename": f"Thêm mới với tên “{name}”"}[action]

    @staticmethod
    def counts(plan):
        c = {"add": 0, "update": 0, "rename": 0, "skip": 0, "conflict": 0}
        for item in plan:
            if item is not None:
                c[item.action if isinstance(item, IdentifierDecision) else item[0]] += 1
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
        if c["conflict"]:
            parts.append(f"cần xử lý {c['conflict']}")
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


def format_row_issues(result):
    lines = []
    for issue in result.issues:
        address = f"Dòng {issue.line}"
        if issue.columns:
            address += ", cột " + ", ".join(column_label(i) for i in issue.columns)
        lines.append(f"{address} — {issue.message}")
    return "\n".join(lines)


def format_nothing(result):
    lines = ["Không có dòng nào nhập được."]
    if not result.matched:
        lines.append("Không có tên cột nào khớp với trường của biểu mẫu."
                     + (f"\nCác cột trong file: {_join(result.unmatched)}" if result.unmatched else ""))
    lines.append("\nGợi ý: bấm “Tạo file Excel mẫu” để có đúng tên cột, điền dữ liệu rồi nhập lại.")
    if result.scope_notice:
        lines.append(result.scope_notice)
    lines += ["⚠ " + w for w in result.warnings]
    return "\n".join(lines)


def format_outcome(result, outcome):
    lines = []
    if outcome["added"]:
        lines.append(f"Đã thêm {outcome['added']} hồ sơ mới.")
    if outcome["updated"]:
        count = len(set(outcome["updated_indices"]))
        lines.append(f"Đã áp dụng {outcome['updated']} dòng cập nhật cho {count} hồ sơ.")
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
    if result.issues:
        lines.append(f"Báo cáo có {len(result.issues)} mục theo dòng/cột.")
    if outcome.get("backup_path"):
        lines.append(f"Bản sao trước khi nhập: {outcome['backup_path']}")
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
