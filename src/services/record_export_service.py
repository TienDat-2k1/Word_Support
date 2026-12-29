"""Xuất ảnh chụp kho hồ sơ sang một trang tính Excel."""
import re
from collections import Counter
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from src.services.storage_service import Store
from src.services.xlsx_service import XlsxError
from src.utils.file_utils import staged_file

MAX_ROWS = 1_048_576
MAX_COLS = 16_384
MAX_TEXT = 32_767
_IDENTIFIERS = ("id", "record_id")
_TIMESTAMPS = (("Ngày tạo", "created_at"), ("Ngày cập nhật", "updated_at"))
_METADATA_KEYS = (*_IDENTIFIERS, *(key for _, key in _TIMESTAMPS))
_INVALID_XML = re.compile(r"[\ud800-\udfff\ufffe\uffff]")


def export_saved_records(source, destination, *, registry=None, task=None):
    if Path(source).resolve() == Path(destination).resolve():
        raise XlsxError("Tệp Excel đích trùng với tệp dữ liệu hồ sơ.")
    if Path(destination).suffix.lower() != ".xlsx":
        raise XlsxError("Tệp xuất hồ sơ cần có đuôi .xlsx.")
    if task is not None:
        task.checkpoint()
        task.report(0, None, "Đang đọc kho hồ sơ…")
    store = Store(source)
    if store.load_error:
        raise XlsxError("Không đọc được kho hồ sơ. Kiểm tra tệp dữ liệu trước khi xuất.")
    return export_all_records(store.records, destination, registry=registry, task=task)


def _cell(sheet, value, row, column, style):
    if value is None or value == "":
        return None
    if isinstance(value, str):
        if len(value) > MAX_TEXT or (
            len(value) > MAX_TEXT // 2
            and len(value.encode("utf-16-le", errors="surrogatepass")) // 2 > MAX_TEXT
        ) or value.replace("\r\n", "\n").replace("\r", "\n").count("\n") > 253:
            raise XlsxError(f"Ô {get_column_letter(column)}{row} vượt giới hạn độ dài hoặc số dòng của Excel.")
        if ILLEGAL_CHARACTERS_RE.search(value) or _INVALID_XML.search(value):
            raise XlsxError(f"Ô {get_column_letter(column)}{row} có ký tự Excel không hỗ trợ.")
    cell = WriteOnlyCell(sheet, value)
    if isinstance(value, str):
        cell.data_type = "s"
        cell.number_format = "@"
    cell.alignment = style
    return cell


def export_all_records(records, destination, *, registry=None, task=None):
    if len(records) >= MAX_ROWS:
        raise XlsxError(f"Một trang Excel chỉ chứa tối đa {MAX_ROWS - 1:,} hồ sơ và một dòng tiêu đề.")
    if task is not None:
        task.report(0, None, "Đang tổng hợp các trường đã lưu…")
    counts, metadata = Counter(), set()
    for record in records:
        if task is not None:
            task.checkpoint()
        counts.update(record["values"].keys())
        metadata.update(record.keys() & _METADATA_KEYS)

    # Counter giữ thứ tự xuất hiện. Đặt các trường chung trước những trường ít gặp hơn.
    fields = sorted(counts, key=lambda key: counts[key] != len(records))
    if registry is not None:
        positions = {entry.field_id: entry.sort_order for entry in registry.active}

        def order(name):
            entry = registry.resolve(name)
            return positions.get(entry.field_id, len(positions)) if entry else len(positions)

        fields.sort(key=order)
    identifiers = [(label, key) for label, key in zip(("Mã hồ sơ", "Mã hồ sơ phụ"), _IDENTIFIERS)
                   if key in metadata]
    if len(identifiers) == 1:
        identifiers[0] = ("Mã hồ sơ", identifiers[0][1])
    timestamps = [(label, key) for label, key in _TIMESTAMPS if key in metadata]
    occupied = {"stt", "tên hồ sơ"}

    def header(label):
        result = label
        index = 2
        while result.casefold() in occupied:
            result = f"{label} ({index})"
            index += 1
        occupied.add(result.casefold())
        return result

    field_headers = [header(field) for field in fields]
    headers = ["STT", *(header(label) for label, _ in identifiers), "Tên hồ sơ",
               *field_headers, *(header(label) for label, _ in timestamps)]
    if len(headers) > MAX_COLS:
        raise XlsxError(f"Số cột vượt giới hạn {MAX_COLS:,} cột của Excel.")

    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("Hồ sơ")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(records) + 1}"
    wrap = Alignment(vertical="top", wrap_text=True)
    heading_fill = PatternFill("solid", fgColor="264D70")
    heading_font = Font(bold=True, color="FFFFFF")
    try:
        cells = []
        for column, label in enumerate(headers, 1):
            width = 8 if column == 1 else min(55, max(24, len(label) + 5))
            sheet.column_dimensions[get_column_letter(column)].width = width
            cell = _cell(sheet, label, 1, column, wrap)
            if cell is not None:
                cell.fill = heading_fill
                cell.font = heading_font
            cells.append(cell)
        sheet.append(cells)
        for index, record in enumerate(records, 1):
            if task is not None:
                task.checkpoint()
            values = record["values"]
            row = [index, *(_metadata(record, key) for _, key in identifiers), record["name"],
                   *(values.get(field) for field in fields), *(_metadata(record, key) for _, key in timestamps)]
            sheet.append([_cell(sheet, value, index + 1, column, wrap) for column, value in enumerate(row, 1)])
            if task is not None and (index % 100 == 0 or index == len(records)):
                task.report(index, len(records), f"Đã ghi {index:,}/{len(records):,} hồ sơ")

        with staged_file(destination) as staging:
            if task is not None:
                task.checkpoint()
                task.report(len(records), None, "Đang hoàn tất tệp Excel…")
            workbook.save(staging)
            if task is not None:
                task.checkpoint()
    finally:
        # openpyxl chỉ tự xóa XML tạm của worksheet sau khi ghi được ZIP.
        try:
            if sheet._writer is not None and Path(sheet._writer.out).exists():
                try:
                    if not sheet.closed:
                        sheet.close()
                finally:
                    sheet._writer.cleanup()
        finally:
            workbook.close()
    return len(records), len(fields)


def _metadata(record, key):
    value = record.get(key)
    return None if value is None else str(value)
