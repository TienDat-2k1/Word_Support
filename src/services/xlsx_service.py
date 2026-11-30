"""Xuất các trường đã sửa về đúng tọa độ trong tệp Excel đã nhập."""
import math
import shutil
import warnings
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import IllegalCharacterError

from src.services.import_service import _cell_text
from src.utils.file_utils import file_digest, reserve_path, staged_file, validate_office_archive, write_lock


class XlsxError(RuntimeError):
    """Không thể cập nhật tệp Excel theo thông tin đã nhập."""


@dataclass(frozen=True)
class XlsxChange:
    name: str
    sheet: str
    row: int
    column: int
    before: str
    after: str

    @property
    def address(self):
        return f"{get_column_letter(self.column)}{self.row}"


@dataclass(frozen=True)
class XlsxPlan:
    path: Path
    origin: str
    revision: str
    changes: tuple[XlsxChange, ...]
    skipped: tuple[str, ...]


def _source_changed():
    return XlsxError("Tệp Excel nguồn đã thay đổi. Hãy đối chiếu với bản đã nhập trước khi ghi. "
                     "Nếu cần nhập lại, hãy giữ riêng các chỉnh sửa trong hồ sơ.")


@contextmanager
def _open_workbook(path, check_revision):
    unsupported = ("xl/activex/", "xl/ctrlprops/", "xl/drawings/", "xl/embeddings/",
                   "xl/slicer", "xl/pivot", "xl/vba", "customxml/", "_xmlsignatures/")
    with path.open("rb") as stream:
        try:
            validate_office_archive(stream)
            revision = file_digest(stream)
            check_revision(revision)
            with ZipFile(stream) as archive:
                if any(name.lower().startswith(unsupported) for name in archive.namelist()):
                    raise XlsxError("Tệp Excel chứa đối tượng nâng cao có thể bị mất khi lưu. "
                                    "Hãy dùng tệp .xlsx dạng bảng thông thường.")
            stream.seek(0)
            with warnings.catch_warnings(record=True) as captured:
                warnings.simplefilter("always", UserWarning)
                workbook = load_workbook(stream, rich_text=True)
        except (BadZipFile, ValueError, KeyError) as exc:
            raise XlsxError(f"Không đọc được cấu trúc tệp Excel: {exc}") from exc
        try:
            if any(issubclass(item.category, UserWarning) for item in captured):
                raise XlsxError("Tệp Excel có thành phần mà thư viện ghi Excel có thể làm mất.")
            if file_digest(stream) != revision:
                raise _source_changed()
            yield workbook, revision
        finally:
            workbook.close()


def prepare_xlsx_export(store, source, *, task=None):
    """Lập danh sách các ô sẽ đổi cho những hồ sơ đã lưu cùng nguồn."""
    path, origin = Path(source["path"]), source["revision"]

    def check_revision(revision):
        if store.xlsx_origin(source["path"], revision) != origin:
            raise _source_changed()

    changes, skipped, seen = [], [], set()
    with _open_workbook(path, check_revision) as (workbook, revision):
        for record in store.records:
            if task:
                task.checkpoint()
            link = record.get("xlsx_source")
            if not link or link["path"] != source["path"] or link["revision"] != origin:
                continue
            sheet = workbook[link["sheet"]]
            for field in link["edited"]:
                column = link["columns"][field]
                cell = sheet.cell(link["row"], column)
                new = record["values"].get(field, "") if field else record["name"]
                old = _cell_text(cell.value)
                if old == new:
                    continue
                address = f"{sheet.title}!{get_column_letter(column)}{link['row']}"
                if isinstance(cell, MergedCell) or (sheet.protection.sheet and cell.protection.locked):
                    skipped.append(f"{address} · ô gộp hoặc bị khóa")
                    continue
                if cell.data_type == "f":
                    skipped.append(f"{address} · ô công thức")
                    continue
                key = (sheet.title, link["row"], column)
                if key in seen:
                    raise XlsxError(f"Nhiều hồ sơ trỏ tới ô {address}. Hãy đối chiếu lại nguồn.")
                seen.add(key)
                changes.append(XlsxChange(record["name"], *key, old, new))
    changes.sort(key=lambda item: (item.sheet, item.row, item.column))
    if task is not None:
        task.checkpoint()
    return XlsxPlan(path, origin, revision, tuple(changes), tuple(skipped))


def _write_cell(cell, text):
    if not text:
        cell.value = None
        return
    if len(text) > 32767:
        raise XlsxError(f"Nội dung ô {cell.coordinate} vượt quá 32.767 ký tự.")
    old = cell.value
    try:
        if isinstance(old, datetime):
            cell.value = datetime.combine(datetime.strptime(text, "%d/%m/%Y").date(), old.time())
            return
        if isinstance(old, date):
            cell.value = datetime.strptime(text, "%d/%m/%Y").date()
            return
        if isinstance(old, time):
            cell.value = time.fromisoformat(text)
            return
        if isinstance(old, bool) and text in ("True", "False"):
            cell.value = text == "True"
            return
        if type(old) in (int, float):
            number = float(text)
            if math.isfinite(number) and _cell_text(number) == text:
                cell.value = number
                return
    except (ValueError, OverflowError):
        pass
    try:
        cell.value = text
    except IllegalCharacterError as exc:
        raise XlsxError(f"Ô {cell.coordinate} có ký tự Excel không hỗ trợ.") from exc
    cell.data_type = "s"


def write_xlsx_export(store, plan, destination, overwrite, *, task=None):
    """Ghi đúng bản xem trước. Trả về đường dẫn bản sao lưu khi ghi vào nguồn."""
    if task is not None:
        task.checkpoint()
    if not plan.changes:
        raise XlsxError("Chưa có ô nào cần cập nhật.")
    destination = Path(destination).resolve()
    if destination.suffix.lower() != ".xlsx":
        raise XlsxError("Chọn đường dẫn có đuôi .xlsx.")
    same_file = destination == plan.path or (destination.exists() and destination.samefile(plan.path))
    if (overwrite and destination != plan.path) or (not overwrite and same_file):
        raise XlsxError("Chọn đường dẫn khác để lưu bản sao.")

    def check_revision(revision):
        if revision != plan.revision:
            raise _source_changed()

    if overwrite:
        with write_lock(plan.path):
            return _write_export(store, plan, destination, check_revision, overwrite, task)
    return _write_export(store, plan, destination, check_revision, overwrite, task)


def _write_export(store, plan, destination, check_revision, overwrite, task):
    backup = None
    with staged_file(destination) as staging:
        with _open_workbook(plan.path, check_revision) as (workbook, _):
            total = len(plan.changes)
            for index, item in enumerate(plan.changes):
                if task is not None:
                    task.checkpoint()
                    if index % 128 == 0:
                        task.report(index, total, f"Đang cập nhật ô {index + 1}/{total}")
                _write_cell(workbook[item.sheet].cell(item.row, item.column), item.after)
            if task is not None:
                task.checkpoint()
                task.report(total, total, "Đang tạo tệp Excel…")
            workbook.save(staging)

        if task is not None:
            task.checkpoint()
        if overwrite:
            with reserve_path(plan.path.parent, f"{plan.path.stem}.truoc-khi-cap-nhat.xlsx") as backup:
                with staged_file(backup) as backup_stage:
                    with plan.path.open("rb") as source, backup_stage.open("wb") as saved:
                        shutil.copyfileobj(source, saved)
                    with backup_stage.open("rb") as saved:
                        check_revision(file_digest(saved))
            with staging.open("rb") as saved:
                after = file_digest(saved)
            store.register_xlsx_writeback(str(plan.path), plan.origin, plan.revision, after)

        with plan.path.open("rb") as source:
            check_revision(file_digest(source))
    return backup
