"""Kiểm tra và xuất từng biểu mẫu Word, giữ kết quả độc lập theo mẫu."""
from dataclasses import dataclass

from src.services.template_service import inspect_named_template, tpl_path, tpl_title
from src.services.template_validation_service import check_values, inspect_document
from src.services.word_service import fill_document, open_document
from src.utils.file_utils import reserve_path, safe_filename, staged_file


@dataclass(frozen=True)
class ExportResult:
    name: str
    path: str | None = None
    error: str | None = None
    stopped: bool = False


def check_export(names, values, *, task=None):
    names = list(names)
    reports = {}
    for name in names:
        if task is not None:
            task.checkpoint()
            task.report(len(reports), len(names), f"Đang kiểm tra {name}")
        reports[name] = check_values(inspect_named_template(name), values)
    if task is not None:
        task.checkpoint()
        task.report(len(reports), len(names), "Đã kiểm tra biểu mẫu")
    return reports


def _export_one(name, values, rec_name, out_dir, approved_missing):
    try:
        doc = open_document(tpl_path(name))
        report = check_values(inspect_document(doc), values)
        if report.errors:
            reason = "\n".join(f"{issue.location} — {issue.message}" for issue in report.errors)
            return ExportResult(name, error=reason)
        if approved_missing is not None:
            unapproved = [field for field in report.missing
                          if field not in approved_missing.get(name, ())]
            if unapproved:
                return ExportResult(
                    name, error="Chưa xác nhận để trống các trường " + ", ".join(unapproved) + ".",
                )
        title = safe_filename(tpl_title(name))[:55]
        record = safe_filename(rec_name)[:55]
        with reserve_path(out_dir, f"{title} - {record}.docx") as out:
            with staged_file(out) as staging:
                fill_document(doc, values, staging)
        return ExportResult(name, path=str(out))
    except Exception as exc:
        return ExportResult(name, error=f"Không thể xuất mẫu. {exc}")


def export_batch(names, values, rec_name, out_dir, approved_missing, *, task=None):
    """Chỉ dừng giữa hai tệp. Mỗi mẫu có kết quả đúng với phần đã xử lý."""
    names = list(names)
    results = []
    for index, name in enumerate(names):
        if task is not None:
            if task.stop_requested:
                results.extend(ExportResult(pending, stopped=True) for pending in names[index:])
                break
            task.report(index, len(names), f"Đang xuất {name}")
        results.append(_export_one(name, values, rec_name, out_dir, approved_missing))
        if task is not None:
            task.report(index + 1, len(names), f"Đã xử lý {index + 1}/{len(names)} mẫu")
    return results


def export_documents(names, values, rec_name, out_dir):
    """Trả về (danh sách đường dẫn, danh sách lỗi) cho bên gọi cũ."""
    results = export_batch(names, values, rec_name, out_dir, approved_missing=None)
    return ([row.path for row in results if row.path],
            [f"{row.name}: {row.error}" for row in results if row.error])
