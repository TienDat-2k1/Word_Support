"""Chuyển đổi, kiểm tra và ghi biểu mẫu Word theo lô."""
import logging
import shutil
from contextlib import nullcontext
from dataclasses import dataclass, field
from pathlib import Path

from src.services.converter_service import convert_doc_to_docx
from src.services.template_service import legacy_tpl_path, scan_pending_legacy_templates, tpl_path
from src.services.template_validation_service import inspect_template
from src.utils.file_utils import file_error_message, reserve_path, staged_file

logger = logging.getLogger(__name__)


@dataclass
class TemplateImportResult:
    added: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    stopped: int = 0


def _inspect_readable(path):
    report = inspect_template(path)
    if not report.readable:
        raise ValueError(report.errors[0].message)
    return report


def _copy_checked(source, target, overwrite):
    target.parent.mkdir(parents=True, exist_ok=True)
    exists = target.exists()
    if exists and target.samefile(source):
        return _inspect_readable(source)
    destination = nullcontext(target) if overwrite and exists else reserve_path(target.parent, target.name)
    # Khi kiểm tra thất bại, giữ nguyên mẫu đích và giải phóng tên mới nếu đã dành.
    with destination as reserved:
        if reserved.name != target.name:
            raise FileExistsError("Đã có mẫu cùng tên. Hãy làm mới rồi thử lại.")
        with staged_file(reserved) as staging:
            shutil.copyfile(source, staging)
            report = _inspect_readable(staging)
    return report


def add_template_batch(jobs, *, task=None):
    result = TemplateImportResult()
    total = len(jobs)
    for index, (source, name, overwrite) in enumerate(jobs):
        if task is not None:
            if task.stop_requested:
                result.stopped = total - index
                break
            task.report(index, total, f"Đang thêm mẫu {index + 1}/{total}")
        temporary = None
        try:
            if source.suffix.lower() == ".doc":
                if task is not None:
                    task.report(index, None, f"Đang chuyển DOC sang DOCX ({index + 1}/{total})\n{source.name}")
                source = Path(convert_doc_to_docx(source))
                temporary = source.parent
                if task is not None:
                    task.report(index, total, f"Đang kiểm tra và lưu mẫu {index + 1}/{total}")
            report = _copy_checked(source, tpl_path(name), overwrite)
            result.added.append(name)
            if report.issues:
                result.warnings.append(name)
        except (OSError, RuntimeError, ValueError) as exc:
            logger.warning("Không thêm được biểu mẫu Word (%s)", type(exc).__name__)
            result.errors.append(f"{name} · {file_error_message(exc)}")
        finally:
            if temporary is not None:
                shutil.rmtree(temporary, ignore_errors=True)
        if task is not None:
            task.report(index + 1, total, f"Đã xử lý {index + 1}/{total} mẫu")
    return result


def sync_legacy_templates(*, task=None):
    jobs, errors = [], []
    for name, target in scan_pending_legacy_templates(task=task):
        if task is not None:
            task.checkpoint()
        try:
            jobs.append((legacy_tpl_path(name), target, False))
        except (OSError, ValueError) as exc:
            errors.append(f"{name} · {file_error_message(exc)}")
    result = add_template_batch(jobs, task=task)
    result.errors[:0] = errors
    return result
