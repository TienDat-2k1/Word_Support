"""Kiểm tra và xuất từng biểu mẫu Word, giữ kết quả độc lập theo mẫu."""
import logging
from dataclasses import dataclass
from functools import partial

from src.services.multi_record_service import declared_for_export
from src.services.placeholder_service import VariableResolver
from src.services.template_service import inspect_named_template, tpl_folder, tpl_path, tpl_title
from src.services.template_validation_service import check_values, inspect_document, unreadable_report
from src.services.word_service import TemplateRevisionChanged, fill_document, open_versioned_document
from src.utils.file_utils import file_error_message, reserve_path, safe_filename, staged_file

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class ExportResult:
    name: str
    path: str | None = None
    error: str | None = None
    stopped: bool = False
    missing: tuple[str, ...] = ()
    template_digest: str = ""


def check_export(names, values, required_fields=None, cache=None, *, today=None, declared=(),
                 record_bindings=None, allow_shared=(), preview_sources=False, registry=None,
                 form_validation=None, task=None):
    names = list(names)
    required_fields = required_fields or {}
    declared = declared_for_export(declared, required_fields)
    resolver = VariableResolver(values, today, declared, registry=registry)
    record_bindings = record_bindings or {}
    allow_shared = frozenset(allow_shared)
    root = None
    reports = {}
    for index, name in enumerate(names):
        if task is not None:
            task.checkpoint()
            task.report(index, len(names), f"Đang kiểm tra mẫu {index + 1}/{len(names)}")
        if cache is None:
            report = inspect_named_template(name)
        else:
            if index == 0:
                try:
                    root = tpl_folder()
                except OSError:
                    # Each failed path still gets its own report.
                    pass
            report = inspect_named_template(name, cache, root=root)
        scoped = resolver.for_records(record_bindings[name]) if name in record_bindings else resolver
        reports[name] = check_values(report, values, required_fields.get(name, ()),
                                     resolver=scoped, allow_shared=name in allow_shared, preview_sources=preview_sources,
                                     form_check=partial(form_validation.word, name) if form_validation else None)
    if task is not None:
        task.checkpoint()
        task.report(len(names), len(names), "Đã kiểm tra biểu mẫu")
    return reports


def _export_one(name, values, rec_name, out_dir, approved_missing, required, resolver, allow_shared, expected_digest,
                form_check):
    try:
        doc, digest = open_versioned_document(tpl_path(name), expected_digest)
    except TemplateRevisionChanged:
        return ExportResult(name, error="Biểu mẫu đã thay đổi trong lúc xuất. Đóng hộp thoại và chọn Xuất Word để kiểm tra lại.")
    except Exception as exc:
        return ExportResult(name, error=unreadable_report(exc).errors[0].message)
    missing = ()
    try:
        plans = []
        report = inspect_document(doc, plans=plans, declared=resolver.declared)
        report = check_values(report, values, required, resolver=resolver, allow_shared=allow_shared,
                              form_check=form_check)
        missing = report.missing
        errors = report.errors + report.required_issues
        if errors:
            reason = "\n".join(f"{issue.location} — {issue.message}" for issue in errors)
            return ExportResult(name, error=reason, missing=missing)
        if approved_missing is not None:
            unapproved = [field for field in missing
                          if field not in approved_missing.get(name, ())]
            if unapproved:
                return ExportResult(
                    name, error="Chưa xác nhận để trống các trường " + ", ".join(unapproved) + ".",
                    missing=missing,
                )
        title = safe_filename(tpl_title(name))[:55]
        record = safe_filename(rec_name)[:55]
        with reserve_path(out_dir, f"{title} - {record}.docx") as out:
            with staged_file(out) as staging:
                fill_document(doc, values, staging, plans=plans, report=report, resolver=resolver)
        return ExportResult(name, path=str(out), missing=missing, template_digest=digest)
    except OSError as exc:
        logger.warning("Không thể ghi tài liệu Word (%s)", type(exc).__name__)
        return ExportResult(name, error="Không ghi được tệp Word. " + file_error_message(exc), missing=missing)
    except Exception as exc:
        logger.warning("Không thể ghi tài liệu Word (%s)", type(exc).__name__)
        return ExportResult(name, error="Không thể xuất mẫu. Kiểm tra tệp Word, quyền ghi và dung lượng thư mục đích.",
                            missing=missing)


def export_batch(names, values, rec_name, out_dir, approved_missing, required_fields=None, *, today=None, declared=(),
                 record_bindings=None, allow_shared=(), template_versions=None, registry=None,
                 form_validation=None, task=None):
    """Chỉ dừng giữa hai tệp. Mỗi mẫu có kết quả đúng với phần đã xử lý."""
    names = list(names)
    results = []
    required_fields = required_fields or {}
    declared = declared_for_export(declared, required_fields)
    resolver = VariableResolver(values, today, declared, registry=registry)
    record_bindings = record_bindings or {}
    allow_shared = frozenset(allow_shared)
    template_versions = template_versions or {}
    for index, name in enumerate(names):
        if task is not None:
            if task.stop_requested:
                results.extend(ExportResult(pending, stopped=True) for pending in names[index:])
                break
            task.report(index, len(names), f"Đang xuất mẫu {index + 1}/{len(names)}")
        scoped = resolver.for_records(record_bindings[name]) if name in record_bindings else resolver
        results.append(_export_one(name, values, rec_name, out_dir, approved_missing,
                                   required_fields.get(name, ()), scoped, name in allow_shared,
                                   template_versions.get(name),
                                   partial(form_validation.word, name) if form_validation else None))
        if task is not None:
            task.report(index + 1, len(names), f"Đã xử lý {index + 1}/{len(names)} mẫu")
    logger.info("Xuất Word hoàn tất: đã ghi %d, lỗi %d, đã dừng %d",
                sum(row.path is not None for row in results),
                sum(row.error is not None for row in results), sum(row.stopped for row in results))
    return results


def export_documents(names, values, rec_name, out_dir):
    """Trả về (danh sách đường dẫn, danh sách lỗi) cho bên gọi cũ."""
    results = export_batch(names, values, rec_name, out_dir, approved_missing=None)
    return ([row.path for row in results if row.path],
            [f"{row.name}: {row.error}" for row in results if row.error])
