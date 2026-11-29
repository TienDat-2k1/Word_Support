"""Xuất các biểu mẫu đã chọn ra file Word (không phụ thuộc giao diện)."""
from src.services.template_service import tpl_path, tpl_title
from src.services.word_service import fill_template
from src.utils.file_utils import reserve_path, safe_filename, staged_file


def export_documents(names, values, rec_name, out_dir):
    """Trả về (danh sách file đã xuất, danh sách lỗi)."""
    done, errors = [], []
    for n in names:
        try:
            source = tpl_path(n)
            title = safe_filename(tpl_title(n))[:55]
            record = safe_filename(rec_name)[:55]
            with reserve_path(out_dir, f"{title} - {record}.docx") as out:
                with staged_file(out) as staging:
                    fill_template(source, values, staging)
            done.append(str(out))
        except Exception as e:
            errors.append(f"{n}: {e}")
    return done, errors
