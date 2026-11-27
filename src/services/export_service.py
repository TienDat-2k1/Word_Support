"""Xuất các biểu mẫu đã chọn ra file Word (không phụ thuộc giao diện)."""
from src.services.template_service import tpl_path, tpl_title
from src.services.word_service import fill_template
from src.utils.file_utils import unique_path


def export_documents(names, values, rec_name, out_dir):
    """Trả về (danh sách file đã xuất, danh sách lỗi)."""
    done, errors = [], []
    for n in names:
        out = unique_path(out_dir, f"{tpl_title(n)} - {rec_name}.docx")
        try:
            fill_template(tpl_path(n), values, out)
            done.append(out)
        except Exception as e:
            errors.append(f"{n}: {e}")
    return done, errors
