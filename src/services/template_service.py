"""Quản lý thư mục biểu mẫu và các nhóm (thư mục con của templates/)."""
import os

from src.config import TEMPLATE_DIR


def _docx_in(folder):
    return sorted(f for f in os.listdir(folder)
                  if f.lower().endswith(".docx") and not f.startswith("~$"))


def _group_dirs():
    return sorted(d for d in os.listdir(TEMPLATE_DIR)
                  if os.path.isdir(os.path.join(TEMPLATE_DIR, d)) and not d.startswith((".", "_")))


def list_templates():
    """Đường dẫn tương đối: 'Tên.docx' (không nhóm) hoặc 'Nhóm/Tên.docx'."""
    os.makedirs(TEMPLATE_DIR, exist_ok=True)
    out = _docx_in(TEMPLATE_DIR)
    for g in _group_dirs():
        out += [f"{g}/{f}" for f in _docx_in(os.path.join(TEMPLATE_DIR, g))]
    return out


def legacy_docs():
    """File .doc (Word cũ) nằm sẵn trong thư mục mẫu."""
    os.makedirs(TEMPLATE_DIR, exist_ok=True)
    out = []
    for folder in [TEMPLATE_DIR] + [os.path.join(TEMPLATE_DIR, g) for g in _group_dirs()]:
        out += [f for f in os.listdir(folder)
                if f.lower().endswith(".doc") and not f.startswith("~$")]
    return out


def tpl_path(rel):
    return os.path.join(TEMPLATE_DIR, *rel.split("/"))


def tpl_group(rel):
    return rel.split("/")[0] if "/" in rel else ""


def tpl_title(rel):
    return os.path.splitext(rel.split("/")[-1])[0]


def all_groups():
    return _group_dirs() if os.path.isdir(TEMPLATE_DIR) else []
