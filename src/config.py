"""Cấu hình chung: đường dẫn, tiêu đề, quy ước thẻ."""
import os
import re
import sys
from pathlib import Path
from tempfile import TemporaryFile

FROZEN = getattr(sys, "frozen", False)
BASE_DIR = Path(sys.executable).resolve().parent if FROZEN else Path(__file__).resolve().parents[1]

DATA_FILENAME = "data.json"
LEGACY_DATA_FILENAME = "du_lieu.json"
TEMPLATE_FOLDER = "Templates"


def resolve_work_dir(base_dir, env=None, *, portable=False):
    env = os.environ if env is None else env
    if env.get("WORD_SUPPORT_HOME"):
        return Path(env["WORD_SUPPORT_HOME"]).expanduser().resolve()
    base_dir = Path(base_dir).resolve()
    if portable or any((base_dir / name).exists() for name in
                       (DATA_FILENAME, LEGACY_DATA_FILENAME, TEMPLATE_FOLDER)):
        return base_dir
    local_data = env.get("LOCALAPPDATA")
    if local_data:
        return Path(local_data) / "WordSupport"
    base = Path.home() / ("AppData/Local" if os.name == "nt" else ".local/share")
    return base / "WordSupport"


WORK_DIR = resolve_work_dir(BASE_DIR, portable=FROZEN)
TEMPLATE_DIR = WORK_DIR / TEMPLATE_FOLDER
DATA_FILE = WORK_DIR / DATA_FILENAME
OUTPUT_DIR = WORK_DIR / "Output"
BACKUP_DIR = WORK_DIR / "Backups"
LOGS_DIR = WORK_DIR / "Logs"


def prepare_workspace():
    """Tạo thư mục runtime và thử ghi mà không đụng tới dữ liệu hiện có."""
    created_templates = not TEMPLATE_DIR.is_dir()
    for folder in (WORK_DIR, TEMPLATE_DIR, OUTPUT_DIR, BACKUP_DIR, LOGS_DIR):
        try:
            folder.mkdir(parents=True, exist_ok=True)
            with TemporaryFile(dir=folder):
                pass
        except OSError as exc:
            raise OSError(exc.errno, exc.strerror or str(exc), str(folder)) from exc
    return created_templates

# Thẻ trong file Word:  {{Họ và tên}}
TAG = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
AUTO_KEYS = {"today", "day", "month", "year"}  # tự điền, không cần nhập

# Trường nào có tên chứa một trong các từ khóa này sẽ được coi là TRƯỜNG NGÀY:
#   - tự chuẩn hóa 11/2/2026 -> 11/02/2026
#   - tách được {{Tên trường|ngày}}  {{Tên trường|tháng}}  {{Tên trường|năm}}
# Viết KHÔNG DẤU, CHỮ THƯỜNG. Muốn thêm trường như "Sinh nhật", "Hạn thẻ" thì thêm vào đây.
DATE_KEYWORDS = ("ngay",)
