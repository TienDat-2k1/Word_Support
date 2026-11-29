"""Cấu hình chung: đường dẫn, tiêu đề, quy ước thẻ."""
import os
import re
import sys
from pathlib import Path

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    # config.py nằm trong src/ -> đi lên 2 cấp để ra thư mục gốc dự án
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DATA_FILENAME = "data.json"
LEGACY_DATA_FILENAME = "du_lieu.json"
TEMPLATE_FOLDER = "Templates"


def resolve_work_dir(base_dir, env=None):
    env = os.environ if env is None else env
    if env.get("WORD_SUPPORT_HOME"):
        return Path(env["WORD_SUPPORT_HOME"]).expanduser().resolve()
    portable = Path(base_dir)
    if any((portable / name).exists() for name in
           (DATA_FILENAME, LEGACY_DATA_FILENAME, TEMPLATE_FOLDER)):
        return portable.resolve()
    local_data = env.get("LOCALAPPDATA")
    if local_data:
        return Path(local_data) / "WordSupport"
    base = Path.home() / ("AppData/Local" if os.name == "nt" else ".local/share")
    return base / "WordSupport"


WORK_DIR = str(resolve_work_dir(BASE_DIR))
TEMPLATE_DIR = os.path.join(WORK_DIR, TEMPLATE_FOLDER)
DATA_FILE = os.path.join(WORK_DIR, DATA_FILENAME)

APP_TITLE = "Phần mềm điền biểu mẫu Word"

# Thẻ trong file Word:  {{Họ và tên}}
TAG = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
AUTO_KEYS = {"today", "day", "month", "year"}  # tự điền, không cần nhập

# Trường nào có tên chứa một trong các từ khóa này sẽ được coi là TRƯỜNG NGÀY:
#   - tự chuẩn hóa 11/2/2026 -> 11/02/2026
#   - tách được {{Tên trường|ngày}}  {{Tên trường|tháng}}  {{Tên trường|năm}}
# Viết KHÔNG DẤU, CHỮ THƯỜNG. Muốn thêm trường như "Sinh nhật", "Hạn thẻ" thì thêm vào đây.
DATE_KEYWORDS = ("ngay",)
