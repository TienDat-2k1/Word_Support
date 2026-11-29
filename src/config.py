"""Cấu hình chung: đường dẫn, tiêu đề, quy ước thẻ."""
import os
import re
import sys

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    # config.py nằm trong src/ -> đi lên 2 cấp để ra thư mục gốc dự án
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

WORK_DIR = os.path.abspath(os.environ.get("WORD_SUPPORT_HOME") or BASE_DIR)
TEMPLATE_DIR = os.path.join(WORK_DIR, "Templates")
DATA_FILE = os.path.join(WORK_DIR, "data.json")

APP_TITLE = "Phần mềm điền biểu mẫu Word"

# Thẻ trong file Word:  {{Họ và tên}}
TAG = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
AUTO_KEYS = {"today", "day", "month", "year"}  # tự điền, không cần nhập

# Trường nào có tên chứa một trong các từ khóa này sẽ được coi là TRƯỜNG NGÀY:
#   - tự chuẩn hóa 11/2/2026 -> 11/02/2026
#   - tách được {{Tên trường|ngày}}  {{Tên trường|tháng}}  {{Tên trường|năm}}
# Viết KHÔNG DẤU, CHỮ THƯỜNG. Muốn thêm trường như "Sinh nhật", "Hạn thẻ" thì thêm vào đây.
DATE_KEYWORDS = ("ngay",)
