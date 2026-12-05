"""Khởi chạy Word Support bằng PySide6."""
import argparse
import logging
import os
import sys
from pathlib import Path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workspace", type=Path, help="Thư mục chứa hồ sơ và biểu mẫu.")
    parser.add_argument("--verbose", action="store_true", help="Ghi thông tin chẩn đoán.")
    parser.add_argument("--diagnostics", type=Path, help="Ghi báo cáo kiểm tra runtime vào tệp JSON mới rồi thoát.")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO if args.verbose else logging.WARNING,
                        format="%(levelname)s %(name)s %(message)s")
    if args.workspace is not None:
        os.environ["WORD_SUPPORT_HOME"] = str(args.workspace.expanduser().resolve())

    try:
        from src.ui_pyside.window import run_gui
    except (ImportError, OSError) as exc:
        if getattr(sys, "frozen", False) and sys.platform == "win32":
            from ctypes import WinDLL

            WinDLL("user32").MessageBoxW(
                None, "Không tải được thư viện giao diện. Giải nén lại toàn bộ gói Portable "
                "và giữ thư mục _internal cạnh Word_Support.exe.\n\n" + str(exc),
                "Không khởi động được Word Support", 0x10,
            )
            return 1
        if isinstance(exc, ModuleNotFoundError) and exc.name == "PySide6":
            parser.exit(1, "Cài phụ thuộc bằng pip install -r requirements.txt.\n")
        raise
    return run_gui(args.verbose, args.diagnostics.resolve() if args.diagnostics else None)


if __name__ == "__main__":
    raise SystemExit(main())
