"""Khởi chạy Word Support bằng PySide6."""
import argparse
import os
from pathlib import Path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workspace", type=Path, help="Thư mục chứa hồ sơ và biểu mẫu.")
    args = parser.parse_args()
    if args.workspace is not None:
        os.environ["WORD_SUPPORT_HOME"] = str(args.workspace.expanduser().resolve())

    try:
        from src.ui_pyside.window import run_gui
    except ModuleNotFoundError as exc:
        if exc.name == "PySide6":
            parser.exit(1, "Cài phụ thuộc bằng pip install -r requirements.txt.\n")
        raise
    return run_gui()


if __name__ == "__main__":
    raise SystemExit(main())
