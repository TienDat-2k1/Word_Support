"""Đóng gói mã nguồn phát hành, không kèm hồ sơ hoặc tài liệu người dùng."""
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import ZIP_DEFLATED, ZipFile


def main():
    root = Path(__file__).resolve().parents[1]
    files = [root / name for name in ("main.py", "requirements.txt", "README.md")]
    for directory in ("src", "tests"):
        files.extend(sorted((root / directory).rglob("*.py")))

    target = root / "dist" / "word-support.zip"
    target.parent.mkdir(exist_ok=True)
    with NamedTemporaryFile(dir=target.parent, suffix=".tmp", delete=False) as temp:
        staging = Path(temp.name)
    try:
        with ZipFile(staging, "w", compression=ZIP_DEFLATED) as archive:
            for file in files:
                archive.write(file, file.relative_to(root).as_posix())
        staging.replace(target)
    finally:
        staging.unlink(missing_ok=True)
    print(target)


if __name__ == "__main__":
    main()
