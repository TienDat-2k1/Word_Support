"""Dựng và kiểm tra gói cài đặt từ mã nguồn cho Windows."""
import argparse
import hashlib
import re
import stat
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
# The source ZIP includes a workspace copy and the clean asset used to rebuild it.
CATALOG_TARGET = "Templates/Các trường.docx"
CATALOG_SOURCE = "release_assets/Các trường.docx"
RELEASE_FILES = (
    "CHANGELOG.md",
    "README.md",
    "VERSION",
    CATALOG_TARGET,
    CATALOG_SOURCE,
    "docs/FIELD_REGISTRY.md",
    "docs/multi-record/BAO-CAO.md",
    "docs/multi-record/Bieu-mau-mau.docx",
    "docs/multi-record/Chon-nguon.png",
    "docs/multi-record/Ket-qua-xuat-mau.docx",
    "docs/multi-record/README.md",
    "main.py",
    "requirements.txt",
    "scripts/benchmark_performance.py",
    "scripts/build_release.py",
    "scripts/check_release.py",
    "scripts/smoke_pyside.py",
    "src/__init__.py",
    "src/config.py",
    "src/diagnostics.py",
    "src/services/__init__.py",
    "src/services/backup_service.py",
    "src/services/converter_service.py",
    "src/services/data_validation.py",
    "src/services/date_expression.py",
    "src/services/export_service.py",
    "src/services/field_catalog_service.py",
    "src/services/field_registry.py",
    "src/services/form_layout.py",
    "src/services/formatter_registry.py",
    "src/services/import_service.py",
    "src/services/multi_record_service.py",
    "src/services/number_format.py",
    "src/services/placeholder_service.py",
    "src/services/profile_identity.py",
    "src/services/record_export_service.py",
    "src/services/storage_service.py",
    "src/services/task_service.py",
    "src/services/template_import_service.py",
    "src/services/template_service.py",
    "src/services/template_studio_document.py",
    "src/services/template_studio_service.py",
    "src/services/template_studio_transaction.py",
    "src/services/template_validation_service.py",
    "src/services/validation_session.py",
    "src/services/word_service.py",
    "src/services/word_input_service.py",
    "src/services/word_compound_file.py",
    "src/services/xlsx_service.py",
    "src/ui_pyside/__init__.py",
    "src/ui_pyside/appearance.py",
    "src/ui_pyside/app_icon.ico",
    "src/ui_pyside/app_icon.png",
    "src/ui_pyside/app_icon.svg",
    "src/ui_pyside/progress.py",
    "src/ui_pyside/backup_dialog.py",
    "src/ui_pyside/cases.py",
    "src/ui_pyside/export_dialog.py",
    "src/ui_pyside/field_order.py",
    "src/ui_pyside/field_preferences.py",
    "src/ui_pyside/field_registry.py",
    "src/ui_pyside/file_name_delegate.py",
    "src/ui_pyside/form_designer.py",
    "src/ui_pyside/form_field_properties.py",
    "src/ui_pyside/form_layout_view.py",
    "src/ui_pyside/form_renderer.py",
    "src/ui_pyside/icons.py",
    "src/ui_pyside/import_dialog.py",
    "src/ui_pyside/messages.py",
    "src/ui_pyside/multi_record.py",
    "src/ui_pyside/record_model.py",
    "src/ui_pyside/selected_templates.py",
    "src/ui_pyside/templates.py",
    "src/ui_pyside/template_studio.py",
    "src/ui_pyside/template_sets.py",
    "src/ui_pyside/template_tree.py",
    "src/ui_pyside/required_fields.py",
    "src/ui_pyside/window.py",
    "src/ui_pyside/xlsx_dialog.py",
    "src/utils/__init__.py",
    "src/utils/date_utils.py",
    "src/utils/file_utils.py",
    "src/utils/text_utils.py",
    "tests/test_backup.py",
    "tests/test_data_validation.py",
    "tests/test_field_catalog.py",
    "tests/test_field_registry.py",
    "tests/test_import.py",
    "tests/test_multi_record.py",
    "tests/test_placeholder_service.py",
    "tests/test_record_export.py",
    "tests/test_release.py",
    "tests/test_tasks.py",
    "tests/test_word_export.py",
    "tests/test_workflows.py",
    "tests/test_xlsx_export.py",
)
MAX_PACKAGE_BYTES = 16 * 1024 * 1024


def _version(contents):
    value = contents.decode("ascii").strip()
    if not re.fullmatch(r"(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}", value):
        raise ValueError("VERSION phải có dạng x.y.z.")
    return value


def _archive_name(version):
    return f"word-support-{version}-windows.zip"


def _checksum_path(path):
    return path.with_suffix(path.suffix + ".sha256")


def _checksum_line(stream, name):
    if stream.seek(0, 2) > MAX_PACKAGE_BYTES:
        raise ValueError("Gói vượt giới hạn kích thước.")
    stream.seek(0)
    digest = hashlib.file_digest(stream, "sha256").hexdigest()
    stream.seek(0)
    return f"{digest}  {name}\n"


@contextmanager
def _checked_archive(path):
    with path.open("rb") as stream, _checksum_path(path).open("r", encoding="ascii") as checksum:
        if checksum.read(1024) != _checksum_line(stream, path.name):
            raise ValueError("SHA-256 của gói không khớp.")
        with ZipFile(stream) as archive:
            members = archive.infolist()
            if len(members) != len(RELEASE_FILES) or set(archive.namelist()) != set(RELEASE_FILES):
                raise ValueError("Danh mục tệp trong ZIP không khớp với danh sách phát hành.")
            if sum(info.file_size for info in members) > MAX_PACKAGE_BYTES:
                raise ValueError("Nội dung giải nén vượt giới hạn kích thước.")
            if any(info.is_dir() or info.filename != info.orig_filename or
                   stat.S_IFMT(info.external_attr >> 16) not in (0, stat.S_IFREG) for info in members):
                raise ValueError("ZIP chứa kiểu mục không được hỗ trợ.")
            version = _version(archive.read("VERSION"))
            if _archive_name(version) != path.name:
                raise ValueError("Tên gói không khớp với VERSION.")
            corrupt = archive.testzip()
            if corrupt:
                raise ValueError(f"CRC của tệp {corrupt} không hợp lệ.")
            yield archive, version


def verify_release(archive_path):
    """Kiểm tra SHA-256, danh mục, phiên bản và CRC của gói phát hành."""
    with _checked_archive(Path(archive_path)) as (_, version):
        return version


def extract_release(archive_path, destination):
    """Giải nén gói đã kiểm tra vào một thư mục mới."""
    with _checked_archive(Path(archive_path)) as (archive, version):
        target = Path(destination)
        target.mkdir()
        archive.extractall(target)
    return version


def _write_zip(root, path):
    size = 0
    with ZipFile(path, "w") as archive:
        for name in RELEASE_FILES:
            file = root / (CATALOG_SOURCE if name == CATALOG_TARGET else name)
            if file.resolve() != file or not file.is_file():
                raise ValueError(f"Cần tệp thông thường trong mã nguồn tại {name}.")
            info = ZipInfo(name)
            info.create_system = 3
            info.external_attr = (stat.S_IFREG | 0o644) << 16
            with file.open("rb") as stream:
                contents = stream.read(MAX_PACKAGE_BYTES - size + 1)
            size += len(contents)
            if size > MAX_PACKAGE_BYTES:
                raise ValueError("Nội dung phát hành vượt giới hạn kích thước.")
            archive.writestr(info, contents, compress_type=ZIP_DEFLATED, compresslevel=9)


def build_release(root, output_dir):
    root = Path(root).resolve()
    version = _version((root / "VERSION").read_bytes())
    output = Path(output_dir).resolve()
    output.mkdir(parents=True, exist_ok=True)
    destination = output / version
    existing = destination / _archive_name(version)

    with TemporaryDirectory(prefix=".word-support-build-", dir=output) as temporary:
        staging = Path(temporary) / version
        staging.mkdir()
        path = staging / existing.name
        _write_zip(root, path)
        with path.open("rb") as stream:
            checksum = _checksum_line(stream, path.name)
        _checksum_path(path).write_text(checksum, encoding="ascii", newline="\n")
        verify_release(path)

        if destination.exists():
            verify_release(existing)
            if _checksum_path(existing).read_text(encoding="ascii") != checksum:
                raise ValueError(f"Phiên bản {version} đã có nội dung khác. Hãy tăng VERSION.")
        else:
            staging.rename(destination)
    return existing


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    option = parser.add_mutually_exclusive_group()
    option.add_argument("--output-dir", type=Path, default=ROOT / "dist")
    option.add_argument("--verify", type=Path, metavar="ZIP")
    args = parser.parse_args()
    try:
        if args.verify:
            print(f"OK {verify_release(args.verify)}")
        else:
            print(build_release(ROOT, args.output_dir))
    except (OSError, ValueError, BadZipFile, RuntimeError) as exc:
        parser.exit(1, f"Lỗi phát hành: {exc}\n")


if __name__ == "__main__":
    main()
