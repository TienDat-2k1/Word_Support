"""Kiểm tra gói Windows Portable và SHA-256 trước khi giải nén."""
import argparse
import hashlib
import ntpath
import re
import stat
import struct
from pathlib import Path
from zipfile import ZipFile

APP = "Word_Support"
EXE = APP + ".exe"
DOCX_RUNTIME_RESOURCE = "_internal/docx/templates/default.docx"
FOLDERS = {"_internal", "Templates", "Output", "Backups", "Logs", "Licenses"}
FILES = {EXE, "data.json", "VERSION", "README.txt", "CHANGELOG.md", "THIRD_PARTY_NOTICES.txt"}
FIELD_CATALOG = "Templates/Các trường.docx"
FIELD_CATALOG_ASSET = "release_assets/Các trường.docx"
FIELD_CATALOG_PATHS = (FIELD_CATALOG, "Templates/Fields.docx")
WORKSPACE_ENTRIES = {"data.json", "Templates", "Output", "Backups", "Logs", "config"}
REQUIRED = {
    EXE, "VERSION", "data.json", "README.txt", "CHANGELOG.md", "THIRD_PARTY_NOTICES.txt",
    "Templates/README.txt", "Output/", "Backups/", "Logs/",
    "_internal/python315.dll", "_internal/PySide6/plugins/platforms/qwindows.dll", DOCX_RUNTIME_RESOURCE,
    "Licenses/CPython/LICENSE.txt", "Licenses/Qt/LGPL-3.0-only.txt", "Licenses/Qt/GPL-3.0-only.txt",
}
UPDATE_REQUIRED = {name for name in REQUIRED if name.split("/", 1)[0] not in WORKSPACE_ENTRIES}


def version_from(raw):
    version = raw.decode("ascii").strip()
    if not re.fullmatch(r"(?:0|[1-9][0-9]{0,4})(?:\.(?:0|[1-9][0-9]{0,4})){2}", version):
        raise ValueError("VERSION phải có dạng x.y.z.")
    if any(int(part) > 65535 for part in version.split(".")):
        raise ValueError("Mỗi thành phần VERSION phải nhỏ hơn 65536.")
    return version


def package_name(version):
    return f"{APP}_v{version}_Windows_x64_Portable.zip"


def update_name(version):
    return f"{APP}_v{version}_Windows_x64_Application_Update.zip"


def sha256_line(path):
    with path.open("rb") as stream:
        return f"{hashlib.file_digest(stream, 'sha256').hexdigest()}  {path.name}\n"


def verify_exe(stream):
    header = stream.read(64)
    if len(header) != 64 or header[:2] != b"MZ":
        raise ValueError("Tệp Word_Support.exe thiếu đầu PE.")
    stream.seek(struct.unpack_from("<I", header, 60)[0])
    pe = stream.read(94)
    if (len(pe) != 94 or pe[:4] != b"PE\0\0" or
            struct.unpack_from("<H", pe, 4)[0] != 0x8664 or struct.unpack_from("<H", pe, 24)[0] != 0x20B or
            struct.unpack_from("<H", pe, 92)[0] != 2):
        raise ValueError("Word_Support.exe phải là ứng dụng Windows x64 GUI.")


def _valid_member(info):
    name = info.filename
    parts = name.rstrip("/").split("/")
    if (name != info.orig_filename or any(
        not part or part.endswith((".", " ")) or ntpath.isreserved(part)
        or re.search(r'[\\:*?"<>|\x00-\x1f]', part)
        for part in parts
    )):
        return False
    mode = stat.S_IFMT(info.external_attr >> 16)
    if mode not in (0, stat.S_IFDIR if info.is_dir() else stat.S_IFREG):
        return False
    first = parts[0]
    if first in FILES:
        return len(parts) == 1 and not info.is_dir()
    if first in {"Output", "Backups", "Logs"}:
        return name == first + "/"
    if first == "Templates":
        return name in {"Templates/", "Templates/README.txt", *FIELD_CATALOG_PATHS}
    if name == DOCX_RUNTIME_RESOURCE:
        return not info.is_dir()
    return first in FOLDERS and all(
        part.casefold() not in {".git", ".github", ".venv", "__pycache__", "tests", "data.json.lock"}
        and not part.casefold().endswith((".py", ".pyc", ".pyo", ".wsbackup", ".docx", ".doc"))
        for part in parts
    )


def verify_release(path, destination=None):
    with path.open("rb") as stream:
        expected = path.with_suffix(".zip.sha256").read_text(encoding="ascii")
        sha256 = hashlib.file_digest(stream, "sha256").hexdigest()
        if expected != f"{sha256}  {path.name}\n":
            raise ValueError("SHA-256 của gói không khớp.")
        with ZipFile(stream) as archive:
            members = archive.infolist()
            names = {info.filename for info in members}
            update = path.name.endswith("_Application_Update.zip")
            workspace = {name for name in names if name.split("/", 1)[0] in WORKSPACE_ENTRIES}
            required = UPDATE_REQUIRED if update else REQUIRED
            if (not required <= names or (update and workspace)
                    or (not update and len(names.intersection(FIELD_CATALOG_PATHS)) != 1)
                    or len({name.lower().rstrip("/") for name in names}) != len(members)
                    or sum(info.file_size for info in members) > 512 * 1024 * 1024
                    or not all(_valid_member(info) for info in members)):
                raise ValueError("Danh mục hoặc cấu trúc gói Portable không hợp lệ.")
            version = version_from(archive.read("VERSION"))
            expected_name = update_name(version) if update else package_name(version)
            if expected_name != path.name or (not update and archive.read("data.json") != b"{}\n"):
                raise ValueError("Tên phiên bản hoặc dữ liệu khởi tạo không hợp lệ.")
            with archive.open(EXE) as binary:
                verify_exe(binary)
            if corrupt := archive.testzip():
                raise ValueError(f"CRC không khớp tại {corrupt}.")
            if destination is not None:
                destination.mkdir()
                archive.extractall(destination)
    return version


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path)
    args = parser.parse_args()
    print(f"OK {verify_release(args.archive)}")
