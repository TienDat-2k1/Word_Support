"""Lắp ráp gói Portable và bộ mã nguồn thư viện Qt tương ứng."""
import argparse
import hashlib
import shutil
import sys
from importlib.metadata import distribution
from pathlib import Path
from tarfile import open as open_tar
from urllib.request import urlopen
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

from verify_release import FIELD_CATALOG, FIELD_CATALOG_ASSET, WORKSPACE_ENTRIES, package_name, sha256_line, update_name

QT = "https://download.qt.io/archive/qt/6.12/6.12.0/submodules/"
PYSIDE = "https://download.qt.io/official_releases/QtForPython/pyside6/PySide6-6.12.0-src/"
PYPI = "https://files.pythonhosted.org/packages/"
SOURCES = {
    "qtbase-everywhere-src-6.12.0.tar.xz": (QT, "a951bd163c7b80fc6b8c88d7668fb56abf91c152373e13c10666763238131307"),
    "qtimageformats-everywhere-src-6.12.0.tar.xz": (QT, "0943132b5db8de6b6a7f1d162682173e8763c7ed94e80fd39113292845f67762"),
    "qtsvg-everywhere-src-6.12.0.tar.xz": (QT, "e4ab39534ec97987b1b9b60ef7f4d3253d5912a69f8c713a01753174a4029331"),
    "pyside-setup-everywhere-src-6.12.0.tar.xz": (PYSIDE, "099c1a597cf33c1b000e11cf68a0b82d216fb802bf81726efc720394f10c7751"),
    "openpyxl-3.1.5.tar.gz": (
        PYPI + "3d/f9/88d94a75de065ea32619465d2f77b29a0469500e99012523b91cc4141cd1/",
        "cf0e3cf56142039133628b5acffe8ef0c12bc902d2aadd3e0fe5878dc08d1050",
    ),
    "et_xmlfile-2.0.0.tar.gz": (
        PYPI + "d3/38/af70d7ab1ae9d4da450eeec1fa3918940a5fafb9055e934af8d6eb0c2313/",
        "dab3f4764309081ce75662649be815c4c9081e88f0837825f90fd28317d4da54",
    ),
}


def _source(name, source_cache, scratch):
    base_url, digest = SOURCES[name]
    if source_cache is not None:
        path = source_cache / name
    else:
        path = scratch / name
        with urlopen(base_url + name, timeout=90) as response, path.open("xb") as target:
            shutil.copyfileobj(response, target)
    with path.open("rb") as stream:
        if hashlib.file_digest(stream, "sha256").hexdigest() != digest:
            raise ValueError(f"SHA-256 sai cho mã nguồn thư viện {name}.")
    return path


def _wheel_licenses(folder, package):
    wheel = distribution(package)
    for file in wheel.files:
        if ".dist-info/" in file.as_posix() and (
            "/licenses/" in file.as_posix() or file.name.upper().startswith(("LICENSE", "COPYING", "NOTICE"))
        ):
            relative = Path(*file.parts[1:])
            target = folder / package / relative
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(wheel.locate_file(file), target)


def _license_from_tar(path, folder):
    folder.mkdir(parents=True, exist_ok=True)
    with open_tar(path) as archive:
        files = [member for member in archive if member.isfile() and
                 len(Path(member.name).parts) == 2 and
                 Path(member.name).name.upper().startswith(("LICEN", "COPYING"))]
        if not files:
            raise ValueError(f"Thiếu giấy phép trong {path.name}.")
        for member in files:
            (folder / Path(member.name).name).write_bytes(archive.extractfile(member).read())


def _write_checksum(path):
    path.with_suffix(".zip.sha256").write_text(sha256_line(path), encoding="ascii", newline="\n")


def _collect_licenses(app, destination, scratch, source_cache, version):
    licenses = app / "Licenses"
    (licenses / "CPython").mkdir(parents=True)
    shutil.copyfile(Path(sys.base_prefix) / "LICENSE.txt", licenses / "CPython" / "LICENSE.txt")
    for package in ("python-docx", "defusedxml", "lxml", "typing-extensions", "PyInstaller", "setuptools",
                    "packaging"):
        _wheel_licenses(licenses, package)
    for archive in (name for name in SOURCES if name.endswith(".tar.gz")):
        _license_from_tar(_source(archive, source_cache, scratch), licenses / archive.split("-")[0])
    qt_src_zip = destination / f"Word_Support_v{version}_Qt_Corresponding_Source.zip"
    qt_licenses = licenses / "Qt"
    qt_licenses.mkdir()
    with ZipFile(qt_src_zip, "x", compression=ZIP_STORED) as package:
        for name in (name for name in SOURCES if name.endswith(".tar.xz")):
            source = _source(name, source_cache, scratch)
            package.write(source, name)
            if source.name.startswith("pyside-"):
                with open_tar(source) as archive:
                    for license_name in ("LGPL-3.0-only.txt", "GPL-3.0-only.txt", "Apache-2.0.txt"):
                        member = f"{name.removesuffix('.tar.xz')}/LICENSES/{license_name}"
                        (qt_licenses / license_name).write_bytes(archive.extractfile(member).read())
    with ZipFile(qt_src_zip) as package:
        if package.testzip() is not None:
            raise ValueError("Gói mã nguồn Qt bị lỗi.")
    _write_checksum(qt_src_zip)
    return qt_src_zip


def package_release(root, app, destination, scratch, source_cache, version):
    for folder in ("Templates", "Output", "Backups", "Logs"):
        (app / folder).mkdir()
    (app / "Templates" / "README.txt").write_text(
        "Đặt các tệp .docx tại đây hoặc trong các thư mục con nhiều cấp. Nhấn F5 trong Word Support.\n",
        encoding="utf-8-sig",
    )
    (app / "data.json").write_bytes(b"{}\n")
    shutil.copyfile(root / FIELD_CATALOG_ASSET, app / FIELD_CATALOG)
    shutil.copyfile(root / "VERSION", app / "VERSION")
    shutil.copyfile(root / "CHANGELOG.md", app / "CHANGELOG.md")
    (app / "README.txt").write_text((root / "docs/RELEASE_GUIDE.md").read_text(encoding="utf-8"),
                                   encoding="utf-8-sig")
    qt_src = _collect_licenses(app, destination, scratch, source_cache, version)
    (app / "THIRD_PARTY_NOTICES.txt").write_text(
        (root / "docs/THIRD_PARTY_NOTICES.txt").read_text(encoding="utf-8").replace(
            "@QT_SOURCE_ARCHIVE@", qt_src.name
        ),
        encoding="utf-8-sig",
    )
    path = destination / package_name(version)
    entries = [(item, item.relative_to(app)) for item in sorted(app.rglob("*"))]
    for archive, update in ((path, False), (destination / update_name(version), True)):
        with ZipFile(archive, "x", compression=ZIP_DEFLATED, compresslevel=6) as package:
            for item, relative in entries:
                if not update or relative.parts[0] not in WORKSPACE_ENTRIES:
                    package.write(item, relative.as_posix())
        _write_checksum(archive)
    return path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("version")
    parser.add_argument("app", type=Path)
    parser.add_argument("destination", type=Path)
    parser.add_argument("scratch", type=Path)
    parser.add_argument("--source-cache", type=Path)
    args = parser.parse_args()
    print(package_release(Path(__file__).resolve().parents[1], args.app, args.destination,
                          args.scratch, args.source_cache, args.version))
