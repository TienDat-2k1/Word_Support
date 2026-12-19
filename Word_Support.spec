from pathlib import Path
import sys

from PyInstaller.utils.win32.versioninfo import (
    FixedFileInfo, StringFileInfo, StringStruct, StringTable, VarFileInfo, VarStruct, VSVersionInfo,
)

root = Path(SPECPATH)
version = (root / "VERSION").read_text(encoding="ascii").strip()
icon_path = root / "src/ui_pyside/word_support.ico"
numbers = (*map(int, version.split(".")), 0)
version_info = VSVersionInfo(
    FixedFileInfo(filevers=numbers, prodvers=numbers, mask=0x3F, flags=0, OS=0x40004,
                  fileType=1, subtype=0, date=(0, 0)),
    [StringFileInfo([StringTable("040904B0", [
        StringStruct("FileDescription", "Word Support"),
        StringStruct("FileVersion", version),
        StringStruct("InternalName", "Word_Support"),
        StringStruct("OriginalFilename", "Word_Support.exe"),
        StringStruct("ProductName", "Word Support"),
        StringStruct("ProductVersion", version),
    ])]), VarFileInfo([VarStruct("Translation", [0x0409, 1200])])],
)

# CPython 3.15 có thể đặt DLL tương thích PEP 803 trong abi3t-compat.
compat = Path(sys.base_prefix) / "abi3t-compat" / "python3t.dll"
analysis = Analysis(
    [str(root / "main.py")], pathex=[str(root)],
    binaries=[(str(compat), ".")] if compat.is_file() else [],
    datas=[(str(icon_path), "src/ui_pyside")], hiddenimports=[],
    excludes=["tkinter", "pytest", "IPython", "numpy", "pandas", "PIL", "lxml.html",
              "lxml.objectify", "lxml.isoschematron", "PySide6.QtNetwork"],
)
# Giữ qwindows cho desktop và qoffscreen cho kiểm thử. Giữ các plugin
# ảnh/icon mà hộp thoại tệp có thể dùng, cùng các DLL phụ thuộc do hook chọn.
unused_qt_binaries = {"opengl32sw.dll", "qdirect2d.dll", "qminimal.dll"}
unused_qt_plugin_dirs = {"networkinformation", "tls", "generic"}


def keep_binary(entry):
    path = Path(entry[0])
    return (path.name.casefold() not in unused_qt_binaries
            and not ("plugins" in path.parts and path.parent.name in unused_qt_plugin_dirs))


analysis.binaries = [entry for entry in analysis.binaries if keep_binary(entry)]
analysis.datas = [entry for entry in analysis.datas
                  if not {"translations", "default-docx-template"}.intersection(Path(entry[0]).parts)]
python_archive = PYZ(analysis.pure)
exe = EXE(python_archive, analysis.scripts, [], exclude_binaries=True,
          name="Word_Support", console=False, version=version_info, upx=False, icon=str(icon_path))
bundle = COLLECT(exe, analysis.binaries, analysis.datas, name="Word_Support", upx=False)
