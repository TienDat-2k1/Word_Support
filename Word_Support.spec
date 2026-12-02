from pathlib import Path
import sys

from PyInstaller.utils.win32.versioninfo import (
    FixedFileInfo, StringFileInfo, StringStruct, StringTable, VarFileInfo, VarStruct, VSVersionInfo,
)

root = Path(SPECPATH)
version = (root / "VERSION").read_text(encoding="ascii").strip()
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
    datas=[], hiddenimports=[],
    excludes=["tkinter", "pytest", "IPython", "numpy", "pandas", "PIL"],
)
# Qt Widgets của ứng dụng dùng Fusion và vẽ raster. Không có Qt Quick/OpenGL
# hay QTranslator; giữ các plugin mặc định khác cho hộp thoại và shell Windows.
analysis.binaries = [entry for entry in analysis.binaries
                     if Path(entry[0]).name.casefold() != "opengl32sw.dll"]
analysis.datas = [entry for entry in analysis.datas
                  if "translations" not in Path(entry[0]).parts]
python_archive = PYZ(analysis.pure)
exe = EXE(python_archive, analysis.scripts, [], exclude_binaries=True,
          name="Word_Support", console=False, version=version_info, upx=False, icon="NONE")
bundle = COLLECT(exe, analysis.binaries, analysis.datas, name="Word_Support", upx=False)
