"""Chuyển file .doc (Word cũ) sang .docx."""
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from src.services.word_service import open_document


def _find_soffice():
    candidates = [shutil.which("soffice"), shutil.which("libreoffice")]
    if sys.platform == "win32":
        for name in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"):
            if folder := os.environ.get(name):
                candidates.append(Path(folder) / "LibreOffice/program/soffice.exe")
    elif sys.platform == "darwin":
        candidates.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    return next((str(path) for path in candidates if path and Path(path).is_file()), None)


_WORD_CONVERT = (
    "$ErrorActionPreference='Stop';"
    "$src=$env:DOC_SRC;$dst=$env:DOC_DST;$format=16;"
    "$confirm=$false;$readOnly=$true;$discard=0;"
    "$w=New-Object -ComObject Word.Application;"
    "try{$w.Visible=$false;$w.DisplayAlerts=0;$w.AutomationSecurity=3;"
    "$w.Options.UpdateLinksAtOpen=$false;"
    "$d=$w.Documents.Open([ref]$src,[ref]$confirm,[ref]$readOnly);"
    "try{$d.SaveAs2([ref]$dst,[ref]$format)}finally{$d.Close([ref]$discard)}}"
    "finally{$w.Quit([ref]$discard)}"
)


def _command(engine, source, destination, soffice):
    if engine == "libreoffice":
        profile = (destination.parent / "profile").as_uri()
        return ([soffice, f"-env:UserInstallation={profile}", "--headless",
                 "--convert-to", "docx", "--outdir", str(destination.parent), str(source)], None)
    env = dict(os.environ, DOC_SRC=str(source), DOC_DST=str(destination))
    return (["powershell", "-NoProfile", "-NonInteractive", "-Command", _WORD_CONVERT], env)


def convert_doc_to_docx(src, *, engine=None):
    """Chuyển .doc và kiểm tra kết quả. Bên gọi quản lý thư mục tạm khi thành công."""
    if engine not in (None, "libreoffice", "word"):
        raise ValueError("Bộ chuyển đổi phải là libreoffice hoặc word.")
    source = Path(src).resolve()
    if source.suffix.lower() != ".doc" or not source.is_file():
        raise ValueError("Hãy chọn một tệp .doc có thể truy cập.")
    soffice = _find_soffice() if engine in (None, "libreoffice") else None
    engines = [name for name, available in (
        ("libreoffice", soffice), ("word", sys.platform.startswith("win")),
    ) if available and engine in (None, name)]
    labels = {"libreoffice": "LibreOffice", "word": "Microsoft Word"}
    errors = []
    temporary = Path(tempfile.mkdtemp(prefix="bieumau_"))
    destination = temporary / (source.stem + ".docx")
    keep = False
    try:
        for name in engines:
            try:
                command, env = _command(name, source, destination, soffice)
                flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
                subprocess.run(command, capture_output=True, timeout=180, env=env, check=True,
                               creationflags=flags)
                open_document(destination)
            except subprocess.CalledProcessError as exc:
                detail = (exc.stderr or exc.stdout or b"").decode(errors="replace").strip()[:480]
                errors.append(f"{labels[name]} thoát với mã {exc.returncode}. {detail}")
            except subprocess.TimeoutExpired:
                errors.append(f"{labels[name]} quá thời gian chuyển đổi.")
            except Exception as exc:
                errors.append(f"{labels[name]} không tạo được DOCX đọc được. {exc}")
            else:
                keep = True
                return str(destination)
            destination.unlink(missing_ok=True)
        if not errors:
            errors.append(f"Cần cài {labels[engine] if engine else 'LibreOffice hoặc Microsoft Word'}.")
        raise RuntimeError(
            " ".join(errors)
            + "\nCó thể mở tệp .doc bằng Word hoặc LibreOffice, lưu dưới dạng DOCX rồi thêm lại."
        )
    finally:
        if not keep:
            shutil.rmtree(temporary, ignore_errors=True)
