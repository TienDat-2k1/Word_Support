"""Chuyển file .doc (Word cũ) sang .docx."""
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def _find_soffice():
    cands = [shutil.which("soffice"), shutil.which("libreoffice"),
             r"C:\Program Files\LibreOffice\program\soffice.exe",
             r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
             "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    return next((c for c in cands if c and os.path.exists(c)), None)


def convert_doc_to_docx(src):
    """Chuyển .doc -> .docx. Thử LibreOffice, rồi Microsoft Word (Windows).
    Trả về đường dẫn file .docx tạm (người gọi tự xóa thư mục chứa nó)."""
    tmp = tempfile.mkdtemp(prefix="bieumau_")
    dst = os.path.join(tmp, os.path.splitext(os.path.basename(src))[0] + ".docx")
    errors = []
    so = _find_soffice()
    if so:
        try:
            subprocess.run(
                [so, f"-env:UserInstallation={(Path(tmp) / 'profile').as_uri()}",
                 "--headless", "--convert-to", "docx", "--outdir", tmp, os.path.abspath(src)],
                capture_output=True, timeout=180, check=True)
            if os.path.exists(dst):
                return dst
            errors.append("LibreOffice không chuyển được file này.")
        except Exception as e:
            errors.append(f"LibreOffice: {e}")
            Path(dst).unlink(missing_ok=True)
    if sys.platform.startswith("win"):
        ps = ("$ErrorActionPreference='Stop';"
              "$src=$env:DOC_SRC;$dst=$env:DOC_DST;$format=16;"
              "$confirm=$false;$readOnly=$true;$discard=0;"
              "$w=New-Object -ComObject Word.Application;"
              "try{$w.Visible=$false;$w.DisplayAlerts=0;$w.AutomationSecurity=3;"
              "$w.Options.UpdateLinksAtOpen=$false;"
              "$d=$w.Documents.Open([ref]$src,[ref]$confirm,[ref]$readOnly);"
              "try{$d.SaveAs2([ref]$dst,[ref]$format)}finally{$d.Close([ref]$discard)}}"
              "finally{$w.Quit([ref]$discard)}")
        try:
            env = dict(os.environ, DOC_SRC=os.path.abspath(src), DOC_DST=dst)
            subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                           capture_output=True, timeout=180, env=env, check=True)
            if os.path.exists(dst):
                return dst
            errors.append("Microsoft Word không chuyển được file này.")
        except Exception as e:
            errors.append(f"Word: {e}")
    shutil.rmtree(tmp, ignore_errors=True)
    raise RuntimeError(
        "Không tự chuyển được file .doc sang .docx. "
        + " ".join(errors)
        + "\nCách làm tay: mở file bằng Word → File → Save As → chọn "
          "“Word Document (*.docx)”, rồi thêm lại file .docx.")
