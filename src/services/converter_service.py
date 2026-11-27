"""Chuyển file .doc (Word cũ) sang .docx."""
import os
import shutil
import subprocess
import sys
import tempfile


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
            subprocess.run([so, "--headless", "--convert-to", "docx", "--outdir", tmp, src],
                           capture_output=True, timeout=180)
            if os.path.exists(dst):
                return dst
            errors.append("LibreOffice không chuyển được file này.")
        except Exception as e:
            errors.append(f"LibreOffice: {e}")
    if sys.platform.startswith("win"):
        ps = ("$w=New-Object -ComObject Word.Application;$w.Visible=$false;"
              "try{$d=$w.Documents.Open($env:DOC_SRC);$d.SaveAs2($env:DOC_DST,16);$d.Close()}"
              "finally{$w.Quit()}")
        try:
            env = dict(os.environ, DOC_SRC=os.path.abspath(src), DOC_DST=dst)
            subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                           capture_output=True, timeout=180, env=env)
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
