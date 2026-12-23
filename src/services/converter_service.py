"""Chuyển file .doc (Word cũ) sang .docx."""
import json
import os
import shutil
import signal
import subprocess
import sys
import tempfile
from pathlib import Path
from time import monotonic

from src.services.task_service import TaskCancelled
from src.services.word_service import open_document

_LABELS = {"libreoffice": "LibreOffice", "word": "Microsoft Word"}
_TIMEOUT = 180


def _find_soffice():
    candidates = [shutil.which("soffice"), shutil.which("libreoffice")]
    if sys.platform == "win32":
        for name in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"):
            if folder := os.environ.get(name):
                program = Path(folder) / "LibreOffice/program"
                candidates.extend((program / "soffice.com", program / "soffice.exe"))
    elif sys.platform == "darwin":
        candidates.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    return next((str(path) for path in candidates if path and Path(path).is_file()), None)


def _word_installed():
    if sys.platform != "win32":
        return False
    import winreg

    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for view in (0, winreg.KEY_WOW64_32KEY, winreg.KEY_WOW64_64KEY):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE",
                                    access=winreg.KEY_READ | view) as key:
                    path = winreg.QueryValueEx(key, "")[0]
                if Path(path).is_file():
                    return True
            except OSError:
                continue
    return False


def available_converters():
    return bool(_find_soffice() or _word_installed())


# Chỉ chấm dứt tiến trình COM riêng khi xác định được HWND và PID mới.
_WORD_CONVERT = r"""
$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @'
using System.Runtime.InteropServices;
public static class WordSupportWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out uint pid);
}
'@
$existing = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$app = New-Object -ComObject Word.Application
$owned = $false
$options = $null
$document = $null
$probe = $null
try {
    $missing = [Type]::Missing
    $yes = $true
    $no = $false
    $discard = 0
    $format = 16
    $empty = ''
    $source = $env:DOC_SRC
    $destination = $env:DOC_DST
    $probe = $app.Documents.Add($missing, $no, $missing, $no)
    try {
        [uint32]$wordPid = 0
        [void][WordSupportWindow]::GetWindowThreadProcessId([IntPtr]$probe.ActiveWindow.Hwnd, [ref]$wordPid)
        if (-not $wordPid -or $wordPid -in $existing) { throw 'Word instance is already in use.' }
        $owned = $true
        $process = Get-Process -Id $wordPid
        $owner = @{ id = $wordPid; ticks = $process.StartTime.ToUniversalTime().Ticks } | ConvertTo-Json -Compress
        [IO.File]::WriteAllText($env:WS_WORD_OWNER, $owner)
    } finally {
        $probe.Close([ref]$discard)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($probe)
        $probe = $null
    }
    $app.Visible = $false
    $app.DisplayAlerts = 0
    $app.AutomationSecurity = 3
    $options = $app.Options
    $previousLinks = $options.UpdateLinksAtOpen
    $options.UpdateLinksAtOpen = $false
    $password = [Guid]::NewGuid().ToString('N').Substring(0, 12)
    $document = $app.Documents.Open([ref]$source, [ref]$no, [ref]$yes, [ref]$no,
                                    [ref]$password, [ref]$password)
    $document.SaveAs2([ref]$destination, [ref]$format, [ref]$no, [ref]$empty, [ref]$no, [ref]$empty)
} finally {
    try {
        if ($null -ne $document) {
            try { $document.Close([ref]$discard) }
            finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) }
        }
    } finally {
        try {
            if ($null -ne $options) {
                try { $options.UpdateLinksAtOpen = $previousLinks }
                finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($options) }
            }
        } finally {
            try { if ($owned) { $app.Quit([ref]$discard) } }
            finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
        }
    }
}
"""

_LO_PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry">
  <item oor:path="/org.openoffice.Office.Common/Security/Scripting">
    <prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>
  </item>
  <item oor:path="/org.openoffice.Office.Writer/Content/Update">
    <prop oor:name="Link" oor:op="fuse"><value>0</value></prop>
  </item>
</oor:items>
"""


def _command(engine, source, destination, soffice):
    if engine == "libreoffice":
        profile = destination.parent / "profile"
        user = profile / "user"
        user.mkdir(parents=True, exist_ok=True)
        (user / "registrymodifications.xcu").write_text(_LO_PROFILE, encoding="utf-8")
        return ([soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--norestore",
                 "--convert-to", "docx:Office Open XML Text", "--outdir", str(destination.parent), str(source)], None)
    env = dict(os.environ, DOC_SRC=str(source), DOC_DST=str(destination),
               WS_WORD_OWNER=str(destination.parent / "word-owner.json"))
    return (["powershell", "-NoProfile", "-NonInteractive", "-Command", _WORD_CONVERT], env)


_STOP_WORD = """
$ErrorActionPreference = 'Stop'
$p = Get-Process -Id ([int]$env:WS_WORD_PID) -ErrorAction SilentlyContinue
if ($p -and $p.ProcessName -eq 'WINWORD' -and
        $p.StartTime.ToUniversalTime().Ticks -eq [long]$env:WS_WORD_TICKS) {
    Stop-Process -InputObject $p -Force
}
"""


def _stop_process(process, env, flags):
    if os.name == "nt":
        if env and (owner := env.get("WS_WORD_OWNER")):
            try:
                identity = json.loads(Path(owner).read_text(encoding="utf-8"))
                identity_env = dict(os.environ, WS_WORD_PID=str(int(identity["id"])),
                                    WS_WORD_TICKS=str(int(identity["ticks"])))
                subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", _STOP_WORD],
                               env=identity_env, creationflags=flags, timeout=5, capture_output=True)
            except (OSError, ValueError, KeyError, subprocess.TimeoutExpired):
                pass
        if process.poll() is None:
            try:
                subprocess.run(["taskkill.exe", "/PID", str(process.pid), "/T", "/F"],
                               creationflags=flags, timeout=5, capture_output=True)
            except (OSError, subprocess.TimeoutExpired):
                pass
    elif process.poll() is None:
        try:
            os.killpg(process.pid, signal.SIGKILL)
        except ProcessLookupError:
            pass
    if process.poll() is None:
        process.kill()
    process.wait(timeout=5)


def _run_conversion(command, env, task):
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    if task is None:
        subprocess.run(command, capture_output=True, timeout=_TIMEOUT, env=env, check=True, creationflags=flags)
        return
    task.checkpoint()
    deadline = monotonic() + _TIMEOUT
    with subprocess.Popen(command, env=env, creationflags=flags, stdin=subprocess.DEVNULL,
                          stdout=subprocess.PIPE, stderr=subprocess.PIPE, start_new_session=os.name != "nt") as process:
        try:
            while True:
                task.checkpoint()
                remaining = deadline - monotonic()
                if remaining <= 0:
                    raise subprocess.TimeoutExpired(command, _TIMEOUT)
                try:
                    output, error = process.communicate(timeout=min(remaining, 0.15))
                    break
                except subprocess.TimeoutExpired:
                    continue
        except (TaskCancelled, subprocess.TimeoutExpired):
            _stop_process(process, env, flags)
            raise
        if process.returncode:
            raise subprocess.CalledProcessError(process.returncode, command, output, error)
        task.checkpoint()


def convert_to_docx(source, destination, *, engine=None, prefer_word=False, validate=open_document, task=None):
    """Thử trình chuyển đổi cục bộ rồi kiểm tra DOCX bằng hàm đã cung cấp."""
    if engine not in (None, "libreoffice", "word"):
        raise ValueError("Bộ chuyển đổi phải là libreoffice hoặc word.")
    soffice = _find_soffice() if engine in (None, "libreoffice") else None
    word = _word_installed() if prefer_word else sys.platform == "win32"
    available = {"libreoffice": soffice, "word": word}
    order = ("word", "libreoffice") if prefer_word else ("libreoffice", "word")
    errors = []
    for name in order:
        if not available[name] or engine not in (None, name):
            continue
        if task:
            task.checkpoint()
            task.report(0, None, f"Đang chuyển {source.suffix.upper()} bằng {_LABELS[name]}…")
        try:
            command, env = _command(name, source, destination, soffice)
            _run_conversion(command, env, task)
            result = validate(destination)
        except TaskCancelled:
            raise
        except subprocess.CalledProcessError as exc:
            detail = (exc.stderr or exc.stdout or b"").decode(errors="replace").strip()[:480]
            errors.append(f"{_LABELS[name]} không chuyển đổi được (mã {exc.returncode}). {detail}")
        except subprocess.TimeoutExpired:
            errors.append(f"{_LABELS[name]} quá thời gian chuyển đổi ({_TIMEOUT} giây).")
        except Exception as exc:
            errors.append(f"{_LABELS[name]} không tạo được DOCX đọc được. {exc}")
        else:
            if task:
                task.checkpoint()
            return result, _LABELS[name]
        destination.unlink(missing_ok=True)
    if not errors:
        errors.append(f"Không tìm thấy {_LABELS[engine] if engine else 'Microsoft Word hoặc LibreOffice'} trên máy.")
    raise RuntimeError(
        " ".join(errors) + "\nHãy kiểm tra mật khẩu hoặc lỗi tệp, hoặc lưu bản sao sang DOCX rồi mở lại."
    )


def convert_doc_to_docx(src, *, engine=None):
    """Luồng thêm mẫu trực tiếp giữ quyền quản lý thư mục tạm khi thành công."""
    source = Path(src).resolve()
    if source.suffix.lower() != ".doc" or not source.is_file():
        raise ValueError("Hãy chọn một tệp .doc có thể truy cập.")
    temporary = Path(tempfile.mkdtemp(prefix="bieumau_"))
    destination = temporary / (source.stem + ".docx")
    keep = False
    try:
        convert_to_docx(source, destination, engine=engine)
        keep = True
        return str(destination)
    finally:
        if not keep:
            shutil.rmtree(temporary, ignore_errors=True)
