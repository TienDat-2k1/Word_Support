import errno
import hashlib
import os
import re
import subprocess
import sys
import tempfile
from contextlib import contextmanager
from pathlib import Path
from zipfile import ZipFile


_WINDOWS_DEVICES = {"CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$"} | {
    f"{prefix}{number}" for prefix in ("COM", "LPT") for number in "123456789¹²³"
}
MAX_OFFICE_BYTES = 128 * 1024 * 1024


def file_error_message(exc):
    """Giải thích lỗi hệ điều hành bằng tiếng Việt và giữ thông báo nghiệp vụ."""
    if not isinstance(exc, OSError) or exc.errno is None:
        return str(exc)
    return {
        errno.ENOENT: "Không tìm thấy tệp hoặc thư mục. Hãy kiểm tra đường dẫn và thử lại.",
        errno.EACCES: "Không truy cập được tệp. Kiểm tra quyền và đóng tệp nếu đang mở trong ứng dụng khác.",
        errno.EPERM: "Thao tác bị từ chối. Hãy kiểm tra quyền truy cập và thử lại.",
        errno.ENOSPC: "Ổ đĩa không đủ dung lượng. Hãy giải phóng dung lượng rồi thử lại.",
        errno.EEXIST: "Tệp hoặc thư mục cùng tên đã tồn tại. Hãy chọn tên khác.",
    }.get(exc.errno, "Không thể đọc hoặc ghi tệp. Hãy kiểm tra quyền truy cập và thử lại.")


def safe_filename(s):
    s = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", s).strip(" .")
    if s.split(".")[0].rstrip().upper() in _WINDOWS_DEVICES:
        s = "_" + s
    return s or "HoSo"


@contextmanager
def staged_file(path):
    """Ghi ở cùng thư mục, chỉ thay file đích khi ghi xong."""
    target = Path(path)
    with tempfile.NamedTemporaryFile(dir=target.parent, prefix=".word-support-",
                                     suffix=".tmp", delete=False) as temp:
        staging = Path(temp.name)
    try:
        yield staging
        os.replace(staging, target)
    finally:
        staging.unlink(missing_ok=True)


def file_digest(stream):
    """Băm nội dung tệp và đưa con trỏ về đầu."""
    stream.seek(0)
    digest = hashlib.file_digest(stream, "sha256").hexdigest()
    stream.seek(0)
    return digest


@contextmanager
def write_lock(path, *, temporary=False):
    """Khóa ghi giữa các tiến trình của ứng dụng."""
    opener = None
    if temporary and os.name == "nt":
        # Windows xóa tệp sau khi đóng tay cầm cuối cùng, kể cả khi tiến trình thoát lỗi.
        opener = lambda name, flags: os.open(name, flags | os.O_TEMPORARY)
    with open(str(path) + ".lock", "a+b", opener=opener) as lock:
        if os.name == "nt":
            import msvcrt

            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(lock.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield


@contextmanager
def reserve_path(folder, filename):
    """Dành tên xuất duy nhất kể cả khi có hai tiến trình xuất cùng lúc."""
    base, ext = os.path.splitext(filename)
    attempt = 1
    while True:
        name = filename if attempt == 1 else f"{base} ({attempt}){ext}"
        path = Path(folder) / name
        try:
            with path.open("xb"):
                pass
        except (FileExistsError, IsADirectoryError):
            attempt += 1
            continue
        break
    try:
        yield path
    except BaseException:
        path.unlink(missing_ok=True)
        raise


def open_path(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass



def read_office_bytes(path, *, size_error="Tệp Office vượt quá 128 MiB."):
    """Đọc bản chụp với bộ đệm theo kích thước thực tế của tệp đang mở."""
    with Path(path).open("rb") as stream:
        size = os.fstat(stream.fileno()).st_size
        if size > MAX_OFFICE_BYTES:
            raise ValueError(size_error)
        payload = stream.read(size + 1)
    if len(payload) > MAX_OFFICE_BYTES:
        raise ValueError(size_error)
    if len(payload) != size:
        raise ValueError("Tệp đã thay đổi kích thước trong lúc đọc. Hãy thử lại.")
    return payload


def validate_office_archive(stream):
    """Chặn tài liệu Office nén vượt giới hạn trước khi phân tích XML."""
    stream.seek(0, os.SEEK_END)
    if stream.tell() > MAX_OFFICE_BYTES:
        raise ValueError("Tệp Office vượt quá 128 MiB.")
    stream.seek(0)
    with ZipFile(stream) as archive:
        entries = archive.infolist()
        if len(entries) > 4096 or sum(entry.file_size for entry in entries) > MAX_OFFICE_BYTES:
            raise ValueError("Nội dung giải nén của tệp Office vượt giới hạn.")
    stream.seek(0)
