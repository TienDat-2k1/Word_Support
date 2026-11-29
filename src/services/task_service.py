"""Trạng thái tiến trình và yêu cầu dừng dùng chung giữa luồng giao diện và xử lý."""
from dataclasses import dataclass
from threading import Event, Lock


class TaskCancelled(Exception):
    """Tác vụ chuẩn bị kết thúc trước bước ghi."""


@dataclass(frozen=True)
class Progress:
    completed: int
    total: int | None
    message: str


class TaskContext:
    def __init__(self):
        self._stop = Event()
        self._lock = Lock()
        self._progress = None

    @property
    def stop_requested(self):
        return self._stop.is_set()

    def request_stop(self):
        self._stop.set()

    def checkpoint(self):
        if self.stop_requested:
            raise TaskCancelled()

    def report(self, completed, total, message):
        with self._lock:
            self._progress = Progress(completed, total, message)

    def progress(self):
        with self._lock:
            return self._progress
