"""Hộp thoại đọc tiến độ từ dịch vụ chạy trong luồng nền."""
from PySide6.QtCore import QTimer
from PySide6.QtWidgets import QDialog, QLabel, QProgressBar, QPushButton, QVBoxLayout

from src.services.task_service import TaskContext


class ProgressDialog(QDialog):
    def __init__(self, parent, executor, label, function, args, stop_after_file=False, cancellable=True):
        super().__init__(parent)
        self.setWindowTitle("Đang xử lý")
        self.setMinimumWidth(380)
        self.task = TaskContext() if cancellable else None
        self.stop_after_file = stop_after_file
        self.message = QLabel(label)
        self.message.setWordWrap(True)
        self.bar = QProgressBar()
        self.bar.setRange(0, 0)
        self.stop = QPushButton("Dừng sau tệp hiện tại" if stop_after_file else "Hủy")
        self.stop.clicked.connect(self.reject)
        layout = QVBoxLayout(self)
        layout.addWidget(self.message)
        layout.addWidget(self.bar)
        if self.task is None:
            self.stop.hide()
            self.future = executor.submit(function, *args)
        else:
            layout.addWidget(self.stop)
            self.future = executor.submit(function, *args, task=self.task)
        self.timer = QTimer(self)
        self.timer.timeout.connect(self._poll)
        self.timer.start(25)

    def reject(self):
        if self.task is None:
            return
        self.task.request_stop()
        self.stop.setEnabled(False)
        if self.stop_after_file:
            self.message.setText("Đang hoàn tất tệp hiện tại…")
        else:
            self.message.setText("Đang hủy…")

    def _poll(self):
        progress = self.task.progress() if self.task is not None else None
        if progress is not None and not self.task.stop_requested:
            self.message.setText(progress.message)
            if progress.total is not None and progress.total > 0:
                self.bar.setRange(0, progress.total)
                self.bar.setValue(progress.completed)
        if self.future.done():
            self.timer.stop()
            self.accept()

    def result_value(self):
        if not self.future.done():
            self.exec()
        else:
            self.timer.stop()
        return self.future.result()
