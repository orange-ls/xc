"""QProcess 运行器：启动独立 worker，逐行解析 JSON 事件，转发人工确认到 stdin。"""
from __future__ import annotations

import json
import sys
from pathlib import Path

from PyQt6.QtCore import QProcess, QProcessEnvironment, QObject, pyqtSignal


class WorkerRunner(QObject):
    message = pyqtSignal(dict)
    log = pyqtSignal(str)
    finished = pyqtSignal(int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.process = QProcess(self)
        self.process.setProcessChannelMode(QProcess.ProcessChannelMode.SeparateChannels)
        self.process.readyReadStandardOutput.connect(self._read_stdout)
        self.process.readyReadStandardError.connect(self._read_stderr)
        self.process.finished.connect(self._finished)
        self.process.errorOccurred.connect(self._error)
        self.running = False

    @staticmethod
    def command() -> list[str]:
        if getattr(sys, 'frozen', False):
            return [sys.executable, '--worker']
        return [sys.executable, '-X', 'utf8', '-m', 'book_gross_profit', '--worker']

    def start(self, args: list[str]) -> None:
        if self.running:
            raise RuntimeError('任务正在运行')
        env = QProcessEnvironment.systemEnvironment()
        env.insert('PYTHONIOENCODING', 'utf-8')
        env.insert('PYTHONUTF8', '1')
        self.process.setProcessEnvironment(env)
        self.running = True
        self.process.start(self.command()[0], self.command()[1:] + args)

    def cancel(self) -> None:
        if self.running:
            self.process.kill()

    def send(self, text: str) -> None:
        if self.running:
            self.process.write((text + '\n').encode('utf-8'))

    def _read_stdout(self) -> None:
        while self.process.canReadLine():
            line = bytes(self.process.readLine()).decode('utf-8', errors='replace').strip()
            if not line:
                continue
            try:
                self.message.emit(json.loads(line))
            except json.JSONDecodeError:
                self.log.emit(line)

    def _read_stderr(self) -> None:
        text = bytes(self.process.readAllStandardError()).decode('utf-8', errors='replace')
        for line in text.splitlines():
            if line.strip():
                self.log.emit(line.strip())

    def _finished(self, code, _status) -> None:
        self.running = False
        self._read_stdout()
        self._read_stderr()
        self.finished.emit(code)

    def _error(self, error) -> None:
        self.log.emit(f'worker 进程错误: {error}')
        self.running = False
