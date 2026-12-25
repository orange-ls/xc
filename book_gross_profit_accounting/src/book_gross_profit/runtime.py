"""单次运行上下文：run_id、运行目录、日志、结构化事件与人工等待。"""
from __future__ import annotations

from datetime import datetime
import json
import logging
import queue
import sys
import threading
from pathlib import Path
from typing import Any

STAGE_STATUSES = ('success', 'no_data', 'failed', 'needs_user', 'unknown')


class _SecretFilter(logging.Filter):
    def __init__(self, secrets: list[str]):
        super().__init__()
        self.secrets = [s for s in secrets if s]

    def filter(self, record: logging.LogRecord) -> bool:
        message = record.getMessage()
        for secret in self.secrets:
            message = message.replace(secret, '***')
        record.msg = message
        record.args = ()
        return True


class RunContext:
    """stdout 只输出 JSON 事件给 GUI，日志写文件与 stderr。"""

    def __init__(self, root: Path, secrets: list[str] | None = None, interactive: bool = True):
        self.run_id = datetime.now().strftime('%Y%m%d-%H%M%S-%f')[:-3]
        self.root = Path(root) / self.run_id
        self.downloads = self.root / 'downloads'
        self.backups = self.root / 'backups'
        for folder in (self.root, self.downloads, self.backups):
            folder.mkdir(parents=True, exist_ok=True)
        self.interactive = interactive
        self.stages: list[dict[str, Any]] = []
        self._stdin_queue: queue.Queue[str | None] = queue.Queue()
        self._stdin_thread: threading.Thread | None = None
        self.logger = logging.getLogger(f'bgp.{self.run_id}')
        self.logger.setLevel(logging.INFO)
        self.logger.propagate = False
        formatter = logging.Formatter('%(asctime)s %(levelname)s %(message)s')
        file_handler = logging.FileHandler(self.root / 'run.log', encoding='utf-8')
        file_handler.setFormatter(formatter)
        file_handler.addFilter(_SecretFilter(secrets or []))
        self.logger.addHandler(file_handler)
        if interactive or sys.stdout is None or not sys.stdout.isatty():
            # GUI 模式下 stdout 是事件通道，日志走 stderr
            stream_handler = logging.StreamHandler(sys.stderr)
            stream_handler.setFormatter(formatter)
            stream_handler.addFilter(_SecretFilter(secrets or []))
            self.logger.addHandler(stream_handler)

    def emit(self, event: str, **payload: Any) -> None:
        data = {'event': event, **payload}
        print(json.dumps(data, ensure_ascii=False, default=str), flush=True)

    def log(self, message: str, level: int = logging.INFO) -> None:
        self.logger.log(level, message)
        self.emit('log', level=logging.getLevelName(level), message=str(message))

    def record(self, name: str, status: str, message: str, artifacts: list[str] | None = None,
               stats: dict | None = None) -> None:
        if status not in STAGE_STATUSES:
            raise ValueError(f'非法阶段状态: {status}')
        entry = {'name': name, 'status': status, 'message': message,
                 'artifacts': [str(p) for p in (artifacts or [])], 'stats': stats or {}}
        self.stages.append(entry)
        self.emit('stage', **entry)

    def _read_stdin(self, timeout_seconds: float) -> str | None:
        if self._stdin_thread is None:
            self._stdin_thread = threading.Thread(target=self._pump_stdin, daemon=True)
            self._stdin_thread.start()
        try:
            return self._stdin_queue.get(timeout=timeout_seconds)
        except queue.Empty:
            return None

    def wait_for_user(self, message: str, timeout_seconds: float) -> bool:
        """通知人工介入并等待 stdin 的 continue；超时返回 False。"""
        self.emit('needs_user', message=message, timeout_seconds=timeout_seconds)
        self.logger.warning(f'等待人工操作: {message}')
        line = self._read_stdin(timeout_seconds)
        return line is not None and line.strip().lower() in ('continue', 'c', '')

    def poll_continue(self, timeout_seconds: float = 0.1) -> bool:
        """非阻塞读取人工确认；未收到时返回 False。"""
        line = self._read_stdin(timeout_seconds)
        return line is not None and line.strip().lower() in ('continue', 'c', '')

    def ask(self, message: str, timeout_seconds: float = 600) -> bool:
        """向界面请求 是/否 确认，超时或无法识别视为否。"""
        self.emit('confirm', message=message, timeout_seconds=timeout_seconds)
        self.logger.info(f'请求确认: {message}')
        line = self._read_stdin(timeout_seconds)
        return line is not None and line.strip().lower() in ('yes', 'y', '是')

    def _pump_stdin(self) -> None:
        if sys.stdin is None:
            self._stdin_queue.put(None)
            return
        for line in sys.stdin:
            self._stdin_queue.put(line.strip())
        self._stdin_queue.put(None)

    def finish(self, status: str, message: str = '') -> Path:
        result = {'run_id': self.run_id, 'status': status, 'message': message, 'stages': self.stages,
                  'finished_at': datetime.now().isoformat(timespec='seconds')}
        target = self.root / 'result.json'
        target.write_text(json.dumps(result, ensure_ascii=False, indent=2, default=str), encoding='utf-8')
        self.emit('finished', status=status, message=message, result_path=str(target))
        return target
