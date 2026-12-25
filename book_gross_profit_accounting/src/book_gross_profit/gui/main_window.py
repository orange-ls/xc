"""账面毛利核算工具主窗口。"""
from __future__ import annotations

import json
import os
import sys
from datetime import date, timedelta
from pathlib import Path

from PyQt6.QtCore import QDate
from PyQt6.QtGui import QColor, QFont
from PyQt6.QtWidgets import (QApplication, QDateEdit, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout,
                             QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox, QPlainTextEdit, QPushButton,
                             QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget)

from ..config import AppConfig
from ..pipeline import missing_inputs
from ..yearly_report import first_missing_day, scan_archive
from .worker_runner import WorkerRunner

APP_TITLE = '账面毛利核算工具'
PATH_FIELDS = [
    ('paths.sales_detail', '销售明细', 'file'),
    ('paths.margin_table', '毛利表格', 'file'),
    ('paths.margin_table_sup', '超聚变毛利表', 'file'),
    ('paths.browser_download_dir', '浏览器默认下载路径', 'dir'),
    ('paths.order_report_archive', '订单全字段表保存路径', 'dir'),
]


class MainWindow(QMainWindow):
    def __init__(self, config_path: Path):
        super().__init__()
        self.cfg = AppConfig.load(config_path)
        self.runner = WorkerRunner(self)
        self.runner.message.connect(self.on_event)
        self.runner.log.connect(self.append_log)
        self.runner.finished.connect(self.on_finished)
        self.result_path: Path | None = None
        self.setWindowTitle(APP_TITLE)
        self.resize(1000, 760)
        self._build()
        self._load()

    # ---------- 界面 ----------
    def _build(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)

        path_box = QGroupBox('文件与目录（保存到 config.yaml）')
        form = QFormLayout(path_box)
        self.edits: dict[str, QLineEdit] = {}
        for key, label, kind in PATH_FIELDS:
            edit = QLineEdit()
            edit.setPlaceholderText(label)
            button = QPushButton('浏览…')
            button.clicked.connect(lambda _, k=key, t=kind: self._browse(k, t))
            row = QHBoxLayout()
            row.addWidget(edit, 1)
            row.addWidget(button)
            form.addRow(label, row)
            self.edits[key] = edit
        layout.addWidget(path_box)

        # 浏览器用户数据目录与运行模式不提供界面修改，需改 config.yaml
        site_box = QGroupBox('华为站点（网址、账号、密码保存到 config.yaml）')
        site_form = QFormLayout(site_box)
        self.site_edits: dict[str, QLineEdit] = {}
        for key, label, secret in (('huawei.order_report_url', '订单全字段报表网址', False),
                                   ('huawei.account', '登录账号', False),
                                   ('huawei.password', '登录密码', True)):
            edit = QLineEdit()
            if secret:
                edit.setEchoMode(QLineEdit.EchoMode.Password)
            edit.setPlaceholderText(label)
            row = QHBoxLayout()
            row.addWidget(edit, 1)
            site_form.addRow(label, row)
            self.site_edits[key] = edit
        layout.addWidget(site_box)

        run_box = QGroupBox('运行')
        run_form = QFormLayout(run_box)
        self.start_date = QDateEdit(QDate.currentDate())
        self.end_date = QDateEdit(QDate.currentDate())
        for widget in (self.start_date, self.end_date):
            widget.setCalendarPopup(True)
            widget.setDisplayFormat('yyyy-MM-dd')
        run_form.addRow('下载开始日期', self.start_date)
        run_form.addRow('下载结束日期（默认昨日）', self.end_date)
        layout.addWidget(run_box)

        buttons = QHBoxLayout()
        self.btn_all = QPushButton('一键执行')
        self.btn_download = QPushButton('仅下载并合并')
        self.btn_build = QPushButton('仅生成账面毛利')
        self.btn_cancel = QPushButton('取消')
        self.btn_cancel.setEnabled(False)
        self.btn_all.clicked.connect(lambda: self.run('all'))
        self.btn_download.clicked.connect(lambda: self.run('download'))
        # 按钮合并了原“发布账面毛利”：点它一次跑生成+发布（stage=publish）
        self.btn_build.clicked.connect(lambda: self.run('publish'))
        self.btn_cancel.clicked.connect(self.runner.cancel)
        for button in (self.btn_all, self.btn_download, self.btn_build, self.btn_cancel):
            buttons.addWidget(button)
        layout.addLayout(buttons)

        self.needs_box = QGroupBox('需要人工操作')
        needs_layout = QVBoxLayout(self.needs_box)
        self.needs_label = QLabel('')
        self.needs_label.setWordWrap(True)
        self.btn_continue = QPushButton('我已完成，继续')
        self.btn_continue.clicked.connect(lambda: self.runner.send('continue'))
        needs_layout.addWidget(self.needs_label)
        needs_layout.addWidget(self.btn_continue)
        self.needs_box.setVisible(False)
        layout.addWidget(self.needs_box)

        self.stage_table = QTableWidget(0, 3)
        self.stage_table.setHorizontalHeaderLabels(['阶段', '状态', '说明'])
        self.stage_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.stage_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        layout.addWidget(self.stage_table, 1)

        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setMaximumBlockCount(5000)
        self.log_view.setFont(QFont('Consolas', 9))
        layout.addWidget(self.log_view, 2)

        result_row = QHBoxLayout()
        self.btn_open_result = QPushButton('打开结果文件')
        self.btn_open_dir = QPushButton('打开运行目录')
        self.btn_open_result.setEnabled(False)
        self.btn_open_dir.clicked.connect(self.open_runtime)
        self.btn_open_result.clicked.connect(self.open_result)
        result_row.addWidget(self.btn_open_result)
        result_row.addWidget(self.btn_open_dir)
        result_row.addStretch(1)
        layout.addLayout(result_row)

    def _browse(self, key: str, kind: str) -> None:
        if kind == 'dir':
            path = QFileDialog.getExistingDirectory(self, '选择目录')
        else:
            path, _ = QFileDialog.getOpenFileName(self, '选择文件', '', 'Excel (*.xlsx *.xlsm *.xls)')
        if path:
            self.edits[key].setText(path)

    def _load(self) -> None:
        for key, label, _kind in PATH_FIELDS:
            path = self.cfg.resolve_path(key)
            edit = self.edits[key]
            # 配置里的路径已不存在时不显示误导性的默认值，提示用户重新选择
            if path is not None and path.exists():
                edit.setText(str(path))
            else:
                edit.setText('')
                edit.setPlaceholderText(f'请选择：{label}' if '路径' not in label else f'请选择{label}')
        archive = self.cfg.resolve_path('paths.order_report_archive')
        # 默认从 2024 年起第一个缺失日补起（不再只看最大结束日），无缺失时退回昨日
        yesterday = date.today() - timedelta(days=1)
        first = first_missing_day(scan_archive(archive), date(2024, 1, 1), yesterday)
        start = first or yesterday
        self.start_date.setDate(QDate(start.year, start.month, start.day))
        self.end_date.setDate(QDate(yesterday.year, yesterday.month, yesterday.day))
        for key, edit in self.site_edits.items():
            edit.setText(str(self.cfg.get(key, '') or ''))

    def _save_config(self) -> None:
        for key, _, _ in PATH_FIELDS:
            text = self.edits[key].text().strip()
            if text:
                self.cfg.update(key, text)
        for key, edit in self.site_edits.items():
            text = edit.text().strip()
            if text:
                self.cfg.update(key, text)
        self.cfg.save()

    # ---------- 运行 ----------
    def run(self, stage: str) -> None:
        if self.runner.running:
            QMessageBox.warning(self, APP_TITLE, '任务正在运行')
            return
        self._save_config()
        self.cfg = AppConfig.load(self.cfg.path)
        self._load()
        missing = missing_inputs(self.cfg, stage)
        if missing:
            QMessageBox.warning(self, APP_TITLE, '以下文件不存在，请在界面上重新选择：\n\n' + '\n'.join(missing))
            return
        mode = str(self.cfg.get('runtime.mode', 'live'))
        if mode not in ('demo', 'preview', 'live'):
            mode = 'live'
        args = ['--config', str(self.cfg.path), '--mode', mode, '--stage', stage]
        if stage != 'build' and mode != 'demo':
            args += ['--start', self.start_date.date().toString('yyyy-MM-dd'),
                     '--end', self.end_date.date().toString('yyyy-MM-dd')]
        self.result_path = None
        self.btn_open_result.setEnabled(False)
        self.stage_table.setRowCount(0)
        for button in (self.btn_all, self.btn_download, self.btn_build):
            button.setEnabled(False)
        self.btn_cancel.setEnabled(True)
        try:
            self.runner.start(args)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, APP_TITLE, f'启动失败: {exc}')
            self._set_idle()

    def _set_idle(self) -> None:
        for button in (self.btn_all, self.btn_download, self.btn_build):
            button.setEnabled(True)
        self.btn_cancel.setEnabled(False)
        self.needs_box.setVisible(False)

    def on_event(self, event: dict) -> None:
        kind = event.get('event')
        if kind == 'log':
            self.append_log(f"[{event.get('level')}] {event.get('message')}")
        elif kind == 'stage':
            self._add_stage(event)
        elif kind == 'progress':
            self.append_log(f"进度: {event.get('stage')} {event.get('message')}")
        elif kind == 'needs_user':
            self.needs_label.setText(event.get('message', ''))
            self.needs_box.setVisible(True)
        elif kind == 'confirm':
            answer = QMessageBox.question(self, APP_TITLE, event.get('message', ''), QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            self.runner.send('yes' if answer == QMessageBox.StandardButton.Yes else 'no')
        elif kind == 'result':
            self.result_path = Path(event.get('path', ''))
            self.btn_open_result.setEnabled(self.result_path.is_file())
        elif kind == 'finished':
            self.needs_box.setVisible(False)
            # 退出码与 result.json 分别核对
            result_path = Path(event.get('result_path', ''))
            if result_path.is_file():
                result = json.loads(result_path.read_text(encoding='utf-8'))
                self.append_log(f"result.json: status={result.get('status')}，阶段 {len(result.get('stages', []))} 个，run_id={result.get('run_id')}")
                self._runtime_dir = result_path.parent
            else:
                self.append_log('警告：未找到 result.json，请检查 worker 日志')

    def _add_stage(self, event: dict) -> None:
        row = self.stage_table.rowCount()
        self.stage_table.insertRow(row)
        for col, text in enumerate((event.get('name'), event.get('status'), event.get('message'))):
            item = QTableWidgetItem(str(text or ''))
            if col == 1:
                color = {'success': 'darkGreen', 'no_data': 'gray', 'failed': 'red', 'needs_user': 'darkOrange'}.get(str(text), 'black')
                item.setForeground(QColor(color))
            self.stage_table.setItem(row, col, item)

    def append_log(self, text: str) -> None:
        self.log_view.appendPlainText(text)

    def on_finished(self, code: int) -> None:
        self.append_log(f'worker 退出码 {code}')
        self._set_idle()

    # ---------- 结果 ----------
    def open_runtime(self) -> None:
        root = getattr(self, '_runtime_dir', None) or (Path(self.cfg.base_dir) / 'runtime')
        root.mkdir(exist_ok=True)
        os.startfile(root)

    def open_result(self) -> None:
        if self.result_path and self.result_path.is_file():
            os.startfile(self.result_path)


def main(config_path: Path) -> int:
    app = QApplication(sys.argv)
    window = MainWindow(config_path)
    window.show()
    return app.exec()
