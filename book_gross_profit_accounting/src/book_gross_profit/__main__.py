"""入口：不带 --worker 时启动 GUI；带 --worker 时以独立进程运行流水线（CLI 与 GUI 共用）。"""
from __future__ import annotations

import argparse
from datetime import date
import os
from pathlib import Path
import shutil
import sys
import traceback


def app_root() -> Path:
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]


def bundled_example() -> Path:
    """单文件（onefile）exe 没有外部 config 目录，示例配置打在包内 _MEIPASS/config 下。"""
    base = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parents[2]))
    return base / 'config' / 'config.example.yaml'


def default_config() -> Path:
    root = app_root()
    config_dir = root / 'config'
    target = config_dir / 'config.yaml'
    if not target.is_file():
        source = config_dir / 'config.example.yaml'
        if not source.is_file():
            source = bundled_example()
        config_dir.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(source, target)
    return target


def parse_date(text: str | None) -> date | None:
    if not text:
        return None
    from datetime import datetime
    return datetime.strptime(text, '%Y-%m-%d').date()


def attach_std_streams() -> None:
    """PyInstaller windowed 模式下 sys.stdin/stdout/stderr 为 None；
    QProcess 已给子进程接好管道句柄，这里重新接到 Python 流上，否则事件输出与人工确认都无法工作。"""
    if os.name != 'nt':
        return
    import ctypes
    import msvcrt
    kernel32 = ctypes.windll.kernel32
    kernel32.GetStdHandle.restype = ctypes.c_void_p
    for name, code, mode in (('stdin', -10, 'r'), ('stdout', -11, 'w'), ('stderr', -12, 'w')):
        if getattr(sys, name) is not None:
            continue
        handle = kernel32.GetStdHandle(code)
        if handle in (None, 0, ctypes.c_void_p(-1).value):
            continue
        try:
            fd = msvcrt.open_osfhandle(handle, os.O_RDONLY if mode == 'r' else os.O_WRONLY)
            stream = os.fdopen(fd, mode, encoding='utf-8', errors='replace',
                               buffering=-1 if mode == 'r' else 1, closefd=False)
        except OSError:
            continue
        setattr(sys, name, stream)


def run_worker(args: argparse.Namespace) -> int:
    attach_std_streams()
    for stream in (sys.stdout, sys.stderr, sys.stdin):
        if stream is not None and hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8')
    from book_gross_profit.config import AppConfig
    from book_gross_profit.pipeline import Pipeline, RunOptions
    from book_gross_profit.runtime import RunContext

    root = app_root()
    try:
        cfg = AppConfig.load(args.config or default_config())
        secrets = [str(cfg.get('huawei.password') or ''), str(cfg.get('huawei.account') or '')]
        ctx = RunContext(root / 'runtime', secrets=secrets, interactive=False)
        options = RunOptions(mode=args.mode, stage=args.stage, start=parse_date(args.start), end=parse_date(args.end),
                             overwrite=args.overwrite, sales_detail=Path(args.sales) if args.sales else None)
        status = Pipeline(cfg, ctx, options).run()
        ctx.finish(status, '完成' if status in ('success', 'no_data') else status)
        return 0 if status in ('success', 'no_data') else 1
    except Exception as exc:  # noqa: BLE001
        print(f'ERROR: {exc}', file=sys.stderr, flush=True)
        traceback.print_exc(file=sys.stderr)
        try:
            ctx.finish('failed', str(exc))
        except Exception:  # noqa: BLE001
            pass
        return 1


def run_gui(args: argparse.Namespace) -> int:
    from book_gross_profit.gui.main_window import main
    return main(args.config or default_config())


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='账面毛利核算工具')
    parser.add_argument('--config', help='配置文件路径，默认 config/config.yaml')
    parser.add_argument('--worker', action='store_true', help='以独立进程运行流水线（供 GUI 调用）')
    parser.add_argument('--mode', default='demo', choices=['demo', 'preview', 'live'])
    parser.add_argument('--stage', default='all', choices=['all', 'download', 'build', 'pivot', 'publish'],
                        help='all=下载+生成+发布，download=仅下载合并，pivot/build=仅生成不写文件，publish=生成并发布')
    parser.add_argument('--start', help='下载开始日期 YYYY-MM-DD')
    parser.add_argument('--end', help='下载结束日期 YYYY-MM-DD')
    parser.add_argument('--overwrite', default='ask', choices=['ask', 'yes', 'no', 'copy'],
                        help='no/copy 表示不覆盖旧 sheet，写到带 run_id 的新 sheet')
    parser.add_argument('--sales', help='覆盖配置中的销售明细路径')
    args = parser.parse_args(argv)
    if args.worker:
        return run_worker(args)
    return run_gui(args)


if __name__ == '__main__':
    sys.exit(main())
