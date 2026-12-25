"""PyInstaller 打包：产物 dist/<时间>/账面毛利核算工具/。
默认 onedir（exe + _internal 目录）；--onefile 打成单个 exe（启动时解压到临时目录，较慢）。
"""
import argparse
from datetime import datetime
import os
from pathlib import Path
import shutil
import subprocess
import sys

APP_NAME = '账面毛利核算工具'


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--console', action='store_true')
    parser.add_argument('--prepare-only', action='store_true')
    parser.add_argument('--onefile', action='store_true', help='打成单个 exe（启动较慢）')
    args = parser.parse_args()
    root = Path(__file__).resolve().parents[1]
    stamp = datetime.now().strftime('%Y%m%d-%H%M%S-%f')
    destination = root / 'dist' / stamp
    work = root / 'build' / stamp
    if args.prepare_only:
        print('Entry:', root / 'main.py')
        print('Output:', destination / APP_NAME)
        print('Layout:', 'onefile' if args.onefile else 'onedir')
        print('Includes: application code, Qt runtime, config/config.example.yaml')
        print('Excludes: config/config.yaml, runtime/, files/')
        return
    work.mkdir(parents=True)
    spec = work / f'{APP_NAME}.spec'
    # 示例配置打进包内，onefile 首次启动可从包内释放生成 config/config.yaml
    if args.onefile:
        bundle = f'''exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name={APP_NAME!r},
    console={args.console!r}, disable_windowed_traceback=False)
'''
    else:
        bundle = f'''exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name={APP_NAME!r},
    console={args.console!r}, disable_windowed_traceback=False)
coll = COLLECT(exe, a.binaries, a.datas, name={APP_NAME!r})
'''
    # Qt 动态库按 PyQt6 钩子从锁定的 wheel 收集；Playwright 驱动由目标机 Chrome 提供
    spec.write_text(f'''from PyInstaller.utils.hooks import collect_dynamic_libs
a = Analysis([{str(root / 'main.py')!r}], pathex=[{str(root)!r}],
    binaries=collect_dynamic_libs('PyQt6'),
    datas=[({str(root / 'config/config.example.yaml')!r}, 'config')],
    hiddenimports=['PyQt6.sip'],
    hookspath=[{str(root / 'packaging_hooks')!r}], excludes=['PyQt5','PySide2','PySide6'])
a.scripts = [script for script in a.scripts if 'pyi_rth_pyqt6' not in script[0]]
pyz = PYZ(a.pure)
{bundle}''', encoding='utf-8')
    env = os.environ.copy()
    temporary = work / 'tmp'
    temporary.mkdir()
    env['TEMP'] = env['TMP'] = str(temporary)
    env['PYINSTALLER_CONFIG_DIR'] = str(root / 'build/pyinstaller-cache')
    command = [sys.executable, '-X', 'utf8', '-m', 'PyInstaller', '--noconfirm', '--clean',
               '--distpath', str(destination), '--workpath', str(work / 'work'), str(spec)]
    subprocess.run(command, cwd=root, env=env, check=True)
    output = destination / APP_NAME
    if not args.onefile:
        config = output / 'config'
        config.mkdir()
        shutil.copyfile(root / 'config/config.example.yaml', config / 'config.example.yaml')
    print('Built:', output)


if __name__ == '__main__':
    main()
