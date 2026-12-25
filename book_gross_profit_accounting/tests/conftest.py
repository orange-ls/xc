"""公共测试夹具：样例文件缺失时跳过依赖样例的测试。"""
from __future__ import annotations

from pathlib import Path

import pytest

FILES = Path(__file__).resolve().parents[1] / 'files'


@pytest.fixture(scope='session')
def files_dir() -> Path:
    return FILES


@pytest.fixture(scope='session')
def sales_detail(files_dir) -> Path:
    path = files_dir / 'FY26-Q3销售明细.xlsx'
    if not path.is_file():
        pytest.skip('缺少样例销售明细')
    return path


@pytest.fixture(scope='session')
def margin_table_path(files_dir) -> Path:
    path = files_dir / '毛利表格2026.xlsx'
    if not path.is_file():
        pytest.skip('缺少样例毛利表格')
    return path
