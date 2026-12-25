"""表格读取：真实格式识别、表头行探测、按表头名取值、数值与日期解析。"""
from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterator

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from .config import ConfigError


class TableError(Exception):
    pass


def sniff_format(path: Path) -> str:
    """.xls 可能是 HTML/CSV，先看文件头再选读取器。"""
    with open(path, 'rb') as handle:
        head = handle.read(8)
    if head.startswith(b'PK'):
        return 'xlsm' if path.suffix.lower() == '.xlsm' else 'xlsx'
    if head.startswith(b'\xd0\xcf\x11\xe0'):
        return 'xls'
    with open(path, 'rb') as handle:
        text = handle.read(512).lstrip().lower()
    if text.startswith(b'<'):
        return 'html'
    return 'csv'


def open_book(path: Path, read_only: bool = True, data_only: bool = True, keep_vba: bool = False):
    fmt = sniff_format(path)
    if fmt not in ('xlsx', 'xlsm'):
        raise TableError(f'暂不支持的表格格式 {fmt}: {path}（请先另存为 xlsx）')
    # 宏只读取数据，不保留也不执行
    return load_workbook(path, read_only=read_only, data_only=data_only,
                         keep_vba=keep_vba and fmt == 'xlsm')


def _is_blank(row: tuple) -> bool:
    return all(v is None or (isinstance(v, str) and not v.strip()) for v in row)


def find_header(ws: Worksheet, required: list[str], max_scan: int = 20) -> tuple[int, dict[str, int]]:
    """在前 max_scan 行内找到包含全部必需表头的那一行。"""
    names = {name.strip() for name in required}
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=max_scan, values_only=True), start=1):
        present = {str(v).strip() for v in row if v is not None}
        if names <= present:
            header = {}
            for col_idx, value in enumerate(row):
                key = str(value).strip() if value is not None else ''
                if key and key not in header:
                    header[key] = col_idx
            return row_idx, header
    raise TableError(f'{ws.title} 前 {max_scan} 行未找到表头: {sorted(names)}')


def find_sheet(wb, required: list[str]) -> Worksheet:
    errors = []
    for ws in wb.worksheets:
        try:
            find_header(ws, required)
            return ws
        except TableError as exc:
            errors.append(str(exc))
    raise TableError('工作簿中没有包含必需列的工作表: ' + '；'.join(errors))


def alias_column(header: dict[str, int], aliases: list[str]) -> int | None:
    for name in aliases:
        if name in header:
            return header[name]
    return None


def read_full_table(path: Path, required: list[str]) -> tuple[list[str], list[list]]:
    """整表原始读取：返回按列序排列的表头与数据行，用于需要原样写回的场景。"""
    wb = open_book(path)
    try:
        ws = find_sheet(wb, required)
        header_row, header = find_header(ws, required)
        width = max(header.values()) + 1
        names = [''] * width
        for name, idx in header.items():
            names[idx] = name
        rows = [list(row[:width]) for row in ws.iter_rows(min_row=header_row + 1, max_col=width, values_only=True)
                if not _is_blank(row)]
        return names, rows
    finally:
        wb.close()


def read_rows(path: Path, required: list[str], aliases: dict[str, list[str]]) -> list[tuple[int, dict[str, Any]]]:
    """按表头名（含别名）读取，返回 (Excel 行号, 字段 -> 值) 列表。"""
    wb = open_book(path)
    try:
        ws = find_sheet(wb, required)
        header_row, header = find_header(ws, required)
        columns = {}
        for field, names in aliases.items():
            idx = alias_column(header, names)
            if idx is not None:
                columns[idx] = field
        width = max(header.values()) + 1
        rows = []
        for row_no, row in enumerate(ws.iter_rows(min_row=header_row + 1, max_col=width, values_only=True),
                                     start=header_row + 1):
            if _is_blank(row):
                continue
            rows.append((row_no, {field: row[idx] for idx, field in columns.items()}))
        return rows
    finally:
        wb.close()


def iter_table(ws: Worksheet, header: dict[str, int], header_row: int,
               columns: dict[str, str]) -> Iterator[tuple[int, dict[str, Any]]]:
    reverse = {header[title]: field for field, title in columns.items() if title in header}
    max_col = max(header.values()) + 1
    for row_no, row in enumerate(ws.iter_rows(min_row=header_row + 1, max_col=max_col, values_only=True),
                                 start=header_row + 1):
        if _is_blank(row):
            continue
        yield row_no, {field: row[idx] for idx, field in reverse.items()}


def norm_text(value: Any) -> str:
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).replace('\u3000', ' ').strip()


def to_decimal(value: Any) -> Decimal | None:
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, str):
        text = value.strip().replace(',', '').replace('，', '')
        if text.startswith('(') and text.endswith(')'):
            text = '-' + text[1:-1]
    else:
        text = str(value)
    try:
        return Decimal(text)
    except InvalidOperation:
        return None


def to_rate(value: Any) -> Decimal | None:
    """'13%' -> 0.13；0.13 -> 0.13；错误值/空 -> None。"""
    if isinstance(value, str) and value.strip().endswith('%'):
        number = to_decimal(value.strip()[:-1])
        return number / 100 if number is not None else None
    return to_decimal(value)


def to_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = norm_text(value)
    if not text:
        return None
    for fmt in ('%Y-%m-%d', '%Y/%m/%d', '%Y%m%d', '%Y-%m-%d %H:%M:%S', '%Y/%m/%d %H:%M:%S'):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def to_datetime(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    day = to_date(value)
    return datetime.combine(day, datetime.min.time()) if day else None


def require_path(cfg, key: str, label: str) -> Path:
    path = cfg.resolve_path(key)
    if path is None or not path.is_file():
        raise ConfigError(f'{label}文件不存在或未配置（{key}）: {path}')
    return path
