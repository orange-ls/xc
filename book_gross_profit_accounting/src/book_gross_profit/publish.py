"""结果发布：在销售明细工作簿中写入 账面毛利 sheet，临时文件校验后同卷替换。"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path
import os
import shutil

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .calc import AMOUNT_FIELDS, DATE_FIELDS, FIELD_NAMES, GROUP_HEADERS, OUTPUT_COLUMNS, RATE_FIELDS, ResultRow
from .xlsx_patch import PatchError, patch_xlsx, sheet_names

SHEET_NAME = '账面毛利'
AMOUNT_FORMAT = '#,##0.00'
RATE_FORMAT = '0.00%'
DATE_FORMAT = 'yyyy-mm-dd'

# 表头两行样式按参考文件 真实FY26-Q3销售明细.xlsx 的 账面毛利 设置（固定 RGB，不依赖工作簿主题）
HEADER_FONT = Font(name='微软雅黑', size=9, color='FF000000')
HEADER_FONT_RED = Font(name='微软雅黑', size=9, color='FFFF0000')
HEADER_ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
HEADER_ALIGN_WRAP = Alignment(horizontal='center', vertical='center', wrap_text=True)
HEADER_ALIGN_H = Alignment(horizontal='center')
HEADER_ALIGN_V = Alignment(vertical='center')
HEADER_THIN = Side(style='thin')
FILL_GRAY_BLUE = PatternFill('solid', fgColor='FFADB9CA')
FILL_GRAY = PatternFill('solid', fgColor='FFC9C9C9')
FILL_DARK_GRAY = PatternFill('solid', fgColor='FFBFBFBF')
FILL_YELLOW = PatternFill('solid', fgColor='FFFFFF00')
FILL_LIGHT_BLUE = PatternFill('solid', fgColor='FFB4C7E7')
HEADER_WIDTHS = {
    'A': 9.58, 'B': 9.0, 'C': 9.66, 'D': 8.91, 'E': 13.0, 'F': 13.0, 'G': 11.58, 'H': 25.66,
    'I': 11.91, 'J': 7.91, 'K': 8.33, 'L': 12.91, 'M': 11.25, 'N': 10.58, 'O': 7.41, 'P': 12.41,
    'Q': 12.91, 'R': 9.41, 'S': 14.08, 'T': 11.58, 'U': 9.33, 'V': 7.91, 'W': 13.0, 'X': 8.0,
    'Y': 9.25, 'Z': 13.0, 'AA': 13.0, 'AB': 13.0, 'AC': 13.0, 'AD': 13.0,
}


class PublishError(Exception):
    pass


@dataclass
class PublishResult:
    path: Path
    sheet: str
    rows: int
    backup: Path | None


def _cell(value):
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, datetime):
        return value.date()
    return value


def _header_border(left: bool, right: bool, top: bool = True, bottom: bool = True) -> Border:
    return Border(left=HEADER_THIN if left else None, right=HEADER_THIN if right else None,
                  top=HEADER_THIN if top else None, bottom=HEADER_THIN if bottom else None)


def _style_header(ws) -> None:
    """两行表头样式：分组色带 + 细边框 + 居中换行，行高与列宽按参考表。"""
    row1_fills = {col: FILL_GRAY_BLUE for col in range(1, 16)}
    row1_fills[22] = row1_fills[23] = FILL_GRAY
    row1_fills[24] = FILL_DARK_GRAY
    row1_fills[25] = FILL_YELLOW
    for col in range(26, 30):
        row1_fills[col] = FILL_LIGHT_BLUE
    # 第一行的竖线只放在分组边界（A 左边、O 右边、R 左边、U 右边、V/W 左边、X 之后每列四边框）
    left_edges = {1, 18, 22, 23, 24, 25, 26, 27, 28, 29}
    right_edges = {15, 21, 24, 25, 26, 27, 28, 29}
    for col in range(1, 30):
        cell = ws.cell(row=1, column=col)
        cell.font = HEADER_FONT
        if col in row1_fills:
            cell.fill = row1_fills[col]
        cell.border = _header_border(col in left_edges, col in right_edges)
        cell.alignment = (HEADER_ALIGN_CENTER if col <= 15 or 22 <= col <= 23
                          else HEADER_ALIGN_H if col <= 21 else HEADER_ALIGN_V)
    for col in range(1, 30):
        cell = ws.cell(row=2, column=col)
        if col == 25:
            cell.font = HEADER_FONT_RED
            cell.fill = FILL_YELLOW
        else:
            cell.font = HEADER_FONT
            cell.fill = (FILL_GRAY_BLUE if col <= 15 else FILL_GRAY if col <= 23
                         else FILL_DARK_GRAY if col == 24 else FILL_LIGHT_BLUE)
        cell.border = _header_border(True, True)
        cell.alignment = HEADER_ALIGN_WRAP
    ws.row_dimensions[1].height = 13
    ws.row_dimensions[2].height = 30
    for letter, width in HEADER_WIDTHS.items():
        ws.column_dimensions[letter].width = width


def _write_sheet(ws, rows: list[ResultRow]) -> None:
    for title, start, end in GROUP_HEADERS:
        ws[f'{start}1'] = title
    for index, (_, name) in enumerate(OUTPUT_COLUMNS, start=1):
        ws.cell(row=2, column=index, value=name)
    for r, row in enumerate(rows, start=3):
        for c, (_, name) in enumerate(OUTPUT_COLUMNS, start=1):
            # 备注优先取 ResultRow.remark，兼容只写入 values['备注'] 的场景
            if name == '备注':
                value = row.remark or row.values.get(name)
            else:
                value = row.values.get(name)
            cell = ws.cell(row=r, column=c, value=_cell(value))
            if name in AMOUNT_FIELDS:
                cell.number_format = AMOUNT_FORMAT
            elif name in RATE_FIELDS:
                cell.number_format = RATE_FORMAT
            elif name in DATE_FIELDS:
                cell.number_format = DATE_FORMAT
    ws.freeze_panes = 'A3'
    _style_header(ws)


def _backup_sheet(target: Path, sheet_name: str, backup_dir: Path) -> Path:
    from openpyxl import Workbook
    wb = load_workbook(target, read_only=True)
    try:
        ws = wb[sheet_name]
        book = Workbook()
        out = book.active
        out.title = SHEET_NAME
        for row in ws.iter_rows(values_only=True):
            out.append(list(row))
    finally:
        wb.close()
    backup_dir.mkdir(parents=True, exist_ok=True)
    path = backup_dir / 'backup_账面毛利.xlsx'
    book.save(path)
    return path


def publish(target: Path, rows: list[ResultRow], overwrite: bool, run_id: str, backup_dir: Path) -> PublishResult:
    if not target.is_file():
        raise PublishError(f'销售明细文件不存在: {target}')
    try:
        names = sheet_names(target)
    except (OSError, Exception) as exc:  # noqa: BLE001
        raise PublishError(f'无法打开销售明细文件（可能被 Excel 占用）: {exc}') from exc
    backup = None
    sheet_name = SHEET_NAME
    if SHEET_NAME in names:
        if overwrite:
            backup = _backup_sheet(target, SHEET_NAME, backup_dir)
        else:
            sheet_name = f'{SHEET_NAME}_{run_id}'

    tmp = target.with_name(f'.{target.stem}.{run_id}.tmp{target.suffix}')
    try:
        # 只替换/新增账面毛利 sheet，其余部件（含销售明细公式缓存、外链）原样保留
        patch_xlsx(target, tmp, sheet_name, rows, _write_sheet)
    except PermissionError as exc:
        tmp.unlink(missing_ok=True)
        raise PublishError(f'目标文件被占用，无法写入: {target}') from exc
    except (PatchError, OSError) as exc:
        tmp.unlink(missing_ok=True)
        raise PublishError(f'写入账面毛利失败: {exc}') from exc
    try:
        _validate(tmp, sheet_name, len(rows))
    except Exception:
        tmp.unlink(missing_ok=True)
        raise
    try:
        os.replace(tmp, target)
    except PermissionError as exc:
        tmp.unlink(missing_ok=True)
        raise PublishError(f'目标文件被 Excel 占用，已保留原文件: {target}') from exc
    return PublishResult(path=target, sheet=sheet_name, rows=len(rows), backup=backup)


def _validate(path: Path, sheet_name: str, expected_rows: int) -> None:
    wb = load_workbook(path)
    try:
        if sheet_name not in wb.sheetnames:
            raise PublishError('临时文件缺少 账面毛利 sheet')
        ws = wb[sheet_name]
        header = [ws.cell(row=2, column=c).value for c in range(1, len(FIELD_NAMES) + 1)]
        if header != FIELD_NAMES:
            raise PublishError('临时文件表头校验失败')
        actual = sum(1 for r in range(3, ws.max_row + 1) if any(ws.cell(row=r, column=c).value is not None
                                                               for c in range(1, len(FIELD_NAMES) + 1)))
        if actual != expected_rows:
            raise PublishError(f'临时文件行数校验失败: 期望 {expected_rows}，实际 {actual}')
        for name, fmt in (('出具发票日', DATE_FORMAT), ('税率', RATE_FORMAT), ('成本总价', AMOUNT_FORMAT)):
            col = FIELD_NAMES.index(name) + 1
            if expected_rows and ws.cell(row=3, column=col).number_format != fmt:
                raise PublishError(f'临时文件 {name} 列数字格式校验失败')
    finally:
        wb.close()


def copy_for_demo(source: Path, destination: Path) -> Path:
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, destination)
    return destination
