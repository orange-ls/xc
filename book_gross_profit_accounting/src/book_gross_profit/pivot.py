"""销售明细读取与透视：按 13 个行字段分组求和，等价于 Excel 透视表“表格形式、不显示分类汇总”。"""
from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

from pypinyin import lazy_pinyin

from .excel_io import find_header, find_sheet, iter_table, norm_text, open_book, to_date, to_decimal

ROW_FIELDS = ['出具发票日', '销售员', '销售员编码', '一级部门', '二级部门', '三级部门', '客户名称',
              '下单合同号', '项目名称', '是否直发', '实际税率', '服务产品线', '服务产品线类别']
VALUE_FIELDS = ['返款折扣×汇率', '合同含税金额', '合同不含税金额', '订单成本（利润中心货币）']
REQUIRED_HEADERS = ['销售类型'] + ROW_FIELDS + VALUE_FIELDS
EXCLUDE_SALES_TYPE = '冲红'
PROVISION_TYPE = '预提'
EXTERNAL_KEY = '外购'
# 销售明细用逗号分隔多个单号，外挂表用分号
KEY_SEPARATORS = ';；,，'


@dataclass
class DetailRow:
    row_no: int
    values: dict[str, Any]
    tax: Decimal | None
    key: str


@dataclass
class PivotStats:
    total: int = 0
    excluded: int = 0
    provision: int = 0
    groups: int = 0
    skipped_bad_tax: int = 0


def split_keys(value: Any) -> list[str]:
    text = norm_text(value)
    if not text:
        return []
    for sep in KEY_SEPARATORS[1:]:
        text = text.replace(sep, KEY_SEPARATORS[0])
    return [part.strip() for part in text.split(KEY_SEPARATORS[0]) if part.strip()]


def load_detail(path: Path) -> tuple[list[DetailRow], PivotStats]:
    wb = open_book(path)
    ws = find_sheet(wb, REQUIRED_HEADERS)
    header_row, header = find_header(ws, REQUIRED_HEADERS)
    columns = {name: name for name in REQUIRED_HEADERS}
    stats = PivotStats()
    rows: list[DetailRow] = []
    for row_no, values in iter_table(ws, header, header_row, columns):
        stats.total += 1
        tax = to_decimal(values['实际税率'])
        if tax is None:
            stats.skipped_bad_tax += 1
        rows.append(DetailRow(row_no=row_no, values=values, tax=tax, key=norm_text(values['下单合同号'])))
    return rows, stats


def _sort_value(field: str, value: Any):
    if value is None or value == '':
        return (1, '')
    if field == '出具发票日':
        return (0, value.isoformat())
    if isinstance(value, Decimal):
        return (0, value)
    return (0, ''.join(lazy_pinyin(str(value))))


def pivot(rows: list[DetailRow]) -> tuple[list[dict[str, Any]], list[DetailRow], PivotStats]:
    stats = PivotStats(total=len(rows))
    groups: dict[tuple, dict[str, Any]] = {}
    provision: list[DetailRow] = []
    for detail in rows:
        sales_type = norm_text(detail.values['销售类型'])
        if EXCLUDE_SALES_TYPE in sales_type:
            stats.excluded += 1
            continue
        if sales_type == PROVISION_TYPE:
            stats.provision += 1
            provision.append(detail)
            continue
        key_parts = []
        for name in ROW_FIELDS:
            raw = detail.values[name]
            if name == '出具发票日':
                raw = to_date(raw)
            elif name == '实际税率':
                raw = detail.tax
            else:
                raw = norm_text(raw) or None
            key_parts.append(raw)
        key = tuple(key_parts)
        group = groups.get(key)
        if group is None:
            group = {'values': dict(zip(ROW_FIELDS, key_parts)), 'sums': {name: Decimal(0) for name in VALUE_FIELDS},
                     'rows': 0}
            groups[key] = group
        for name in VALUE_FIELDS:
            amount = to_decimal(detail.values[name])
            if amount is not None:
                group['sums'][name] += amount
        group['rows'] += 1
    ordered = sorted(groups.values(), key=lambda g: tuple(_sort_value(f, g['values'][f]) for f in ROW_FIELDS))
    stats.groups = len(ordered)
    return ordered, provision, stats


def is_exam_voucher(dept2: str, project: str) -> bool:
    return dept2 == '培训' and any(word in project for word in ('考试券', '囤券', '半导体客户培训项目'))
