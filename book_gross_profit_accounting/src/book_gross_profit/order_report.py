"""华为“订单全字段报表”读取：按年度汇总文件建立 华为合同号 -> 多行 索引。"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
import re

from .excel_io import norm_text, read_rows, to_decimal

REQUIRED = ['华为合同号', '订单版本', '现金折扣金额', '运费', '订单总金额']
# 年度汇总表文件名：订单全字段报表_YYYYMMDD-YYYYMMDD.xlsx
ARCHIVE_PATTERN = re.compile(r'^订单全字段报表_(\d{8})-(\d{8})\.xlsx$')
ALIASES = {
    'key': ['华为合同号'],
    'version': ['订单版本', '订单版本号'],
    'cash_discount': ['现金折扣金额'],
    'freight': ['运费'],
    'total_amount': ['订单总金额'],
}


@dataclass
class OrderLine:
    key: str
    version: Decimal | None
    cash_discount: Decimal | None
    freight: Decimal | None
    total_amount: Decimal | None
    row: int
    source: str


@dataclass
class OrderReport:
    lines: dict[str, list[OrderLine]] = field(default_factory=dict)
    sources: list[str] = field(default_factory=list)

    @classmethod
    def load_dir(cls, archive_dir: Path | None) -> 'OrderReport':
        report = cls()
        if archive_dir is None or not archive_dir.is_dir():
            return report
        for path in sorted(archive_dir.glob('*.xlsx')):
            if not ARCHIVE_PATTERN.match(path.name):
                continue
            report.load_file(path)
        return report

    def load_file(self, path: Path) -> None:
        rows = read_rows(path, REQUIRED, ALIASES)
        for row_no, values in rows:
            key = norm_text(values['key'])
            if not key:
                continue
            self.lines.setdefault(key, []).append(OrderLine(
                key=key, version=to_decimal(values['version']), cash_discount=to_decimal(values['cash_discount']),
                freight=to_decimal(values['freight']), total_amount=to_decimal(values['total_amount']),
                row=row_no, source=str(path)))
        self.sources.append(str(path))
