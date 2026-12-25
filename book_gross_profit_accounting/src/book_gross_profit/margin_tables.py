"""外挂毛利表（毛利表格 / 超聚变毛利表）读取：利润与分析、成本与总价两个 sheet。"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from .excel_io import norm_text, read_rows, to_decimal, to_rate
from .pivot import split_keys

COST_SHEET = '利润与分析'
SUMMARY_SHEET = '成本与总价'
CATEGORY_FREIGHT = '运费'
CATEGORY_DISCOUNT = '现金折扣'


def parse_tax_list(value) -> list[Decimal]:
    """'6%、13%' -> [0.06, 0.13]；0.06 -> [0.06]。"""
    text = norm_text(value)
    rates = []
    if isinstance(value, (int, float)) or (text and '%' not in text and text.replace('.', '', 1).isdigit()):
        rate = to_rate(value)
        if rate is not None:
            rates.append(rate)
        return rates
    for part in text.replace(',', '、').replace('，', '、').replace(';', '、').split('、'):
        rate = to_rate(part)
        if rate is not None:
            rates.append(rate)
    return rates


@dataclass
class CostLine:
    po: str
    category: str
    taxes: list[Decimal]
    amount: Decimal | None
    row: int

    @property
    def tax(self) -> Decimal | None:
        return self.taxes[0] if len(self.taxes) == 1 else None


@dataclass
class SummaryLine:
    po: str
    taxes: list[Decimal]
    analysis_cost: Decimal | None
    contract_amount: Decimal | None
    margin_rate: Decimal | None
    incentive: Decimal | None
    row: int


@dataclass
class MarginTable:
    name: str
    path: Path
    costs: dict[str, list[CostLine]] = field(default_factory=dict)
    summaries: dict[str, list[SummaryLine]] = field(default_factory=dict)
    skipped: int = 0

    @classmethod
    def load(cls, name: str, path: Path) -> 'MarginTable':
        table = cls(name=name, path=path)
        cost_rows = read_rows(path, ['厂商PO号', '成本', '合同类型/税率', '成本金额'], {
            'po': ['厂商PO号'], 'category': ['成本'], 'tax': ['合同类型/税率'], 'amount': ['成本金额']})
        for row_no, values in cost_rows:
            keys = split_keys(values['po'])
            category = norm_text(values['category'])
            if not keys or category not in (CATEGORY_FREIGHT, CATEGORY_DISCOUNT):
                continue
            for key in keys:
                table.costs.setdefault(key, []).append(CostLine(
                    po=key, category=category, taxes=parse_tax_list(values['tax']),
                    amount=to_decimal(values['amount']), row=row_no))
        summary_rows = read_rows(path, ['厂商PO号', '分析成本', '税率', '合同金额', '毛利率', '激励金额'], {
            'po': ['厂商PO号'], 'analysis_cost': ['分析成本'], 'tax': ['税率'], 'contract_amount': ['合同金额'],
            'margin_rate': ['毛利率'], 'incentive': ['激励金额']})
        for row_no, values in summary_rows:
            keys = split_keys(values['po'])
            if not keys:
                table.skipped += 1
                continue
            line = SummaryLine(po=norm_text(values['po']), taxes=parse_tax_list(values['tax']),
                               analysis_cost=to_decimal(values['analysis_cost']),
                               contract_amount=to_decimal(values['contract_amount']),
                               margin_rate=to_rate(values['margin_rate']), incentive=to_decimal(values['incentive']),
                               row=row_no)
            for key in keys:
                table.summaries.setdefault(key, []).append(line)
        return table

    def pick_cost(self, key: str, category: str, tax: Decimal | None) -> CostLine | None:
        """Q7：多行时优先税率一致的行，税率也相同取后一行。"""
        candidates = [line for line in self.costs.get(key, []) if line.category == category]
        if not candidates:
            return None
        if tax is not None:
            same_tax = [line for line in candidates if line.tax == tax]
            if same_tax:
                return same_tax[-1]
        return candidates[-1]

    def has_tax_groups(self, key: str, category: str, taxes: set[Decimal]) -> bool:
        found = {line.tax for line in self.costs.get(key, []) if line.category == category}
        return taxes and taxes <= found
