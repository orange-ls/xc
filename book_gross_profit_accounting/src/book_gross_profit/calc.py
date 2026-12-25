"""账面毛利输出列定义与基础公式。"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from typing import Any

# (列字母, 字段名)；第 1 行分组表头按范围给出
OUTPUT_COLUMNS = [
    ('A', '出具发票日'), ('B', '实际销售员名称'), ('C', '行项目销售员'), ('D', '一级部门'), ('E', '二级部门'),
    ('F', '三级部门'), ('G', '客户名称'), ('H', '下单合同号'), ('I', '项目名称'), ('J', '是否直发'),
    ('K', '返款折扣×汇率'), ('L', '合同金额'), ('M', '合同税后金额'), ('N', '成本总价'), ('O', '税率'),
    ('P', '毛利'), ('Q', '毛利率'), ('R', '运费'), ('S', '现金返点'), ('T', '总成本'), ('U', '毛利表激励'),
    ('V', '实际毛利率'), ('W', '毛利率差异'), ('X', '备注'), ('Y', '毛利表毛利率'), ('Z', '类型'),
    ('AA', '产品线'), ('AB', '服务产品线'), ('AC', '服务产品线类别'), ('AD', '毛利表合同金额'),
]
GROUP_HEADERS = [('销售日报', 'H', 'Q'), ('采购毛利', 'R', 'U'), ('实际统计', 'W', 'AD')]
FIELD_NAMES = [name for _, name in OUTPUT_COLUMNS]
RATE_FIELDS = {'税率', '毛利率', '实际毛利率', '毛利率差异', '毛利表毛利率'}
AMOUNT_FIELDS = {'返款折扣×汇率', '合同金额', '合同税后金额', '成本总价', '毛利', '运费', '现金返点', '总成本',
                 '毛利表激励', '毛利表合同金额'}
DATE_FIELDS = {'出具发票日'}
TEXT_FIELDS = {'行项目销售员', '下单合同号'}
CENT = Decimal('0.01')
REMARK_RATE_OK = '毛利率ok'
REMARK_INCENTIVE = '激励需检查'
REMARK_CHECK = '待检查'
REMARK_PROVISION = '预提'


def money(value: Decimal | None) -> Decimal | None:
    return value.quantize(CENT, rounding=ROUND_HALF_UP) if value is not None else None


@dataclass
class ResultRow:
    row_no: int
    source: str
    values: dict[str, Any] = field(default_factory=dict)
    remark: str = ''
    # 匹配过程中的中间标记
    unresolved: bool = False
    keys: list[str] = field(default_factory=list)
    tax: Decimal | None = None
    # 订单全字段报表各行对本行现金返点的贡献，用于共用行拆分
    order_parts: dict[int, Decimal] = field(default_factory=dict)

    def compute_totals(self) -> None:
        """总成本 = 成本总价 + 运费 + 现金返点；毛利、毛利率、毛利率差异依次计算。"""
        cost = self.values.get('成本总价')
        freight = self.values.get('运费')
        rebate = self.values.get('现金返点')
        total = cost if cost is not None else Decimal(0)
        if total == 0 and freight is None and rebate is None:
            self.values['总成本'] = None
        else:
            for part in (freight, rebate):
                if part is not None:
                    total += part
            self.values['总成本'] = total
        net = self.values.get('合同税后金额')
        if net is None and total == 0:
            self.values['毛利'] = None
        else:
            self.values['毛利'] = (net or Decimal(0)) - total
        if net and self.values['毛利'] is not None:
            self.values['毛利率'] = self.values['毛利'] / net
        else:
            # 合同税后金额为 0/空时毛利率留空（Q4）
            self.values['毛利率'] = None
        rate = self.values.get('毛利率')
        table_rate = self.values.get('毛利表毛利率')
        if rate is not None and table_rate is not None:
            self.values['毛利率差异'] = rate - table_rate
        else:
            self.values['毛利率差异'] = None

    def finalize(self) -> None:
        for name, value in list(self.values.items()):
            if name in AMOUNT_FIELDS and isinstance(value, Decimal):
                self.values[name] = money(value)
