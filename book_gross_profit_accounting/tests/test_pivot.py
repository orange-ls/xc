from decimal import Decimal

from book_gross_profit.excel_io import to_date, to_decimal, to_rate
from book_gross_profit.pivot import load_detail, pivot


def test_pivot_sample_counts(sales_detail):
    rows, stats = load_detail(sales_detail)
    assert stats.total == 2095
    groups, provisions, stats = pivot(rows)
    assert stats.excluded == 85
    assert len(provisions) == 71
    # 独立计算：排除冲红与预提后按 13 个行字段去重
    keys = set()
    for detail in rows:
        if '冲红' in str(detail.values['销售类型']) or detail.values['销售类型'] == '预提':
            continue
        keys.add(tuple(str(detail.values[name]) for name in
                       ('出具发票日', '销售员', '销售员编码', '一级部门', '二级部门', '三级部门', '客户名称',
                        '下单合同号', '项目名称', '是否直发', '实际税率', '服务产品线', '服务产品线类别')))
    assert len(groups) == len(keys) == stats.groups


def test_salesman_code_keeps_leading_zero(sales_detail):
    rows, _ = load_detail(sales_detail)
    codes = {str(r.values['销售员编码']) for r in rows if r.values['销售员编码']}
    assert any(code.startswith('0') for code in codes)


def test_parsers():
    assert to_rate('13%') == Decimal('0.13')
    assert to_rate(0.06) == Decimal('0.06')
    assert to_rate('#DIV/0!') is None
    assert to_decimal('1,234.50') == Decimal('1234.50')
    assert to_date('2026-07-02').isoformat() == '2026-07-02'
