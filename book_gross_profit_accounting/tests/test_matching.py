from decimal import Decimal

from book_gross_profit.audit import AuditLog
from book_gross_profit.calc import REMARK_CHECK, REMARK_PROVISION, REMARK_RATE_OK
from book_gross_profit.margin_tables import CostLine, MarginTable, SummaryLine
from book_gross_profit.matching import Matcher
from book_gross_profit.order_report import OrderLine, OrderReport

D = Decimal


def group(key, tax='0.06', contract='100000', net='94339.62', cost='80000', dept2='华东区', project='普通项目', rebate='0'):
    tax = D(tax)
    return {'values': {'出具发票日': None, '销售员': '张三', '销售员编码': '00076668', '一级部门': '服务销售',
                       '二级部门': dept2, '三级部门': '南京', '客户名称': '客户', '下单合同号': key,
                       '项目名称': project, '是否直发': '是', '实际税率': tax, '服务产品线': None,
                       '服务产品线类别': None},
            'sums': {'返款折扣×汇率': D(rebate), '合同含税金额': D(contract), '合同不含税金额': D(net),
                     '订单成本（利润中心货币）': D(cost)}, 'rows': 1}


def run(groups, orders=None, margin=None, sup=None):
    orders = orders or OrderReport()
    margin = margin or MarginTable(name='m', path='m.xlsx')
    sup = sup or MarginTable(name='s', path='s.xlsx')
    return Matcher(D('1'), orders, margin, sup, AuditLog()).run(groups, [])


def test_external_row_not_matched():
    rows = run([group('外购', cost='1000')])
    row = rows[0]
    assert row.values['运费'] is None and row.values['现金返点'] is None
    assert row.values['总成本'] == D('1000.00')
    assert row.remark == '' and not row.unresolved


def test_exam_voucher_anchor():
    # 方案 10.1：1Y040324120052 成本 71655.68 × 0.015 = 1074.8352
    rows = run([group('1Y040324120052', cost='71655.68', dept2='培训', project='半导体客户培训项目PRO1')])
    row = rows[0]
    assert row.values['运费'] == D('0.00')
    assert row.values['现金返点'] == D('1074.84')
    assert row.values['毛利表毛利率'] == row.values['毛利率']
    assert row.values['毛利率差异'] == 0


def test_order_report_anchor():
    # 方案 10.1：1Y01042603270V 税率 0.13，运费原值 -884.38 → 782.64
    orders = OrderReport()
    orders.lines['1Y01042603270V'] = [
        OrderLine('1Y01042603270V', D('1'), D('100'), D('-884.38'), D('105459.32') * D('1.13'), 2, 'o.xlsx'),
        OrderLine('1Y01042603270V', D('2'), D('200'), D('-10'), D('999'), 3, 'o.xlsx'),
    ]
    rows = run([group('1Y01042603270V', tax='0.13', cost='105459.32')], orders=orders)
    row = rows[0]
    # 订单总金额/(1+0.13) 命中第一行，而非版本更新的第二行
    assert row.values['运费'] == D('782.64')
    assert row.values['现金返点'] == D('88.50')


def test_split_rebate_by_cost_share():
    # 方案 6.1：1Y019726080037 两行成本 138190 / 21590.15，现金返点 2433.2075 按 0.86 / 0.14 拆分
    orders = OrderReport()
    orders.lines['1Y019726080037'] = [OrderLine('1Y019726080037', D('1'), D('2433.2075') * D('1.06'), None, D('181187.21'), 2, 'o.xlsx')]
    rows = run([group('1Y019726080037', cost='138190'), group('1Y019726080037', cost='21590.15')], orders=orders)
    rebates = sorted(r.values['现金返点'] for r in rows)
    total = sum(rebates)
    assert abs(total - D('2433.21')) <= D('0.01')
    # 文档中的 0.86 / 0.14 为约数
    assert abs(rebates[0] / total - D('0.135')) < D('0.001')
    assert abs(rebates[1] / total - D('0.865')) < D('0.001')


def test_negative_contract_flips_signs():
    orders = OrderReport()
    orders.lines['NEG'] = [OrderLine('NEG', D('1'), D('100'), D('50'), D('0'), 2, 'o.xlsx')]
    rows = run([group('NEG', contract='-1000', net='-943.39', cost='-800')], orders=orders)
    assert rows[0].values['运费'] == D('-47.17')
    assert rows[0].values['现金返点'] == D('-94.34')


def test_margin_table_fallback_and_two_tax():
    margin = MarginTable(name='m', path='m.xlsx')
    margin.costs['HYX1'] = [CostLine('HYX1', '现金折扣', [D('0.06')], D('53'), 2),
                            CostLine('HYX1', '现金折扣', [D('0.13')], D('27.74'), 3),
                            CostLine('HYX1', '运费', [D('0.06')], D('10.6'), 4)]
    # 两税率：各行直接取对应税率组的现金折扣金额，不除税（Q13）
    rows = run([group('HYX1', tax='0.06'), group('HYX1', tax='0.13')], margin=margin)
    by_tax = {r.tax: r for r in rows}
    assert by_tax[D('0.06')].values['现金返点'] == D('53.00')
    assert by_tax[D('0.13')].values['现金返点'] == D('27.74')
    # 单税率时按 (1+行税率) 还原
    rows = run([group('HYX1', tax='0.06')], margin=margin)
    assert rows[0].values['现金返点'] == D('50.00')
    assert rows[0].values['运费'] == D('10.00')


def test_group_margin_rate_ok():
    # 6.2 税率相同：两行合同金额相加 = 外挂合同金额，总成本相加 = 分析成本 → 毛利率ok
    margin = MarginTable(name='m', path='m.xlsx')
    margin.summaries['G1'] = [SummaryLine('G1', [D('0.06')], D('170000'), D('300000'), D('0.03'), D('500'), 5)]
    rows = run([group('G1', contract='200000', cost='100000'), group('G1', contract='100000', cost='70000')], margin=margin)
    assert all(r.values['毛利表毛利率'] == D('0.03') for r in rows)
    assert all(r.remark.startswith(REMARK_RATE_OK) for r in rows)
    # 合并行激励只填第一行（Q15）
    assert rows[0].values['毛利表激励'] == D('500.00') and rows[1].values.get('毛利表激励') is None


def test_multi_order_keys_sum():
    # 多对一：下单合同号含多个订单号（; 分隔）时逐个查找并相加
    orders = OrderReport()
    orders.lines['K1'] = [OrderLine('K1', D('1'), D('100'), D('-20'), D('0'), 2, 'o.xlsx')]
    orders.lines['K2'] = [OrderLine('K2', D('1'), D('200'), D('-30'), D('0'), 3, 'o.xlsx')]
    rows = run([group('K1;K2', tax='0.06', cost='1000')], orders=orders)
    assert rows[0].values['运费'] == D('47.17')
    assert rows[0].values['现金返点'] == D('283.02')


def test_unmatched_marks_check():
    rows = run([group('NOPE')])
    assert rows[0].remark == REMARK_CHECK
    assert rows[0].values['运费'] is None


def test_provision_rows():
    from book_gross_profit.pivot import DetailRow
    detail = DetailRow(row_no=2, values={'销售员': '李四', '销售员编码': '00001', '一级部门': 'A', '二级部门': 'B',
                                         '三级部门': 'C', '客户名称': '客户', '下单合同号': 'P1', '项目名称': '项目',
                                         '是否直发': '是', '返款折扣×汇率': None, '合同含税金额': None,
                                         '合同不含税金额': None, '订单成本（利润中心货币）': -3407.08, '实际税率': 0.06,
                                         '服务产品线': None, '服务产品线类别': None, '出具发票日': None},
                       tax=D('0.06'), key='P1')
    rows = run([group('X1')], )
    matcher_rows = Matcher(D('1'), OrderReport(), MarginTable(name='m', path='m'), MarginTable(name='s', path='s'),
                           AuditLog()).run([group('X1')], [detail])
    last = matcher_rows[-1]
    assert last.remark == REMARK_PROVISION
    assert last.values['总成本'] == D('-3407.08')
    assert last.values['毛利'] == D('3407.08')
    assert last.values['毛利率'] is None
