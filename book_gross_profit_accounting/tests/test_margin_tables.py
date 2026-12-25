from decimal import Decimal

from book_gross_profit.margin_tables import MarginTable, parse_tax_list


def test_parse_tax_list():
    assert parse_tax_list('6%、13%') == [Decimal('0.06'), Decimal('0.13')]
    assert parse_tax_list('9%') == [Decimal('0.09')]
    assert parse_tax_list(0.13) == [Decimal('0.13')]
    assert parse_tax_list('0.06') == [Decimal('0.06')]
    assert parse_tax_list(None) == []


def test_load_sample(margin_table_path):
    table = MarginTable.load('毛利表格', margin_table_path)
    assert table.costs and table.summaries
    freight = next((lines for lines in table.costs.values()
                    if any(line.category == '运费' for line in lines)), None)
    assert freight is not None
    # 文本与数值税率都解析为 Decimal
    taxes = {line.tax for lines in table.costs.values() for line in lines}
    assert Decimal('0.06') in taxes and Decimal('0.13') in taxes


def test_pick_cost_prefers_same_tax():
    table = MarginTable(name='t', path='p')
    from book_gross_profit.margin_tables import CostLine
    table.costs['PO'] = [CostLine('PO', '现金折扣', [Decimal('0.06')], Decimal(10), 2),
                         CostLine('PO', '现金折扣', [Decimal('0.13')], Decimal(20), 3),
                         CostLine('PO', '现金折扣', [Decimal('0.06')], Decimal(30), 4)]
    assert table.pick_cost('PO', '现金折扣', Decimal('0.06')).amount == Decimal(30)
    assert table.pick_cost('PO', '现金折扣', Decimal('0.13')).amount == Decimal(20)
    assert table.pick_cost('PO', '现金折扣', Decimal('0.09')).amount == Decimal(30)
    assert table.pick_cost('PO', '运费', Decimal('0.06')) is None
