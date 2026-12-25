import shutil

from openpyxl import load_workbook

from book_gross_profit.calc import FIELD_NAMES, ResultRow
from book_gross_profit.publish import publish


def test_publish_overwrite_and_backup(tmp_path):
    from openpyxl import Workbook
    src = Workbook()
    src.active.title = 'FY26-Q3销售明细'
    src.active.append(['销售订单号'])
    src.active.append(['S1'])
    old = src.create_sheet('账面毛利')
    old['A1'] = '人工备注'
    src.save(tmp_path / 'sales.xlsx')

    row = ResultRow(row_no=3, source='pivot', values={'出具发票日': '2026-07-02', '下单合同号': 'K1', '成本总价': 1, '税率': 0.06})
    result = publish(tmp_path / 'sales.xlsx', [row], overwrite=True, run_id='r1', backup_dir=tmp_path / 'bk')
    assert result.sheet == '账面毛利' and result.rows == 1 and result.backup.is_file()
    assert result.backup.name == 'backup_账面毛利.xlsx'
    wb = load_workbook(tmp_path / 'sales.xlsx', read_only=True)
    ws = wb['账面毛利']
    rows = list(ws.iter_rows(min_row=2, max_row=3, values_only=True))
    assert list(rows[0]) == FIELD_NAMES
    assert rows[1][FIELD_NAMES.index('下单合同号')] == 'K1'
    assert ws['H1'].value == '销售日报'
    wb.close()

    # 不覆盖时写到带 run_id 的新 sheet，旧表保留
    result = publish(tmp_path / 'sales.xlsx', [row], overwrite=False, run_id='r2', backup_dir=tmp_path / 'bk')
    assert result.sheet == '账面毛利_r2'
    wb = load_workbook(tmp_path / 'sales.xlsx', read_only=True)
    assert '账面毛利' in wb.sheetnames and '账面毛利_r2' in wb.sheetnames
    wb.close()
    shutil.rmtree(tmp_path)


def test_publish_header_style_and_remark(tmp_path):
    from openpyxl import Workbook
    src = Workbook()
    src.active.title = '明细'
    src.active.append(['销售订单号'])
    src.active.append(['S1'])
    src.save(tmp_path / 'sales.xlsx')
    rows = [
        ResultRow(row_no=3, source='pivot', values={'下单合同号': 'K1', '成本总价': 1, '税率': 0.06,
                                                    '备注': '待检查'}),
        ResultRow(row_no=4, source='provision', values={'下单合同号': 'K2'}, remark='预提'),
    ]
    publish(tmp_path / 'sales.xlsx', rows, overwrite=True, run_id='r3', backup_dir=tmp_path / 'bk')
    ws = load_workbook(tmp_path / 'sales.xlsx')['账面毛利']
    # 表头第一行分组按参考文件位置
    assert (ws['H1'].value, ws['R1'].value, ws['W1'].value) == ('销售日报', '采购毛利', '实际统计')
    headers = [ws.cell(row=2, column=c).value for c in range(1, 31)]
    x = headers.index('备注') + 1
    # 备注从 row.remark 写入，values 里没有备注时也要写出
    assert ws.cell(row=3, column=x).value == '待检查'
    assert ws.cell(row=4, column=x).value == '预提'
    # 表头样式：字体、填充、边框、对齐、行高、列宽
    a2 = ws['A2']
    assert a2.font.name == '微软雅黑' and a2.font.sz == 9
    assert a2.fill.fill_type == 'solid' and a2.fill.fgColor.rgb == 'FFADB9CA'
    assert a2.border.left.style == 'thin' and a2.border.right.style == 'thin'
    assert a2.alignment.horizontal == 'center' and a2.alignment.wrap_text
    assert ws['P2'].fill.fgColor.rgb == 'FFC9C9C9'
    assert ws['X2'].fill.fgColor.rgb == 'FFBFBFBF'
    y2 = ws['Y2']
    assert y2.fill.fgColor.rgb == 'FFFFFF00' and y2.font.color.rgb == 'FFFF0000'
    assert ws['Z2'].fill.fgColor.rgb == 'FFB4C7E7'
    assert ws['A1'].border.left.style == 'thin' and ws['O1'].border.right.style == 'thin'
    assert ws['A1'].fill.fgColor.rgb == 'FFADB9CA' and ws['A1'].border.top.style == 'thin'
    assert ws.row_dimensions[1].height == 13 and ws.row_dimensions[2].height == 30
    assert ws.column_dimensions['H'].width == 25.66
