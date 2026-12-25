import re
import zipfile

from openpyxl import Workbook, load_workbook

from book_gross_profit.calc import FIELD_NAMES, ResultRow
from book_gross_profit.publish import publish

REPORT = 'xl/externalLinks/externalLink1.xml'
REPORT_RELS = 'xl/externalLinks/_rels/externalLink1.xml.rels'
REPORT_XML = (
    '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<externalBook r:id="rId1"><sheetNames><sheetName val="报表1"/></sheetNames></externalBook>'
    '</externalLink>')
REPORT_RELS_XML = (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing" '
    'Target="https://example.invalid/报表1.xlsx" TargetMode="External"/></Relationships>')


def _make_source(path):
    """造一个带公式缓存值和外链的销售明细工作簿，模拟真实 xlsx 结构。"""
    wb = Workbook()
    ws = wb.active
    ws.title = '销售明细'
    ws.append(['下单合同号', '文本', '公式'])
    ws.append(['S1', '项目A', '=1+2'])
    wb.save(path)

    with zipfile.ZipFile(path) as zin:
        parts = {info.filename: zin.read(info.filename) for info in zin.infolist()}
    sheet = parts['xl/worksheets/sheet1.xml'].decode('utf-8')
    # openpyxl 写出的公式单元格没有缓存值，这里补上 <v>3</v>
    sheet = re.sub(r'(<f>1\+2</f>)(?:<v\s*/>|<v></v>)?', r'\1<v>3</v>', sheet)
    parts['xl/worksheets/sheet1.xml'] = sheet.encode('utf-8')
    parts[REPORT] = REPORT_XML.encode('utf-8')
    parts[REPORT_RELS] = REPORT_RELS_XML.encode('utf-8')
    workbook = parts['xl/workbook.xml'].decode('utf-8')
    workbook = workbook.replace('</workbook>', '<externalReferences><externalReference r:id="rId99"/></externalReferences></workbook>')
    parts['xl/workbook.xml'] = workbook.encode('utf-8')
    rels = parts['xl/_rels/workbook.xml.rels'].decode('utf-8')
    rels = rels.replace('</Relationships>',
                        '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" '
                        'Target="externalLinks/externalLink1.xml"/></Relationships>')
    parts['xl/_rels/workbook.xml.rels'] = rels.encode('utf-8')
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name, data in parts.items():
            zout.writestr(name, data)


def _read_parts(path):
    with zipfile.ZipFile(path) as zin:
        return {info.filename: zin.read(info.filename) for info in zin.infolist()}


def test_publish_keeps_formula_cache_and_external_links(tmp_path):
    target = tmp_path / 'sales.xlsx'
    _make_source(target)
    src_parts = _read_parts(target)
    # 前置确认：源文件的公式缓存值与外链都读得到
    wb = load_workbook(target, data_only=True)
    assert wb['销售明细']['C2'].value == 3
    wb.close()

    row = ResultRow(row_no=3, source='pivot', values={'出具发票日': '2026-07-02', '下单合同号': 'K1', '成本总价': 1, '税率': 0.06})
    publish(target, [row], overwrite=False, run_id='r1', backup_dir=tmp_path / 'bk')

    out_parts = _read_parts(target)
    # 未涉及的部件按字节原样保留：销售明细公式缓存、外链、样式
    for name in ('xl/worksheets/sheet1.xml', REPORT, REPORT_RELS):
        assert out_parts[name] == src_parts[name], f'{name} 被改动'
    # workbook 的外链声明保留，新 sheet 追加
    workbook = out_parts['xl/workbook.xml'].decode('utf-8')
    assert '<externalReference r:id="rId99"/>' in workbook
    assert '账面毛利' in workbook
    # 用程序读缓存值仍能读到
    wb = load_workbook(target, data_only=True)
    assert wb['销售明细']['C2'].value == 3
    assert wb['销售明细']['B2'].value == '项目A'
    assert wb.sheetnames == ['销售明细', '账面毛利']
    wb.close()
    # 新 sheet 表头与数据正常
    wb = load_workbook(target)
    ws = wb['账面毛利']
    assert [ws.cell(row=2, column=c).value for c in range(1, 31)] == FIELD_NAMES
    assert ws.cell(row=3, column=FIELD_NAMES.index('下单合同号') + 1).value == 'K1'
    wb.close()


def test_publish_overwrite_keeps_other_sheets_and_backs_up(tmp_path):
    target = tmp_path / 'sales.xlsx'
    _make_source(target)
    row = ResultRow(row_no=3, source='pivot', values={'出具发票日': '2026-07-02', '下单合同号': 'K1', '成本总价': 1, '税率': 0.06})
    publish(target, [row], overwrite=True, run_id='r1', backup_dir=tmp_path / 'bk')
    parts_after_first = _read_parts(target)
    publish(target, [row], overwrite=True, run_id='r2', backup_dir=tmp_path / 'bk')
    parts_after_second = _read_parts(target)
    assert parts_after_second['xl/worksheets/sheet1.xml'] == parts_after_first['xl/worksheets/sheet1.xml']
    assert parts_after_second[REPORT] == parts_after_first[REPORT]
    wb = load_workbook(target, data_only=True)
    assert wb.sheetnames == ['销售明细', '账面毛利']
    assert wb['销售明细']['C2'].value == 3
    wb.close()
    wb = load_workbook(target)
    assert wb['账面毛利'].cell(row=3, column=FIELD_NAMES.index('下单合同号') + 1).value == 'K1'
    wb.close()
    assert (tmp_path / 'bk' / 'backup_账面毛利.xlsx').is_file()
