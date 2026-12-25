from datetime import date, datetime

from openpyxl import Workbook, load_workbook

from book_gross_profit.calc import FIELD_NAMES, ResultRow
from book_gross_profit.pipeline import RunOptions, download_plan
from book_gross_profit.publish import PublishError, publish
from book_gross_profit.yearly_report import validate_download


def test_download_plan_finds_all_missing_ranges(tmp_path):
    files = [(tmp_path / n, s, e) for n, s, e in (
        ('b.xlsx', date(2025, 1, 1), date(2025, 12, 31)),
        ('c.xlsx', date(2026, 1, 1), date(2026, 12, 20)))]
    start_day, end_day, gaps, segments = download_plan(
        files, RunOptions(), date(2024, 1, 1), today=date(2026, 12, 23), segment_months=3)
    assert (start_day, end_day) == (date(2024, 1, 1), date(2026, 12, 22))
    # 2024 全年的缺口 + 最后一段尾部缺口
    assert gaps == [(date(2024, 1, 1), date(2024, 12, 31)), (date(2026, 12, 21), date(2026, 12, 22))]
    assert len(segments) == 5
    assert segments[0] == (datetime(2024, 1, 1), datetime(2024, 3, 31, 23, 59, 59))
    assert segments[-1] == (datetime(2026, 12, 21), datetime(2026, 12, 22, 23, 59, 59))
    # 手改区间时只补该窗口内的缺口
    _, _, gaps2, segs2 = download_plan(files, RunOptions(start=date(2026, 6, 1), end=date(2026, 6, 30)),
                                       date(2024, 1, 1), today=date(2026, 12, 23), segment_months=3)
    assert gaps2 == [] and segs2 == []
    # 没有任何年度文件时整个窗口都待下载
    _, _, gaps3, _ = download_plan([], RunOptions(start=date(2024, 1, 1), end=date(2024, 1, 31)),
                                   date(2024, 1, 1), today=date(2026, 12, 23), segment_months=3)
    assert gaps3 == [(date(2024, 1, 1), date(2024, 1, 31))]


def test_download_demo_logs_coverage_without_error(tmp_path):
    from book_gross_profit.config import AppConfig
    from book_gross_profit.pipeline import Pipeline
    from book_gross_profit.runtime import RunContext
    archive = tmp_path / 'archive'
    archive.mkdir()
    (archive / '订单全字段报表_20250101-20251231.xlsx').touch()
    cfg = AppConfig(path=tmp_path / 'config.yaml', data={
        'paths': {'order_report_archive': str(archive)},
        'download': {'export_start_date': '2024-01-01', 'segment_months': 3}})
    ctx = RunContext(tmp_path / 'rt', secrets=[], interactive=False)
    # demo 模式不访问站点，但会走到「已覆盖/缺失区间」日志拼接，回归元组解包错误
    status = Pipeline(cfg, ctx, RunOptions(mode='demo', stage='download')).download()
    assert status == 'no_data'
    assert any('缺失' in s.get('message', '') for s in ctx.stages) or any('demo' in s.get('message', '') for s in ctx.stages)


def _write_report(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(['草案编号', '华为合同号', '订单状态', '订单版本', '现金折扣金额', '运费', '订单总金额', '订单激活日期'])
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


def _fake_exporter(monkeypatch, result_factory):
    import types
    from book_gross_profit import pipeline as pipeline_module

    class FakeExporter:
        def __init__(self, cfg, ctx, download_dir):
            pass

        def __enter__(self):
            self.browser_context = types.SimpleNamespace(pages=[object()])
            return self

        def __exit__(self, *exc):
            return False

        def export_segment(self, page, start, end, preview=False):
            return result_factory(start, end)

    monkeypatch.setattr(pipeline_module, 'HuaweiExporter', FakeExporter)


def test_download_merges_and_deletes_batch_file(tmp_path, monkeypatch):
    from book_gross_profit.adapters.huawei_export import ExportResult
    from book_gross_profit.config import AppConfig
    from book_gross_profit.pipeline import Pipeline
    from book_gross_profit.runtime import RunContext
    archive = tmp_path / 'archive'
    archive.mkdir()
    downloads = tmp_path / 'downloads'
    downloads.mkdir()
    batch = _write_report(downloads / '订单全字段报表_20260101000000-20260131235959.xlsm', [
        ['1', 'A1', '已激活', 1, 0, 0, 100, datetime(2026, 1, 2, 8, 0, 0)]])

    def make_result(start, end):
        return ExportResult(status='success', file=batch)

    _fake_exporter(monkeypatch, make_result)
    cfg = AppConfig(path=tmp_path / 'config.yaml', data={
        'paths': {'order_report_archive': str(archive), 'browser_download_dir': str(downloads)},
        'download': {'export_start_date': '2024-01-01', 'segment_months': 3}})
    ctx = RunContext(tmp_path / 'rt', secrets=[], interactive=False)
    status = Pipeline(cfg, ctx, RunOptions(mode='live', stage='download',
                                           start=date(2026, 1, 1), end=date(2026, 1, 31))).download()
    assert status == 'success'
    # 合并后分批下载文件被删除，年度表名按查询区间（含无数据的 1 月 1 日）命名
    assert not batch.exists()
    assert sorted(f.name for f in archive.glob('*.xlsx')) == ['订单全字段报表_20260101-20260131.xlsx']


def test_download_no_data_extends_archive_coverage(tmp_path, monkeypatch):
    from book_gross_profit.adapters.huawei_export import ExportResult
    from book_gross_profit.config import AppConfig
    from book_gross_profit.pipeline import Pipeline
    from book_gross_profit.runtime import RunContext
    archive = tmp_path / 'archive'
    archive.mkdir()
    downloads = tmp_path / 'downloads'
    downloads.mkdir()
    _write_report(archive / '订单全字段报表_20250101-20251231.xlsx', [
        ['9', 'A9', '已激活', 1, 0, 0, 100, datetime(2025, 1, 2, 8, 0, 0)]])

    def make_result(start, end):
        return ExportResult(status='no_data', message='页面提示“没有符合条件的数据”')

    _fake_exporter(monkeypatch, make_result)
    cfg = AppConfig(path=tmp_path / 'config.yaml', data={
        'paths': {'order_report_archive': str(archive), 'browser_download_dir': str(downloads)},
        'download': {'export_start_date': '2024-01-01', 'segment_months': 3}})
    ctx = RunContext(tmp_path / 'rt', secrets=[], interactive=False)
    status = Pipeline(cfg, ctx, RunOptions(mode='live', stage='download',
                                           start=date(2026, 1, 1), end=date(2026, 1, 1))).download()
    assert status == 'no_data'
    names = sorted(f.name for f in archive.glob('*.xlsx'))
    assert names == ['订单全字段报表_20250101-20251231.xlsx', '订单全字段报表_20260101-20260101.xlsx']


def test_validate_download_range(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.append(['华为合同号', '订单版本', '现金折扣金额', '运费', '订单总金额', '订单激活日期'])
    ws.append(['A', 1, 1, 1, 100, datetime(2026, 4, 1, 8, 0, 0)])
    ws.append(['B', 1, 1, 1, 100, datetime(2026, 2, 1, 8, 0, 0)])
    wb.save(tmp_path / 'dl.xlsm')
    assert validate_download(tmp_path / 'dl.xlsm', datetime(2026, 4, 1), datetime(2026, 6, 30, 23, 59, 59)) == 1
    assert validate_download(tmp_path / 'dl.xlsm', datetime(2026, 1, 1), datetime(2026, 6, 30, 23, 59, 59)) == 0


def test_publish_keeps_text_and_formats_in_chinese_path(tmp_path):
    from openpyxl import Workbook
    src = Workbook()
    src.active.title = 'FY26-Q3销售明细'
    src.active.append(['销售订单号'])
    target_dir = tmp_path / '中文 目录'
    target_dir.mkdir()
    target = target_dir / 'FY26-Q3销售明细.xlsx'
    src.save(target)
    from datetime import date as d
    row = ResultRow(row_no=3, source='pivot', values={'出具发票日': d(2026, 7, 2), '行项目销售员': '02003137',
                                                        '成本总价': 1234.5, '税率': 0.06, '下单合同号': '1Y01042603270V'})
    publish(target, [row], overwrite=False, run_id='r', backup_dir=tmp_path / 'bk')
    wb = load_workbook(target)
    ws = wb['账面毛利']
    assert ws.cell(row=3, column=1).value.date() == d(2026, 7, 2)
    assert ws.cell(row=3, column=1).number_format == 'yyyy-mm-dd'
    code = ws.cell(row=3, column=FIELD_NAMES.index('行项目销售员') + 1)
    assert code.value == '02003137' and isinstance(code.value, str)
    assert ws.cell(row=3, column=FIELD_NAMES.index('税率') + 1).number_format == '0.00%'
    assert ws.cell(row=3, column=FIELD_NAMES.index('成本总价') + 1).number_format == '#,##0.00'
    wb.close()


def test_publish_reports_locked_file(tmp_path):
    import ctypes
    import pytest
    if not __import__('os').name == 'nt':
        pytest.skip('仅 Windows 文件占用语义')
    from openpyxl import Workbook
    target = tmp_path / 'locked.xlsx'
    wb = Workbook()
    wb.active.title = '明细'
    wb.save(target)
    # 以不允许共享读写的方式持有句柄，模拟 Excel 打开占用
    kernel32 = ctypes.windll.kernel32
    kernel32.CreateFileW.restype = ctypes.c_void_p
    kernel32.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p,
                                     ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
    handle = kernel32.CreateFileW(str(target), 0x80000000, 0, None, 3, 0, None)
    assert handle not in (None, ctypes.c_void_p(-1).value)
    try:
        with pytest.raises(PublishError):
            publish(target, [ResultRow(row_no=3, source='pivot', values={'下单合同号': 'K'})], overwrite=False,
                     run_id='r', backup_dir=tmp_path / 'bk')
    finally:
        kernel32.CloseHandle(ctypes.c_void_p(handle))
    # 原文件保持可读且未被替换
    assert load_workbook(target, read_only=True).sheetnames == ['明细']
