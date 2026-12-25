from datetime import date, datetime, timedelta

from openpyxl import Workbook, load_workbook

from book_gross_profit.excel_io import read_full_table
from book_gross_profit.yearly_report import (first_missing_day, merge_download, missing_ranges,
                                             plan_missing_segments, plan_segments, record_queried_range,
                                             scan_archive)


def make_report(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(['草案编号', '华为合同号', '订单状态', '订单版本', '现金折扣金额', '运费', '订单总金额', '订单激活日期'])
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


def test_scan_archive(tmp_path):
    for name in ('订单全字段报表_20240101-20241231.xlsx', '订单全字段报表_20250101-20251231.xlsx',
                 '订单全字段报表_20260101-20261220.xlsx', '其他文件.xlsx'):
        (tmp_path / name).touch()
    files = scan_archive(tmp_path)
    assert len(files) == 3


def test_missing_ranges_finds_year_and_month_gaps(tmp_path):
    # 缺 2024 全年：不能只看最大结束日之后，中间的整年缺口也要找出来
    files = [(tmp_path / n, s, e) for n, s, e in (
        ('b.xlsx', date(2025, 1, 1), date(2025, 12, 31)),
        ('c.xlsx', date(2026, 1, 1), date(2026, 12, 24)))]
    assert missing_ranges(files, date(2024, 1, 1), date(2026, 12, 24)) == [(date(2024, 1, 1), date(2024, 12, 31))]
    assert first_missing_day(files, date(2024, 1, 1), date(2026, 12, 24)) == date(2024, 1, 1)
    # 中间月份缺口（2025-04）
    files2 = [(tmp_path / n, s, e) for n, s, e in (
        ('a.xlsx', date(2024, 1, 1), date(2024, 12, 31)),
        ('b.xlsx', date(2025, 1, 1), date(2025, 3, 31)),
        ('c.xlsx', date(2025, 5, 1), date(2025, 12, 31)))]
    assert missing_ranges(files2, date(2024, 1, 1), date(2025, 12, 31)) == [(date(2025, 4, 1), date(2025, 4, 30))]
    # 尾部缺口延伸到窗口终点
    assert missing_ranges(files2, date(2024, 1, 1), date(2026, 1, 10)) == [
        (date(2025, 4, 1), date(2025, 4, 30)), (date(2026, 1, 1), date(2026, 1, 10))]
    assert missing_ranges(files2, date(2025, 1, 1), date(2025, 3, 31)) == []
    assert first_missing_day(files2, date(2025, 1, 1), date(2025, 3, 31)) is None
    # 没有任何年度文件时整个窗口都待下载
    assert missing_ranges([], date(2024, 1, 1), date(2024, 1, 31)) == [(date(2024, 1, 1), date(2024, 1, 31))]


def test_plan_missing_segments_splits_gap_by_quarter(tmp_path):
    files = [(tmp_path / 'b.xlsx', date(2025, 1, 1), date(2025, 12, 31))]
    segments = plan_missing_segments(files, date(2024, 1, 1), date(2025, 12, 31), 3)
    assert len(segments) == 4
    assert segments[0] == (datetime(2024, 1, 1), datetime(2024, 3, 31, 23, 59, 59))
    assert segments[-1] == (datetime(2024, 10, 1), datetime(2024, 12, 31, 23, 59, 59))
    # 缺口跨年时在年边界切开
    files2 = [(tmp_path / 'a.xlsx', date(2024, 1, 1), date(2024, 12, 20))]
    segs = plan_missing_segments(files2, date(2024, 1, 1), date(2025, 1, 10), 3)
    assert segs[0] == (datetime(2024, 12, 21), datetime(2024, 12, 31, 23, 59, 59))
    assert segs[1] == (datetime(2025, 1, 1), datetime(2025, 1, 10, 23, 59, 59))


def test_plan_segments_split_by_month_and_year():
    segments = plan_segments(datetime(2026, 11, 21), datetime(2027, 2, 10, 23, 59, 59), 3)
    assert segments[0] == (datetime(2026, 11, 21), datetime(2026, 12, 31, 23, 59, 59))
    # 年份边界切断，下一片从 2027-01-01 开始
    assert segments[1] == (datetime(2027, 1, 1), datetime(2027, 2, 10, 23, 59, 59))
    long = plan_segments(datetime(2024, 1, 1), datetime(2024, 12, 31, 23, 59, 59), 3)
    assert long[0] == (datetime(2024, 1, 1), datetime(2024, 3, 31, 23, 59, 59))
    # 相邻片首尾相接、不重叠（时间由表单模型精确设为 00:00:00 ~ 23:59:59）
    assert long[1][0] == datetime(2024, 4, 1)
    assert long[-1][1] == datetime(2024, 12, 31, 23, 59, 59)
    for prev, cur in zip(long, long[1:]):
        assert cur[0].date() == prev[1].date() + timedelta(days=1)
    # 单日分片也是合法区间
    assert plan_segments(datetime(2025, 12, 31), datetime(2025, 12, 31, 23, 59, 59), 3) == [
        (datetime(2025, 12, 31), datetime(2025, 12, 31, 23, 59, 59))]


def test_merge_and_rename(tmp_path):
    archive = tmp_path / 'archive'
    archive.mkdir()
    first = make_report(tmp_path / 'dl1.xlsm', [
        ['1', 'A1', '已激活', 1, 10, 5, 1000, datetime(2026, 1, 5, 8, 0, 0)],
        ['2', 'A2', '已激活', 1, 20, 0, 2000, datetime(2026, 2, 5, 8, 0, 0)],
    ])
    target, added, start, end = merge_download(first, datetime(2026, 1, 1), datetime(2026, 3, 31, 23, 59, 59),
                                               archive, tmp_path / 'backup')
    # 表名按已查询区间命名：1 月 1 日没有数据也要包含在内
    assert added == 2 and (start, end) == (date(2026, 1, 1), date(2026, 3, 31))
    assert target.name == '订单全字段报表_20260101-20260331.xlsx'
    second = make_report(tmp_path / 'dl2.xlsm', [
        ['2', 'A2', '已激活', 1, 20, 0, 2000, datetime(2026, 2, 5, 8, 0, 0)],
        ['3', 'A3', '已激活', 2, 30, 0, 3000, datetime(2026, 4, 5, 8, 0, 0)],
    ])
    target2, added2, start2, end2 = merge_download(second, datetime(2026, 4, 1), datetime(2026, 6, 30, 23, 59, 59),
                                                  archive, tmp_path / 'backup')
    # 重复行去重，只新增 1 行；表名覆盖两次查询区间 1/1~6/30，旧文件备份后删除
    assert added2 == 1 and target2.name == '订单全字段报表_20260101-20260630.xlsx'
    assert not target.exists() and (tmp_path / 'backup' / target.name).exists()
    wb = load_workbook(target2, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    assert len(rows) == 4 and rows[0][1] == '华为合同号'
    wb.close()


def test_record_queried_range_extends_name_and_creates_placeholder(tmp_path):
    archive = tmp_path / 'archive'
    archive.mkdir()
    make_report(archive / '订单全字段报表_20250101-20251231.xlsx', [
        ['1', 'A0', '已激活', 1, 0, 0, 100, datetime(2025, 1, 2, 8, 0, 0)]])
    # 该年尚无表时，查空区间也留同名空表（借用其他年度表表头），表名记录已查询范围
    created = record_queried_range(datetime(2026, 1, 1), datetime(2026, 1, 1, 23, 59, 59),
                                   archive, tmp_path / 'bk')
    assert created is not None and created.name == '订单全字段报表_20260101-20260101.xlsx'
    header, rows = read_full_table(created, ['华为合同号', '订单版本', '现金折扣金额', '运费', '订单总金额'])
    assert rows == [] and '华为合同号' in header
    # 再把有数据的 2026-01-02~01-31 并入同一张表：名称扩成 20260101-20260131，空表占位被替换
    dl = make_report(tmp_path / 'dl.xlsm', [
        ['1', 'A1', '已激活', 1, 0, 0, 100, datetime(2026, 1, 2, 8, 0, 0)]])
    target, added, start, end = merge_download(dl, datetime(2026, 1, 2), datetime(2026, 1, 31, 23, 59, 59),
                                               archive, tmp_path / 'bk')
    assert added == 1 and target.name == '订单全字段报表_20260101-20260131.xlsx'
    assert (start, end) == (date(2026, 1, 1), date(2026, 1, 31)) and not created.exists()
    # 已有年度表查询空区间：只改表名不改数据
    renamed = record_queried_range(datetime(2026, 2, 1), datetime(2026, 2, 28, 23, 59, 59),
                                   archive, tmp_path / 'bk')
    assert renamed is not None and renamed.name == '订单全字段报表_20260101-20260228.xlsx'
    assert not target.exists() and (tmp_path / 'bk' / target.name).exists()
    _, data = read_full_table(renamed, ['华为合同号', '订单版本', '现金折扣金额', '运费', '订单总金额'])
    assert len(data) == 1
