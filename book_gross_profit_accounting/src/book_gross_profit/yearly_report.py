"""订单全字段报表年度文件：扫描已覆盖区间、分片、按年合并并按实际起止日改名。"""
from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path
import shutil

from openpyxl import Workbook

from .excel_io import read_full_table, to_date
from .order_report import ARCHIVE_PATTERN, REQUIRED
FILE_NAME = '订单全字段报表_{start}-{end}.xlsx'
ACTIVE_DATE_ALIASES = ['订单激活日期', '激活日期', '订单激活时间']
DATE_SUFFIX = '%Y%m%d'
SHEET_NAME = '订单全字段报表'


class ArchiveError(Exception):
    pass


def scan_archive(archive_dir: Path | None) -> list[tuple[Path, date, date]]:
    files = []
    if archive_dir is None or not archive_dir.is_dir():
        return files
    for path in archive_dir.glob('*.xlsx'):
        match = ARCHIVE_PATTERN.match(path.name)
        if match:
            files.append((path, datetime.strptime(match.group(1), DATE_SUFFIX).date(),
                          datetime.strptime(match.group(2), DATE_SUFFIX).date()))
    return sorted(files, key=lambda item: item[2])


def covered_ranges(files: list[tuple[Path, date, date]]) -> list[tuple[date, date]]:
    """合并重叠或相邻的已覆盖日期区间。"""
    merged: list[tuple[date, date]] = []
    for _, start, end in sorted(files, key=lambda item: item[1]):
        if merged and start <= merged[-1][1] + timedelta(days=1):
            merged[-1] = (merged[-1][0], max(merged[-1][1], end))
        else:
            merged.append((start, end))
    return merged


def missing_ranges(files: list[tuple[Path, date, date]], start: date, end: date) -> list[tuple[date, date]]:
    """在 [start, end] 内求年度文件未覆盖的日期区间，按年/月找出缺失数据，不只看最后结束日。"""
    if end < start:
        return []
    merged: list[tuple[date, date]] = []
    for cov_start, cov_end in covered_ranges(files):
        left, right = max(cov_start, start), min(cov_end, end)
        if left > right:
            continue
        if merged and left <= merged[-1][1] + timedelta(days=1):
            merged[-1] = (merged[-1][0], max(merged[-1][1], right))
        else:
            merged.append((left, right))
    gaps: list[tuple[date, date]] = []
    cursor = start
    for left, right in merged:
        if left > cursor:
            gaps.append((cursor, left - timedelta(days=1)))
        cursor = max(cursor, right + timedelta(days=1))
    if cursor <= end:
        gaps.append((cursor, end))
    return gaps


def first_missing_day(files: list[tuple[Path, date, date]], default_start: date, end: date) -> date | None:
    """最早一个缺失区间的起始日（全部已覆盖时返回 None）。"""
    gaps = missing_ranges(files, default_start, end)
    return gaps[0][0] if gaps else None


def plan_segments(start: datetime, end: datetime, segment_months: int) -> list[tuple[datetime, datetime]]:
    """按分片月数切分，并在年份边界切断，保证每片只属于一年；
    每片为整日 00:00:00 ~ 23:59:59，片间不重叠。"""
    if segment_months < 1:
        raise ArchiveError('segment_months 必须 >= 1')
    segments = []
    cursor = start.replace(hour=0, minute=0, second=0, microsecond=0)
    end_day = end.replace(hour=23, minute=59, second=59, microsecond=0)
    while cursor <= end_day:
        year_end = datetime(cursor.year, 12, 31, 23, 59, 59)
        month_index = cursor.year * 12 + (cursor.month - 1) + segment_months
        chunk_end = datetime(month_index // 12, month_index % 12 + 1, 1) - timedelta(seconds=1)
        seg_end = min(chunk_end, year_end, end_day)
        segments.append((cursor, seg_end))
        cursor = datetime.combine(seg_end.date() + timedelta(days=1), datetime.min.time())
    return segments


def plan_missing_segments(files: list[tuple[Path, date, date]], start: date, end: date,
                          segment_months: int) -> list[tuple[datetime, datetime]]:
    """把所有缺失区间按 segment_months 切片（年边界切断），返回待下载的整日区间列表。"""
    segments: list[tuple[datetime, datetime]] = []
    for gap_start, gap_end in missing_ranges(files, start, end):
        segments.extend(plan_segments(
            datetime.combine(gap_start, datetime.min.time()),
            datetime(gap_end.year, gap_end.month, gap_end.day, 23, 59, 59),
            segment_months))
    return segments


def _write_table(path: Path, header: list[str], rows: list[list]) -> None:
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(SHEET_NAME)
    ws.append(header)
    for row in rows:
        ws.append(row)
    wb.save(path)


def validate_download(download_path: Path, seg_start: datetime, seg_end: datetime) -> int:
    """核对下载文件结构与数据范围，返回激活日期不在请求区间内的行数（无日期列时返回 0）。"""
    header, rows = read_full_table(download_path, REQUIRED)
    if not rows:
        raise ArchiveError(f'下载文件没有数据行: {download_path}')
    active_col = next((header.index(name) for name in ACTIVE_DATE_ALIASES if name in header), None)
    if active_col is None:
        return 0
    out_of_range = 0
    for row in rows:
        day = to_date(row[active_col]) if active_col < len(row) else None
        if day is None or not (seg_start.date() <= day <= seg_end.date()):
            out_of_range += 1
    return out_of_range


def merge_download(download_path: Path, seg_start: datetime, seg_end: datetime, archive_dir: Path,
                   backup_dir: Path) -> tuple[Path, int, date, date]:
    """把一次下载并入对应年度表并按“已查询范围”改名（含数据为空的首尾日）；
    返回 (年度表, 新增行数, 覆盖起, 覆盖止)。"""
    archive_dir.mkdir(parents=True, exist_ok=True)
    new_header, new_rows = read_full_table(download_path, REQUIRED)
    if not new_rows:
        raise ArchiveError(f'下载文件没有数据行: {download_path}')

    year = seg_start.year
    existing = [item for item in scan_archive(archive_dir) if item[1].year == year]
    combined = list(new_rows)
    if existing:
        old_header, old_rows = read_full_table(existing[-1][0], REQUIRED)
        if set(old_header) - {''} != set(new_header) - {''}:
            raise ArchiveError(f'下载文件与年度表表头不一致，停止合并: {existing[-1][0].name}')
        # 旧表列序可能不同，按表头名映射到新表列序
        mapping = [old_header.index(name) if name in old_header else None for name in new_header]
        combined = [[row[m] if m is not None and m < len(row) else None for m in mapping] for row in old_rows]
        combined.extend(new_rows)

    # 同一区间重复下载时按整行去重
    seen: set[tuple] = set()
    unique: list[list] = []
    for row in combined:
        signature = tuple(str(v) for v in row)
        if signature in seen:
            continue
        seen.add(signature)
        unique.append(row)

    active_col = next((new_header.index(name) for name in ACTIVE_DATE_ALIASES if name in new_header), None)
    dates = [d for d in (to_date(row[active_col]) for row in unique) if d] if active_col is not None else []
    data_start = min(dates) if dates else seg_start.date()
    data_end = max(dates) if dates else seg_end.date()
    # 表名覆盖 "已查询区间"：旧表已有范围 + 本次查询区间 + 实际数据日期，空数据的边界日也计入
    cover_start, cover_end = data_start, data_end
    if existing:
        cover_start = min(cover_start, existing[-1][1])
        cover_end = max(cover_end, existing[-1][2])
    cover_start = min(cover_start, seg_start.date())
    cover_end = max(cover_end, seg_end.date())
    target = archive_dir / FILE_NAME.format(start=cover_start.strftime(DATE_SUFFIX), end=cover_end.strftime(DATE_SUFFIX))
    old_path = existing[-1][0] if existing else None
    if old_path and old_path != target:
        backup_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(old_path, backup_dir / old_path.name)
    tmp = target.with_name(target.stem + '.tmp.xlsx')
    _write_table(tmp, new_header, unique)
    tmp.replace(target)
    if old_path and old_path != target and old_path.exists():
        old_path.unlink()
    added = len(unique) - (len(combined) - len(new_rows))
    return target, max(added, 0), cover_start, cover_end


def record_queried_range(seg_start: datetime, seg_end: datetime, archive_dir: Path,
                         backup_dir: Path) -> Path | None:
    """查询过但没有任何数据的区间也计入年度表覆盖范围：只改表名、不改数据，
    避免下次把所有空日期当成缺口反复重查；该年尚无表时借用其他年度表的表头建一张同名的空表。"""
    archive_dir.mkdir(parents=True, exist_ok=True)
    year = seg_start.year
    existing = [item for item in scan_archive(archive_dir) if item[1].year == year]
    seg_start_day, seg_end_day = seg_start.date(), seg_end.date()
    if existing:
        old_path, old_start, old_end = existing[-1]
        new_start = min(old_start, seg_start_day)
        new_end = max(old_end, seg_end_day)
        target = archive_dir / FILE_NAME.format(start=new_start.strftime(DATE_SUFFIX), end=new_end.strftime(DATE_SUFFIX))
        if target == old_path:
            return old_path
        backup_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(old_path, backup_dir / old_path.name)
        old_path.replace(target)
        return target
    others = scan_archive(archive_dir)
    if not others:
        return None
    header, _ = read_full_table(others[0][0], REQUIRED)
    target = archive_dir / FILE_NAME.format(start=seg_start_day.strftime(DATE_SUFFIX),
                                            end=seg_end_day.strftime(DATE_SUFFIX))
    tmp = target.with_name(target.stem + '.tmp.xlsx')
    _write_table(tmp, header, [])
    tmp.replace(target)
    return target
