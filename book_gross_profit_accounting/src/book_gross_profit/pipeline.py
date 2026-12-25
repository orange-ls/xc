"""阶段编排：输入预检 → 分片下载并按年合并 → 透视/匹配/计算 → 发布 账面毛利。GUI 与 CLI 共用。"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any

from .adapters.huawei_export import ExportError, HuaweiExporter
from .audit import AuditLog
from .calc import ResultRow
from .config import AppConfig, ConfigError
from .excel_io import TableError, require_path, to_date
from .matching import Matcher
from .margin_tables import MarginTable
from .order_report import OrderReport
from .pivot import load_detail, pivot
from .publish import PublishError, copy_for_demo, publish
from .runtime import RunContext
from .yearly_report import (ArchiveError, covered_ranges, merge_download, missing_ranges,
                            plan_missing_segments, record_queried_range, scan_archive, validate_download)

MODES = ('demo', 'preview', 'live')
STAGES = ('all', 'download', 'build', 'pivot', 'publish')


@dataclass
class StageResult:
    """阶段协议：名称、状态、消息与本次产物路径。"""

    name: str
    status: str
    message: str
    artifacts: list[str] = field(default_factory=list)


def missing_inputs(cfg: AppConfig, stage: str, sales_detail: Path | None = None) -> list[str]:
    """按阶段列出全部缺失的输入文件，一次报全，避免逐个试错；仅下载阶段不需要销售明细与外挂表。"""
    missing = []
    if stage == 'download':
        return missing
    if sales_detail is not None:
        if not sales_detail.is_file():
            missing.append(f'销售明细文件不存在: {sales_detail}')
    else:
        path = cfg.resolve_path('paths.sales_detail')
        if path is None or not path.is_file():
            missing.append(f'销售明细文件不存在或未选择（paths.sales_detail）: {path}')
    for key, label in (('paths.margin_table', '毛利表格'), ('paths.margin_table_sup', '超聚变毛利表')):
        try:
            require_path(cfg, key, label)
        except ConfigError as exc:
            missing.append(str(exc))
    return missing


def download_plan(files: list, options: 'RunOptions', default_start: date, today: date,
                  segment_months: int) -> tuple[date, date, list[tuple[date, date]], list[tuple[datetime, datetime]]]:
    """把 [窗口起点, 窗口终点] 与已覆盖区间求差，返回 (起点, 终点, 缺失区间, 待下载分片)。
    窗口终点默认昨日 23:59:59；缺失区间可包含中间的整年/整月缺口，不只是最后一天之后。"""
    end_day = options.end or (today - timedelta(days=1))
    start_day = options.start or default_start
    gaps = missing_ranges(files, start_day, end_day)
    segments = plan_missing_segments(files, start_day, end_day, segment_months)
    return start_day, end_day, gaps, segments


@dataclass
class RunOptions:
    mode: str = 'demo'
    stage: str = 'all'
    start: date | None = None
    end: date | None = None
    overwrite: str = 'ask'          # ask | yes | no | copy（no/copy 写到带 run_id 的新 sheet）
    sales_detail: Path | None = None
    extra: dict[str, Any] = field(default_factory=dict)


class Pipeline:
    def __init__(self, cfg: AppConfig, ctx: RunContext, options: RunOptions):
        if options.mode not in MODES:
            raise ValueError(f'未知运行模式: {options.mode}')
        # pivot 与 build 等价（两者都只是生成不写回），兼容计划中的阶段命名
        if options.stage == 'pivot':
            options.stage = 'build'
        if options.stage not in STAGES:
            raise ValueError(f'未知阶段: {options.stage}')
        self.cfg = cfg
        self.ctx = ctx
        self.options = options

    # ---------- 入口 ----------
    def run(self) -> str:
        stage = self.options.stage
        self.ctx.log(f'运行模式 {self.options.mode}，阶段 {stage}')
        self.precheck()
        if stage in ('all', 'download'):
            status = self.download()
            if status not in ('success', 'no_data'):
                return status
            if stage == 'download':
                return 'success'
        rows = self.build()
        if stage == 'build':
            return 'success'
        return self.publish(rows)

    # ---------- 阶段 0：预检 ----------
    def missing_inputs(self) -> list[str]:
        return missing_inputs(self.cfg, self.options.stage, self.options.sales_detail)

    def precheck(self) -> None:
        try:
            missing = self.missing_inputs()
            if missing:
                raise ConfigError('；'.join(missing))
            if self.options.start and self.options.end and self.options.end < self.options.start:
                raise ValueError('下载结束日期早于开始日期')
            archive = self.archive_dir()
            archive.mkdir(parents=True, exist_ok=True)
            download_dir = self.download_dir()
            download_dir.mkdir(parents=True, exist_ok=True)
        except (TableError, ValueError, OSError) as exc:
            self.ctx.record('输入预检', 'failed', str(exc))
            raise
        sales = self.options.sales_detail or self.cfg.resolve_path('paths.sales_detail')
        self.ctx.record('输入预检', 'success', f'销售明细: {sales.name if sales else "（仅下载，不需要）"}',
                        stats={'sales_detail': str(sales) if sales else None})

    # ---------- 阶段 1~2：下载与年度合并 ----------
    def download(self) -> str:
        archive = self.archive_dir()
        files = scan_archive(archive)
        default_start = to_date(self.cfg.get('download.export_start_date', '2024-01-01')) or date(2024, 1, 1)
        segment_months = int(self.cfg.get('download.segment_months', 3))
        start_day, end_day, gaps, segments = download_plan(
            files, self.options, default_start, date.today(), segment_months)
        if not segments:
            self.ctx.record('下载订单全字段报表', 'no_data',
                            f'{start_day} ~ {end_day} 已全部覆盖，无缺失区间',
                            stats={'covered': [f'{s}~{e}' for _, s, e in files]})
            return 'no_data'
        covered_text = '、'.join(f'{s}~{e}' for s, e in covered_ranges(files)) or '无'
        gap_text = '、'.join(f'{s}~{e}' for s, e in gaps)
        self.ctx.log(f'下载窗口 {start_day} ~ {end_day}；已覆盖: {covered_text}；缺失区间: {gap_text}，'
                     f'分 {len(segments)} 片')
        if self.options.mode == 'demo':
            self.ctx.record('下载订单全字段报表', 'no_data', 'demo 模式不访问华为站点，使用已有年度表',
                            artifacts=[str(p) for p, _, _ in files])
            return 'no_data'
        merged: list[str] = []
        status = 'success'
        with HuaweiExporter(self.cfg, self.ctx, self.download_dir()) as exporter:
            page = exporter.browser_context.pages[0] if exporter.browser_context.pages else exporter.browser_context.new_page()
            for seg_start, seg_end in segments:
                self.ctx.emit('progress', stage='下载订单全字段报表', message=f'{seg_start:%Y-%m-%d} ~ {seg_end:%Y-%m-%d}')
                try:
                    result = exporter.export_segment(page, seg_start, seg_end, preview=self.options.mode == 'preview')
                except ExportError as exc:
                    self.ctx.record('下载订单全字段报表', 'needs_user', str(exc), artifacts=[str(p) for p in self.ctx.root.glob('*.png')])
                    raise
                if result.status == 'no_data':
                    updated = record_queried_range(seg_start, seg_end, archive, self.ctx.backups)
                    extra = f'，年度表覆盖已扩到 {updated.name}' if updated else ''
                    self.ctx.log(f'{seg_start:%Y-%m-%d} ~ {seg_end:%Y-%m-%d} 无数据，继续下一片{extra}')
                    continue
                if result.status != 'success':
                    self.ctx.record('下载订单全字段报表', result.status, result.message,
                                    artifacts=[str(p) for p in self.ctx.root.glob('*.png')])
                    return result.status
                if result.file is None:
                    self.ctx.record('下载订单全字段报表', 'success', result.message, artifacts=merged)
                    return 'success'
                try:
                    out_of_range = validate_download(result.file, seg_start, seg_end)
                    if out_of_range:
                        raise ArchiveError(f'下载文件有 {out_of_range} 行激活日期不在请求区间 {seg_start:%Y-%m-%d}~{seg_end:%Y-%m-%d} 内')
                    target, added, data_start, data_end = merge_download(
                        result.file, seg_start, seg_end, archive, self.ctx.backups)
                except ArchiveError as exc:
                    if '没有数据行' in str(exc):
                        updated = record_queried_range(seg_start, seg_end, archive, self.ctx.backups)
                        extra = f'，年度表覆盖已扩到 {updated.name}' if updated else ''
                        self.ctx.log(f'{seg_start:%Y-%m-%d} ~ {seg_end:%Y-%m-%d} 区间无数据{extra}')
                        self._discard_batch(result.file)
                        continue
                    self.ctx.record('下载订单全字段报表', 'failed', str(exc), artifacts=merged)
                    raise
                # 分批下载的原始文件并入年度表后直接删除，避免下载目录堆积
                self._discard_batch(result.file)
                merged.append(str(target))
                self.ctx.log(f'{seg_start:%Y-%m-%d} ~ {seg_end:%Y-%m-%d} 新增 {added} 行 → {target.name}')
        if not merged:
            self.ctx.record('下载订单全字段报表', 'no_data', '所有分片均无数据')
            return 'no_data'
        self.ctx.record('下载订单全字段报表', 'success', f'合并完成 {len(merged)} 片', artifacts=merged,
                        stats={'gaps': [f'{s}~{e}' for s, e in gaps], 'segments': len(segments)})
        return status

    def _discard_batch(self, path: Path | None) -> None:
        """删除已合并（或确认无数据）的分批下载原始文件。"""
        if path is None:
            return
        try:
            if path.is_file():
                path.unlink()
        except OSError as exc:
            self.ctx.log(f'删除分批下载文件失败: {path.name}: {exc}')

    # ---------- 阶段 3~7：透视、匹配、计算 ----------
    def build(self) -> list[ResultRow]:
        sales = self.sales_path()
        details, detail_stats = load_detail(sales)
        groups, provisions, stats = pivot(details)
        self.ctx.log(f'销售明细 {stats.total} 行：冲红剔除 {stats.excluded}，预提 {stats.provision}，透视 {stats.groups} 组')
        margin = MarginTable.load('毛利表格', require_path(self.cfg, 'paths.margin_table', '毛利表格'))
        margin_sup = MarginTable.load('超聚变毛利表', require_path(self.cfg, 'paths.margin_table_sup', '超聚变毛利表'))
        archive = self.archive_dir()
        orders = OrderReport.load_dir(archive)
        self.ctx.log(f'订单全字段报表 {len(orders.lines)} 个合同号（{len(orders.sources)} 个年度文件）；'
                    f'外挂毛利表 PO {len(margin.summaries)} / 超聚变 PO {len(margin_sup.summaries)}')
        tolerance = Decimal(str(self.cfg.get('match.amount_tolerance', 1)))
        audit = AuditLog()
        matcher = Matcher(tolerance, orders, margin, margin_sup, audit)
        rows = matcher.run(groups, provisions)
        audit_path = audit.save(self.ctx.root / 'audit.csv')
        stats_dict = {
            'rows': len(rows), 'groups': stats.groups, 'provisions': len(provisions), 'excluded': stats.excluded,
            'external': matcher.stats.external, 'exam_vouchers': matcher.stats.exam_vouchers,
            'unresolved': matcher.stats.unresolved, 'remarks': matcher.stats.remarks,
            'order_report_keys': len(orders.lines), 'margin_pos': len(margin.summaries),
        }
        self.ctx.record('生成账面毛利', 'success',
                        f'输出 {len(rows)} 行（透视 {len(rows) - len(provisions)}，预提 {len(provisions)}）；备注 {matcher.stats.remarks}',
                        artifacts=[str(audit_path)], stats=stats_dict)
        return rows

    # ---------- 阶段 8：发布 ----------
    def publish(self, rows: list[ResultRow]) -> str:
        sales = self.sales_path()
        overwrite = self.options.overwrite
        target = sales
        if self.options.mode != 'live':
            target = copy_for_demo(sales, self.ctx.root / 'output' / sales.name)
            overwrite = 'yes'
        if overwrite == 'ask' and self.has_sheet(target):
            overwrite = 'yes' if self.ctx.ask(f'{target.name} 已存在“账面毛利”sheet，是否覆盖？') else 'no'
        try:
            result = publish(target, rows, overwrite == 'yes', self.ctx.run_id, self.ctx.root)
        except PublishError as exc:
            self.ctx.record('发布账面毛利', 'failed', str(exc))
            raise
        message = f'写入 {result.rows} 行到 {result.path.name} [{result.sheet}]' + ('（未覆盖旧表）' if result.sheet != '账面毛利' else '')
        self.ctx.record('发布账面毛利', 'success', message, artifacts=[str(result.path)] + ([str(result.backup)] if result.backup else []))
        self.ctx.emit('result', path=str(result.path), sheet=result.sheet, backup=str(result.backup) if result.backup else None)
        return 'success'

    @staticmethod
    def has_sheet(path: Path) -> bool:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True)
        try:
            return '账面毛利' in wb.sheetnames
        finally:
            wb.close()

    # ---------- 路径 ----------
    def sales_path(self) -> Path:
        if self.options.sales_detail:
            if not self.options.sales_detail.is_file():
                raise ValueError(f'销售明细文件不存在: {self.options.sales_detail}')
            return self.options.sales_detail
        return require_path(self.cfg, 'paths.sales_detail', '销售明细')

    def archive_dir(self) -> Path:
        path = self.cfg.resolve_path('paths.order_report_archive') or self.cfg.base_dir / 'runtime' / 'order_report'
        return Path(path)

    def download_dir(self) -> Path:
        path = self.cfg.resolve_path('paths.browser_download_dir')
        if path is None:
            return self.ctx.downloads
        Path(path).mkdir(parents=True, exist_ok=True)
        return Path(path)
