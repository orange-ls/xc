"""匹配与计算：订单全字段报表、外挂毛利表、考试券、一对多/多对一、毛利率与激励核对、备注。"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from typing import Any

from .audit import AuditLog
from .calc import REMARK_CHECK, REMARK_INCENTIVE, REMARK_PROVISION, REMARK_RATE_OK, ResultRow
from .excel_io import to_decimal
from .margin_tables import CATEGORY_DISCOUNT, CATEGORY_FREIGHT, MarginTable
from .order_report import OrderLine, OrderReport
from .pivot import EXTERNAL_KEY, DetailRow, is_exam_voucher, split_keys

EXAM_REBATE_RATE = Decimal('0.015')
SUPERVENDOR_PREFIX = 'CY'


@dataclass
class MatchStats:
    rows: int = 0
    provisions: int = 0
    external: int = 0
    exam_vouchers: int = 0
    order_lines_used: int = 0
    margin_used: int = 0
    unresolved: int = 0
    remarks: dict[str, int] = field(default_factory=dict)

    def remark(self, value: str) -> None:
        if value:
            self.remarks[value] = self.remarks.get(value, 0) + 1


@dataclass
class _Group:
    rows: list[ResultRow]
    taxes: set[Decimal]


class Matcher:
    def __init__(self, tolerance: Decimal, order_report: OrderReport, margin: MarginTable, margin_sup: MarginTable,
                 audit: AuditLog):
        self.tolerance = tolerance
        self.orders = order_report
        self.margin = margin
        self.margin_sup = margin_sup
        self.audit = audit
        self.stats = MatchStats()

    # ---------- 入口 ----------
    def run(self, groups: list[dict[str, Any]], provisions: list[DetailRow]) -> list[ResultRow]:
        rows: list[ResultRow] = []
        for idx, group in enumerate(groups, start=3):
            row = ResultRow(row_no=idx, source='pivot')
            v = group['values']
            s = group['sums']
            row.values = {
                '出具发票日': v['出具发票日'], '实际销售员名称': v['销售员'], '行项目销售员': v['销售员编码'],
                '一级部门': v['一级部门'], '二级部门': v['二级部门'], '三级部门': v['三级部门'],
                '客户名称': v['客户名称'], '下单合同号': v['下单合同号'], '项目名称': v['项目名称'],
                '是否直发': v['是否直发'], '返款折扣×汇率': s['返款折扣×汇率'], '合同金额': s['合同含税金额'],
                '合同税后金额': s['合同不含税金额'], '成本总价': s['订单成本（利润中心货币）'], '税率': v['实际税率'],
                '服务产品线': v['服务产品线'], '服务产品线类别': v['服务产品线类别'],
            }
            row.tax = v['实际税率']
            row.keys = split_keys(v['下单合同号'])
            rows.append(row)
            self.stats.rows += 1

        groups_by_keys: dict[frozenset, _Group] = {}
        for row in rows:
            key = frozenset(row.keys)
            bucket = groups_by_keys.setdefault(key, _Group(rows=[], taxes=set()))
            bucket.rows.append(row)
            if row.tax is not None:
                bucket.taxes.add(row.tax)

        usage: dict[int, list[ResultRow]] = {}
        for bucket in groups_by_keys.values():
            self._match_freight_rebate(bucket, usage)
        self._split_shared_rebates(usage)
        for bucket in groups_by_keys.values():
            self._match_margin_rate(bucket)
        for bucket in groups_by_keys.values():
            self._check_incentive(bucket)
        for row in rows:
            self._finish_row(row)

        for detail in provisions:
            rows.append(self._provision_row(len(rows) + 3, detail))
        self.stats.provisions = len(provisions)
        for row in rows:
            row.compute_totals()
            for name in ('运费', '现金返点', '毛利表毛利率', '毛利表激励', '总成本', '毛利', '毛利率', '毛利率差异'):
                row.values.setdefault(name, None)
            if row.source == 'pivot' and is_exam_voucher(row.values.get('二级部门') or '', row.values.get('项目名称') or ''):
                # 考试券：毛利表毛利率默认等于毛利率，需在毛利率算出后再赋值
                row.values['毛利表毛利率'] = row.values.get('毛利率')
                rate, table = row.values.get('毛利率'), row.values.get('毛利表毛利率')
                row.values['毛利率差异'] = rate - table if rate is not None and table is not None else None
            row.finalize()
            self.stats.remark(row.remark)
            if row.unresolved and not row.remark:
                row.remark = REMARK_CHECK
                self.stats.remark(row.remark)
            row.values['备注'] = row.remark or None
        return rows

    # ---------- 运费、返点 ----------
    def _match_freight_rebate(self, bucket: _Group, usage: dict[int, list[ResultRow]]) -> None:
        multi_tax = len(bucket.taxes) > 1
        for row in bucket.rows:
            if not row.keys or row.keys == [EXTERNAL_KEY]:
                self.stats.external += 1
                continue
            if row.tax is None:
                row.unresolved = True
                continue
            freight = Decimal(0)
            rebate = Decimal(0)
            parts: dict[int, Decimal] = {}
            row.order_parts = parts
            found = False
            for key in row.keys:
                line = self._pick_order_line(key, row)
                if line is not None:
                    found = True
                    if line.freight is not None:
                        freight += line.freight * Decimal(-1) / (Decimal(1) + row.tax)
                    if line.cash_discount is not None:
                        part = line.cash_discount / (Decimal(1) + row.tax)
                        rebate += part
                        parts[id(line)] = parts.get(id(line), Decimal(0)) + part
                    usage.setdefault(id(line), {'line': line, 'rows': []})['rows'].append(row)
                    self.stats.order_lines_used += 1
                    self.audit.add(row.row_no, row.values['下单合同号'], '运费/现金返点', line.source, line.row,
                                   '订单全字段报表', f'税率 {row.tax}，版本 {line.version}，'
                                   f'候选 {len(self.orders.lines.get(key, []))} 行',
                                   self._order_diff(line, row))
                    continue
                table = self.margin_sup if key.startswith(SUPERVENDOR_PREFIX) else self.margin
                # 单号在外挂表存在但金额为空时视为匹配到 0，而不是未匹配
                found = found or bool(table.costs.get(key))
                direct = multi_tax and table.has_tax_groups(key, CATEGORY_DISCOUNT, bucket.taxes)
                for category, target in ((CATEGORY_FREIGHT, 'freight'), (CATEGORY_DISCOUNT, 'rebate')):
                    cost = table.pick_cost(key, category, row.tax)
                    if cost is None or cost.amount is None:
                        continue
                    found = True
                    # 两个税率时外挂按税率分组，直接填成本金额不再除税（Q13）
                    if direct:
                        value = cost.amount
                    elif cost.tax is None:
                        row.unresolved = True
                        self.audit.add(row.row_no, row.values['下单合同号'], category, str(table.path), cost.row,
                                       '外挂税率缺失', '无法解析合同类型/税率')
                        continue
                    else:
                        value = cost.amount / (Decimal(1) + cost.tax)
                    if target == 'freight':
                        freight += value
                    else:
                        rebate += value
                    self.stats.margin_used += 1
                    self.audit.add(row.row_no, row.values['下单合同号'], category, str(table.path), cost.row,
                                   '外挂毛利表', f'税率 {cost.tax}' + ('，两税率直填' if direct else '')
                                   + f'，候选 {len(table.costs.get(key, []))} 行')
            if not found:
                row.unresolved = True
                self.audit.add(row.row_no, row.values['下单合同号'], '运费/现金返点', '', None, '未匹配',
                               '订单全字段报表与外挂表均无该单号')
                continue
            row.values['运费'] = freight
            row.values['现金返点'] = rebate

    def _pick_order_line(self, key: str, row: ResultRow) -> OrderLine | None:
        lines = self.orders.lines.get(key)
        if not lines:
            return None
        cost = row.values.get('成本总价') or Decimal(0)
        matched = [line for line in lines if line.total_amount is not None
                   and abs(line.total_amount / (Decimal(1) + row.tax) - cost) <= self.tolerance]
        if matched:
            return max(matched, key=lambda line: (line.version or Decimal(-1), line.row))
        if len(lines) == 1:
            return lines[0]
        # 订单总金额都对不上时取版本最新，并标记人工核对
        row.unresolved = True
        return max(lines, key=lambda line: (line.version or Decimal(-1), line.row))

    def _order_diff(self, line: OrderLine, row: ResultRow) -> Decimal | None:
        if line.total_amount is None:
            return None
        return line.total_amount / (Decimal(1) + row.tax) - (row.values.get('成本总价') or Decimal(0))

    def _split_shared_rebates(self, usage: dict[int, dict]) -> None:
        """同一订单全字段行被多行账面毛利共用时（分批开单），按成本总价比例拆分该行贡献的现金返点。"""
        for entry in usage.values():
            users = entry['rows']
            if len(users) < 2:
                continue
            total_cost = sum((r.values.get('成本总价') or Decimal(0)) for r in users)
            for row in users:
                part = row.order_parts.get(id(entry['line']))
                if part is None:
                    continue
                share = (row.values.get('成本总价') or Decimal(0)) / total_cost if total_cost else Decimal(1) / len(users)
                row.values['现金返点'] = row.values['现金返点'] - part + part * share
                self.audit.add(row.row_no, row.values['下单合同号'], '现金返点', entry['line'].source, entry['line'].row,
                               '按开单比例拆分', f'共用 {len(users)} 行，比例 {share.quantize(Decimal("0.0001"))}')

    # ---------- 毛利表毛利率、激励 ----------
    def _match_margin_rate(self, bucket: _Group) -> None:
        lines = self._summary_lines(bucket)
        for row in bucket.rows:
            if row.keys == [EXTERNAL_KEY]:
                continue
            line = self._pick_summary(lines, row.tax) if lines else None
            if line is None:
                if row.keys:
                    row.unresolved = True
                    self.audit.add(row.row_no, row.values['下单合同号'], '毛利表毛利率', '', None, '未匹配',
                                   '外挂成本与总价无该单号')
                continue
            table = self.margin_sup if any(k.startswith(SUPERVENDOR_PREFIX) for k in row.keys) else self.margin
            self.audit.add(row.row_no, row.values['下单合同号'], '毛利表毛利率', str(table.path), line.row,
                           '外挂成本与总价', f'税率 {"、".join(str(t) for t in line.taxes)}，候选 {len(lines)} 行')
            self._apply_summary(row, line, bucket)
        self._verify_group_margin(bucket)

    def _summary_lines(self, bucket: _Group) -> list:
        lines: list[Any] = []
        seen: set[int] = set()
        for key in bucket.rows[0].keys:
            table = self.margin_sup if key.startswith(SUPERVENDOR_PREFIX) else self.margin
            for line in table.summaries.get(key, []):
                if id(line) not in seen:
                    seen.add(id(line))
                    lines.append(line)
        return lines

    @staticmethod
    def _pick_summary(lines: list, tax: Decimal | None):
        if not lines:
            return None
        if tax is not None:
            same = [line for line in lines if tax in line.taxes]
            if same:
                return same[-1]
        return lines[-1]

    def _apply_summary(self, row: ResultRow, line, bucket: _Group) -> None:
        row.values['毛利表毛利率'] = line.margin_rate
        if row is not bucket.rows[0] and len(bucket.rows) > 1 and self._shared_summary(bucket, line):
            return
        row.values['毛利表激励'] = line.incentive

    def _shared_summary(self, bucket: _Group, line) -> bool:
        """多行共用同一外挂行时激励只填第一行。"""
        lines = self._summary_lines(bucket)
        return all(self._pick_summary(lines, r.tax) is line for r in bucket.rows)

    def _verify_group_margin(self, bucket: _Group) -> None:
        """6.2/Q15：账面毛利多行对应外挂同一行时，金额核对通过则各行都填毛利率并备注“毛利率ok”。"""
        if len(bucket.rows) < 2:
            return
        lines = self._summary_lines(bucket)
        picked = {id(self._pick_summary(lines, r.tax)) for r in bucket.rows}
        if len(picked) != 1 or id(None) in picked:
            return
        line = next(l for l in lines if id(l) in picked)
        for row in bucket.rows:
            row.values['毛利表毛利率'] = line.margin_rate
            row.values.pop('毛利表激励', None)
        # 合并行只有一个激励金额，只填第一行（Q15）
        bucket.rows[0].values['毛利表激励'] = line.incentive
        sum_contract = sum((r.values.get('合同金额') or Decimal(0)) for r in bucket.rows)
        sum_net = sum((r.values.get('合同税后金额') or Decimal(0)) for r in bucket.rows)
        sum_total = sum((r.values.get('成本总价') or Decimal(0)) + (r.values.get('运费') or Decimal(0))
                        + (r.values.get('现金返点') or Decimal(0)) for r in bucket.rows)
        analysis = line.analysis_cost
        contract_ok = line.contract_amount is not None
        if len(bucket.taxes) <= 1:
            contract_ok = contract_ok and abs(sum_contract - line.contract_amount) <= self.tolerance
            tax = next(iter(bucket.taxes), None)
            # 文档写 总成本×(1+税率)=分析成本，样例实际为 总成本=分析成本，任一成立即通过
            total_ok = analysis is not None and tax is not None and (
                abs(sum_total * (Decimal(1) + tax) - analysis) <= self.tolerance
                or abs(sum_total - analysis) <= self.tolerance)
        else:
            contract_ok = contract_ok and abs(sum_net - line.contract_amount) <= self.tolerance
            total_ok = analysis is not None and abs(sum_total - analysis) <= self.tolerance
        passed = contract_ok and total_ok
        for row in bucket.rows:
            self.audit.add(row.row_no, row.values['下单合同号'], '毛利表毛利率', '', line.row, '合并行核对',
                           f'Σ合同金额 {sum_contract}，Σ税后 {sum_net}，Σ总成本 {sum_total}，'
                           f'外挂合同金额 {line.contract_amount}，分析成本 {analysis}，通过={passed}',
                           (analysis - sum_total) if analysis is not None else None)
            if passed:
                row.remark = REMARK_RATE_OK
            else:
                row.unresolved = True

    def _check_incentive(self, bucket: _Group) -> None:
        """6.3：Σ激励 + Σ返款折扣×汇率 应为 0，否则备注“激励需检查”。"""
        incentive = sum((r.values.get('毛利表激励') or Decimal(0)) for r in bucket.rows)
        rebate = sum((r.values.get('返款折扣×汇率') or Decimal(0)) for r in bucket.rows)
        if abs(incentive + rebate) <= self.tolerance:
            return
        for row in bucket.rows:
            if REMARK_INCENTIVE not in row.remark:
                row.remark = f'{row.remark}；{REMARK_INCENTIVE}' if row.remark else REMARK_INCENTIVE
            self.audit.add(row.row_no, row.values['下单合同号'], '毛利表激励', '', None, '激励核对',
                           f'Σ激励 {incentive}，Σ返款折扣×汇率 {rebate}', incentive + rebate)

    # ---------- 收尾 ----------
    def _finish_row(self, row: ResultRow) -> None:
        if row.source != 'pivot':
            return
        if row.keys == [EXTERNAL_KEY]:
            return
        if row.tax is None:
            return
        if is_exam_voucher(row.values.get('二级部门') or '', row.values.get('项目名称') or ''):
            # 纯考试券：返点=成本总价×1.5%，运费=0，毛利表激励照常从毛利表取
            self.stats.exam_vouchers += 1
            row.values['运费'] = Decimal(0)
            row.values['现金返点'] = (row.values.get('成本总价') or Decimal(0)) * EXAM_REBATE_RATE
            row.unresolved = False
            self.audit.add(row.row_no, row.values['下单合同号'], '现金返点', '', None, '考试券', '成本总价×0.015，运费 0')
            return
        contract = row.values.get('合同金额')
        if contract is not None and contract < 0:
            # 合同金额为负数时运费和返点都改为负数
            for name in ('运费', '现金返点'):
                value = row.values.get(name)
                if value is not None:
                    row.values[name] = -abs(value)

    def _provision_row(self, row_no: int, detail: DetailRow) -> ResultRow:
        v = detail.values
        row = ResultRow(row_no=row_no, source='provision')
        row.values = {
            '出具发票日': v.get('出具发票日'), '实际销售员名称': v.get('销售员'), '行项目销售员': v.get('销售员编码'),
            '一级部门': v.get('一级部门'), '二级部门': v.get('二级部门'), '三级部门': v.get('三级部门'),
            '客户名称': v.get('客户名称'), '下单合同号': v.get('下单合同号'), '项目名称': v.get('项目名称'),
            '是否直发': v.get('是否直发'), '返款折扣×汇率': to_decimal(v.get('返款折扣×汇率')),
            '合同金额': to_decimal(v.get('合同含税金额')), '合同税后金额': to_decimal(v.get('合同不含税金额')),
            '成本总价': to_decimal(v.get('订单成本（利润中心货币）')), '税率': to_decimal(v.get('实际税率')),
            '服务产品线': v.get('服务产品线'), '服务产品线类别': v.get('服务产品线类别'),
            # 预提：总成本 = 成本总价，运费/返点不填
            '运费': None, '现金返点': None, '总成本': to_decimal(v.get('订单成本（利润中心货币）')),
        }
        row.remark = REMARK_PROVISION
        return row
