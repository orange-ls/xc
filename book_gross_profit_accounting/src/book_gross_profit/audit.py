"""审计记录：每个结果行的取值来源、匹配键、候选、计算方式与差额。"""
from __future__ import annotations

from csv import writer
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any


@dataclass
class AuditEntry:
    result_row: int
    contract: str
    field: str
    source: str
    source_row: int | None
    method: str
    detail: str = ''
    difference: Decimal | None = None


@dataclass
class AuditLog:
    entries: list[AuditEntry] = field(default_factory=list)

    def add(self, result_row: int, contract: str, field: str, source: str, source_row: int | None,
            method: str, detail: str = '', difference: Decimal | None = None) -> None:
        self.entries.append(AuditEntry(result_row, contract, field, source, source_row, method, detail, difference))

    def save(self, path: Path) -> Path:
        with open(path, 'w', newline='', encoding='utf-8-sig') as handle:
            out = writer(handle)
            out.writerow(['结果行号', '下单合同号', '字段', '来源文件', '来源行号', '计算方式', '说明', '差额'])
            for entry in self.entries:
                out.writerow([entry.result_row, entry.contract, entry.field, Path(entry.source).name,
                              entry.source_row, entry.method, entry.detail, entry.difference])
        return path

    def stats(self) -> dict[str, Any]:
        counts: dict[str, int] = {}
        for entry in self.entries:
            counts[entry.method] = counts.get(entry.method, 0) + 1
        return counts
