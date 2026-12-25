"""配置读取：YAML 中的相对路径以配置文件所在目录为基准；保存时保留注释，便于用户手工修改。"""
from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
from typing import Any

import yaml

try:  # ruamel 支持保留注释的往返读写，缺失时退回 PyYAML
    from ruamel.yaml import YAML
    _rt = YAML()
    _rt.preserve_quotes = True
    _rt.width = 4096
    _rt.indent(mapping=2, sequence=4, offset=2)
except ImportError:  # pragma: no cover
    _rt = None


class ConfigError(Exception):
    pass


def _load_yaml(text: str) -> Any:
    if _rt is not None:
        return _rt.load(text)
    return yaml.safe_load(text)


@dataclass
class AppConfig:
    path: Path
    data: dict

    @classmethod
    def load(cls, path: str | Path) -> 'AppConfig':
        path = Path(path).resolve()
        if not path.is_file():
            raise ConfigError(f'配置文件不存在: {path}')
        data = _load_yaml(path.read_text(encoding='utf-8')) or {}
        if not isinstance(data, dict):
            raise ConfigError('配置文件内容必须为 YAML 映射')
        return cls(path=path, data=data)

    @property
    def base_dir(self) -> Path:
        return self.path.parent

    def get(self, dotted: str, default: Any = None) -> Any:
        node: Any = self.data
        for key in dotted.split('.'):
            if not isinstance(node, dict) or key not in node:
                return default
            node = node[key]
        return default if node is None else node

    def resolve_path(self, dotted: str, default: str | Path | None = None) -> Path | None:
        value = self.get(dotted, default)
        if value in (None, ''):
            return None
        text = os.path.expandvars(str(value)).strip()
        candidate = Path(text).expanduser()
        if not candidate.is_absolute():
            candidate = self.base_dir / candidate
        return candidate.resolve()

    def section(self, name: str) -> dict:
        value = self.get(name, {})
        return value if isinstance(value, dict) else {}

    def update(self, dotted: str, value: Any) -> None:
        """只更新自己管理的字段，其余键保持原样。"""
        node = self.data
        keys = dotted.split('.')
        for key in keys[:-1]:
            if not isinstance(node.get(key), dict):
                node[key] = {}
            node = node[key]
        node[keys[-1]] = value

    def save(self) -> None:
        if _rt is not None:
            with open(self.path.with_suffix('.tmp'), 'w', encoding='utf-8', newline='\n') as handle:
                _rt.dump(self.data, handle)
        else:
            text = yaml.safe_dump(self.data, allow_unicode=True, sort_keys=False)
            self.path.with_suffix('.tmp').write_text(text, encoding='utf-8')
        os.replace(self.path.with_suffix('.tmp'), self.path)
