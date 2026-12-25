from pathlib import Path

from book_gross_profit.config import AppConfig
from book_gross_profit.pipeline import missing_inputs


def test_missing_inputs_reports_all_at_once(tmp_path):
    cfg = AppConfig(path=tmp_path / 'config.yaml', data={
        'paths': {'sales_detail': 'nope.xlsx', 'margin_table': str(tmp_path / 'm.xlsx'),
                  'margin_table_sup': str(tmp_path / 's.xlsx')}})
    (tmp_path / 'm.xlsx').touch()
    missing = missing_inputs(cfg, 'build')
    assert len(missing) == 2
    assert any('销售明细' in m for m in missing) and any('超聚变毛利表' in m for m in missing)
    # 仅下载阶段不依赖销售明细与外挂表
    assert missing_inputs(cfg, 'download') == []
    assert missing_inputs(cfg, 'publish', tmp_path / 'other.xlsx') == [
        '销售明细文件不存在: ' + str(tmp_path / 'other.xlsx'),
        f'超聚变毛利表文件不存在或未配置（paths.margin_table_sup）: {tmp_path / "s.xlsx"}']
