from pathlib import Path

from book_gross_profit.adapters.huawei_export import HuaweiExporter


class FakePage:
    def __init__(self):
        self.calls = []

    def screenshot(self, path, full_page=False):
        self.calls.append(path)
        Path(path).write_bytes(b'png')


class FakeCtx:
    def __init__(self, root):
        self.root = root

    def log(self, message):
        pass


def test_shot_only_in_preview_or_failure(tmp_path):
    he = HuaweiExporter(cfg=None, ctx=FakeCtx(tmp_path), download_dir=tmp_path / 'dl')
    page = FakePage()
    # live 正常步骤不落盘
    assert he._shot(page, 'dates-filled') is None
    assert page.calls == [] and not list(tmp_path.glob('*.png'))
    # 失败留证强制截图
    assert he._shot(page, 'export-failed', force=True) is not None
    assert len(page.calls) == 1
    # preview 模式保留校对截图
    he._preview = True
    assert he._shot(page, 'report-page') is not None
    assert len(page.calls) == 2
