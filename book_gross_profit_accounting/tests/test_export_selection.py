from datetime import datetime, timedelta

from book_gross_profit.adapters.huawei_export import next_task_earliest


def test_next_task_earliest_ignores_previous_segment_task():
    # 上一片任务创建于 13:50:33，下一片提交于 13:51:39：若仍按回退 2 分钟会误选上一片任务
    submitted = datetime(2026, 12, 25, 13, 51, 42)
    prev_created = datetime(2026, 12, 25, 13, 50, 33)
    earliest = next_task_earliest(submitted, prev_created)
    assert earliest == prev_created + timedelta(seconds=1)
    assert earliest > prev_created
    # 上一片任务创建时间早于回退窗口时，按回退窗口取
    old = datetime(2026, 12, 25, 13, 0, 0)
    assert next_task_earliest(submitted, old) == submitted - timedelta(minutes=2)
    # 本轮首个分片没有上一片记录
    assert next_task_earliest(submitted, None) == submitted - timedelta(minutes=2)
