# -*- coding: utf-8 -*-
"""生成演示用的 Pareto Excel 数据，覆盖看板的两个统计窗口。

看板的窗口基准是「机器当前时间」：
    * 近 24 小时：末点 = 最后一个走完的整点（即 now 截断到整点再减 1 小时）
    * 近 7 天   ：末点 = 昨天
所以演示数据必须跟着当前时间走，放旧了窗口里就没有文件、页面会显示缺口。

产出目录从 data_paths 取，和看板 / 采集端是同一处（程序所在目录下的 data/）：
    data/hourly/Type_YYYYMMDD_HHMM.xlsx
    data/daily/ Type_YYYYMMDD.xlsx

只用 openpyxl + 标准库，版式对齐 DCS 的 Pareto Report：顶部报表头
（Start/End/Row limit/Rows retrieved/Bar limit），下面是 Type|Tag|Description|Count。

用法：
    python data_generator.py
"""

import os
import random
from datetime import datetime, timedelta

from openpyxl import Workbook

from data_paths import subdirs

# 结果可复现，便于自测比对
random.seed(20261211)

# 贴近真实 DCS 的操作 / 报警 Tag 池（Tag, 描述）
OPERATION_TAGS = [
    ("OP_LOGIN", "用户登录"),
    ("OP_LOGOUT", "用户登出"),
    ("OP_QUERY", "执行查询"),
    ("OP_EXPORT", "导出报表"),
    ("OP_ACK", "确认告警"),
    ("OP_CLEAR", "清除告警"),
    ("OP_CONFIG", "修改配置"),
    ("OP_SWITCH", "主备切换"),
    ("OP_BACKUP", "数据备份"),
    ("OP_RESTORE", "数据恢复"),
]

ALARM_TAGS = [
    ("ALM_LINK_DOWN", "链路中断"),
    ("ALM_CPU_HIGH", "CPU 使用率过高"),
    ("ALM_MEM_HIGH", "内存使用率过高"),
    ("ALM_DISK_FULL", "磁盘空间不足"),
    ("ALM_POWER", "电源异常"),
    ("ALM_TEMP_HIGH", "温度过高"),
    ("ALM_HEARTBEAT", "心跳丢失"),
    ("ALM_SIGNAL_LOST", "信号丢失"),
    ("ALM_DB_TIMEOUT", "数据库超时"),
    ("ALM_QUEUE_BACKLOG", "队列积压"),
]


def _daily_cycle(dt: datetime) -> float:
    """一天内的负载曲线：白天高、凌晨低。返回 0.35 ~ 1.35 的系数。"""
    hour = dt.hour
    if 1 <= hour <= 5:          # 凌晨低谷
        return 0.35
    if 9 <= hour <= 11 or 14 <= hour <= 18:   # 上下午高峰
        return 1.35
    if 7 <= hour <= 21:
        return 1.0
    return 0.65


def _build_rows(type_name: str, slot_dt: datetime, scale: float) -> list:
    """给一个时间桶造若干 Tag 的计数，返回 [(tag, description, count), ...]。"""
    pool = OPERATION_TAGS if type_name == "Operation" else ALARM_TAGS
    cycle = _daily_cycle(slot_dt)

    # 每个时段挑一部分 Tag（不总是满量，看起来更自然），按池子顺序后排序
    k = random.randint(6, len(pool))
    picked = random.sample(pool, k)

    rows = []
    for tag, desc in picked:
        base = 40 if type_name == "Operation" else 6
        value = int(base * scale * cycle * random.uniform(0.5, 1.8))
        value = max(1, value)
        rows.append((tag, desc, value))
    rows.sort(key=lambda r: (-r[2], r[0]))   # Pareto：计数从大到小
    return rows


def _write_report(path: str, start_dt: datetime, end_dt: datetime,
                  type_name: str, rows: list) -> None:
    """按 Pareto Report 版式写一个 xlsx。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Pareto"

    ws.append(["Pareto Report"])
    ws.append(["Start:", start_dt.strftime("%Y/%m/%d %H:%M:%S")])
    ws.append(["End:", end_dt.strftime("%Y/%m/%d %H:%M:%S")])
    ws.append(["Row limit:", 1000])
    ws.append(["Rows retrieved:", len(rows)])
    ws.append(["Bar limit:", 20])
    ws.append([])
    ws.append(["Type", "Tag", "Description", "Count"])
    for tag, desc, count in rows:
        ws.append([type_name, tag, desc, count])

    wb.save(path)


def generate(now: datetime | None = None) -> dict:
    """生成覆盖两个窗口的演示数据，返回统计信息。"""
    now = now or datetime.now()
    dir_daily, dir_hourly, _log_dir = subdirs()
    os.makedirs(dir_daily, exist_ok=True)
    os.makedirs(dir_hourly, exist_ok=True)

    hour_anchor = now.replace(minute=0, second=0, microsecond=0) - timedelta(hours=1)
    day_anchor = now.date() - timedelta(days=1)

    hourly_count = 0
    for i in range(23, -1, -1):
        slot = hour_anchor - timedelta(hours=i)
        for type_name in ("Operation", "Alarm"):
            rows = _build_rows(type_name, slot, scale=1.0)
            name = f"{type_name}_{slot.strftime('%Y%m%d_%H%M')}.xlsx"
            _write_report(os.path.join(dir_hourly, name),
                          slot, slot + timedelta(hours=1), type_name, rows)
            hourly_count += 1

    daily_count = 0
    for i in range(6, -1, -1):
        day = day_anchor - timedelta(days=i)
        start_dt = datetime(day.year, day.month, day.day)
        # 日报是全天累计，量级比单小时大
        for type_name in ("Operation", "Alarm"):
            rows = _build_rows(type_name, start_dt.replace(hour=12), scale=8.0)
            name = f"{type_name}_{day.strftime('%Y%m%d')}.xlsx"
            _write_report(os.path.join(dir_daily, name),
                          start_dt, start_dt + timedelta(days=1), type_name, rows)
            daily_count += 1

    return {
        "hourly_dir": dir_hourly,
        "daily_dir": dir_daily,
        "hour_anchor": hour_anchor,
        "day_anchor": day_anchor,
        "hourly_files": hourly_count,
        "daily_files": daily_count,
    }


if __name__ == "__main__":
    info = generate()
    print("演示数据已生成：")
    print(f"  时报目录 {info['hourly_dir']}  —— {info['hourly_files']} 个文件（末点 {info['hour_anchor']}）")
    print(f"  日报目录 {info['daily_dir']}    —— {info['daily_files']} 个文件（末点 {info['day_anchor']}）")
