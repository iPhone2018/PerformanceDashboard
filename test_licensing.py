# -*- coding: utf-8 -*-
"""离线授权核心库行为测试（不依赖真实墙钟 / 真实存储）。

直接运行： python test_licensing.py
覆盖：
    T01 签发 -> 验签闭环
    T02 载荷/签名改动 -> E002
    T03 换机 -> E003
    T04 同码重复激活 -> E004
    T05 双码累加
    T06 回拨不退还额度 + anomaly + 1
    T07 快进按差值扣额度
    T12 三次回拨冻结 -> 新码解冻恢复
"""

import sys
import traceback
from datetime import date

from licensing import (
    KEY_ID,
    HiddenOsStore,
    LicenseEngine,
    LicenseError,
    MemoryStore,
    generate_code,
    machine_code,
)
from licensing.payload import PAYLOAD_SIZE, decode_code, encode_code

# 固定基准时间（2026-12-01 本地时间），派生 issue_date 保证与注入时钟一致
BASE = 1764547200.0  # 2026-12-01 00:00:00 UTC 附近，具体值不重要，只要自洽
ISSUE_DATE = date.fromtimestamp(BASE)


class Clock:
    """可控时钟：墙钟可任意跳变，单调时钟默认不动以隔离 consumed_mono。"""

    def __init__(self, t0=BASE):
        self.t = float(t0)
        self.mono = 0.0

    def now(self):
        return self.t

    def monotonic(self):
        return self.mono

    def advance(self, seconds):
        self.t += seconds

    def rewind(self, seconds):
        self.t -= seconds


def make_engine(clock, store=None):
    store = store or MemoryStore()
    return LicenseEngine(store, now_fn=clock.now, monotonic_fn=clock.monotonic)


def make_code(clock, machine_text, days, valid_days=30, code_id=None):
    return generate_code(
        machine_text,
        days,
        valid_days=valid_days,
        issue_date=date.fromtimestamp(clock.t),
        code_id=code_id,
    )["code"]


def expect_error(fn, code):
    try:
        fn()
    except LicenseError as exc:
        assert exc.code == code, "期望 %s，实际 %s(%s)" % (code, exc.code, exc.message)
        return exc
    raise AssertionError("期望抛出 %s，但没有抛异常" % code)


# --------------------------------------------------------------------------
def t01_sign_verify_roundtrip():
    clock = Clock()
    engine = make_engine(clock)
    code = make_code(clock, machine_code(), 30)
    fields = engine.verify_code(code)
    assert fields["duration_days"] == 30, fields
    assert fields["code_id_hex"] and len(fields["code_id_hex"]) == 10
    assert fields["machine_digest"].hex().upper() == machine_code()
    print("T01 签发->验签闭环 OK  duration_days=%d" % fields["duration_days"])


def t02_tampered_code():
    clock = Clock()
    engine = make_engine(clock)
    code = make_code(clock, machine_code(), 30)
    raw = bytearray(decode_code(code))
    raw[PAYLOAD_SIZE] ^= 0x01  # 改动签名首字节
    bad = encode_code(bytes(raw))
    expect_error(lambda: engine.verify_code(bad), "E002")
    print("T02 改动签名 -> E002 OK")


def t03_wrong_machine():
    clock = Clock()
    engine = make_engine(clock)
    # 为一个不相干的机器码签发，签名合法但与当前机器不符
    code = make_code(clock, "0011223344556677", 30)
    expect_error(lambda: engine.verify_code(code), "E003")
    print("T03 换机 -> E003 OK")


def t04_duplicate_activation():
    clock = Clock()
    engine = make_engine(clock)
    code = make_code(clock, machine_code(), 30)
    status = engine.activate(code)
    assert status["usable"], status
    before = status["remaining_seconds"]
    expect_error(lambda: engine.activate(code), "E004")
    after = engine.status()["remaining_seconds"]
    assert after == before, "重复激活不应改变额度：%s -> %s" % (before, after)
    print("T04 同码重复激活 -> E004 OK (额度保持 %s 秒)" % after)


def t05_two_codes_accumulate():
    clock = Clock()
    engine = make_engine(clock)
    code_a = make_code(clock, machine_code(), 30)
    code_b = make_code(clock, machine_code(), 15)
    engine.activate(code_a)
    status = engine.activate(code_b)
    expected = (30 + 15) * 86400
    assert status["remaining_seconds"] == expected, status
    assert len(engine._load()["used"]) == 2
    print("T05 双码累加 OK remaining=%d 秒" % status["remaining_seconds"])


def t06_rollback_no_gain():
    clock = Clock()
    engine = make_engine(clock)
    engine.activate(make_code(clock, machine_code(), 30))
    before = engine.status()["remaining_seconds"]
    # 墙钟回拨 2 小时（> ROLLBACK_TOLERANCE 的 1 小时）
    clock.rewind(7200)
    state = engine.settle()
    after = int(round(state["remaining"]))
    assert after == before, "回拨不应退还额度：%s -> %s" % (before, after)
    assert state["anomaly"] == 1, state["anomaly"]
    assert not state["frozen"], "单次回拨不应冻结"
    print("T06 回拨不退还额度 + anomaly=1 OK (remaining=%d)" % after)


def t07_forward_jump_deducts():
    clock = Clock()
    engine = make_engine(clock)
    engine.activate(make_code(clock, machine_code(), 30))
    before = engine.status()["remaining_seconds"]
    clock.advance(86400)  # 快进 1 天（< 30 天阈值，不触发可疑计数）
    state = engine.settle()
    after = int(round(state["remaining"]))
    assert before - after == 86400, "快进应按差值扣额度：%s -> %s" % (before, after)
    assert state["anomaly"] == 0, state["anomaly"]
    print("T07 快进扣额度 OK 扣减=%d 秒" % (before - after))


def t12_three_rollbacks_freeze_then_recover():
    clock = Clock()
    engine = make_engine(clock)
    engine.activate(make_code(clock, machine_code(), 30))
    before = engine.status()["remaining_seconds"]
    clock.rewind(7200)
    for _ in range(3):
        state = engine.settle()
    assert state["frozen"], "三次回拨应冻结"
    assert state["anomaly"] >= 3, state["anomaly"]
    status = engine.status()
    assert status["state"] == "frozen", status
    assert not status["usable"], status
    assert status["remaining_seconds"] == before, "冻结不应改变额度"

    # 新激活码解冻并恢复
    recovered = engine.activate(make_code(clock, machine_code(), 10))
    assert not recovered["frozen"], recovered
    assert recovered["usable"], recovered
    assert recovered["remaining_seconds"] == before + 10 * 86400, recovered
    print("T12 三次回拨冻结 -> 新码解冻恢复 OK (remaining=%d)" % recovered["remaining_seconds"])


def t08_import_check():
    import licensing  # noqa: F401
    assert KEY_ID == 1
    print("T08 import licensing OK")


def t09_bad_format():
    clock = Clock()
    engine = make_engine(clock)
    expect_error(lambda: engine.verify_code("这不是激活码"), "E001")
    expect_error(lambda: engine.verify_code("AC-AAAA-BBBB"), "E001")
    print("T09 非法格式 -> E001 OK")


def t10_expired_valid_days():
    clock = Clock()
    engine = make_engine(clock)
    # 有效天数 = 2 天；签发后再把时钟快进 5 天，应判为超期
    code = generate_code(machine_code(), 30, valid_days=2,
                         issue_date=date.fromtimestamp(clock.t))["code"]
    clock.advance(5 * 86400)
    expect_error(lambda: engine.verify_code(code), "E005")
    print("T10 超过使用有效期 -> E005 OK")


def t11_wrong_key_id():
    clock = Clock()
    engine = make_engine(clock)
    # 用 key_id=2 签发，当前客户端只认 key_id=1
    code = generate_code(machine_code(), 30, key_id=2,
                         issue_date=date.fromtimestamp(clock.t))["code"]
    expect_error(lambda: engine.verify_code(code), "E008")
    print("T11 版本/密钥号不符 -> E008 OK")


def t13_hidden_store():
    """隐藏存储：写入的是系统隐藏位置，不在程序目录；往返一致；测完清理。"""
    import os
    import shutil

    app = "PerfDashAcceptanceTmp"
    store = HiddenOsStore(app)
    path = getattr(store, "_file_path", None)
    assert path, "mac/linux 下应有隐藏文件路径"
    path = os.path.realpath(os.path.expanduser(path))
    cwd = os.path.realpath(os.getcwd())
    assert os.path.dirname(path) != cwd, "隐藏存储不应落在程序目录：%s" % path

    try:
        store.save({"v": 1, "remaining": 123.0, "used": ["AABB"]})
        loaded = store.load()
        assert loaded["remaining"] == 123.0 and loaded["used"] == ["AABB"]
        assert os.path.exists(path), "隐藏状态文件应已写入"
        # 程序目录下不应出现授权文件
        leftovers = [n for n in os.listdir(cwd) if "license" in n.lower() or n.endswith(".state")]
        assert not leftovers, "程序目录意外出现授权文件：%s" % leftovers
    finally:
        # 还原：删掉本次测试写入的 app 目录
        app_dir = os.path.dirname(os.path.dirname(path))
        if os.path.isdir(app_dir) and os.path.basename(app_dir) == app:
            shutil.rmtree(app_dir, ignore_errors=True)
    print("T13 隐藏存储不在程序目录 + 往返一致 + 已清理 OK")


def main():
    tests = [
        t01_sign_verify_roundtrip,
        t02_tampered_code,
        t03_wrong_machine,
        t04_duplicate_activation,
        t05_two_codes_accumulate,
        t06_rollback_no_gain,
        t07_forward_jump_deducts,
        t12_three_rollbacks_freeze_then_recover,
        t08_import_check,
        t09_bad_format,
        t10_expired_valid_days,
        t11_wrong_key_id,
        t13_hidden_store,
    ]
    failed = 0
    for test in tests:
        try:
            test()
        except Exception:
            failed += 1
            print("FAIL: %s" % test.__name__)
            traceback.print_exc()
    print("-" * 50)
    if failed:
        print("结果：%d/%d 失败" % (failed, len(tests)))
        return 1
    print("结果：全部 %d 项通过" % len(tests))
    return 0


if __name__ == "__main__":
    sys.exit(main())
