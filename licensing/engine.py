# -*- coding: utf-8 -*-
"""授权引擎：机器码、验签、额度结算、防回退、去重、续费。

对外只暴露少量方法，便于移植：
    engine = LicenseEngine(HiddenOsStore("YourApp"))
    engine.machine_code()          # 本机机器码
    engine.status()                # {"state", "usable", "remaining_seconds", ...}
    engine.is_expired()            # True/False，其他工程只需要它来判定权限
    engine.activate(code)          # 激活 / 续费，返回新的 status

结算口径（与需求文档一致）：
    * 只存“剩余额度”秒数，不存到期日期；额度只减不增。
    * 维护时间水位 high_water（历史最大墙钟），任何结算取 max(墙钟, 水位)。
    * 回拨：墙钟明显小于水位 -> 不退还额度，异常计数 +1。
    * 快进：两次结算墙钟跳进过大 -> 按实际差值扣除，异常计数 +1。
    * 运行中用单调时钟兜住“运行中回拨”；跨进程用墙钟差。
    * 异常累计到阈值 -> 冻结；输入新激活码可清空异常并恢复（续费激活）。
"""

import time
from datetime import date, datetime, timedelta

from ._keys import KEY_ID, PUBLIC_KEY_HEX
from .errors import LicenseError
from .machine import machine_code, format_machine, machine_digest_bytes
from .payload import EPOCH, PAYLOAD_SIZE, pack_payload, split_code, unpack_payload
from .signing import verify_signature

FREEZE_THRESHOLD = 3          # 异常累计次数达到即冻结
ROLLBACK_TOLERANCE = 3600     # 墙钟比水位早超过 1 小时判为回拨
FORWARD_JUMP = 30 * 86400     # 单次跨进程墙钟跳进超过 30 天判为可疑
MAX_USED_CODES = 200          # 本地保留的已用激活码编号条数
EXPIRING_SECONDS = 7 * 86400  # 剩余不足 7 天视为临期


def humanize(seconds: float) -> str:
    """把剩余秒数转成“X 天 Y 小时”这类中文文案。"""
    total = int(max(0, seconds))
    days, rem = divmod(total, 86400)
    hours, rem = divmod(rem, 3600)
    minutes = rem // 60
    if days:
        return "%d 天 %d 小时" % (days, hours)
    if hours:
        return "%d 小时 %d 分" % (hours, minutes)
    return "%d 分" % minutes


def _fresh_state(machine: str | None = None) -> dict:
    return {
        "v": 1,
        "remaining": 0.0,
        "high_water": 0.0,
        "last_wall": 0.0,
        "anomaly": 0,
        "frozen": False,
        "used": [],
        "seq": 0,
        "machine": machine or machine_code(),
    }


class LicenseEngine:
    def __init__(self, storage, public_key_hex: str | None = None,
                 key_id: int = KEY_ID, now_fn=None, monotonic_fn=None):
        self.storage = storage
        self.public_key_hex = public_key_hex or PUBLIC_KEY_HEX
        self.key_id = key_id
        self._now_fn = now_fn or time.time
        self._mono_fn = monotonic_fn or time.monotonic
        self._last_mono = None

    # ---------- 状态读写 ----------
    def _normalize(self, state) -> dict:
        base = _fresh_state()
        if not isinstance(state, dict):
            return base
        out = dict(base)
        for key in base:
            if key in state:
                out[key] = state[key]
        try:
            out["remaining"] = max(0.0, float(out["remaining"]))
        except (TypeError, ValueError):
            out["remaining"] = 0.0
        for key in ("high_water", "last_wall"):
            try:
                out[key] = max(0.0, float(out[key]))
            except (TypeError, ValueError):
                out[key] = 0.0
        try:
            out["anomaly"] = max(0, int(out["anomaly"]))
        except (TypeError, ValueError):
            out["anomaly"] = 0
        try:
            out["seq"] = max(0, int(out["seq"]))
        except (TypeError, ValueError):
            out["seq"] = 0
        out["frozen"] = bool(out["frozen"])
        used = out.get("used")
        out["used"] = [str(x) for x in used][-MAX_USED_CODES:] if isinstance(used, list) else []
        out["machine"] = str(out.get("machine") or machine_code())
        return out

    def _load(self) -> dict:
        try:
            state = self.storage.load()
        except Exception:
            state = None
        state = self._normalize(state)
        current = machine_code()
        if state["machine"] and state["machine"] != current:
            # 换机：旧状态与旧激活码一起失效，按新机器重建
            state = _fresh_state(current)
        else:
            state["machine"] = current
        return state

    def _save(self, state: dict) -> None:
        try:
            self.storage.save(state)
        except Exception as exc:
            raise LicenseError("E009", "无法写入授权信息：%s" % exc)

    # ---------- 机器码 ----------
    def machine_code(self) -> str:
        return format_machine(machine_code())

    # ---------- 验签 / 解析 ----------
    def verify_code(self, code: str) -> dict:
        payload, signature = split_code(code)
        fields = unpack_payload(payload)
        if fields["ver"] != 1 or fields["key_id"] != self.key_id:
            raise LicenseError("E008")
        if not verify_signature(self.public_key_hex, payload, signature):
            raise LicenseError("E002")
        if fields["machine_digest"] != machine_digest_bytes():
            raise LicenseError("E003")
        if fields["valid_days"] > 0:
            issue_date = EPOCH + timedelta(days=fields["issue_day"])
            today = datetime.fromtimestamp(self._now_fn()).date()
            if (today - issue_date).days > fields["valid_days"]:
                raise LicenseError("E005")
        fields["code_id_hex"] = fields["code_id"].hex().upper()
        fields["duration_seconds"] = int(fields["duration_days"]) * 86400
        return fields

    # ---------- 结算 ----------
    def settle(self) -> dict:
        state = self._load()
        wall = float(self._now_fn())
        mono = float(self._mono_fn())
        consumed_mono = 0.0 if self._last_mono is None else max(0.0, mono - self._last_mono)
        self._last_mono = mono

        high = float(state["high_water"])
        if high <= 0:
            # 首次启用：把当前墙钟记为水位，本轮不扣
            state["high_water"] = wall
            state["last_wall"] = wall
            self._save(state)
            return state

        activated = bool(state["used"]) or state["remaining"] > 0
        wall_gap = max(0.0, wall - high)

        if activated:
            if wall < high - ROLLBACK_TOLERANCE:
                state["anomaly"] += 1                      # 时间被回拨
            if wall_gap > FORWARD_JUMP:
                state["anomaly"] += 1                      # 时间被大幅调快

            consumed = max(wall_gap, consumed_mono)
            if consumed > 0:
                state["remaining"] = max(0.0, state["remaining"] - consumed)

        state["high_water"] = max(high, wall)
        state["last_wall"] = wall
        if state["anomaly"] >= FREEZE_THRESHOLD:
            state["frozen"] = True
        state["seq"] += 1
        self._save(state)
        return state

    # ---------- 激活 / 续费 ----------
    def activate(self, code: str) -> dict:
        fields = self.verify_code(code)      # 先验签，非法码不产生任何副作用
        state = self.settle()
        code_id = fields["code_id_hex"]
        if code_id in state["used"]:
            raise LicenseError("E004")
        state["remaining"] = state["remaining"] + fields["duration_seconds"]
        state["used"] = (state["used"] + [code_id])[-MAX_USED_CODES:]
        state["frozen"] = False              # 新码可恢复被冻结 / 已过期
        state["anomaly"] = 0
        state["seq"] += 1
        state["machine"] = machine_code()
        self._save(state)
        return self.describe(state)

    # ---------- 状态描述 ----------
    def describe(self, state: dict | None = None) -> dict:
        state = state if state is not None else self.settle()
        remaining = float(state["remaining"])
        used = state["used"]
        if state["frozen"]:
            phase = "frozen"
        elif remaining <= 0:
            phase = "expired" if used else "unlicensed"
        elif remaining <= EXPIRING_SECONDS:
            phase = "expiring"
        else:
            phase = "valid"
        usable = phase in ("valid", "expiring")
        return {
            "machine": format_machine(machine_code()),
            "state": phase,
            "remaining_seconds": int(round(remaining)) if remaining > 0 else 0,
            "remaining_text": humanize(remaining),
            "usable": usable,
            "expired": not usable,
            "frozen": bool(state["frozen"]),
            "anomaly": int(state["anomaly"]),
            "activated": bool(used),
        }

    def status(self) -> dict:
        return self.describe(self.settle())

    def is_expired(self) -> bool:
        """其他工程最常用的一个判断：过期 / 冻结 / 未激活都算不可用。"""
        return not self.status()["usable"]
