# -*- coding: utf-8 -*-
"""激活码生成（内部工具用）。持有私钥，用 Ed25519 对载荷签名。"""

import os
import sys
from datetime import date

from ._keys import KEY_ID
from .errors import LicenseError
from .machine import normalize_machine_code
from .payload import (
    CURRENT_VERSION,
    EPOCH,
    PAYLOAD_SIZE,
    encode_code,
    pack_payload,
)
from .signing import sign_payload

PRIVATE_KEY_ENV = "LICENSE_PRIVATE_KEY_HEX"


def load_private_key(path: str | None = None) -> str:
    """按优先级取私钥：环境变量 -> 指定文件 -> 常见路径。

    生产环境建议把私钥放在内部生成器机器上，通过环境变量或加密文件注入，
    不要提交到代码仓库。
    """
    env = os.environ.get(PRIVATE_KEY_ENV)
    if env and env.strip():
        return env.strip()
    here = os.path.dirname(os.path.abspath(__file__))
    # 依次尝试：显式路径 -> 打包后 exe 旁 keys/ -> 源码仓库根 keys/ -> 当前工作目录 keys/
    candidates = [path]
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        candidates.append(os.path.join(exe_dir, "keys", "private_key.hex"))
    candidates.extend([
        os.path.join(here, "..", "keys", "private_key.hex"),
        os.path.join(os.getcwd(), "keys", "private_key.hex"),
    ])
    for candidate in candidates:
        if candidate and os.path.isfile(candidate):
            with open(candidate, "r", encoding="utf-8") as fh:
                text = fh.read().strip()
            if text:
                return text
    raise RuntimeError(
        "找不到私钥：请设置环境变量 %s，或把私钥放到 keys/private_key.hex" % PRIVATE_KEY_ENV
    )


def generate_code(machine_text: str, duration_days: int, valid_days: int = 30,
                  private_key_hex: str | None = None, key_id: int = KEY_ID,
                  issue_date: date | None = None, nonce: bytes | None = None,
                  code_id: bytes | None = None) -> dict:
    """给指定机器码签发一个激活码。

    返回 {"code": "AC-...", "code_id": "ABCDE12345"}，便于写台账。
    """
    try:
        duration_days = int(duration_days)
    except (TypeError, ValueError):
        raise LicenseError("E001", "授权天数必须是正整数")
    if not 1 <= duration_days <= 3650:
        raise LicenseError("E001", "授权天数需在 1~3650 之间")
    try:
        valid_days = int(valid_days)
    except (TypeError, ValueError):
        valid_days = 0
    if valid_days < 0:
        valid_days = 0
    if valid_days > 255:
        valid_days = 255

    try:
        machine_digest = normalize_machine_code(machine_text)
    except ValueError as exc:
        raise LicenseError("E001", str(exc))

    issue_date = issue_date or date.today()
    issue_day = (issue_date - EPOCH).days
    if not 0 <= issue_day <= 0xFFFFFF:
        raise LicenseError("E001", "签发日期超出可编码范围")

    code_id = code_id or os.urandom(5)
    nonce = nonce or os.urandom(4)
    payload = pack_payload(
        CURRENT_VERSION, key_id, code_id, machine_digest,
        duration_days, issue_day, valid_days, nonce,
    )
    signature = sign_payload(private_key_hex or load_private_key(), payload)
    raw = payload + signature
    assert len(raw) == PAYLOAD_SIZE + 64
    return {"code": encode_code(raw), "code_id": code_id.hex().upper()}
