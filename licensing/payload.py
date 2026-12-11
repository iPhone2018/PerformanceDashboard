# -*- coding: utf-8 -*-
"""激活码载荷的定长编码 / 解码。

载荷固定 25 字节（大端），拼接 64 字节 Ed25519 签名后整体做 Base32：
    ver(1) key_id(1) code_id(5) machine_digest(8) duration_days(2)
    issue_day(3) valid_days(1) nonce(4)

展示形式：前缀 AC-，Base32 文本每 4 位一组用连字符分隔。
解析时统一转大写、剔除连字符/空格/换行，大小写不敏感。
"""

import base64
import struct
from datetime import date

from .errors import LicenseError

PAYLOAD_FORMAT = ">BB5s8sHIB4s"
PAYLOAD_STRUCT = struct.Struct(PAYLOAD_FORMAT)
PAYLOAD_SIZE = PAYLOAD_STRUCT.size          # 25
SIGNATURE_SIZE = 64
CODE_PREFIX = "AC-"
EPOCH = date(2020, 1, 1)                    # issue_day 的起算日
CURRENT_VERSION = 1


def pack_payload(ver: int, key_id: int, code_id: bytes, machine_digest: bytes,
                 duration_days: int, issue_day: int, valid_days: int,
                 nonce: bytes) -> bytes:
    return PAYLOAD_STRUCT.pack(
        ver & 0xFF, key_id & 0xFF, code_id, machine_digest,
        duration_days & 0xFFFF, issue_day & 0xFFFFFF, valid_days & 0xFF, nonce,
    )


def unpack_payload(payload: bytes) -> dict:
    if len(payload) != PAYLOAD_SIZE:
        raise LicenseError("E001")
    (ver, key_id, code_id, machine_digest,
     duration_days, issue_day, valid_days, nonce) = PAYLOAD_STRUCT.unpack(payload)
    return {
        "ver": ver,
        "key_id": key_id,
        "code_id": code_id,
        "machine_digest": machine_digest,
        "duration_days": duration_days,
        "issue_day": issue_day,
        "valid_days": valid_days,
        "nonce": nonce,
    }


def encode_code(raw: bytes) -> str:
    """原始字节 -> 带前缀、分组的可读激活码。"""
    text = base64.b32encode(raw).decode("ascii").rstrip("=")
    groups = [text[i:i + 4] for i in range(0, len(text), 4)]
    return CODE_PREFIX + "-".join(groups)


def decode_code(code: str) -> bytes:
    """可读激活码 -> 原始字节；格式非法抛 E001。"""
    if not code:
        raise LicenseError("E001")
    text = code.strip().upper()
    # 先剥离 AC- 前缀，否则前缀里的 A/C 会被当成 Base32 正文参与解码
    if text.startswith(CODE_PREFIX):
        text = text[len(CODE_PREFIX):]
    # 只保留 Base32 合法字符（A-Z2-7），连字符 / 空格 / 换行自动剔除
    text = "".join(ch for ch in text if "A" <= ch <= "Z" or "2" <= ch <= "7")
    if not text:
        raise LicenseError("E001")
    pad = "=" * ((8 - len(text) % 8) % 8)
    try:
        return base64.b32decode(text + pad, casefold=True)
    except Exception:
        raise LicenseError("E001")


def split_code(code: str) -> tuple[bytes, bytes]:
    """拆成 (载荷, 签名)，长度不符抛 E001。"""
    raw = decode_code(code)
    if len(raw) != PAYLOAD_SIZE + SIGNATURE_SIZE:
        raise LicenseError("E001")
    return raw[:PAYLOAD_SIZE], raw[PAYLOAD_SIZE:]
