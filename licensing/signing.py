# -*- coding: utf-8 -*-
"""Ed25519 签名 / 验签。

客户端只内置公钥（仅能验签），签发能力只在内部生成器里用私钥完成。
依赖 cryptography；可移植到其他 Python 工程时同样只需它。
"""

from cryptography.hazmat.primitives.asymmetric.ed25519 import (
    Ed25519PrivateKey,
    Ed25519PublicKey,
)


def sign_payload(private_key_hex: str, data: bytes) -> bytes:
    key = Ed25519PrivateKey.from_private_bytes(bytes.fromhex(private_key_hex.strip()))
    return key.sign(data)


def verify_signature(public_key_hex: str, data: bytes, signature: bytes) -> bool:
    try:
        key = Ed25519PublicKey.from_public_bytes(bytes.fromhex(public_key_hex.strip()))
        key.verify(signature, data)
        return True
    except Exception:
        return False
