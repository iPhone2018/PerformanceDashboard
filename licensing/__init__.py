# -*- coding: utf-8 -*-
"""离线授权引擎（可移植）。

典型用法（其他工程只需要“是否过期”来判断权限）：

    from licensing import LicenseEngine, HiddenOsStore

    engine = LicenseEngine(HiddenOsStore("YourApp"))
    if engine.is_expired():
        # 过期：关闭功能 / 数据置空 / 提示激活
        ...
    else:
        # 未过期：正常功能
        ...

看板类 Web 工程可参考本项目的 app.py / static/license.js：
    * 后端用 LicenseEngine 验签、结算、去重、续费；
    * 前端页面用 localStorage 镜像展示状态并提供激活入口；
    * 真正防作弊的状态放在 HiddenOsStore（用户看不到的注册表 / 隐藏目录）。
"""

from ._keys import KEY_ID, PUBLIC_KEY_HEX
from .builder import generate_code, load_private_key
from .engine import LicenseEngine, humanize
from .errors import MESSAGES, LicenseError
from .machine import format_machine, machine_code, machine_digest_bytes
from .payload import CODE_PREFIX, PAYLOAD_SIZE, SIGNATURE_SIZE
from .store import HiddenOsStore, JsonFileStore, MemoryStore, Storage

__all__ = [
    "LicenseEngine", "LicenseError", "MESSAGES", "humanize",
    "generate_code", "load_private_key",
    "machine_code", "machine_digest_bytes", "format_machine",
    "HiddenOsStore", "JsonFileStore", "MemoryStore", "Storage",
    "PUBLIC_KEY_HEX", "KEY_ID",
    "CODE_PREFIX", "PAYLOAD_SIZE", "SIGNATURE_SIZE",
]
