# -*- coding: utf-8 -*-
"""机器码：把稳定硬件标识归一成 16 位十六进制（即 8 字节摘要）。

设计要点：
    * 只采集高稳定性的因子（Windows 的 MachineGuid / macOS 的 IOPlatformUUID），
      避免换硬盘、加网卡就把合法客户误判成换机。
    * 对原始标识做 SHA-256 取前 8 字节，得到固定长度的摘要；对外展示就是它的
      大写十六进制（16 位），用户复制回传即可。
    * 激活码里存的 machine_digest 与这里算出的 8 字节逐字节相等，客户端比对即可。

可移植：本模块只依赖标准库，可直接复制到其他 Python 工程使用。
"""

import hashlib
import os
import platform
import subprocess
import uuid


def _windows_raw() -> str | None:
    # 1) 注册表 MachineGuid（系统安装时生成，最稳定）
    try:
        import winreg  # 仅 Windows 可用

        paths = (
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Cryptography"),
        )
        flags = winreg.KEY_READ
        flags |= getattr(winreg, "KEY_WOW64_64KEY", 0)
        for root, sub in paths:
            try:
                with winreg.OpenKey(root, sub, 0, flags) as key:
                    value, _ = winreg.QueryValueEx(key, "MachineGuid")
                    if value:
                        return "guid:" + str(value)
            except OSError:
                continue
    except Exception:
        pass

    # 2) C 盘卷序列号（MachineGuid 读不到时兜底）
    try:
        import ctypes

        serial = ctypes.c_ulong(0)
        ctypes.windll.kernel32.GetVolumeInformationW(
            "C:\\", None, 0, ctypes.byref(serial), None, None, None, 0
        )
        if serial.value:
            return "vol:%08X" % serial.value
    except Exception:
        pass
    return None


def _mac_raw() -> str | None:
    # IOPlatformUUID 是 Mac 的整机唯一标识，重装系统也基本不变
    try:
        out = subprocess.check_output(
            ["ioreg", "-rd1", "-c", "IOPlatformExpertDevice"],
            text=True, timeout=5,
        )
        for line in out.splitlines():
            if "IOPlatformUUID" in line:
                # 形如  "IOPlatformUUID" = "XXXXXXXX-XXXX-..."
                parts = line.split('"')
                if len(parts) >= 4:
                    return "uuid:" + parts[-2]
    except Exception:
        pass
    return None


def _raw_id() -> str:
    if os.name == "nt":
        raw = _windows_raw()
    elif platform.system() == "Darwin":
        raw = _mac_raw()
    else:
        raw = None
    if not raw:
        # 最后的兜底：网卡 MAC + 主机名。稳定性差一些，但不至于算不出。
        raw = "node:%s|%s" % (uuid.getnode(), platform.node())
    return raw


def machine_digest_bytes() -> bytes:
    """8 字节机器码摘要，参与激活码载荷。"""
    return hashlib.sha256(_raw_id().encode("utf-8")).digest()[:8]


def machine_code() -> str:
    """对外展示的机器码：16 位大写十六进制（无分隔）。"""
    return machine_digest_bytes().hex().upper()


def format_machine(code: str | None = None) -> str:
    """把 16 位机器码按 4 位一组分隔，便于用户抄写/核对。"""
    text = (code or machine_code()).upper()
    return "-".join(text[i:i + 4] for i in range(0, len(text), 4))


def normalize_machine_code(text: str) -> bytes:
    """把用户输入的机器码归一成 8 字节；非法输入抛 ValueError。"""
    hexs = "".join(ch for ch in (text or "").upper() if ch in "0123456789ABCDEF")
    if len(hexs) != 16:
        raise ValueError("机器码应为 16 位十六进制字符")
    return bytes.fromhex(hexs)
