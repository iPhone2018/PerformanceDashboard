# -*- coding: utf-8 -*-
"""授权状态的存储后端。

默认线上用 `HiddenOsStore`：
    * Windows：写进注册表 HKCU\\Software\\<app>（普通用户看不到“文件”）；
    * macOS：写进 ~/Library/Application Support/<app>/.license/v1.state（隐藏文件）；
    * Linux：写进 ~/.local/share/<app>/.license/v1.state。

之所以不用“明文授权文件”放桌面上，是为了让用户既不顺手看到、也不容易随手删掉；
同时把“已用激活码 / 时间水位”放在这里，清浏览器 localStorage 也无法重置。

可移植：`Storage` 接口只有 load/save 两个方法，其他工程可接数据库、Redis 等。
"""

import json
import os
import tempfile


class Storage:
    """存储接口。"""

    def load(self) -> dict | None:  # pragma: no cover - 接口定义
        raise NotImplementedError

    def save(self, state: dict) -> None:  # pragma: no cover - 接口定义
        raise NotImplementedError


class MemoryStore(Storage):
    """内存存储，测试用。"""

    def __init__(self, initial: dict | None = None):
        self.state = initial

    def load(self):
        return self.state

    def save(self, state):
        self.state = json.loads(json.dumps(state))


class JsonFileStore(Storage):
    """单文件 JSON 存储（原子写），便于移植到桌面程序或测试。"""

    def __init__(self, path: str):
        self.path = path

    def load(self):
        try:
            with open(self.path, "r", encoding="utf-8") as fh:
                return json.load(fh)
        except (OSError, ValueError):
            return None

    def save(self, state):
        directory = os.path.dirname(os.path.abspath(self.path))
        os.makedirs(directory, exist_ok=True)
        fd, tmp = tempfile.mkstemp(dir=directory, prefix=".lic-", suffix=".tmp")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(state, fh, ensure_ascii=False)
                fh.flush()
                os.fsync(fh.fileno())
            try:
                os.chmod(tmp, 0o600)
            except OSError:
                pass
            os.replace(tmp, self.path)
        finally:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass


class HiddenOsStore(Storage):
    """把状态藏在用户看不到的地方：Windows 注册表 / mac、linux 隐藏文件。"""

    REG_VALUE = "state"

    def __init__(self, app_name: str = "PerformanceDashboard"):
        self.app_name = app_name
        self._file_path = None
        if os.name != "nt":
            self._file_path = self._default_file_path()

    # ---- 路径 ----
    def _default_file_path(self) -> str:
        import sys

        if sys.platform == "darwin":
            base = os.path.expanduser("~/Library/Application Support")
        else:
            base = os.environ.get("XDG_DATA_HOME") or os.path.expanduser("~/.local/share")
        return os.path.join(base, self.app_name, ".license", "v1.state")

    # ---- Windows 注册表 ----
    def _reg_key(self):
        import winreg

        return winreg.HKEY_CURRENT_USER, r"Software\%s\License" % self.app_name

    def _load_registry(self):
        import winreg

        root, sub = self._reg_key()
        try:
            with winreg.OpenKey(root, sub, 0, winreg.KEY_READ) as key:
                value, _ = winreg.QueryValueEx(key, self.REG_VALUE)
                return json.loads(value) if value else None
        except (OSError, ValueError):
            return None

    def _save_registry(self, state):
        import winreg

        root, sub = self._reg_key()
        with winreg.CreateKeyEx(root, sub, 0, winreg.KEY_WRITE) as key:
            winreg.SetValueEx(
                key, self.REG_VALUE, 0, winreg.REG_SZ,
                json.dumps(state, ensure_ascii=False),
            )

    # ---- 对外 ----
    def load(self):
        if os.name == "nt":
            return self._load_registry()
        return JsonFileStore(self._file_path).load()

    def save(self, state):
        if os.name == "nt":
            self._save_registry(state)
        else:
            JsonFileStore(self._file_path).save(state)
