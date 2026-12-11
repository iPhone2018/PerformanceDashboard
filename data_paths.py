# -*- coding: utf-8 -*-
"""数据目录的唯一权威定义。

看板（app.py）和采集（timer_get_data.py）都从这里取，**不各写一份**。
"采集写到一个地方、看板读另一个地方"是最难查的一类问题 —— 两边都不报错，
页面就是空的，日志里采集还全是"已保存"。只留一处定义，这类问题就不可能发生。

数据统一放在「程序所在目录」下的 data/，目录不存在会自动创建：

    取值优先级：
        1. 环境变量 DASHBOARD_DATA_DIR（要换位置就设它，两个进程都要设成同一个）
        2. 程序所在目录下的 data/
           - 打包成 exe（PyInstaller onefile）后，用 sys.executable 所在目录，
             也就是 exe 旁边。打包后 __file__ 指向临时解包目录 _MEIxxxxxx，
             不能用它推路径。
           - 源码运行时用本文件所在目录。
           macOS / Windows 10 都适用。

兼容 Python 3.8+，只用标准库 —— 采集端没装 flask/pandas 时也要能导入。
"""

import os
import sys

ENV_VAR = "DASHBOARD_DATA_DIR"

DATA_DIRNAME = "data"


def program_dir() -> str:
    """程序所在目录 —— 数据就落在这里的子目录 data/ 下。

    macOS / Windows 通用：
        - 打包后 sys.frozen 为真，sys.executable 是真正的可执行文件路径，
          取其所在目录（PyInstaller onefile 的 _MEIPASS 是临时解包目录，不能用）；
        - 源码运行时取本文件所在目录。
    """
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def data_root() -> str:
    """当前进程该用哪个数据目录；不存在则自动创建。"""
    override = os.environ.get(ENV_VAR)
    if override:
        root = override
    else:
        root = os.path.join(program_dir(), DATA_DIRNAME)
    os.makedirs(root, exist_ok=True)
    return root


def describe() -> str:
    """一句话说明这个路径是怎么定下来的，启动时打出来备查。"""
    if os.environ.get(ENV_VAR):
        return f"{data_root()}（来自环境变量 {ENV_VAR}）"
    if getattr(sys, "frozen", False):
        return f"{data_root()}（程序所在目录，即 exe 旁边）"
    return f"{data_root()}（本文件所在目录）"


def subdirs() -> tuple:
    """(日报目录, 时报目录, 日志目录)；不存在则自动创建。"""
    root = data_root()
    dirs = (os.path.join(root, "daily"),
            os.path.join(root, "hourly"),
            os.path.join(root, "logs"))
    for path in dirs:
        os.makedirs(path, exist_ok=True)
    return dirs
