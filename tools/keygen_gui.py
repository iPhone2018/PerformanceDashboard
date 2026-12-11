# -*- coding: utf-8 -*-
"""内部激活码生成器（GUI）—— 仅授权方内网使用。

本工具持有 Ed25519 私钥、能“签发”，绝不能分发给客户，也绝不能打包进看板客户端。
私钥来源优先级（见 licensing.builder.load_private_key）：
    1) 环境变量 LICENSE_PRIVATE_KEY_HEX
    2) 与本程序同目录的 keys/private_key.hex（打包成 exe 时放在 exe 旁边）
    3) 当前工作目录的 keys/private_key.hex

用法：
    python tools/keygen_gui.py
"""
from __future__ import annotations

import os
import sys
from datetime import datetime

# 允许从仓库根或 tools/ 目录直接运行
_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

try:
    import tkinter as tk
    from tkinter import messagebox, ttk
except Exception as exc:  # pragma: no cover - 无图形环境时给出明确提示
    raise SystemExit("当前环境没有可用的 tkinter，无法启动图形界面：%s" % exc)

from licensing import builder, machine as machine_mod
from licensing.errors import LicenseError


def _app_dir() -> str:
    """exe 旁目录 / 源码根目录，用于找私钥与写台账。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return _ROOT


def _ledger_path() -> str:
    # 台账直接落在程序所在目录（exe 旁 / 源码根），不再放 keys 子目录
    return os.path.join(_app_dir(), "issuance_ledger.xlsx")


class KeygenApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        root.title("激活码生成器（内部）")
        root.geometry("720x560")
        root.minsize(640, 500)

        self.private_key_hex = None
        self._load_key()

        pad = {"padx": 8, "pady": 6}
        frm = ttk.Frame(root)
        frm.pack(fill="both", expand=True, **pad)

        row = 0
        ttk.Label(frm, text="目标机器码").grid(row=row, column=0, sticky="w")
        self.machine_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.machine_var, width=40).grid(
            row=row, column=1, columnspan=3, sticky="we", padx=6)
        ttk.Button(frm, text="填入本机", command=self.fill_local_machine).grid(
            row=row, column=4, sticky="we")
        row += 1

        ttk.Label(frm, text="授权天数").grid(row=row, column=0, sticky="w")
        self.days_var = tk.StringVar(value="365")
        ttk.Spinbox(frm, from_=1, to=3650, textvariable=self.days_var, width=10).grid(
            row=row, column=1, sticky="w", padx=6)
        ttk.Label(frm, text="有效天数(0=不限)").grid(row=row, column=2, sticky="e")
        self.valid_var = tk.StringVar(value="30")
        ttk.Spinbox(frm, from_=0, to=255, textvariable=self.valid_var, width=10).grid(
            row=row, column=3, sticky="w", padx=6)
        row += 1

        btns = ttk.Frame(frm)
        btns.grid(row=row, column=0, columnspan=5, sticky="we", pady=(8, 4))
        ttk.Button(btns, text="生成激活码", command=self.generate).pack(side="left")
        ttk.Button(btns, text="复制激活码", command=self.copy_code).pack(side="left", padx=8)
        ttk.Button(btns, text="清空", command=self.clear).pack(side="left")
        row += 1

        ttk.Label(frm, text="激活码（发给客户）").grid(row=row, column=0, columnspan=5, sticky="w")
        row += 1
        self.code_text = tk.Text(frm, height=7, wrap="char", font=("Menlo", 11))
        self.code_text.grid(row=row, column=0, columnspan=5, sticky="nsew", padx=6)
        row += 1

        frm.rowconfigure(row - 1, weight=1)
        frm.columnconfigure(1, weight=1)
        frm.columnconfigure(3, weight=1)

        self.status_var = tk.StringVar()
        ttk.Label(frm, textvariable=self.status_var, foreground="#555").grid(
            row=row, column=0, columnspan=5, sticky="w", pady=(8, 0))

        if self.private_key_hex:
            self.status_var.set("私钥已就绪（KEY_ID=%s），可签发。" % builder.KEY_ID)
        else:
            self.status_var.set("⚠ 未找到私钥：请设置 LICENSE_PRIVATE_KEY_HEX，"
                                "或把 keys/private_key.hex 放到程序旁边。")

    # ---------- 内部 ----------
    def _load_key(self) -> None:
        try:
            self.private_key_hex = builder.load_private_key()
        except Exception:
            self.private_key_hex = None

    def fill_local_machine(self) -> None:
        self.machine_var.set(machine_mod.format_machine(machine_mod.machine_code()))

    def generate(self) -> None:
        if not self.private_key_hex:
            messagebox.showerror("缺少私钥", "未找到私钥，无法签发激活码。")
            return
        machine_text = self.machine_var.get().strip()
        try:
            days = int(self.days_var.get())
            valid_days = int(self.valid_var.get() or 0)
        except ValueError:
            messagebox.showerror("参数错误", "授权天数 / 有效天数必须是整数。")
            return
        try:
            result = builder.generate_code(
                machine_text, days, valid_days=valid_days,
                private_key_hex=self.private_key_hex,
            )
        except LicenseError as exc:
            messagebox.showerror("签发失败", exc.message)
            return
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("签发失败", str(exc))
            return

        code = result["code"]
        self.code_text.delete("1.0", "end")
        self.code_text.insert("1.0", code)
        self._append_ledger(machine_text, days, valid_days, result["code_id"], code)
        self.status_var.set("已生成：code_id=%s，授权 %d 天，已写入台账。" % (result["code_id"], days))

    def copy_code(self) -> None:
        code = self.code_text.get("1.0", "end").strip()
        if not code:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(code)
        self.status_var.set("激活码已复制到剪贴板。")

    def clear(self) -> None:
        self.code_text.delete("1.0", "end")
        self.status_var.set("已清空。")

    def _append_ledger(self, machine_text, days, valid_days, code_id, code) -> None:
        path = _ledger_path()
        try:
            try:
                from openpyxl import Workbook, load_workbook
            except Exception as exc:  # noqa: BLE001
                raise OSError("缺少 openpyxl，无法写 Excel 台账：%s" % exc)
            os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
            if os.path.exists(path):
                wb = load_workbook(path)
                ws = wb.active
            else:
                wb = Workbook()
                ws = wb.active
                ws.title = "发放台账"
                ws.append(["签发时间", "机器码", "授权天数", "有效天数", "code_id", "激活码"])
            ws.append([
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                machine_text, days, valid_days, code_id, code,
            ])
            wb.save(path)
        except Exception as exc:  # noqa: BLE001
            messagebox.showwarning("台账写入失败", "激活码已生成，但台账写入失败：%s" % exc)


def main() -> None:
    root = tk.Tk()
    KeygenApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
