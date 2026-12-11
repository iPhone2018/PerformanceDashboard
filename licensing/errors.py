# -*- coding: utf-8 -*-
"""授权错误码与异常。错误码与需求文档第 11 节保持一致。"""

MESSAGES = {
    "E001": "激活码格式不正确，请检查是否完整复制",
    "E002": "激活码无效，请向提供方确认",
    "E003": "激活码与本机不匹配，请提供本机机器码重新获取",
    "E004": "该激活码已在本机使用，不会重复累加时长",
    "E005": "激活码已超过使用期限，请重新获取",
    "E006": "授权信息已损坏，请重新激活",
    "E007": "检测到系统时间异常，授权已暂停，请输入新激活码恢复",
    "E008": "激活码版本过新，请升级客户端",
    "E009": "无法写入授权信息，请检查目录权限或以管理员身份运行",
}


class LicenseError(Exception):
    """授权校验失败。code 为 E001~E009，message 为可直接展示给用户的中文。"""

    def __init__(self, code: str, message: str | None = None):
        self.code = code
        self.message = message or MESSAGES.get(code, "授权校验失败")
        super().__init__(self.message)
