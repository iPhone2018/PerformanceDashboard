# -*- coding: utf-8 -*-
"""内嵌到客户端的公钥（只能验签，不能签发）。

生产环境请用 tools/make_keys.py 重新生成一套密钥，并把新的公钥替换到这里。
私钥不要提交到代码仓库，只放在内部生成器的机器上。
"""

KEY_ID = 1

PUBLIC_KEY_HEX = (
    "038C79633C9E56AA6A239EEE4584A0CB9CB9D7B185D1C7E93AB538529BE27DCC"
)
