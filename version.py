# -*- coding: utf-8 -*-
"""程式版本號（視窗標題、開啟時的新版本檢查都讀這裡）。

發新版時：改 APP_VERSION → 打包 → 發 GitHub Release → 更新版本公告（秘密 Gist）。
"""
APP_VERSION = (2026, 12, 17, 2)
VERSION_TEXT = ".".join(str(v) for v in APP_VERSION)

# 版本公告：秘密 Gist 裡的一個小 JSON（version / date / notes / url / min_version），不用登入就讀得到；
# 只放版本號跟一句說明。下載頁在私人 repo，要被邀請的人才下載得到。
# min_version（可不寫）：比它舊的版本停用，開啟後只能更新或關閉程式；讀不到公告（沒網路）照常使用。
UPDATE_INFO_URL = (
    "https://gist.githubusercontent.com/yang91889/3ac8e3377dd0aa70f9b48a46c5e7dd38/raw/"
    "pdf2label-version.json"
)
RELEASES_URL = "https://github.com/LPsT-CAD/pdf2label/releases/latest"
UPDATE_CHECK_INTERVAL_MS = 4 * 60 * 60 * 1000


def parse_version(text):
    """「2026.12.17.1」→ (2026, 12, 17, 1)；看不懂回傳 None。"""
    try:
        return tuple(int(part) for part in str(text).strip().lstrip("v").split("."))
    except ValueError:
        return None
