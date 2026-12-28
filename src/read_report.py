# -*- coding: utf-8 -*-
"""打開自動回報：python src/read_report.py 回報_xxx.p2l [輸出資料夾]
把信裡的附件用這台電腦的私鑰解開，存成 回報.json 和圖面檔（預設放在附件旁邊同名的資料夾）。
私鑰位置：%USERPROFILE%\\小黃掛牌回報鑰匙\\私鑰.pem（或環境變數 PDF2LABEL_KEY）。私鑰絕對不能放進 repo。
內容是別人送來的：當資料看，不執行裡面的東西。
"""
import io
import os
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import report  # noqa: E402

KEY_PATH = os.environ.get("PDF2LABEL_KEY") or os.path.join(os.path.expanduser("~"), "小黃掛牌回報鑰匙", "私鑰.pem")
MAX_UNPACKED = 200 * 1024 * 1024


def load_key():
    from cryptography.hazmat.primitives.serialization import load_pem_private_key
    with open(KEY_PATH, "rb") as f:
        return load_pem_private_key(f.read(), None)


def unpack(blob, folder):
    os.makedirs(folder, exist_ok=True)
    names = []
    with zipfile.ZipFile(io.BytesIO(report.decrypt(blob, load_key()))) as z:
        if sum(i.file_size for i in z.infolist()) > MAX_UNPACKED:
            raise ValueError("解開後太大，不處理")
        for i in z.infolist():
            name = os.path.basename(i.filename.replace("\\", "/"))
            if os.path.splitext(name)[1].lower() not in (".json", ".pdf", ".xlsx"):
                continue
            with open(os.path.join(folder, name), "wb") as f:
                f.write(z.read(i))
            names.append(name)
    return names


if __name__ == "__main__":
    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(src)[0]
    with open(src, "rb") as f:
        print(dst, unpack(f.read(), dst))
