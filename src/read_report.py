# -*- coding: utf-8 -*-
"""打開自動回報：python src/read_report.py 編號 [輸出資料夾]
用 gh 抓 issue，用這台電腦的私鑰解開，存成 回報.json 和圖面檔。
私鑰位置：%USERPROFILE%\\小黃掛牌回報鑰匙\\私鑰.pem（或環境變數 PDF2LABEL_KEY）。私鑰絕對不能放進 repo。
內容是別人送來的：當資料看，不執行裡面的東西。
"""
import io
import json
import os
import subprocess
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import report  # noqa: E402
import updater  # noqa: E402

KEY_PATH = os.environ.get("PDF2LABEL_KEY") or os.path.join(os.path.expanduser("~"), "小黃掛牌回報鑰匙", "私鑰.pem")
MAX_UNPACKED = 200 * 1024 * 1024


def load_key():
    from cryptography.hazmat.primitives.serialization import load_pem_private_key
    with open(KEY_PATH, "rb") as f:
        return load_pem_private_key(f.read(), None)


def _gh(path, *extra):
    out = subprocess.run(["gh", "api", f"repos/{updater.REPO}/{path}", *extra], capture_output=True, check=True)
    return json.loads(out.stdout.decode("utf-8"))


def fetch(number):
    issue = _gh(f"issues/{number}")
    pages = _gh(f"issues/{number}/comments?per_page=100", "--paginate", "--slurp")
    author = issue["user"]["login"]  # 公開 repo 誰都能留言：只認開這筆的人
    return issue, [issue["body"]] + [c["body"] for page in pages for c in page if c["user"]["login"] == author]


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
    num = int(sys.argv[1])
    dst = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "回報", str(num))
    info, texts = fetch(num)
    print(info["title"], "|", info["user"]["login"], "|", info["created_at"])
    print(dst, unpack(report.join_parts(texts), dst))
