# -*- coding: utf-8 -*-
"""自動回報：讀圖 / 產生標籤檔有問題時，把錯誤內容和圖面檔加密，在公開 repo 開一筆 issue。

- repo 是公開的，所以內容一律先加密（X25519 + ChaCha20-Poly1305）。程式裡只有公鑰，只能鎖不能開；
  開的私鑰只在維護者的電腦。標題和說明只寫版本、問題種類，不寫機台編號、檔名。
- issue 只能放文字，所以加密後轉成 base64，切成一段一段：第 1 段在 issue 內文，其他放留言。
- 用使用者自己的 GitHub 授權送（跟自動更新、PID 單線圖產生器同一個 GitHub App）。
還原：src/read_report.py。
"""
import base64
import hashlib
import io
import json
import math
import os
import re
import time
import zipfile

PUBLIC_KEY = "SEeZ5tTjQAiY13x9SjjVPmnn4DBhGXcvGWDsayBzAwI="
MAGIC = b"P2LR1"
PART_CHARS = 60000   # GitHub 一則上限 65536 字
MAX_PARTS = 20       # 太多則就改送有問題的那幾頁，再不行就不附圖面
MARK = "pdf2label-report"
PART_RE = re.compile(MARK + r" (\d+)/(\d+)\s*-->\s*```\s*([A-Za-z0-9+/=\s]+?)\s*```")

# 讀圖提醒裡，看起來是程式沒讀懂的才回報（圖上本來就沒寫、被遮住這些不用）
REPORT_WARNINGS = ("找不到來源，沒有採用", "OCR 也沒抓到資料", "沒找到單線圖資料", "找不到機台編號")
# 使用者自己能處理的錯誤不回報
USER_FIXABLE = ("正開著", "Excel 正忙", "正被別的程式", "開不了 Excel", "Permission denied", "No such file",
                "這個檔案沒有「資料輸入」分頁")


def problem_warnings(warnings):
    return [w for w in warnings if any(k in w for k in REPORT_WARNINGS)]


def needs_report(error):
    return not any(k in str(error) for k in USER_FIXABLE)


# ---- 加密 ----

def _derive(shared, eph_pub, pub):
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.kdf.hkdf import HKDF
    return HKDF(algorithm=hashes.SHA256(), length=32, salt=eph_pub + pub, info=MAGIC).derive(shared)


def encrypt(data, public_key=None):
    from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PrivateKey, X25519PublicKey
    from cryptography.hazmat.primitives.ciphers.aead import ChaCha20Poly1305
    pub = base64.b64decode(public_key or PUBLIC_KEY)
    eph = X25519PrivateKey.generate()
    eph_pub = eph.public_key().public_bytes_raw()
    nonce = os.urandom(12)
    key = _derive(eph.exchange(X25519PublicKey.from_public_bytes(pub)), eph_pub, pub)
    return MAGIC + eph_pub + nonce + ChaCha20Poly1305(key).encrypt(nonce, data, MAGIC)


def decrypt(blob, private_key):
    """private_key：X25519PrivateKey。內容被改過或不是給這把鑰匙的會丟例外。"""
    from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PublicKey
    from cryptography.hazmat.primitives.ciphers.aead import ChaCha20Poly1305
    if not blob.startswith(MAGIC):
        raise ValueError("不是回報的格式")
    n = len(MAGIC)
    eph_pub, nonce, body = blob[n:n + 32], blob[n + 32:n + 44], blob[n + 44:]
    pub = private_key.public_key().public_bytes_raw()
    key = _derive(private_key.exchange(X25519PublicKey.from_public_bytes(eph_pub)), eph_pub, pub)
    return ChaCha20Poly1305(key).decrypt(nonce, body, MAGIC)


# ---- 打包 ----

def _pack(info, files):
    """info + [(檔名, bytes)] → 加密後的 base64 文字。"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_LZMA) as z:
        z.writestr("回報.json", json.dumps(info, ensure_ascii=False, indent=1))
        for name, data in files:
            z.writestr(name, data)
    return base64.b64encode(encrypt(buf.getvalue())).decode("ascii")


def _only_pages(data, pages):
    import pypdfium2 as pdfium
    src, dst, out = pdfium.PdfDocument(data), pdfium.PdfDocument.new(), io.BytesIO()
    try:
        dst.import_pages(src, [p - 1 for p in pages if 0 < p <= len(src)])
        dst.save(out)
    finally:
        dst.close()
        src.close()
    return out.getvalue()


def build(info, paths):
    """回傳每一則的 base64 文字。放得下就附整份圖面；太大只附有問題的那幾頁；再不行只送文字。"""
    info, attached, skipped = dict(info), [], []
    limit = PART_CHARS * MAX_PARTS
    text = _pack(info, [])
    for i, path in enumerate(paths, 1):
        name = os.path.basename(str(path))
        choices = []
        try:
            with open(path, "rb") as f:
                data = f.read()
            choices.append((f"{i}_{name}", data))
            pages = sorted({int(n) for w in info.get("warnings", []) if w.startswith(name)
                            for n in re.findall(r"第 (\d+) 頁", w)})
            if pages and name.lower().endswith(".pdf"):
                choices.append((f"{i}_只有第{'_'.join(map(str, pages))}頁_{name}", None))
        except OSError as e:
            skipped.append(f"{name}：讀不到（{e.__class__.__name__}）")
            continue
        for label, blob in choices:
            if blob is None:
                try:
                    blob = _only_pages(data, pages)
                except Exception:  # noqa
                    continue
            packed = _pack(info, attached + [(label, blob)])
            if len(packed) <= limit:
                attached.append((label, blob))
                text = packed
                break
        else:
            skipped.append(f"{name}：檔案太大（{len(data) // 1024} KB），沒有附上")
    if skipped:
        info["skipped"] = skipped
        text = _pack(info, attached)
    n = math.ceil(len(text) / PART_CHARS)
    return [text[k * PART_CHARS:(k + 1) * PART_CHARS] for k in range(n)]


def fingerprint(version, kind, paths, detail):
    """同一版、同一種問題、同一份圖只送一次。"""
    h = hashlib.sha256(f"{version}|{kind}|{detail}".encode("utf-8"))
    for p in paths:
        try:
            with open(p, "rb") as f:
                h.update(hashlib.sha256(f.read()).digest())
        except OSError:
            h.update(os.path.basename(str(p)).encode("utf-8"))
    return h.hexdigest()[:16]


# ---- 送出 ----

def _part_text(k, n, part):
    return f"<!-- {MARK} {k}/{n} -->\n```\n{part}\n```"


def send(token, version, kind, parts):
    """開 issue、其他段放留言，回傳編號。留言失敗會重試；真的送不完就在例外裡寫清楚。"""
    import updater
    n = len(parts)
    body = (f"程式自動送出（v{version}，{kind}）。內容已加密，只有維護者打得開。\n\n" + _part_text(1, n, parts[0]))
    number = updater.create_issue(token, f"[自動回報] v{version} {kind}", body)
    for k, part in enumerate(parts[1:], 2):
        for attempt in range(4):
            time.sleep(1 + attempt * 5)  # GitHub 限制短時間內連續留言
            try:
                updater.add_comment(token, number, _part_text(k, n, part))
                break
            except Exception as e:  # noqa
                if attempt == 3:
                    raise RuntimeError(f"編號 {number} 只送到第 {k - 1}/{n} 段：{e}") from e
    return number


def join_parts(texts):
    """issue 內文 + 留言（文字清單）→ 加密的 bytes。少段就丟例外。"""
    found, total = {}, 0
    for t in texts:
        m = PART_RE.search(t or "")
        if m:
            found.setdefault(int(m[1]), re.sub(r"\s", "", m[3]))
            total = max(total, int(m[2]))
    missing = [k for k in range(1, total + 1) if k not in found]
    if not total or missing:
        raise ValueError(f"內容不完整，缺第 {missing} 段" if total else "這筆不是自動回報")
    return base64.b64decode("".join(found[k] for k in range(1, total + 1)))
