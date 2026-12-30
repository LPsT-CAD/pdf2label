# -*- coding: utf-8 -*-
"""自動回報：讀圖 / 產生標籤檔有問題時，把錯誤內容和圖面檔加密，送到維護者的收件程式（會寄信給維護者）。

- 不用登入。收件網址是公開的，但只能送、不能看；內容在這台電腦就先加密（X25519 + ChaCha20-Poly1305），
  程式裡只有公鑰，只能鎖不能開，開的私鑰只在維護者的電腦。
- 網址上只有版本、問題種類，機台編號、檔名都在加密的內容裡。
還原：src/read_report.py。
"""
import base64
import hashlib
import io
import json
import os
import re
import zipfile

PUBLIC_KEY = "SEeZ5tTjQAiY13x9SjjVPmnn4DBhGXcvGWDsayBzAwI="
MAGIC = b"P2LR1"
MAX_BYTES = 8 * 1024 * 1024   # 太大就改送有問題的那幾頁，再不行就不附圖面
ENDPOINT = "https://script.google.com/macros/s/AKfycbzG8MQsfq_jKAiC0XU5PxAgU4AXUYNZmgzy_RoO81ACgQko93U-uwK31wN1GkIxzrqJAA/exec"  # 收件程式的網址；空白 = 不回報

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
    """info + [(檔名, bytes)] → 加密後的 bytes。"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_LZMA) as z:
        z.writestr("回報.json", json.dumps(info, ensure_ascii=False, indent=1))
        for name, data in files:
            z.writestr(name, data)
    return encrypt(buf.getvalue())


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
    """回傳加密後的 bytes。放得下就附整份圖面；太大只附有問題的那幾頁；再不行只送文字。"""
    info, attached, skipped = dict(info), [], []
    blob_out = _pack(info, [])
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
            if len(packed) <= MAX_BYTES:
                attached.append((label, blob))
                blob_out = packed
                break
        else:
            skipped.append(f"{name}：檔案太大（{len(data) // 1024} KB），沒有附上")
    if skipped:
        info["skipped"] = skipped
        blob_out = _pack(info, attached)
    return blob_out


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

def enabled():
    return bool(ENDPOINT)


def send(version, kind, blob):
    """送到收件程式（Google Apps Script，不用登入），回傳編號。對方沒收下、連不到都丟例外。"""
    import urllib.parse
    import urllib.request
    url = ENDPOINT + "?" + urllib.parse.urlencode({"v": version, "k": kind})
    request = urllib.request.Request(url, data=base64.b64encode(blob), headers={"Content-Type": "text/plain"})
    with urllib.request.urlopen(request, timeout=180) as response:
        result = json.loads(response.read().decode("utf-8"))
    if not result.get("ok"):
        raise RuntimeError(f"收件程式沒有收下：{result.get('error')}")
    return result["id"]
