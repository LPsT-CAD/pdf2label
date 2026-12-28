# -*- coding: utf-8 -*-
"""自動更新：用使用者自己的 GitHub 帳號授權（GitHub App 的 Device Flow），從私人 repo 的最新 Release 下載
zip、換掉 exe、重新打開。repo 公開時不用登入直接下載（token=None）；改回私人時才走授權。
exe 裡沒有任何金鑰（Client ID 不是密碼）。

授權存在 %APPDATA%\\pdf2label\\github_token.bin，用 Windows DPAPI 加密（只有同一個 Windows 使用者解得開）。
GitHub App 只給「Contents 唯讀」，只裝在需要的 repo。
"""

import base64
import json
import os
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile

GITHUB_APP_CLIENT_ID = "Iv23liBexlckBkrynEka"  # LPsT-CAD 組織的 GitHub App（跟 PID 產生器共用）
REPO = "LPsT-CAD/pdf2label"
ASSET_NAME = "pdf2label.zip"
EXE_IN_ZIP = "小黃掛牌.exe"
SETTINGS_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "pdf2label")
TOKEN_PATH = os.path.join(SETTINGS_DIR, "github_token.bin")
PID_TOKEN_PATH = os.path.join(os.path.dirname(SETTINGS_DIR), "PID單線圖產生器", "github_token.bin")
TIMEOUT = 20


class NoAccess(Exception):
    """授權的 GitHub 帳號沒有這個 repo 的權限 (沒被邀請 / 還沒接受 / 被移除)，或授權失效。"""


class Cancelled(Exception):
    pass


def can_auto_update():
    """只有打包的 exe 能自己換掉自己；原始碼跑的不行。"""
    return bool(getattr(sys, "frozen", False))


# ---- 授權 (存檔加密) ----

def load_token():
    return _read_token(TOKEN_PATH)


def _read_token(path):
    try:
        import win32crypt
        with open(path, "rb") as f:
            return win32crypt.CryptUnprotectData(f.read(), None, None, None, 0)[1].decode("utf-8")
    except Exception:
        return None


def report_token():
    """自動回報用的授權：這個程式的，沒有就用同一台電腦上 PID 單線圖產生器的（同一個 GitHub App、同一個使用者）。"""
    return load_token() or _read_token(PID_TOKEN_PATH)


def save_token(token):
    import win32crypt
    os.makedirs(SETTINGS_DIR, exist_ok=True)
    data = win32crypt.CryptProtectData(token.encode("utf-8"), "pdf2label updater", None, None, None, 0)
    with open(TOKEN_PATH, "wb") as f:
        f.write(data)


def clear_token():
    try:
        os.remove(TOKEN_PATH)
    except OSError:
        pass


# ---- Device Flow：使用者到 github.com/login/device 輸入代碼授權 ----

def _post_form(url, fields):
    data = urllib.parse.urlencode(fields).encode("ascii")
    request = urllib.request.Request(url, data=data, headers={"Accept": "application/json"})
    with urllib.request.urlopen(request, timeout=TIMEOUT) as response:
        return json.loads(response.read().decode("utf-8"))


def start_device_flow():
    """回傳 {device_code, user_code, verification_uri, interval, expires_in}。"""
    result = _post_form("https://github.com/login/device/code", {"client_id": GITHUB_APP_CLIENT_ID})
    if "user_code" not in result:
        raise RuntimeError(f"GitHub 沒給授權代碼：{result.get('error_description') or result}")
    return result


def wait_for_token(flow, cancelled=lambda: False):
    """一直問 GitHub 使用者授權了沒；授權了回傳 token。取消 / 過期 / 拒絕丟例外。"""
    interval = int(flow.get("interval", 5))
    deadline = time.time() + int(flow.get("expires_in", 900))
    while time.time() < deadline:
        for _ in range(interval * 10):
            if cancelled():
                raise Cancelled()
            time.sleep(0.1)
        result = _post_form("https://github.com/login/oauth/access_token", {
            "client_id": GITHUB_APP_CLIENT_ID,
            "device_code": flow["device_code"],
            "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
        })
        if result.get("access_token"):
            return result["access_token"]
        error = result.get("error")
        if error == "authorization_pending":
            continue
        if error == "slow_down":
            interval = int(result.get("interval", interval + 5))
            continue
        if error == "access_denied":
            raise RuntimeError("在 GitHub 上按了取消授權")
        if error == "expired_token":
            break
        raise RuntimeError(f"GitHub 授權失敗：{result.get('error_description') or error}")
    raise RuntimeError("授權代碼過期了，請再試一次")


# ---- 自動回報 ----

def _post(token, path, data):
    request = _api(f"repos/{REPO}/{path}", token)
    request.data = json.dumps(data).encode("utf-8")
    request.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            return json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code in (401, 404) or (e.code == 403 and "rate limit" not in e.read().decode("utf-8", "replace").lower()):
            raise NoAccess(str(e)) from e
        raise


def create_issue(token, title, body):
    """用使用者自己的授權開一筆 issue，回傳編號。GitHub App 沒裝到這個 repo → NoAccess。"""
    return _post(token, "issues", {"title": title, "body": body})["number"]


def add_comment(token, number, body):
    _post(token, f"issues/{number}/comments", {"body": body})


# ---- 下載最新版 ----

class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *args, **kwargs):
        return None


def _api(path, token, accept="application/vnd.github+json"):
    """token 是 None = 不登入（公開 repo 直接下載）。"""
    headers = {"Accept": accept, "X-GitHub-Api-Version": "2022-11-28"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    return urllib.request.Request(f"https://api.github.com/{path}", headers=headers)


def latest_release(token):
    """最新 Release 的 (tag, 下載用的 asset API 網址, 大小)。沒權限丟 NoAccess。"""
    try:
        with urllib.request.urlopen(_api(f"repos/{REPO}/releases/latest", token), timeout=TIMEOUT) as response:
            release = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code in (401, 403, 404):
            raise NoAccess(str(e)) from e
        raise
    for asset in release.get("assets", []):
        if asset.get("name") == ASSET_NAME:
            return release.get("tag_name", ""), asset["url"], asset.get("size", 0)
    raise RuntimeError(f"最新版 {release.get('tag_name')} 沒有 {ASSET_NAME}")


def download_latest(token, progress=lambda done, total: None, cancelled=lambda: False):
    """下載最新版 zip、解出 exe，回傳 (tag, 新 exe 路徑)。"""
    tag, asset_url, size = latest_release(token)
    # asset 網址會轉到存放檔案的地方 (別的網站)：自己跟轉址，轉過去不帶授權
    opener = urllib.request.build_opener(_NoRedirect)
    request = _api(asset_url.replace("https://api.github.com/", ""), token, accept="application/octet-stream")
    try:
        response = opener.open(request, timeout=TIMEOUT)
    except urllib.error.HTTPError as e:
        if e.code in (301, 302, 303, 307, 308):
            response = urllib.request.urlopen(e.headers["Location"], timeout=TIMEOUT)
        elif e.code in (401, 403, 404):
            raise NoAccess(str(e)) from e
        else:
            raise
    folder = tempfile.mkdtemp(prefix="pdf2label_update_")
    zip_path = os.path.join(folder, ASSET_NAME)
    total = int(response.headers.get("Content-Length") or size or 0)
    done = 0
    with response, open(zip_path, "wb") as f:
        while True:
            if cancelled():
                raise Cancelled()
            chunk = response.read(256 * 1024)
            if not chunk:
                break
            f.write(chunk)
            done += len(chunk)
            progress(done, total)
    with zipfile.ZipFile(zip_path) as z:
        names = z.namelist()
        member = next((n for n in names if n.replace("\\", "/").endswith("/" + EXE_IN_ZIP) or n == EXE_IN_ZIP), None)
        member = member or next((n for n in names if n.lower().endswith(".exe")), None)  # 改過名字的版本
        if member is None:
            raise RuntimeError(f"下載的 zip 裡找不到 {EXE_IN_ZIP}")
        new_exe = os.path.join(folder, "new_" + os.path.basename(member))
        with z.open(member) as src, open(new_exe, "wb") as dst:
            while True:
                chunk = src.read(1024 * 1024)
                if not chunk:
                    break
                dst.write(chunk)
    os.remove(zip_path)
    return tag, new_exe


# ---- 換掉自己、重開 ----

def folder_writable(path):
    try:
        test = os.path.join(os.path.dirname(path), ".pdf2label_update_test")
        with open(test, "w") as f:
            f.write("x")
        os.remove(test)
        return True
    except OSError:
        return False


def install_and_restart(new_exe, target_exe=None):
    """開一個看不到的 PowerShell：等這個程式關掉 → 新 exe 蓋過舊的 → 打開新的 → 刪下載的檔。
    呼叫完要馬上關掉程式。"""
    target = target_exe or sys.executable

    def quote(path):
        return "'" + str(path).replace("'", "''") + "'"

    script = f"""
$ErrorActionPreference = 'SilentlyContinue'
try {{ Wait-Process -Id {os.getpid()} -Timeout 120 }} catch {{}}
$ok = $false
for ($i = 0; $i -lt 60; $i++) {{
    try {{ Copy-Item -LiteralPath {quote(new_exe)} -Destination {quote(target)} -Force -ErrorAction Stop; $ok = $true; break }}
    catch {{ Start-Sleep -Milliseconds 500 }}
}}
Start-Process -FilePath {quote(target)}
if ($ok) {{ Remove-Item -LiteralPath {quote(os.path.dirname(new_exe))} -Recurse -Force }}
"""
    encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
    flags = 0x00000200 | 0x08000000  # CREATE_NEW_PROCESS_GROUP | CREATE_NO_WINDOW (DETACHED_PROCESS 的話 PowerShell 跑不起來)
    # 打包的 exe 執行時把自己解壓到暫存資料夾 (_MEIxxxx)，並在環境變數記著；不清掉的話重開的新版會以為自己是
    # 舊版的子程式，去用舊版那個已經刪掉的資料夾 → 「Failed to load Python DLL」。
    env = {k: v for k, v in os.environ.items() if not (k.startswith("_PYI") or k.startswith("_MEI"))}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    subprocess.Popen(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
        creationflags=flags, close_fds=True, env=env,
        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
