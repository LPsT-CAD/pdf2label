# -*- coding: utf-8 -*-
"""新版本提示 + 自動更新的視窗（給 pdf2label 的主視窗混入用）。

- 開啟 1.5 秒後、開著每 4 小時，背景讀版本公告；比這版新、沒按過「這版不再提醒」才提示。讀不到就靜默。
- 版本公告有 min_version 而且這版比較舊 → 「需要更新」視窗，只能更新或關閉程式。
- 「檢查更新」按鈕：有新版一定跳，沒有就說已是最新。
- 自動更新：updater.py（GitHub 授權 → 下載 Release → 換 exe → 重開）。
主視窗要有：self.busy（讀取 / 產生中 = True）、APP_TITLE。
"""
import json
import os
import sys
import threading
import tkinter as tk
import webbrowser
from tkinter import messagebox, ttk

import updater
from version import APP_VERSION, RELEASES_URL, UPDATE_CHECK_INTERVAL_MS, UPDATE_INFO_URL, VERSION_TEXT, parse_version

SETTINGS_PATH = os.path.join(updater.SETTINGS_DIR, "settings.json")


def load_settings():
    try:
        with open(SETTINGS_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:  # noqa
        return {}


def save_settings(data):
    try:
        os.makedirs(updater.SETTINGS_DIR, exist_ok=True)
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
    except OSError:
        pass


def fetch_update_info():
    """讀版本公告（JSON），讀不到就丟例外。"""
    import urllib.request
    if not UPDATE_INFO_URL:
        raise RuntimeError("沒有設定版本公告網址")
    request = urllib.request.Request(UPDATE_INFO_URL, headers={"Cache-Control": "no-cache"})
    with urllib.request.urlopen(request, timeout=5) as response:
        return json.loads(response.read().decode("utf-8"))


def is_forced(info):
    """版本公告的 min_version 比這版新 = 這版停用，一定要更新。"""
    minimum = parse_version(info.get("min_version") or "")
    return bool(minimum and minimum > APP_VERSION)


class UpdateMixin:
    APP_TITLE = "pdf2label"

    def init_updates(self):
        self.update_settings = load_settings()
        self.update_prompted = set()
        self.pending_update = None
        self._update_box = {}
        self.after(1500, self.start_update_check)
        self.after(500, self._poll_update_box)

    # ---- 背景檢查 ----
    def start_update_check(self):
        self.after(UPDATE_CHECK_INTERVAL_MS, self.start_update_check)

        def worker():
            try:
                info = fetch_update_info()
                latest = parse_version(info.get("version"))
                if is_forced(info):
                    self._update_box["force"] = info
                elif latest and latest > APP_VERSION and info.get("version") != self.update_settings.get("skip_update_version"):
                    self._update_box["update"] = info
            except Exception:  # noqa
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _poll_update_box(self):
        if not self.busy:
            if "force" in self._update_box:
                self.show_force_update(self._update_box.pop("force"))
            elif "update" in self._update_box:
                self.show_update(self._update_box.pop("update"))
            elif "manual" in self._update_box:
                self.show_manual_update_result(*self._update_box.pop("manual"))
        self.after(500, self._poll_update_box)

    def check_update_now(self):
        def worker():
            try:
                self._update_box["manual"] = (fetch_update_info(), None)
            except Exception as e:  # noqa
                self._update_box["manual"] = (None, e)

        threading.Thread(target=worker, daemon=True).start()

    def show_manual_update_result(self, info, error):
        if error is not None:
            messagebox.showwarning(self.APP_TITLE, "讀不到版本資訊（可能沒有網路，或公司網路擋了 GitHub），請稍後再試。")
            return
        latest = parse_version(info.get("version"))
        if is_forced(info):
            self.show_force_update(info)
        elif latest and latest > APP_VERSION:
            self.show_update(info, force=True)
        else:
            messagebox.showinfo(self.APP_TITLE, f"目前已經是最新版 v{VERSION_TEXT}。")

    # ---- 提示視窗 ----
    def _update_lines(self, info, first):
        lines = [first]
        if info.get("date"):
            lines.append(f"發布日期：{info['date']}")
        if info.get("notes"):
            lines.append(f"更新內容：{info['notes']}")
        lines.append("")
        if updater.can_auto_update():
            lines.append("按「自動更新」會自己下載、換成新版、重新打開。")
        lines.append("按「前往下載」會打開 GitHub 下載頁。")
        lines.append("下載 zip 後：右鍵 → 內容 → 勾「解除封鎖」→ 解壓縮，用新的 exe 取代舊的。")
        return lines

    def _dialog(self, title):
        win = tk.Toplevel(self)
        win.title(title)
        win.transient(self)
        win.resizable(False, False)
        frame = ttk.Frame(win, padding=16)
        frame.pack(fill="both", expand=True)
        return win, frame

    def show_update(self, info, force=False):
        version = info.get("version", "")
        if version in self.update_prompted and not force:
            return
        self.update_prompted.add(version)
        win, frame = self._dialog("有新版本")
        ttk.Label(frame, text="\n".join(self._update_lines(info, f"有新版本 v{version}（目前 v{VERSION_TEXT}）")),
                  justify="left", wraplength=460).pack(anchor="w")
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(14, 0))

        def go():
            webbrowser.open(info.get("url") or RELEASES_URL)
            win.destroy()

        def skip():
            self.update_settings["skip_update_version"] = version
            save_settings(self.update_settings)
            win.destroy()

        if updater.can_auto_update():
            ttk.Button(buttons, text="自動更新", command=lambda: (win.destroy(), self.auto_update(info))).pack(side="left", padx=(0, 8))
        ttk.Button(buttons, text="前往下載", command=go).pack(side="left")
        ttk.Button(buttons, text="稍後", command=win.destroy).pack(side="left", padx=(8, 0))
        ttk.Button(buttons, text="這版不再提醒", command=skip).pack(side="right")

    def show_force_update(self, info):
        version = info.get("version", "")
        win, frame = self._dialog("需要更新")
        ttk.Label(frame, text="\n".join(self._update_lines(
            info, f"這個版本 v{VERSION_TEXT} 已停用，請更新到 v{version} 才能繼續使用。")),
            justify="left", wraplength=460).pack(anchor="w")
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(14, 0))

        def go():
            webbrowser.open(info.get("url") or RELEASES_URL)
            self.destroy()

        if updater.can_auto_update():
            ttk.Button(buttons, text="自動更新", command=lambda: self.auto_update(info, parent=win)).pack(side="left", padx=(0, 8))
        ttk.Button(buttons, text="前往下載", command=go).pack(side="left")
        ttk.Button(buttons, text="關閉程式", command=self.destroy).pack(side="right")
        win.protocol("WM_DELETE_WINDOW", self.destroy)
        win.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.grab_set()
        win.focus_force()

    # ---- 自動更新 ----
    def auto_update(self, info, parent=None):
        if self.busy:
            messagebox.showinfo(self.APP_TITLE, "讀取 / 產生完再更新。", parent=parent or self)
            return
        # repo 公開：先不登入直接下載；下載不到（改回私人）才用存著的授權或重新授權
        self._download_update(updater.load_token(), info, parent, public_first=True)

    def _task_window(self, parent, title):
        win, frame = self._dialog(title)
        text = tk.StringVar()
        ttk.Label(frame, textvariable=text, justify="left", wraplength=420).pack(anchor="w")
        state = {"cancel": False}

        def cancel():
            state["cancel"] = True
            win.destroy()

        extra = ttk.Frame(frame)
        extra.pack(fill="x", pady=(10, 0))
        ttk.Button(frame, text="取消", command=cancel).pack(anchor="e", pady=(10, 0))
        win.protocol("WM_DELETE_WINDOW", cancel)
        win.grab_set()
        return win, text.set, (lambda: state["cancel"]), extra

    def _run_bg(self, work, done):
        box = {}

        def worker():
            try:
                box["result"] = work()
            except Exception as e:  # noqa
                box["error"] = e
            box["finished"] = True

        def poll():
            if box.get("finished"):
                done(box.get("result"), box.get("error"))
            else:
                self.after(200, poll)

        threading.Thread(target=worker, daemon=True).start()
        poll()

    def _authorize_then(self, next_step, parent):
        win, say, cancelled, extra = self._task_window(parent, "GitHub 授權")
        say("向 GitHub 要授權代碼…")

        def got_flow(flow, error):
            if error is not None:
                if win.winfo_exists():
                    win.destroy()
                messagebox.showwarning(self.APP_TITLE, f"連不到 GitHub，沒辦法授權：{error}\n可以改用「前往下載」。")
                return
            code = flow["user_code"]
            url = flow.get("verification_uri", "https://github.com/login/device")
            try:
                self.clipboard_clear()
                self.clipboard_append(code)
            except tk.TclError:
                pass
            say("第一次自動更新要授權（之後不用）：\n\n"
                "1. 用「被邀請進 pdf2label 的 GitHub 帳號」登入\n"
                f"2. 輸入代碼  {code}  （已經複製，可以直接貼上）\n"
                "3. 按 Authorize\n\n授權好這裡會自動繼續…")
            ttk.Button(extra, text="打開 GitHub 授權頁", command=lambda: webbrowser.open(url)).pack(anchor="w")
            webbrowser.open(url)
            self._run_bg(lambda: updater.wait_for_token(flow, cancelled), got_token)

        def got_token(token, error):
            if isinstance(error, updater.Cancelled) or cancelled():
                return
            if win.winfo_exists():
                win.destroy()
            if error is not None:
                messagebox.showwarning(self.APP_TITLE, f"授權沒有完成：{error}")
                return
            updater.save_token(token)
            next_step(token)

        self._run_bg(updater.start_device_flow, got_flow)

    def _download_update(self, token, info, parent, public_first=False):
        win, say, cancelled, _extra = self._task_window(parent, "自動更新")
        say(f"下載 v{info.get('version', '')}…")
        progress = {}

        def on_progress(done, total):
            progress["text"] = (f"下載 v{info.get('version', '')}… {done / total:.0%}" if total
                                else f"下載中… {done // 1048576} MB")

        def refresh():
            if win.winfo_exists():
                if progress.get("text"):
                    say(progress["text"])
                self.after(300, refresh)

        refresh()

        def done(result, error):
            if isinstance(error, updater.Cancelled) or cancelled():
                return
            if win.winfo_exists():
                win.destroy()
            if isinstance(error, updater.NoAccess) and public_first:
                if token:
                    self._download_update(token, info, parent)
                else:
                    self._authorize_then(lambda t: self._download_update(t, info, parent), parent)
                return
            if isinstance(error, updater.NoAccess):
                updater.clear_token()
                if messagebox.askyesno(self.APP_TITLE, "授權的 GitHub 帳號沒有權限下載（要被邀請進 pdf2label、而且接受邀請）。\n"
                                                       "要換一個帳號重新授權嗎？"):
                    self._authorize_then(lambda t: self._download_update(t, info, parent), parent)
                return
            if error is not None:
                messagebox.showwarning(self.APP_TITLE, f"下載失敗：{error}\n可以稍後再試，或改用「前往下載」。")
                return
            tag, new_exe = result
            if not updater.folder_writable(sys.executable):
                messagebox.showwarning(self.APP_TITLE, "程式放的資料夾不能寫入（例如 Program Files），沒辦法自動換檔。\n"
                                                       "請把程式放到桌面或自己的資料夾，或改用「前往下載」。")
                return
            if not messagebox.askokcancel(self.APP_TITLE, f"新版 {tag} 下載好了。\n按「確定」會關掉程式、換成新版，再自動打開。"):
                return
            updater.install_and_restart(new_exe)
            self.destroy()

        self._run_bg(lambda: updater.download_latest(None if public_first else token, on_progress, cancelled), done)
