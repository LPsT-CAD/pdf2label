# -*- coding: utf-8 -*-
"""單字庫：看過的整個單字（氣體名稱、機台名稱…），OCR 認得不確定的字拿整個單字來對。

跟 PID 單線圖產生器共用同一份，規則兩邊一樣：
- 共用資料夾（SHARED_DIR，大部分電腦只能讀）裡所有 .txt 合起來用，UTF-8、一行一個單字。
- 這台電腦收到的新字先存本機（LOCAL_FILE）；有寫入權限的電腦會自動放上共用資料夾（寫自己的檔：電腦名稱.txt），
  沒權限、連不到就留在本機，不跳警告。同一台電腦上 PID 的本機單字庫也一起讀。
- 只收確定是對的字：有文字層的 PDF、讀進來的 Excel。OCR 認出來的不收。
- 單字庫的內容是公司資料，不放進程式碼（repo 是公開的），程式裡只有「去哪裡讀」。
要關掉單字庫：把單字庫的檔改名或刪掉。
"""
import json
import os
import re

SHARED_DIR = ""  # 共用資料夾（位置待定）；空白 = 只用本機。設定檔的「單字庫資料夾」可以蓋過
SETTINGS_KEY = "單字庫資料夾"
_APPDATA = os.environ.get("APPDATA", os.path.expanduser("~"))
APP_DIR = os.path.join(_APPDATA, "小黃掛牌")
LOCAL_FILE = os.path.join(APP_DIR, "單字庫_本機.txt")
OTHER_LOCAL_FILES = [os.path.join(_APPDATA, "PID單線圖產生器", "單字庫_本機.txt")]  # 同一台電腦上的 PID
SETTINGS_FILES = [os.path.join(_APPDATA, "pdf2label", "settings.json"), os.path.join(APP_DIR, "settings.json")]
MIN_LEN, MAX_LEN = 2, 40
_STRIP = "()[]{}<>,;:\"'`，。；：、（）「」【】《》"

# OCR 常認錯的字：同一組裡的字可以互換
CONFUSABLE = ["O0oQD", "lI1|i", "S5s", "B8", "Z2z", "G6"]
_GROUP = {ch: i for i, group in enumerate(CONFUSABLE) for ch in group}
MAX_DIFF = 2   # 不一樣的位置最多幾個
MIN_SAME = 3   # 至少幾個字一樣

_words = None


def shared_dir():
    for path in SETTINGS_FILES:
        try:
            with open(path, encoding="utf-8") as f:
                value = (json.load(f) or {}).get(SETTINGS_KEY)
            if value:
                return value
        except Exception:  # noqa
            pass
    return SHARED_DIR


def _my_file(folder):
    name = re.sub(r'[\\/:*?"<>|]+', "_", os.environ.get("COMPUTERNAME") or "本機")
    return os.path.join(folder, f"{name}.txt")


def _read_lines(path):
    try:
        with open(path, encoding="utf-8") as f:
            return {line.strip() for line in f if line.strip()}
    except OSError:
        return set()


def words():
    """單字庫全部的字（共用資料夾 + 這台電腦的本機檔）。"""
    global _words
    if _words is None:
        found = set(_read_lines(LOCAL_FILE))
        for path in OTHER_LOCAL_FILES:
            found |= _read_lines(path)
        folder = shared_dir()
        if folder and os.path.isdir(folder):
            try:
                for name in os.listdir(folder):
                    if name.lower().endswith(".txt"):
                        found |= _read_lines(os.path.join(folder, name))
            except OSError:
                pass
        _words = found
    return _words


def tokens(text):
    """一段字拆成單字：照空白切，頭尾的括號標點拿掉；長度 2～40、有英文字母、沒有 ?。"""
    out = []
    for raw in re.split(r"\s+", str(text or "")):
        word = raw.strip(_STRIP)
        if MIN_LEN <= len(word) <= MAX_LEN and "?" not in word and re.search(r"[A-Za-z]", word):
            out.append(word)
    return out


def collect(texts):
    """把確定是對的字裡沒看過的單字收進單字庫。回傳新收幾個（存不了回傳 0，不報錯）。"""
    known = words()
    new = []
    for text in texts:
        for word in tokens(text):
            if word not in known:
                known.add(word)
                new.append(word)
    if new:
        try:
            os.makedirs(APP_DIR, exist_ok=True)
            with open(LOCAL_FILE, "a", encoding="utf-8") as f:
                f.write("".join(w + "\n" for w in new))
        except OSError:
            return 0
    flush()
    return len(new)


def flush():
    """這台電腦存著的字放上共用資料夾（寫得進去才放，放好就清掉本機的）。"""
    folder = shared_dir()
    pending = _read_lines(LOCAL_FILE)
    if not pending or not folder or not os.path.isdir(folder):
        return False
    try:
        mine = _my_file(folder)
        add = sorted(pending - _read_lines(mine))
        if add:
            with open(mine, "a", encoding="utf-8") as f:
                f.write("".join(w + "\n" for w in add))
        os.remove(LOCAL_FILE)
        return True
    except OSError:
        return False  # 只能讀、或連不到：留在本機


def resolve(word):
    """OCR 認得不確定的一個單字拿去單字庫對：長度一樣、不一樣的位置都是常認錯的那幾對（最多 MAX_DIFF 個、
    至少 MIN_SAME 個字一樣）、而且不一樣的位置單字庫那個字是英文字母（數字不補）。
    只有一種寫法對得上才回傳它；對不到、兩種以上回傳 None。"""
    n = len(word)
    if n < MIN_LEN:
        return None
    hits = set()
    for cand in words():
        if len(cand) != n:
            continue
        diff = 0
        for a, b in zip(word, cand):
            if a == b:
                continue
            if not b.isalpha() or _GROUP.get(a) is None or _GROUP.get(a) != _GROUP.get(b):
                diff = MAX_DIFF + 1
                break
            diff += 1
            if diff > MAX_DIFF:
                break
        if diff <= MAX_DIFF and n - diff >= MIN_SAME:
            hits.add(cand)
            if len(hits) > 1:
                return None
    return next(iter(hits)) if hits else None
