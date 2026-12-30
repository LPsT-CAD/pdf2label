# -*- coding: utf-8 -*-
"""
小黃掛牌：單線圖 PDF / Excel → 標籤檔（GUI）

安裝套件（只需一次）：  pip install pdfplumber openpyxl
執行：雙擊本檔，或  python pdf2label_gui.py
"""
import re
import sys
import threading
import tkinter as tk
import tkinter.font as tkfont
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pdfplumber

import report
import word_bank

import updater
from update_ui import UpdateMixin, load_settings, save_settings
from version import VERSION_TEXT

try:  # 拖放檔案進視窗；沒裝 tkinterdnd2 時照樣能用「加入檔案」
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _TkBase = TkinterDnD.Tk
except Exception:  # noqa
    DND_FILES, _TkBase = None, tk.Tk

APP_TITLE = "小黃掛牌"

EP_RE = re.compile(r"^[A-Z]{2}\d{2}-[A-Z0-9]+-\d{2}$")          # 終點編號：CH03-BG-01、MF01-CDA-01
SRC_RE = re.compile(r"^(?:[A-Z]{1,3}-)?[A-Z]\d(?:-[A-Za-z0-9]+)+-L\d+-\S+$")    # 來源點位：R1-N2-L20-r.5-02-03、A3-2-CDA-L40-h.5-08-25
GAS_ABOVE = (8, 40)       # 氣體名稱在來源點位上方的距離範圍（pt）
EP_TOL = 20               # 終點文字可比氣體那一行高出的容許值（pt）
PENDING = "待排點"
GAS_RE = re.compile(r"^[A-Z][A-Za-z0-9]{1,7}$")                  # 氣體名稱：PN2、GN2、PAr、CDA…（OCR 時不符合就標要核對）
COLUMNS = ["系統名稱", "TPOC", "點位", "機台位置", "施作廠商", "管材廠商", "數量"]


# ============================ PDF 解析 ============================

def frame_limits(words, page):
    """用圖框右下的「Export Time」決定圖框下緣與標題欄左緣，圖框外的文字一律忽略。"""
    for w in words:
        if w["text"].startswith("Export"):
            return w["top"], w["x0"]
    return page.height, page.width


# ============================ OCR 備援 ============================
# 頁面沒有文字層（字被轉成線條或整頁是圖片）時才用：把頁面畫成 300 DPI 灰階圖、分塊 OCR，
# 轉成跟 pdfplumber 一樣格式的字（座標 pt），再走同一套配對規則。
# 正確性：終點 / 來源要「修正後完全符合格式」才採用；有修正或信心不足的欄位標為「要核對」。

OCR_DPI = 300
OCR_TILE, OCR_OVERLAP = 2000, 800       # 重疊要比最長的一段字寬（18pt 字約 1000px）
OCR_MIN_CONF = 0.90
_TO_DIGIT = str.maketrans("OoQDIl|SsZzBG", "0000111552286")
_TO_ALPHA = str.maketrans("012586", "OIZSBG")
_DASHES = str.maketrans({"—": "-", "–": "-", "－": "-", "‐": "-", "‑": "-", "一": "-"})
_ocr_engine = None


def _ocr():
    global _ocr_engine
    if _ocr_engine is None:
        from rapidocr import RapidOCR
        _ocr_engine = RapidOCR()
    return _ocr_engine


def fix_ep(t):
    """OCR 讀到的終點：依格式把位置上該是數字 / 字母的常見混淆字修正（O↔0、I↔1、S↔5…）。"""
    p = t.split("-")
    if len(p) != 3 or len(p[0]) != 4 or len(p[2]) != 2 or not p[1]:
        return None
    r = f"{p[0][:2].translate(_TO_ALPHA).upper()}{p[0][2:].translate(_TO_DIGIT)}-{p[1].upper()}-{p[2].translate(_TO_DIGIT)}"
    return r if EP_RE.match(r) else None


def fix_src(t):
    p = t.split("-")
    # 前面多一段廠區（MB-P1-PN2-L30-…）：那段是英文字母，後面照一般格式修
    if len(p) > 4 and len(p[1]) == 2 and p[1][1].translate(_TO_DIGIT).isdigit() and not p[0][1:].isdigit():
        head, rest = p[0].translate(_TO_ALPHA).upper(), fix_src("-".join(p[1:]))
        return f"{head}-{rest}" if rest and SRC_RE.match(f"{head}-{rest}") else None
    if len(p) < 4 or len(p[0]) != 2:
        return None
    p[0] = p[0][0].translate(_TO_ALPHA).upper() + p[0][1].translate(_TO_DIGIT)
    # 「L 管徑」那段：第 3 段以後第一個像 L40 / 140 / I40 的
    for i in range(2, len(p) - 1):
        s = p[i]
        if len(s) >= 2 and s[0] in "LlI1|" and s[1:].translate(_TO_DIGIT).isdigit():
            p[i] = "L" + s[1:].translate(_TO_DIGIT)
            break
    r = "-".join(p)
    return r if SRC_RE.match(r) else None


def _ocr_token(text, conf):
    """一段 OCR 文字 → (文字, 是否要核對)。"""
    import unicodedata
    t = unicodedata.normalize("NFKC", text).translate(_DASHES).strip()
    flat = t.replace(" ", "")
    if "待排" in flat:
        return PENDING, conf < OCR_MIN_CONF or flat not in ("待排點", "待排点")
    for fix in (fix_ep, fix_src):
        r = fix(flat.replace("_", "-"))
        if r:
            return r, conf < OCR_MIN_CONF or r != t
    return t, conf < OCR_MIN_CONF


def ocr_page(pdf_path, index, log=None):
    """OCR 一頁，掃描時轉 90 度、上下顛倒的會先轉正。回傳 (字, 轉正後的頁面大小 .width / .height)。
    OCR 套件連倒著的字都認得，所以不能看認出幾個字，要看位置：單線圖的終點都在右半邊。"""
    from types import SimpleNamespace

    def side(words, axis):
        """終點落在哪半邊：> 0 右（下）半邊、< 0 左（上）半邊、0 沒有終點或看不出來。"""
        a, b, size = ("x0", "x1", words.size[0]) if axis == "x" else ("top", "bottom", words.size[1])
        return sum(1 if w[a] + w[b] > size else -1 for w in words if EP_OCR_OK.match(w["text"]))

    def again(turn):
        if log:
            log("圖面方向不對，轉正後重新 OCR…")
        return ocr_page_words(pdf_path, index, turn)

    words = ocr_page_words(pdf_path, index)
    long = [w for w in words if len(w["text"]) >= 3]
    if long and sum(not w["upright"] for w in long) > len(long) / 2:  # 字大多是直的：整頁轉了 90 度
        turn = 3 if side(words, "y") < 0 else 1
        words = again(turn)
        if side(words, "x") < 0:
            words = again(4 - turn)
    elif long and side(words, "x") < 0:  # 終點跑到左邊：上下顛倒
        words = again(2)
    width, height = getattr(words, "size", (0, 0))
    return words, SimpleNamespace(width=width, height=height)


class _Words(list):
    """字的清單 + 頁面大小（轉正後）。"""


def ocr_page_words(pdf_path, index, turn=0):
    """回傳跟 pdfplumber extract_words 一樣欄位的字，另加 conf / doubt。"""
    import numpy as np
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(pdf_path))
    try:
        bmp = doc[index].render(scale=OCR_DPI / 72, grayscale=True)
        img = bmp.to_numpy()
    finally:
        doc.close()
    if img.ndim == 3:
        img = img[..., 0]
    if turn:  # 逆時針轉幾個 90 度
        img = np.rot90(img, turn)
    H, W = img.shape
    rgb = np.stack([img] * 3, axis=-1)
    s, step, boxes, cut = 72 / OCR_DPI, OCR_TILE - OCR_OVERLAP, [], []
    ys_ = list(range(0, max(H - OCR_OVERLAP, 1), step))
    xs_ = list(range(0, max(W - OCR_OVERLAP, 1), step))
    for y in ys_:
        for x in xs_:
            tile = rgb[y:y + OCR_TILE, x:x + OCR_TILE]
            if tile.min() > 200:
                continue
            th, tw = tile.shape[:2]
            r = _ocr()(np.ascontiguousarray(tile))
            if r.boxes is None:
                continue
            for b, txt, sc in zip(r.boxes, r.txts, r.scores):
                xs, ys = [p[0] for p in b], [p[1] for p in b]
                box = [(min(xs) + x) * s, (min(ys) + y) * s, (max(xs) + x) * s, (max(ys) + y) * s, txt, float(sc)]
                # 碰到分塊內側邊緣的字可能被切斷：先放一邊，相鄰分塊沒有完整的才用
                if (x > 0 and min(xs) < 4) or (y > 0 and min(ys) < 4) or \
                        (x + tw < W and max(xs) > tw - 4) or (y + th < H and max(ys) > th - 4):
                    cut.append(box)
                else:
                    boxes.append(box)
    # 相鄰分塊重複讀到的同一段字：留信心高的
    boxes.sort(key=lambda b: -b[5])
    kept = []
    for b in boxes:
        if all(_iou(b, k) < 0.5 for k in kept):
            kept.append(b)
    # 被切到的字：跟完整的字沒有重疊才用，彼此重疊的留最寬（最完整）的
    cut.sort(key=lambda b: -(b[2] - b[0]))
    for b in cut:
        if all(_overlap(b, k) < 0.3 for k in kept):
            kept.append(b)

    words = []
    for x0, y0, x1, y1, txt, sc in kept:
        upright = not ((y1 - y0) > 2 * (x1 - x0) and len(txt) > 1)
        text, doubt = _ocr_token(txt, sc)
        parts = _split_parts(text)
        if len(parts) == 1:
            words.append({"text": text, "x0": x0, "x1": x1, "top": y0, "bottom": y1, "upright": upright, "doubt": doubt})
            continue
        n, pos = max(len(text), 1), 0
        for part in parts:  # 一段裡有好幾個字：依字數比例估每個字的位置
            i = text.index(part, pos)
            pos = i + len(part)
            t2, d2 = _ocr_token(part, sc)
            words.append({"text": t2, "x0": x0 + (x1 - x0) * i / n, "x1": x0 + (x1 - x0) * pos / n,
                          "top": y0, "bottom": y1, "upright": upright, "doubt": d2})
    out = _Words()
    out.size = (W * s, H * s)
    for w in words:  # 相鄰分塊讀到同一個字、框的大小不一樣：只留一個
        h = max(w["bottom"] - w["top"], 1)
        if not any(o["text"] == w["text"] and abs(o["top"] + o["bottom"] - w["top"] - w["bottom"]) < h
                   and abs(o["x0"] + o["x1"] - w["x0"] - w["x1"]) < h * 2 for o in out):
            _fix_by_bank(w)
            out.append(w)
    return out


def _fix_by_bank(w):
    """OCR 不確定的字（氣體名稱這類，沒有橫線）拿整個單字去單字庫對，只有一種寫法對得上就用、不再標要核對。
    終點 / 來源編號（有橫線）不補：數字錯了單字庫救不回來，照格式檢查跟核對流程。"""
    t = w["text"]
    if not w.get("doubt") or "-" in t:
        return
    try:
        fixed = word_bank.resolve(t)
    except Exception:  # noqa
        return
    if fixed:
        if fixed != t:
            w["bank_from"] = t
        w["text"], w["doubt"] = fixed, False


_SIZE_PREFIX = re.compile(r'^(\d+(?:/\d+)?["”″\'’]+)(\S+)$')   # 1/4"CH03-BG-01：OCR 常把管徑跟終點黏在一起


_GAS_SIZE = re.compile(r'^([A-Z][A-Za-z0-9]{1,6}?)([1357]/(?:2|4|8)["”″\'’]+)(\S*)$')   # GO21/2"：氣體跟管徑黏在一起


# 3/8CH01-BG-10、8mmNP01-BG-01：管徑（吋號可能沒讀到）跟終點黏在一起
_SIZE_EP = re.compile(r"^(\d[\d/\"”″'’]*(?:mm|A)?)((?:[A-Z]{2}|Nolabel)\d{2}-[A-Z0-9]{2,5}-\d{2})$")


def _split_parts(text):
    out = []
    for part in text.split():
        e = _SIZE_EP.match(part)
        if e:
            out += [e[1], e[2]]
            continue
        g = _GAS_SIZE.match(part)
        if g:
            out += [x for x in g.groups() if x]
            continue
        m = _SIZE_PREFIX.match(part)
        out += [m.group(1), m.group(2)] if m else [part]
    return out


def _overlap(a, b):
    """交集 / 較小那個的面積。"""
    ix = max(0, min(a[2], b[2]) - max(a[0], b[0]))
    iy = max(0, min(a[3], b[3]) - max(a[1], b[1]))
    small = min((a[2] - a[0]) * (a[3] - a[1]), (b[2] - b[0]) * (b[3] - b[1]))
    return ix * iy / small if small > 0 else 0


def _iou(a, b):
    ix = max(0, min(a[2], b[2]) - max(a[0], b[0]))
    iy = max(0, min(a[3], b[3]) - max(a[1], b[1]))
    inter = ix * iy
    u = (a[2] - a[0]) * (a[3] - a[1]) + (b[2] - b[0]) * (b[3] - b[1]) - inter
    return inter / u if u > 0 else 0


EQ_RE = re.compile(r"^[A-Z0-9]{6,14}$")   # 機台編號（英數字 6～14 碼）


def find_eq(words):
    """圖面上「EQ : 機台編號」的機台編號 → (編號, 是否要核對)。OCR 時 EQ 跟冒號、編號可能黏在一起。"""
    for w in words:
        t = w["text"].replace("：", ":").replace(" ", "")
        if t == "EQ" or t == "EQ:":
            same = [x for x in words if abs(x["top"] - w["top"]) < 4 and x["x0"] > w["x1"] - 1
                    and x is not w and x["text"].strip(":： ")]
            if same:
                x = min(same, key=lambda x: x["x0"])
                eq = x["text"].strip(":： ")
                return eq, bool(x.get("doubt") or w.get("doubt")) or not EQ_RE.match(eq)
        elif t.startswith("EQ:") and len(t) > 3:
            eq = t[3:]
            return eq, bool(w.get("doubt")) or not EQ_RE.match(eq)
    for w in words:  # 沒有「EQ :」的圖框：「TOOL ID」右邊那格
        t = w["text"].replace(" ", "").upper()
        if t in ("TOOL", "TOOLID"):
            line = sorted((x for x in words if abs(x["top"] - w["top"]) < 6 and x["x0"] > w["x1"] - 1),
                          key=lambda x: x["x0"])
            if t == "TOOL":
                if not line or line[0]["text"].strip(":： ").upper() != "ID":
                    continue
                line = line[1:]
            line = [x for x in line if x["text"].strip(":： ")]
            if line:
                eq = line[0]["text"].strip(":： ")
                return eq, bool(line[0].get("doubt")) or not EQ_RE.match(eq)
    return "", True


def find_machine_pos(words):
    for w in sorted(words, key=lambda w: not w["text"].startswith("機台柱位")):  # 「機台柱位」優先，沒有才用「柱位」
        if w["text"].startswith(("機台柱位", "柱位")):
            rest = re.split("[：:]", w["text"], maxsplit=1)[-1].strip() if re.search("[：:]", w["text"]) else ""
            if rest:
                return rest
            same = [x for x in words if abs(x["top"] - w["top"]) < 5 and x["x0"] > w["x1"]]
            if same:
                t = min(same, key=lambda x: x["x0"])["text"]
                return "" if re.search("[：:]", t) else t  # 柱位沒填，右邊是下一個欄位（Bay位：…）
    return ""


def join_dash_split(words):
    """「AB01-CDA- 01」：編號在橫線後面多打了空白，被拆成兩個字 → 同一行、緊鄰的接回去。"""
    out, used = [], set()
    by_x = sorted(range(len(words)), key=lambda i: (words[i]["top"], words[i]["x0"]))
    for i in by_x:
        if i in used:
            continue
        w = words[i]
        while w["text"].endswith("-"):
            h = max(w["bottom"] - w["top"], 1)
            nxt = [j for j in range(len(words)) if j not in used and j != i
                   and abs(words[j]["top"] - w["top"]) < h * 0.5 and 0 <= words[j]["x0"] - w["x1"] < h * 1.5]
            if not nxt:
                break
            j = min(nxt, key=lambda j: words[j]["x0"])
            used.add(j)
            o = words[j]
            w = dict(w, text=w["text"] + o["text"], x1=o["x1"], bottom=max(w["bottom"], o["bottom"]),
                     doubt=bool(w.get("doubt") or o.get("doubt")))
        used.add(i)
        out.append(w)
    return out


class InkCheck:
    """文字層的字不一定看得到（被 CAD 的白色遮罩蓋住）：把頁面畫成小圖，看字的位置有沒有墨水。"""
    DPI = 100

    def __init__(self, pdf_path, index):
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(str(pdf_path))
        try:
            img = doc[index].render(scale=self.DPI / 72, grayscale=True).to_numpy()
        finally:
            doc.close()
        self.img = img[..., 0] if img.ndim == 3 else img

    def visible(self, w):
        s = self.DPI / 72
        x0, x1 = int(w["x0"] * s), int(w["x1"] * s) + 1
        y0, y1 = int(w["top"] * s), int(w["bottom"] * s) + 1
        part = self.img[max(y0, 0):y1, max(x0, 0):x1]
        return part.size > 0 and (part < 128).mean() > 0.03


SIZE_RE = re.compile(r'^(?:\d+(?:-\d+)?(?:/\d+)?["”″]|\d+A|\d+mm)$')      # 管徑：1/4"、1-1/2"、15A、8mm
EP_GEN = re.compile(r"^(?=[^-]*[A-Za-z])(?=.*\d)[A-Za-z0-9]+(?:-[A-Z0-9]+){1,4}$")   # 終點（一般）：英數字 + 橫線（第一段可小寫：Nolabel01-SG-01）
TITLE_RE = re.compile(r"-V\d+$")
EP_OCR_OK = re.compile(r"^(?:[A-Z]{2}|Nolabel)\d{2}-[A-Z0-9]+-\d{2}$")   # OCR 讀到這種格式就不用核對
SRC_GEN = re.compile(r"^[A-Z][A-Za-z0-9]*(?:-[A-Za-z0-9.]+){3,}$")  # 來源（一般）：橫線分 4 段以上


def _size_before(w, words):
    """w 左邊緊鄰的是不是管徑（1/4" 之類）。"""
    h = max(w["bottom"] - w["top"], 1)
    return any(SIZE_RE.match(x["text"]) and abs(x["top"] - w["top"]) < h * 0.6
               and 0 <= w["x0"] - x["x1"] < h * 2.5 for x in words if x is not w)


def is_endpoint(w, words):
    """終點：已知格式（CH03-BG-01），或「管徑後面接的英數字橫線編號」（格式不一定）。"""
    t = w["text"]
    if EP_RE.match(t) or EP_OCR_OK.match(fix_nolabel(t)):  # Nolabel01-SG-01 也是固定寫法，前面管徑打錯（1/4nch）也要認得
        return True
    if TITLE_RE.search(t) or not EP_GEN.match(t):  # 圖上的大標題「機台編號-1-V1」不是終點
        return False
    return _size_before(w, words)


def is_source(w, words):
    t = w["text"]
    if t == PENDING or SRC_RE.match(t):
        return True
    return bool(SRC_GEN.match(t)) and not _size_before(w, words) and not EP_RE.match(t)


# 來源編號裡的氣體代號 → 圖上寫的氣體（比對過實際圖面；N2LP 有 PN2 也有 GN2，不列）
GAS_CODE = {"N2": "GN2", "GN2": "GN2", "O2": "GO2", "GO2": "GO2", "DA": "CDA", "CDA": "CDA", "NG": "NG",
            "AN2": "PN2", "PN2": "PN2", "AAAr": "PAr", "PAr": "PAr", "AHe": "PHe", "PHe": "PHe", "AO2": "PO2", "PO2": "PO2"}
_SRC_CODE = re.compile(r"^(?:[A-Z]{1,3}-)?[A-Z]\d-(?:\d-)?([A-Za-z0-9]+)-L[A-Z]?\d")


def gas_of_source(text):
    m = _SRC_CODE.match(text)
    return GAS_CODE.get(m[1]) if m else None


def left_headers(words, right):
    """圖面左邊每一組的「名稱 管徑」（EVAC 1/4"、O3 in 3/8"、LDS-1 1/4"）+ 正下方靠右對齊那行（來源，不限格式）。
    回傳 [(名稱的字, 來源的字, 這行的 top)]；沒有下一行的來源是空的。"""
    out = []
    for z in words:
        if not SIZE_RE.match(z["text"]) or z["x1"] > right * 0.35:
            continue
        h = max(z["bottom"] - z["top"], 1)
        line = [x for x in words if x is not z and abs(x["top"] - z["top"]) < h * 0.4]
        if any(0 <= x["x0"] - z["x1"] < h * 0.8 and not re.match(r"^\d+F\W?$", x["text"]) and not SIZE_RE.match(x["text"])
               for x in line):  # 2F、3F 樓層、後面那段管子的管徑（15A EP）不算
            continue  # 管徑後面緊接著字：是管材、閥件說明，不是左邊的標題
        name, edge = [], z["x0"]
        for x in sorted((x for x in line if x["x1"] <= z["x0"] + 1), key=lambda x: -x["x0"]):
            if edge - x["x1"] > h * 1.2:
                break
            name.insert(0, x)
            edge = x["x0"]
        if not name or not re.search(r"[A-Za-z]", name[0]["text"]) or any(SIZE_RE.match(x["text"]) for x in name):
            continue
        below = [x for x in words if h * 0.8 <= x["top"] - z["top"] <= h * 2.2 and x["x0"] < z["x1"]
                 and x["x1"] <= z["x1"] + h * 1.5]
        src = []
        if below:
            top = min(x["top"] for x in below)
            row = sorted((x for x in below if x["top"] - top < h * 0.4), key=lambda x: x["x0"])
            if abs(row[-1]["x1"] - z["x1"]) <= h * 1.5 and not any(SIZE_RE.match(x["text"]) for x in row):
                src = row
        out.append((name, src, z["top"]))
    return out


def _ocr_unsure(w, strict):
    """OCR 讀的字（有 doubt 欄位）不是已知格式 → 要核對。"""
    return "doubt" in w and (w["doubt"] or not strict.match(w["text"]))


def parse_page(page, pending_text, all_words=None, ink=None, hidden=None, orphans=None):
    """回傳 ([(氣體, 終點, 點位, 要核對的欄位 set)], 全部的字)。
    ink：InkCheck，給了就略過看不到的終點 / 來源，文字放進 hidden。
    orphans：給 list 就放找不到來源、沒採用的終點。"""
    if all_words is None:
        all_words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
    bottom, right = frame_limits(all_words, page)
    words = join_dash_split([w for w in all_words if w["top"] < bottom and w["x1"] < right and w.get("upright", True)])
    if ink is not None:
        keep = []
        for w in words:
            t = w["text"]
            if (is_endpoint(w, words) or is_source(w, words)) and not ink.visible(w):
                if hidden is not None:
                    hidden.append(t)
                continue
            keep.append(w)
        words = keep

    sources = []
    for w in words:
        if is_source(w, words):
            # 氣體名稱那一行：在來源正上方、左右範圍跟來源文字重疊（靠右對齊）
            cand = [x for x in words if x["x0"] >= w["x0"] - 60 and x["x1"] <= w["x1"] + 10
                    and GAS_ABOVE[0] <= w["top"] - x["top"] <= GAS_ABOVE[1]
                    and x["bottom"] - x["top"] > (w["bottom"] - w["top"]) * 0.6]  # 圖框側邊直書的小字（Binding Line）不算
            hint = gas_of_source(w["text"])
            if not cand:
                if not SRC_RE.match(w["text"]):
                    continue
                # 認不出上面的氣體名稱：來源還是要留著，不然後面的終點會歸到上一組
                sources.append({"gas": hint or "?", "point": w["text"], "y": w["top"] - (w["bottom"] - w["top"]) * 1.3,
                                "doubt": {"系統名稱"} | ({"點位"} if w.get("doubt") else set())})
                continue
            line_top = max(x["top"] for x in cand)
            line = sorted([x for x in cand if abs(x["top"] - line_top) < 3], key=lambda x: x["x0"])
            if SIZE_RE.match(line[0]["text"]) or (not SRC_RE.match(w["text"]) and w["text"] != PENDING
                                                  and not any(SIZE_RE.match(x["text"]) for x in line)):
                continue  # 上一行不是「氣體 管徑」：一般格式的來源要有這行才算
            point = pending_text if w["text"] == PENDING else w["text"]
            gas = line[0]
            doubt = set()
            if hint and gas["text"] == hint:
                pass  # 跟來源編號裡的代號一致
            elif hint and "doubt" in gas:  # OCR 讀的跟代號不一致：用代號；讀到的字開頭就是它（後面黏到符號）的不用核對
                if not gas["text"].startswith(hint):
                    doubt.add("系統名稱")
                gas = dict(gas, text=hint)
            elif hint or gas.get("doubt") or not GAS_RE.match(gas["text"]):
                doubt.add("系統名稱")
            if w["text"] != PENDING and _ocr_unsure(w, SRC_RE) or w.get("doubt"):
                doubt.add("點位")
            sources.append({"gas": gas["text"], "point": point, "y": line_top, "doubt": doubt})
    # 來源不是已知格式的（VB…-S1、LDS-1、O ZONE…）：照左邊「名稱 管徑 / 下一行來源」的排法補
    known = [s["y"] for s in sources]
    left_src = set()  # 左邊的來源有時寫得跟終點一樣（Gas Box：左右都是 CH06-LDS-01），不能再當成終點算一次
    for name, src, y in left_headers(words, right):
        left_src.update(id(x) for x in src)
        if any(abs(y - k) < 5 for k in known):
            continue
        doubt = set()
        if any("doubt" in x for x in name) and (any(x["doubt"] for x in name) or not GAS_RE.match(name[0]["text"])):
            doubt.add("系統名稱")
        # 沒寫來源、沒寫完（R1-DA-L40-）、或 OCR 讀的（格式不固定，沒辦法檢查）
        if not src or src[-1]["text"].endswith("-") or any("doubt" in x for x in src):
            doubt.add("點位")
        sources.append({"gas": " ".join(x["text"] for x in name), "point": " ".join(x["text"] for x in src),
                        "y": y, "doubt": doubt})
    sources.sort(key=lambda s: s["y"])

    result = []
    for w in sorted((w for w in words if id(w) not in left_src and is_endpoint(w, words)), key=lambda w: (w["top"], w["x0"])):
        owner = [s for s in sources if s["y"] <= w["top"] + EP_TOL]
        if owner:
            s = owner[-1]
            doubt = set(s["doubt"]) | ({"TPOC"} if _ocr_unsure(w, EP_OCR_OK) else set())
            result.append((s["gas"], fix_nolabel(w["text"]), s["point"], doubt))
        elif orphans is not None:
            orphans.append(w["text"])
    return result, all_words


LOOSE_EP = re.compile(r"^[A-Za-z0-9]{3,5}-[A-Za-z0-9]{1,5}-[A-Za-z0-9]{1,3}$")
LOOSE_SRC = re.compile(r"^[A-Za-z0-9]{1,3}-\S+-[A-Za-z0-9]{2,4}-\S+$")


INNER_EP = re.compile(r"[A-Za-z]{2}\d{2}-[A-Za-z0-9]{2,5}-\d{2}")   # 字裡面藏著像終點的


def near_misses(page, words, ocr=True):
    """OCR 讀到「像終點 / 來源、但格式不符」的字：可能是認錯字而漏掉的，列出來給人看圖確認。"""
    bottom, right = frame_limits(words, page)
    out = []
    for w in words:
        t = w["text"]
        if w["top"] < bottom and w["x1"] < right and w.get("upright", True) \
                and (INNER_EP.search(t) or ocr and (LOOSE_EP.match(t) or LOOSE_SRC.match(t))) \
                and not (EP_OCR_OK.match(t) or SRC_RE.match(t) or is_endpoint(w, words)):
            out.append(t)
    return out


def _collect_words(texts):
    try:
        word_bank.collect(list(texts))
    except Exception:  # noqa  單字庫有問題也不影響讀圖
        pass


def parse_pdf(path, pending_text, log=None, warnings=None):
    """回傳 (rows, eq, machine, 用 OCR 的頁碼)。rows：(氣體, 終點, 點位, 要核對的欄位, 是否 OCR)。"""
    rows, eq, machine, ocr_pages, eq_doubt = [], "", "", [], False
    with pdfplumber.open(path) as pdf:
        for i, page in enumerate(pdf.pages):
            hidden, orphans = [], []
            items, words = parse_page(page, pending_text, ink=InkCheck(path, i), hidden=hidden, orphans=orphans)
            _collect_words(w["text"] for w in words)  # 文字層的字是確定對的 → 收進單字庫
            if warnings is not None:
                for t in near_misses(page, words, ocr=False):
                    warnings.append(f"{Path(path).name} 第 {i + 1} 頁：「{t}」像終點，但格式不符沒採用，請看圖確認是否漏掉")
                for t in hidden:
                    warnings.append(f"{Path(path).name} 第 {i + 1} 頁：「{t}」在圖上看不到（被遮住），已略過")
            used_ocr = False
            if not items and not any("點料表" in w["text"] for w in words):
                # 沒抓到東西又不是點料表 → 可能字是線條 / 圖片，改用 OCR
                if log:
                    log(f"{Path(path).name} 第 {i + 1} 頁沒有文字，OCR 中…")
                owords, opage = ocr_page(path, i, (lambda t, i=i: log(f"{Path(path).name} 第 {i + 1} 頁{t}")) if log else None)
                if not any("點料" in w["text"] for w in owords):
                    orphans = []
                    items, words = parse_page(opage, pending_text, owords, orphans=orphans)
                    used_ocr = bool(items)
                    if used_ocr:
                        ocr_pages.append(i + 1)
                    if warnings is not None:
                        for w in owords:
                            if w.get("bank_from"):
                                warnings.append(f"{Path(path).name} 第 {i + 1} 頁：照單字庫改字：{w['bank_from']} → {w['text']}")
                        for t in near_misses(opage, owords):
                            warnings.append(f"{Path(path).name} 第 {i + 1} 頁：OCR 讀到「{t}」，格式不符沒採用，請看圖確認是否漏掉")
                        if not items:
                            warnings.append(f"{Path(path).name} 第 {i + 1} 頁：沒有文字，OCR 也沒抓到資料")
            if not eq:
                eq, eq_doubt = find_eq(words)
            machine = machine or find_machine_pos(words)
            rows.extend((g, e, p, d, used_ocr) for g, e, p, d in items)
            if warnings is not None:
                where = f"{Path(path).name} 第 {i + 1} 頁"
                if orphans:
                    warnings.append(f"{where}：這些終點找不到來源，沒有採用：{'、'.join(orphans)}")
                blank = [e for g, e, p, d in items if not p]
                if blank:
                    warnings.append(f"{where}：{len(blank)} 筆圖上沒寫來源，點位留空（{'、'.join(sorted(set(blank)))}）")
                odd = sorted({(g, p) for g, e, p, d in items if gas_of_source(p) not in (None, g)})
                for g, p in odd:
                    warnings.append(f"{where}：氣體寫「{g}」，但來源「{p}」的代號是 {gas_of_source(p)}，請看圖確認")
                for g, e, p, d in items:
                    if p.endswith("-"):
                        warnings.append(f"{where}：{e} 的來源「{p}」圖上沒寫完，請補上")
    if eq and eq_doubt:
        eq = (eq, True)  # 要核對：OCR 讀的或格式怪
    return rows, eq, machine, ocr_pages


# ============================ Excel 版單線圖（SG） ============================
# 一張工作表並排好幾欄（SG_P1、P2…，每欄最下面有「版本:」）。每欄第一行：
#   來源（VB0103DU_100n0-S1、A1-CHF3-L40-m.5-01-15(90m0)）→ 下一列同一格 = 氣體（CO、CHF3）
#   之後同一欄裡的終點（CH06-SG-10）都屬於這個來源，直到下一個來源；SPARE 跳過。
#   沒有來源、直接寫氣體的（Exhaust → SEX(酸排)）：點位留空、標要核對。
# 機台編號 = 「TOOL ID」右邊那格；機台柱位 = 「柱位:」右邊那格。

_NOLABEL = re.compile(r"^N[o0][lI1|]abe[lI1|](?=\d)", re.IGNORECASE)


def fix_nolabel(t):
    """沒有標籤的機台終點寫「Nolabel01-SG-01」（小寫 l）；圖面常寫成 NolabeI / Nolabe1 → 改回 Nolabel。"""
    return _NOLABEL.sub("Nolabel", t)


XLSX_EP = re.compile(r"^(?=.*\d)[A-Za-z0-9]+-[A-Z0-9]+-\d{2}$")   # Excel 的終點（含 Nolabel01-SG-01 這種）
XLSX_SRC = re.compile(r"^(?=.*\d)[A-Za-z0-9]+[-_][A-Za-z0-9_.\-()]+$")
LEVEL_RE = re.compile(r"^L\d+$")
_CHLORINE = {"Cl2", "HCl", "ClF3", "BCl3", "SiCl4", "SiHCl3", "SiH2Cl2", "SiH3Cl", "TiCl4", "CCl4", "CHCl3", "NCl3", "WCl6"}


def fix_gas(name):
    """含氯的氣體，氯的小寫 l 常被寫成大寫 I / 1（CIF3、CI2、HCI）→ 改回 l。只改 _CHLORINE 裡有的。"""
    def one(t):
        r = re.sub(r"C[I1|]", "Cl", t)
        return r if r in _CHLORINE else t
    return " ".join(one(t) for t in name.split(" "))


def _cell_text(v):
    return "" if v is None else str(v).strip()


def parse_xlsx(path, pending_text):
    """回傳跟 parse_pdf 一樣：(rows, eq, machine, [])。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows, eq, machine = [], "", ""
    try:
        for ws in wb.worksheets:
            grid = {}
            for row in ws.iter_rows():
                for c in row:
                    t = _cell_text(getattr(c, "value", None))
                    if t:
                        grid[(c.row, c.column)] = t
            if not grid:
                continue
            _collect_words(grid.values())  # Excel 的字是原字 → 收進單字庫

            def right_of(r, c):
                for cc in range(c + 1, c + 12):
                    if grid.get((r, cc)):
                        return grid[(r, cc)]
                return ""

            # 切欄：每欄頂部「柱位:」的左邊一格、底部「版本:」那格（有的欄沒有「版本:」）
            starts, foot, head = [], None, 0
            for (r, c), t in grid.items():
                t2 = t.replace("：", ":").replace(" ", "")
                if t2 == "版本:":
                    starts.append(c)
                if t2 in ("版本:", "TOOLID", "工程名稱"):
                    foot = r if foot is None else min(foot, r)
                if t2.upper() == "TOOLID" and not eq:
                    eq = right_of(r, c)
                elif t2.startswith("柱位:"):
                    starts.append(max(c - 1, 1))
                    head = max(head, r)
                    if not machine:
                        machine = t.replace("：", ":").split(":", 1)[1].strip() or right_of(r, c)
            if not starts:
                continue
            merged = []
            for c in sorted(set(starts)):
                if not merged or c - merged[-1] > 2:  # 同一欄的「柱位:」跟「版本:」差一格
                    merged.append(c)
            starts = merged
            maxc = max(c for _, c in grid)
            last = (foot or max(r for r, _ in grid)) - 1
            for i, c0 in enumerate(starts):
                c1 = starts[i + 1] - 1 if i + 1 < len(starts) else maxc
                blocks = []  # [列, 氣體, 來源 or None]
                for r in range(head + 1, last + 1):
                    t = grid.get((r, c0), "")
                    if not t or LEVEL_RE.match(t) or SIZE_RE.match(t):
                        continue
                    if t == PENDING or XLSX_SRC.match(t):
                        blocks.append([r, None, t])
                    elif blocks and blocks[-1][1] is None and blocks[-1][0] == r - 1:
                        blocks[-1][1] = t                       # 來源下一列：氣體
                    elif blocks and blocks[-1][2] is None and blocks[-1][0] == r - 1:
                        blocks[-1][1], blocks[-1][0] = t, r     # Exhaust → SEX(酸排)：用下面那個
                    else:
                        blocks.append([r, t, None])             # 沒有來源的一組（先當作氣體）
                for r in range(head + 1, last + 1):
                    for c in range(c0 + 1, c1 + 1):
                        t = grid.get((r, c), "")
                        if not XLSX_EP.match(t):
                            continue
                        owner = [b for b in blocks if b[0] <= r] or [b for b in blocks if b[0] <= r + 1]
                        if not owner:
                            continue
                        b_row, gas, src = owner[-1]
                        doubt = set()  # Excel 的字是原字，Nolabel… 這種也是對的，不用標
                        if not gas:
                            gas, doubt = "?", {"系統名稱"}
                        if src is None:
                            point = ""
                            doubt.add("點位")
                        else:
                            point = pending_text if src == PENDING else src
                        rows.append((gas, fix_nolabel(t), point, doubt, False))
    finally:
        wb.close()
    eq = eq if EQ_RE.match(eq or "") else ((eq, True) if eq else "")
    return rows, eq, machine, []


def build_table(paths, opt, log=None, marks=None, warnings=None):
    """marks：給 list 就依序放每列的 (是否 OCR, 要核對的欄位名稱 set)；warnings：給 list 就放提醒文字。"""
    counter, table = {}, []
    for p in paths:
        if Path(p).suffix.lower() in (".xlsx", ".xlsm"):
            rows, eq, machine, _ = parse_xlsx(p, opt["pending"])
            if not rows and warnings is not None:
                warnings.append(f"{Path(p).name}：Excel 裡沒找到單線圖資料（要有「版本:」欄位與終點編號）")
        else:
            rows, eq, machine, _ = parse_pdf(p, opt["pending"], log, warnings)
        eq_doubt = isinstance(eq, tuple)
        if eq_doubt:
            eq = eq[0]
        if rows and warnings is not None:
            if not eq:
                warnings.append(f"{Path(p).name}：找不到機台編號（EQ），TPOC 沒有加機台編號，請手動補上")
            elif eq_doubt:
                warnings.append(f"{Path(p).name}：機台編號讀成「{eq}」，請確認")
        for gas, ep, point, doubt, ocr in rows:
            gas = fix_gas(gas)  # 先改名再編號：CIF3 跟 ClF3 算同一種
            n = counter.get(gas, 0)
            counter[gas] = n + 1
            tpoc = f"{eq}-{ep}" if eq else ep  # TPOC 固定加機台編號
            if not eq or eq_doubt:
                doubt = set(doubt) | {"TPOC"}
            pos = machine if opt["machine"] else ""
            table.append([(gas, n + 1), tpoc, point, pos, opt["vendor_work"], opt["vendor_pipe"], opt["qty"]])
            if marks is not None:
                marks.append((ocr, doubt))
    # 系統名稱：同一種氣體有兩筆以上 → PN2(1)、PN2(2)…（從 1 開始）；只有一筆 → PN2
    for r in table:
        gas, k = r[0]
        r[0] = gas if counter[gas] == 1 else f"{gas}({k})"
    return table


def save_xlsx(table, out_path):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = "資料輸入"
    ws.append(["項次"] + COLUMNS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for i, r in enumerate(table, 1):
        ws.append([i] + r)
    for col, w in zip("ABCDEFGH", [6, 12, 22, 26, 10, 20, 22, 6]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(out_path)


# ============================ 精靈視窗 ============================

STEPS = ["選擇 PDF", "設定", "檢查結果", "輸出"]

# 配色
BG = "#F3F5F9"        # 視窗底色
CARD = "#FFFFFF"      # 卡片
LINE = "#E3E7EE"      # 分隔線 / 邊框
TEXT = "#1F2937"      # 主要文字
SUB = "#6B7280"       # 次要文字
PRI = "#2563EB"       # 主色
PRI_D = "#1D4ED8"     # 主色（按下）
OK = "#16A34A"        # 完成
WARN = "#DC2626"      # 警告
STRIPE = "#F8FAFC"    # 表格斑馬紋


def pick_font(root):
    fams = set(tkfont.families(root))
    for f in ("Microsoft JhengHei UI", "Microsoft JhengHei", "Noto Sans CJK TC", "Noto Sans TC", "PingFang TC"):
        if f in fams:
            return f
    return "TkDefaultFont"


class Wizard(UpdateMixin, _TkBase):
    def __init__(self, initial=()):
        try:
            super().__init__()
        except RuntimeError:  # tkdnd 載入失敗 → 不支援拖放
            tk.Tk.__init__(self)
            global DND_FILES
            DND_FILES = None
        self.title(f"{APP_TITLE}  v{VERSION_TEXT}")
        self.busy = False
        import sys
        ico = Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / "pdf2label.ico"
        if ico.exists():
            try:
                self.iconbitmap(default=str(ico))
            except tk.TclError:
                pass
        self.geometry("1040x680")
        self.minsize(880, 560)
        self.configure(bg=BG)
        self.paths, self.table, self.step = [], [], 0
        self.marks, self.warns = [], []

        self.v_qty = tk.IntVar(value=4)
        self.v_machine = tk.BooleanVar(value=False)
        # 自動回報：1 開、0 關、2 還沒問過（第一次有問題時問）
        self.v_report = tk.IntVar(value={True: 1, False: 0}.get(load_settings().get("auto_report"), 2))
        self.v_pending = tk.StringVar(value="待排點")
        self.v_work = tk.StringVar(value="施作廠商：錸恩帕斯")
        self.v_pipe = tk.StringVar(value="管材廠商：NEW BEST")

        self._styles()

        # ---- 頂部：標題 + 步驟 ----
        top = tk.Frame(self, bg=CARD, highlightthickness=0)
        top.pack(fill="x")
        tk.Label(top, text=APP_TITLE, bg=CARD, fg=TEXT, font=(self.f, 15, "bold")).pack(side="left", padx=24, pady=16)
        self.stepper = tk.Canvas(top, height=56, width=520, bg=CARD, highlightthickness=0)
        self.stepper.pack(side="right", padx=24)
        tk.Frame(self, bg=LINE, height=1).pack(fill="x")

        # ---- 內容卡片 ----
        wrap = tk.Frame(self, bg=BG)
        wrap.pack(fill="both", expand=True, padx=24, pady=18)
        self.card = tk.Frame(wrap, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        self.card.pack(fill="both", expand=True)
        self.body = tk.Frame(self.card, bg=CARD)
        self.body.pack(fill="both", expand=True, padx=28, pady=22)
        self.pages = [self.page_files(), self.page_options(), self.page_review(), self.page_output()]

        # ---- 底部導覽 ----
        nav = tk.Frame(self, bg=BG)
        nav.pack(fill="x", padx=24, pady=(0, 18))
        self.btn_next = ttk.Button(nav, text="下一步", style="Pri.TButton", command=self.next)
        self.btn_next.pack(side="right")
        self.btn_back = ttk.Button(nav, text="上一步", style="Sec.TButton", command=self.back)
        self.btn_back.pack(side="right", padx=10)
        self.lbl_status = tk.Label(nav, text="", bg=BG, fg=SUB, font=(self.f, 10))
        self.lbl_status.pack(side="left")
        ttk.Button(nav, text="檢查更新", style="Sec.TButton", command=self.check_update_now).pack(side="right", padx=(0, 10))

        self.go(0)
        self.init_updates()
        self.enable_drop(self)
        self.add_paths(initial)

    def enable_drop(self, w):
        if not DND_FILES:
            return
        try:
            w.drop_target_register(DND_FILES)
            w.dnd_bind("<<Drop>>", self.on_drop)
        except Exception:  # noqa
            return
        for c in w.winfo_children():
            self.enable_drop(c)

    def on_drop(self, event):
        self.add_paths(self.tk.splitlist(event.data))
        if self.step != 0:
            self.go(0)
        return event.action

    def add_paths(self, items):
        for s in items:
            p = Path(s)
            if p.is_dir():
                # 資料夾：PDF 全部；Excel 只拿檔名有 P&ID 的（避免把產生出來的標籤檔、資料輸入檔也加進來）
                cand = sorted(p.glob("*.pdf")) + sorted(x for x in p.glob("*.xlsx") if "P&ID" in x.name.upper())
            else:
                cand = [p] if p.suffix.lower() in (".pdf", ".xlsx") and p.is_file() else []
            for q in cand:
                if q not in self.paths:
                    self.paths.append(q)
        self.refresh_files()

    # ---------------- 樣式 ----------------
    def _styles(self):
        self.f = pick_font(self)
        st = ttk.Style(self)
        st.theme_use("clam")
        base = (self.f, 10)
        st.configure(".", font=base, background=CARD, foreground=TEXT)
        st.configure("Pri.TButton", background=PRI, foreground="white", borderwidth=0,
                     focusthickness=0, padding=(22, 9), font=(self.f, 10, "bold"))
        st.map("Pri.TButton", background=[("disabled", "#93B4F5"), ("pressed", PRI_D), ("active", PRI_D)],
               foreground=[("disabled", "white")])
        st.configure("Sec.TButton", background=CARD, foreground=TEXT, bordercolor=LINE, borderwidth=1,
                     focusthickness=0, padding=(18, 8), lightcolor=CARD, darkcolor=CARD)
        st.map("Sec.TButton", background=[("active", "#EEF2F7"), ("pressed", "#E2E8F0")],
               foreground=[("disabled", "#B6BCC6")])
        st.configure("Big.TButton", background=PRI, foreground="white", borderwidth=0,
                     padding=(18, 14), font=(self.f, 11, "bold"))
        st.map("Big.TButton", background=[("pressed", PRI_D), ("active", PRI_D)])
        st.configure("BigSec.TButton", background=CARD, foreground=PRI, bordercolor=PRI, borderwidth=1,
                     padding=(18, 13), font=(self.f, 11, "bold"), lightcolor=CARD, darkcolor=CARD)
        st.map("BigSec.TButton", background=[("active", "#EFF4FF"), ("pressed", "#DBE6FE")])
        st.configure("TCheckbutton", background=CARD, foreground=TEXT, font=base)
        st.map("TCheckbutton", background=[("active", CARD)])
        st.configure("TEntry", fieldbackground="white", bordercolor=LINE, lightcolor=LINE, darkcolor=LINE, padding=6)
        st.map("TEntry", bordercolor=[("focus", PRI)], lightcolor=[("focus", PRI)])
        st.configure("TSpinbox", fieldbackground="white", bordercolor=LINE, lightcolor=LINE, darkcolor=LINE,
                     padding=5, arrowsize=12)
        st.configure("Treeview", background="white", fieldbackground="white", foreground=TEXT,
                     rowheight=30, bordercolor=LINE, borderwidth=0, font=base)
        st.map("Treeview", background=[("selected", "#DBE6FE")], foreground=[("selected", TEXT)])
        st.configure("Treeview.Heading", background="#F1F4F9", foreground=SUB, relief="flat",
                     font=(self.f, 10, "bold"), padding=(6, 7), bordercolor=LINE)
        st.map("Treeview.Heading", background=[("active", "#E8EDF5")])
        st.configure("Vertical.TScrollbar", background="#D5DBE5", troughcolor="white", bordercolor="white",
                     arrowcolor=SUB, lightcolor="#D5DBE5", darkcolor="#D5DBE5")

    def title_block(self, parent, title, sub):
        tk.Label(parent, text=title, bg=CARD, fg=TEXT, font=(self.f, 16, "bold")).pack(anchor="w")
        tk.Label(parent, text=sub, bg=CARD, fg=SUB, font=(self.f, 10)).pack(anchor="w", pady=(4, 16))

    def draw_stepper(self):
        c = self.stepper
        c.delete("all")
        n, gap, r, y = len(STEPS), 130, 13, 20
        x0 = 520 - gap * (n - 1) - 50
        for i, name in enumerate(STEPS):
            x = x0 + i * gap
            if i < n - 1:
                c.create_line(x + r + 4, y, x + gap - r - 4, y, fill=OK if i < self.step else LINE, width=2)
            if i < self.step:
                c.create_oval(x - r, y - r, x + r, y + r, fill=OK, outline=OK)
                c.create_text(x, y, text="✓", fill="white", font=(self.f, 10, "bold"))
                col = TEXT
            elif i == self.step:
                c.create_oval(x - r, y - r, x + r, y + r, fill=PRI, outline=PRI)
                c.create_text(x, y, text=str(i + 1), fill="white", font=(self.f, 10, "bold"))
                col = PRI
            else:
                c.create_oval(x - r, y - r, x + r, y + r, fill=CARD, outline="#C9D0DB", width=2)
                c.create_text(x, y, text=str(i + 1), fill=SUB, font=(self.f, 10))
                col = SUB
            c.create_text(x, y + r + 12, text=name, fill=col,
                          font=(self.f, 9, "bold" if i == self.step else "normal"))

    # ---------------- 頁面 ----------------
    def page_files(self):
        f = tk.Frame(self.body, bg=CARD)
        self.title_block(f, "選擇要讀取的單線圖", "PDF 或 Excel 版單線圖都可以，可以一次加入多份；系統名稱會照清單順序跨檔案接續編號。")
        row = tk.Frame(f, bg=CARD)
        row.pack(fill="x", pady=(0, 10))
        ttk.Button(row, text="＋ 加入檔案", style="Pri.TButton", command=self.pick).pack(side="left")
        ttk.Button(row, text="移除", style="Sec.TButton", command=self.remove_file).pack(side="left", padx=(10, 0))
        ttk.Button(row, text="↑ 上移", style="Sec.TButton", command=lambda: self.move_file(-1)).pack(side="left", padx=(10, 0))
        ttk.Button(row, text="↓ 下移", style="Sec.TButton", command=lambda: self.move_file(1)).pack(side="left", padx=(10, 0))

        box = tk.Frame(f, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        box.pack(fill="both", expand=True)
        self.ftree = ttk.Treeview(box, columns=("name", "dir"), show="headings", selectmode="extended")
        self.ftree.heading("name", text="檔名")
        self.ftree.heading("dir", text="位置")
        self.ftree.column("name", width=280)
        self.ftree.column("dir", width=520)
        self.ftree.tag_configure("odd", background=STRIPE)
        self.ftree.pack(fill="both", expand=True)
        self.empty_hint = tk.Label(box, text="尚未加入檔案\n把 PDF / Excel 單線圖拖進來，或點「＋ 加入檔案」", bg="white", fg="#A0A7B4",
                                   font=(self.f, 11), justify="center")
        return f

    def page_options(self):
        f = tk.Frame(self.body, bg=CARD)
        self.title_block(f, "設定要填入的內容", "這些值會套用到每一筆資料，下一步還可以逐筆修改。")
        g = tk.Frame(f, bg=CARD)
        g.pack(anchor="w")

        def lab(r, text):
            tk.Label(g, text=text, bg=CARD, fg=SUB, font=(self.f, 10)).grid(row=r, column=0, sticky="w", pady=8, padx=(0, 18))

        lab(0, "數量（每筆幾張）")
        ttk.Spinbox(g, from_=0, to=99, width=6, textvariable=self.v_qty).grid(row=0, column=1, sticky="w")
        lab(1, "施作廠商")
        ttk.Entry(g, width=34, textvariable=self.v_work).grid(row=1, column=1, sticky="w")
        lab(2, "管材廠商")
        ttk.Entry(g, width=34, textvariable=self.v_pipe).grid(row=2, column=1, sticky="w")
        lab(3, "「待排點」的點位填")
        ttk.Entry(g, width=16, textvariable=self.v_pending).grid(row=3, column=1, sticky="w")
        tk.Frame(g, bg=LINE, height=1).grid(row=4, column=0, columnspan=2, sticky="ew", pady=14)
        ttk.Checkbutton(g, text="機台位置填 PDF 上的「機台柱位」（例：10/r）",
                        variable=self.v_machine).grid(row=5, column=0, columnspan=2, sticky="w", pady=6)
        tk.Label(g, text="TPOC 固定加機台編號（例：機台編號-CH03-BG-01）", bg=CARD, fg=SUB,
                 font=(self.f, 9)).grid(row=6, column=0, columnspan=2, sticky="w", pady=(10, 0))
        if report.enabled():
            ttk.Checkbutton(g, text="有問題自動回報（內容和圖面會加密，只有維護的人打得開）", variable=self.v_report,
                            command=self.toggle_report).grid(row=7, column=0, columnspan=2, sticky="w", pady=(14, 0))
        return f

    def page_review(self):
        f = tk.Frame(self.body, bg=CARD)
        hdr = tk.Frame(f, bg=CARD)
        hdr.pack(fill="x")
        left = tk.Frame(hdr, bg=CARD)
        left.pack(side="left")
        self.title_block(left, "檢查結果", "雙擊儲存格可修改；選取後按「刪除選取列」。")
        ttk.Button(hdr, text="刪除選取列", style="Sec.TButton", command=self.delete_rows).pack(side="right", anchor="n")
        box = tk.Frame(f, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        box.pack(fill="both", expand=True)
        cols = ["#"] + COLUMNS
        self.tree = ttk.Treeview(box, columns=cols, show="headings", selectmode="extended")
        for c, w in zip(cols, [44, 90, 170, 190, 80, 150, 160, 56]):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=w, anchor="center" if c in ("#", "數量") else "w")
        self.tree.tag_configure("odd", background=STRIPE)
        self.tree.tag_configure("ocr", background="#FEF3C7")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", self.edit_cell)
        return f

    def page_output(self):
        f = tk.Frame(self.body, bg=CARD)
        self.title_block(f, "輸出", "選擇要怎麼把資料放進標籤檔。")
        stats = tk.Frame(f, bg=CARD)
        stats.pack(anchor="w", pady=(0, 18))
        self.stat_rows = self.stat(stats, "筆數")
        self.stat_qty = self.stat(stats, "標籤張數")
        self.lbl_warn = tk.Label(f, text="", bg=CARD, fg=WARN, font=(self.f, 10))
        self.lbl_warn.pack(anchor="w", pady=(0, 14))

        for btn_text, style, cmd, desc in (
                ("產生標籤檔", "Big.TButton", self.make_label, "用內建範本做好標籤檔（含 QR），存在 PDF 旁邊並打開。"),
                ("填入現有標籤檔…", "BigSec.TButton", self.to_xlsm, "選一個標籤檔，只把資料填進「資料輸入」頁。"),
                ("複製到剪貼簿", "BigSec.TButton", self.copy, "到 Excel「資料輸入」頁點 B2，按 Ctrl+V 貼上。")):
            r = tk.Frame(f, bg=CARD)
            r.pack(anchor="w", pady=6, fill="x")
            ttk.Button(r, text=btn_text, style=style, width=16, command=cmd).pack(side="left")
            tk.Label(r, text=desc, bg=CARD, fg=SUB, font=(self.f, 10)).pack(side="left", padx=16)
        return f

    def stat(self, parent, label):
        box = tk.Frame(parent, bg="#F6F8FC", highlightbackground=LINE, highlightthickness=1)
        box.pack(side="left", padx=(0, 14))
        v = tk.Label(box, text="0", bg="#F6F8FC", fg=TEXT, font=(self.f, 22, "bold"))
        v.pack(anchor="w", padx=20, pady=(12, 0))
        tk.Label(box, text=label, bg="#F6F8FC", fg=SUB, font=(self.f, 9)).pack(anchor="w", padx=20, pady=(0, 12))
        return v

    # ---------------- 導覽 ----------------
    def go(self, i):
        for p in self.pages:
            p.pack_forget()
        self.pages[i].pack(fill="both", expand=True)
        self.step = i
        self.draw_stepper()
        self.btn_back.configure(state="normal" if i > 0 else "disabled")
        self.btn_next.configure(text="完成" if i == len(STEPS) - 1 else "下一步", state="normal")
        if i == 3:
            total = sum(int(r[6] or 0) for r in self.table)
            self.stat_rows.configure(text=str(len(self.table)))
            self.stat_qty.configure(text=str(total))
            self.lbl_warn.configure(text=f"超過 100 張時，按標籤檔的按鈕會自動新增頁面（共 {(total + 9) // 10} 頁）。" if total > 100 else "", fg=SUB)

    def next(self):
        if self.step == 0:
            if not self.paths:
                messagebox.showwarning(APP_TITLE, "請先加入 PDF。")
                return
            self.go(1)
        elif self.step == 1:
            self.read_pdfs()
        elif self.step == 2:
            if not self.table:
                messagebox.showwarning(APP_TITLE, "沒有資料可以輸出。")
                return
            self.go(3)
        else:
            self.destroy()

    def back(self):
        if self.step > 0:
            self.go(self.step - 1)

    # ---------------- 檔案 ----------------
    def pick(self):
        self.add_paths(filedialog.askopenfilenames(title="選擇單線圖", filetypes=[("單線圖", "*.pdf;*.xlsx"), ("PDF", "*.pdf"), ("Excel", "*.xlsx")]))

    def remove_file(self):
        for i in sorted((int(x) for x in self.ftree.selection()), reverse=True):
            del self.paths[i]
        self.refresh_files()

    def move_file(self, d):
        sel = self.ftree.selection()
        if len(sel) != 1:
            return
        i = int(sel[0])
        j = i + d
        if 0 <= j < len(self.paths):
            self.paths[i], self.paths[j] = self.paths[j], self.paths[i]
            self.refresh_files()
            self.ftree.selection_set(str(j))

    def refresh_files(self):
        self.ftree.delete(*self.ftree.get_children())
        for i, p in enumerate(self.paths):
            self.ftree.insert("", "end", iid=str(i), values=(p.name, str(p.parent)), tags=("odd",) if i % 2 else ())
        if self.paths:
            self.empty_hint.place_forget()
        else:
            self.empty_hint.place(relx=0.5, rely=0.5, anchor="center")
        self.lbl_status.configure(text=f"已加入 {len(self.paths)} 份 PDF" if self.paths else "")

    # ---------------- 讀取 ----------------
    def options(self):
        try:
            qty = int(self.v_qty.get())
        except (tk.TclError, ValueError):
            qty = 4
        return {"qty": qty, "machine": self.v_machine.get(),
                "pending": self.v_pending.get(), "vendor_work": self.v_work.get(),
                "vendor_pipe": self.v_pipe.get()}

    def read_pdfs(self):
        self.busy = True
        self.btn_next.configure(state="disabled", text="讀取中…")
        self.btn_back.configure(state="disabled")
        self.lbl_status.configure(text="正在讀取 PDF，請稍候…")
        opt, paths = self.options(), list(self.paths)
        self._result = None

        self._log = None
        self.marks, self.warns = [], []

        def work():
            try:
                self._result = (build_table(paths, opt, log=lambda s: setattr(self, "_log", s),
                                            marks=self.marks, warnings=self.warns), None)
            except Exception as e:  # noqa
                import traceback
                e.trace = traceback.format_exc()
                self._result = (None, e)

        threading.Thread(target=work, daemon=True).start()
        self.after(100, self.poll)

    def poll(self):
        if self._log:
            self.lbl_status.configure(text=self._log)
            self._log = None
        if self._result is None:
            self.after(100, self.poll)
        else:
            self.read_done(*self._result)

    def read_done(self, table, err):
        self.busy = False
        self.lbl_status.configure(text="")
        if err:
            self.go(1)
            messagebox.showerror(APP_TITLE, f"讀取失敗：\n{err}")
            if report.needs_report(err):
                self.report_problem("讀圖失敗", self.paths, err)
            return
        self.table = table
        self.refresh_tree()
        self.go(2)
        if not table:
            messagebox.showwarning(APP_TITLE, "沒有抓到任何終點，請確認 PDF 是否為單線圖。")
        n_ocr = sum(1 for o, _ in self.marks if o)
        if n_ocr or self.warns:
            text = f"有 {n_ocr} 筆是用 OCR 讀的（黃底），請對照圖面檢查。" if n_ocr else ""
            if self.warns:
                text += "\n\n" + "\n".join(self.warns[:15]) + ("\n…" if len(self.warns) > 15 else "")
            messagebox.showwarning(APP_TITLE, text.strip())
        bad = report.problem_warnings(self.warns)
        files = [p for p in self.paths if any(w.startswith(p.name) for w in bad)] if table else list(self.paths)
        if files:
            self.report_problem("圖讀不出來" if not table else "圖有部分讀不出來", files)

    # ---------------- 自動回報 ----------------
    def report_problem(self, kind, files, error=None):
        """在背景送出加密的回報。第一次先問；關掉了、從原始碼跑、同一個問題送過了都不送。送不出去只在狀態列說一聲。"""
        import os
        import time
        if not report.enabled() or self.v_report.get() == 0 or \
                not (updater.can_auto_update() or os.environ.get("PDF2LABEL_REPORT_TEST")):
            return
        if self.v_report.get() == 2:  # 還沒問過
            ok = messagebox.askyesno(APP_TITLE, "要把這個問題自動回報給維護的人嗎？以後有問題也會自動送。\n\n"
                                     "・會送出：錯誤內容、讀到的資料、這份圖面檔、電腦名稱\n"
                                     "・送之前會先加密，只有維護的人打得開\n"
                                     "・不用登入\n\n"
                                     "之後可以在「設定」那一步關掉。")
            self.v_report.set(1 if ok else 0)
            self.save_report_setting()
            if not ok:
                return
        detail = f"{type(error).__name__}: {error}" if error else ""
        info = {"version": VERSION_TEXT, "kind": kind, "time": time.strftime("%Y-%m-%d %H:%M:%S"),
                "pc": f"{os.environ.get('COMPUTERNAME', '')} / {os.environ.get('USERNAME', '')}", "error": detail, "trace": getattr(error, "trace", ""),
                "files": [p.name for p in self.paths], "options": self.options(), "rows": len(self.table),
                "warnings": list(self.warns), "table": [[str(v) for v in r] for r in self.table[:500]]}
        files = list(files)

        def work():
            fp = report.fingerprint(VERSION_TEXT, kind, files, detail)
            if fp in (self.update_settings.get("reported") or []):
                return None
            return report.send(VERSION_TEXT, kind, report.build(info, files)), fp

        def done(result, err):
            if err is not None:
                self.lbl_status.configure(text="有問題但回報沒有送出（可能是網路問題）")
            elif result:
                self.update_settings["reported"] = ((self.update_settings.get("reported") or []) + [result[1]])[-300:]
                save_settings(self.update_settings)
                self.lbl_status.configure(text=f"已自動回報，編號 {result[0]}")

        self._run_bg(work, done)

    def save_report_setting(self):
        self.update_settings["auto_report"] = bool(self.v_report.get())
        save_settings(self.update_settings)

    def toggle_report(self):
        self.save_report_setting()

    # ---------------- 檢查 / 編輯 ----------------
    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        marks = getattr(self, "marks", [])
        for i, r in enumerate(self.table):
            tag = ("ocr",) if i < len(marks) and marks[i][0] else (("odd",) if i % 2 else ())
            self.tree.insert("", "end", iid=str(i), values=[i + 1] + r, tags=tag)
        total = sum(int(r[6] or 0) for r in self.table)
        self.lbl_status.configure(text=f"共 {len(self.table)} 筆・{total} 張")

    def edit_cell(self, event):
        row, col = self.tree.identify_row(event.y), self.tree.identify_column(event.x)
        if not row or col == "#1":
            return
        ci = int(col[1:]) - 2
        x, y, w, h = self.tree.bbox(row, col)
        ent = ttk.Entry(self.tree)
        ent.insert(0, self.table[int(row)][ci])
        ent.place(x=x, y=y, width=w, height=h)
        ent.focus_set()
        ent.select_range(0, "end")

        def done(_=None):
            if not ent.winfo_exists():
                return
            v = ent.get()
            if COLUMNS[ci] == "數量":
                v = int(v) if v.strip().isdigit() else self.table[int(row)][ci]
            self.table[int(row)][ci] = v
            ent.destroy()
            self.refresh_tree()

        ent.bind("<Return>", done)
        ent.bind("<FocusOut>", done)
        ent.bind("<Escape>", lambda _: ent.destroy())

    def delete_rows(self):
        for i in sorted((int(i) for i in self.tree.selection()), reverse=True):
            del self.table[i]
            if i < len(self.marks):
                del self.marks[i]
        self.refresh_tree()

    # ---------------- 輸出 ----------------
    def to_xlsm(self):
        init_dir = str(Path(sys.argv[0]).resolve().parent) if getattr(sys, "frozen", False) else str(Path(__file__).parent)
        path = filedialog.askopenfilename(title="選擇標籤檔", initialdir=init_dir,
                                          filetypes=[("Excel 巨集活頁簿", "*.xlsm"), ("Excel", "*.xlsx;*.xlsm")])
        if not path:
            return
        try:
            n, start, ocr_n = write_to_xlsm(path, self.table, self.marks, self.ask_mode)
        except Exception as e:  # noqa
            import traceback
            e.trace = traceback.format_exc()
            messagebox.showerror(APP_TITLE, f"寫入失敗：\n{e}")
            if report.needs_report(e):
                self.report_problem("填入標籤檔失敗", self.paths, e)
            return
        if n:
            extra = f"\n其中 {ocr_n} 筆是 OCR 讀的（黃底），請對照圖面檢查。" if ocr_n else ""
            messagebox.showinfo(APP_TITLE, f"已填入 {n} 筆（資料輸入頁第 {start} 列起）。{extra}\n\n檔案還沒存檔，確認後請在 Excel 存檔。")

    def make_label(self):
        if not TEMPLATE.exists():
            messagebox.showerror(APP_TITLE, f"找不到內建範本：\n{TEMPLATE}")
            return
        first = self.paths[0] if self.paths else Path.home() / "標籤.pdf"
        out = filedialog.asksaveasfilename(title="標籤檔存成", defaultextension=".xlsm",
                                           initialdir=str(first.parent), initialfile=f"{first.stem}_標籤.xlsm",
                                           filetypes=[("Excel 巨集活頁簿", "*.xlsm")])
        if not out:
            return
        self.busy = True
        self.lbl_status.configure(text="產生標籤檔中（Excel 產生 QR 需要一點時間）…")
        self.btn_next.configure(state="disabled")
        self.update()
        copied = False
        try:
            import shutil
            if Path(out).exists() and _file_locked(out):
                raise RuntimeError(f"「{Path(out).name}」正開著，請先在 Excel 關掉它，或換一個檔名。")
            shutil.copyfile(TEMPLATE, out)
            copied = True
            n, _, ocr_n = write_to_xlsm(out, self.table, self.marks, lambda _: "replace", make_qr=True)
        except Exception as e:  # noqa
            if copied and not getattr(e, "saved", False):
                try:  # 只做到一半、裡面還是範本的範例資料：不要留下來被誤用
                    Path(out).unlink()
                except OSError:
                    pass
            import traceback
            e.trace = traceback.format_exc()
            messagebox.showerror(APP_TITLE, f"產生失敗：\n{e}")
            if report.needs_report(e):
                self.after(100, lambda err=e: self.report_problem("產生標籤檔失敗", self.paths, err))
            return
        finally:
            self.busy = False
            self.lbl_status.configure(text="")
            self.btn_next.configure(state="normal")
        extra = f"\n其中 {ocr_n} 筆是 OCR 讀的（黃底），請對照圖面檢查。" if ocr_n else ""
        messagebox.showinfo(APP_TITLE, f"已產生標籤檔（{n} 筆）並存檔：\n{out}{extra}\n\n"
                                       f"在 Excel 修改資料後，按標籤頁的按鈕重新產生 QR。")

    def ask_mode(self, existing):
        r = messagebox.askyesnocancel(APP_TITLE, f"「資料輸入」頁已經有 {existing} 筆資料。\n\n"
                                                 f"是：清掉舊資料，重新填入\n否：接在舊資料後面\n取消：不寫入")
        return None if r is None else ("replace" if r else "append")

    def copy(self):
        tsv = "\r\n".join("\t".join(str(v) for v in r) for r in self.table)
        self.clipboard_clear()
        self.clipboard_append(tsv)
        self.update()
        messagebox.showinfo(APP_TITLE, f"已複製 {len(self.table)} 筆。\n到 Excel「資料輸入」頁點 B2，按 Ctrl+V。")

    def save(self):
        init = (self.paths[0].stem + "_資料輸入.xlsx") if self.paths else "資料輸入.xlsx"
        out = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=init,
                                           initialdir=str(self.paths[0].parent) if self.paths else None,
                                           filetypes=[("Excel", "*.xlsx")])
        if out:
            save_xlsx(self.table, out)
            messagebox.showinfo(APP_TITLE, f"已存檔：\n{out}")


DOUBT_FILL = 0xCEC7FF   # 要核對的格子：淡紅（Excel 色碼為 BGR）
OCR_FILL = 0xCCF2FF     # OCR 讀的列（B～D）：淡黃
IN_SHEET = "資料輸入"


def run_macro_auto_ok(xl, macro):
    """執行巨集；巨集最後跳的 MsgBox 自動按確定，回傳訊息框裡的文字（巨集執行中 COM 會卡住，所以用另一個執行緒看）。"""
    import time
    import win32con
    import win32gui
    import win32process
    _, pid = win32process.GetWindowThreadProcessId(xl.Hwnd)
    msgs, seen, stop = [], set(), threading.Event()

    def texts_of(h):
        out = []

        def cb(c, _):
            t = win32gui.GetWindowText(c)
            if t and win32gui.GetClassName(c) == "Static":
                out.append(t)
            return True
        win32gui.EnumChildWindows(h, cb, None)
        return out

    def watch():
        while not stop.is_set():
            def cb(h, _):
                if win32gui.GetClassName(h) == "#32770" and win32gui.IsWindowVisible(h) \
                        and win32process.GetWindowThreadProcessId(h)[1] == pid:
                    if h not in seen:
                        seen.add(h)
                        msgs.append("\n".join(texts_of(h)))
                    # 視窗還在就一直按（剛跳出來時可能還沒準備好接收）：點「確定」按鈕
                    btn = win32gui.FindWindowEx(h, 0, "Button", None)
                    if btn:
                        win32gui.PostMessage(btn, win32con.BM_CLICK, 0, 0)
                    else:
                        win32gui.PostMessage(h, win32con.WM_COMMAND, win32con.IDOK, 0)
                return True
            try:
                win32gui.EnumWindows(cb, None)
            except Exception:  # noqa
                pass
            time.sleep(0.2)

    t = threading.Thread(target=watch, daemon=True)
    t.start()
    try:
        xl.Run(macro)
    finally:
        stop.set()
        t.join(1)
    return msgs


TEMPLATE = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "小黃掛牌範例BG_(NEW).xlsm"


def _excel_ready(xl, seconds=3):
    """Excel 正在編輯格子、開著對話框、剛啟動或正在關閉時會拒絕外部指令：等一下，還是不行回傳 False。"""
    import time
    end = time.time() + seconds
    while True:
        try:
            xl.Visible = True
            xl.Workbooks.Count
            return True
        except Exception:  # noqa
            if time.time() > end:
                return False
            time.sleep(0.3)


def _file_locked(path):
    """檔案是不是正被別的程式（Excel）開著。"""
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True


def write_to_xlsm(path, table, marks, ask_mode, make_qr=False):
    """用 Excel 本身把資料填進標籤檔的「資料輸入」頁（B～H），不動按鈕、巨集、QR 圖片。
    make_qr=True（剛複製出來的新檔）：另開一個 Excel 在背景做，跑 QR_Code 巨集、存檔後才顯示，
      不受使用者手上那個 Excel 影響（它正忙的話會拒絕指令）。
    make_qr=False（現有的標籤檔）：檔案已開著就直接寫進那個視窗，沒開就開起來；寫完不存檔，留給使用者確認。
    ask_mode(已有筆數) → "replace" / "append" / None（取消）。回傳 (寫入筆數, 起始列, OCR 筆數)。"""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    xl, own = None, False
    if not make_qr:
        try:
            xl = win32com.client.GetActiveObject("Excel.Application")
        except Exception:  # noqa
            xl = None
        if xl is not None and not _excel_ready(xl):
            if _file_locked(path):
                raise RuntimeError("Excel 正忙，沒辦法寫入。\n請到 Excel 按 Esc 離開正在編輯的格子、關掉開著的對話框，再試一次。")
            xl = None
        if xl is None and _file_locked(path):
            raise RuntimeError("這個檔案正被別的程式開著，請先關掉再試一次。")
    if xl is None:
        try:
            xl, own = win32com.client.DispatchEx("Excel.Application"), True
        except Exception as e:  # noqa
            raise RuntimeError(f"開不了 Excel，請確認有安裝 Excel 桌面版。\n（{e}）")
    try:
        step = ["打開檔案"]
        try:
            result = _fill_workbook(xl, path, table, marks, ask_mode, make_qr, step)
        except pythoncom.com_error as e:
            raise _explain(e, step[0], xl) from e
        xl.Visible = True
        xl.UserControl = True  # 程式關掉後 Excel 照樣開著
        _bring_to_front(xl)
        return result
    except Exception as e:
        if own and not getattr(e, "saved", False):  # 沒做完：把自己開的 Excel 收掉，不要留在背景
            try:
                xl.DisplayAlerts = False
                xl.Quit()
            except Exception:  # noqa
                pass
        elif own:
            xl.Visible = True
            xl.UserControl = True
        raise


def _bring_to_front(xl):
    try:
        xl.WindowState = -4137  # 最大化，帶到前面
        import win32gui
        win32gui.SetForegroundWindow(xl.Hwnd)
    except Exception:  # noqa
        pass


def _explain(error, step, xl):
    """Excel 的錯誤 → 看得懂的訊息：卡在哪一步、Excel 說什麼（常常什麼都沒說）、版本。"""
    info = error.excepinfo or ()
    said = (info[2] if len(info) > 2 else None) or f"Excel 沒有說明原因（{(info[5] if len(info) > 5 else 0) or error.hresult}）"
    try:
        version = f"{xl.Version}.{xl.Build}"
    except Exception:  # noqa
        version = "?"
    if step == "清掉舊資料":  # 第一個要改內容的動作：連這個都不行，就是整份檔案不能編輯
        return RuntimeError("Excel 打開了標籤檔，但是不能編輯。\n\n"
                            "請先開 Excel 新增空白檔，試試看能不能打字：\n"
                            "・不能打字，或標題列寫「未授權」：Office 還沒啟用，或要重新登入\n"
                            "・可以打字：把標籤檔改存到桌面再試一次\n\n"
                            f"（{step}：{said}，Excel {version}）")
    return RuntimeError(f"在「{step}」這一步失敗：\n{said}\n\n（Excel {version}）")


def _fill_workbook(xl, path, table, marks, ask_mode, make_qr, step):
    target = str(Path(path).resolve()).lower()
    wb = None
    for w in xl.Workbooks:
        if str(w.FullName).lower() == target:
            wb = w
            break
    if wb is None:
        wb = xl.Workbooks.Open(str(Path(path).resolve()))
    try:
        ws = wb.Worksheets(IN_SHEET)
    except Exception:  # noqa
        raise RuntimeError(f"這個檔案沒有「{IN_SHEET}」分頁")

    step[0] = "讀取資料輸入頁"
    last = 1
    for c in range(2, 9):  # B～H 最後一列有資料的
        last = max(last, ws.Cells(ws.Rows.Count, c).End(-4162).Row)  # xlUp
    existing = last - 1
    mode = "replace"
    if existing > 0:
        mode = ask_mode(existing)
        if mode is None:
            return 0, 0, 0
    if mode == "replace" and existing > 0:
        step[0] = "清掉舊資料"
        old = ws.Range(f"A2:H{last}")
        old.ClearContents()
        old.Interior.ColorIndex = -4142  # 清掉上次標的顏色
        start = 2
    else:
        start = last + 1

    n = len(table)
    if not n:
        return 0, start, 0
    end = start + n - 1
    step[0] = "填入資料"
    ws.Range(f"B{start}:G{end}").NumberFormat = "@"  # 文字格式，避免 Excel 自動轉成日期 / 數字
    ws.Range(f"B{start}:H{end}").Value = [tuple(str(v) for v in r[:6]) + (r[6],) for r in table]
    try:
        first_no = 1 if start == 2 else int(ws.Cells(start - 1, 1).Value) + 1
    except (TypeError, ValueError):
        first_no = start - 1
    ws.Range(f"A{start}:A{end}").Value = [(first_no + k,) for k in range(n)]

    step[0] = "標顏色"
    ocr_n = 0
    cols = {"系統名稱": "B", "TPOC": "C", "點位": "D"}
    for k, (ocr, doubt) in enumerate(marks[:n]):
        row = start + k
        if ocr:
            ocr_n += 1
            ws.Range(f"B{row}:D{row}").Interior.Color = OCR_FILL
        for name in doubt:
            ws.Range(f"{cols[name]}{row}").Interior.Color = DOUBT_FILL
    wb.Activate()
    if make_qr:  # 跑標籤檔自己的巨集（展開標籤清單、自動加頁、產生 QR），然後存檔
        step[0] = "執行產生 QR 的巨集"
        msgs = run_macro_auto_ok(xl, f"'{wb.Name}'!QR_Code")
        step[0] = "存檔"
        wb.Save()
        err = [m for m in msgs if "錯誤" in m or "找不到" in m]
        if err:
            e = RuntimeError("標籤檔巨集回報：\n" + "\n".join(err) + "\n\n（資料已填入並存檔，請在 Excel 檢查）")
            e.saved = True
            raise e
    step[0] = "切到資料輸入頁"
    ws.Activate()
    ws.Range(f"B{start}").Select()
    return n, start, ocr_n


if __name__ == "__main__":
    try:  # 公司網路檢查加密連線時，用 Windows 的憑證驗證（版本公告、自動更新才連得上 GitHub）
        import truststore
        truststore.inject_into_ssl()
    except Exception:  # noqa
        pass
    if sys.stdout is None or sys.stderr is None:  # 無主控台的 exe：OCR 套件的 log 不要寫到不存在的主控台
        import os
        sys.stdout = sys.stdout or open(os.devnull, "w")
        sys.stderr = sys.stderr or open(os.devnull, "w")
    if len(sys.argv) == 5 and sys.argv[1] == "--selftest":
        # 檢查打包後的 exe：小黃掛牌.exe --selftest 結果.txt 單線圖.pdf 輸出標籤檔.xlsm（不開視窗）
        out, pdf, xlsm = sys.argv[2:]
        lines = []
        try:
            opt = {"qty": 4, "machine": False, "pending": PENDING,
                   "vendor_work": "施作廠商：錸恩帕斯", "vendor_pipe": "管材廠商：NEW BEST"}
            marks, warns = [], []
            table = build_table([Path(pdf)], opt, marks=marks, warnings=warns)
            lines.append(f"rows {len(table)} first {table[0][:3] if table else None}")
            with pdfplumber.open(pdf) as doc:
                n = min(1, len(doc.pages) - 1)
                owords, opage = ocr_page(pdf, n)
                items, _ = parse_page(opage, PENDING, owords)
            lines.append(f"ocr page{n + 1} rows {len(items)}")
            import shutil
            shutil.copyfile(TEMPLATE, xlsm)
            lines.append(f"xlsm {write_to_xlsm(xlsm, table, marks, lambda _: 'replace', make_qr=True)}")
        except Exception as e:  # noqa
            import traceback
            lines.append("ERROR " + traceback.format_exc())
        Path(out).write_text("\n".join(lines), encoding="utf-8")
    else:
        Wizard(sys.argv[1:]).mainloop()  # PDF 拖到 exe 圖示上也會直接加入
