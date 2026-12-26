"""AI 軟體地圖：從 software_ai/<公司>/dist/ 最新個股模型成品（xlsx）抽估值欄位，並讀相對倍數與單位經濟。

輸出 software_ai/map/data/models_extract.json：每家一筆，每個值附「檔案、工作表!儲存格」。
本程式只讀、不計算估值；以「列標籤」定位（不寫死儲存格位置），各公司版面不同時以多個標籤樣式依序嘗試。
缺值（例如 v0.1 成品沒有股票薪酬加回 DCF）一律寫 null，網頁顯示「—」。

最新成品＝<公司>/dist/ 下（不含 _待刪除/ 與其他子資料夾）依「日期＋版號」排序最大的 xlsx；
HTML 同法另取（可能比 xlsx 舊，記 html_matches）。

用法：python3 software_ai/map/extract_models.py
"""
import csv
import datetime
import glob
import json
import os
import re
import shutil
import subprocess
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))              # repo 根目錄
SW = os.path.join(ROOT, "software_ai")
OUT = os.path.join(HERE, "data", "models_extract.json")

# 資料夾 → 代號（與 AI軟體地圖_產業地位 的「代號」欄一致）
MODELS = [
    ("snowflake", "SNOW"), ("datadog", "DDOG"), ("palantir", "PLTR"),
    ("crowdstrike", "CRWD"), ("paloalto", "PANW"), ("trendmicro", "4704"),
    ("salesforce", "CRM"), ("hubspot", "HUBS"),
    ("accenture", "ACN"), ("fujitsu", "6702"), ("nri", "4307"),
    ("applovin", "APP"), ("naver", "035420"), ("lycorp", "4689"),
    # 第二批（2026-11-29；工作單 20261129_第二批_個股模型.md）
    ("zscaler", "ZS"), ("fortinet", "FTNT"), ("cloudflare", "NET"), ("mongodb", "MDB"),
    ("kakao", "035720"), ("cyberagent", "4751"), ("kuaishou", "1024.HK"),
    ("nec", "6701"), ("samsungsds", "018260"), ("cognizant", "CTSH"),
    ("adobe", "ADBE"), ("servicenow", "NOW"), ("sap", "SAP"), ("recruit", "6098"),
    ("capcom", "9697"), ("thomsonreuters", "TRI"),
    # 第三批（2026-12-07；工作單 20261207_G16_第三批_個股模型.md）
    ("nintendo", "7974"), ("nexon", "3659"), ("bandainamco", "7832"),
    ("workday", "WDAY"), ("atlassian", "TEAM"), ("intuit", "INTU"), ("relx", "RELX"),
    # 2026-12-15 新增（個股模型 software_ai/tencent v0.1；地位活頁簿掛 0700-GAM 列）
    ("tencent", "0700-GAM"),
    # 2026-12-19 新增（軟體地圖侵蝕型龍頭三檔與美團；個股模型 v0.1）
    ("teleperformance", "TEP"), ("tcs", "TCS"), ("omnicom", "OMC"), ("meituan", "3690"),
    # 2026-12-21 新增（個股模型 v0.1；阿里巴巴整家公司模型掛 BABA-EC 列）
    ("alibaba", "BABA-EC"), ("pdd", "PDD"),
    # 2026-12-21 新增（個股模型 v0.1；三家都掛地圖既有列，地位值不變）
    ("netflix", "NFLX"), ("spgi", "SPGI"), ("veeva", "VEEV"),
    # 2026-12-21 新增（個股模型 v0.1；兩家都掛地圖既有列，地位值不變）
    ("autodesk", "ADSK"), ("adp", "ADP"),
    # 2026-12-21 新增（個股模型 v0.1；兩家都掛地圖既有列，地位值不變）
    ("publicis", "PUB"), ("shopify", "SHOP"),
    # 2026-12-21 新增（個股模型 v0.1；兩家都掛地圖既有列，地位值不變）
    ("booking", "BKNG"), ("spotify", "SPOT"),
    # 2026-12-21 新增（個股模型 v0.1；兩家都掛地圖既有列，地位值不變）
    ("dentsu", "4324"), ("meitu", "1357"),
]

NAME_RE = re.compile(r"^(\d{8})_(.+)_v(\d+(?:\.\d+)*)\.(xlsx|html)$")


def art_key(fn):
    m = NAME_RE.match(fn)
    return (m.group(1), tuple(int(x) for x in m.group(3).split("."))) if m else None


INCLUDE_SUPERSEDED = False     # 只供開發測試（--include-superseded）：連 _待刪除/ 也找，驗證舊版面（v0.1）讀得通


def latest(folder, ext):
    """dist/ 頂層（排除 _待刪除/）最新成品；回傳 (路徑, 日期, 版號, 標題) 或 None。"""
    best = None
    pats = [os.path.join(SW, folder, "dist", "*." + ext)]
    if INCLUDE_SUPERSEDED:
        pats.append(os.path.join(SW, folder, "dist", "_待刪除", "*." + ext))
    for p in (q for pat in pats for q in glob.glob(pat)):
        fn = os.path.basename(p)
        k = art_key(fn)
        if not k or ("_待刪除" in p and not INCLUDE_SUPERSEDED):
            continue
        if best is None or k > best[0]:
            m = NAME_RE.match(fn)
            best = (k, p, m.group(1), m.group(3), m.group(2))
    return None if best is None else best[1:]


def rel(p):
    # 一律用正斜線：Windows 上 relpath 回傳反斜線，會與 Linux 產生的 models_extract.json 比對不符（Gemini G-S01 2026-12-04 第三類）
    return os.path.relpath(p, ROOT).replace(os.sep, "/")


def recalc(path, tmp):
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, path],
                   check=True, capture_output=True)
    return os.path.join(tmp, os.path.basename(path))


class Book:
    def __init__(self, path, tmp):
        self.path = path
        self.rel = rel(path)
        wb = openpyxl.load_workbook(path, data_only=True)
        self.recalculated = False
        if "Val" in wb.sheetnames and not any(isinstance(c.value, (int, float)) for r in wb["Val"].iter_rows(max_row=30) for c in r):
            wb = openpyxl.load_workbook(recalc(path, tmp), data_only=True)   # 無快取值才重算
            self.recalculated = True
        self.wb = wb

    def find(self, sheet, pat, excl=None, kind="num", last=False, single=False):
        """第一個（或最後一個）A 欄標籤符合 pat、且其後有指定型別值的列。回傳 {values:[(儲存格,值)], label, row}。"""
        if sheet not in self.wb.sheetnames:
            return None
        hit = None
        for row in self.wb[sheet].iter_rows():
            a = row[0].value
            if not isinstance(a, str) or not re.search(pat, a):
                continue
            if excl and re.search(excl, a):
                continue
            vals = []
            for c in row[1:]:
                v = c.value
                if kind == "num" and isinstance(v, (int, float)) and not isinstance(v, bool):
                    vals.append((c.coordinate, v))
                elif kind == "str" and isinstance(v, str) and v.strip() and v.strip() not in ("—", "-", "未找到", "未取得"):
                    vals.append((c.coordinate, v.strip()))
                elif kind == "any" and v is not None:
                    vals.append((c.coordinate, v))
            if single and len(vals) != 1 and not re.search(r"情境加權", a):   # 情境 A／B／C 三欄的列不是「情境加權」單值
                continue
            if vals:
                hit = {"values": vals, "label": a, "row": row[0].row}
                if not last:
                    return hit
        return hit

    def one(self, sheet, pat, excl=None, kind="num", k=0, single=False):
        h = self.find(sheet, pat, excl, kind, single=single)
        if not h or len(h["values"]) <= k:
            return None
        c, v = h["values"][k]
        return {"value": v, "cell": f"{sheet}!{c}", "file": self.rel, "label": h["label"][:60]}

    def abc(self, sheet, pat, excl=None):
        """A／B／C 三情境：標籤列後的前三個數值（版面把 A、B、C 放在連續三欄）。"""
        h = self.find(sheet, pat, excl)
        if not h or len(h["values"]) < 3:
            return None
        vals = h["values"][-3:] if len(h["values"]) > 3 else h["values"][:3]
        return {"values": [v for _, v in vals], "cells": [f"{sheet}!{c}" for c, _ in vals],
                "file": self.rel, "label": h["label"][:60]}


def iso(d):
    return d.strftime("%Y-%m-%d") if isinstance(d, (datetime.datetime, datetime.date)) else None


PX_UNIT = {"US$": "USD", "USD": "USD", "美元": "USD", "EUR": "EUR", "歐元": "EUR", "€": "EUR", "日圓": "JPY", "¥": "JPY", "JPY": "JPY", "港元": "HKD", "HK$": "HKD",
           "HKD": "HKD", "韓元": "KRW", "KRW": "KRW", "INR": "INR", "人民幣": "CNY", "CNY": "CNY", "新台幣": "TWD", "TWD": "TWD"}


def price_ccy(b, value):
    """現價幣別：讀 In 頁現價列的單位欄。不得用相對倍數檔的幣別（那是資料商掛牌：阿里巴巴 ADS、SAP ADR 都是美元，模型現價是港元、歐元）。"""
    for r in b.wb["In"].iter_rows(values_only=True):
        i = next((i for i, x in enumerate(r[:3]) if isinstance(x, str) and "現價" in x), None)
        if i is None or value not in r[i + 1:]:
            continue
        for x in r[i + 1:i + 3]:
            u = x.split("/")[0].split("／")[0].strip() if isinstance(x, str) else None
            if u in PX_UNIT:
                return PX_UNIT[u]
    raise SystemExit(f"{b.rel}：In 頁找不到現價列的幣別單位（PX_UNIT 沒有對照就補上）")


def price_block(b):
    h = b.find("Val", r"^現價(?!隱含)")
    if not h:
        return None
    c, v = h["values"][0]
    date = None
    row = b.wb["Val"][h["row"]]
    for cell in row:                                           # 同列的日期格
        if isinstance(cell.value, (datetime.datetime, datetime.date)):
            date = iso(cell.value)
    if not date:
        m = re.search(r"(\d{4}-\d{2}-\d{2})", h["label"])      # 標籤內的日期
        date = m.group(1) if m else None
    if not date:                                               # 說明欄寫「股價基準日 2026-11-13」
        for cell in row:
            if isinstance(cell.value, str):
                m = re.search(r"(?:股價基準日|現價日)\s*(\d{4}-\d{2}-\d{2})", cell.value)
                if m:
                    date = m.group(1)
    if not date:                                               # 獨立的「股價基準日」列
        d = b.find("Val", r"^股價基準日", kind="any")
        if d and isinstance(d["values"][0][1], (datetime.datetime, datetime.date)):
            date = iso(d["values"][0][1])
    return {"value": v, "cell": f"Val!{c}", "file": b.rel, "label": h["label"][:60], "date": date}


SBC_LABEL = r"^(對照：)?DCF.*(加回|SBC)"
SBC_EXCL = r"每股|價值|不加回|差|相對|−|若 DCF|情境 DCF|A／B／C|上檔"


SCEN_HDR = re.compile(r"^情境 ?([ABC])(?![A-Za-z])")


def header_cols(rows, i, depth=12):
    """第 i 列（0 起算）上方 depth 列內最近的表頭列：至少三格寫「情境 A／情境 B／情境 C」。
    回傳 {欄索引: "A"｜"B"｜"C"｜"W"}（W＝表頭含「加權」）；找不到回傳 None。
    用途：一列有多個數值時依表頭判斷哪一欄是情境加權、哪三欄是情境值，不依欄位位置猜（外部稽核優化 W2-8）。"""
    for j in range(i - 1, max(i - 1 - depth, -1), -1):
        m = {}
        for k, c in enumerate(rows[j]):
            if k == 0 or not isinstance(c.value, str):
                continue
            t = c.value.strip()
            g = SCEN_HDR.match(t)
            if g:
                m[k] = g.group(1)
            elif "加權" in t and len(t) <= 12:
                m[k] = "W"
        if sorted(v for v in m.values() if v != "W") == ["A", "B", "C"]:
            return m
    return None


def sbc_dcf(b):
    """股票薪酬加回 DCF 目標價（v0.2 起；只作對照，不進加權目標價）。
    回傳 (情境加權單值, A／B／C 三值, 說明)。先找 Val 頁，再找 Recon 頁（部分模型放對照讀數於 Recon）。
    一列有多個數值時先依上方表頭（情境 A／情境 B／情境 C／情境加權）定欄：表頭標「加權」的欄＝情境加權；
    三個情境欄以外只剩一個沒有表頭的數值欄時，該欄＝情境加權（Accenture 版面）。
    沒有表頭時才用版面慣例：B 單值＝情境加權；只有 A／B／C 三值＝只回三值（不自行加權）。"""
    wsum = abc = note = None
    for sheet in ("Val", "Recon"):
        if sheet not in b.wb.sheetnames:
            continue
        rows = list(b.wb[sheet].iter_rows())
        for i, row in enumerate(rows):
            a = row[0].value
            if not isinstance(a, str) or not re.search(SBC_LABEL, a) or "目標價" not in a or re.search(SBC_EXCL, a):
                if isinstance(a, str) and re.search(r"^情境 DCF（股票薪酬加回）目標價", a) and abc is None:
                    nums = [(c.coordinate, c.value) for c in row[1:] if isinstance(c.value, (int, float))]
                    if len(nums) >= 3:
                        abc = {"values": [v for _, v in nums[:3]], "cells": [f"{sheet}!{c}" for c, _ in nums[:3]],
                               "file": b.rel, "label": a[:70]}
                continue
            idx = [k for k, c in enumerate(row) if k and isinstance(c.value, (int, float)) and not isinstance(c.value, bool)]
            nums = [(row[k].coordinate, row[k].value) for k in idx]
            txt = [c.value for c in row[1:] if isinstance(c.value, str) and c.value.strip() in ("未找到", "未取得")]
            if not nums:
                if txt and note is None:
                    note = txt[0].strip()
                continue
            hdr = header_cols(rows, i) if len(nums) > 1 else None
            if hdr:                                            # 依表頭定欄
                sc = {v: k for k, v in hdr.items()}
                if abc is None and all(sc[x] in idx for x in "ABC"):
                    abc = {"values": [row[sc[x]].value for x in "ABC"], "cells": [f"{sheet}!{row[sc[x]].coordinate}" for x in "ABC"],
                           "file": b.rel, "label": a[:70]}
                rest = [k for k in idx if hdr.get(k) not in ("A", "B", "C")]
                wk = sc.get("W") if sc.get("W") in idx else (rest[0] if len(rest) == 1 and rest[0] not in hdr else None)
                if wk is not None and wsum is None:
                    wsum = {"value": row[wk].value, "cell": f"{sheet}!{row[wk].coordinate}", "file": b.rel, "label": a[:70]}
                continue
            if len(nums) == 3 and nums[0][0].startswith("B") and "加權" not in a:
                if abc is None:
                    abc = {"values": [v for _, v in nums], "cells": [f"{sheet}!{c}" for c, _ in nums], "file": b.rel, "label": a[:70]}
                continue
            if len(nums) > 1 and "加權" not in a:               # 多個數值、沒有表頭、標籤也沒寫加權：無法判定哪一欄，不取
                continue
            if nums[0][0].startswith("B") and wsum is None:
                c, v = nums[0]
                wsum = {"value": v, "cell": f"{sheet}!{c}", "file": b.rel, "label": a[:70]}
        if wsum:
            break
    return wsum, abc, note


AI_NET_ROW = re.compile(r"^AI 淨效果")
AI_NET_EXCL = re.compile(r"之[一二三四五六七八九十]|每客戶|每交付|每 US|累計|反解|參考|對照|A／B／C|情境 A − 情境 C|FY20\d\d")
AI_NET_YEAR = 2032                                             # 網頁說明：命題模組的 FY2032E 情境值


def _year_col(rows, i, year):
    """第 i 列上方最近一個寫該年度（FY2032E、FY2032 或 2032）的表頭格：回傳 (欄索引, 表頭列索引)。"""
    pat = re.compile(rf"^(FY)?{year}E?$")
    for j in range(i - 1, -1, -1):
        for k, c in enumerate(rows[j]):
            if k and c.value is not None and not isinstance(c.value, (bool, float)) and pat.match(str(c.value).strip()):
                return k, j
    return None, None


def _scenario_of(rows, i, sheet):
    """該列屬哪個情境：先看列標籤，再往上找最近一個 A 欄寫「情境 X」的區塊標題（含工作表第 1 列，例：PL_A — 情境 A）。"""
    for j in range(i, -1, -1):
        t = rows[j][0].value
        if isinstance(t, str):
            g = re.search(r"情境 ?([ABC])(?![A-Za-z／])", t)
            if g:
                return g.group(1)
    return None


def ai_net_blocks(b):
    """各情境各自一個區塊（或各自一張工作表）的版面：每個情境取「AI 淨效果」合計列在 FY2032E 欄的值。
    年度欄依表頭找（不寫死欄位）；同一情境有多列時，取標籤含「營業利益」者，否則取第一列。三個情境齊全才回傳。"""
    for sheets in (("Seg",), ("Thesis",), ("PL", "PL_A", "PL_C")):
        got = {}
        for sheet in sheets:
            if sheet not in b.wb.sheetnames:
                continue
            rows = list(b.wb[sheet].iter_rows())
            for i, row in enumerate(rows):
                a = row[0].value
                if not isinstance(a, str) or not AI_NET_ROW.match(a) or AI_NET_EXCL.search(a):
                    continue
                if sum(isinstance(c.value, (int, float)) and not isinstance(c.value, bool) for c in row[1:]) < 4:
                    continue                                   # 不是年度序列
                k, hj = _year_col(rows, i, AI_NET_YEAR)
                s_ = _scenario_of(rows, i, sheet)
                if k is None or s_ is None or k >= len(row) or not isinstance(row[k].value, (int, float)):
                    continue
                unit = row[1].value.strip() if isinstance(row[1].value, str) else None
                if unit is None and isinstance(rows[hj][0].value, str):   # 年度表頭列 A 欄寫「US$M 除另註」者
                    g = re.match(r"^(\S+) 除另註", rows[hj][0].value.strip())
                    unit = g.group(1) if g else None
                if unit and unit in a:
                    unit = None                                # 標籤已寫單位
                cand = {"value": row[k].value, "cell": f"{sheet}!{row[k].coordinate}", "label": a.split(" ｜")[0].strip(), "unit": unit}
                if s_ not in got or ("營業利益" in a and "營業利益" not in got[s_]["label"]):
                    got[s_] = cand
        if all(x in got for x in "ABC"):
            lab = got["B"]["label"][:48] + f"｜FY{AI_NET_YEAR}E，情境 A／B／C" + (f"（{got['B']['unit']}）" if got["B"]["unit"] else "")
            return {"values": [got[x]["value"] for x in "ABC"], "cells": [got[x]["cell"] for x in "ABC"], "file": b.rel, "label": lab}
    return None


def ai_net(b):
    """AI 淨效果（命題模組）：先找 Val／Thesis 頁標籤含「AI 淨效果…A／B／C」的彙總列（三值）；
    沒有彙總列時，改讀命題模組各情境區塊的「AI 淨效果」合計列在 FY2032E 欄的值（ai_net_blocks；依表頭找欄）。"""
    for sheet in ("Val", "Thesis"):
        if sheet not in b.wb.sheetnames:
            continue
        for row in b.wb[sheet].iter_rows():
            a = row[0].value
            if isinstance(a, str) and re.search(r"^AI 淨效果.*A／B／C", a):
                nums = [(c.coordinate, c.value) for c in row[1:] if isinstance(c.value, (int, float))]
                if len(nums) >= 3:
                    return {"values": [v for _, v in nums[:3]], "cells": [f"{sheet}!{c}" for c, _ in nums[:3]],
                            "file": b.rel, "label": a[:70]}
    return ai_net_blocks(b)


# ---------- AI 淨效果的同年營收（占營收 % 的分母） ----------
# 口徑與分母列寫在 data/ai_net_basis.csv（每家一列）。營收列依「情境＋年度表頭＋列標籤」定位，不寫死儲存格；找不到就停止，不留空白。
REV_LABEL = {"合併營收": r"(合併營收|營收合計|營收)", "淨營收": r"淨營收", "美元營收": r"美元營收"}
REV_SHEETS = ("PL", "PL_A", "PL_C", "Seg", "Thesis")


def basis_table():
    with open(os.path.join(HERE, "data", "ai_net_basis.csv"), encoding="utf-8-sig") as f:
        return {r["代號"]: r for r in csv.DictReader(f)}


def ai_net_revenue(b, net, kind):
    """AI 淨效果同一年度、同一情境的營收：{values, cells, label, year}。"""
    year = max([AI_NET_YEAR] + [int(y) for y in re.findall(r"FY(20\d\d)", net["label"])])     # 標籤可能另寫「相對 FY2026」，取最晚年度
    got = {}
    for sheet in REV_SHEETS:
        if sheet not in b.wb.sheetnames:
            continue
        rows = list(b.wb[sheet].iter_rows())
        for i, row in enumerate(rows):
            a = row[0].value
            if not isinstance(a, str):
                continue
            t = re.sub(r"^情境 ?[ABC]｜", "", a.strip())
            t = re.split(r"[（(]|\s*｜", t)[0].strip()
            if not re.fullmatch(REV_LABEL[kind], t):
                continue
            s_ = _scenario_of(rows, i, sheet)
            k, _ = _year_col(rows, i, year)
            if s_ is None or s_ in got or k is None or k >= len(row) or not isinstance(row[k].value, (int, float)):
                continue
            got[s_] = (row[k].value, f"{sheet}!{row[k].coordinate}", a[:60])
    if not all(x in got for x in "ABC"):
        raise SystemExit(f"{b.rel}：找不到 AI 淨效果同年（FY{year}）的「{kind}」列（只找到情境 {sorted(got)}）；補 data/ai_net_basis.csv 或 REV_LABEL")
    return {"values": [got[x][0] for x in "ABC"], "cells": [got[x][1] for x in "ABC"], "label": got["B"][2], "year": year, "file": b.rel}


def gate_block(b):
    g = {"basis": b.one("Val", r"^入不敷出判定用"), "abc": None, "verdict": None}
    h = b.abc("Val", r"^收支關卡.*A／B／C") or b.abc("Val", r"^收支關卡（FY.*合計.*情境 A／B／C")
    if h:
        g["abc"] = h
    else:                                                      # 以三列「情境 A／C 現金收支合計」補（LY）
        pass
    v = b.one("Val", r"^收支關卡判定|^入不敷出判定$", kind="str")
    if v:
        g["verdict"] = v
    return g


def scen_prices(b):
    for pat in (r"^情境加權目標價（各情境", r"^各情境加權目標價", r"^情境目標價 A／B／C", r"^情境目標價＝", r"^情境目標價（.*A／B／C"):
        h = b.abc("Val", pat)
        if h:
            return h
    # 三列：情境 A 目標價／情境 B 目標價／情境 C 目標價
    vals = []
    for s in "ABC":
        o = b.one("Val", rf"^情境 {s} 目標價")
        if not o:
            return None
        vals.append(o)
    return {"values": [o["value"] for o in vals], "cells": [o["cell"] for o in vals], "file": b.rel, "label": "情境 A／B／C 目標價"}


# 外部稽核優化 W3-8(d)（2026-11-23）：SBC（股票薪酬）揭露狀態，只做在地圖層（不改各家模型）。
# 目的：公司沒揭露股票薪酬、模型以 0 或代理值帶入時，地圖上「股票薪酬加回 DCF」會等於標準 DCF，讀者容易讀成「股票薪酬為零」。
# 判定只依模型 In 頁股票薪酬輸入列（鍵以 sbc 開頭；不含「是否加回」開關列）自己寫的標記與說明，不另外查證：
#   未揭露＝有輸入列標 Assumed 且寫明未找到／未揭露／不揭露／未單列／未取得；或沒有輸入列且加回 DCF 列標「未找到」；
#   只有下限＝同上，但另有標 Verified／Derived 的輸入列寫明是「下限」（只涵蓋部分對象，例：只有董事選擇權）；
#   完整＝有標 Verified／Derived 的輸入列，且沒有上述字樣。
#   都不符合時回傳「未判定」，不猜。
SBC_NONE = r"未找到|未揭露|不揭露|未單列|未單獨揭露|未取得"
SBC_SWITCH = r"是否加回|加回股票薪酬（|0＝不加回"
TAGS = ("Verified", "Derived", "Assumed", "Analogy", "Interested-party")


def sbc_status(b, sbc_note=None):
    rows = []
    if "In" in b.wb.sheetnames:
        for row in b.wb["In"].iter_rows():
            k = row[0].value
            if not isinstance(k, str) or not re.match(r"sbc", k) or len(row) < 2:
                continue
            lab = str(row[1].value or "")
            if re.search(SBC_SWITCH, lab):
                continue
            txt = [str(c.value) for c in row[1:] if isinstance(c.value, str)]
            tag = next((t for t in txt if t in TAGS), None)
            nums = [c.value for c in row[2:] if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)]
            rows.append({"cell": f"In!{row[0].coordinate}", "key": k, "label": lab[:80], "tag": tag, "text": "｜".join(txt), "nums": nums})
    none_rows = [r for r in rows if r["tag"] == "Assumed" and re.search(SBC_NONE, r["text"])]
    low_rows = [r for r in rows if r["tag"] in ("Verified", "Derived") and "下限" in r["text"] and re.search(SBC_NONE, r["text"])]
    full_rows = [r for r in rows if r["tag"] in ("Verified", "Derived")]
    if none_rows and low_rows:
        st, ev = "只有下限", low_rows[0]
    elif none_rows:
        st, ev = "未揭露", none_rows[0]
    elif not rows and sbc_note:
        return {"status": "未揭露", "cell": None, "file": b.rel, "basis": f"模型沒有股票薪酬輸入列；加回 DCF 列標「{sbc_note}」", "zero": False}
    elif full_rows:
        st, ev = "完整", full_rows[0]
    else:
        return {"status": "未判定", "cell": None, "file": b.rel, "basis": "In 頁找不到可判定的股票薪酬輸入列（沒查其他頁）", "zero": False}
    zero = st == "未揭露" and bool(ev["nums"]) and all(abs(v) < 1e-12 for v in ev["nums"][:1])
    return {"status": st, "cell": ev["cell"], "file": b.rel, "zero": zero,
            "basis": f"{ev['key']}（{ev['tag']}）：" + re.sub(r"；?\s*(?:Drive 04-Gemini[^）；]*|(?:讀數)?見 README[^）；，]*)", "", re.sub(r"https?://\S+", "（網址見模型）", ev["text"]))[:160]}     # 地圖網頁不得含外部網址（check_map.py）


def read_model(folder, tk, tmp):
    x = latest(folder, "xlsx")
    rec = {"folder": folder, "ticker": tk, "status": "ok"}
    h = latest(folder, "html")
    if h:
        rec["html"] = {"file": rel(h[0]), "name": os.path.basename(h[0]), "date": h[1], "version": "v" + h[2], "title": h[3]}
    if x is None:
        rec["status"] = "dist 無現行成品（改版中；_待刪除/ 不計）"
        return rec
    path, date, ver, title = x
    rec.update({"xlsx": rel(path), "date": f"{date[:4]}-{date[4:6]}-{date[6:]}", "version": "v" + ver, "title": title})
    rec["html_matches"] = bool(h and h[2] == ver and h[1] == date)
    b = Book(path, tmp)
    rec["recalculated"] = b.recalculated
    rec["price"] = price_block(b)
    rec["ccy"] = price_ccy(b, rec["price"]["value"]) if rec["price"] else None
    rec["dcf"] = b.one("Val", r"^DCF 目標價（(三)?情境加權", r"加回", single=True)
    rec["comp"] = (b.one("Val", r"^Comparable 目標價（相對倍數調整後", single=True)       # 有「調整後」列者以調整後為進加權的那一列
                   or b.one("Val", r"^Comparable 目標價（", r"只看|A／B／C", single=True))
    rec["tp"] = b.one("Val", r"^(加權)?目標價（DCF 與.{0,6}(Comparable|同業本益比) ?加權", single=True)
    rec["upside"] = b.one("Val", r"^(上檔空間(（相對現價）|：加權目標價)|加權目標價上檔空間)", single=True)
    rec["rating"] = b.one("Val", r"^估值評等", r"觸發|強力買進或強力放空|須診斷", kind="str")
    rec["rec"] = b.one("Val", r"^投資建議(?!為)", kind="str")
    rec["gate"] = gate_block(b)
    rec["scen"] = scen_prices(b)
    rec["sbc_dcf"], rec["sbc_abc"], rec["sbc_note"] = sbc_dcf(b)
    rec["ai_net"] = ai_net(b)
    if rec["ai_net"]:
        bt = basis_table().get(tk)
        if not bt:
            raise SystemExit(f"data/ai_net_basis.csv 沒有 {tk}：新增公司要補 AI 淨效果口徑")
        rec["ai_net"].update({"basis": bt["口徑"], "unit": bt["單位"], "rev_kind": bt["營收列"], "rev": ai_net_revenue(b, rec["ai_net"], bt["營收列"])})
    rec["sbc_status"] = sbc_status(b, rec["sbc_note"])
    rec["rel_used"] = rel_used(b)
    rec["missing"] = [k for k in ("price", "dcf", "comp", "tp", "upside", "rating", "rec", "scen", "sbc_dcf", "ai_net")
                      if not rec.get(k)] + (["gate"] if not rec["gate"]["basis"] else [])
    return rec


def relmult(folder):
    p = os.path.join(SW, "data", "relmult_hist", "out", folder + ".json")
    if not os.path.exists(p):
        return None
    d = json.load(open(p, encoding="utf-8"))
    g = d["groups"]["all"]
    return {"file": rel(p), "generated": d.get("generated"), "ccy": d.get("currency"), "peers": g.get("peers"),
            "peers_missing": g.get("peers_missing"), "ps_reading": g.get("ps_reading"), "psg_reading": g.get("psg_reading"),
            "geo_base": g.get("geo_base"), "base_source": g.get("base_source"), "divergence": g.get("divergence"),
            "divergence_gt_30pct": g.get("divergence_gt_30pct"), "valid_points": g.get("valid_points"),
            "sens": g.get("sens"), "gaps": d.get("gaps"), "groups": [k for k in d["groups"] if k != "all"]}


# 模型同業比較實際採用的「對同業倍數」：單一倍數者讀 In 頁基準欄；分部各用一個倍數者讀 Val 頁按營收加權的合計列。
REL_VAL = r"^(歷史相對倍數 rel_mult (依分部營收加權|的加權平均)|rel_mult 依分部營收加權)"
REL_KEYS = ("rel_use", "cm_adj", "rel_adj", "rel_mult", "rm_adj", "pe_rel", "rel_m", "rel_c")     # rel_c：Palantir 兩分部同值


def rel_used(b):
    h = b.one("Val", REL_VAL)
    if h:
        return {"value": h["value"], "cell": h["cell"], "weighted": True}
    rows = {r[0].value: r for r in b.wb["In"].iter_rows() if isinstance(r[0].value, str)}
    for k in REL_KEYS:
        if k in rows and isinstance(rows[k][4].value, (int, float)):
            return {"value": rows[k][4].value, "cell": f"In!{rows[k][4].coordinate}", "weighted": False}
    raise SystemExit(f"{b.rel}：找不到同業比較採用的相對倍數（補 REL_KEYS 或 REL_VAL）")


# ---------- 單位經濟 ----------
ARCH = [("L", "按人力計價", "IT 服務、BPO"), ("S", "按席位計價", "CRM、設計與生產力、人資、工作流"),
        ("A", "查詢型廣告", "數位廣告中的搜尋等查詢型廣告"), ("U", "按用量計價", "資料平台"), ("P", "按防護範圍計價", "資安")]
YEAR_COL = {2026: "D", 2030: "H", 2032: "J"}
SUBS5 = [("IT", "ITS", "L"), ("CRM", "CRM", "S"), ("AD", "ADS", "A"), ("DATA", "DATA", "U"), ("SEC", "SEC", "P")]


def unit_econ(tmp):
    fs = sorted(glob.glob(os.path.join(SW, "unit_economics", "dist", "*.xlsx")))
    fs = [f for f in fs if art_key(os.path.basename(f))]
    if not fs:
        return None
    path = max(fs, key=lambda f: art_key(os.path.basename(f)))
    rc = recalc(path, tmp)
    wb = openpyxl.load_workbook(rc, data_only=True)
    errs = [(ws.title, c.coordinate) for ws in wb for r in ws.iter_rows() for c in r
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    m = NAME_RE.match(os.path.basename(path))
    out = {"file": rel(path), "date": f"{m.group(1)[:4]}-{m.group(1)[4:6]}-{m.group(1)[6:]}", "version": "v" + m.group(3),
           "recalc_errors": len(errs), "archetypes": [], "subs": []}

    def rowcode(ws, code):
        for row in ws.iter_rows(min_col=1, max_col=10):
            if row[0].value == code:
                return row
        return None

    for letter, name, scope in ARCH:
        ws = wb[letter]
        title = str(ws["A1"].value or "")
        o = {"code": letter, "name": name, "scope": scope, "title": title[:60]}
        for key in ("netr", "gm", "infsh", "incrr", "erosr", "infr"):
            r = rowcode(ws, key)
            if r is None:
                continue
            o[key] = {str(y): {"value": r[openpyxl.utils.column_index_from_string(c) - 1].value,
                                "cell": f"{letter}!{c}{r[0].row}"} for y, c in YEAR_COL.items()}
            o[key + "_label"] = str(r[1].value)
        out["archetypes"].append(o)
    # 一次只動一個假設（Sens 頁）：每個原型 2030 年淨效果的最低與最高，以及對應的輸入
    ws = wb["Sens"]
    rows = list(ws.iter_rows(min_row=4))
    hdr = {str(c.value): k for k, c in enumerate(rows[0]) if c.value is not None}
    for o in out["archetypes"]:
        lo = hi = None
        for r in rows[1:]:
            if r[0].value in (None, "基準"):
                continue
            for side in ("低案", "高案"):
                c = r[hdr[f'{o["code"]} {side}']]
                if isinstance(c.value, (int, float)):
                    x = {"value": c.value, "cell": f"Sens!{c.coordinate}", "input": r[0].value, "label": str(r[1].value)}
                    lo = x if lo is None or x["value"] < lo["value"] else lo
                    hi = x if hi is None or x["value"] > hi["value"] else hi
        o["sens2030"] = {"lo": lo, "hi": hi}
    # 只改一個 IT 服務假設時，五個次產業合計淨效果（2030 年，十億美元）的最低與最高
    if "合計 低案" not in str(rows[0][15].value) or "高案" not in str(rows[0][16].value):
        raise SystemExit("單位經濟 Sens 頁：P、Q 欄不是次產業合計（版面改了？）")
    v = [{"value": r[k].value, "cell": f"Sens!{r[k].coordinate}", "input": r[0].value, "label": str(r[1].value)}
         for r in rows[1:] if str(r[0].value).startswith(("L_", "SI_IT_")) for k in (15, 16) if isinstance(r[k].value, (int, float))]
    out["it_total2030"] = {"lo": min(v, key=lambda x: x["value"]), "hi": max(v, key=lambda x: x["value"])}
    # 頁面要引用的假設值（In 頁：名稱、低、基準、高）
    want = {"L_a26", "S_ad32", "S_cap"} | {f"SI_{c}_pool" for c, _, _ in SUBS5} | {f"SI_{c}_g" for c, _, _ in SUBS5}
    out["inputs"] = {r[0].value: {"lo": r[3].value, "value": r[4].value, "hi": r[5].value, "tag": r[6].value, "label": r[1].value, "cell": f"In!E{r[0].row}"}
                     for r in wb["In"].iter_rows() if r[0].value in want}
    if set(out["inputs"]) != want:
        raise SystemExit(f"單位經濟 In 頁缺輸入：{sorted(want - set(out['inputs']))}")
    ws = wb["次產業"]
    for code, sub, letter in SUBS5:
        o = {"code": sub, "ue_code": code, "archetype": letter}
        head = rowcode(ws, code)
        o["label"] = str(head[1].value) if head else ""
        for key in ("base", "pen", "incr", "eros", "inf", "net", "xfer", "netsh"):
            r = rowcode(ws, f"SI_{code}_{key}")
            if r is None:
                continue
            o[key] = {str(y): {"value": r[openpyxl.utils.column_index_from_string(c) - 1].value,
                                "cell": f"次產業!{c}{r[0].row}"} for y, c in YEAR_COL.items()}
            o[key + "_unit"] = str(r[2].value)
        out["subs"].append(o)
    return out


# ---------- Adoptonomics（AI 營收占比、省工時、淨留存率；一律讀它的最新成品，不手抄） ----------
def adoptonomics(tmp):
    base = os.path.join(SW, "adoptonomics")
    fs = [f for f in glob.glob(os.path.join(base, "dist", "*.xlsx")) if art_key(os.path.basename(f))]
    if not fs:
        raise SystemExit("找不到 adoptonomics/dist 成品")
    path = max(fs, key=lambda f: art_key(os.path.basename(f)))
    wb = openpyxl.load_workbook(path, data_only=True)
    if not any(isinstance(c.value, (int, float)) for r in wb["Basket"].iter_rows(min_row=6, max_row=20, min_col=11, max_col=11) for c in r):
        wb = openpyxl.load_workbook(recalc(path, tmp), data_only=True)      # 無快取值才重算
    out = {"file": rel(path), "version": "v" + NAME_RE.match(os.path.basename(path)).group(3)}
    ws, med, n, share, on = wb["Basket"], None, None, {}, False
    for r in ws.iter_rows():
        a = r[0].value
        if not isinstance(a, str):
            on = False
            continue
        if a.startswith("最新占比中位數（非同源）"):
            med = {"value": r[1].value, "cell": f"Basket!{r[1].coordinate}"}
        elif a.startswith("有占比的公司數"):
            n = r[1].value
        elif a == "序列 ID" and r[3].value == "占比 %":
            on = True
        elif on and isinstance(r[3].value, (int, float)):
            share[r[1].value] = {"value": r[3].value, "period": str(r[2].value), "label": r[7].value, "cell": f"Basket!{r[3].coordinate}"}
    if not (med and isinstance(med["value"], (int, float)) and n and share):
        raise SystemExit(f"{out['file']}：Basket 頁找不到 AI 營收占比中位數或逐家占比（版面改了？）")
    out.update({"median": med, "n": int(n), "share": share})
    ts = {}
    for r in wb["TS"].iter_rows():
        if r[0].value in ("R1_RPS_TS", "R1_RPS_TS_CM") and isinstance(r[3].value, (int, float)):
            cur = ts.get(r[0].value)
            if cur is None or str(r[2].value) > cur["period"]:
                ts[r[0].value] = {"value": r[3].value, "period": str(r[2].value), "cell": f"TS!{r[3].coordinate}"}
    if len(ts) != 2:
        raise SystemExit(f"{out['file']}：TS 頁找不到省工時實測（R1_RPS_TS、R1_RPS_TS_CM）")
    out["hours_saved"] = {"all": ts["R1_RPS_TS"], "cm": ts["R1_RPS_TS_CM"]}
    nrr = {}
    with open(os.path.join(base, "data", "subst_nrr.csv"), encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            if r["公司"] not in nrr or r["期末日"] > nrr[r["公司"]]["period"]:
                nrr[r["公司"]] = {"value": float(r["淨留存率"]), "period": r["期末日"]}
    out["nrr"] = nrr
    risk = {}
    with open(os.path.join(base, "data", "subst_risk.csv"), encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            risk[r["代號"]] = r["等級"]
    out["subst_risk"] = risk
    return out


def main():
    global INCLUDE_SUPERSEDED, OUT
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--include-superseded", action="store_true", help="開發測試：連 _待刪除/ 也找（不得用於正式建置）")
    ap.add_argument("--out", help="輸出路徑（測試用）")
    a = ap.parse_args()
    INCLUDE_SUPERSEDED = a.include_superseded
    if a.out:
        OUT = a.out
    tmp = tempfile.mkdtemp()
    try:
        models = {}
        for folder, tk in MODELS:
            rec = read_model(folder, tk, tmp)
            rec["relmult"] = relmult(folder)
            models[tk] = rec
        out = {"generated": datetime.date.today().isoformat(), "models": models, "unit_econ": unit_econ(tmp), "adoptonomics": adoptonomics(tmp)}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    print(f"寫出 {rel(OUT)}：{len(models)} 家")
    for tk, m in models.items():
        print(f"  {tk:7s} {m['folder']:12s} {m.get('version','—'):7s} {m['status']}  缺值：{m.get('missing', '—')}")


if __name__ == "__main__":
    main()
