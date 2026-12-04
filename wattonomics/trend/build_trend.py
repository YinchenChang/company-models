#!/usr/bin/env python3
"""Wattonomics 網頁開頭趨勢帶（W1–W5）的趨勢活頁簿產生與核對。

規格：docs/plan/nomics趨勢圖規格.md；同時適用 docs/plan/高不確定性預估工作原則.md
（實績與本庫基準分開畫；證據到哪，實線畫到哪）。共用程式在 tools/trend_charts/。

用法（在 repo 根目錄）：
    python3 wattonomics/trend/build_trend.py              # 產生趨勢活頁簿並寫 CURRENT
    python3 wattonomics/trend/build_trend.py --verify     # 把現行趨勢活頁簿逐點對回基準與公司模型檔（不同即結束碼 1）
    python3 wattonomics/trend/build_trend.py --reseed     # 由公司模型檔重抄 seed_actuals.csv（公司模型升版或新一季財報滾入後）

資料權威（擇一為準）：**基準活頁簿** `wattonomics/model/CURRENT` 指向的 xlsx（LibreOffice 重算後的儲存值）。
具名範圍另與 `wattonomics/data/CURRENT_SNAPSHOT` 快照的 names 交叉比對，兩者不同即停。
本程式不改基準活頁簿、不新增具名範圍、不升基準版號。

圖上每一點的值只有三種來路：
  1. 直接抄一個基準儲存格（來源欄＝「檔名｜名稱 WIF_…｜工作表!儲存格」或「檔名｜工作表!儲存格」）。
  2. 直接抄或加總 seed_actuals.csv 登錄的公司模型歷史頁儲存格（來源欄逐格列出）。
  3. 為了與季度實績同軸，把基準的曆年值加總後 ÷ 4（標 Derived，備註以「算式：」開頭寫明）。
除此之外不做任何計算（不算成長率、不算比值）。圖卡的讀數文字由 Trend 表內某一點的值格式化而成；
摘要（v1.1；≤120 字）裡的數字也只取 Trend 表該圖某一點的顯示值（trend_svg.fmt），走勢描述逐句對基準值斷言，不符即停。

v1.1 版面（規格第 2、3 節；Andy 2026-12-04）：一張圖一列；每個序列指定「軸」（左／右）、「畫法」（線／柱／堆疊柱）、
「標籤」（是＝圖上直接標數字）。流量（年新增、當年金額、單季金額）畫柱並標數字，存量與比率畫線。

--verify 兩層：
  (甲) 逐點定位核對：只看趨勢活頁簿 Trend 表的「來源」「備註」欄，重新打開來源檔讀儲存格，照備註的算式重算，
       與「值」比對；具名範圍另核對名稱仍指向同一儲存格、且與快照 names 同值。
  (乙) 重產比對：由基準與種子檔重產全部圖卡與點，與趨勢活頁簿逐欄比對（含讀數、圖說、備註文字）。
"""
from __future__ import annotations

import argparse
import csv
import glob
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "tools", "trend_charts"))

import openpyxl  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from trend_svg import CHART_COLS, POINT_COLS, _rows, fmt  # noqa: E402
from trend_xlsx import write_trend_xlsx  # noqa: E402

TREND_DATE = "20261204"
TREND_SEQ = "t2"
SEED = os.path.join(HERE, "seed_actuals.csv")
SEED_COLS = ["圖號", "成分", "期間", "x", "值", "單位", "性質", "標記", "檔案", "工作表", "儲存格", "列標籤", "欄標題", "原標記", "備註"]
SEP = "；"  # 來源欄內多個儲存格的分隔


# ── 讀檔 ───────────────────────────────────────────────────

class Book:
    """唯讀開啟一個 xlsx（儲存值），記住相對 repo 的路徑。"""
    _cache: dict = {}

    def __init__(self, rel: str):
        self.rel = rel
        self.wb = openpyxl.load_workbook(os.path.join(ROOT, rel), data_only=True)

    @classmethod
    def get(cls, rel: str) -> "Book":
        if rel not in cls._cache:
            cls._cache[rel] = Book(rel)
        return cls._cache[rel]

    def cell(self, sheet: str, addr: str):
        return self.wb[sheet][addr].value

    def name_dest(self, name: str):
        """具名範圍 → (工作表, 儲存格)；不存在或不是單一儲存格回傳 None。"""
        if name not in self.wb.defined_names:
            return None
        dest = list(self.wb.defined_names[name].destinations)
        if len(dest) != 1 or ":" in dest[0][1]:
            return None
        return dest[0][0], dest[0][1].replace("$", "")


def base_rel() -> str:
    return "wattonomics/model/" + open(os.path.join(ROOT, "wattonomics/model/CURRENT"), encoding="utf-8").read().split()[0]


def snapshot_names() -> tuple[str, dict]:
    f = open(os.path.join(ROOT, "wattonomics/data/CURRENT_SNAPSHOT"), encoding="utf-8").read().split()[0]
    d = json.load(open(os.path.join(ROOT, "wattonomics/data", f), encoding="utf-8"))
    return f, d


def base_version(rel: str) -> str:
    m = re.search(r"_Wattonomics_(v[\d.]+)\.xlsx$", rel)
    if not m:
        raise SystemExit(f"停止：基準檔名看不出版號：{rel}")
    return m.group(1)


def is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def same(a, b) -> bool:
    return is_num(a) and is_num(b) and abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b))


# ── 來源字串（機器可讀回） ────────────────────────────────

def ref_name(rel: str, name: str, sheet: str, addr: str) -> str:
    return f"{rel}｜名稱 {name}｜{sheet}!{addr}"


def ref_cell(rel: str, sheet: str, addr: str) -> str:
    return f"{rel}｜{sheet}!{addr}"


REF_RE = re.compile(r"^(?P<file>[^｜]+\.xlsx)｜(?:名稱 (?P<name>\w+)｜)?(?P<sheet>[^!｜]+)!(?P<cell>[A-Z]+\d+)$")


def parse_refs(src: str) -> list[dict]:
    out = []
    for part in str(src).split(SEP):
        m = REF_RE.match(part.strip())
        if not m:
            raise ValueError(f"來源欄無法解析：{part!r}")
        out.append(m.groupdict())
    return out


# ── 種子檔：公司模型歷史頁的季度資本支出實績 ─────────────

# 每家取哪一列：口徑對齊 Wattonomics CapexGW「曆年資本支出」所用的口徑
# （Microsoft 公司口徑含融資租賃、Alphabet 購置不動產與設備、Amazon 現金淨額、Meta 含融資租賃本金）。
# 四家的季度都與曆季對齊（Microsoft 財年季＝曆季，欄標題附月份）。Oracle 財年季比曆季早一個月、
# CoreWeave 與 Nebius 的歷史頁只有 2026 年的季度，本輪不納入（見 README「趨勢帶」）。
QUARTERS = ["2024Q4", "2025Q1", "2025Q2", "2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3"]
SEED_MAP = [
    # 成分, 模型資料夾, 工作表, 列, 列標籤, 第一季所在欄(1 起算), 標記欄, 採用標記, 各欄標題須含的字樣
    ("Microsoft", "microsoft", "Q", 43, "資本支出（公司口徑：含融資租賃，法說值）", 2, "N", "Interested-party",
     ["2024-12", "2025-03", "FY25Q4", "2025-09", "FY26Q2", "2026-03", "FY26Q4", "2026-09"]),
    ("Alphabet", "alphabet", "Q", 46, "資本支出（購置不動產與設備）", 2, "O", "Interested-party", QUARTERS),
    ("Amazon", "amazon", "Q", 48, "資本支出（現金，淨額＝購置 − 出售及獎勵）", 6, "R", "Derived", QUARTERS),
    ("Meta", "meta", "Q", 40, "資本支出（含融資租賃本金；公司口徑）", 2, "O", "Derived", QUARTERS),
]


def qx(period: str) -> float:
    """季末的 x（年的小數）：2026Q3 → 2026.75。"""
    return int(period[:4]) + int(period[5]) / 4


def reseed() -> None:
    rows = []
    for comp, folder, sheet, r, label, c0, tagcol, tag, heads in SEED_MAP:
        files = sorted(glob.glob(os.path.join(ROOT, folder, "dist", "*.xlsx")))
        if len(files) != 1:
            raise SystemExit(f"停止：{folder}/dist 應只有一個現行 xlsx，找到 {len(files)} 個")
        rel = os.path.relpath(files[0], ROOT).replace(os.sep, "/")
        b = Book.get(rel)
        got = str(b.cell(sheet, f"A{r}") or "").strip()
        if got != label:
            raise SystemExit(f"停止：{rel} {sheet}!A{r} 列標籤為「{got}」，預期「{label}」（列位移動，請更新 SEED_MAP）")
        orig_tag = str(b.cell(sheet, f"{tagcol}{r}") or "").strip()
        if tag not in orig_tag:
            raise SystemExit(f"停止：{rel} {sheet}!{tagcol}{r} 標記為「{orig_tag}」，不含預期的「{tag}」")
        for i, q in enumerate(QUARTERS):
            col = get_column_letter(c0 + i)
            head = str(b.cell(sheet, f"{col}3") or "").strip()
            if heads[i] not in head:
                raise SystemExit(f"停止：{rel} {sheet}!{col}3 欄標題為「{head}」，預期含「{heads[i]}」")
            v = b.cell(sheet, f"{col}{r}")
            if not is_num(v):
                raise SystemExit(f"停止：{rel} {sheet}!{col}{r} 不是數字")
            rows.append({"圖號": "W3", "成分": comp, "期間": q, "x": qx(q), "值": v, "單位": "US$B", "性質": "實績", "標記": tag,
                         "檔案": rel, "工作表": sheet, "儲存格": f"{col}{r}", "列標籤": label, "欄標題": head, "原標記": orig_tag,
                         "備註": "公司模型歷史頁（Q 頁）季度實績；值由 --reseed 從該儲存格抄出"})
    with open(SEED, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=SEED_COLS)
        w.writeheader()
        w.writerows(rows)
    print(f"已重抄 {os.path.relpath(SEED, ROOT)}：{len(rows)} 列")


def load_seed() -> list[dict]:
    """讀種子檔，並逐列對回公司模型檔（值、列標籤不同即停）。"""
    rows = list(csv.DictReader(open(SEED, encoding="utf-8")))
    for r in rows:
        for k in SEED_COLS:
            if not str(r.get(k) or "").strip():
                raise SystemExit(f"停止：seed_actuals.csv 有空欄「{k}」：{r}")
        r["值"], r["x"] = float(r["值"]), float(r["x"])
        path = os.path.join(ROOT, r["檔案"])
        if not os.path.exists(path):
            raise SystemExit(f"停止：種子列的來源檔不存在（公司模型已升版？請 --reseed）：{r['檔案']}")
        b = Book.get(r["檔案"])
        v = b.cell(r["工作表"], r["儲存格"])
        if not same(v, r["值"]):
            raise SystemExit(f"停止：種子值 {r['值']} ≠ {r['檔案']} {r['工作表']}!{r['儲存格']}＝{v}")
        lab = str(b.cell(r["工作表"], "A" + re.sub(r"[A-Z]+", "", r["儲存格"])) or "").strip()
        if lab != r["列標籤"]:
            raise SystemExit(f"停止：{r['檔案']} {r['工作表']}!{r['儲存格']} 的列標籤已變為「{lab}」")
    return rows


# ── 由基準與種子產生圖卡與點 ─────────────────────────────

PLAYERS_W3 = [("Microsoft", "msft", 18), ("Alphabet", "googl", 50), ("Amazon", "amzn", 82), ("Meta", "meta", 114)]
PLAYERS_W4 = [("Microsoft", "msft"), ("Alphabet", "googl"), ("Amazon", "amzn"), ("Meta", "meta"), ("Oracle", "orcl"), ("CoreWeave", "crwv")]
YEARCOL_CAPEXGW = {2024: "E", 2025: "F", 2026: "G", 2027: "H"}  # CapexGW 第 3 列：D＝2023 … M＝2032

# 哪些線要在圖上直接標數字（柱一律標；線只標不會擠的；見 README「趨勢帶」）
# （2026-12-04 看截圖後定：線上每點都標會和柱上數字疊在一起，所以只標下列各點；其餘數值看滑鼠提示或趨勢活頁簿）
W1_YE_LAB_FROM = 2025                       # W1 年底上線（主路徑）：2025 年起每點標；2024 年的點與柱上數字重疊，不標。只計站點證據的線不標
W2_LINE_LAB_YEAR = {"當年尚需新融資": 2027, "累計尚未安排": 2028}   # W2 右軸兩條線：只標各自最高的一年（build 內斷言確為最高）
W3_PATH_LAB = {"25Q1", "26Q4", "27Q4"}      # W3 模型路徑：同年四季同值，每年只標一點；2024Q4 的點落在柱內，不標
# W4：每家只標最新一點（各線的最後一年）
SUMMARY_MAX = 120
# 摘要裡不是 Trend 點值的數字，逐一列出依據（build 內另有斷言）
SUMMARY_OTHER = {"W2": {"11": "家數；Gap!A659「11 家代表玩家」"}}
SUMMARY_BASE_NAMES = {"W2": ["WIF_Gap_OpenCash"]}  # 摘要引用的基準具名範圍（顯示值）


def build() -> tuple[dict, list[dict], list[dict], list[str]]:
    brel = base_rel()
    ver = base_version(brel)
    B = Book.get(brel)
    bfile = os.path.basename(brel)
    snap_file, snap = snapshot_names()
    if snap["source"]["file"] != bfile:
        raise SystemExit(f"停止：快照 {snap_file} 的來源檔 {snap['source']['file']} ≠ 現行基準 {bfile}")
    names = snap["names"]
    pts: list[dict] = []

    def nm(name: str):
        """讀一個具名範圍：回傳 (值, 來源字串)。活頁簿與快照不同即停；空白回傳 (None, None)。"""
        d = B.name_dest(name)
        if d is None:
            raise SystemExit(f"停止：基準活頁簿沒有單格具名範圍 {name}")
        v = B.cell(*d)
        if name not in names:
            raise SystemExit(f"停止：快照沒有名稱 {name}")
        sv = names[name]
        if v is None and sv is None:
            return None, None
        if isinstance(v, str) or isinstance(sv, str):
            if v != sv:
                raise SystemExit(f"停止：{name} 活頁簿「{v}」≠ 快照「{sv}」")
            return v, ref_name(brel, name, *d)
        if not same(v, sv):
            raise SystemExit(f"停止：{name} 活頁簿 {v} ≠ 快照 {sv}")
        return v, ref_name(brel, name, *d)

    def add(cid, series, period, x, v, unit, kind, tag, src, note="", axis="左", draw="線", lab=""):
        if not is_num(v):
            raise SystemExit(f"停止：{cid}／{series}／{period} 沒有數值")
        pts.append({"圖號": cid, "序列": series, "期間": str(period), "x": x, "值": v, "單位": unit, "性質": kind,
                    "標記": tag, "軸": axis, "畫法": draw, "標籤": lab, "來源": src, "備註": note})
        return v

    def add_name(cid, series, year, name, unit, kind="基準", tag="Derived", note="", **style):
        v, src = nm(name)
        return add(cid, series, year, year, v, unit, kind, tag, src, note, **style)

    def pt(cid, series, period):
        return next(p for p in pts if p["圖號"] == cid and p["序列"] == series and p["期間"] == str(period))

    # ── W1 市場上線 IT GW（P）────────────────────────────
    ev = {}
    for y in range(2026, 2031):
        ev[y] = tuple(nm(f"WIF_Evidence{s}_{y}")[0] for s in ("", "_Lo", "_Hi"))
    thr = None
    for r in snap["rows"]:
        if r.get("id") == "coord_thr":
            thr = r["values"][1]
    if thr != 0.5:
        raise SystemExit(f"停止：協調門檻 coord_thr 基準值為 {thr}，圖說寫的是 50%，請更新圖說")
    # 圖說對證據比例的定性描述須與基準值相符，不符即停（基準升版後強迫重看圖說）
    if not (ev[2026][1] > thr and ev[2027][1] < thr < ev[2027][2] and ev[2028][1] < thr < ev[2028][2]
            and all(0.15 < ev[y][i] < 0.25 for y in (2029, 2030) for i in range(3))):
        raise SystemExit("停止：WIF_Evidence 的低／高值與 W1 圖說的描述（2026 高於門檻、2027–2028 跨門檻、2029–2030 約兩成）不符，請更新圖說")
    # 圖說寫「2026–2029 的差距來自資本支出推得的量、2030–2032 來自成長率收斂」：對 Deploy 第 5 列（主路徑調整）斷言
    if "主路徑調整" not in str(B.cell("Deploy", "A5")) or [B.cell("Deploy", f"{c}3") for c in "GHIJKLM"] != [str(y) for y in range(2026, 2033)]:
        raise SystemExit("停止：Deploy 第 5 列不是「主路徑調整」或年份欄位移動")
    if not (all(B.cell("Deploy", f"{c}5") > 0 for c in "GHIJ") and all(B.cell("Deploy", f"{c}5") == 0 for c in "KLM")):
        raise SystemExit("停止：Deploy 主路徑調整的年份範圍已非 2026–2029，請更新 W1 圖說")
    n_w1 = ("活頁簿 Deploy 頁整列標「基準」；2024–2025 來自站點觀測與第三方推估（In 頁 Epoch 列標 Analogy），不是公司公布的實績，所以不畫實線。"
            "承重輸入：k_chip2it〔Analogy〕、ai_sh、lag_on、inv_on〔Assumed〕；2030–2032 年底值＝前一年年底 ×（1＋g），g 線性收斂到 g_lt〔Assumed 0.05／0.1／0.15〕。"
            "活頁簿沒有市場 GW 輸出層的低／高值，未畫區間。")
    for y in range(2024, 2033):
        add_name("W1", "年底上線（主路徑）", y, f"WIF_MktGW_YE_{y}", "IT GW", note=n_w1, axis="右", draw="線", lab=("是" if y >= W1_YE_LAB_FROM else ""))
    for y in range(2024, 2033):
        add_name("W1", "年底上線（只計站點證據）", y, f"WIF_MktGW_YE_A_D0_SiteOnly_{y}", "IT GW",
                 note="SiteOnly：只計園區站點證據（甲）。與主路徑的差距：2026–2029 年＝由資本支出推得、尚無站點證據的量（Deploy 第 5 列主路徑調整）；"
                      "2030–2032 年＝主路徑以成長率外推（前一年年底 × g，g 收斂到 g_lt〔Assumed〕）超出站點證據加總的部分。" + n_w1,
                 axis="右", draw="線")
    for y in range(2024, 2033):
        extra = ""
        if y in ev:
            extra = (f"該年證據比例 WIF_Evidence_{y}＝{fmt(ev[y][0])}（低 {fmt(ev[y][1])}、高 {fmt(ev[y][2])}；"
                     f"分母含主路徑年新增與覆蓋缺口，門檻 50%）。")
        elif y > 2030:
            extra = "該年沒有證據比例（WIF_Evidence 只量到 2030），屬外推。"
        add_name("W1", "年新增（主路徑，毛額）", y, f"WIF_MktGW_Add_{y}", "IT GW／年", note=extra + "毛額，未扣汰換；不含新納入存量。" + n_w1,
                 axis="左", draw="柱", lab="是")
    # 新納入存量（Deploy 第 6 列）：進年底線、不進年新增，所以該年年底線的增量大於柱。圖說列出有值的年份，對基準斷言
    if str(B.cell("Deploy", "A6")).strip() != "新納入存量" or [B.cell("Deploy", f"{c}3") for c in "EFGHIJKLM"] != [str(y) for y in range(2024, 2033)]:
        raise SystemExit("停止：Deploy 第 6 列已不是「新納入存量」或年份欄位移動，請更新 W1 圖說")
    newin = {y: B.cell("Deploy", f"{c}6") for y, c in zip(range(2024, 2033), "EFGHIJKLM")}
    if not (newin[2024] > 0 and newin[2025] > 0 and all(newin[y] == 0 for y in range(2026, 2033))):
        raise SystemExit("停止：Deploy 新納入存量有值的年份已非 2024、2025，請更新 W1 圖說")
    ye_, ad_ = (lambda y: next(p["值"] for p in pts if p["圖號"] == "W1" and p["序列"] == "年底上線（主路徑）" and p["期間"] == str(y))), \
               (lambda y: next(p["值"] for p in pts if p["圖號"] == "W1" and p["序列"] == "年新增（主路徑，毛額）" and p["期間"] == str(y)))
    if not same(ye_(2025) - ye_(2024), ad_(2025) + newin[2025]):
        raise SystemExit("停止：2025 年底線增量 ≠ 年新增 ＋ 新納入存量，請更新 W1 圖說")
    w1_read = next(p for p in pts if p["圖號"] == "W1" and p["序列"] == "年底上線（主路徑）" and p["期間"] == "2026")

    # ── W2 資金缺口（A）──────────────────────────────────
    # 承重輸入（核對後改準）：現行主讀法下，七家的需要合計＝CapexGW 曆年資本支出（採用來源 2026–2030 皆 Y9＝個股模型基準），
    # AI 段＝CapexGW 曆年 AI 資本支出（＝資本支出 × AI 占比），非 AI 段＝兩者相減；不是 GW × 每 GW 成本。以下逐家斷言。
    SEVEN = [("Microsoft", "msft", 80, 76, 18), ("Alphabet", "googl", 135, 131, 50), ("Amazon", "amzn", 190, 186, 82), ("Meta", "meta", 245, 241, 114),
             ("Oracle", "orcl", 305, 301, 146), ("CoreWeave", "crwv", 366, 362, 178), ("Nebius", "nbis", 426, 422, 210)]
    for comp, key, r_need, r_ai, r_cy in SEVEN:
        if (B.cell("Gap", f"B{r_need}"), B.cell("Gap", f"B{r_ai}"), B.cell("CapexGW", f"B{r_cy}"), B.cell("CapexGW", f"B{r_cy + 3}"),
                B.cell("CapexGW", f"B{r_cy - 4}")) != (f"{key}_need", f"{key}_ai", f"{key}_cy", f"{key}_ai", f"{key}_insrc"):
            raise SystemExit(f"停止：{comp} 在 Gap／CapexGW 的列位已變，請重看 W2 承重輸入")
        for c in "GHIJK":  # 2026–2030
            if B.cell("CapexGW", f"{c}{r_cy - 4}") != "Y9" or not same(B.cell("Gap", f"{c}{r_need}"), B.cell("CapexGW", f"{c}{r_cy}")) \
                    or not same(B.cell("Gap", f"{c}{r_ai}"), B.cell("CapexGW", f"{c}{r_cy + 3}")):
                raise SystemExit(f"停止：{comp} 2026–2030 的需要合計已不等於 CapexGW 曆年資本支出（或採用來源非 Y9），請更新 W2 備註與圖說")
    # AI 占比：五家用 ai_sh、Amazon 用 ai_amzn、Oracle 用個股模型 AI ÷ 資本支出合計（CapexGW <玩家>_aish 列的公式）
    BF = openpyxl.load_workbook(os.path.join(ROOT, brel)).__getitem__("CapexGW")
    for comp, key, _, _, r_cy in SEVEN:
        fml = str(BF[f"H{r_cy + 1}"].value)
        want = "=ai_amzn" if key == "amzn" else ("=ai_sh" if key != "orcl" else None)
        if B.cell("CapexGW", f"B{r_cy + 1}") != f"{key}_aish" or (want and fml != want) or (key == "orcl" and "In!L191/In!L193" not in fml):
            raise SystemExit(f"停止：{comp} 的 AI 占比來源（CapexGW!H{r_cy + 1}＝{fml}）已變，請更新 W2 備註與圖說")
    par = {}
    for k_, r_ in (("ai_sh", 13), ("ai_amzn", 14)):
        if B.cell("In", f"A{r_}") != k_:
            raise SystemExit(f"停止：In 第 {r_} 列已不是 {k_}")
        par[k_] = (B.cell("In", f"E{r_}"), B.cell("In", f"H{r_}"), B.cell("In", f"I{r_}"), B.cell("In", f"J{r_}"))
    if par["ai_sh"][0] != "Assumed" or par["ai_amzn"][0] != "Derived":
        raise SystemExit("停止：ai_sh／ai_amzn 的標記已變，請更新 W2 備註與圖說")
    ai_txt = (f"AI 占比：Microsoft、Alphabet、Meta、CoreWeave、Nebius 用 ai_sh〔{par['ai_sh'][0]} {fmt(par['ai_sh'][1])}／{fmt(par['ai_sh'][2])}／{fmt(par['ai_sh'][3])}〕，"
              f"Amazon 用 ai_amzn〔{par['ai_amzn'][0]} {fmt(par['ai_amzn'][1])}／{fmt(par['ai_amzn'][2])}／{fmt(par['ai_amzn'][3])}〕，"
              "Oracle FY2027 起用個股模型的 AI ÷ 資本支出合計，FY2026 沒有模型 AI 值、代入 ai_sh（CapexGW 第 147 列）")
    if is_num(B.cell("In", "K191")) or not is_num(B.cell("In", "L191")) or B.cell("In", "A191") != "gcapai_orcl":
        raise SystemExit("停止：Oracle AI 資本支出（In 第 191 列）有值的財年已變，請更新 W2 的 AI 占比說明")
    # 模型公司：OpenAI、Anthropic 的資本支出兩段皆 0（擁有者口徑），但營業現金流計入 11 家合計
    mco = {}
    for key in ("oai", "ant"):
        for y in range(2026, 2031):
            if nm(f"WIF_Gap_Player_{key}_{y}_CapexAI")[0] != 0 or nm(f"WIF_Gap_Player_{key}_{y}_CapexNonAI")[0] != 0:
                raise SystemExit(f"停止：{key} {y} 年的資本支出已非 0，請更新 W2 摘要、備註與圖說")
            mco[key, y] = nm(f"WIF_Gap_Player_{key}_{y}_OCF")[0]
            if not is_num(mco[key, y]):
                raise SystemExit(f"停止：{key} {y} 年沒有營業現金流模型值")
    if not all(mco["oai", y] < 0 for y in range(2026, 2031)):
        raise SystemExit("停止：OpenAI 2026–2030 營業現金流已非各年為負，請更新 W2 摘要")
    def mco_line(y):
        return (f"其中模型公司的營業現金流：OpenAI {fmt(mco['oai', y])}（WIF_Gap_Player_oai_{y}_OCF）、Anthropic {fmt(mco['ant', y])}（WIF_Gap_Player_ant_{y}_OCF）；"
                "兩家在「需要的錢」兩段都是 0（資料中心記在擁有者帳上）。")
    n_w2 = ("11 家代表玩家（不含中國）；公式推得。承重輸入：Microsoft、Alphabet、Amazon、Meta、Oracle、CoreWeave、Nebius 七家的需要合計＝CapexGW 曆年資本支出"
            "（採用來源 2026–2030 皆 Y9＝各家個股模型基準：公司指引加模型假設）；SpaceX／xAI＝個股模型的 AI 與非 AI 資本支出；WhiteFiber 只有 AI；OpenAI、Anthropic 為 0。"
            "各家營業現金流取個股模型基準情境〔Derived〕。" + ai_txt + "；AI 占比只決定 AI／非 AI 兩段怎麼分，不改變合計。"
            "活頁簿沒有這幾列輸出層的低／高值（敏感度另由 tools/gap_sensitivity.py 重算），未畫區間。")
    w2v = {}
    # 「需要的錢」拆成 AI 與非 AI 兩段堆疊柱（Andy 2026-12-04）。活頁簿 Gap 第 709 列：需要合計＝需要①（第 708 列，11 家 AI 資料中心
    # 資本支出）＋需要②（第 703 列＝第 671 列，11 家非 AI 資本支出）。兩段同為 11 家、同為曆年、同一張表的恆等式，所以可以堆疊。
    for row, key in ((708, "mAD0_own"), (703, "mAD0_nai"), (709, "mAD0_need"), (671, "t_nai")):
        if B.cell("Gap", f"B{row}") != key:
            raise SystemExit(f"停止：Gap 第 {row} 列的鍵已非 {key}，請重看 W2 AI／非 AI 拆分")
    if "11 家代表玩家" not in str(B.cell("Gap", "A659")):
        raise SystemExit("停止：Gap!A659 已不是「11 家代表玩家」合計，請更新 W2 摘要")
    # 非 AI 以 0 計的三家：WhiteFiber、OpenAI、Anthropic（Gap 第 465、562、615 列旗標）；七家＝CapexGW 曆年資本支出 − AI
    for row, key in ((465, "wyfi_nai_fb"), (562, "oai_nai_fb"), (615, "ant_nai_fb")):
        if B.cell("Gap", f"B{row}") != key or not all(str(B.cell("Gap", f"{c}{row}") or "").startswith("無模型值（") for c in "GHIJK"):
            raise SystemExit(f"停止：Gap 第 {row} 列（{key}）已不是「無模型值（以 0 計）」，請更新 W2 備註與圖說")
    for y in range(2026, 2031):
        if nm(f"WIF_Gap_NonAIZeroCells_{y}")[0] != 3 or nm(f"WIF_Gap_NonAIFallbackCells_{y}")[0] != 0:
            raise SystemExit("停止：非 AI 以 0 計或以占比替代的格數已變，請更新 W2 備註與圖說")
    n_split = "非 AI 的口徑：七家＝CapexGW 曆年資本支出 − AI；SpaceX／xAI 取個股模型值；WhiteFiber、OpenAI、Anthropic 無模型值、以 0 計。"
    for y in range(2026, 2031):
        w2v["need", y], _ = nm(f"WIF_Gap_Need_A_D0_{y}")
        w2v["own", y], _ = nm(f"WIF_Gap_NeedOwn_A_D0_{y}")
        w2v["nai", y], _ = nm(f"WIF_Gap_NonAI_{y}")
        if not same(w2v["need", y], w2v["own", y] + w2v["nai", y]):
            raise SystemExit(f"停止：{y} 年 需要合計 ≠ AI ＋ 非 AI，不能畫成堆疊柱")
    def split_line(y):
        return (f"{y} 年需要的錢合計 {fmt(w2v['need', y])}（WIF_Gap_Need_A_D0_{y}）＝AI 資料中心 {fmt(w2v['own', y])}（WIF_Gap_NeedOwn_A_D0_{y}）"
                f"＋非 AI 資本支出 {fmt(w2v['nai', y])}（WIF_Gap_NonAI_{y}）；單位 US$B。")
    for y in range(2026, 2031):
        add_name("W2", "需要的錢：AI 資料中心", y, f"WIF_Gap_NeedOwn_A_D0_{y}", "US$B", note=split_line(y) + n_split + n_w2,
                 axis="左", draw="堆疊柱", lab="是")
    for y in range(2026, 2031):
        w2v["ocf", y] = add_name("W2", "營業現金流", y, f"WIF_Gap_OCF_{y}", "US$B", note="11 家全公司合計，不扣股票買回與股利。" + mco_line(y) + n_w2, axis="左", draw="線")
    for y in range(2026, 2031):
        fl = nm(f"WIF_Gap_FinLeaseSrc_{y}")[0]
        w2v["short", y] = add_name("W2", "當年尚需新融資", y, f"WIF_Gap_Short_A_D0_{y}", "US$B",
                                   note=f"＝需要的錢 − 營業現金流 − 推得融資租賃（WIF_Gap_FinLeaseSrc_{y}＝{fmt(fl)}，圖上未畫）；負值＝當年營業現金流有餘。" + mco_line(y) + n_w2,
                                   axis="右", draw="線", lab=("是" if y == W2_LINE_LAB_YEAR["當年尚需新融資"] else ""))
        if not same(w2v["short", y], w2v["need", y] - w2v["ocf", y] - fl):  # 圖說寫的恆等式須成立
            raise SystemExit(f"停止：{y} 年 尚需新融資 ≠ 需要 − 營業現金流 − 推得融資租賃，請更新 W2 圖說")
    opencash = nm("WIF_Gap_OpenCash")[0]
    for y in range(2026, 2031):
        w2v["cum", y] = add_name("W2", "累計尚未安排", y, f"WIF_Gap_CumUnarranged_A_D0_{y}", "US$B",
                 note=f"＝2026 起累計尚需新融資 − 期初現金（WIF_Gap_OpenCash＝{fmt(opencash)}）；已簽未起租租賃與表外合資承諾不作來源。" + n_w2,
                 axis="右", draw="線", lab=("是" if y == W2_LINE_LAB_YEAR["累計尚未安排"] else ""))
    for y in range(2026, 2031):  # 排在最後：前四個序列的顏色與 v1.0 相同（藍、橘、綠、紫），堆疊順序仍是 AI 在下、非 AI 在上
        add_name("W2", "需要的錢：非 AI 資本支出", y, f"WIF_Gap_NonAI_{y}", "US$B", note=split_line(y) + n_split + n_w2,
                 axis="左", draw="堆疊柱", lab="是")
    for sname, yy in W2_LINE_LAB_YEAR.items():
        sp = [p for p in pts if p["圖號"] == "W2" and p["序列"] == sname]
        if max(sp, key=lambda p: p["值"])["期間"] != str(yy):
            raise SystemExit(f"停止：W2「{sname}」的最高點已不在 {yy} 年，請更新 W2_LINE_LAB_YEAR")
    # 摘要寫「2026–2028 年錢不夠、2029 年起營業現金流超過支出」：對基準值斷言
    if not (all(w2v["short", y] > 0 and w2v["need", y] > w2v["ocf", y] for y in (2026, 2027, 2028))
            and all(w2v["short", y] < 0 and w2v["need", y] < w2v["ocf", y] for y in (2029, 2030))):
        raise SystemExit("停止：W2 摘要的走勢描述（2026–2028 不足、2029 起有餘）與基準不符，請更新摘要")
    if not (w2v["cum", 2026] < 0 and same(w2v["cum", 2026], w2v["short", 2026] - opencash)):
        raise SystemExit("停止：2026 年累計尚未安排已非負值、或 ≠ 當年尚需新融資 − 期初現金，請更新 W2 摘要")
    for y in (2024, 2025):  # 圖說寫「2024–2025 有 7、5 家沒有營業現金流模型值」，須與基準相符
        if nm(f"WIF_Gap_OCFMissing_{y}")[0] != {2024: 7, 2025: 5}[y]:
            raise SystemExit("停止：WIF_Gap_OCFMissing 與 W2 圖說不符，請更新圖說")
    for y in range(2026, 2031):
        if nm(f"WIF_Gap_OCFMissing_{y}")[0] != 0:
            raise SystemExit("停止：2026 年後有玩家缺營業現金流模型值，W2 圖說需更新")
    cum = {int(p["期間"]): p for p in pts if p["圖號"] == "W2" and p["序列"] == "累計尚未安排"}
    w2_read = cum[2028]
    if max(cum.values(), key=lambda p: p["值"]) is not w2_read:
        raise SystemExit("停止：累計尚未安排的最高點不在 2028 年，請更新 W2 讀數與圖說")

    # ── W3 季度資本支出實績對模型路徑（A）────────────────
    U3 = "US$B／季"
    seed = [r for r in load_seed() if r["圖號"] == "W3"]
    comps = [c for c, _, _ in PLAYERS_W3]
    # Microsoft 路徑的口徑：CapexGW 第 14 列「採用來源」2024、2025＝Y2（代入；In cap_msft，現金 PP&E），2026 起＝Y9（個股模型，公司口徑含融資租賃）
    if B.cell("CapexGW", "B14") != "msft_insrc" or [B.cell("CapexGW", f"{c}14") for c in "EFGH"] != ["Y2（代入）", "Y2（代入）", "Y9", "Y9"]:
        raise SystemExit("停止：CapexGW 第 14 列 Microsoft 採用來源已變，請更新 W3 圖說與備註")
    for row in (46, 78, 110):
        if [B.cell("CapexGW", f"{c}{row}") for c in "EFGH"] != ["Y9"] * 4:
            raise SystemExit(f"停止：CapexGW 第 {row} 列採用來源已非 Y9，請更新 W3 備註")
    # 圖說寫「2025 年其餘三家實績與路徑相同」：種子四季合計須等於 CapexGW 2025 曆年值
    for comp, key, row in PLAYERS_W3[1:]:
        s4 = sum(r["值"] for r in seed if r["成分"] == comp and r["期間"].startswith("2025"))
        if not same(s4, B.cell("CapexGW", f"F{row}")):
            raise SystemExit(f"停止：{comp} 2025 四季實績合計 {s4} ≠ CapexGW!F{row}，請更新 W3 圖說")
    for q in QUARTERS:
        rs = [r for r in seed if r["期間"] == q]
        if sorted(r["成分"] for r in rs) != sorted(comps):
            raise SystemExit(f"停止：種子檔 {q} 的公司不是 {comps}")
        rs.sort(key=lambda r: comps.index(r["成分"]))
        tag = "Interested-party" if any(r["標記"] == "Interested-party" for r in rs) else ("Derived" if any(r["標記"] == "Derived" for r in rs) else "Verified")
        add("W3", "四家季度實績合計", q[2:], qx(q), sum(r["值"] for r in rs), U3, "實績", tag,
            SEP.join(ref_cell(r["檔案"], r["工作表"], r["儲存格"]) for r in rs), axis="左", draw="柱", lab="是", note=
            "算式：Σ 四格（" + "、".join(f"{r['成分']} {fmt(r['值'])}〔{r['標記']}〕" for r in rs) + "）。合計點的標記取成分中最弱者（成分標記為來源檔 Q 頁該列的標記；"
            "Microsoft 為法說公布的公司口徑值、Alphabet 季度值取自財報新聞稿，來源檔標 Interested-party）。各家口徑不同："
            "Microsoft 公司口徑含融資租賃、Alphabet 購置不動產與設備、Amazon 現金淨額、Meta 含融資租賃本金。"
            "與模型路徑的口徑：Alphabet、Amazon、Meta 各年相同；Microsoft 只有 2026 年起相同，路徑的 2024、2025 財年值是現金 PP&E 口徑（不含融資租賃）。")
    for y in (2024, 2025, 2026, 2027):
        col = YEARCOL_CAPEXGW[y]
        if B.cell("CapexGW", f"{col}3") != str(y) and B.cell("CapexGW", f"{col}3") != y:
            raise SystemExit(f"停止：CapexGW!{col}3 不是 {y}")
        cells = []
        for comp, key, row in PLAYERS_W3:
            if B.cell("CapexGW", f"B{row}") != f"{key}_cy" or "曆年資本支出" not in str(B.cell("CapexGW", f"A{row}")):
                raise SystemExit(f"停止：CapexGW 第 {row} 列不是 {key} 的曆年資本支出")
            v = B.cell("CapexGW", f"{col}{row}")
            if not is_num(v):
                raise SystemExit(f"停止：CapexGW!{col}{row} 不是數字")
            cells.append((comp, v, ref_cell(brel, "CapexGW", f"{col}{row}")))
        tot = sum(v for _, v, _ in cells)
        ms = {2024: "Microsoft 的曆年值由 FY2024、FY2025 換算，兩者都取 In Y2（cap_msft，現金 PP&E，不含融資租賃）。",
              2025: "Microsoft 的曆年值由 FY2025〔In Y2，現金 PP&E〕與 FY2026〔In Y9 個股模型，公司口徑含融資租賃〕各半換算，口徑混用，低於同年公司口徑實績。",
              2026: "Microsoft 的曆年值由 FY2026、FY2027 換算，都取 In Y9 個股模型（公司口徑含融資租賃）。",
              2027: "Microsoft 的曆年值由 FY2027、FY2028 換算，都取 In Y9 個股模型（公司口徑含融資租賃）。"}[y]
        for qn in ((4,) if y == 2024 else (1, 2, 3, 4)):
            q = f"{y}Q{qn}"
            add("W3", "Wattonomics 年度路徑 ÷ 4", q[2:], qx(q), tot / 4, U3, "基準", "Derived",
                SEP.join(s for _, _, s in cells), axis="左", draw="線", lab=("是" if q[2:] in W3_PATH_LAB else ""), note=
                f"算式：Σ 四格 ÷ 4（{y} 曆年資本支出：" + "、".join(f"{c} {fmt(v)}" for c, v, _ in cells) + "；年度值平均分到四季，同年四季同值，不代表季節分布）。"
                "Alphabet、Amazon、Meta 的曆年值＝財年值，取 In Y9 個股模型基準（已結束年度為財報值，未來年度的輸入為公司指引與模型假設，Interested-party）。" + ms)
    w3_read = next(p for p in pts if p["圖號"] == "W3" and p["性質"] == "實績" and p["期間"] == "26Q3")

    # ── W4 資金來源結構（I）──────────────────────────────
    # 逐點回 FundRaw 查分子各列的標記：分子＝公司債＋定期貸款＋GPU 擔保債＋私募信貸＋新增融資租賃＋表外合資＋股權（Funding 頁 AL 欄公式）。
    # 分子各列全為 [Verified] → 實績／Verified；只含 [Verified] 與由財報換算的 [Derived] → 實績／Derived；
    # 只要含 Interested-party 或報導列 → 自揭／Interested-party（空心點）。
    FR = B.wb["FundRaw"]
    if [FR.cell(3, c).value for c in (1, 3, 5, 6, 7, 10, 11, 15)] != ["ID", "鍵", "桶", "項目", "值", "標記", "來源", "採用"]:
        raise SystemExit("停止：FundRaw 表頭欄位已變")
    fraw = [{"id": FR.cell(r, 1).value, "key": FR.cell(r, 3).value, "bucket": str(FR.cell(r, 5).value), "item": FR.cell(r, 6).value,
             "v": FR.cell(r, 7).value, "tag": str(FR.cell(r, 10).value or ""), "src": str(FR.cell(r, 11).value or "")}
            for r in range(4, FR.max_row + 1) if FR.cell(r, 15).value == 1]
    ITEMS = [("bond_issue", "公司債", "J"), ("term_loan", "定期貸款", "K"), ("gpu_debt", "GPU 擔保債", "L"), ("private_credit", "私募信貸", "M"),
             ("jv_offbalance", "表外合資", "P"), ("equity_round", "股權", "R")]
    FUND_ROW0 = {"msft": 5, "googl": 8, "amzn": 11, "meta": 14, "orcl": 17, "crwv": 20}  # Funding 頁各家 2024 列

    def tag_short(t: str) -> str:
        for k in ("Verified", "Derived", "Interested-party", "報導"):
            if k in t:
                return ("Interested-party（記者報導）" if "記者報導" in t else k)
        return t

    w4kind = {}
    for comp, key in PLAYERS_W4:
        for y in (2024, 2025, 2026):
            v, src = nm(f"WIF_Funding_{key}_{y}_gross_ext_pct")
            if v is None:
                continue
            fr = FUND_ROW0[key] + (y - 2024)
            if B.cell("Funding", f"B{fr}") != key or B.cell("Funding", f"C{fr}") != y:
                raise SystemExit(f"停止：Funding 第 {fr} 列不是 {key} {y}")
            plabel = B.cell("Funding", f"D{fr}")
            mine = [r for r in fraw if r["key"] == key and r["bucket"] == str(y)]
            parts, tags, total = [], [], 0.0
            for item, zh, col in ITEMS:
                rs = [r for r in mine if r["item"] == item]
                if not rs:
                    continue
                if not same(sum(r["v"] for r in rs), B.cell("Funding", f"{col}{fr}")):
                    raise SystemExit(f"停止：{key} {y} {item} 的 FundRaw 採用列合計 ≠ Funding!{col}{fr}")
                total += sum(r["v"] for r in rs)
                if any(r["v"] != 0 for r in rs):
                    tags += [tag_short(r["tag"]) for r in rs if r["v"] != 0]
                # 非 Verified 的列附來源名稱（公開頁面不帶下載者註記）
                parts.append(zh + " " + "＋".join(
                    f"{fmt(r['v'])}（{r['id']}〔{tag_short(r['tag'])}〕" + ("" if tag_short(r['tag']) == "Verified" else "，" + re.sub(r"（[^（）]*下載）", "", r['src'])) + "）" for r in rs))
            cash = [r for r in mine if r["item"] == "capex_cash"]
            incl = [r for r in mine if r["item"] == "capex_incl_fl"]
            fln = [r for r in mine if r["item"] == "fin_lease_new"]
            if incl and cash:  # Funding 公式：兩者皆有時，新增融資租賃＝含融資租賃資本支出 − 現金資本支出
                lease = max(0.0, sum(r["v"] for r in incl) - sum(r["v"] for r in cash))
                lrows = incl + cash + fln
                parts.append(f"新增融資租賃 {fmt(lease)}＝含融資租賃資本支出 " + "＋".join(f"{fmt(r['v'])}（{r['id']}〔{tag_short(r['tag'])}〕）" for r in incl)
                             + " − 現金資本支出 " + "＋".join(f"{fmt(r['v'])}（{r['id']}〔{tag_short(r['tag'])}〕）" for r in cash)
                             + ("；另有新增融資租賃列 " + "＋".join(f"{fmt(r['v'])}（{r['id']}〔{tag_short(r['tag'])}〕）" for r in fln) if fln else ""))
            else:
                lease = sum(r["v"] for r in fln)
                lrows = fln
                if fln:
                    parts.append("新增融資租賃 " + "＋".join(f"{fmt(r['v'])}（{r['id']}〔{tag_short(r['tag'])}〕）" for r in fln))
            if lease != 0:
                tags += [tag_short(r["tag"]) for r in lrows]
            total += lease
            if not same(total, B.cell("Funding", f"AL{fr}")):
                raise SystemExit(f"停止：{key} {y} 分子重組 {total} ≠ Funding!AL{fr}＝{B.cell('Funding', f'AL{fr}')}")
            den = incl or cash
            den_txt = "分母（資本支出）" + "＋".join(f"{fmt(r['v'])}（{r['id']}〔{tag_short(r['tag'])}〕）" for r in den)
            if not same(sum(r["v"] for r in den), B.cell("Funding", f"W{fr}")):
                raise SystemExit(f"停止：{key} {y} 分母 ≠ Funding!W{fr}")
            if any(("Interested-party" in t or "報導" in t) for t in tags):
                kind, tag = "自揭", "Interested-party"
                why = "分子含 Interested-party 或媒體報導的列，畫空心點。"
            elif all(t == "Verified" for t in tags):
                kind, tag = "實績", "Verified"
                why = "分子各列皆為公司財報或公告（Verified）。"
            else:
                kind, tag = "實績", "Derived"
                why = "分子各列為公司財報值（Verified）與由同一份財報換算的值（Derived）。"
            w4kind[(comp, y)] = (kind, tag)
            add("W4", comp, y, y, v, "倍", kind, tag, src, axis="左", draw="線", note=
                f"期間＝{plabel}（Funding!D{fr}）。【總額】外部資金 {fmt(total)}（Funding!AL{fr}）÷ 同期資本支出，可大於 1。{why}"
                "分子組成（FundRaw 採用列）：" + "；".join(parts) + "。" + den_txt + "。")
    for comp, _ in PLAYERS_W4:  # 每家只標最新一點
        max((p for p in pts if p["圖號"] == "W4" and p["序列"] == comp), key=lambda p: p["x"])["標籤"] = "是"
    w4_a, w4_b = [next(p for p in pts if p["圖號"] == "W4" and p["序列"] == "Amazon" and p["期間"] == str(y)) for y in (2025, 2026)]
    if not (w4_a["性質"] == w4_b["性質"] == "自揭"):
        raise SystemExit("停止：Amazon 兩點的性質已變，請更新 W4 讀數說明")
    if not any(k == "自揭" for k, _ in w4kind.values()):
        raise SystemExit("停止：W4 已無空心點，請更新圖說")

    # ── W5 錢花到哪裡（A）────────────────────────────────
    if "不在 TK 內" not in str(B.cell("Spend", "A29")):
        raise SystemExit("停止：Spend 第 29 列（自建發電）標籤已變，請更新 W5 圖說")
    n_w5 = ("全市場口徑（含中國與其他）；2024–2025 也是模型推得，不是實績。承重輸入含 Assumed／Analogy，活頁簿沒有本列輸出層的低／高值，未畫區間。")
    n_w5_tk = ("＝主路徑年新增 IT GW × 每 IT GW 成本（Tokenomics 每 GW 係數；IT 依 SegIn 次產業比例、廠房依 Facility 頁拆分）。")
    n_w5_sg = ("＝主路徑年新增 IT GW × 自建比例 self_sh〔Assumed 0.1／0.2／0.35〕× 自建發電容量 self_gw〔Assumed 1.1／1.44／1.8 GW／IT GW〕× 單價 self_px〔Analogy 0.8／1.6／2.2 $M／MW〕；"
               "自建發電不在 Tokenomics 每 GW 成本內（Spend 第 29 列），是 Wattonomics 自有參數。")
    for series, key in (("IT 設備", "WIF_Spend_it_sum"), ("廠房", "WIF_Spend_fac_sum"), ("自建發電", "WIF_Spend_self_gen")):
        for y in range(2024, 2033):
            add_name("W5", series, y, f"{key}_{y}", "US$B", note=(n_w5_sg if key.endswith("self_gen") else n_w5_tk) + n_w5,
                     axis="左", draw="堆疊柱", lab="是")
    r5 = {s: next(p for p in pts if p["圖號"] == "W5" and p["序列"] == s and p["期間"] == "2026") for s in ("IT 設備", "廠房", "自建發電")}

    asof_base = f"{bfile[:4]}-{bfile[4:6]}"

    # ── 摘要（v1.1）：白話三句——看什麼、現在走勢、最重要的一個限制。數字只取該圖 Trend 點的顯示值；走勢描述在此斷言 ──
    v = lambda cid, series, period: fmt(pt(cid, series, period)["值"])
    ye = {y: pt("W1", "年底上線（主路徑）", y)["值"] for y in range(2024, 2033)}
    if not all(ye[y] < ye[y + 1] for y in range(2024, 2032)):
        raise SystemExit("停止：W1 主路徑年底上線已非逐年增加，請更新摘要")
    s_w1 = (f"柱是每年新增的 AI 算力，線是年底累計上線。主路徑 2026 年底 {v('W1', '年底上線（主路徑）', 2026)}、2030 年底 {v('W1', '年底上線（主路徑）', 2030)} GW；"
            f"只算站點證據，2030 年底是 {v('W1', '年底上線（只計站點證據）', 2030)} GW。都是推算，不是實績。")
    if not all(mco["oai", y] + mco["ant", y] < 0 for y in range(2026, 2031)):
        raise SystemExit("停止：OpenAI＋Anthropic 營業現金流合計已非各年淨流出，請更新 W2 摘要")
    s_w2 = ("柱是 11 家資本支出；橘線現金流含 OpenAI、Anthropic，缺口含兩家淨流出。"
            f"模型推算：當年尚需新融資 2026–2028 為正、2029 起轉負；累計扣期初現金 {fmt(opencash)}，2026 為負、2028 最高 {v('W2', '累計尚未安排', 2028)}。")
    act = [p for p in pts if p["圖號"] == "W3" and p["性質"] == "實績"]
    if not (act[0]["期間"] == "24Q4" and act[1]["值"] < act[0]["值"] and all(a_["值"] < b_["值"] for a_, b_ in zip(act[1:], act[2:]))
            and act[-1]["期間"] == "26Q3" and act[-1] is w3_read):
        raise SystemExit("停止：W3 實績已非「2025Q1 低於 2024Q4、2025Q2 起逐季增加」、或最新一季不是 2026Q3，請更新摘要")
    s_w3 = ("柱是四家大廠每季資本支出實績，2025Q2 起逐季上升；虛線是模型年度路徑平分四季，不含季節性，單季高低不等於模型偏差。"
            "2026Q3 以前兩者同源，不算驗證；看 2026Q4 起落在哪一側。")
    r4 = {c: (pt("W4", c, 2025)["值"], pt("W4", c, 2026)["值"]) for c in ("Microsoft", "Alphabet", "Amazon", "Meta", "CoreWeave")}
    if not (all(r4[c][1] > r4[c][0] for c in ("Alphabet", "Amazon", "CoreWeave")) and all(r4[c][1] < r4[c][0] for c in ("Microsoft", "Meta"))):
        raise SystemExit("停止：W4 各家 2025 → 2026 的升降方向已變，請更新摘要")
    s_w4 = ("各家對外籌的錢除以同期資本支出。2026 年（部分期間）Alphabet、Amazon、CoreWeave 升高，Microsoft、Meta 下降。"
            "各家期間不一；空心點含未核實來源。")
    if "g_lt 收斂假設" not in str(B.cell("Deploy", "N25")) or "不是證據" not in str(B.cell("Deploy", "N25")):
        raise SystemExit("停止：Deploy!N25 已沒有「g_lt 收斂假設……不是證據」的註記，請更新 W5 圖說")
    it = {y: pt("W5", "IT 設備", y)["值"] for y in range(2024, 2033)}
    tot5 = {y: sum(pt("W5", s_, y)["值"] for s_ in ("IT 設備", "廠房", "自建發電")) for y in range(2024, 2033)}
    if not (all(tot5[y] < tot5[y + 1] for y in range(2024, 2028)) and max(tot5[y] for y in (2028, 2029, 2030)) < 1.02 * min(tot5[y] for y in (2028, 2029, 2030))
            and min(tot5[y] for y in (2028, 2029, 2030)) > tot5[2031] > tot5[2032]
            and all(it[y] > pt("W5", "廠房", y)["值"] > pt("W5", "自建發電", y)["值"] for y in range(2024, 2033))):
        raise SystemExit("停止：W5 的走勢（升到 2028 年、2028–2030 相差 2% 以內、2031 年起下降；IT 設備最大）已變，請更新摘要")
    s_w5 = (f"每根柱是全市場一年蓋 AI 資料中心的金額，IT 設備最大，2026 年 {v('W5', 'IT 設備', 2026)} US$B。"
            "合計 2028–2030 年大致持平；2031 年起下降是成長率收斂假設造成，不是證據。全是模型推算，2024–2025 也不是實績。")

    charts = [
        {"圖號": "W1", "標題": "全市場上線了多少 AI 算力？", "原理類別": "P", "屬性": "最重要", "圖型": "line", "單位": "IT GW／年", "右軸單位": "IT GW",
         "讀數": f"{fmt(w1_read['值'])} IT GW", "讀數說明": "2026 年底上線（主路徑基準）", "摘要": s_w1, "資料至": asof_base,
         "圖說": "柱（左軸）＝主路徑年新增 IT GW（毛額）；兩條線（右軸）＝年底累計上線。"
                "兩條年底線的差距：2026–2029 年是由資本支出推得、還沒有站點證據的量；2030–2032 年來自成長率收斂假設 g_lt（Assumed）。"
                "證據比例 2026 年高於 50% 門檻、2027–2028 年區間跨門檻；2029 年以後約兩成、2031 年起未量測，虛線是外推，承重輸入為假設、未畫區間。"
                "2024–2025 也不是公司公布的實績。"
                f"2024、2025 年年底線的增量大於柱：差額是「新納入存量」（Deploy 第 6 列；2024 年 {fmt(newin[2024])}、2025 年 {fmt(newin[2025])} IT GW，其餘年份為 0），"
                "是既有但當年才納入統計的容量，計入年底線、不計入年新增。",
         "內頁錨點": "#h1s"},
        {"圖號": "W2", "標題": "蓋資料中心的錢夠不夠？", "原理類別": "A", "屬性": "最重要", "圖型": "line", "單位": "US$B", "右軸單位": "US$B",
         "讀數": f"{fmt(w2_read['值'])} US$B", "讀數說明": "2028 年底累計尚未安排（最高點；該年狀態未定）", "摘要": s_w2, "資料至": asof_base,
         "圖說": "11 家代表玩家當一間公司。堆疊柱（左軸）＝需要的錢（資本支出），下段是 AI 資料中心、上段是非 AI，柱頂數字是兩段合計。"
                "七家（Microsoft、Alphabet、Amazon、Meta、Oracle、CoreWeave、Nebius）的合計取自各家個股模型的資本支出路徑（公司指引加模型假設），不是 GW × 每 GW 成本；"
                + ai_txt + "。兩段怎麼分依賴這些 AI 占比（方括號內是輸入的低／基準／高，是輸入的區間、不是兩段金額的區間），合計不受影響。"
                "SpaceX／xAI 取個股模型值；WhiteFiber 的非 AI 為 0；OpenAI、Anthropic 兩段都是 0（資料中心記在擁有者帳上）。"
                "橘線（左軸）＝11 家營業現金流，含 OpenAI、Anthropic：所以柱與橘線的差距不只是蓋資料中心的錢超過現金流，也含模型公司的營運現金流。"
                "兩家 2026–2030 年營業現金流（US$B；WIF_Gap_Player_oai_<年>_OCF、WIF_Gap_Player_ant_<年>_OCF）：OpenAI "
                + "、".join(fmt(mco["oai", y]) for y in range(2026, 2031)) + "；Anthropic " + "、".join(fmt(mco["ant", y]) for y in range(2026, 2031)) + "。"
                "綠線、紫線用右軸。綠線＝當年尚需新融資＝需要的錢 − 營業現金流 − 推得融資租賃（圖上未畫，所以柱頂減橘線會略大於它）：2026–2028 年為正、2029–2030 年為負（資料只到 2030 年）。"
                f"紫線＝累計尚未安排＝2026 年起累計的當年尚需新融資 − 期初現金 {fmt(opencash)}（WIF_Gap_OpenCash）：所以 2026 年為負、2028 年最高，之後回落。"
                "左右軸刻度不同，右軸的 0 不在圖底。全為模型推得，承重輸入是指引與假設、未畫區間；"
                "2024–2025 年分別有 7、5 家沒有營業現金流模型值，不放進本圖（見內頁）。",
         "內頁錨點": "#gapSec"},
        {"圖號": "W3", "標題": "大廠每季實際資本支出，和模型路徑差多少？", "原理類別": "A", "屬性": "最需追蹤", "圖型": "line", "單位": U3, "右軸單位": "",
         "讀數": f"{fmt(w3_read['值'])} {U3}", "讀數說明": "2026Q3 四家合計實績", "摘要": s_w3, "資料至": "2026-09",
         "圖說": "柱＝Microsoft、Alphabet、Amazon、Meta 單季資本支出合計（全公司，不只 AI）；虛線＝Wattonomics 曆年路徑平均分到四季（每年只標一個數字），只能比水準、不能比季節。"
                "實際高於路徑，代表模型低估了支出與隨之而來的資金需求；低於路徑則相反。兩種情況都只是模型要不要修正的訊號，不代表好或壞。"
                "單季的差距主要來自「年度值 ÷ 4」不含季節性：路徑同年四季同值，實績則逐季走高。"
                "2025 全年合計，實績高於路徑的部分來自 Microsoft 口徑差（實績含融資租賃，路徑的 2024、2025 財年值是現金口徑），不是資本支出超出路徑；其餘三家 2025 年全年實績與路徑同值，相符不算驗證。"
                "要追蹤的是 2026Q4 起實績落在虛線哪一側。Oracle、CoreWeave、Nebius 未納入。",
         "內頁錨點": "#h2s"},
        {"圖號": "W4", "標題": "花的錢有多少是向外面借來或募來的？", "原理類別": "I", "屬性": "最需追蹤", "圖型": "line", "單位": "倍（外部資金 ÷ 資本支出）", "右軸單位": "",
         "讀數": f"Amazon {fmt(w4_a['值'])} → {fmt(w4_b['值'])}", "讀數說明": "2025 → 2026 前九個月（皆空心點：分子含未經財報核實的列）", "摘要": s_w4, "資料至": "2026-09",
         "圖說": "縱軸＝外部資金總額 ÷ 同期資本支出（倍）。每家只標最新一點的數字。1＝當期對外籌的錢等於當期資本支出，可大於 1。分子含表外合資債，部分來自媒體報導（空心點）。期間不一致：Microsoft、Oracle 為財年，"
                "Alphabet、Amazon、Meta 的 2026 為前九個月，CoreWeave 的 2026 為上半年；活頁簿未彙整的期間不畫。xAI、Nebius 等見內頁。",
         "內頁錨點": "#h2s"},
        {"圖號": "W5", "標題": "這些錢最後流到哪裡？", "原理類別": "A", "屬性": "最重要", "圖型": "stack", "單位": "US$B", "右軸單位": "",
         "讀數": f"IT 設備 {fmt(r5['IT 設備']['值'])} US$B", "讀數說明": f"2026 年；廠房 {fmt(r5['廠房']['值'])}、自建發電 {fmt(r5['自建發電']['值'])}", "摘要": s_w5, "資料至": asof_base,
         "圖說": "全市場 AI 資料中心每年的建置金額＝年新增 GW × 每 GW 成本，是供應商營收的上限來源。IT 設備與廠房的每 GW 成本取自 Tokenomics；"
                "自建發電不在 Tokenomics 內，用 Wattonomics 自有參數（自建比例、容量、單價，Assumed／Analogy）。全為模型推得（淡色虛框），承重輸入含假設、未畫區間。"
                "2031–2032 年的下降來自年新增 GW 的成長率收斂假設 g_lt（Assumed；Deploy 頁註明這是假設造成、不是證據）。"
                "柱頂數字是三段合計；太矮的段（自建發電各年、2024 年的 IT 設備與廠房）圖上不標數字，滑鼠停在柱上可看。",
         "內頁錨點": "#h3s"},
    ]
    for c in charts:
        if len(c["摘要"]) > SUMMARY_MAX:
            raise SystemExit(f"停止：{c['圖號']} 摘要 {len(c['摘要'])} 字，上限 {SUMMARY_MAX}")
        bad = summary_bad_numbers(c["圖號"], c["摘要"], pts)
        if bad:
            raise SystemExit(f"停止：{c['圖號']} 摘要的數字 {bad} 不是該圖 Trend 點的顯示值，也不在 SUMMARY_OTHER")
    notes = [
        f"資料權威：基準活頁簿 {brel}（具名範圍並與快照 wattonomics/data/{snap_file} 的 names 交叉比對，同值）。",
        "來源欄格式：「檔名｜名稱 WIF_…｜工作表!儲存格」或「檔名｜工作表!儲存格」，多格以「；」分隔；備註以「算式：」開頭者為加總或 ÷4 的換算點。",
        "v1.1 畫法：Trend 表「軸」（左／右）、「畫法」（線／柱／堆疊柱）、「標籤」（是＝圖上標數字）；Trend_Charts「摘要」為圖卡上的三行說明，「圖說」為折疊的詳細說明。",
        "W2 的「需要的錢」拆成 AI 資料中心（WIF_Gap_NeedOwn_A_D0_*）與非 AI 資本支出（WIF_Gap_NonAI_*）兩段堆疊柱；兩段相加＝WIF_Gap_Need_A_D0_*（Gap 第 709 列＝第 708 列＋第 703 列），build 時斷言。",
        "W3 實績取自各公司模型 dist 內現行 xlsx 的 Q 頁（wattonomics/trend/seed_actuals.csv 逐格登錄）；核對：python3 wattonomics/trend/build_trend.py --verify。",
    ]
    meta = {"brel": brel, "ver": ver, "bfile": bfile}
    return meta, charts, pts, notes


def summary_bad_numbers(cid: str, text: str, points: list[dict]) -> list[str]:
    """摘要裡的數字（年份與季別如 2026、2026Q3 不算）須是該圖 Trend 表某一點的顯示值，或列在 SUMMARY_OTHER。"""
    shown = {fmt(p["值"]) for p in points if p["圖號"] == cid} | set(SUMMARY_OTHER.get(cid, {}))
    bk = Book.get(base_rel())
    for n in SUMMARY_BASE_NAMES.get(cid, []):
        shown.add(fmt(bk.cell(*bk.name_dest(n))))
    rest = re.sub(r"20\d\d(Q[1-4])?", " ", str(text))
    return [t for t in re.findall(r"-?\d[\d,]*\.?\d*", rest) if t not in shown]


def trend_rel(ver: str) -> str:
    return f"wattonomics/trend/{TREND_DATE}_Wattonomics_Trend_{ver}-{TREND_SEQ}.xlsx"


# ── 核對 ───────────────────────────────────────────────────

def verify() -> int:
    cur = open(os.path.join(HERE, "CURRENT"), encoding="utf-8").read().split()[0]
    path = os.path.join(HERE, cur)
    wb = openpyxl.load_workbook(path, data_only=True)
    points = _rows(wb["Trend"], POINT_COLS)
    charts = _rows(wb["Trend_Charts"], CHART_COLS)
    brel = base_rel()
    _, snap = snapshot_names()
    names = snap["names"]
    seed_cells = {(r["檔案"], r["工作表"], r["儲存格"]): r for r in load_seed()}
    err: list[str] = []
    n_base = n_model = 0
    # (甲) 逐點定位核對
    for p in points:
        tagp = f"{p['圖號']}／{p['序列']}／{p['期間']}"
        try:
            refs = parse_refs(p["來源"])
        except ValueError as ex:
            err.append(f"{tagp}：{ex}")
            continue
        vals = []
        for r in refs:
            if not os.path.exists(os.path.join(ROOT, r["file"])):
                err.append(f"{tagp}：來源檔不存在 {r['file']}")
                break
            b = Book.get(r["file"])
            v = b.cell(r["sheet"], r["cell"])
            if r["file"].startswith("wattonomics/model/"):
                if r["file"] != brel:
                    err.append(f"{tagp}：來源 {r['file']} 不是現行基準 {brel}")
                if r["name"]:
                    if b.name_dest(r["name"]) != (r["sheet"], r["cell"]):
                        err.append(f"{tagp}：名稱 {r['name']} 已不指向 {r['sheet']}!{r['cell']}")
                    if not same(names.get(r["name"]), v):
                        err.append(f"{tagp}：名稱 {r['name']} 快照值 {names.get(r['name'])} ≠ 活頁簿 {v}")
                n_base += 1
            else:
                s = seed_cells.get((r["file"], r["sheet"], r["cell"]))
                if s is None:
                    err.append(f"{tagp}：{r['file']} {r['sheet']}!{r['cell']} 不在 seed_actuals.csv")
                n_model += 1
            if not is_num(v):
                err.append(f"{tagp}：{r['file']} {r['sheet']}!{r['cell']} 不是數字（{v!r}）")
                break
            vals.append(v)
        else:
            note = str(p["備註"] or "")
            if note.startswith("算式：Σ 四格 ÷ 4"):
                exp = sum(vals) / 4
            elif note.startswith("算式：Σ 四格"):
                exp = sum(vals)
            elif len(vals) == 1:
                exp = vals[0]
            else:
                err.append(f"{tagp}：多格來源但備註沒有算式")
                continue
            if note.startswith("算式：") and len(vals) != 4:
                err.append(f"{tagp}：算式寫四格，來源有 {len(vals)} 格")
            if not same(exp, p["值"]):
                err.append(f"{tagp}：趨勢表值 {p['值']} ≠ 來源重算 {exp}")
    # (乙) 重產比對
    meta, charts2, pts2, _ = build()
    if cur != os.path.basename(trend_rel(meta["ver"])):
        err.append(f"CURRENT 指向 {cur}，現行基準版號應為 {os.path.basename(trend_rel(meta['ver']))}（基準升版須同輪重產）")
    if len(points) != len(pts2):
        err.append(f"點數不同：趨勢表 {len(points)}、重產 {len(pts2)}")
    for a, b in zip(points, pts2):
        for k in POINT_COLS:
            av, bv = a[k], b[k]
            if not ((is_num(av) and is_num(bv) and same(av, bv)) or str(av if av is not None else "") == str(bv if bv is not None else "")):
                err.append(f"{b['圖號']}／{b['序列']}／{b['期間']} 欄「{k}」不同：趨勢表 {av!r}、重產 {bv!r}")
    if len(charts) != len(charts2):
        err.append(f"圖數不同：趨勢表 {len(charts)}、重產 {len(charts2)}")
    for a, b in zip(charts, charts2):
        for k in CHART_COLS:
            if str(a[k] if a[k] is not None else "") != str(b[k] if b[k] is not None else ""):
                err.append(f"{b['圖號']} 圖卡欄「{k}」不同：趨勢表 {a[k]!r}、重產 {b[k]!r}")
    # 讀數裡的數字須是該圖 Trend 表某一點值的顯示值
    for c in charts:
        shown = {fmt(p["值"]) for p in points if p["圖號"] == c["圖號"]}
        for tok in re.findall(r"-?\d[\d,]*\.?\d*", str(c["讀數"])):
            if tok not in shown:
                err.append(f"{c['圖號']} 讀數中的 {tok} 不是該圖任何一點的顯示值")
        bad = summary_bad_numbers(c["圖號"], c["摘要"], points)
        if bad:
            err.append(f"{c['圖號']} 摘要中的 {bad} 不是該圖任何一點的顯示值")
        if len(str(c["摘要"] or "")) > SUMMARY_MAX:
            err.append(f"{c['圖號']} 摘要超過 {SUMMARY_MAX} 字")
    for e in err:
        print("ERROR", e)
    print(f"build_trend --verify：{cur}｜{len(points)} 點｜基準儲存格 {n_base} 格、公司模型儲存格 {n_model} 格逐格對回｜ERROR {len(err)}")
    return 1 if err else 0


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--verify", action="store_true")
    ap.add_argument("--reseed", action="store_true")
    a = ap.parse_args()
    if a.reseed:
        reseed()
        return
    if a.verify:
        sys.exit(verify())
    meta, charts, pts, notes = build()
    rel = trend_rel(meta["ver"])
    write_trend_xlsx(os.path.join(ROOT, rel), "Wattonomics", f"{meta['bfile']}（{meta['ver']}）", charts, pts, notes)
    with open(os.path.join(HERE, "CURRENT"), "w", encoding="utf-8") as f:
        f.write(os.path.basename(rel) + "\n")
    by = {}
    for p in pts:
        by.setdefault((p["圖號"], p["序列"], p["性質"]), 0)
        by[(p["圖號"], p["序列"], p["性質"])] += 1
    for (c, s, k), n in by.items():
        print(f"  {c}｜{s}｜{k} {n} 點")
    print(f"已寫 {rel}（{len(charts)} 張圖、{len(pts)} 點）；CURRENT → {os.path.basename(rel)}")


if __name__ == "__main__":
    main()
