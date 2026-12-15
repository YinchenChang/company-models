#!/usr/bin/env python3
"""Wattonomics 網頁開頭趨勢帶（W1–W5 五張圖＋表1–表5 五張表；規格 v2.0）的趨勢活頁簿產生與核對。

v2.0（2026-12-15）：另產生 Trend_Tables、Trend_TableRows、README「導讀」，以及本層自有的 Trend_TableCells（表上每個數字格的來源與算式）。
表上的數字只有三種來路：直接抄一格（基準儲存格或具名範圍、seed_actuals.csv 登錄的公司模型儲存格、輸入表 in.csv 的一格）、
加總（Σ）、相減（差／差:k）；後兩者標 Derived、備註寫算式。--verify 對表格另做 (甲) 逐格重讀重算與 (乙) 重產比對。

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
from trend_svg import CHART_COLS, COL_SEP, POINT_COLS, TABLE_COLS, TABLE_OPT, TROW_COLS, TROW_OPT, _rows, fmt  # noqa: E402
from trend_xlsx import write_trend_xlsx  # noqa: E402

TREND_DATE = "20261215"
TREND_SEQ = "t3"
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
    # ── v2.0 五張表（規格 v2.0；Andy 2026-12-15）────────────────────────────
    # 表上每個數字只有三種來路（Trend_TableCells 逐格登錄，--verify 逐格對回）：
    #   ＝    直接抄一格（基準活頁簿儲存格或具名範圍、公司模型 Q 頁儲存格、輸入表 in.csv 的一格）
    #   Σ     加總數格（標 Derived，備註寫算式）
    #   差／差:k  第一格（或前 k 格相加）減其餘各格（標 Derived，備註寫算式）
    # 文字格（玩家名、說明、下一個資料點）由本程式寫定，(乙) 重產比對。網頁不做任何計算。
    tables, trows, tcells = [], [], []

    def C(v, src, op="＝"):
        """一個有來源的數字格：(值, [來源…], 算式)。"""
        if not is_num(v):
            raise SystemExit(f"停止：表格數字格沒有數值（{src}）")
        return {"v": v, "refs": src if isinstance(src, list) else [src], "op": op}

    def Cn(name):
        v, src = nm(name)
        return C(v, src)

    def Cc(sheet, addr, rel=None):
        b = Book.get(rel) if rel else B
        return C(b.cell(sheet, addr), ref_cell(rel or brel, sheet, addr))

    def Csum(cs):
        if any(c["op"] != "＝" and c["op"] != "Σ" for c in cs):
            raise SystemExit("停止：Σ 的成分只能是直接抄的格或加總")
        return C(round(sum(c["v"] for c in cs), 10), [r for c in cs for r in c["refs"]], "Σ")

    def Cdiff(a, *bs):
        """a − Σbs；a 可以是加總（算式寫成「差:k」＝前 k 格相加再減其餘各格）。"""
        if a["op"] not in ("＝", "Σ") or any(c["op"] not in ("＝", "Σ") for c in bs):
            raise SystemExit("停止：相減的成分只能是直接抄的格或加總")
        k = len(a["refs"])
        return C(round(a["v"] - sum(c["v"] for c in bs), 10), a["refs"] + [r for c in bs for r in c["refs"]], "差" if k == 1 else f"差:{k}")

    def trow(tid, cells, tag, src, note="", hl=False):
        n = len([r for r in trows if r["表號"] == tid]) + 1
        d = {"表號": tid, "列序": n, "強調": "是" if hl else "", "標記": tag, "來源": src, "備註": note}
        for i, c in enumerate(cells, 1):
            if isinstance(c, dict):
                d[f"欄{i}"] = c["v"]
                tcells.append({"表號": tid, "列序": n, "欄": i, "值": c["v"], "算式": c["op"], "來源": SEP.join(c["refs"])})
            else:
                d[f"欄{i}"] = c
        tg = [t for t in tag.split("、") if t]
        tag = "、".join(t for t in ("Verified", "Interested-party", "Analogy", "Assumed", "Derived") if t in tg)
        if len(tag.split("、")) != len(set(tg)):
            raise SystemExit(f"停止：{tid} 第 {n} 列標記 {tg} 有不認得的值")
        d["標記"] = tag
        if any(isinstance(c, dict) and c["op"] != "＝" for c in cells) and "Derived" not in tg:
            raise SystemExit(f"停止：{tid} 第 {n} 列有加總或相減的格，標記須含 Derived")
        trows.append(d)
        return d

    def fv(c):
        return fmt(c["v"])

    PL11 = [("Microsoft", "msft"), ("Alphabet", "googl"), ("Amazon", "amzn"), ("Meta", "meta"), ("Oracle", "orcl"), ("CoreWeave", "crwv"),
            ("Nebius", "nbis"), ("WhiteFiber", "wyfi"), ("SpaceX／xAI", "xai"), ("OpenAI", "oai"), ("Anthropic", "ant")]

    def verdict_txt(s: str) -> str:
        """Gap 頁玩家判讀的原文（OpenAI 型／Anthropic 型（…））改寫成白話；規則固定，--verify 以同一規則重產比對。"""
        s = str(s).strip()
        if s == "OpenAI 型":
            return "持續靠外部資金"
        m = re.fullmatch(r"Anthropic 型（(\d{4}) 起轉正）", s)
        if m:
            return f"{m.group(1)} 起自由現金流轉正"
        m = re.fullmatch(r"Anthropic 型（(\d{4}–\d{4}) 皆為正）", s)
        if m:
            return f"{m.group(1)} 自由現金流皆為正"
        raise SystemExit(f"停止：玩家判讀「{s}」不在改寫規則內，請更新 verdict_txt")

    # 表1 11 家逐家（2027）
    Y1 = 2027
    if "OpenAI 型" not in str(B.cell("Gap", "A646")) or "2030 自由現金流 < 0" not in str(B.cell("Gap", "A646")):
        raise SystemExit("停止：Gap!A646 的玩家判讀門檻文字已變，請更新表1 說明")
    t1 = []
    for comp, key in PL11:
        ai, nai, ocf, gap = (Cn(f"WIF_Gap_Player_{key}_{Y1}_{k}") for k in ("CapexAI", "CapexNonAI", "OCF", "Gap"))
        if not same(gap["v"], ai["v"] + nai["v"] - ocf["v"]):
            raise SystemExit(f"停止：{comp} {Y1} 缺口 ≠ AI ＋ 非 AI − 營業現金流，請更新表1 欄名")
        gw = Cn(f"WIF_PlayerGW_YE_{key}_{Y1}")
        cash = Cn(f"WIF_Gap_PlayerCash_{key}")
        vd = nm(f"WIF_Gap_PlayerVerdict_{key}")
        t1.append((comp, key, gw, ai, nai, ocf, gap, cash, vd))
    t1.sort(key=lambda r: -r[6]["v"])
    for comp, key, gw, ai, nai, ocf, gap, cash, vd in t1:
        trow("表1", [comp, gw, ai, nai, ocf, gap, cash, verdict_txt(vd[0])], "Derived",
             f"{bfile} Interface 頁：WIF_Gap_Player_{key}_{Y1}_CapexAI／CapexNonAI／OCF／Gap、WIF_PlayerGW_YE_{key}_{Y1}、WIF_Gap_PlayerCash_{key}、WIF_Gap_PlayerVerdict_{key}",
             f"缺口＝AI ＋ 非 AI − 營業現金流；判讀原文「{vd[0]}」。" + ("OpenAI、Anthropic 的資料中心記在擁有者帳上，兩段資本支出為 0，缺口來自營業現金流為負。" if key in ("oai", "ant") else ""))
    tot = [Csum([r[i] for r in t1]) for i in (2, 6)]
    ai_t, nai_t, ocf_t = Cn(f"WIF_Gap_NeedOwn_A_D0_{Y1}"), Cn(f"WIF_Gap_NonAI_{Y1}"), Cn(f"WIF_Gap_OCF_{Y1}")
    for i, c in ((3, ai_t), (4, nai_t), (5, ocf_t)):
        if not same(c["v"], sum(r[i]["v"] for r in t1)):
            raise SystemExit(f"停止：表1 合計列第 {i} 欄的基準合計 ≠ 11 家加總")
    if not same(tot[1]["v"], w2v["need", Y1] - w2v["ocf", Y1]):
        raise SystemExit("停止：表1 11 家缺口加總 ≠ 需要的錢 − 營業現金流")
    cash_t = Cn("WIF_Gap_OpenCash")
    if not same(cash_t["v"], sum(r[7]["v"] for r in t1)):
        raise SystemExit("停止：WIF_Gap_OpenCash ≠ 11 家期初現金加總")
    vd_t = nm("WIF_Gap_Verdict_A_D0")
    trow("表1", ["11 家合計", tot[0], ai_t, nai_t, ocf_t, tot[1], cash_t, verdict_txt(vd_t[0])], "Derived",
         f"{bfile} Interface 頁：WIF_Gap_NeedOwn_A_D0_{Y1}、WIF_Gap_NonAI_{Y1}、WIF_Gap_OCF_{Y1}、WIF_Gap_OpenCash、WIF_Gap_Verdict_A_D0；GW 與缺口為 11 家加總",
         "算式：年底 GW＝Σ 11 家 WIF_PlayerGW_YE_<玩家>_2027；缺口＝Σ 11 家 WIF_Gap_Player_<玩家>_2027_Gap（＝需要的錢 − 營業現金流）。", hl=True)
    big = t1[0]
    if big[1] != "oai":
        raise SystemExit("停止：2027 年最大單一缺口已不是 OpenAI，請更新導讀與表1 摘要")
    cnt_ext = sum(1 for r in t1 if verdict_txt(r[8][0]) == "持續靠外部資金")
    s_t1 = (f"金額 US$B。2027 年 11 家缺口合計 {fv(tot[1])}，最大一筆是 OpenAI 的 {fv(big[6])}（營業現金流為負）。"
            f"{cnt_ext} 家判讀為持續靠外部資金；只有 Microsoft（與規模很小的 WhiteFiber）現金流大於支出。")
    if {r[1] for r in t1 if r[6]["v"] < 0} != {"msft", "wyfi"} or any(abs(r[6]["v"]) >= 1 for r in t1 if r[1] == "wyfi"):
        raise SystemExit("停止：表1 摘要「只有 Microsoft 與規模很小的 WhiteFiber 2027 年現金流大於支出」與基準不符")
    tables.append({"表號": "表1", "標題": "11 家玩家 2027 年各要花多少、自己賺多少？", "原理類別": "A", "屬性": "最重要", "摘要": s_t1,
                   "欄名": COL_SEP.join(["玩家", "2027 年底上線 IT GW", "AI 資本支出（US$B）", "非 AI 資本支出（US$B）", "營業現金流（US$B）", "缺口（US$B）", "2025 年底現金（US$B）", "2026–2030 判讀"]),
                   "資料至": asof_base, "內頁錨點": "#gapSec",
                   "圖說": "依缺口由大到小排列；金額單位 US$B，曆年。缺口＝AI 資本支出＋非 AI 資本支出 − 營業現金流（負值＝現金流有餘）。全為模型推得：七家的資本支出取各家個股模型基準（公司指引加模型假設），"
                          "營業現金流取個股模型基準情境，OpenAI、Anthropic 取兩家收支模型；未畫區間。2025 年底現金只進 W2 的累計，不進當年缺口。"
                          "判讀規則（Gap 頁）：2030 年自由現金流 < 0，或缺口占資本支出 > 30% 連 3 年，記為「持續靠外部資金」（原文「OpenAI 型」）；否則寫出自由現金流轉正的年份（原文「Anthropic 型」）。"
                          "11 家缺口加總比 W2 的「當年尚需新融資」多出推得融資租賃（見表2）。"})

    # 表2 需要的錢逐年拆解（恆等式）
    YRS = list(range(2026, 2031))
    def yrow(label, fn, note, hl=False, tag="Derived"):
        cs = [fn(y) for y in YRS]
        return trow("表2", [label] + cs, tag, f"{bfile} Interface 頁：" + note, hl=hl)
    yrow("需要的錢：AI 資料中心", lambda y: Cn(f"WIF_Gap_NeedOwn_A_D0_{y}"), "WIF_Gap_NeedOwn_A_D0_<年>")
    yrow("需要的錢：非 AI 資本支出", lambda y: Cn(f"WIF_Gap_NonAI_{y}"), "WIF_Gap_NonAI_<年>")
    yrow("需要的錢合計", lambda y: Cn(f"WIF_Gap_Need_A_D0_{y}"), "WIF_Gap_Need_A_D0_<年>（＝前兩列相加）", hl=True)
    yrow("減：營業現金流（11 家）", lambda y: Cn(f"WIF_Gap_OCF_{y}"), "WIF_Gap_OCF_<年>")
    yrow("　其中 OpenAI", lambda y: Cn(f"WIF_Gap_Player_oai_{y}_OCF"), "WIF_Gap_Player_oai_<年>_OCF")
    yrow("　其中 Anthropic", lambda y: Cn(f"WIF_Gap_Player_ant_{y}_OCF"), "WIF_Gap_Player_ant_<年>_OCF")
    yrow("減：推得融資租賃", lambda y: Cn(f"WIF_Gap_FinLeaseSrc_{y}"), "WIF_Gap_FinLeaseSrc_<年>")
    yrow("＝當年尚需新融資", lambda y: Cn(f"WIF_Gap_Short_A_D0_{y}"), "WIF_Gap_Short_A_D0_<年>（負值＝當年有餘）", hl=True)
    yrow("累計尚未安排（已扣 2025 年底現金）", lambda y: Cn(f"WIF_Gap_CumUnarranged_A_D0_{y}"), "WIF_Gap_CumUnarranged_A_D0_<年>", hl=True)
    for y in YRS:  # 恆等式（W2 已斷言 Short＝Need − OCF − FinLease；此處再對表上的格斷言一次）
        r = {d["欄1"]: d[f"欄{YRS.index(y) + 2}"] for d in trows if d["表號"] == "表2"}
        if not same(r["需要的錢合計"], r["需要的錢：AI 資料中心"] + r["需要的錢：非 AI 資本支出"]) or \
                not same(r["＝當年尚需新融資"], r["需要的錢合計"] - r["減：營業現金流（11 家）"] - r["減：推得融資租賃"]):
            raise SystemExit(f"停止：表2 {y} 年恆等式不成立")
    oai_sum = sum(mco["oai", y] for y in YRS)
    s_t2 = (f"金額 US$B，模型推算。需要的錢 − 營業現金流 − 推得融資租賃＝當年尚需新融資：2027 年 {fmt(w2v['short', 2027])} 最高，2029 年起為負。"
            f"OpenAI 的營業現金流各年為負，拉低 11 家合計。")
    tables.append({"表號": "表2", "標題": "需要的錢逐年由哪些來源支應？", "原理類別": "A", "屬性": "最重要", "摘要": s_t2,
                   "欄名": COL_SEP.join(["項目（US$B）"] + [str(y) for y in YRS]), "資料至": asof_base, "內頁錨點": "#gapSec",
                   "圖說": "W2 的數字表：11 家代表玩家當一間公司。恆等式：需要的錢合計 − 營業現金流 − 推得融資租賃＝當年尚需新融資（build 時逐年斷言）。"
                          f"累計尚未安排＝2026 年起累計的當年尚需新融資 − 2025 年底現金 {fmt(opencash)}（WIF_Gap_OpenCash），所以 2026 年為負。"
                          f"已簽未起租租賃與表外合資承諾（存量 {fmt(nm('WIF_Gap_Committed')[0])}，WIF_Gap_Committed）是市場內移轉，不當作來源。"
                          f"OpenAI 2026–2030 年營業現金流合計 {fmt(oai_sum)}（五格相加，只寫在這裡、表上不列）。全為模型推得，承重輸入是公司指引與假設，未畫區間。"})

    # 表3 各家最新一期資金來源（實績）
    FR_ROWS = [("Microsoft", "msft", 7), ("Alphabet", "googl", 10), ("Amazon", "amzn", 13), ("Meta", "meta", 16), ("Oracle", "orcl", 19),
               ("CoreWeave", "crwv", 22), ("Nebius", "nbis", 24), ("SpaceX／xAI", "xai", 26), ("OpenAI", "oai", 28), ("Anthropic", "ant", 30)]
    hdr = [B.cell("Funding", f"{c}4") for c in ("E", "J", "K", "L", "M", "O", "R", "W", "AL")]
    if hdr != ["營業現金流", "公司債", "定期貸款", "GPU 擔保債", "私募信貸", "尚未起租租賃承諾（期末存量）", "股權募資", "資本支出（分母）", "【總額】外部資金"]:
        raise SystemExit(f"停止：Funding 第 4 列欄名已變：{hdr}")
    dash = "—"
    for comp, key, fr in FR_ROWS:
        if B.cell("Funding", f"B{fr}") != key or B.cell("Funding", f"C{fr}") != 2026:
            raise SystemExit(f"停止：Funding 第 {fr} 列不是 {key} 2026")
        per = str(B.cell("Funding", f"D{fr}"))
        def opt(col):
            v = B.cell("Funding", f"{col}{fr}")
            return Cc("Funding", f"{col}{fr}") if is_num(v) else None
        cap, ocf, ext, eq, lnc = opt("W"), opt("E"), opt("AL"), opt("R"), opt("O")
        debts = [c for c in (opt(x) for x in "JKLM") if c is not None]
        debt = (Csum(debts) if len(debts) > 1 else debts[0]) if debts else None
        if ext is None:
            raise SystemExit(f"停止：Funding!AL{fr} 沒有外部資金總額")
        parts = [c for c in (debt, eq) if c is not None]
        lease = Cdiff(ext, *parts) if parts else ext
        if lease["v"] < -1e-9:
            raise SystemExit(f"停止：{comp} 外部資金 − 債 − 股權 為負，表3「租賃與表外合資」欄不成立")
        mine = [r for r in fraw if r["key"] == key and r["bucket"] == "2026" and is_num(r["v"]) and r["v"] != 0]
        tg = []
        for r in mine:
            t = "Interested-party" if ("Interested-party" in r["tag"] or "報導" in r["tag"]) else tag_short(r["tag"])
            if t in ("Verified", "Interested-party", "Derived") and t not in tg:
                tg.append(t)
        derived = any(c is not None and c["op"] != "＝" for c in (debt, lease))
        if derived and "Derived" not in tg:
            tg.append("Derived")
        if not tg:
            raise SystemExit(f"停止：{comp} 2026 FundRaw 沒有可用標記")
        ids = "、".join(sorted({str(r["id"]) for r in mine}, key=lambda s: int(re.sub(r"\D", "", s) or 0)))
        trow("表3", [f"{comp}（{per}）", cap or dash, ocf or dash, ext, debt or 0, eq or 0, lease, lnc or dash], "、".join(tg),
             f"{bfile} Funding 第 {fr} 列（E、J–M、O、R、W、AL 欄；由 FundRaw 採用列彙總：{ids}）",
             "算式：債＝公司債＋定期貸款＋GPU 擔保債＋私募信貸（Funding J–M 欄有值者相加）；租賃與表外合資＝外部資金合計 − 債 − 股權。債、股權寫 0＝該期沒有採用的募資列；資本支出、營業現金流、租賃承諾寫「—」＝未揭露或未採用。")
    t3 = {d["欄1"].split("（")[0]: d for d in trows if d["表號"] == "表3"}
    s_t3 = (f"金額 US$B，最新一期實績，各家期間不同。外部資金合計 Alphabet {fmt(t3['Alphabet']['欄4'])}、Amazon {fmt(t3['Amazon']['欄4'])}；"
            f"OpenAI {fmt(t3['OpenAI']['欄4'])} 來自股權與表外合資，沒有債。")
    if not (t3["OpenAI"]["欄5"] == 0 and t3["OpenAI"]["欄6"] > 0 and t3["OpenAI"]["欄7"] > 0):
        raise SystemExit("停止：表3 摘要「OpenAI 來自股權與表外合資，沒有債」與基準不符")
    tables.append({"表號": "表3", "標題": "各家最新一期的錢從哪裡來？", "原理類別": "I", "屬性": "最需追蹤", "摘要": s_t3,
                   "欄名": COL_SEP.join(["玩家（期間）", "資本支出（US$B）", "營業現金流（US$B）", "外部資金合計（US$B）", "其中：債（US$B）", "其中：股權（US$B）", "其中：租賃與表外合資（US$B）", "尚未起租租賃承諾（US$B）"]),
                   "資料至": "2026-09", "內頁錨點": "#h2s",
                   "圖說": "W4 比的是外部資金 ÷ 資本支出；本表列出絕對金額與組成。外部資金合計＝發債＋定期貸款＋GPU 擔保債＋私募信貸＋新增融資租賃＋表外合資＋股權（Funding 頁【總額】口徑），"
                          "是期間內籌到的全額，可大於資本支出（多出的部分用於股東回饋、現金水位或期後）。尚未起租租賃承諾是期末存量，屬未來的固定支付，不在外部資金合計內。"
                          "期間：Microsoft、Oracle 為 FY2026 財年；Alphabet、Amazon、Meta 為 2026 年前九個月；CoreWeave、Nebius、xAI 為 2026 上半年；OpenAI、Anthropic 為 2026 年迄今（無資本支出與營業現金流揭露）。"
                          "標記取 FundRaw 該期採用列：含公司自揭或媒體報導者標 Interested-party。WhiteFiber 未彙整。"})

    # 表4 承重輸入與區間（輸入表 in.csv；與基準 In 頁同值）
    INCSV = "wattonomics/data/inputs/in.csv"
    inrows = {r["name"]: r for r in csv.DictReader(open(os.path.join(ROOT, INCSV), encoding="utf-8"))}
    INS = [("ai_sh", "大廠資本支出中用在 AI 資料中心的比例", "比例", "W2、表1：AI／非 AI 怎麼分（不改合計）"),
           ("ai_amzn", "Amazon 的 AI 比例（以 AWS 占資本支出淨增加代入，偏高）", "比例", "W2、表1：Amazon 兩段怎麼分"),
           ("k_chip2it", "晶片功耗換成 IT 電力的倍數", "倍", "W1：2024–2025 市場 GW"),
           ("lag_on", "付款（出貨）到上線的時間差", "月", "W1：哪一年上線"),
           ("inv_on", "已出貨未上線的庫存占年出貨", "比例", "W1：當年上線量"),
           ("lag_bldg", "建物支出比上線提早入帳", "月", "W2：支出落在哪一年"),
           ("g_lt", "2030–2032 年新增 GW 的長期成長率", "比例", "W1、W5：2030 年後走勢"),
           ("self_sh", "新增 IT GW 中自建發電的比例", "比例", "W5：自建發電金額"),
           ("self_gw", "每 IT GW 配多少 GW 自建發電", "倍", "W5：自建發電金額"),
           ("self_px", "自建發電單價", "$M／MW", "W5：自建發電金額"),
           ("coord_thr", "判定「有證據」的門檻", "比例", "W1：證據比例的判讀")]
    ws_in = B.wb["In"]
    inrow = {ws_in.cell(r, 1).value: r for r in range(1, ws_in.max_row + 1) if ws_in.cell(r, 1).value}
    for key, plain, unit, use in INS:
        c = inrows.get(key)
        if c is None or key not in inrow:
            raise SystemExit(f"停止：輸入表或基準 In 頁沒有 {key}")
        r = inrow[key]
        cs = []
        for col, xc in (("col_H", "H"), ("col_I", "I"), ("col_J", "J")):
            v = float(c[col])
            bv = B.cell("In", f"{xc}{r}")
            if not same(v, bv):
                raise SystemExit(f"停止：{key} 輸入表 {col}＝{v} ≠ 基準 In!{xc}{r}＝{bv}（基準未依輸入表重建？）")
            cs.append(C(v, f"{INCSV}｜鍵 {key}｜{col}"))
        if c["tag"] != B.cell("In", f"E{r}"):
            raise SystemExit(f"停止：{key} 輸入表標記 {c['tag']} ≠ 基準 In!E{r}")
        trow("表4", [plain, cs[0], cs[1], cs[2], unit, use], c["tag"], f"{INCSV} 鍵 {key}（{c['source_id']}）；與基準 {bfile} In!H{r}:J{r} 同值",
             f"{c['label_zh']}。{c['note_zh']}")
    n_asm = sum(1 for k, *_ in INS if inrows[k]["tag"] == "Assumed")
    s_t4 = (f"模型裡最撐結論的 {len(INS)} 個輸入與低／基準／高。{n_asm} 個是假設（Assumed），沒有直接證據；"
            "W1、W2、W5 的虛線都建立在這些值上，輸出層沒有區間。")
    tables.append({"表號": "表4", "標題": "哪些假設最撐結論、區間多寬？", "原理類別": "P", "屬性": "最需追蹤", "摘要": s_t4,
                   "欄名": COL_SEP.join(["輸入", "低", "基準", "高", "單位", "影響哪裡"]), "資料至": asof_base, "內頁錨點": "",
                   "圖說": "輸入的權威是輸入表 wattonomics/data/inputs/in.csv（2026-12-12 起）；build 時逐格核對與基準活頁簿 In 頁同值。比例以小數表示（0.85＝85%）。"
                          "低／高是輸入的區間，不是輸出的區間：基準活頁簿沒有市場 GW、資金缺口、建置金額輸出層的低／高值，所以 W1、W2、W5 沒有色帶。"
                          "Gap 頁另有敏感度工具（tools/gap_sensitivity.py：lag_bldg、ai_sh 低／高）。七家的資本支出路徑（個股模型基準）也是承重輸入，但不是單一數字，見表1、表5。"})

    # 表5 追蹤清單：最新實績、本庫值、下一個資料點
    Q4NEXT = "2026Q4 財報（約 1 月底至 2 月初）"
    if [B.cell("CapexGW", f"{c}3") for c in "GH"] != ["2026", "2027"]:
        raise SystemExit("停止：CapexGW 年份欄位已變")
    sd = {(r["成分"], r["期間"]): r for r in seed}
    def Cseed(comp, q):
        r = sd[(comp, q)]
        return C(r["值"], ref_cell(r["檔案"], r["工作表"], r["儲存格"]))
    q4s, q3s, fys, h1s = [], [], [], []
    for comp, key, row in PLAYERS_W3:
        q3 = Cseed(comp, "2026Q3")
        fy = Cc("CapexGW", f"G{row}")
        h = [Cseed(comp, q) for q in ("2026Q1", "2026Q2", "2026Q3")]
        imp = Cdiff(fy, *h)
        q3s.append(q3); q4s.append(imp); fys.append(fy); h1s += h
        tg = sd[(comp, "2026Q3")]["標記"]
        trow("表5", [f"{comp} 單季資本支出（US$B）", q3, "2026Q3", imp, "隱含 2026Q4", Q4NEXT], f"{tg}、Derived",
             f"實績：{sd[(comp, '2026Q3')]['檔案']} Q 頁 {sd[(comp, '2026Q3')]['儲存格']}；本庫：{bfile} CapexGW!G{row}",
             f"算式：隱含第四季＝CapexGW!G{row}（{comp} 2026 曆年資本支出）− 2026Q1–Q3 實績三格。口徑同 W3。")
    imp_t = Cdiff(Csum(fys), *h1s)
    if not same(imp_t["v"], sum(c["v"] for c in q4s)):
        raise SystemExit("停止：表5 四家合計的隱含第四季 ≠ 四家各自相加")
    trow("表5", ["四家合計 單季資本支出（US$B）", Csum(q3s), "2026Q3", imp_t, "隱含 2026Q4（四家相加）", Q4NEXT], "Interested-party、Derived",
         "同上四列", "算式：實績＝四家 2026Q3 相加；隱含第四季＝四家 2026 曆年資本支出相加 − 四家 2026Q1–Q3 實績十二格。", hl=True)
    # Oracle：FY27Q1 實績對 FY2027 本庫全年
    if B.cell("CapexGW", "B145") != "orcl_fy" or B.cell("CapexGW", "H3") != "2027":
        raise SystemExit("停止：CapexGW 第 145 列已不是 Oracle 財年資本支出")
    post = {B.cell("Funding", f"F{r}"): r for r in range(34, 80) if B.cell("Funding", f"F{r}")}
    def Cpost(fid, who, per, item):
        r = post.get(fid)
        if r is None or (B.cell("Funding", f"A{r}"), B.cell("Funding", f"B{r}"), B.cell("Funding", f"C{r}")) != (who, per, item):
            raise SystemExit(f"停止：Funding 期後事件列 {fid} 已變")
        t = next(x for x in fraw if x["id"] == fid)["tag"]
        return Cc("Funding", f"D{r}"), ("Interested-party" if "Interested-party" in t or "報導" in t else tag_short(t)), r
    oq1, otg, orr = Cpost("F#121", "Oracle", "FY27Q1", "capex_cash")
    trow("表5", ["Oracle 資本支出（US$B）", oq1, "FY27Q1（2026-06～08）", Cc("CapexGW", "H145"), "本庫 FY2027 全年（2026-06～2027-05）", "FY27Q2 財報（約 12 月中旬；本庫尚未滾入）"],
         f"{otg}、Derived", f"實績：{bfile} Funding!D{orr}（F#121）；本庫：{bfile} CapexGW!H145",
         "本庫 FY2027 值來自 Oracle 個股模型（等於公司指引 90–95 的中點）；一季實績約占全年四分之一以上時，後三季平均要低於第一季。")
    cg, cgt, cgr = Cpost("F#155", "CoreWeave", "CY2026", "capex_incl_fl")
    trow("表5", ["CoreWeave 2026 全年資本支出（US$B）", cg, "公司指引（2026-08）", Cc("CapexGW", "G178"), "本庫 2026 曆年", "2026Q4 財報（約 2 月底至 3 月）"],
         f"{cgt}、Derived", f"指引：{bfile} Funding!D{cgr}（F#155，指引 35–39）；本庫：{bfile} CapexGW!G178", "指引值不是實績；本庫值取 CoreWeave 個股模型。")
    if B.cell("Compare", "B354") != "xc_crwv_ev" or B.cell("Compare", "B357") != "xc_crwv_gd":
        raise SystemExit("停止：Compare 第 354、357 列已不是 CoreWeave 在役電力與指引")
    trow("表5", ["CoreWeave 在役 IT 電力（GW）", Cc("Compare", "G354"), "2026Q3 底", Cn("WIF_PlayerGW_YE_crwv_2026"), "本庫 2026 年底", "2026Q4 財報（公司指引年底 > " + fmt(B.cell("Compare", "G357")) + " GW）"],
         "Verified、Derived", f"實績：{bfile} Compare!G354（In w1_crwv_q3，SRC_GL_349）；本庫：WIF_PlayerGW_YE_crwv_2026；指引：Compare!G357",
         "本庫 2026 年底取 MAX（資本支出路徑, 2026Q3 在役），所以目前等於實績下限。")
    q4tot = sum(c["v"] for c in q4s)
    q3tot = sum(c["v"] for c in q3s)
    amz = next(d for d in trows if d["表號"] == "表5" and d["欄1"].startswith("Amazon"))
    if not (amz["欄4"] < amz["欄2"] and q4tot > q3tot):
        raise SystemExit("停止：表5 摘要（四家隱含第四季高於第三季、Amazon 例外）與基準不符")
    s_t5 = (f"四家 2026Q3 實績合計 {fmt(q3tot)}，本庫全年值隱含第四季 {fmt(q4tot)}（US$B）；Amazon 的隱含第四季低於第三季。"
            "財報出來後，看實績落在本庫值哪一側。")
    tables.append({"表號": "表5", "標題": "下一批財報要對哪些數？", "原理類別": "A", "屬性": "最需追蹤", "摘要": s_t5,
                   "欄名": COL_SEP.join(["追蹤項目", "最新實績", "實績期間", "本庫值", "本庫值是什麼", "下一個資料點"]), "資料至": "2026-09", "內頁錨點": "#h2s",
                   "圖說": "W3 的延伸：把本庫的全年值換成「下一季應該是多少」，財報一出就能對。隱含 2026Q4＝本庫 2026 曆年資本支出 − 2026Q1–Q3 實績（相減，Derived）；同年四季同值的 W3 虛線看不出這個數。"
                          "實績高於本庫值代表模型低估支出與資金需求，低於則相反；兩者都只是模型要不要修正的訊號。"
                          "下一個資料點的時間依往年財報時程推估（「約」），不是公司公告的日期。Oracle 財年比曆年早七個月，FY2027 為 2026-06～2027-05。"})

    # 導讀（README「導讀」列；≤150 字，先講結論，數字取自上面的表）
    intro = (f"模型推算 11 家代表玩家 2026–2028 年支出大於營業現金流，當年尚需新融資 2027 年最高 {fmt(w2v['short', 2027])} US$B，2029 年起轉為有餘。"
             f"2027 年最大單一缺口是 OpenAI 的 {fv(big[6])} US$B。四家大廠季度資本支出 2025Q2 起逐季上升，2026Q4 財報是下一個檢驗點。")
    if max(YRS, key=lambda y: w2v["short", y]) != 2027:
        raise SystemExit("停止：當年尚需新融資的最高年已不是 2027，請更新導讀")
    for t in tables:
        if len(t["摘要"]) > SUMMARY_MAX:
            raise SystemExit(f"停止：{t['表號']} 摘要 {len(t['摘要'])} 字，上限 {SUMMARY_MAX}")
    if len(intro) > 150:
        raise SystemExit(f"停止：導讀 {len(intro)} 字，上限 150")
    notes.append("v2.0 五張表：Trend_Tables、Trend_TableRows；表上每個數字格另登錄於 Trend_TableCells（表號、列序、欄、值、算式〔＝／Σ／差〕、來源），--verify 逐格對回。")
    meta = {"brel": brel, "ver": ver, "bfile": bfile, "tables": tables, "trows": trows, "tcells": tcells, "intro": intro}
    return meta, charts, pts, notes


def summary_bad_numbers(cid: str, text: str, points: list[dict]) -> list[str]:
    """摘要裡的數字（年份與季別如 2026、2026Q3 不算）須是該圖 Trend 表某一點的顯示值，或列在 SUMMARY_OTHER。"""
    shown = {fmt(p["值"]) for p in points if p["圖號"] == cid} | set(SUMMARY_OTHER.get(cid, {}))
    bk = Book.get(base_rel())
    for n in SUMMARY_BASE_NAMES.get(cid, []):
        shown.add(fmt(bk.cell(*bk.name_dest(n))))
    rest = re.sub(r"20\d\d(Q[1-4])?", " ", str(text))
    return [t for t in re.findall(r"-?\d[\d,]*\.?\d*", rest) if t not in shown]


CELL_COLS = ["表號", "列序", "欄", "值", "算式", "來源"]


def add_cells_sheet(path: str, cells: list[dict]) -> None:
    """在趨勢活頁簿加一張 Trend_TableCells：表上每個數字格的來源與算式（給 --verify 與稽核者讀；網頁不讀）。"""
    from openpyxl.styles import Font
    wb = openpyxl.load_workbook(path)
    ws = wb.create_sheet("Trend_TableCells")
    ws.append(CELL_COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for d in cells:
        ws.append([d[k] for k in CELL_COLS])
    for col, w in zip("ABCDEF", (7, 6, 5, 14, 6, 120)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


INREF_RE = re.compile(r"^(?P<file>[^｜]+\.csv)｜鍵 (?P<key>\w+)｜(?P<col>col_[A-Z])$")


def verify_tables(wb, brel: str, names: dict, seed_cells: dict, meta: dict, err: list[str]) -> tuple[int, int]:
    """(甲) 表上每個數字格：照 Trend_TableCells 的來源重新讀格、照算式重算，與 Trend_TableRows 的值比對；
    (乙) 與重產的表、列、格、導讀逐欄比對。回傳 (逐格對回的數字格數, 讀過的來源格數)。"""
    if "Trend_Tables" not in wb.sheetnames:
        err.append("趨勢活頁簿沒有 Trend_Tables（v2.0 須有五張表）")
        return 0, 0
    tabs = _rows(wb["Trend_Tables"], TABLE_COLS, TABLE_OPT)
    trows = _rows(wb["Trend_TableRows"], TROW_COLS, TROW_OPT)
    cells = _rows(wb["Trend_TableCells"], CELL_COLS) if "Trend_TableCells" in wb.sheetnames else []
    rowmap = {(r["表號"], int(r["列序"])): r for r in trows}
    inrows = None
    n_src = 0
    seen = set()
    for c in cells:
        tag = f"{c['表號']}／第 {c['列序']} 列／欄{c['欄']}"
        seen.add((c["表號"], int(c["列序"]), int(c["欄"])))
        r = rowmap.get((c["表號"], int(c["列序"])))
        got = None if r is None else r.get("欄" + str(int(c["欄"])))
        if not same(got, c["值"]):
            err.append(f"{tag}：Trend_TableRows 的值 {got!r} ≠ Trend_TableCells 的值 {c['值']!r}")
            continue
        vals = []
        for part in str(c["來源"]).split(SEP):
            part = part.strip()
            m = INREF_RE.match(part)
            if m:
                if inrows is None:
                    inrows = {x["name"]: x for x in csv.DictReader(open(os.path.join(ROOT, m["file"]), encoding="utf-8"))}
                x = inrows.get(m["key"])
                if x is None or str(x.get(m["col"]) or "").strip() == "":
                    err.append(f"{tag}：輸入表沒有 {m['key']} {m['col']}")
                    break
                vals.append(float(x[m["col"]]))
                n_src += 1
                continue
            try:
                ref = parse_refs(part)[0]
            except ValueError as ex:
                err.append(f"{tag}：{ex}")
                break
            if not os.path.exists(os.path.join(ROOT, ref["file"])):
                err.append(f"{tag}：來源檔不存在 {ref['file']}")
                break
            b = Book.get(ref["file"])
            v = b.cell(ref["sheet"], ref["cell"])
            if ref["file"].startswith("wattonomics/model/"):
                if ref["file"] != brel:
                    err.append(f"{tag}：來源 {ref['file']} 不是現行基準 {brel}")
                if ref["name"]:
                    if b.name_dest(ref["name"]) != (ref["sheet"], ref["cell"]):
                        err.append(f"{tag}：名稱 {ref['name']} 已不指向 {ref['sheet']}!{ref['cell']}")
                    if not same(names.get(ref["name"]), v):
                        err.append(f"{tag}：名稱 {ref['name']} 快照值 {names.get(ref['name'])} ≠ 活頁簿 {v}")
            elif (ref["file"], ref["sheet"], ref["cell"]) not in seed_cells:
                err.append(f"{tag}：{ref['file']} {ref['sheet']}!{ref['cell']} 不在 seed_actuals.csv")
            if not is_num(v):
                err.append(f"{tag}：{ref['file']} {ref['sheet']}!{ref['cell']} 不是數字（{v!r}）")
                break
            vals.append(v)
            n_src += 1
        else:
            op = c["算式"]
            if op == "＝" and len(vals) == 1:
                exp = vals[0]
            elif op == "Σ" and len(vals) >= 2:
                exp = sum(vals)
            elif op == "差" and len(vals) >= 2:
                exp = vals[0] - sum(vals[1:])
            elif re.fullmatch(r"差:\d+", str(op)) and len(vals) > int(op[2:]) >= 2:
                k = int(op[2:])
                exp = sum(vals[:k]) - sum(vals[k:])
            else:
                err.append(f"{tag}：算式 {op!r} 與來源格數 {len(vals)} 不合")
                continue
            if not same(exp, c["值"]):
                err.append(f"{tag}：表上值 {c['值']} ≠ 來源重算 {exp}")
            if op != "＝" and "Derived" not in str(rowmap[(c["表號"], int(c["列序"]))]["標記"]).split("、"):
                err.append(f"{tag}：加總或相減的格，該列標記須含 Derived")
    # 表上每個數字格都要有來源登錄（列標籤以外的數字，除了「債、股權＝0（無採用列）」）
    for r in trows:
        for i in range(1, 9):
            v = r.get(f"欄{i}")
            if is_num(v) and (r["表號"], int(r["列序"]), i) not in seen and not (r["表號"] == "表3" and i in (5, 6) and v == 0):
                err.append(f"{r['表號']}／第 {r['列序']} 列／欄{i}：數字格 {v} 沒有登錄來源（Trend_TableCells）")
    # (乙) 重產比對
    def eq(a, b):
        return (is_num(a) and is_num(b) and same(a, b)) or str(a if a is not None else "") == str(b if b is not None else "")
    for name, got, want, cols in (("表", tabs, meta["tables"], TABLE_COLS), ("表列", trows, meta["trows"], TROW_COLS),
                                  ("數字格", cells, meta["tcells"], CELL_COLS)):
        if len(got) != len(want):
            err.append(f"{name}數不同：趨勢表 {len(got)}、重產 {len(want)}")
        for a, b in zip(got, want):
            for k in cols:
                if not eq(a.get(k), b.get(k)):
                    err.append(f"{name} {b.get('表號')}／{b.get('列序', '')} 欄「{k}」不同：趨勢表 {a.get(k)!r}、重產 {b.get(k)!r}")
    intro = None
    for row in wb["README"].iter_rows(min_row=1, max_row=30, max_col=2, values_only=True):
        if row[0] == "導讀":
            intro = row[1]
    if intro != meta["intro"]:
        err.append(f"導讀不同：趨勢表 {intro!r}、重產 {meta['intro']!r}")
    return len(cells), n_src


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
    n_tc, n_ts = verify_tables(wb, brel, names, seed_cells, meta, err)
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
    print(f"build_trend --verify：{cur}｜{len(points)} 點｜基準儲存格 {n_base} 格、公司模型儲存格 {n_model} 格逐格對回｜表上數字格 {n_tc} 格（來源格 {n_ts} 格）逐格對回｜ERROR {len(err)}")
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
    write_trend_xlsx(os.path.join(ROOT, rel), "Wattonomics", f"{meta['bfile']}（{meta['ver']}）", charts, pts, notes,
                     tables=meta["tables"], table_rows=meta["trows"], intro=meta["intro"])
    add_cells_sheet(os.path.join(ROOT, rel), meta["tcells"])
    with open(os.path.join(HERE, "CURRENT"), "w", encoding="utf-8") as f:
        f.write(os.path.basename(rel) + "\n")
    by = {}
    for p in pts:
        by.setdefault((p["圖號"], p["序列"], p["性質"]), 0)
        by[(p["圖號"], p["序列"], p["性質"])] += 1
    for (c, s, k), n in by.items():
        print(f"  {c}｜{s}｜{k} {n} 點")
    print(f"已寫 {rel}（{len(charts)} 張圖、{len(pts)} 點；{len(meta['tables'])} 張表、{len(meta['trows'])} 列、{len(meta['tcells'])} 個數字格）；CURRENT → {os.path.basename(rel)}")


if __name__ == "__main__":
    main()
