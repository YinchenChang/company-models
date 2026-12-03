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
除此之外不做任何計算（不算成長率、不算比值）。圖卡的讀數文字由 Trend 表內某一點的值格式化而成。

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

TREND_DATE = "20261203"
TREND_SEQ = "t1"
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

    def add(cid, series, period, x, v, unit, kind, tag, src, note=""):
        if not is_num(v):
            raise SystemExit(f"停止：{cid}／{series}／{period} 沒有數值")
        pts.append({"圖號": cid, "序列": series, "期間": str(period), "x": x, "值": v, "單位": unit, "性質": kind,
                    "標記": tag, "來源": src, "備註": note})
        return v

    def add_name(cid, series, year, name, unit, kind="基準", tag="Derived", note=""):
        v, src = nm(name)
        return add(cid, series, year, year, v, unit, kind, tag, src, note)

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
            and ev[2029][2] < thr and ev[2030][2] < thr):
        raise SystemExit("停止：WIF_Evidence 的低／高值與 W1 圖說的描述（2026 高於門檻、2027–2028 跨門檻、2029–2030 低於門檻）不符，請更新圖說")
    n_w1 = ("活頁簿 Deploy 頁整列標「基準」；2024–2025 來自站點觀測與第三方推估（In 頁 Epoch 列標 Analogy），不是公司公布的實績，所以不畫實線。"
            "承重輸入含 Assumed／Analogy（k_chip2it、g_lt、lag_on、inv_on、ai_sh）；活頁簿沒有市場 GW 的低／高值，故無色帶。")
    for y in range(2024, 2033):
        add_name("W1", "年底上線（主路徑）", y, f"WIF_MktGW_YE_{y}", "IT GW", note=n_w1)
    for y in range(2024, 2033):
        add_name("W1", "年底上線（只計站點證據）", y, f"WIF_MktGW_YE_A_D0_SiteOnly_{y}", "IT GW",
                 note="SiteOnly：只計園區站點證據（甲），不含由資本支出推得的部分；與主路徑的差距＝尚無站點證據支撐的量。" + n_w1)
    for y in range(2024, 2033):
        extra = ""
        if y in ev:
            extra = (f"該年證據比例 WIF_Evidence_{y}＝{fmt(ev[y][0])}（低 {fmt(ev[y][1])}、高 {fmt(ev[y][2])}；"
                     f"分母含主路徑年新增與覆蓋缺口，門檻 50%）。")
        add_name("W1", "年新增（主路徑，毛額）", y, f"WIF_MktGW_Add_{y}", "IT GW", note=extra + "毛額，未扣汰換。" + n_w1)
    w1_read = next(p for p in pts if p["圖號"] == "W1" and p["序列"] == "年底上線（主路徑）" and p["期間"] == "2026")

    # ── W2 資金缺口（A）──────────────────────────────────
    n_w2 = ("11 家代表玩家（不含中國）；公式推得。承重輸入：每 GW 建置成本（Tokenomics）、廠房提前入帳 lag_bldg〔Assumed 12／18／24 月〕、"
            "AI 占比 ai_sh〔Assumed〕、各家個股模型基準情境的營業現金流。活頁簿內沒有這幾列的低／高值（敏感度另由 tools/gap_sensitivity.py 重算），故無色帶。")
    for y in range(2026, 2031):
        add_name("W2", "需要的錢（AI＋非 AI 資本支出）", y, f"WIF_Gap_Need_A_D0_{y}", "US$B", note=n_w2)
    for y in range(2026, 2031):
        add_name("W2", "營業現金流", y, f"WIF_Gap_OCF_{y}", "US$B", note="不扣股票買回與股利。" + n_w2)
    for y in range(2026, 2031):
        add_name("W2", "當年尚需新融資", y, f"WIF_Gap_Short_A_D0_{y}", "US$B", note="負值＝當年營業現金流有餘。" + n_w2)
    for y in range(2026, 2031):
        add_name("W2", "累計尚未安排", y, f"WIF_Gap_CumUnarranged_A_D0_{y}", "US$B",
                 note="＝2026 起累計尚需新融資 − 期初現金（WIF_Gap_OpenCash）；已簽未起租租賃與表外合資承諾不作來源。" + n_w2)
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
    seed = [r for r in load_seed() if r["圖號"] == "W3"]
    comps = [c for c, _, _ in PLAYERS_W3]
    for q in QUARTERS:
        rs = [r for r in seed if r["期間"] == q]
        if sorted(r["成分"] for r in rs) != sorted(comps):
            raise SystemExit(f"停止：種子檔 {q} 的公司不是 {comps}")
        rs.sort(key=lambda r: comps.index(r["成分"]))
        add("W3", "四家季度實績合計", q[2:], qx(q), sum(r["值"] for r in rs), "US$B", "實績", "Derived",
            SEP.join(ref_cell(r["檔案"], r["工作表"], r["儲存格"]) for r in rs),
            "算式：Σ 四格（" + "、".join(f"{r['成分']} {fmt(r['值'])}〔{r['標記']}〕" for r in rs) + "）。各家口徑不同："
            "Microsoft 公司口徑含融資租賃、Alphabet 購置不動產與設備、Amazon 現金淨額、Meta 含融資租賃本金；與模型路徑逐家同口徑。")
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
        for qn in ((4,) if y == 2024 else (1, 2, 3, 4)):
            q = f"{y}Q{qn}"
            add("W3", "Wattonomics 年度路徑 ÷ 4", q[2:], qx(q), tot / 4, "US$B", "基準", "Derived",
                SEP.join(s for _, _, s in cells),
                f"算式：Σ 四格 ÷ 4（{y} 曆年資本支出：" + "、".join(f"{c} {fmt(v)}" for c, v, _ in cells) + "；年度值平均分到四季，同年四季同值，不代表季節分布）。"
                "曆年值由各家財年資本支出換算（In Y9 個股模型基準，輸入為公司實績／指引，Interested-party）；"
                "Microsoft 2025 曆年值混用 FY2025 現金口徑與 FY2026 公司口徑。")
    w3_read = next(p for p in pts if p["圖號"] == "W3" and p["性質"] == "實績" and p["期間"] == "26Q3")

    # ── W4 資金來源結構（I）──────────────────────────────
    FUND_ROW0 = {"msft": 5, "googl": 8, "amzn": 11, "meta": 14, "orcl": 17, "crwv": 20}  # Funding 頁各家 2024 列
    w4 = {}
    for comp, key in PLAYERS_W4:
        for y in (2024, 2025, 2026):
            v, src = nm(f"WIF_Funding_{key}_{y}_gross_ext_pct")
            if v is None:
                continue
            fr = FUND_ROW0[key] + (y - 2024)
            if B.cell("Funding", f"B{fr}") != key or B.cell("Funding", f"C{fr}") != y:
                raise SystemExit(f"停止：Funding 第 {fr} 列不是 {key} {y}")
            plabel = B.cell("Funding", f"D{fr}")
            w4[(key, y)] = add("W4", comp, y, y, v, "比", "實績", "Derived", src,
                               f"期間＝{plabel}（Funding!D{fr}）。【總額】外部資金（發債＋定期貸款＋GPU 擔保債＋私募信貸＋新增融資租賃＋表外合資＋股權）÷ 同期資本支出；"
                               "由 FundRaw 採用列（公司財報與公告）以公式彙總，可大於 1。")
    w4_a, w4_b = [next(p for p in pts if p["圖號"] == "W4" and p["序列"] == "Amazon" and p["期間"] == str(y)) for y in (2025, 2026)]

    # ── W5 錢花到哪裡（A）────────────────────────────────
    n_w5 = ("＝主路徑年新增 IT GW × 每 IT GW 成本（Tokenomics 每 GW 係數；IT 依 SegIn 次產業比例、廠房依 Facility 頁拆分）。"
            "全市場口徑（含中國與其他）；2024–2025 也是模型推得，不是實績。")
    for series, key in (("IT 設備", "WIF_Spend_it_sum"), ("廠房", "WIF_Spend_fac_sum"), ("自建發電", "WIF_Spend_self_gen")):
        for y in range(2024, 2033):
            extra = "自建比例 self_sh〔Assumed 0.1／0.2／0.35〕、單價 self_px〔Analogy〕；活頁簿未給本列低／高值。" if key.endswith("self_gen") else ""
            add_name("W5", series, y, f"{key}_{y}", "US$B", note=extra + n_w5)
    r5 = {s: next(p for p in pts if p["圖號"] == "W5" and p["序列"] == s and p["期間"] == "2026") for s in ("IT 設備", "廠房", "自建發電")}

    asof_base = f"{bfile[:4]}-{bfile[4:6]}"
    charts = [
        {"圖號": "W1", "標題": "全市場上線了多少 AI 算力？", "原理類別": "P", "屬性": "最重要", "圖型": "line", "單位": "IT GW",
         "讀數": f"{fmt(w1_read['值'])} GW", "讀數說明": "2026 年底上線（主路徑基準）", "資料至": asof_base,
         "圖說": "兩條年底線的差距＝還沒有站點證據、由資本支出推得的量。證據比例 2026 年高於 50% 門檻，2027–2028 年的區間跨門檻，"
                "2029–2030 年約兩成、2031 年後未量測；全線為本庫基準，2024–2025 也不是公司公布的實績。",
         "內頁錨點": "#h1s"},
        {"圖號": "W2", "標題": "蓋資料中心的錢夠不夠？", "原理類別": "A", "屬性": "最重要", "圖型": "line", "單位": "US$B",
         "讀數": f"{fmt(w2_read['值'])}", "讀數說明": "2028 年底累計尚未安排（最高點）", "資料至": asof_base,
         "圖說": "11 家代表玩家當一間公司：需要的錢高於營業現金流的年份要靠新融資；累計線已扣期初現金，轉負表示現金流補得回來。"
                "全為模型推得的基準；2024–2025 年分別有 7、5 家沒有營業現金流模型值，不放進本圖（見內頁）。",
         "內頁錨點": "#gapSec"},
        {"圖號": "W3", "標題": "大廠每季實際花的錢，跟得上模型路徑嗎？", "原理類別": "A", "屬性": "最需追蹤", "圖型": "line", "單位": "US$B／季",
         "讀數": f"{fmt(w3_read['值'])}", "讀數說明": "2026Q3 四家合計實績", "資料至": "2026-09",
         "圖說": "實線＝Microsoft、Alphabet、Amazon、Meta 單季資本支出合計（全公司，不只 AI）；虛線＝Wattonomics 曆年路徑平均分到四季，只能比水準、不能比季節。"
                "2025 年以前的路徑取自同一批財報、2026 年含前三季實績與公司指引，相符不算驗證；要追蹤的是 2026Q4 起實績落在虛線哪一側。"
                "各家口徑不同；Oracle、CoreWeave、Nebius 未納入。",
         "內頁錨點": "#h2s"},
        {"圖號": "W4", "標題": "花的錢有多少是向外面借來或募來的？", "原理類別": "I", "屬性": "最需追蹤", "圖型": "line", "單位": "比（外部資金總額 ÷ 資本支出）",
         "讀數": f"Amazon {fmt(w4_a['值'])} → {fmt(w4_b['值'])}", "讀數說明": "2025 → 2026 前九個月", "資料至": "2026-09",
         "圖說": "1＝當期對外籌的錢等於當期資本支出，可大於 1。期間不一致：Microsoft、Oracle 為財年，Alphabet、Amazon、Meta 的 2026 為前九個月，"
                "CoreWeave 的 2026 為上半年；沒有揭露的期間不畫。xAI、Nebius 等見內頁。",
         "內頁錨點": "#h2s"},
        {"圖號": "W5", "標題": "這些錢最後流到哪裡？", "原理類別": "A", "屬性": "最重要", "圖型": "stack", "單位": "US$B",
         "讀數": f"IT 設備 {fmt(r5['IT 設備']['值'])}", "讀數說明": f"2026 年；廠房 {fmt(r5['廠房']['值'])}、自建發電 {fmt(r5['自建發電']['值'])}", "資料至": asof_base,
         "圖說": "全市場 AI 資料中心每年的建置金額＝年新增 GW × 每 GW 成本，拆成 IT 設備、廠房、自建發電；是供應商營收的上限來源。"
                "全為模型推得（淡色虛框），每 GW 成本取自 Tokenomics，另見內頁次產業拆分。",
         "內頁錨點": "#h3s"},
    ]
    notes = [
        f"資料權威：基準活頁簿 {brel}（具名範圍並與快照 wattonomics/data/{snap_file} 的 names 交叉比對，同值）。",
        "來源欄格式：「檔名｜名稱 WIF_…｜工作表!儲存格」或「檔名｜工作表!儲存格」，多格以「；」分隔；備註以「算式：」開頭者為加總或 ÷4 的換算點。",
        "W3 實績取自各公司模型 dist 內現行 xlsx 的 Q 頁（wattonomics/trend/seed_actuals.csv 逐格登錄）；核對：python3 wattonomics/trend/build_trend.py --verify。",
    ]
    meta = {"brel": brel, "ver": ver, "bfile": bfile}
    return meta, charts, pts, notes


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
