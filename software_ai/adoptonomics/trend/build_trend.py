#!/usr/bin/env python3
"""Adoptonomics 網頁開頭趨勢帶（A1–A5）的趨勢活頁簿產生與核對。

規格：docs/plan/nomics趨勢圖規格.md v1.1（一張圖一列、摘要三行＋詳細說明折疊、流量畫柱、存量與比率畫線）；
同時適用 docs/plan/高不確定性預估工作原則.md（實績、公司自揭與本庫基準分開畫；證據到哪，實線畫到哪）。
共用程式在 tools/trend_charts/（只呼叫，不複製改寫）。

用法（repo 根目錄）：
    python3 software_ai/adoptonomics/trend/build_trend.py              # 產生趨勢活頁簿並寫 trend/CURRENT
    python3 software_ai/adoptonomics/trend/build_trend.py --verify     # 現行趨勢活頁簿逐點對回基準活頁簿（不同即結束碼 1）
    選項：--date YYYYMMDD（檔名日期，預設今天）、--seq N（-t 序號，預設 1）

資料規則（本程式強制）：
  - 圖上每一點只來自現行基準活頁簿（dist/ 內唯一的 Adoptonomics xlsx；LibreOffice 重算後的儲存值）的儲存格。
    「來源」欄寫成「檔案路徑｜式子」，式子只有兩種：
        工作表!儲存格                         直接抄
        工作表!儲存格 ÷ 工作表!儲存格         換成同一序列基期的倍數（規格第 3 節末條；標 Derived，備註寫算式與原值）
    --verify 以同一份式子從基準活頁簿重算，逐點比對；另重產全部圖卡與點，逐欄比對。
  - 儲存格不寫死列號：依序列 ID（TS、Basket 頁 A 欄）或公司名（Subst 頁）掃描定位，欄位以表頭文字確認，表頭變動即停。
  - 本程式不放手打數字：摘要、讀數、圖說裡的數值一律由點值格式化而來（trend_svg.fmt）；摘要對走勢的描述逐句對點值斷言，不符即停。
  - 供給端（全市場上線 IT GW）權威在 AI供應鏈：只讀基準活頁簿 Velocity 頁抄自 Wattonomics 快照的值，並與 wattonomics/data/ 內
    同版快照的 WIF_MktGW_YE_* 交叉比對（不同即停）；不另估。
  - 趨勢活頁簿不是基準：不含公式、不新增具名範圍；基準活頁簿與其版號不因趨勢圖而變動。基準升版時同輪重產。
  - 公開檔：不寫人名、不寫個人情境。
"""
from __future__ import annotations

import argparse
import datetime as dt
import glob
import json
import os
import re
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ADOPT = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(ADOPT))
sys.path.insert(0, os.path.join(ROOT, "tools", "trend_charts"))
from trend_svg import CHART_COLS, POINT_COLS, fmt, load_trend  # noqa: E402
from trend_xlsx import write_trend_xlsx  # noqa: E402

SUMMARY_MAX = 120
REF = re.compile(r"([A-Za-z_][A-Za-z0-9_]*)!([A-Z]{1,3}[0-9]+)")
EXPR = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*![A-Z]{1,3}[0-9]+(?: ÷ [A-Za-z_][A-Za-z0-9_]*![A-Z]{1,3}[0-9]+)?$")


def stop(msg: str):
    raise SystemExit("停止：" + msg)


def is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def same(a, b) -> bool:
    return is_num(a) and is_num(b) and abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b))


class Book:
    """基準活頁簿（重算後的儲存值）。"""

    def __init__(self, path: str):
        self.path = path
        self.name = os.path.basename(path)
        self.rel = os.path.relpath(path, ROOT).replace(os.sep, "/")
        self.wb = openpyxl.load_workbook(path, data_only=True)
        m = re.search(r"_Adoptonomics_(v[\d.]+)\.xlsx$", self.name)
        if not m:
            stop(f"基準檔名看不出版號：{self.name}")
        self.ver = m.group(1)

    def v(self, ref: str):
        s, c = ref.split("!")
        return self.wb[s][c].value

    def num(self, ref: str) -> float:
        x = self.v(ref)
        if not is_num(x):
            stop(f"基準活頁簿 {ref} 不是數字：{x!r}")
        return float(x)

    def header(self, sheet: str, row: int, want: dict):
        """確認表頭：want＝{欄字母: 表頭文字}。"""
        for col, text in want.items():
            got = str(self.v(f"{sheet}!{col}{row}") or "").strip()
            if got != text:
                stop(f"{sheet}!{col}{row} 表頭為「{got}」，預期「{text}」（版面已變，請更新 build_trend.py）")

    def rows_where(self, sheet: str, col: str, key: str, r0: int, r1: int | None = None) -> list[int]:
        ws = self.wb[sheet]
        return [r for r in range(r0, (r1 or ws.max_row) + 1) if str(ws[f"{col}{r}"].value or "").strip() == key]


def base_path() -> str:
    files = sorted(glob.glob(os.path.join(ADOPT, "dist", "*_Adoptonomics_v*.xlsx")))
    if len(files) != 1:
        stop(f"dist/ 應只有一個現行 Adoptonomics xlsx，找到 {len(files)} 個")
    return files[0]


def evaluate(expr: str, book: Book) -> float:
    if not EXPR.match(expr):
        raise ValueError(f"來源式子不是允許的形式：{expr!r}")
    vals = [book.num(m.group(0)) for m in REF.finditer(expr)]
    return vals[0] if len(vals) == 1 else vals[0] / vals[1]


def qx(period: str) -> float:
    """季末的 x（年的小數）：2026Q3 → 2026.75。"""
    m = re.fullmatch(r"(\d{4})Q([1-4])", period)
    if not m:
        stop(f"期間不是 YYYYQn：{period}")
    return int(m.group(1)) + int(m.group(2)) / 4


def mx(ym: str) -> float:
    """月底的 x：2026-10 → 2026 + 10/12。"""
    m = re.fullmatch(r"(\d{4})-(\d{2})", ym)
    if not m:
        stop(f"期間不是 YYYY-MM：{ym}")
    return round(int(m.group(1)) + int(m.group(2)) / 12, 4)


def short(ym: str) -> str:
    return ym[2:]  # 2026-10 → 26-10


# ── 五張圖 ─────────────────────────────────────────────────

def build(book: Book):
    P: list[dict] = []
    C: list[dict] = []
    src = lambda expr: f"{book.rel}｜{expr}"  # noqa: E731

    def add(cid, series, period, x, expr, unit, kind, tag, note="", axis="左", draw="線", lab=False):
        P.append(dict(圖號=cid, 序列=series, 期間=str(period), x=x, 值=evaluate(expr, book), 單位=unit, 性質=kind, 標記=tag,
                      軸=axis, 畫法=draw, 標籤="是" if lab else "", 來源=src(expr), 備註=note))
        return P[-1]["值"]

    def val(cid, series, period):
        for p in P:
            if (p["圖號"], p["序列"], p["期間"]) == (cid, series, str(period)):
                return p["值"]
        raise KeyError((cid, series, period))

    def pts(cid, series):
        return [p for p in P if p["圖號"] == cid and p["序列"] == series]

    def card(**kw):
        if len(kw["摘要"]) > SUMMARY_MAX:
            stop(f"{kw['圖號']} 摘要 {len(kw['摘要'])} 字，上限 {SUMMARY_MAX}")
        if "#" not in kw["內頁錨點"]:
            stop(f"{kw['圖號']} 內頁錨點格式不對")
        C.append({c: kw.get(c, "") for c in CHART_COLS})

    # ── A1（P）AI 進到工作裡有多深：美國就業者的 AI 輔助工時與節省工時占比 ──────────────
    book.header("TS", 5, {"A": "ID", "C": "期間", "D": "值", "E": "單位", "F": "標記", "G": "來源"})
    u1 = "%（占總工時）"
    A1 = [("E3_RPS_HRS", "AI 輔助工時：全體就業者"), ("E3_RPS_HRS_CM", "AI 輔助工時：電腦與數學職業"),
          ("R1_RPS_TS", "AI 節省工時：全體就業者"), ("R1_RPS_TS_CM", "AI 節省工時：電腦與數學職業")]
    for sid, name in A1:
        rows = sorted(book.rows_where("TS", "A", sid, 6), key=lambda r: qx(str(book.v(f"TS!C{r}"))))
        if len(rows) < 2:
            stop(f"TS 頁序列 {sid} 少於 2 點")
        for i, r in enumerate(rows):
            per, tag = str(book.v(f"TS!C{r}")), str(book.v(f"TS!F{r}")).strip()
            if tag != "Verified" or str(book.v(f"TS!E{r}")).strip() != "%":
                stop(f"TS!F{r}／E{r} 的標記或單位已變（{tag}），請重看 A1 的性質")
            add("A1", name, per, qx(per), f"TS!D{r}", u1, "實績", "Verified",
                note=f"出處：{book.v(f'TS!G{r}')}；聖路易聯邦準備銀行資料庫（FRED）收錄的即時人口調查，受訪者自陳；x 取季末。", lab=(i == len(rows) - 1))
    a_all, a_cm, s_all = "AI 輔助工時：全體就業者", "AI 輔助工時：電腦與數學職業", "AI 節省工時：全體就業者"
    last = pts("A1", a_all)[-1]["期間"]
    if not (last == pts("A1", a_cm)[-1]["期間"] == pts("A1", s_all)[-1]["期間"]):
        stop("A1 各序列最新一季不同，請重看摘要")
    yago = f"{int(last[:4]) - 1}{last[4:]}"
    if not val("A1", a_all, last) < val("A1", a_all, yago):
        stop("A1：全體輔助工時占比已高於一年前，請重寫摘要")
    if not (val("A1", s_all, last) > val("A1", s_all, yago)):
        stop("A1：全體節省工時占比已不高於一年前，請重寫摘要")
    cm_vals = [p["值"] for p in pts("A1", a_cm)]
    if not (min(cm_vals) > max(p["值"] for p in pts("A1", a_all))):
        stop("A1：電腦與數學職業已非每季都高於全體，請重寫摘要")
    all_periods = [p["期間"] for p in pts("A1", s_all)]
    gap = [q for q in [p["期間"] for p in pts("A1", a_all)] if q not in all_periods]
    card(圖號="A1", 標題="AI 進到工作裡有多深？", 原理類別="P", 屬性="最重要", 圖型="line", 單位=u1, 右軸單位="",
         讀數=f"{fmt(val('A1', a_all, last))}%", 讀數說明=f"{last} 美國全體就業者的 AI 輔助工時占比；一年前（{yago}）{fmt(val('A1', a_all, yago))}%",
         摘要=(f"美國就業者自陳：有 AI 輔助的工時、被 AI 省下的工時，各占總工時多少。全體輔助工時 {yago} {fmt(val('A1', a_all, yago))}%、{last} {fmt(val('A1', a_all, last))}%，"
               f"沒有高於一年前；電腦與數學職業較高，但逐季起伏大。抽樣誤差未取得。"),
         資料至=f"{last[:4]}-{int(last[5]) * 3:02d}",
         圖說=("四條線都是「占總工時的比率」：輔助工時＝工作時有用生成式 AI 的工時；節省工時＝受訪者估計因 AI 省下的工時。兩者都是受訪者自陳，不是實測產出。"
               "來源：聖路易聯邦準備銀行資料庫（FRED）收錄的即時人口調查「生成式 AI 採用追蹤」（美國 18–64 歲就業者，季頻；研究者 Bick、Blandin、Deming，"
               "引用請求：The Rapid Adoption of Generative AI, Management Science (2026)），各點的序列代號見備註。"
               "問卷是區間選項，數值取上下界的中點；抽樣誤差未取得，所以單季升降不能直接當成趨勢改變，職業別樣本較小、波動更大。"
               f"全體就業者的節省工時占比缺 {'、'.join(gap) if gap else '（無）'}（基準活頁簿 TS 頁沒有該季的值，不內插）。"
               f"全體節省工時占比 {yago} {fmt(val('A1', s_all, yago))}%、{last} {fmt(val('A1', s_all, last))}%。只有美國；公司自揭、未校準的公開 token 量同期成長數倍（權威在 AI供應鏈，見 Tokenomics 首頁趨勢圖），兩者範圍不同，只能比方向。"),
         內頁錨點="#ts")

    # ── A2（A）軟體與 IT 服務公司的 AI 營收占營收多少（公司自揭）──────────────────────
    book.header("Basket", 5, {"A": "序列 ID", "B": "公司", "C": "指標", "E": "季末", "H": "值", "I": "單位", "J": "分母值（同單位）", "K": "占比 %",
                              "S": "標記", "U": "口徑備註", "V": "網址", "W": "分母名稱"})
    b_end = min(r for r in range(6, 200) if book.v(f"Basket!A{r}") is None)  # A 段逐列表的結尾

    def brow(sid):
        rows = sorted(book.rows_where("Basket", "A", sid, 6, b_end), key=lambda r: mx(str(book.v(f"Basket!E{r}"))))
        if not rows:
            stop(f"Basket 頁找不到序列 {sid}")
        return rows

    u2 = "%（AI 營收 ÷ 同口徑營收）"
    A2 = [("B_CRM_AF", "Salesforce：Agentforce 年化經常性營收"), ("B_WDAY_AI", "Workday：AI 年化經常性營收"),
          ("B_ACN_REV", "Accenture：生成式 AI 當季營收"), ("B_ACN_REV2", "Accenture：advanced AI 當季營收（改口徑後）")]
    for sid, name in A2:
        rows = brow(sid)
        dens = {str(book.v(f"Basket!W{r}")) for r in rows}
        if len(dens) != 1:
            stop(f"{sid} 各期分母名稱不同（{dens}），不能連成一條線")
        for i, r in enumerate(rows):
            per = str(book.v(f"Basket!E{r}"))
            if str(book.v(f"Basket!S{r}")).strip() != "Interested-party" or str(book.v(f"Basket!I{r}")).strip() != "十億美元":
                stop(f"Basket 第 {r} 列的標記或單位已變，請重看 A2")
            add("A2", name, short(per), mx(per), f"Basket!K{r}", u2, "自揭", "Derived",
                note=(f"算式：AI 營收 {fmt(book.num(f'Basket!H{r}'))} ÷ 分母 {fmt(book.num(f'Basket!J{r}'))}（{book.v(f'Basket!W{r}')}；十億美元）× 100，取基準活頁簿已算好的占比。"
                      f"分子是公司自揭（原標記 Interested-party），口徑：{book.v(f'Basket!U{r}')}。出處：{book.v(f'Basket!V{r}')}。x 取公司會計季末月。"),
                lab=(i in (0, len(rows) - 1)) and sid != "B_ACN_REV2" or (sid == "B_ACN_REV2" and i == len(rows) - 1))
    crm, wd = A2[0][1], A2[1][1]
    acn2 = brow("B_ACN_REV2")[0]
    if "非年化" not in str(book.v(f"Basket!U{acn2}")) or str(book.v(f"Basket!W{acn2}")) != "當季營收":
        stop("A2：Accenture advanced AI 的口徑備註或分母名稱已變，請重看圖說")
    for sid, name in A2:
        vs = [p["值"] for p in pts("A2", name)]
        if vs != sorted(vs):
            stop(f"A2：{name} 已非逐期上升，請重寫摘要")
    c0, c1 = pts("A2", crm)[0], pts("A2", crm)[-1]
    w1 = pts("A2", wd)[-1]
    adbe = brow("B_ADBE_AIF")
    if len({str(book.v(f"Basket!W{r}")) for r in adbe}) == 1:
        stop("Adobe AI-first 各期分母已一致，可以納入 A2，請更新")
    card(圖號="A2", 標題="軟體與 IT 服務公司的 AI 營收，占營收多少？", 原理類別="A", 屬性="最重要", 圖型="line", 單位=u2, 右軸單位="",
         讀數=f"{fmt(c1['值'])}%", 讀數說明=f"{c1['期間']} Salesforce Agentforce 年化經常性營收 ÷ 年化訂閱與支援營收（本庫主指標；公司自揭；此口徑之後已停止更新）；Workday {w1['期間']} {fmt(w1['值'])}%",
         摘要=(f"公司自己揭露的 AI 營收 ÷ 同口徑營收（空心點＝公司自揭）。Salesforce Agentforce {c0['期間']} {fmt(c0['值'])}%、{c1['期間']} {fmt(c1['值'])}%；"
               "三家都逐期上升。部分是下限值、約值或推算值，各家定義不同，不能跨公司比高低。"),
         資料至=max(str(book.v(f"Basket!E{r}")) for sid, _ in A2 for r in brow(sid)),
         圖說=("恆等式：AI 營收占比＝公司揭露的 AI 營收 ÷ 同一口徑的營收。Salesforce＝Agentforce 年化經常性營收 ÷（當季訂閱與支援營收 × 4）；Workday＝AI 年化經常性營收 ÷（當季訂閱營收 × 4）；"
               "Accenture＝當季 AI 營收 ÷ 當季營收（不年化）。分母都不是公司總營收，各點備註寫明分母名稱。只畫同一個序列內、分母口徑一致的相鄰揭露；"
               "口徑改名或擴大就換序列、線在該處斷開（Accenture 2025-08 起由「生成式 AI」改為「advanced AI」；Salesforce 2026-07 起 Agentforce 口徑擴大，之後的值不接在這條線上）。"
               "分子都出自公司，沒有第二來源，而且精確程度不一：Salesforce 2025-10 是「超過 5 億美元」的下限值；Workday 2026-04 是「接近 5 億美元」（略低於）、2026-10 是「超過 7.5 億美元」的下限值；"
               "Accenture 2025-08 那一點不是公司單季揭露，而是全年值減前三季累計的推算值（跨口徑相減，誤差約正負 1 億美元），所以圖上不標數字；其餘各點的原文限定詞與出處網址見各點備註。"
               "Salesforce 2026-01 起分母含併入的 Informatica，占比因此略被壓低。分子的種類不同（年化經常性營收、當季營收），分母也不同，所以只能看每一家自己的走勢。"
               "未畫：Adobe AI-first（兩期分母不同）、ServiceNow（改名前後各只有一點）、Snowflake（只有一點）、Salesforce 含資料雲的兩個合併口徑（不是純 AI，且與 Agentforce 重疊）、"
               "Workday 2026-01（公司未給環比，另立序列）、Microsoft（自建算力，屬供給端同源）。"
               "這不是固定樣本的籃子：每個日曆季只有一到三家揭露，而且揭露在減少（Salesforce 2026-10 季改報別的指標、Accenture 宣布不再單獨揭露）。"),
         內頁錨點="#basket")

    # ── A3（A）AI 付費金額長得跟算力供給一樣快嗎（各序列換成自己基期的倍數）──────────────
    u3 = "倍（各序列第一點＝1）"
    A3 = [("B_CRM_AF", "Salesforce：Agentforce 年化經常性營收"), ("B_ADBE_AIF", "Adobe：AI-first 年化經常性營收"), ("B_WDAY_AI", "Workday：AI 年化經常性營收")]
    for sid, name in A3:
        rows = brow(sid)
        base = rows[0]
        for i, r in enumerate(rows):
            per = str(book.v(f"Basket!E{r}"))
            add("A3", name, short(per), mx(per), f"Basket!H{r} ÷ Basket!H{base}", u3, "自揭", "Derived",
                note=(f"算式：本期 {fmt(book.num(f'Basket!H{r}'))} ÷ 同序列第一點 {fmt(book.num(f'Basket!H{base}'))}（{book.v(f'Basket!E{base}')}；十億美元）。換算只為了同軸比較，標 Derived；"
                      f"原值是公司自揭（Interested-party），口徑：{book.v(f'Basket!U{r}')}。出處：{book.v(f'Basket!V{r}')}。"),
                lab=(i == len(rows) - 1))
    # 供給端：全市場年底上線 IT GW（Wattonomics 基準；本檔 Velocity 頁抄自快照）。只畫 2025 年底 → 2026 年底：
    # 2024 年底 → 2025 年底含涵蓋範圍擴大（新納入存量），不是同一批的成長，所以不畫。
    book.header("Velocity", 5, {"A": "年", "B": "年底上線 GW"})
    yrow = {int(book.v(f"Velocity!A{r}")): r for r in range(6, 11) if is_num(book.v(f"Velocity!A{r}"))}
    if 2025 not in yrow or 2026 not in yrow:
        stop("Velocity 頁 A 段找不到 2025、2026 年")
    snap_file = open(os.path.join(ROOT, "wattonomics", "data", "CURRENT_SNAPSHOT"), encoding="utf-8").read().split()[0]
    snap = json.load(open(os.path.join(ROOT, "wattonomics", "data", snap_file), encoding="utf-8"))
    wver = snap["source"]["version"]
    if wver not in str(book.v("Velocity!A2")):
        stop(f"Wattonomics 現行快照是 {wver}，基準活頁簿 Velocity 頁讀的不是這一版；請先重建基準活頁簿")
    for y in (2025, 2026):
        if not same(book.num(f"Velocity!B{yrow[y]}"), snap["names"][f"WIF_MktGW_YE_{y}"]):
            stop(f"Velocity!B{yrow[y]} ≠ Wattonomics 快照 WIF_MktGW_YE_{y}")
    ev26 = snap["names"]["WIF_Evidence_2026"]
    sup = f"全市場上線 IT GW（AI供應鏈 Wattonomics {wver} 基準）"
    for y in (2025, 2026):
        add("A3", sup, f"{y} 年底", y + 1.0, f"Velocity!B{yrow[y]} ÷ Velocity!B{yrow[2025]}", u3, "基準", "Derived",
            note=(f"算式：{y} 年底上線 {fmt(book.num(f'Velocity!B{yrow[y]}'))} IT GW ÷ 2025 年底 {fmt(book.num(f'Velocity!B{yrow[2025]}'))} IT GW"
                  f"（WIF_MktGW_YE_{y}；權威在 AI供應鏈，本檔只讀 Wattonomics {wver} 快照，不另估）。Wattonomics 整列標基準，不是公司公布的實績；"
                  f"2026 年的證據比例 WIF_Evidence_2026＝{fmt(ev26)}。上游沒有輸出層的低／高值，未畫區間。"),
            lab=(y == 2026))
    s26 = val("A3", sup, "2026 年底")
    ends = {name: pts("A3", name)[-1] for _, name in A3}
    spans = {name: round((pts("A3", name)[-1]["x"] - pts("A3", name)[0]["x"]) * 12) for _, name in A3}
    for name, p in ends.items():
        if not (spans[name] <= 12 and p["值"] ** (12 / spans[name]) > s26):  # 只作斷言，不顯示
            stop(f"A3：{name} 換成一年的倍數已不高於供給一年的倍數，請重寫摘要與圖說")
    # 同期比較：基準活頁簿 Velocity 頁 B 段已算好各序列的年化倍數、同期供給年化倍數與錯配比（＝前者 ÷ 後者）
    book.header("Velocity", 16, {"A": "指標", "K": "年化倍數", "L": "同期供給年化倍數", "M": "錯配比"})
    VROW = {"Salesforce": "Salesforce Agentforce ARR（籃子）", "Adobe": "Adobe AI-first ARR（籃子）", "Workday": "Workday AI ARR（籃子）"}
    mm = {}
    for k, label in VROW.items():
        rr = book.rows_where("Velocity", "A", label, 17, 40)
        if len(rr) != 1:
            stop(f"Velocity 頁找不到唯一的「{label}」列")
        mm[k] = tuple(book.num(f"Velocity!{c}{rr[0]}") for c in "KLM")
        end = ends[next(n for n in ends if n.startswith(k))]
        if not same(mm[k][0], end["值"] ** (12 / spans[next(n for n in spans if n.startswith(k))])):
            stop(f"A3：Velocity 頁 {label} 的年化倍數與圖上首末點不是同一段期間，請重看圖說")
    if not all(v[2] > 1 for v in mm.values()):
        stop("A3：三家的錯配比已非全部大於 1，請重寫摘要與圖說")
    ev_lo, ev_hi = snap["names"]["WIF_Evidence_Lo_2026"], snap["names"]["WIF_Evidence_Hi_2026"]
    site = snap["names"]["WIF_MktGW_YE_A_D0_SiteOnly_2026"] / snap["names"]["WIF_MktGW_YE_A_D0_SiteOnly_2025"]  # 只寫在圖說的敏感度讀數
    if not (is_num(ev_lo) and is_num(ev_hi) and site < s26):
        stop("A3：Wattonomics 快照的證據比例低／高值或只計站點的年底值已變，請重看圖說")
    card(圖號="A3", 標題="已揭露的軟體公司 AI 營收，長得跟算力供給一樣快嗎？", 原理類別="A", 屬性="最需追蹤", 圖型="line", 單位=u3, 右軸單位="",
         讀數=f"{fmt(s26)} 倍", 讀數說明=(f"2026 年底全市場上線 IT GW 是 2025 年底的幾倍（Wattonomics {wver} 基準，不是實績）；"
                                    + "、".join(f"{n.split('：')[0]} {spans[n]} 個月 {fmt(p['值'])} 倍" for n, p in ends.items())),
         摘要=(f"各線從自己的第一點＝1 起算，只能比斜率。供給（虛線）是模型基準，2026 年底尚未發生，一年 {fmt(s26)} 倍。三家自揭 AI 營收的同期年化都較快"
               f"（需求 ÷ 供給 {fmt(min(v[2] for v in mm.values()))}–{fmt(max(v[2] for v in mm.values()))}）。只有三家、基期小；人數與工時類指標比供給慢。"),
         資料至=max(str(book.v(f"Basket!E{r}")) for sid, _ in A3 for r in brow(sid)),
         圖說=("為什麼放在一起看：下游付費對算力持有成本的覆蓋率要不惡化，付費金額至少要長得和上線 GW 一樣快（這不是回本條件，還要看起點的覆蓋率，權威在 AI供應鏈 的 Tokenomics）。"
               "單位不同（十億美元、IT GW），所以各序列都除以自己的第一點，換成「是基期的幾倍」同軸（不是「漲了幾倍」）；各線的起點月份不同，線的高低不能比，只能比同樣長度的時間內誰升得多。"
               f"供給線只有兩點：2025 年底＝1、2026 年底＝{fmt(s26)}，中間的直線不是年內實際路徑；兩點都是 Wattonomics 的模型基準。"
               "2024 年底到 2025 年底那一段沒有畫：該年的年底值含新納入統計的既有存量（涵蓋範圍擴大），不是同一批資料中心的成長。"
               "圖上各線的時間長度不同（" + "、".join(f"{n.split('：')[0]} {spans[n]} 個月" for n in ends) + "；供給 12 個月），所以不能直接比線的終點高低。換成同一段期間的年化倍數（基準活頁簿「速度」頁）："
               + "；".join(f"{k} 年化 {fmt(v[0])} 倍、同期供給 {fmt(v[1])} 倍、需求 ÷ 供給 {fmt(v[2])}" for k, v in mm.items()) + "。差距最小的兩家是 Workday 與 Adobe；Adobe 兩端都是下限值、產品範圍在 2026 年擴大，單看這一家不足以判定比供給快。同期供給倍數自基準 v0.4 起用同一涵蓋範圍計算（見「速度」頁 A 段；Salesforce、Adobe 兩列的期間跨 2025 年，若 2025 年才納入統計的既有存量當年沒有成長，同期供給倍數會更低、需求 ÷ 供給更高）。"
               f"供給線的不確定性：2026 年底是尚未發生的模型值，證據比例 {fmt(ev26)}（低 {fmt(ev_lo)}、高 {fmt(ev_hi)}）；上游沒有輸出層的低／高值，所以沒有畫色帶。只計站點證據的讀法是 {fmt(site)} 倍（敏感度，不是本圖的線）。"
               "需求線是公司自揭，限定詞會讓倍數偏向一邊：Salesforce 第一點是「超過 5 億美元」的下限，所以 2.4 倍偏高；Workday 第一點是「接近」、最新一點是「超過」，所以 1.5 倍偏低；Adobe 三期皆「超過」，方向不明，"
               "且 AI-first 涵蓋的產品在 2026 年比 2025 年多，倍數含範圍擴大。基期小的時候倍數本來就高。"
               "這三條線是「連續揭露且口徑沒變」的序列，有選樣偏誤：Salesforce 的線停在 2026-04，之後口徑擴大、再改報別的指標；Accenture 揭露的是當季 AI 營收（不是經常性營收，見上一張圖），沒有放進來。"
               "相反的證據（見「速度」頁）：人數、企業家數、工時類指標的年化倍數全部低於同期供給；消費端的付費訂閱與廣告產品也低於供給。所以這張圖不能讀成「需求追上供給」，"
               "只能讀成「已揭露的企業軟體 AI 營收，從很小的基期起算，升得比供給快」。GW 也含訓練與公司自用，對應的營收不在需求線裡。"),
         內頁錨點="#velocity")

    # ── A4（I）既有客戶續約時是加碼還是縮減：軟體公司淨留存率（公司自揭）──────────────
    hdr = next((r for r in range(1, 200) if str(book.v(f"Subst!D{r}") or "").strip() == "淨留存率 %"), None)
    if hdr is None:
        stop("Subst 頁找不到「淨留存率 %」表頭")
    book.header("Subst", hdr, {"A": "公司", "B": "期間", "C": "期末", "E": "口徑", "F": "標記", "G": "出處"})
    n_end = min(r for r in range(hdr + 1, 400) if book.v(f"Subst!A{r}") is None)
    u4 = "%（淨留存率；100＝與一年前持平）"

    # x 的放法（為了看得清楚）：年度值放在「會計年度結束所在的年底」那一格（12 月底與次年 1 月底結束的年度畫在同一格），
    # 最新一季放在該季中間月份所屬的日曆季（8–10 月的季度與 7–9 月的季度都放 Q3），避免相隔一個月的兩點標籤重疊。實際期末月寫在各點備註。
    def bucket(r):
        per, text = str(book.v(f"Subst!C{r}")), str(book.v(f"Subst!B{r}"))
        y, m = int(per[:4]), int(per[5:])
        annual = text.startswith("FY") and " Q" not in text or re.fullmatch(r"\d{4}-12-31", text) is not None
        if annual and m in (12, 1):
            yy = y if m == 12 else y - 1
            return f"{str(yy)[2:]} 年底", yy + 1.0, True
        mid = m - 1 if m > 1 else 12            # 該季的中間月份（季末月的前一個月）
        yq = y if m > 1 else y - 1
        q = (mid - 1) // 3 + 1
        return f"{str(yq)[2:]}Q{q}", yq + q / 4, False

    def nrr_rows(company, pred=lambda r: True):
        """該公司的年度列，加上晚於最後一個年度的最新一季（中間的季度值不畫，見圖說）。"""
        rows = sorted((r for r in book.rows_where("Subst", "A", company, hdr + 1, n_end - 1) if pred(r)), key=lambda r: (mx(str(book.v(f"Subst!C{r}"))), r))
        ann = [r for r in rows if bucket(r)[2]]
        out, seen = [], set()
        for r in ann:
            if bucket(r)[0] not in seen:
                seen.add(bucket(r)[0])
                out.append(r)
        later = [r for r in rows if not bucket(r)[2] and (not out or bucket(r)[1] > bucket(out[-1])[1])]
        if later:
            out.append(later[-1])
        return out

    def nrr_all(company):
        return sorted(book.rows_where("Subst", "A", company, hdr + 1, n_end - 1), key=lambda r: mx(str(book.v(f"Subst!C{r}"))))

    old = lambda r: str(book.v(f"Subst!E{r}") or "").startswith("舊口徑")  # noqa: E731
    A4 = [("Snowflake", nrr_rows("Snowflake")), ("HubSpot（舊口徑）", nrr_rows("HubSpot", old)),
          ("HubSpot（新口徑）", nrr_rows("HubSpot", lambda r: not old(r))), ("CrowdStrike", nrr_rows("CrowdStrike")),
          ("Datadog", nrr_rows("Datadog"))]
    LAB4 = {"Snowflake": (0, -1), "HubSpot（舊口徑）": (0,), "HubSpot（新口徑）": (-1,), "CrowdStrike": (), "Datadog": ()}  # 只標不會互相蓋住的點
    for name, rows in A4:
        if len(rows) < 2:
            stop(f"A4：{name} 少於 2 點")
        for i, r in enumerate(rows):
            per = str(book.v(f"Subst!C{r}"))
            lab_, x_, _ = bucket(r)
            if str(book.v(f"Subst!F{r}")).strip() != "Interested-party":
                stop(f"Subst!F{r} 標記已變，請重看 A4")
            add("A4", name, lab_, x_, f"Subst!D{r}", u4, "自揭", "Interested-party",
                note=f"期間：{book.v(f'Subst!B{r}')}（期末 {per}）；口徑：{book.v(f'Subst!E{r}')}；出處：{book.v(f'Subst!G{r}')}。",
                lab=(i in [k % len(rows) for k in LAB4[name]]))
    sn = pts("A4", "Snowflake")
    hn = pts("A4", "HubSpot（新口徑）")
    mid = next((p for p in sn if p["期間"] == "23 年底"), None)
    low = min(sn, key=lambda p: p["值"])
    if mid is None or not (sn[0]["值"] - mid["值"] > 3 * abs(mid["值"] - low["值"])):
        stop("A4：Snowflake 的下降已不是集中在 23 年底以前，請重寫摘要")
    if not (low["期間"].endswith("年底") and sn[-1] is not low and sn[-1]["值"] > low["值"] and not sn[-1]["期間"].endswith("年底")):
        stop("A4：Snowflake 已不是「年度低點之後最新一季回升」，請重寫摘要")
    if min(p["值"] for p in P if p["圖號"] == "A4") <= 100:
        stop("A4：已有序列不高於 100，請重寫摘要與圖說")
    last_ann = max(mx(str(book.v(f"Subst!C{r}"))) for r in A4[0][1] if bucket(r)[2])
    skipped = [r for r in nrr_all("Snowflake") if r not in A4[0][1] and not bucket(r)[2] and mx(str(book.v(f"Subst!C{r}"))) > last_ann]
    skipped_txt = "、".join(f"{book.v(f'Subst!C{r}')} 為 {fmt(book.num(f'Subst!D{r}'))}" for r in skipped)
    pal = nrr_all("Palantir")
    if len(pal) != 2 or bucket(pal[0])[2] or bucket(pal[1])[2]:
        stop("A4：Palantir 的列數或期間已變，請重看是否納入")
    sn_last = str(book.v(f"Subst!C{A4[0][1][-1]}"))
    hs_last = A4[2][1][-1]
    if "第二來源" not in str(book.v(f"Subst!E{hs_last}")) or "未經後續回溯調整" not in str(book.v(f"Subst!E{A4[0][1][0]}")):
        stop("A4：HubSpot 最新一點或 Snowflake 早期年度的口徑說明已變，請重看圖說")
    latest = [(name.replace("（新口徑）", ""), pts("A4", name)[-1]["值"]) for name, _ in A4 if "舊口徑" not in name]
    card(圖號="A4", 標題="既有客戶續約時，是加碼還是縮減？", 原理類別="I", 屬性="最需追蹤", 圖型="line", 單位=u4, 右軸單位="",
         讀數=f"{fmt(min(v for _, v in latest))}–{fmt(max(v for _, v in latest))}%",
         讀數說明=f"基準 {book.ver} 登錄的各家最新一期淨留存率（公司定義，不能跨公司比）：" + "、".join(f"{n} {fmt(v)}" for n, v in latest),
         摘要=(f"淨留存率＝既有客戶現付 ÷ 一年前，過 100 是加碼。Snowflake 由{sn[0]['期間'].replace(' ', '')}的 {fmt(sn[0]['值'])} 降到{low['期間'].replace(' ', '')}的 {fmt(low['值'])}，{sn[-1]['期間']} 回升到 {fmt(sn[-1]['值'])}，"
               f"降幅多在{mid['期間'].replace(' ', '')}前；HubSpot 新口徑 {fmt(min(p['值'] for p in hn))}–{fmt(max(p['值'] for p in hn))}。圖上分不出原因，定義各異。"),
         資料至=max(str(book.v(f"Subst!C{r}")) for _, rows in A4 for r in rows),
         圖說=("為什麼是價格訊號：AI 若讓客戶少買席位（按人頭計價被侵蝕），或讓客戶多買用量與 AI 附加產品，會反映在既有客戶續約與擴充的金額，也就是淨留存率。"
               "圖上各家都還高於 100（既有客戶整體仍在加碼），圖上沒有任何一家出現淨縮減。"
               f"資料只到基準 {book.ver} 登錄的值：Snowflake 最新一點是截至 {sn_last} 的季度（圖上放在該季中間月份所屬的日曆季）。"
               "限制：一、淨留存率是公司自訂指標，分子分母、期間（過去 12 個月或兩年期群組）、是否含用量都不同，不能跨公司比水準，只能看各家自己的走勢。"
               "二、圖上的變化不能歸因給 AI，也不能排除 AI：Snowflake 的下降大半發生在 2024 年 1 月（圖上「23 年底」）以前；同期雲端用量最佳化、景氣、定價調整都會影響這個數字，這張圖無法分離。"
               "三、精確程度不一：HubSpot 在 2023 年改口徑，新舊各自成線、不相接，最新一點（2026-09）是法說內容經第二來源轉述；Datadog 2026-09 是法說口頭「low 120s」，取 121 為代表值；"
               "Snowflake 2022-01、2023-01 兩個年度是當年揭露值、未經公司後來的回溯調整，2024-01 起是回溯調整後的值（原揭值低 2 個百分點），季度值取自公司後來重述的數列。"
               "畫法：年度值放在會計年度結束所在的年底那一格（Snowflake、CrowdStrike 的年度結束於次年 1 月底，與前一年 12 月底畫在同一格），最新一季放在該季中間月份所屬的日曆季；"
               f"年度點與最新一季之間的季度值沒有畫（Snowflake：{skipped_txt}），實際期末月見各點備註。CrowdStrike、Datadog 的點沒有標數字（最新值見讀數）。"
               f"四、多數大型軟體公司不揭露淨留存率。沒有畫的：只有一期的 Cloudflare、Trend Micro；Palantir 只有相隔一季的兩期（{fmt(book.num(f'Subst!D{pal[0]}'))}、{fmt(book.num(f'Subst!D{pal[1]}'))}，上升），"
               "是基準裡唯一明顯上升的一家，因為沒有年度點、兩期太近而未成線。"),
         內頁錨點="#subst")

    # ── A5（A）IT 服務公司的營收長得比人數快嗎（換成 FY2022＝1 的倍數）──────────────
    book.header("Subst", 5, {"A": "公司", "B": "期間", "C": "期末", "D": "員工數", "F": "營收", "N": "出處（員工）", "O": "出處（營收）"})
    u5 = "倍（各公司 FY2022＝1）"
    it_end = min(r for r in range(6, 200) if book.v(f"Subst!A{r}") is None)
    for comp in ("Accenture", "Cognizant"):
        rows = sorted(book.rows_where("Subst", "A", comp, 6, it_end - 1), key=lambda r: mx(str(book.v(f"Subst!C{r}"))))
        if len(rows) < 3 or str(book.v(f"Subst!B{rows[0]}")) != "FY2022":
            stop(f"A5：{comp} 的列數或基期（FY2022）已變")
        if [int(str(book.v(f"Subst!B{r}"))[2:]) for r in rows] != list(range(2022, 2022 + len(rows))):
            stop(f"A5：{comp} 的會計年度不連續，不能連成線")
        b = rows[0]
        if comp == "Cognizant" and "Derived" not in str(book.v(f"Subst!M{b}") or ""):
            stop("A5：Cognizant FY2022 員工數的口徑說明已變，請更新圖說")
        for colname, col, label, cite, kind5 in (("營收", "F", "營收", "O", "實績"), ("員工數", "D", "員工數", "N", "自揭")):
            for i, r in enumerate(rows):
                fy, per = str(book.v(f"Subst!B{r}")), str(book.v(f"Subst!C{r}"))
                add("A5", f"{comp}：{label}", fy, float(fy[2:]), f"Subst!{col}{r} ÷ Subst!{col}{b}", u5, kind5, "Derived",
                    note=(f"算式：{fy} {colname} {fmt(book.num(f'Subst!{col}{r}'))} ÷ FY2022 {fmt(book.num(f'Subst!{col}{b}'))}"
                          f"（單位 {book.v(f'Subst!{chr(ord(col) + 1)}{r}')}）。原值取自公司年報（基準活頁簿 Subst 頁；出處：{book.v(f'Subst!{cite}{r}') or book.v(f'Subst!{cite}{b}') or '見 Subst 頁'}）。"
                          f"x 取會計年度（實際結束月 {per}）。"),
                    lab=(i == len(rows) - 1))
    ar, ah = pts("A5", "Accenture：營收")[-1], pts("A5", "Accenture：員工數")[-1]
    cr, chh = pts("A5", "Cognizant：營收")[-1], pts("A5", "Cognizant：員工數")[-1]
    if not val("A5", "Accenture：員工數", "FY2024") > val("A5", "Accenture：營收", "FY2024"):
        stop("A5：Accenture FY2024 已非人數倍數高於營收倍數，請更新圖說")
    if not (ar["值"] > ah["值"] and cr["值"] > chh["值"]):
        stop("A5：已非兩家的營收倍數都高於人數倍數，請重寫摘要")
    card(圖號="A5", 標題="IT 服務公司的營收，長得比人數快嗎？", 原理類別="A", 屬性="最需追蹤", 圖型="line", 單位=u5, 右軸單位="",
         讀數=f"{fmt(ar['值'])} 倍／{fmt(ah['值'])} 倍", 讀數說明=f"Accenture {ar['期間']} 營收／員工數，各是 FY2022 的幾倍；Cognizant {cr['期間']} {fmt(cr['值'])}／{fmt(chh['值'])}",
         摘要=(f"皆以 FY2022＝1。Accenture {ar['期間']} 營收 {fmt(ar['值'])} 倍、人數 {fmt(ah['值'])} 倍；Cognizant {cr['期間']} {fmt(cr['值'])}、{fmt(chh['值'])} 倍。"
               "營收線較高＝每人營收上升，也可能是漲價、匯率，不等於 AI 替代。"),
         資料至=max(str(book.v(f"Subst!C{r}")) for comp in ("Accenture", "Cognizant") for r in book.rows_where("Subst", "A", comp, 6, it_end - 1)),
         圖說=("恆等式：營收＝員工數 × 每人營收。AI 若替代人力，按人力計價的 IT 服務公司應出現「營收成長、人數不跟著成長」；把兩者都換成是 FY2022 的幾倍，兩條線的距離就是每人營收的變化。"
               "營收取自兩家公司的年報（實線）；員工數是公司自揭的期末人數（空心點）：Accenture 取自年報、是約值（例如「約 814,000 人」），Cognizant 取自公司新聞稿，其中 FY2022 年底人數是推算值，而它正是 Cognizant 人數線的基期。"
               "換算只有除以同公司 FY2022 的值，標 Derived；各點備註有原值與出處。"
               "限制：一、每人營收上升有很多原因（漲價、匯率、離岸比重、併購、外包給第三方），這張圖無法分離出 AI 的部分；Accenture 在 FY2024 人數倍數高於營收倍數，方向並不單調。"
               "二、只有兩家；Fujitsu、NRI 在基準活頁簿只有不連續的年度，沒有畫。三、年度資料，一年一點；兩家會計年度不同（Accenture 8 月底、Cognizant 12 月底結束），圖上同一個會計年度畫在同一格，實際相差四個月。"
               "四、人數是期末存量、營收是全年流量，兩者不是同一個時點。"),
         內頁錨點="#subst")
    return C, P


def out_name(book: Book, date: str, seq: int) -> str:
    return f"{date}_Adoptonomics_Trend_{book.ver}-t{seq}.xlsx"


NOTES = ["基準活頁簿是 software_ai/adoptonomics/dist/ 內唯一的 Adoptonomics xlsx；本檔每一點的「來源」欄＝檔案路徑｜式子（工作表!儲存格，或兩個儲存格相除）。",
         "供給端（全市場上線 IT GW）權威在 AI供應鏈：值抄自基準活頁簿 Velocity 頁（讀 Wattonomics 快照），本檔不另估。",
         "重產：python3 software_ai/adoptonomics/trend/build_trend.py；核對：加 --verify。"]


def verify(path: str) -> int:
    book = Book(base_path())
    t = load_trend(path)
    bad = []
    if str(t["meta"].get("基準活頁簿") or "") != book.name:
        bad.append(f"趨勢活頁簿的基準活頁簿是 {t['meta'].get('基準活頁簿')}，現行基準是 {book.name}：基準已升版，須重產")
    n = 0
    for c in t["charts"]:
        for p in c["points"]:
            n += 1
            tagp = f"{p['圖號']}／{p['序列']}／{p['期間']}"
            parts = str(p["來源"]).split("｜")
            if len(parts) != 2 or parts[0] != book.rel:
                bad.append(f"{tagp} 來源欄不是「{book.rel}｜式子」：{p['來源']!r}")
                continue
            try:
                want = evaluate(parts[1], book)
            except (ValueError, SystemExit) as ex:
                bad.append(f"{tagp} 來源式子無法重算：{ex}")
                continue
            if not same(want, p["值"]):
                bad.append(f"{tagp} 值 {p['值']} ≠ 由來源重算的 {want}")
    C, P = build(book)
    got_c = {c["圖號"]: c for c in t["charts"]}
    if [c["圖號"] for c in C] != [c["圖號"] for c in t["charts"]]:
        bad.append("圖號或順序與重產結果不同")
    for c in C:
        g = got_c.get(c["圖號"], {})
        for k in CHART_COLS:
            if str(g.get(k) or "") != str(c.get(k) or ""):
                bad.append(f"{c['圖號']} 圖卡欄「{k}」與重產結果不同")
    got_p = [p for c in t["charts"] for p in c["points"]]
    if len(got_p) != len(P):
        bad.append(f"點數 {len(got_p)} ≠ 重產的 {len(P)}")
    else:
        key = lambda p: (p["圖號"], p["序列"], str(p["期間"]))  # noqa: E731
        want_p = {key(p): p for p in P}
        for p in got_p:
            w = want_p.get(key(p))
            if w is None:
                bad.append(f"{key(p)} 不在重產結果內")
                continue
            for k in POINT_COLS:
                a, b = p.get(k), w.get(k)
                if is_num(a) and is_num(b):
                    if not same(a, b):
                        bad.append(f"{key(p)} 欄「{k}」{a} ≠ 重產的 {b}")
                elif str(a or "") != str(b or ""):
                    bad.append(f"{key(p)} 欄「{k}」與重產結果不同")
    for b in bad:
        print("ERROR", b)
    print(f"build_trend --verify：{os.path.basename(path)}｜對回 {n} 點｜基準 {book.name}｜ERROR {len(bad)}")
    return 1 if bad else 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--verify", action="store_true")
    ap.add_argument("--date", default=dt.date.today().strftime("%Y%m%d"))
    ap.add_argument("--seq", type=int, default=1)
    a = ap.parse_args()
    cur = os.path.join(HERE, "CURRENT")
    if a.verify:
        if not os.path.exists(cur):
            stop("trend/CURRENT 不存在，先產生趨勢活頁簿")
        sys.exit(verify(os.path.join(HERE, open(cur, encoding="utf-8").read().split()[0])))
    book = Book(base_path())
    C, P = build(book)
    name = out_name(book, a.date, a.seq)
    for old in glob.glob(os.path.join(HERE, "*_Adoptonomics_Trend_*.xlsx")):
        if os.path.basename(old) != name:
            os.remove(old)  # trend/ 只留現行一份；歷史靠 git
    write_trend_xlsx(os.path.join(HERE, name), "Adoptonomics", book.name, C, P, NOTES)
    with open(cur, "w", encoding="utf-8") as f:
        f.write(name + "\n")
    print(f"已產生 {os.path.relpath(os.path.join(HERE, name), ROOT)}：{len(C)} 張圖、{len(P)} 點")
    for c in C:
        print(f"  {c['圖號']}（{c['原理類別']}｜{c['屬性']}）{c['標題']}｜讀數 {c['讀數']}｜摘要 {len(c['摘要'])} 字")


if __name__ == "__main__":
    main()
