#!/usr/bin/env python3
"""Adoptonomics 網頁開頭區塊（導讀、五張圖 A1–A5、五張表 表1–表5）的趨勢活頁簿產生與核對。

規格：docs/plan/nomics趨勢圖規格.md v2.0（五張圖＋五張表；畫法沿用 v1.1：一張圖一列、摘要三行＋詳細說明折疊、流量畫柱、存量與比率畫線）；
同時適用 docs/plan/高不確定性預估工作原則.md（實績、公司自揭與本庫基準分開畫；證據到哪，實線畫到哪）。
共用程式在 tools/trend_charts/（只呼叫，不複製改寫）。

用法（repo 根目錄）：
    python3 software_ai/adoptonomics/trend/build_trend.py              # 產生趨勢活頁簿並寫 trend/CURRENT
    python3 software_ai/adoptonomics/trend/build_trend.py --verify     # 現行趨勢活頁簿逐點對回基準活頁簿（不同即結束碼 1）
    選項：--date YYYYMMDD（檔名日期，預設今天）、--seq N（-t 序號，預設 1）
    v2.0 的表：表上每個數字格的來源式子登錄在 Trend_TableCells（工作表!儲存格、兩格相除、一格 × 100、Wattonomics 快照名稱 WATT:名稱），
    --verify 逐格重算比對，並重產比對表、表列與導讀。舊的趨勢活頁簿不刪除，CURRENT 只指向現行一份。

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
from trend_svg import CHART_COLS, POINT_COLS, TABLE_COLS, TROW_COLS, fmt, load_trend  # noqa: E402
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


# ── 五張表（規格 v2.0）─────────────────────────────────────────
# 表上每個數字格只來自基準活頁簿（或 Wattonomics 現行快照）的一格，或兩格相除、一格乘 100；式子登錄在 Trend_TableCells，
# --verify 依同一份式子重算、逐格比對。文字格（公司名、期間、下一個資料點）由本程式寫定，--verify 以重產比對。網頁不做計算。
CELL_COLS = ["表號", "列序", "欄", "值", "來源"]
TOK = r"(?:[A-Za-z_][A-Za-z0-9_]*![A-Z]{1,3}[0-9]+|WATT:[A-Za-z0-9_]+)"
TEXPR = re.compile(rf"^(?P<a>{TOK})(?: (?P<op>÷) (?P<b>{TOK})| × 100)?$")


def snapshot():
    f = open(os.path.join(ROOT, "wattonomics", "data", "CURRENT_SNAPSHOT"), encoding="utf-8").read().split()[0]
    return f"wattonomics/data/{f}", json.load(open(os.path.join(ROOT, "wattonomics", "data", f), encoding="utf-8"))


def teval(expr: str, book: Book, snap: dict) -> float:
    m = TEXPR.match(expr)
    if not m:
        raise ValueError(f"表格來源式子不是允許的形式：{expr!r}")

    def one(t):
        if t.startswith("WATT:"):
            v = snap["names"].get(t[5:])
            if not is_num(v):
                raise ValueError(f"Wattonomics 快照沒有數值 {t[5:]}")
            return float(v)
        return book.num(t)
    a = one(m["a"])
    if m["op"]:
        return a / one(m["b"])
    return a * 100 if expr.endswith(" × 100") else a


def tsrc(expr: str, book: Book, srel: str) -> str:
    return f"{srel if expr.startswith('WATT:') else book.rel}｜{expr}"


def d0(v):
    return f"{v:.0f}"


def d1(v):
    return f"{v:.1f}"


def d2(v):
    return f"{v:.2f}"


def build_tables(book: Book, C: list[dict], P: list[dict]):
    srel, snap = snapshot()
    tables, trows, tcells = [], [], []

    def N(expr):
        return {"v": teval(expr, book, snap), "expr": expr}

    def trow(tid, cells, tag, src, note="", hl=False):
        n = len([r for r in trows if r["表號"] == tid]) + 1
        d = {"表號": tid, "列序": n, "強調": "是" if hl else "", "來源": src, "備註": note}
        for i, c in enumerate(cells, 1):
            if isinstance(c, dict):
                d[f"欄{i}"] = c["v"]
                tcells.append({"表號": tid, "列序": n, "欄": i, "值": c["v"], "來源": tsrc(c["expr"], book, srel)})
            else:
                d[f"欄{i}"] = c
        tg = [t for t in tag.split("、") if t]
        order = ["Verified", "Interested-party", "Analogy", "Assumed", "Derived"]
        if any(t not in order for t in tg):
            stop(f"{tid} 第 {n} 列標記 {tg} 有不認得的值")
        if any(isinstance(c, dict) and (" ÷ " in c["expr"] or " × " in c["expr"]) for c in cells) and "Derived" not in tg:
            stop(f"{tid} 第 {n} 列有相除或換算的格，標記須含 Derived")
        d["標記"] = "、".join(t for t in order if t in tg)
        trows.append(d)
        return d

    def table(**kw):
        if len(kw["摘要"]) > SUMMARY_MAX:
            stop(f"{kw['表號']} 摘要 {len(kw['摘要'])} 字，上限 {SUMMARY_MAX}")
        ncol = len(kw["欄名"].split("｜"))
        if not 2 <= ncol <= 8:
            stop(f"{kw['表號']} 欄數 {ncol}")
        tables.append({c: kw.get(c, "") for c in TABLE_COLS})

    def one_row(sheet, col, key, r0=6, r1=None):
        rr = book.rows_where(sheet, col, key, r0, r1)
        if len(rr) != 1:
            stop(f"{sheet} 頁找不到唯一的「{key}」列（{len(rr)} 列）")
        return rr[0]

    b_end = min(r for r in range(6, 200) if book.v(f"Basket!A{r}") is None)
    in_s = one_row("In", "A", "R1_RPS_TS", 6, 60)

    def qym(per):  # 2026Q3 → 2026-09（季末月）
        if not re.fullmatch(r"\d{4}Q[1-4]", per):
            stop(f"期間不是 YYYYQn：{per}")
        return f"{per[:4]}-{int(per[5]) * 3:02d}"

    def brows(sid):
        rows = sorted(book.rows_where("Basket", "A", sid, 6, b_end), key=lambda r: mx(str(book.v(f"Basket!E{r}"))))
        if not rows:
            stop(f"Basket 頁找不到序列 {sid}")
        return rows

    def qual(r):
        """口徑備註裡的原文限定詞（下限、略低於、非下限），給備註用。"""
        u = str(book.v(f"Basket!U{r}") or "")
        m = re.search(r"(下限|略低於|非下限)[^;；]*", u)
        return m.group(0) if m else "限定詞見 Basket 頁"

    # ── 表1 各家 AI 營收：最新一次揭露、前一次、占比、速度 ──────────────
    T1 = [("B_CRM_AD2", "Salesforce", "Agentforce＋Data 360 年化經常性營收（含併入的 Informatica）"),
          ("B_CRM_AF2", "Salesforce", "Agentforce 年化經常性營收（擴大口徑）"),
          ("B_MSFT_AI", "Microsoft", "AI 業務年化營收（自建算力，供給端同源）"),
          ("B_ACN_REV2", "Accenture", "advanced AI 當季營收（不年化）"),
          ("B_NOW_AI", "ServiceNow", "AI 年度合約值"),
          ("B_WDAY_AI", "Workday", "AI 年化經常性營收"),
          ("B_ADBE_AIF", "Adobe", "AI-first 年化經常性營收"),
          ("B_SNOW_AI", "Snowflake", "AI 營收年化")]
    shares, t1 = {}, {}
    for sid, comp, label in T1:
        rows = brows(sid)
        r, p = rows[-1], (rows[-2] if len(rows) > 1 else None)
        if str(book.v(f"Basket!B{r}")) != comp or str(book.v(f"Basket!I{r}")) != "十億美元":
            stop(f"Basket 第 {r} 列公司或單位已變，請重看表1")
        sh = N(f"Basket!K{r}") if is_num(book.v(f"Basket!K{r}")) else "—"
        gm = N(f"Basket!M{r}") if is_num(book.v(f"Basket!M{r}")) else "—"
        cells = [comp, label, str(book.v(f"Basket!E{r}")), N(f"Basket!H{r}"),
                 N(f"Basket!H{p}") if p else "—", str(book.v(f"Basket!E{p}")) if p else "—", sh, gm]
        note = (f"序列 {sid}；最新一次：{qual(r)}；分母：{book.v(f'Basket!W{r}')}。"
                + (f"年化倍數＝（本次 ÷ 前一次）^（12 ÷ 間隔 {book.v(f'Basket!L{r}')} 個月），取基準活頁簿已算好的值。" if p else "同一口徑只有這一次揭露，沒有速度。"))
        trow("表1", cells, "Interested-party、Derived", f"{book.rel} Basket 頁 {sid}（第 {r} 列）；原始出處：{book.v(f'Basket!V{r}')}",
             note=note, hl=(sid == "B_CRM_AD2"))
        t1[sid] = (r, p)
        if isinstance(sh, dict) and sid not in ("B_MSFT_AI", "B_CRM_AD2"):  # 不含供給端同源、不含非純 AI 的合併口徑
            shares[sid] = sh["v"]
    ad2 = book.num(f"Basket!H{t1['B_CRM_AD2'][0]}")
    if not all(ad2 > book.num(f"Basket!H{t1[s][0]}") for s, _, _ in T1 if s not in ("B_CRM_AD2", "B_MSFT_AI")):
        stop("表1：Salesforce Agentforce＋Data 360 已不是 Microsoft 以外最大，請重寫摘要")
    if "210%" not in str(book.v(f"Basket!U{t1['B_CRM_AD2'][0]}")):
        stop("表1：Salesforce Agentforce＋Data 360 口徑備註已無「年增>210%」，請重寫圖說")
    lo1, hi1 = min(shares.values()), max(shares.values())
    table(表號="表1", 標題="各家公司揭露的 AI 營收有多大、長多快？", 原理類別="A", 屬性="最重要",
          摘要=(f"公司自揭的最新 AI 營收：Microsoft 以外最大是 Salesforce Agentforce＋Data 360 的 {fmt(ad2)} 十億美元；"
                f"其餘純 AI 口徑占同口徑營收 {d1(lo1)}–{d1(hi1)}%。定義各異、多為下限值，只能看各家自己的變化。"),
          欄名="公司｜指標｜最新季末｜最新值（十億美元）｜前一次（十億美元）｜前一次季末｜占同口徑營收 %｜相鄰兩次的年化倍數",
          資料至=max(str(book.v(f"Basket!E{r}")) for r, _ in t1.values()),
          圖說=("每一列是一家公司一個口徑的最新一次揭露（基準活頁簿 Basket 頁）；數字全部是公司自己說的，沒有第二來源，原文多是「超過」「接近」，所以多為下限或約值，限定詞見各列備註。"
                "占比＝AI 營收 ÷ 同一口徑的營收（訂閱營收 × 4、當季營收等，各列備註寫分母名稱），不是占公司總營收；各家分子分母定義不同，不能跨公司比高低。"
                "年化倍數只在同一口徑相鄰兩次揭露之間算；口徑改名或擴大（Salesforce Agentforce 2026-07 起、ServiceNow 2026-06 起）就沒有前一次。"
                "Salesforce Agentforce＋Data 360 含併入的 Informatica（約 1.1 十億美元）且與 Agentforce 重疊，不是純 AI；公司稱年增逾 210%，但與一年前口徑不同。"
                "Microsoft 自建算力，屬供給端同源，列出但不進籃子彙總。揭露在退場：Salesforce 2026-10 季、Microsoft Copilot 席位 2026-09 季未更新，Accenture 已宣布不再單獨揭露。"),
          內頁錨點="#basket")

    # ── 表2 回報倍數的敏感度：實現率 × 投入口徑 ─────────────────────
    book.header("Closure", 19, {"A": "輸入", "B": "值", "C": "單位", "E": "標記"})
    hr = one_row("Closure", "A", "實現率 ρ", 20, 60)
    book.header("Closure", hr, {"B": "÷ S1 應用層", "C": "÷ S2 全部", "D": "÷ S3 含間接"})
    rS = {k: one_row("Closure", "A", lab, 19, 30) for k, lab in
          (("s", "節省工時占比 s"), ("W", "美國薪資總額 W"), ("V", "節省工時的薪資價值 V = s × W"), ("S1", "直接 AI 支出：只算應用層 S1"),
           ("S2", "直接 AI 支出：全部企業 AI 部署 S2"), ("S3", "含間接投入 S3 = S2 × k"))}
    rho = [r for r in range(hr + 1, hr + 10) if is_num(book.v(f"Closure!A{r}"))]
    if len(rho) < 3:
        stop("Closure 頁實現率列少於 3")
    be = {k: one_row("Closure", "A", lab, hr, 60) for k, lab in (("S1", "S1 應用層"), ("S2", "S2 全部企業 AI 部署"), ("S3", "S3 含間接投入"))}
    rk = one_row("Closure", "A", "間接投入倍數 k 的打平門檻（實現率 100%）", hr, 60)
    S = {k: book.num(f"Closure!B{rS[k]}") for k in ("S1", "S2", "S3")}
    for r in rho:
        rv = book.num(f"Closure!A{r}")
        trow("表2", [f"實現率 {fmt(rv * 100)}%", N(f"Closure!B{r}"), N(f"Closure!C{r}"), N(f"Closure!D{r}")], "Verified、Interested-party、Assumed、Derived",
             f"{book.rel} Closure 頁 B 段（第 {r} 列）",
             note=f"回報倍數＝實現率 {fmt(rv)} × 節省工時的薪資價值 V ÷ 投入；V＝{fmt(book.num(f'Closure!B{rS['V']}'))} 十億美元／年。實現率是假設（Assumed），沒有公開量測。")
    trow("表2", ["打平所需的實現率（%）", N(f"Closure!B{be['S1']} × 100"), N(f"Closure!B{be['S2']} × 100"), N(f"Closure!B{be['S3']} × 100")],
         "Verified、Interested-party、Assumed、Derived", f"{book.rel} Closure 頁「成立條件」段（第 {be['S1']}–{be['S3']} 列）",
         note="打平實現率＝投入 ÷ V；乘 100 換成百分比（Derived）。大於 100% 表示單靠節省工時打不平。", hl=True)
    r_lo, r_hi = rho[0], rho[-1]
    be2 = book.num(f"Closure!B{be['S2']}") * 100
    if not (book.num(f"Closure!C{r_lo}") < 1 < book.num(f"Closure!C{r_hi}")):
        stop("表2：全部企業 AI 部署口徑的回報倍數已不跨過 1，請重寫摘要")
    table(表號="表2", 標題="AI 投入拿得回來嗎：回報倍數隨實現率怎麼變？", 原理類別="A", 屬性="最重要",
          摘要=(f"回報倍數＝節省工時的薪資價值 ÷ AI 投入。對全部企業 AI 部署支出，實現率 {fmt(book.num(f'Closure!A{r_lo}') * 100)}% 時 {d2(book.num(f'Closure!C{r_lo}'))} 倍、"
                f"{fmt(book.num(f'Closure!A{r_hi}') * 100)}% 時 {d2(book.num(f'Closure!C{r_hi}'))} 倍，打平需 {d0(be2)}%。實現率沒有量測，結論會翻。"),
          欄名=(f"實現率 → 回報倍數｜÷ 應用層支出 {fmt(S['S1'])}｜÷ 全部企業 AI 部署 {fmt(S['S2'])}｜÷ 含間接投入 {fmt(S['S3'])}"),
          資料至=qym(str(book.v(f"In!J{in_s}"))),
          圖說=("恆等式：回報倍數＝實現率 × 節省工時占比 × 美國薪資總額 ÷ AI 投入（欄名的數字是投入，十億美元／年）。實現率＝省下的工時真正變成產出或成本下降的比例，沒有公開量測，只能給敏感度；"
                "含間接投入＝全部企業 AI 部署 × 間接投入倍數 k（整合、驗證、人工複核），k 也是假設。"
                "節省工時占比來自美國就業者自陳（聖路易聯邦準備銀行即時人口調查），薪資總額是官方統計；AI 支出來自創投機構 Menlo Ventures（利害方），範圍是美國還是全球原文未寫。"
                "不含：營收增加、品質提升等工時以外的回報（使回報被低估）；免費與個人自費工具（使投入被低估）。所以本庫不給回報倍數的基準值，只給成立條件。"),
          內頁錨點="#closure")

    # ── 表3 需求速度對供給速度（錯配比）──────────────────────────
    book.header("Velocity", 16, {"A": "指標", "B": "端", "F": "年", "G": "月", "I": "年", "J": "月", "K": "年化倍數", "L": "同期供給年化倍數", "M": "錯配比"})
    T3 = ["Salesforce Agentforce ARR（籃子）", "Adobe AI-first ARR（籃子）", "Workday AI ARR（籃子）", "企業 AI 部署支出（Menlo）", "Copilot 付費席位",
          "ChatGPT 消費者付費訂閱", "Meta Advantage+ 年化營收", "ChatGPT 週活躍用戶", "Gemini 應用程式月活躍用戶", "美國工作以外使用率",
          "美國 AI 輔助工時占比", "美國 AI 節省工時占比", "Google 全產品每月 token（未校準）"]
    TAG3 = {"美國工作以外使用率": "Verified、Derived", "美國 AI 輔助工時占比": "Verified、Derived", "美國 AI 節省工時占比": "Verified、Derived"}
    v3 = []
    for lab in T3:
        r = one_row("Velocity", "A", lab, 17, 40)
        per = f"{book.v(f'Velocity!I{r}')}-{int(book.v(f'Velocity!J{r}')):02d} → {book.v(f'Velocity!F{r}')}-{int(book.v(f'Velocity!G{r}')):02d}"
        v3.append((book.num(f"Velocity!M{r}"), lab, r, per))
    v3.sort(key=lambda x: -x[0])
    for m, lab, r, per in v3:
        end = str(book.v(f"Velocity!B{r}"))
        kind = f"{end}端" if end in ("企業", "消費") else "未分端"
        trow("表3", [lab, kind, per, N(f"Velocity!K{r}"), N(f"Velocity!L{r}"), N(f"Velocity!M{r}")], TAG3.get(lab, "Interested-party、Derived"),
             f"{book.rel} Velocity 頁 B 段（第 {r} 列）",
             note=(f"計量：{book.v(f'Velocity!C{r}')}；本期 {fmt(book.num(f'Velocity!E{r}'))}、前期 {fmt(book.num(f'Velocity!H{r}'))}。"
                   "年化倍數＝（本期 ÷ 前期）^（12 ÷ 間隔月）；同期供給＝同一起訖月的全市場上線 IT GW 年化倍數（Wattonomics 基準）；需求 ÷ 供給＝前兩欄相除，取基準活頁簿已算好的值。"
                   + ("Microsoft 自建算力，屬供給端同源。" if "Copilot" in lab else "")))
    book.header("Velocity", 38, {"A": "端", "B": "計量", "C": "指標數", "E": "中位數", "G": "大於 1 的個數"})
    rem = [r for r in book.rows_where("Velocity", "A", "企業", 39, 43) if str(book.v(f"Velocity!B{r}")).startswith("金額")]
    if len(rem) != 1:
        stop("Velocity 頁 C 段找不到「企業 × 金額」格")
    rem = rem[0]
    rnm = one_row("Velocity", "A", "非金額計量：錯配比中位數", 47, 60)
    rnn = one_row("Velocity", "A", "非金額計量（兩端合計）：有錯配比的指標個數", 47, 60)
    rn1 = one_row("Velocity", "A", "其中錯配比大於 1 的個數", 47, 60)
    nE, gE = book.num(f"Velocity!C{rem}"), book.num(f"Velocity!G{rem}")
    nN, gN = book.num(f"Velocity!B{rnn}"), book.num(f"Velocity!B{rn1}")
    trow("表3", [f"小計：企業端金額、席位（{fmt(nE)} 項）中位數", "企業端", "—", "—", "—", N(f"Velocity!E{rem}")], "Interested-party、Derived",
         f"{book.rel} Velocity 頁 C 段（第 {rem} 列）", note=f"{fmt(nE)} 項中大於 1 的有 {fmt(gE)} 項。", hl=True)
    trow("表3", [f"小計：人數、家數、工時（兩端 {fmt(nN)} 項）中位數", "兩端", "—", "—", "—", N(f"Velocity!B{rnm}")], "Verified、Interested-party、Derived",
         f"{book.rel} Velocity 頁 D 段（第 {rnm} 列）", note=f"{fmt(nN)} 項中大於 1 的有 {fmt(gN)} 項；含本表未列的 Ramp 企業付費率（第三方、授權不明，只計入中位數）。", hl=True)
    if not (gE == nE and gN == 0):
        stop("表3：企業金額格已非全部大於 1，或非金額已有大於 1 的，請重寫摘要")
    table(表號="表3", 標題="哪些需求長得比算力供給快？", 原理類別="A", 屬性="最需追蹤",
          摘要=(f"需求 ÷ 供給大於 1＝比同期全市場上線算力長得快。企業端付費金額與席位 {fmt(nE)} 項全部大於 1（中位數 {d1(book.num(f'Velocity!E{rem}'))}），"
                f"人數與工時 {fmt(nN)} 項全部小於 1（中位數 {d2(book.num(f'Velocity!B{rnm}'))}）。快的都是公司自揭、基期小的金額。"),
          欄名="指標｜端｜期間（前期 → 本期）｜年化倍數｜同期供給年化倍數｜需求 ÷ 供給",
          資料至=max(f"{book.v(f'Velocity!F{r}')}-{int(book.v(f'Velocity!G{r}')):02d}" for _, _, r, _ in v3),
          圖說=("為什麼要比：下游付費對算力持有成本的覆蓋率要不惡化，付費金額至少要長得和上線 GW 一樣快（這不是回本條件，還要看起點的覆蓋率，權威在 AI供應鏈）。"
                "各列期間不同，所以都換成年化倍數，再除以同一段期間的供給年化倍數（全市場上線 IT GW，Wattonomics 模型基準，不是實績）。"
                "比率型指標（使用率、占比）接近上限時倍數自然下降，不能讀成需求減速；Google token 未分層級、含免費與嵌入式使用，只看量級。"
                "Salesforce、Adobe 兩列期間跨 2025 年；若 2025 年才納入統計的既有存量當年沒有成長，同期供給倍數會更低、需求 ÷ 供給更高（見表4）。"
                "未列：Ramp 企業付費率（第三方，授權不明）、起點早於 2024 年底的兩列與不計錯配比的列。"),
          內頁錨點="#velocity")

    # ── 表4 承重輸入與區間 ────────────────────────────────────
    book.header("Velocity", 5, {"A": "年", "B": "年底上線 GW", "H": "同一涵蓋範圍倍數", "J": "敏感度：新納入存量當年不成長的倍數"})
    yrow = {int(book.v(f"Velocity!A{r}")): r for r in range(6, 11) if is_num(book.v(f"Velocity!A{r}"))}
    s_now, s_prev = book.num(f"In!G{in_s}"), book.num(f"In!K{in_s}")
    kthr = book.num(f"Closure!B{rk}")
    trow("表4", ["節省工時占比 s（美國）", N(f"In!G{in_s}"), "% 占總工時", "—", "—",
                 f"{book.v(f'In!J{in_s}')}；前一季 {fmt(s_prev)}%。受訪者自陳，抽樣誤差未取得"], "Verified",
         f"{book.rel} In 頁 R1_RPS_TS（第 {in_s} 列）；原始出處：{book.v(f'In!U{in_s}')}")
    trow("表4", ["美國薪資總額 W", N(f"Closure!B{rS['W']}"), "十億美元／年", "—", "—", "官方統計；以平均薪資評價節省的工時"], "Verified",
         f"{book.rel} Closure 頁第 {rS['W']} 列")
    trow("表4", ["節省工時的薪資價值 V＝s × W", N(f"Closure!B{rS['V']}"), "十億美元／年", "—", "—", "只含工時的毛額；不含營收增加等其他回報"], "Verified、Derived",
         f"{book.rel} Closure 頁第 {rS['V']} 列")
    trow("表4", ["AI 投入：應用層 S1", N(f"Closure!B{rS['S1']}"), "十億美元／年", "—", "—", "創投機構估計（利害方）；美國或全球原文未寫"], "Interested-party",
         f"{book.rel} Closure 頁第 {rS['S1']} 列")
    trow("表4", ["AI 投入：全部企業 AI 部署 S2", N(f"Closure!B{rS['S2']}"), "十億美元／年", "—", "—", "同上；含模型與基礎設施；每年重編"], "Interested-party",
         f"{book.rel} Closure 頁第 {rS['S2']} 列")
    trow("表4", ["間接投入倍數 k＝S3 ÷ S2", N(f"Closure!B{rS['S3']} ÷ Closure!B{rS['S2']}"), "倍", "—", "—",
                 f"假設，無實證依據；k 超過 {fmt(kthr)} 時實現率 100% 也打不平"], "Assumed、Derived",
         f"{book.rel} Closure 頁第 {rS['S3']}、{rS['S2']} 列（相除）", note=f"k＝S3 {fmt(S['S3'])} ÷ S2 {fmt(S['S2'])}；打平門檻取 Closure 頁第 {rk} 列。", hl=True)
    trow("表4", ["實現率 ρ", "—", "%", N(f"Closure!A{r_lo} × 100"), N(f"Closure!A{r_hi} × 100"), "沒有公開量測；本庫不給基準值，只給敏感度（表2）"],
         "Assumed、Derived", f"{book.rel} Closure 頁第 {r_lo}、{r_hi} 列", note="低、高＝敏感度表的最低與最高實現率，乘 100 換成百分比。", hl=True)
    site = teval("WATT:WIF_MktGW_YE_A_D0_SiteOnly_2026 ÷ WATT:WIF_MktGW_YE_A_D0_SiteOnly_2025", book, snap)
    if not site < book.num(f"Velocity!H{yrow[2026]}"):
        stop("表4：只計站點的 2026 年倍數已不低於基準，請重看低值的說明")
    trow("表4", ["2026 年供給倍數（全市場上線 IT GW）", N(f"Velocity!H{yrow[2026]}"), "倍／年", N("WATT:WIF_MktGW_YE_A_D0_SiteOnly_2026 ÷ WATT:WIF_MktGW_YE_A_D0_SiteOnly_2025"), "—",
                 f"Wattonomics 模型基準（證據比例 {fmt(snap['names']['WIF_Evidence_2026'])}）；低值＝只計站點證據"], "Assumed、Derived",
         f"{book.rel} Velocity 頁第 {yrow[2026]} 列；{srel}（WIF_MktGW_YE_A_D0_SiteOnly_2026 ÷ _2025）",
         note="供給端權威在 AI供應鏈；本檔只讀快照，不另估。上游沒有輸出層的高值。")
    trow("表4", ["2025 年供給倍數（同一涵蓋範圍）", N(f"Velocity!H{yrow[2025]}"), "倍／年", N(f"Velocity!J{yrow[2025]}"), "—",
                 "低值＝2025 年才納入統計的既有存量當年不成長；取低值時 2025 年各季的需求 ÷ 供給變大"], "Assumed、Derived",
         f"{book.rel} Velocity 頁 A 段第 {yrow[2025]} 列", note="（前一年底＋當年新增毛額）÷ 前一年底；取基準活頁簿已算好的值。")
    table(表號="表4", 標題="哪些輸入最撐結論、區間多寬？", 原理類別="P", 屬性="最需追蹤",
          摘要=(f"實現率與間接投入倍數沒有任何量測（假設）；AI 投入金額出自利害方；供給倍數是模型值，2025 年若新納入的存量不成長，"
                f"由 {d2(book.num(f'Velocity!H{yrow[2025]}'))} 降到 {d2(book.num(f'Velocity!J{yrow[2025]}'))} 倍。"),
          欄名="輸入｜本庫值｜單位｜低｜高｜為什麼不確定",
          資料至=qym(str(book.v(f"In!J{in_s}"))),
          圖說=("回報倍數（表2）與錯配比（表3、圖 A3）都靠這幾個輸入。標 Assumed 的列（間接投入倍數、實現率、供給倍數）不能當點值用；"
                "供給倍數整列是 Wattonomics 的模型基準（標 Assumed 是因為尚未發生、含延遲假設），2026 年的低值是只計已有站點證據的讀法，不是正式區間。"
                "空白（—）＝基準活頁簿沒有該輸入的低／高值，本檔不自行補。節省工時占比的抽樣誤差未取得，單季升降不能直接當成趨勢改變。"),
          內頁錨點="#closure")

    # ── 表5 追蹤清單 ─────────────────────────────────────────
    def nxt_q(per):  # 2026Q3 → 2026Q4
        y, q = int(per[:4]), int(per[5])
        return f"{y + (q == 4)}Q{1 if q == 4 else q + 1}"

    def add_m(ym, k=3):
        y, m = int(ym[:4]), int(ym[5:])
        m += k
        return f"{y + (m - 1) // 12}-{(m - 1) % 12 + 1:02d}"

    in_h = one_row("In", "A", "E3_RPS_HRS", 6, 60)
    in_eu = one_row("In", "A", "E1_EU", 6, 60)
    g = {k: str(book.v(f"Gaps!{k}")) for k in ("B5", "E5", "C18", "C20", "C22")}
    h_prev = book.num(f"In!K{in_h}")
    if fmt(h_prev) not in g["C22"] or "Salesforce FY27Q3" not in g["B5"] or "Adobe FY26Q4" not in g["E5"] or "2026-12" not in g["C18"]:
        stop("表5：Gaps 頁的重判條件或待補說明已變，請重寫表5")
    asof5 = []

    def track(label, latest, per, prev, pper, nextp, watch, tag, src, note=""):
        trow("表5", [label, latest, per, prev, pper, nextp, watch], tag, src, note)
        asof5.append(per)

    ph, ps = str(book.v(f"In!J{in_h}")), str(book.v(f"In!J{in_s}"))
    track("美國 AI 輔助工時占比（%）", N(f"In!G{in_h}"), ph, N(f"In!K{in_h}"), str(book.v(f"In!L{in_h}")), f"{nxt_q(ph)}（季頻）",
          f"{nxt_q(ph)} 仍低於 {fmt(h_prev)} 即觸發重判條件 5", "Verified", f"{book.rel} In 頁 E3_RPS_HRS（第 {in_h} 列）；Gaps 頁重判條件 5")
    track("美國 AI 節省工時占比（%）", N(f"In!G{in_s}"), ps, N(f"In!K{in_s}"), str(book.v(f"In!L{in_s}")), f"{nxt_q(ps)}（季頻）",
          "回報倍數的輸入 s；打平實現率跟著變", "Verified", f"{book.rel} In 頁 R1_RPS_TS（第 {in_s} 列）")
    r, p = t1["B_CRM_AD2"]
    track("Salesforce Agentforce＋Data 360 年化經常性營收（十億美元）", N(f"Basket!H{r}"), str(book.v(f"Basket!E{r}")), N(f"Basket!H{p}"), str(book.v(f"Basket!E{p}")),
          f"季末 {add_m(str(book.v(f'Basket!E{r}')), 6)} 的財報（{add_m(str(book.v(f'Basket!E{r}')))} 季已公布、未揭露此數）",
          "是否恢復揭露 AI 年化經常性營收；按人頭收費的部分有沒有被侵蝕", "Interested-party", f"{book.rel} Basket 頁第 {r}、{p} 列；Gaps 頁缺口 1")
    for sid, label in (("B_WDAY_AI", "Workday AI 年化經常性營收（十億美元）"), ("B_ADBE_AIF", "Adobe AI-first 年化經常性營收（十億美元）")):
        r, p = t1[sid]
        e_ = str(book.v(f"Basket!E{r}"))
        nx = f"季末 {add_m(e_)} 的財報" + ("（12 月中公布，建置時未滾入）" if sid == "B_ADBE_AIF" else "")
        track(label, N(f"Basket!H{r}"), e_, N(f"Basket!H{p}"), str(book.v(f"Basket!E{p}")), nx,
              "需求 ÷ 供給是否仍大於 1（表3）", "Interested-party", f"{book.rel} Basket 頁第 {r}、{p} 列")
    hdr = next(r for r in range(1, 200) if str(book.v(f"Subst!D{r}") or "").strip() == "淨留存率 %")
    n_end = min(r for r in range(hdr + 1, 400) if book.v(f"Subst!A{r}") is None)
    for comp, prev_pick in (("Snowflake", -2), ("HubSpot", -2)):
        rows = sorted(book.rows_where("Subst", "A", comp, hdr + 1, n_end - 1), key=lambda r: (mx(str(book.v(f"Subst!C{r}"))), r))
        r, p = rows[-1], rows[prev_pick]
        e_ = str(book.v(f"Subst!C{r}"))
        track(f"{comp} 淨留存率（%）", N(f"Subst!D{r}"), e_, N(f"Subst!D{p}"), str(book.v(f"Subst!C{p}")), f"季末 {add_m(e_)} 的財報",
              "低於 100＝既有客戶淨縮減（按人頭收費被侵蝕的訊號之一）", "Interested-party",
              f"{book.rel} Subst 頁 B 段第 {r}、{p} 列；原始出處：{book.v(f'Subst!G{r}')}",
              note=f"期間：{book.v(f'Subst!B{r}')}；前值期間：{book.v(f'Subst!B{p}')}；口徑：{book.v(f'Subst!E{r}')}")
    for comp in ("Accenture", "Cognizant"):
        it_end = min(r for r in range(6, 200) if book.v(f"Subst!A{r}") is None)
        rows = sorted(book.rows_where("Subst", "A", comp, 6, it_end - 1), key=lambda r: mx(str(book.v(f"Subst!C{r}"))))
        r, p = rows[-1], rows[-2]
        fy = str(book.v(f"Subst!B{r}"))
        pair = (str(book.v(f"Subst!G{r}")), str(book.v(f"Subst!E{r}")))
        if pair not in (("千美元", "人"), ("百萬美元", "千人")):
            stop(f"表5：{comp} 營收與員工單位 {pair} 已變，請重看每人營收的單位")
        unit = "千美元／人"
        track(f"{comp} 每人營收（{unit}）", N(f"Subst!H{r}"), fy, N(f"Subst!H{p}"), str(book.v(f"Subst!B{p}")),
              f"FY{int(fy[2:]) + 1}（年度結束 {add_m(str(book.v(f'Subst!C{r}')), 12)}）",
              "營收長、人數不長＝少招人；人數下降＝裁人", "Verified、Interested-party、Derived",
              f"{book.rel} Subst 頁 A 段第 {r}、{p} 列", note="每人營收＝營收 ÷ 期末員工數（基準活頁簿已算好）；營收取自年報，員工數為公司自揭。")
    rows = brows("B_MSFT_SEAT")
    r, p = rows[-1], rows[-2]
    e_ = str(book.v(f"Basket!E{r}"))
    track("Microsoft 365 Copilot 付費席位（百萬席）", N(f"Basket!H{r}"), e_, N(f"Basket!H{p}"), str(book.v(f"Basket!E{p}")),
          f"季末 {add_m(e_, 6)} 的財報（{add_m(e_)} 季未更新）", "再不更新即觸發重判條件 3（席位附加率作廢）", "Interested-party",
          f"{book.rel} Basket 頁第 {r}、{p} 列；Gaps 頁重判條件 3", note="Microsoft 自建算力，屬供給端同源；原文為「超過」，下限值。")
    track("歐盟企業 AI 使用率（%）", N(f"In!G{in_eu}"), str(book.v(f"In!J{in_eu}")), N(f"In!K{in_eu}"), str(book.v(f"In!L{in_eu}")),
          f"{int(str(book.v(f'In!J{in_eu}'))) + 1} 年值（預定 2026-12）", "年增低於 3 個百分點即觸發重判條件 1", "Verified",
          f"{book.rel} In 頁 E1_EU（第 {in_eu} 列）；Gaps 頁重判條件 1；原始出處：{book.v(f'In!U{in_eu}')}")
    asof_t5 = max(qym(x) if re.fullmatch(r"\d{4}Q[1-4]", x) else x for x in asof5 if re.fullmatch(r"\d{4}(Q[1-4]|-\d{2})", x))
    table(表號="表5", 標題="下一批資料要看哪些數？", 原理類別="I", 屬性="最需追蹤",
          摘要=(f"美國 AI 輔助工時占比 {ph} 降到 {fmt(book.num(f'In!G{in_h}'))}%，{nxt_q(ph)} 若仍低於 {fmt(h_prev)} 就要重判；"
                "公司 AI 營收揭露在減少；淨留存率與每人營收看按人頭收費是否被侵蝕、是少招人還是裁人。"),
          欄名="指標｜最新值｜期間｜前值｜前值期間｜下一個資料點｜要看什麼",
          資料至=asof_t5,
          圖說=("最新值與前值全部取自基準活頁簿（In、Basket、Subst 頁）；「下一個資料點」是依各指標的頻率與最近一期推得的下一期，"
                "財報公布日以公司公告為準。重判條件見基準活頁簿 Gaps 頁：條件觸發時本庫的判讀要改寫。"
                "本表不含基準活頁簿沒有的數字（例如軟體類股指數、以 AI 為理由的裁員統計）：本庫尚未登錄，不據以下結論。"),
          內頁錨點="#gaps")

    # ── 導讀（README「導讀」列；≤150 字，先講結論；數字取自上面的表）──
    mm = sorted(book.num(f"Velocity!M{one_row('Velocity', 'A', lab, 17, 40)}") for lab in T3[:3])
    intro = (f"企業軟體公司自揭的 AI 營收從小基期起長得比算力供給快（需求 ÷ 供給 {d1(mm[0])}–{d1(mm[-1])}），但純 AI 口徑只占同口徑營收 {d1(lo1)}–{d1(hi1)}%；"
             f"美國人用 AI 的工時占比 {ph} {fmt(book.num(f'In!G{in_h}'))}%、低於一年前，人數與工時都慢於供給。"
             f"AI 投入要打平，省下的工時須有 {d0(be2)}% 變成產出，此比例無量測。")
    a1 = next(c for c in C if c["圖號"] == "A1")
    if "沒有高於一年前" not in a1["摘要"]:
        stop("導讀「低於一年前」與 A1 摘要不一致")
    if len(intro) > 150:
        stop(f"導讀 {len(intro)} 字，上限 150")
    return tables, trows, tcells, intro


def add_cells_sheet(path: str, cells: list[dict]) -> None:
    """在趨勢活頁簿加 Trend_TableCells：表上每個數字格的來源式子（給 --verify 與稽核者讀；網頁不讀）。"""
    from openpyxl.styles import Font
    wb = openpyxl.load_workbook(path)
    ws = wb.create_sheet("Trend_TableCells")
    ws.append(CELL_COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for d in cells:
        ws.append([d[k] for k in CELL_COLS])
    for col, w in zip("ABCDE", (7, 6, 5, 14, 120)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


def verify_tables(path: str, book: Book, C: list[dict], P: list[dict], bad: list[str]) -> int:
    """(甲) 表上每個數字格：照 Trend_TableCells 的式子由基準活頁簿（或 Wattonomics 現行快照）重算，與 Trend_TableRows 比對；
    每個數字格都要有登錄。(乙) 表、列、數字格、導讀與重產結果逐欄比對。回傳對回的數字格數。"""
    from trend_svg import TABLE_OPT, TROW_OPT, _rows
    wb = openpyxl.load_workbook(path, data_only=True)
    if "Trend_Tables" not in wb.sheetnames or "Trend_TableCells" not in wb.sheetnames:
        bad.append("趨勢活頁簿沒有 Trend_Tables 或 Trend_TableCells（v2.0 須有五張表）")
        return 0
    tabs = _rows(wb["Trend_Tables"], TABLE_COLS, TABLE_OPT)
    trows = _rows(wb["Trend_TableRows"], TROW_COLS, TROW_OPT)
    cells = _rows(wb["Trend_TableCells"], CELL_COLS)
    srel, snap = snapshot()
    rowmap = {(r["表號"], int(r["列序"])): r for r in trows}
    seen = set()
    for c in cells:
        tag = f"{c['表號']}／第 {c['列序']} 列／欄{c['欄']}"
        seen.add((c["表號"], int(c["列序"]), int(c["欄"])))
        r = rowmap.get((c["表號"], int(c["列序"])))
        got = None if r is None else r.get(f"欄{int(c['欄'])}")
        if not same(got, c["值"]):
            bad.append(f"{tag}：Trend_TableRows 的值 {got!r} ≠ Trend_TableCells 的值 {c['值']!r}")
            continue
        parts = str(c["來源"]).split("｜")
        if len(parts) != 2 or parts[0] != (srel if parts[1].startswith("WATT:") else book.rel):
            bad.append(f"{tag}：來源欄不是「{book.rel}｜式子」或「{srel}｜式子」：{c['來源']!r}")
            continue
        try:
            want = teval(parts[1], book, snap)
        except (ValueError, SystemExit) as ex:
            bad.append(f"{tag}：來源式子無法重算：{ex}")
            continue
        if not same(want, c["值"]):
            bad.append(f"{tag}：表上值 {c['值']} ≠ 由來源重算的 {want}")
    for r in trows:
        for i in range(1, 9):
            if is_num(r.get(f"欄{i}")) and (r["表號"], int(r["列序"]), i) not in seen:
                bad.append(f"{r['表號']}／第 {r['列序']} 列／欄{i}：數字格 {r.get(f'欄{i}')} 沒有登錄來源")
    T, R, CL, intro = build_tables(book, C, P)

    def eq(a, b):
        return (is_num(a) and is_num(b) and same(a, b)) or str(a if a is not None else "") == str(b if b is not None else "")
    for nm, got, want, cols in (("表", tabs, T, TABLE_COLS), ("表列", trows, R, TROW_COLS), ("數字格", cells, CL, CELL_COLS)):
        if len(got) != len(want):
            bad.append(f"{nm}數不同：趨勢活頁簿 {len(got)}、重產 {len(want)}")
        for a, b in zip(got, want):
            for k in cols:
                if not eq(a.get(k), b.get(k)):
                    bad.append(f"{nm} {b.get('表號')}／{b.get('列序', '')} 欄「{k}」與重產結果不同")
    load = load_trend(path)
    if str(load["meta"].get("導讀") or "") != intro:
        bad.append("導讀與重產結果不同")
    return len(cells)


def out_name(book: Book, date: str, seq: int) -> str:
    return f"{date}_Adoptonomics_Trend_{book.ver}-t{seq}.xlsx"


NOTES = ["基準活頁簿是 software_ai/adoptonomics/dist/ 內唯一的 Adoptonomics xlsx；本檔每一點的「來源」欄＝檔案路徑｜式子（工作表!儲存格，或兩個儲存格相除）。",
         "供給端（全市場上線 IT GW）權威在 AI供應鏈：值抄自基準活頁簿 Velocity 頁（讀 Wattonomics 快照），本檔不另估。",
         "重產：python3 software_ai/adoptonomics/trend/build_trend.py；核對：加 --verify。"]
NOTE_T = ("v2.0 五張表：Trend_Tables、Trend_TableRows；表上每個數字格另登錄於 Trend_TableCells（表號、列序、欄、值、來源＝檔案路徑｜式子；"
          "式子只有：工作表!儲存格、兩格相除、一格 × 100、Wattonomics 快照名稱 WATT:名稱），--verify 逐格對回。")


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
    nt = verify_tables(path, book, C, P, bad)
    for b in bad:
        print("ERROR", b)
    print(f"build_trend --verify：{os.path.basename(path)}｜對回 {n} 點、表上 {nt} 個數字格｜基準 {book.name}｜ERROR {len(bad)}")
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
    T, R, CL, intro = build_tables(book, C, P)
    name = out_name(book, a.date, a.seq)
    out = os.path.join(HERE, name)  # 舊的趨勢活頁簿留著（CURRENT 只指向現行一份）
    write_trend_xlsx(out, "Adoptonomics", book.name, C, P, NOTES + [NOTE_T], tables=T, table_rows=R, intro=intro)
    add_cells_sheet(out, CL)
    with open(cur, "w", encoding="utf-8") as f:
        f.write(name + "\n")
    print(f"已產生 {os.path.relpath(out, ROOT)}：{len(C)} 張圖、{len(P)} 點；{len(T)} 張表、{len(R)} 列、{len(CL)} 個數字格；導讀 {len(intro)} 字")
    for c in C:
        print(f"  {c['圖號']}（{c['原理類別']}｜{c['屬性']}）{c['標題']}｜讀數 {c['讀數']}｜摘要 {len(c['摘要'])} 字")
    for t in T:
        print(f"  {t['表號']}（{t['屬性']}）{t['標題']}｜{len([r for r in R if r['表號'] == t['表號']])} 列｜摘要 {len(t['摘要'])} 字")


if __name__ == "__main__":
    main()
