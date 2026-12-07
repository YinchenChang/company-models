#!/usr/bin/env python3
"""Robonomics 網頁開頭趨勢帶（R1–R5）的趨勢活頁簿產生與核對。

規格：docs/plan/nomics趨勢圖規格.md v1.1；同時適用 docs/plan/高不確定性預估工作原則.md
（實績與本庫基準分開畫；證據到哪，實線畫到哪）。共用程式在 tools/trend_charts/，本檔只呼叫、不複製。

用法（repo 根目錄）：
    python3 physical_ai/robonomics/trend/build_trend.py            # 產生趨勢活頁簿並寫 CURRENT
    python3 physical_ai/robonomics/trend/build_trend.py --verify   # 把現行趨勢活頁簿逐點對回來源（不同即結束碼 1）

Robonomics 是只讀的對帳層，本身不持有假設；所以「本庫基準」直接抄各線模型的現行成品（下方 MODELS），
其中 Robonomics 活頁簿也有的數字（FSD 營收兩條路徑）另與 Robonomics 現行活頁簿比對，不同即停。
本程式不改任何模型活頁簿、不新增具名範圍、不升任何版號。

圖上每一點的「來源」欄是一個可以重算的式子，只允許三種東西與四則運算：
  [模型檔相對路徑｜工作表!儲存格]     抄一個模型活頁簿的儲存值
  {trend/data 內的檔名｜鍵｜欄位}       抄 trend/data/ 或 seed_actuals.csv 的一格
  數字、＋ × ÷ （ ）
--verify 兩層：(甲) 只看趨勢活頁簿的「來源」欄，重新打開來源檔重算，與「值」比對；
              (乙) 由來源重產全部圖卡與點，與趨勢活頁簿逐欄比對（含讀數、摘要、圖說文字）。
摘要與讀數裡的數字只取自 Trend 表某一點的顯示值（trend_svg.fmt）；走勢描述逐句對值斷言，不符即停。

範圍（專案負責人 2026-12-06）：Robotaxi 只看美國；中國 Robotaxi 暫不追蹤，不與美國並列比較。
"""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
sys.path.insert(0, os.path.join(ROOT, "tools", "trend_charts"))

import openpyxl  # noqa: E402
from trend_svg import CHART_COLS, POINT_COLS, POINT_OPT, _rows, fmt  # noqa: E402
from trend_xlsx import write_trend_xlsx  # noqa: E402

TREND_DATE = "20261207"
TREND_SEQ = "t2"
REL = "physical_ai/robonomics/trend"
# 來源模型（升版時改這裡；檔不存在即停）
M_RT = "physical_ai/lines/robotaxi/dist/20261206_Robotaxi單位經濟_v0.2.1.xlsx"
M_HUM = "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx"
M_CAR = "physical_ai/lines/smart_car/dist/20261202_智慧車單位經濟_v0.2.xlsx"
M_RB = "physical_ai/robonomics/dist/20261206_Robonomics_v0.2.3.xlsx"
MODELS = (M_RT, M_HUM, M_CAR, M_RB)

# ── 讀來源 ─────────────────────────────────────────────────
_wb, _csv = {}, {}


def cell(rel: str, ref: str):
    if rel not in _wb:
        p = os.path.join(ROOT, rel)
        if not os.path.exists(p):
            raise SystemExit(f"來源模型不存在：{rel}（模型升版後請改 build_trend.py 的 MODELS）")
        _wb[rel] = openpyxl.load_workbook(p, data_only=True)
    s, c = ref.split("!")
    return _wb[rel][s][c].value


def data(fn: str, key: str, field: str):
    """trend/data/<fn> 或 trend/<fn>：第一欄（或「序列鍵＋期間＋欄位」）為鍵。"""
    if fn not in _csv:
        p = os.path.join(HERE, "data", fn)
        if not os.path.exists(p):
            p = os.path.join(HERE, fn)
        _csv[fn] = list(csv.DictReader(open(p, encoding="utf-8")))
    rows = _csv[fn]
    if fn == "component_prices_annual.csv":  # 鍵＝序列鍵/期間/欄位，欄位固定取「值」
        hit = [r for r in rows if f"{r['序列鍵']}/{r['期間']}/{r['欄位']}" == key]
    else:
        k0 = list(rows[0].keys())[0]
        hit = [r for r in rows if r[k0] == key]
    if len(hit) != 1:
        raise SystemExit(f"{fn} 找不到唯一的鍵 {key!r}（找到 {len(hit)} 列）")
    return hit[0], float(hit[0][field])


TOK_M = re.compile(r"\[([^｜\]]+)｜([^!\]]+![A-Z]+\d+)\]")
TOK_D = re.compile(r"\{([^｜}]+)｜([^｜}]+)｜([^｜}]+)\}")


def evaluate(expr: str) -> float:
    """重算「來源」欄的式子。"""
    def m(mo):
        v = cell(mo.group(1), mo.group(2))
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            raise SystemExit(f"{mo.group(0)} 不是數字：{v!r}")
        return repr(float(v))
    py = TOK_M.sub(m, expr)
    py = TOK_D.sub(lambda mo: repr(data(mo.group(1), mo.group(2), mo.group(3))[1]), py)
    py = py.replace("＋", "+").replace("×", "*").replace("÷", "/").replace("（", "(").replace("）", ")")
    if not re.fullmatch(r"[0-9eE+\-*/(). ]+", py):
        raise SystemExit(f"來源式子無法解析：{expr!r}")
    return float(eval(py, {"__builtins__": {}}, {}))  # 只剩數字與四則運算


def find_row(rel: str, sheet: str, key: str, col: int = 1) -> int:
    cell(rel, f"{sheet}!A1")
    ws = _wb[rel][sheet]
    hit = [r for r in range(1, ws.max_row + 1) if ws.cell(r, col).value == key]
    if len(hit) != 1:
        raise SystemExit(f"{rel} {sheet} 找不到唯一的列 {key!r}")
    return hit[0]


def expect(rel: str, ref: str, text: str):
    v = cell(rel, ref)
    if not (isinstance(v, str) and v.startswith(text)) and v != text:
        raise SystemExit(f"{rel} {ref} 應為 {text!r}，現為 {v!r}：模型版面變了，請重看 build_trend.py")


def mx(per: str) -> float:  # 月資料放月底：2025-03 與 2025Q1 同在 2025.25
    y, m_ = per.split("-")
    return round(int(y) + int(m_) / 12, 4)


# ── 五張圖 ─────────────────────────────────────────────────

def build():
    P, C = [], []

    def add(cid, series, period, x, expr, unit, kind, tag, note="", axis="", draw="", label=False):
        P.append(dict(圖號=cid, 序列=series, 期間=period, x=x, 值=evaluate(expr), 單位=unit, 性質=kind, 標記=tag,
                      軸=axis, 畫法=draw, 標籤="是" if label else "", 來源=expr, 備註=note))
        return P[-1]["值"]

    def val(cid, series, period, kind=None):
        hit = [p for p in P if (p["圖號"], p["序列"], p["期間"]) == (cid, series, period) and (kind is None or p["性質"] == kind)]
        if len(hit) != 1:
            raise KeyError((cid, series, period, kind))
        return hit[0]["值"]

    rt_ver, hum_ver, car_ver = (re.search(r"_(v[\d.]+)\.xlsx$", m_).group(1) for m_ in (M_RT, M_HUM, M_CAR))

    # ── R1 每英里價格對成本對自有車門檻（I，最重要）──
    u = "美元／英里"
    FARE = "tesla_austin_fare.csv"
    TRIP = 5  # 換算成每英里時用的行程長度（英里）；線模型「每英里價格」頁 B 表也以 5 英里為代表
    s_fare = f"Tesla 奧斯汀公告票價（Model Y，{TRIP} 英里行程）"
    # 每季取季底適用的票價（票價表是階梯狀，只在三個時點變動；逐月畫點會擠成一團，為了看得清楚改取季底，規格的月頻要求在此從寬）：
    # 2025Q2 固定 4.20；2025Q3 起 起跳 1＋每英里 1；2026Q1 起 起跳 3＋每英里 1.40；最後由媒體確認是 2026-10
    sched = [("2025-06", ["2025Q2"], "F1"), ("2025-07", ["2025Q3", "2025Q4"], "F3"), ("2026-03", ["2026Q1", "2026Q2", "2026Q3"], "F5")]
    for a, qs, k in sched:
        row, _ = data(FARE, k, "起跳" if k != "F1" else "固定票價")
        if row["生效月"] != a:
            raise SystemExit(f"{FARE} {k} 的生效月已不是 {a}")
        for per in qs:
            first = per == qs[0]
            if k == "F1":
                expr = f"{{{FARE}｜{k}｜固定票價}} ÷ {TRIP}"
                note = f"算式：固定每趟 {row['固定票價']} 美元 ÷ {TRIP} 英里。"
            else:
                expr = f"（{{{FARE}｜{k}｜起跳}} ＋ {{{FARE}｜{k}｜每英里}} × {TRIP}）÷ {TRIP}"
                note = f"算式：（起跳 {row['起跳']} ＋ 每英里 {row['每英里']} × {TRIP} 英里）÷ {TRIP} 英里。"
            note += (f"{row['生效日說明']}生效；{row['備註']}。出處 {row['出處網址']}（{row['報導媒體']} {row['報導日']}）" if first
                     else f"季底仍適用 {a} 起的票價（{k}），期間沒有找到調整的報導；最後一次由媒體確認是 2026-10。")
            add("R1", s_fare, per[2:], int(per[:4]) + int(per[5]) / 4, expr, u, "實績", "Derived",
                note + " 換算成每英里只為了與模型線同軸，所以標 Derived；票價本身是公司公告、經媒體報導（Interested-party）。",
                draw="線", label=first and k != "F1")
    R0 = {"Waymo": 25, "Tesla Cybercab": 33}
    for op, r0 in R0.items():
        s_p, s_c = f"{op} 價格（本庫假設）", f"{op} 單位營運成本（本庫推算）"
        if op == "Tesla Cybercab":
            s_c = f"{op} 單位營運成本（本庫推算；2026 年 {fmt(cell(M_RT, '每英里價格!E33'))} 未畫）"
        for i, y in enumerate((2026, 2028, 2030, 2032)):
            r = r0 + i
            expect(M_RT, f"每英里價格!A{r}", f"{op}｜{y}")
            x = y + 0.5
            nb = (f"線模型 {rt_ver}「每英里價格」頁 C 表的營運商價格路徑；模型只給 2026、2028、2030、2032 四個年份。"
                  "價格路徑是假設，不是預測。")
            add("R1", s_p, str(y), x, f"[{M_RT}｜每英里價格!C{r}]", u, "基準", "Assumed", nb, draw="線", label=y in (2026, 2032))
            add("R1", s_p, str(y), x, f"[{M_RT}｜每英里價格!B{r}]", u, "區間低", "Assumed", "價格低值（同表 B 欄）", draw="線")
            add("R1", s_p, str(y), x, f"[{M_RT}｜每英里價格!D{r}]", u, "區間高", "Assumed", "價格高值（同表 D 欄）"
                + ("；Waymo 2026 年高值 5.7 原取自誤記單位的觀察值，數值未改、依據是假設，見圖說" if (op, y) == ("Waymo", 2026) else ""), draw="線")
            if (op, y) == ("Tesla Cybercab", 2026):
                continue  # 模型值 10.26（車隊很小、稼動低時的攤提），比其他點高一個數量級，畫進去會把縱軸多撐一個十倍；不畫，圖說寫明
            add("R1", s_c, str(y), x, f"[{M_RT}｜每英里價格!E{r}]", u, "基準", "Derived",
                "同表 E 欄「單位營運成本 基準」：每付費英里，不含研發與平台費；由成本堆疊頁推得，輸入以假設為主，模型沒有成本的低／高值，未畫區間。",
                draw="線", label=(op, y) == ("Waymo", 2026))
    r_own = find_row(M_RT, "輸入", "P_OWN_AVG")
    own_ref = f"[{M_RT}｜輸入!E{r_own}]"
    s_own = f"自有新車每英里全成本（AAA 2025 年平均 {fmt(evaluate(own_ref))}）"
    add("R1", s_own, "25Q2", 2025.5, own_ref, u, "參照", "Verified",
        "線模型輸入頁 P_OWN_AVG：AAA Your Driving Costs 2025（2025-09 發布），每年 11,577 美元 ÷ 15,000 英里；含折舊、保險與融資的全成本。"
        "畫在圖的最左端只是為了拉出一條水平門檻線。")
    add("R1", s_own, "2032", 2032.5, own_ref, u, "參照", "Derived",
        "沿用 2025 年的值畫到 2032 年，只作門檻刻度，不是對未來自有車成本的預測。")
    fare0, fare_lo, fare_hi = val("R1", s_fare, "25Q2"), val("R1", s_fare, "25Q3"), val("R1", s_fare, "26Q3")
    own = val("R1", s_own, "25Q2")
    cyb26, cyb32 = val("R1", "Tesla Cybercab 價格（本庫假設）", "2026", "基準"), val("R1", "Tesla Cybercab 價格（本庫假設）", "2032", "基準")
    s_cc = next(p["序列"] for p in P if p["圖號"] == "R1" and p["序列"].startswith("Tesla Cybercab 單位營運成本"))
    cybc26, cybc32, cybc28 = cell(M_RT, "每英里價格!E33"), val("R1", s_cc, "2032"), val("R1", s_cc, "2028")
    f690 = data(FARE, "F2", "固定票價")[1] / TRIP
    way26, way32 = val("R1", "Waymo 價格（本庫假設）", "2026", "基準"), val("R1", "Waymo 價格（本庫假設）", "2032", "基準")
    wayc32 = val("R1", "Waymo 單位營運成本（本庫推算）", "2032")
    if not (fare0 < fare_lo < fare_hi and fare_hi > own and cyb32 > own and way32 > own and cybc26 > 10 and cybc28 > val("R1", "Tesla Cybercab 價格（本庫假設）", "2028", "基準") and cybc32 < cyb32 and wayc32 > own):
        raise SystemExit("R1 的大小關係已變（票價走勢、價格與門檻、成本與價格），請重寫摘要與圖說")
    sedan = cell(M_RT, f"輸入!E{find_row(M_RT, '輸入', 'P_OWN_SEDAN')}")
    C.append(dict(
        圖號="R1", 標題="Robotaxi 每英里收多少錢？離自己開車的成本還有多遠？", 原理類別="I", 屬性="最重要", 圖型="line-log", 單位=u, 右軸單位="",
        讀數=f"{fmt(fare_hi)} 美元／英里",
        讀數說明=f"Tesla 奧斯汀公告票價換算（{TRIP} 英里行程，2026-03 起）；2025 年下半年為 {fmt(fare_lo)}；自有車全成本 {fmt(own)}",
        摘要=(f"實線是 Tesla 奧斯汀 Model Y 的公告票價（{TRIP} 英里行程）：每英里由 {fmt(fare_lo)} 升到 {fmt(fare_hi)} 美元。"
              f"虛線是本庫假設的價格與推算的成本，不是預測；灰線是自有車全成本 {fmt(own)}。Waymo 沒有公告票價，只有模型線。縱軸是對數。"),
        資料至="2026-10",
        圖說=(f"只看美國（中國 Robotaxi 暫不追蹤，不與美國並列；專案負責人 2026-12-06）。縱軸是對數刻度：每一格是十倍。"
              f"(1) 實線＝Tesla 在奧斯汀的公告票價換算成 {TRIP} 英里行程的每英里價格，每季取季底適用的票價（票價只在三個時點變動，逐月畫會擠在一起，所以取季底）："
              f"2025-06 開辦時固定每趟 4.20 美元（{fmt(fare0)}／英里）；2025-07 中旬改固定 6.90 美元（{fmt(f690)}／英里），同月下旬改為起跳 1.00＋每英里 1.00（{fmt(fare_lo)}／英里）；"
              f"2026-03-07 起跳調為 3.25，2026-03-12 再改為起跳 3.00＋每英里 1.40（{fmt(fare_hi)}／英里）。行程越短每英里越貴（起跳費攤在較少的英里上）。"
              "有報導稱 2025 年 10 月曾調整，內容未取得；2026-03 之後沒有找到 Model Y 票價調整的報導，最後一次由媒體確認是 2026-10。"
              "2026-09 起 Cybercab 在奧斯汀開放，報導稱同路線約便宜 35%，沒有票價公式，未畫。票價是公告價，不含促銷（例如新城市首趟免費）。"
              f"(2) 虛線＝線模型（Robotaxi 單位經濟 {rt_ver}）的營運商路徑，只有 2026、2028、2030、2032 四個年份："
              f"Tesla Cybercab 價格 {fmt(cyb26)} → {fmt(cyb32)}、單位營運成本 {fmt(cybc26)}（2026）→ {fmt(cybc28)}（2028）→ {fmt(cybc32)}（2032）；其中 2026 年的 {fmt(cybc26)} 比其他點高一個數量級，為了不把縱軸多撐一個十倍，圖上沒有畫這一點；Waymo 價格 {fmt(way26)} → {fmt(way32)}、單位營運成本 "
              f"{fmt(val('R1', 'Waymo 單位營運成本（本庫推算）', '2026'))} → {fmt(wayc32)}。價格是假設（色帶＝低與高），成本由成本堆疊推得、輸入以假設為主、未畫區間；"
              "單位營運成本不含研發與平台費。價格線低於成本線的年份表示模型認為在補貼。實線是 Model Y 的實際票價，虛線的 Tesla 是 Cybercab，不是同一種車（線模型另有 Model Y 路徑，未畫）。模型的年度值畫在年中，所以 2026 年的模型點落在實績季度之間。"
              f"(3) 灰線＝AAA 2025 年自有新車每英里全成本 {fmt(own)} 美元（含折舊、保險、融資；小轎車為 {fmt(sedan)}），沿用到 2032 年只作刻度。"
              "已經有車的人多開一趟只比油錢與保養這類邊際成本，門檻比這條線更低；本專案另以約 1 美元作為工作門檻。"
              "(4) 沒有畫的第三方讀數：Obi 的叫車報價調查（舊金山灣區）顯示 Waymo 每趟平均 20.43 美元（2025-03 至 04）→ 19.69 美元（2025-11 至 2026-01）；"
              "同期 Obi 原文的單位價是每公里 Waymo 5.72、Tesla 1.99 美元（乘 1.609 約為每英里 9.2 與 3.2 美元；Obi 沒有說明這個平均的算法，報告顯示短程的每公里價較高，所以它不一定等於總車資 ÷ 總里程）。"
              f"Obi 是第三方、授權未載明，照規格不畫線；AAA 也是第三方數字，門檻線是專案負責人 2026-12-06 決定要畫的。線模型 v0.2 曾把這兩個數字誤記成每英里，{rt_ver} 已改回每公里（輸入頁 X_WAYMO_SF_KM、X_TSLA_SF_KM）；"
              "Waymo 2026 年價格高值 5.7 原取自誤記的值，數值未改、依據是假設（Obi 每趟車資 ÷ CPUC 每趟付費英里約 5.3，灣區車資對加州里程、口徑混合，只看量級），是否改值待決。Waymo 的價格是動態報價，沒有公告票價表，所以沒有實線。"),
        內頁錨點=""))

    # ── R2 德州 Robotaxi 車隊：登記與看得到在跑的（P，最需追蹤）──
    # 專案負責人 2026-12-07：趟數希望與 R1 同地（奧斯汀／德州），並加入 Waymo 與 Tesla 無人車的運行數與登記數。
    # 查證結果：德州不要求申報趟數，兩家也都不公布奧斯汀或德州的趟數，所以趟數畫不出來；能畫的是登記數（州政府名冊）與社群追蹤的運行數。
    u = "台"
    TX = "texas_fleet.csv"
    s_rt, s_rw = "Tesla：德州登記的無人車（州政府名冊）", "Waymo：德州登記的無人車（州政府名冊）"
    s_tk, s_ws = "Tesla：奧斯汀被辨識到的無人車（社群累計，抽樣）", "Waymo：奧斯汀車隊（公司說法）"

    def dx(d):  # 日期 → x（年＋當年第幾天 ÷ 365）
        import datetime as _dt
        t = _dt.date.fromisoformat(d)
        return round(t.year + (t.timetuple().tm_yday - 0.5) / 365, 4)

    def dlab(d):
        return f"{int(d[5:7])}/{int(d[8:10])}"

    for co, sname in (("Tesla", s_rt), ("Waymo", s_rw)):
        for d in ("2026-05-28", "2026-09-02", "2026-09-24", "2026-10-29", "2026-11-16", "2026-12-01"):
            k = f"REG/{d}/{co}"
            if (co, d) in (("Tesla", "2026-09-24"), ("Waymo", "2026-09-02")):
                continue  # 兩家在 9 月取得的日期不同（Tesla 9/2、Waymo 9/24），各畫各的，不內插
            row, _ = data(TX, k, "值")
            official = "txdmv.gov" in row["出處網址"]
            add("R2", sname, dlab(d), dx(d), f"{{{TX}｜{k}｜值}}", u, "實績", "Verified" if official or d == "2026-05-28" else "Interested-party",
                f"{row['文件']}；{row['備註']}。" + ("" if official else "經媒體轉述，未開當日原始報表。")
                + ("多家媒體（TechCrunch、Bloomberg 等）各自引名冊且數字一致，所以標 Verified。" if d == "2026-05-28" else "") + f"出處 {row['出處網址']}",
                draw="線", label=d in ("2026-05-28", "2026-12-01") or (co, d) in (("Waymo", "2026-09-24"), ("Tesla", "2026-09-02")))
    for d in ("2026-04-30", "2026-10-14", "2026-11-09"):
        k = f"TRK/{d}/Tesla"
        row, _ = data(TX, k, "值")
        add("R2", s_tk, dlab(d), dx(d), f"{{{TX}｜{k}｜值}}", u, "參照", "Interested-party",
            f"{row['文件']}；{row['備註']}。社群群眾回報的車牌統計：累計辨識到的車，不是當天在跑的車；是抽樣不是普查；只有奧斯汀，與德州全州的登記數不是同一個範圍。出處 {row['出處網址']}",
            draw="線", label=d in ("2026-04-30", "2026-11-09"))
    row, _ = data(TX, "SELF/2026-05-28/Waymo", "值")
    add("R2", s_ws, dlab("2026-05-28"), dx("2026-05-28"), f"{{{TX}｜SELF/2026-05-28/Waymo｜值}}", u, "自揭", "Interested-party",
        f"{row['文件']}；{row['備註']}。公司寫法是「約」300 台。出處 {row['出處網址']}", draw="線", label=True)
    g = lambda sname, d: val("R2", sname, dlab(d))
    t0, t1, w0, w1 = g(s_rt, "2026-05-28"), g(s_rt, "2026-12-01"), g(s_rw, "2026-05-28"), g(s_rw, "2026-12-01")
    k1, ws0 = g(s_tk, "2026-11-09"), g(s_ws, "2026-05-28")
    regs_t = [p["值"] for p in P if p["圖號"] == "R2" and p["序列"] == s_rt]
    regs_w = [p["值"] for p in P if p["圖號"] == "R2" and p["序列"] == s_rw]
    trk = [p["值"] for p in P if p["圖號"] == "R2" and p["序列"] == s_tk]
    if not (regs_t == sorted(regs_t) and regs_w == sorted(regs_w) and trk == sorted(trk) and t0 < w0 and t1 > w1 and k1 < g(s_rt, "2026-11-16")):
        raise SystemExit("R2 的大小關係已變，請重寫摘要與圖說")
    mq, mq_v = data(TX, "MILES/2026-09-30/Tesla", "值")
    ma, ma_v = data(TX, "MILES/2026-10-18/Tesla", "值")
    C.append(dict(
        圖號="R2", 標題="德州有多少台無人 Robotaxi？登記了多少、被看到過多少？", 原理類別="P", 屬性="最需追蹤", 圖型="line", 單位=u, 右軸單位="",
        讀數=f"{fmt(t1)}／{fmt(w1)} 台", 讀數說明=f"Tesla／Waymo 在德州登記的無人車（12/1）。登記是授權，不等於在跑；社群累計辨識到的 Tesla 奧斯汀無人車 {fmt(k1)} 台（11/9），也不等於在跑",
        摘要=(f"德州名冊上的無人車：Tesla 5 月底 {fmt(t0)} 台、12 月初 {fmt(t1)} 台，Waymo 由 {fmt(w0)} 到 {fmt(w1)} 台。名冊是授權，不等於在跑；"
              f"灰線是社群累計辨識到的 Tesla 奧斯汀無人車（11 月 {fmt(k1)} 台）。德州沒有趟數資料。"),
        資料至="2026-12",
        圖說=("這張圖與第一張價格圖同一個地方（奧斯汀所在的德州）。原本想畫奧斯汀或德州的載客趟數，查證後畫不出來：德州的無人車法規只要求登記車輛與安全資料，不要求申報趟數；"
              "Tesla 不公布付費趟數，車隊數只有不定期的說法、不成序列；Waymo 只公布全美每週付費趟數（超過 50 萬趟，2026-03 起的說法），趟數不分城市。兩家都有里程、沒有趟數。所以這裡畫的是車輛數，趟數仍只有下一張的加州申報。"
              "(1) 登記數＝德州監理機關（TxDMV）無人車授權名冊上的車輛數，2026-05-28 新法生效後才有。10/29、11/16、12/1 三點取自 TxDMV 網站的原始報表；"
              "5/28 與 9 月的點取自媒體依名冊所做的統計（當日報表已不在網站上；9 月 Tesla 取得的是 9/2、Waymo 是 9/24，Tesla 那一點是單一二手來源）。名冊只有公司名與車輛數，沒有城市、車型或是否上路；"
              "是全州的數字，Tesla 在奧斯汀之外還有達拉斯、休士頓等城市，Waymo 也有四個城市。登記是可以無人營運的上限，不等於實際在載客。兩個資料點之間的直線只是連線，不是實際路徑；同一出處另列 Tesla 8/31 為 276、9/18 為 448，未畫。"
              "(2) 灰線＝社群網站 Robotaxi Tracker 由乘客回報車牌統計的 Tesla 奧斯汀無人車（經媒體轉述）。4/30 那一點是累計辨識數；10/14 與 11/9 兩點的出處沒有寫明是累計還是近期活躍，"
              "這裡當成累計。累計辨識到不等於在跑：同一個追蹤站在 4/30 顯示德州三城 25 台裡近 7 日活躍約 17 台。它是抽樣、只含奧斯汀；10/14 另有報導引同站寫 354 台，讀數不一致；"
              "11/9 的出處是二手轉述。Tesla 自己的說法是 10/10「超過 300 台 Cybercab 在奧斯汀服務」。"
              f"(3) 空心點＝Waymo 在 5 月底表示德州登記的車裡約 {fmt(ws0)} 台在奧斯汀；這個數字只有一家報紙報導，未能開啟原文複核；之後沒有取得公司更新的說法，也沒有找到 Waymo 德州運行車數的獨立追蹤。"
              f"(4) 沒有畫的讀數：Tesla 自揭累計無人里程到 9 月底近 {fmt(mq_v)} 百萬英里（單季成長八倍，含德州與佛州），到 10/18 奧斯汀累計 {ma_v:.2f} 百萬英里；公司沒有給趟數。"
              "另有研究者估計 Waymo 奧斯汀每週約 6.1 萬趟（2026 年第二季），是估計不是申報，未畫。"),
        內頁錨點=""))

    # ── R3 Waymo 加州每月完成趟數（P，最需追蹤）──
    u = "萬趟／月"
    s_tr = "Waymo 加州完成趟數（CPUC 法定申報）"
    expect(M_RT, "CPUC資料!B1", "完成趟數")
    lab2 = {"2024-01", "2024-06", "2024-12", "2025-06", "2025-12", "2026-05", "2026-06"}
    for r in range(22, 1, -1):
        per = cell(M_RT, f"CPUC資料!A{r}")
        if not re.fullmatch(r"\d{4}-\d{2}", str(per)):
            raise SystemExit(f"CPUC資料!A{r} 不是月份：{per!r}")
        masked = cell(M_RT, f"CPUC資料!E{r}") == "+"
        add("R3", s_tr, per[2:], mx(per), f"[{M_RT}｜CPUC資料!B{r}] ÷ 10000", u, "實績", "Verified",
            f"線模型 {rt_ver} CPUC資料頁（該頁標記 [Verified]；出處為 CPUC 季報、經 Platform Aeronaut 整理）；÷ 10000 只是換單位。"
            + ("該季部分欄位遮蔽，數字是下限。" if masked else ""), draw="柱", label=per in lab2)
    CP = "cpuc_waymo_ca_monthly.csv"
    row9, _ = data(CP, "2026-09", "完成趟數")
    add("R3", s_tr, "26-09", mx("2026-09"), f"{{{CP}｜2026-09｜完成趟數}} ÷ 10000", u, "實績", "Interested-party",
        f"{row9['備註']}。出處 {row9['出處網址']}（{row9['報導媒體']} {row9['報導日']}）", draw="柱", label=True)
    t = {p["期間"]: p["值"] for p in P if p["圖號"] == "R3"}
    h1 = [t[k] for k in ("26-01", "26-02", "26-03", "26-04", "26-05", "26-06")]
    expect(M_RT, "CPUC資料!A28", "2026 Q2")
    q2 = cell(M_RT, "CPUC資料!B28") / 10000
    q3 = data(CP, "2026Q3", "完成趟數")[1] / 10000
    if not (t["26-09"] == max(t.values()) and max(h1) / min(h1) < 1.2 and t["24-12"] < t["25-12"] < t["26-09"] and q3 < q2
            and abs(q2 - (t["26-04"] + t["26-05"] + t["26-06"])) < 1e-6):
        raise SystemExit("R3 的走勢已變（2026-09 是單月最高、第三季合計低於第二季），請重寫摘要")
    C.append(dict(
        圖號="R3", 標題="Waymo 在加州一個月載多少趟？", 原理類別="P", 屬性="最需追蹤", 圖型="bar", 單位=u, 右軸單位="",
        讀數=f"{fmt(t['26-09'])} 萬趟", 讀數說明=f"2026-09 單月（媒體轉述，未核原始檔）；第三季合計約 {fmt(q3)} 萬，低於第二季的 {fmt(q2)} 萬",
        摘要=(f"柱是 Waymo 每月在加州完成的無人載客趟數。2026-09 的 {fmt(t['26-09'])} 萬是單月新高，但第三季合計約 {fmt(q3)} 萬，低於第二季的 {fmt(q2)} 萬；"
              "7、8 月單月未取得。只含加州一家。趟數可以靠補貼堆出來，要和第一張價格圖一起看。"),
        資料至="2026-09",
        圖說=(f"為什麼是加州而不是奧斯汀：就查得到的範圍，只有加州要求營運商按季申報、內含各月載客趟數，德州沒有（見上一張）；Tesla 在加州是有安全員的服務，不在這份無人載客申報裡，所以這張圖只有 Waymo。"
              "資料是 Waymo 依法向加州公用事業委員會（CPUC）申報的無人載客部署季報，只含加州（舊金山灣區與洛杉磯），不含其他州，也不含其他營運商。"
              f"2024 年只有 1 月、6 月、12 月三個月（線模型只收了這三個月），2026-07、2026-08 單月數字未取得，這些月份留空、不內插；報導只給第三季合計約 {fmt(q3)} 萬趟，比第二季的 {fmt(q2)} 萬趟少，"
              f"扣掉 9 月後 7、8 兩個月合計約 {fmt(q3 - t['26-09'])} 萬趟，單月平均低於第二季的每一個月。"
              "2026 年起部分欄位遮蔽，申報數字是下限。2025-06 明顯低於前後月，原因未查證。"
              "2026-09 的數字取自兩家媒體對 CPUC 第三季季報的轉述，兩家都引同一個整理者，CPUC 原始檔在本工作環境下載被擋、未核對，所以標記比其他月份低一級。"
              "趟數是量，不是獲利：營運商可以不計成本擴張車隊與服務範圍，所以這張圖不能單獨當成商業化成功的證據；同一份季報顯示第三季沒有載客的里程占比上升（報導讀數 47.9%，未畫）。"),
        內頁錨點=""))

    # ── R4 全球人形機器人年出貨（P，最重要）──
    u = "萬台／年"
    s_sh = "全球人形機器人年出貨（本庫假設）"
    for i, y in enumerate(range(2026, 2033)):
        r = 34 + i
        expect(M_HUM, f"下游取數!A{r}", f"SHIP_{y}")
        anchor = {2026: "2026 年基準取自研究機構（TrendForce：全球超過 5 萬台），低值是假設、高值取自券商", 2030: "2030 年基準與低值是假設，高值取自券商（Goldman 89 萬台）"}.get(
            y, "由 2026、2030、2035 三個錨點之間等比內插")
        tag = "Interested-party" if y == 2026 else "Assumed"
        nb = f"線模型（人形機器人單位經濟 {hum_ver}）下游取數 SHIP_{y}；÷ 10000 只是換單位。{anchor}。全球、含中國小型機。"
        add("R4", s_sh, str(y), y, f"[{M_HUM}｜下游取數!D{r}] ÷ 10000", u, "基準", tag, nb, draw="柱", label=True)
        add("R4", s_sh, str(y), y, f"[{M_HUM}｜下游取數!C{r}] ÷ 10000", u, "區間低", "Assumed", "低情境（同列 C 欄）", draw="柱")
        add("R4", s_sh, str(y), y, f"[{M_HUM}｜下游取數!E{r}] ÷ 10000", u, "區間高", "Assumed" if y != 2030 else "Interested-party", "高情境（同列 E 欄）", draw="柱")
    b26, b30, b32 = (val("R4", s_sh, str(y), "基準") for y in (2026, 2030, 2032))
    lo30, hi30 = val("R4", s_sh, "2030", "區間低"), val("R4", s_sh, "2030", "區間高")
    urow, uni = data("component_prices_annual.csv", "UNITREE_HUM_UNITS/2025/units_over", "值")
    C.append(dict(
        圖號="R4", 標題="全球一年出貨多少台人形機器人？", 原理類別="P", 屬性="最重要", 圖型="bar", 單位=u, 右軸單位="",
        讀數=f"{fmt(b30)} 萬台", 讀數說明=f"2030 年本庫假設；低到高 {fmt(lo30)}～{fmt(hi30)} 萬台。全是估計，沒有實績",
        摘要=(f"柱是本庫假設的全球人形機器人年出貨，細線是低與高情境：{fmt(b26)} 萬台（2026）到 {fmt(b30)} 萬台（2030），2030 年區間 {fmt(lo30)} 到 {fmt(hi30)} 萬台。"
              f"全是估計、沒有實績；目前查得到的公司數字很小：宇樹自揭 2025 年出貨超過 {fmt(uni)} 台。"),
        資料至="2026-12",
        圖說=(f"數字取自線模型（人形機器人單位經濟 {hum_ver}）的全球出貨情境，含中國小型機，不是全尺寸機的量。三個錨點年（2026、2030、2035）之外是等比內插；"
              "2026 年基準取自研究機構說法，2030 年基準是假設（以券商對中國的預測推估），高值取自券商。圖只畫到 2032 年（Robonomics 的恆等式檢查到 2032 年）。"
              "沒有畫的讀數：2025 年全球出貨，研究機構的估計互不一致（約 1.3 萬台、約 1.7 萬台、約 1.8 萬台三種說法），授權不明，不畫線；"
              f"公司自揭：宇樹 2025 年純人形出貨超過 {fmt(uni)} 台（{urow['文件']}），優必選 2026 年上半年全尺寸人形交付 921 台（線模型輸入頁 ubt_units）。"
              "公司數字與圖上的萬台級假設相差一到兩個數量級，放在同一個線性軸上看不見，所以只寫在這裡。"
              "各整機廠模型的出貨加總是否超過這條全球線，見下方「人形_各家加總」。"),
        內頁錨點=""))

    # ── R5 FSD：活躍數（自揭）與營收的兩條路徑（A，最重要）──
    u, ur = "百萬美元／年", "百萬（FSD 活躍數）"
    s_m, s_o, s_a = "FSD 營收：Tesla 模型路徑（本庫基準路徑）", "FSD 營收：線自估", "FSD 活躍數（Tesla 自揭，含買斷）"
    FA = "tesla_fsd_active.csv"
    data(FA, "2024Q4", "活躍數百萬")  # 載入檔案
    for row in _csv[FA]:
        per = row["期間"]
        if per in ("2024Q4", "2025Q1"):
            continue  # 這兩季只揭露到小數一位（都是 0.8），而且畫進去橫軸標籤會擠在一起；不畫，圖說寫明
        x = int(per[:4]) + int(per[5]) / 4
        add("R5", s_a, per[2:], x, f"{{{FA}｜{per}｜活躍數百萬}}", ur, "自揭", "Interested-party",
            f"{row['文件']}；Tesla 的定義含一次買斷與月訂，不含免費試用。{row['備註']} 出處 {row['出處網址']}".replace("  ", " "),
            axis="右", draw="線", label=per in ("2025Q2", "2025Q4", "2026Q3"))
    expect(M_CAR, "FSD_逐年!A9", "FSD 營收（會計年度")
    for rr in (22, 36, 50):
        expect(M_CAR, f"FSD_逐年!A{rr}", "FSD 會計年度營收")
    for i, y in enumerate(range(2027, 2033)):
        c = openpyxl.utils.get_column_letter(4 + i)  # D＝2027
        if cell(M_CAR, f"FSD_逐年!{c}6") != y:
            raise SystemExit(f"FSD_逐年!{c}6 不是 {y}")
        x = y + 0.5
        add("R5", s_m, str(y), x, f"[{M_CAR}｜FSD_逐年!{c}9]", u, "基準", "Derived",
            f"線模型（智慧車單位經濟 {car_ver}）FSD_逐年頁 A 節：Tesla 個股模型的 FSD 會計年度營收（＝活躍數 × 單價），輸入以假設為主；"
            "線的基準路徑目前選這一條，Tesla 個股模型也讀它。模型沒有這條路徑的低／高值，未畫區間。", draw="線", label=y in (2030, 2032))
        add("R5", s_o, str(y), x, f"[{M_CAR}｜FSD_逐年!{c}36]", u, "基準", "Assumed",
            "同頁 B 節線自估（基準情境）：期初期末平均付費戶 × 平均月費 × 12；付費戶與月費都是假設。", draw="線", label=y in (2030, 2032))
        add("R5", s_o, str(y), x, f"[{M_CAR}｜FSD_逐年!{c}22]", u, "區間低", "Assumed", "線自估低情境（同頁第 22 列）", draw="線")
        add("R5", s_o, str(y), x, f"[{M_CAR}｜FSD_逐年!{c}50]", u, "區間高", "Assumed", "線自估高情境（同頁第 50 列）", draw="線")
        # Robonomics 活頁簿也有這兩列（FSD_讀線），必須同值
        rc = openpyxl.utils.get_column_letter(3 + i)
        for rb_row, s in ((6, s_m), (7, s_o)):
            if abs(cell(M_RB, f"FSD_讀線!{rc}{rb_row}") - val("R5", s, str(y), "基準")) > 1e-6:
                raise SystemExit(f"R5 {y}：線模型與 Robonomics 活頁簿 FSD_讀線!{rc}{rb_row} 不同值")
    a0, a1 = val("R5", s_a, "25Q2"), val("R5", s_a, "26Q3")
    m30, o30 = val("R5", s_m, "2030", "基準"), val("R5", s_o, "2030", "基準")
    m27, o27 = val("R5", s_m, "2027", "基準"), val("R5", s_o, "2027", "基準")
    m28, o28, m29, o29 = (val("R5", s_, str(y_), "基準") for y_ in (2028, 2029) for s_ in (s_m, s_o))
    acts = [p["值"] for p in P if p["圖號"] == "R5" and p["序列"] == s_a]
    if not (acts == sorted(acts) and m30 > o30 and m27 < o27 and m28 < o28 and m29 > o29):
        raise SystemExit("R5 的大小關係已變，請重寫摘要與圖說")
    C.append(dict(
        圖號="R5", 標題="多少人在用 FSD？兩種算法的 FSD 營收差多少？", 原理類別="A", 屬性="最重要", 圖型="line", 單位=u, 右軸單位=ur,
        讀數=f"{fmt(a1)} 百萬", 讀數說明=f"2026Q3 Tesla 自揭 FSD 活躍數（含買斷與月訂）；2030 年營收兩條路徑 {fmt(m30)} 對 {fmt(o30)} 百萬美元，都是假設",
        摘要=(f"右軸空心點是 Tesla 自揭的 FSD 活躍數（含買斷）：2025Q2 {fmt(a0)}、2026Q3 {fmt(a1)} 百萬。"
              f"左軸虛線是 2027 年起的 FSD 營收假設，2030 年兩條路徑 {fmt(m30)} 對 {fmt(o30)} 百萬美元。營收沒有實績。"),
        資料至="2026-09",
        圖說=("恆等式：FSD 營收＝付費戶 × 單價。右軸的活躍數是 Tesla 股東信營運摘要表的自揭數字，沒有第二來源；Tesla 的定義跟著 2025 年執行長績效獎酬的里程碑走，"
              "包含一次買斷與月訂、不含免費試用，買斷戶不會每月付費，所以活躍數不能直接乘月費當營收。2024Q4 與 2025Q1 該表只揭露到小數一位（都是 0.8），沒有畫。"
              f"左軸兩條虛線都是模型值、不是實績，Tesla 沒有單獨揭露 FSD 營收：(1) Tesla 模型路徑是 Tesla 個股模型原本的假設，線模型（智慧車單位經濟 {car_ver}）目前選它當基準路徑；"
              f"(2) 線自估是用付費戶與月費另外算的一條，色帶是低與高情境。兩條在 2027、2028 年是線自估較高（2027 年 {fmt(o27)} 對 {fmt(m27)}），2029 年起 Tesla 模型路徑較高；Tesla 模型路徑沒有低／高值，未畫區間。"
              "差距主要來自單價假設。兩條路徑的輸入都以假設為主，圖不能判定哪一條對。年度營收畫在年中，季度活躍數畫在季底。"
              "改選線自估對 Tesla 目標價的影響見下方「決定與待決」。"),
        內頁錨點=""))

    # ── R6 零組件與整機單價走勢（I，最需追蹤）──
    u = "倍（2023 年＝1）"
    CPF = "component_prices_annual.csv"
    s_h, s_u = "禾賽：每顆光達營收（總營收 ÷ 光達出貨）", "宇樹：人形機器人平均售價"
    raw_h = {}
    for y in (2022, 2023, 2024, 2025):
        e_y = f"（{{{CPF}｜HESAI/{y}/revenue｜值}} × 1000 ÷ {{{CPF}｜HESAI/{y}/shipments｜值}}）"
        e_b = f"（{{{CPF}｜HESAI/2023/revenue｜值}} × 1000 ÷ {{{CPF}｜HESAI/2023/shipments｜值}}）"
        raw_h[y] = evaluate(e_y)
        rv, sh = data(CPF, f"HESAI/{y}/revenue", "值")[0], data(CPF, f"HESAI/{y}/shipments", "值")[0]
        add("R6", s_h, str(y), y, f"{e_y} ÷ {e_b}", u, "實績", "Derived",
            f"算式：{y} 年（總營收 ÷ 光達出貨）÷ 2023 年同一比值。{y} 年原值 {fmt(raw_h[y])} 元人民幣／顆＝營收 {rv['值']} 千元（{rv['文件']}）÷ 出貨 {sh['值']} 顆（{sh['文件']}）。"
            "總營收含少量非光達收入，所以略高於真正的光達均價；原值的標記是 Verified（公司年報與財報新聞稿）。", draw="線", label=y != 2025)
    raw_u = {}
    for y in (2023, 2024, 2025):
        row, raw_u[y] = data(CPF, f"UNITREE_HUM_ASP/{y}/asp", "值")
        add("R6", s_u, str(y), y, f"{{{CPF}｜UNITREE_HUM_ASP/{y}/asp｜值}} ÷ {{{CPF}｜UNITREE_HUM_ASP/2023/asp｜值}}", u, "實績", "Derived",
            f"算式：{y} 年平均售價 ÷ 2023 年平均售價。原值 {row['值']} 萬元人民幣／台（{row['文件']}）；{row['備註']}。"
            "原值的標記是 Interested-party（公司招股書，經媒體轉述）。出處 " + row["出處網址"], draw="線", label=y == 2025)
        P[-1]["性質"] = "自揭"  # 招股書數字經媒體轉述，另一版招股書的數字略有不同
    h25, u25, u24, h24, h22 = val("R6", s_h, "2025"), val("R6", s_u, "2025"), val("R6", s_u, "2024"), val("R6", s_h, "2024"), val("R6", s_h, "2022")
    if not (h22 > 1 > h24 > h25 and 1 > u24 > u25):
        raise SystemExit("R6 的走勢已變，請重寫摘要")
    C.append(dict(
        圖號="R6", 標題="禾賽光達與宇樹人形機器人的單價，是 2023 年的幾倍？", 原理類別="I", 屬性="最需追蹤", 圖型="line", 單位=u, 右軸單位="",
        讀數=f"{h25:.2f}／{u25:.2f} 倍", 讀數說明="2025 年禾賽每顆光達營收（總營收 ÷ 出貨，不是公布的均價）／宇樹人形均價（2025 前三季），各自對 2023 年",
        摘要=(f"兩條線各自換算成 2023 年＝1：禾賽每顆光達營收 2025 年是 {h25:.2f} 倍，宇樹人形均價 2025 年前三季是 {u25:.2f} 倍。"
              "下降有一部分來自低價新機型占比提高，不是同一款產品降這麼多。只有兩家公司的年資料，到 2025 年。"),
        資料至="2025-12",
        圖說=("兩條線的單位不同（元／顆、萬元／台），所以各自除以自己的 2023 年值後同軸；1＝與 2023 年同價，"
              f"{fmt(h25)}＝是 2023 年的 {fmt(h25)} 倍（不是「跌了 {fmt(h25)} 倍」）。"
              f"(1) 禾賽：總營收 ÷ 光達總出貨，原值 2022 年 {fmt(raw_h[2022])}、2023 年 {fmt(raw_h[2023])}、2024 年 {fmt(raw_h[2024])}、2025 年 {fmt(raw_h[2025])} 元人民幣／顆。"
              "這是每顆光達分到的營收，不是公司公布的均價；營收含少量非光達收入，而且產品組合往低價的車用與機器人用新機種移動。"
              "2026 年起公司稱非車用光達業務已占營收過半、另有機器人致動模組出貨，這個比值不再能代表光達單價，所以只畫到 2025 年。"
              f"(2) 宇樹：招股書的人形機器人平均售價，原值 2023 年 {fmt(raw_u[2023])}、2024 年 {fmt(raw_u[2024])}、2025 年前三季 {fmt(raw_u[2025])} 萬元人民幣／台，經媒體轉述；"
              "2023 年只賣 5 台，基期很薄；2025 年是前三季不是全年。公司說明下降同時來自產品結構（低價的中型機占比提高）與主動調價。"
              "沒有畫的讀數：行星滾柱絲杠的單價，五個出處互相矛盾（線模型輸入頁 G 節，約 70 到 2,700 美元），沒有同一來源的連續年資料，不畫線。"
              "這些都是公司層級的單價，不是整個產業的價格指數；價格類序列照規格應該用月頻，但目前只找得到年資料。"),
        內頁錨點=""))
    # 共用檢查 check_trend.py 規定一頁 3–5 張圖。2026-12-07 加入 R2（德州車隊）後，撤下證據最弱的 R6（零組件單價：只有兩家公司的年資料、已 12 個月未更新）。
    # 資料檔與上面的程式都保留；圖數上限放寬或找到月頻價格序列時，把下面兩行拿掉即可放回。
    C = [c for c in C if c["圖號"] != "R6"]
    P = [p for p in P if p["圖號"] != "R6"]
    over = False
    for c in C:
        if len(c["摘要"]) > 120:
            print(f"!! {c['圖號']} 摘要 {len(c['摘要'])} 字，超過 120：{c['摘要']}"); over = True
    if over:
        raise SystemExit("摘要超長")
    return C, P


def out_path() -> str:
    ver = re.search(r"_(v[\d.]+)\.xlsx$", M_RB).group(1)
    return os.path.join(HERE, f"{TREND_DATE}_Robonomics_Trend_{ver}-{TREND_SEQ}.xlsx")


def verify(path: str) -> int:
    bad = []
    pts = _rows(openpyxl.load_workbook(path, data_only=True)["Trend"], POINT_COLS, POINT_OPT)
    n_m = n_d = 0
    for p in pts:  # (甲) 只看來源欄重算
        tagp = f"{p['圖號']}／{p['序列']}／{p['期間']}／{p['性質']}"
        got = evaluate(str(p["來源"]))
        n_m += bool(TOK_M.search(str(p["來源"])))
        n_d += bool(TOK_D.search(str(p["來源"])))
        if abs(got - p["值"]) > 1e-9 * max(1, abs(got)):
            bad.append(f"(甲) {tagp}：活頁簿 {p['值']}，由來源重算 {got}")
    C, P = build()  # (乙) 重產比對
    wb = openpyxl.load_workbook(path, data_only=True)
    for name, cols, fresh in (("Trend_Charts", CHART_COLS, C), ("Trend", POINT_COLS, P)):
        old = _rows(wb[name], cols, ())
        if len(old) != len(fresh):
            bad.append(f"(乙) {name} 列數：活頁簿 {len(old)}，重產 {len(fresh)}")
            continue
        for i, (o, f) in enumerate(zip(old, fresh), 2):
            for c in cols:
                a, b = o.get(c), f.get(c)
                same = (abs(a - b) <= 1e-9 * max(1, abs(b))) if isinstance(a, (int, float)) and isinstance(b, (int, float)) else (("" if a is None else str(a)) == ("" if b is None else str(b)))
                if not same:
                    bad.append(f"(乙) {name} 第 {i} 列「{c}」不同")
    for b in bad[:40]:
        print("ERROR", b)
    print(f"build_trend --verify：{os.path.basename(path)}｜{len(pts)} 點｜含模型儲存格 {n_m} 點、含 trend/data {n_d} 點｜不符 {len(bad)}")
    return 1 if bad else 0


def main():
    ap = argparse.ArgumentParser(description="Robonomics 趨勢活頁簿")
    ap.add_argument("--verify", nargs="?", const="", default=None, metavar="趨勢活頁簿")
    a = ap.parse_args()
    if a.verify is not None:
        path = a.verify or os.path.join(HERE, open(os.path.join(HERE, "CURRENT"), encoding="utf-8").read().split()[0])
        sys.exit(verify(path))
    C, P = build()
    path = out_path()
    for old in os.listdir(HERE):
        if re.fullmatch(r"\d{8}_Robonomics_Trend_.*\.xlsx", old) and os.path.join(HERE, old) != path:
            os.remove(os.path.join(HERE, old))
    write_trend_xlsx(path, "Robonomics", "；".join(os.path.basename(m_) for m_ in MODELS), C, P, notes=[
        "Robonomics 是只讀的對帳層，不持有假設：圖上的「基準」點直接抄各線模型現行成品的儲存值（來源欄逐格列出），由 physical_ai/robonomics/trend/build_trend.py --verify 逐點對回。",
        "「來源」欄是可重算的式子：[模型檔｜工作表!儲存格] 抄模型儲存值；{檔名｜鍵｜欄位} 抄 physical_ai/robonomics/trend/data/ 的外部資料；其餘只有數字與四則運算。",
        "範圍：Robotaxi 只看美國；中國 Robotaxi 暫不追蹤，不與美國並列（專案負責人 2026-12-06）。",
    ])
    open(os.path.join(HERE, "CURRENT"), "w", encoding="utf-8").write(os.path.basename(path) + "\n")
    print(path, f"｜{len(C)} 張圖、{len(P)} 點")


if __name__ == "__main__":
    main()
