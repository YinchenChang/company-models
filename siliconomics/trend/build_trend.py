#!/usr/bin/env python3
"""Siliconomics 趨勢活頁簿產生器（網頁開頭趨勢帶的唯一資料來源）。

規格：docs/plan/nomics趨勢圖規格.md v1.1（一張圖一列、摘要三行＋詳細說明折疊、雙軸、柱上標數字、價格類用月頻）；同時適用 docs/plan/高不確定性預估工作原則.md（實績與本庫基準分開畫）。

用法：
    python3 siliconomics/trend/build_trend.py                 # 產生趨勢活頁簿並更新 trend/CURRENT
    python3 siliconomics/trend/build_trend.py --verify [檔]   # 逐點對回來源儲存格；不同即結束碼 1
    選項：--date YYYYMMDD（檔名日期，預設今天）、--seq N（-t 序號，預設 1）、--out <路徑>

資料規則（本程式強制）：
  - 基準點只抄現行基準活頁簿（siliconomics/model/CURRENT）的重算值；「來源」欄寫成可重算的式子：
        工作表!儲存格                                   直接抄
        工作表!儲存格 ÷ 4                               年度值平均分成四季（標 Derived，備註寫算式）
        （工作表!儲存格＋…）× 工作表!儲存格             儲存格加總後乘係數（標 Derived，備註寫算式）
    --verify 以同一份式子從基準活頁簿重算，與趨勢活頁簿的值逐點比對。
  - 實績點寫在 seed_actuals.csv，每列必有「來源檔＋工作表＋儲存格」（repo 內已登錄的模型檔）；
    產生時與 --verify 時都對回該儲存格。趨勢活頁簿的「來源」欄寫成「檔案路徑｜工作表!儲存格」。
  - 外部月資料（S3）寫在 trend/data/*.csv，每列必有出處網址；趨勢活頁簿的「來源」欄寫成
    「siliconomics/trend/data/<檔>.csv｜<序列鍵>｜<期間>｜÷2025Q1平均」（S3 換算成倍數：當月原值 ÷ 同序列 2025 年 1–3 月平均），
    --verify 逐點由資料檔重算。缺月留空，不內插。
  - 本程式不放任何手打數字：摘要、圖說與讀數裡的數值一律由儲存格值或資料檔的值格式化而來（trend_svg.fmt）。
  - 摘要（圖卡上最多三行）不超過 120 字，不放儲存格位址；口徑、來源、限制放圖說（網頁上折疊）。
  - 性質：某期間標「實績」必須有依據（活頁簿標記為 Verified 的歷史值，或種子檔指向的公司財報列）；
    找不到依據一律標「基準」。
  - 標記：由公式推得的輸出標 Derived，承重輸入的標記與區間寫在備註（活頁簿只有輸入層的低／高，
    沒有輸出層的低／高，不在活頁簿外重算區間；只有直接等於輸入的點才畫 In 頁的低／高）。
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import os
import re
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
MODEL = os.path.join(ROOT, "siliconomics", "model")
SEED = os.path.join(HERE, "seed_actuals.csv")
DATA = os.path.join(HERE, "data")
DATA_REL = "siliconomics/trend/data"
BOK_CSV, TF_CSV = "bok_export_price_ic_monthly.csv", "trendforce_fixed_price_monthly.csv"
sys.path.insert(0, os.path.join(ROOT, "tools", "trend_charts"))
from trend_svg import fmt, load_trend  # noqa: E402
from trend_xlsx import write_trend_xlsx  # noqa: E402

REF = re.compile(r"([A-Za-z_][A-Za-z0-9_]*)!([A-Z]{1,3}[0-9]+)")
EXPR_OK = re.compile(r"^[0-9A-Za-z_!＋×÷（） .]+$")
YEARS = [2026, 2027, 2028, 2029]


class Book:
    """基準活頁簿（重算值）。"""

    def __init__(self, path):
        self.path = path
        self.name = os.path.basename(path)
        self.wb = openpyxl.load_workbook(path, data_only=True)
        ws = self.wb["In"]
        self.in_row = {}
        for r in range(1, ws.max_row + 1):
            k = ws.cell(r, 1).value
            if isinstance(k, str) and re.fullmatch(r"[A-Za-z0-9_]+", k):
                self.in_row[k] = r

    def v(self, ref):
        s, c = ref.split("!")
        return self.wb[s][c].value

    def num(self, ref):
        x = self.v(ref)
        if not isinstance(x, (int, float)) or isinstance(x, bool):
            raise SystemExit(f"基準活頁簿 {ref} 不是數字：{x!r}")
        return float(x)

    def in_tag(self, key):
        """In 頁某輸入鍵的（儲存格, 標記, 低, 高）。"""
        r = self.in_row[key]
        ws = self.wb["In"]
        return f"In!E{r}", str(ws.cell(r, 7).value or "").strip(), ws.cell(r, 4).value, ws.cell(r, 6).value

    def in_note(self, key):
        ref, tag, lo, hi = self.in_tag(key)
        rng = f"，輸入區間 {fmt(lo)}～{fmt(hi)}" if isinstance(lo, (int, float)) and isinstance(hi, (int, float)) else ""
        return f"{key}（{ref}；{tag}{rng}）"


def evaluate(expr: str, book: Book) -> float:
    """重算「來源」欄的式子（只允許儲存格參照、＋、×、÷、括號與數字）。"""
    if not EXPR_OK.match(expr):
        raise ValueError(f"來源式子含不允許的字元：{expr!r}")
    py = REF.sub(lambda m: repr(book.num(m.group(0))), expr)
    py = py.replace("＋", "+").replace("×", "*").replace("÷", "/").replace("（", "(").replace("）", ")")
    if not re.fullmatch(r"[0-9eE+\-*/(). ]+", py):
        raise ValueError(f"來源式子無法解析：{expr!r}")
    return float(eval(py, {"__builtins__": {}}, {}))  # 只剩數字與四則運算


def col(base_col: str, i: int) -> str:
    return openpyxl.utils.get_column_letter(openpyxl.utils.column_index_from_string(base_col) + i)


# ── 五張圖 ─────────────────────────────────────────────────

def build(book: Book):
    P, C = [], []

    def add(cid, series, period, x, expr, unit, kind, tag, note="", axis="", draw="", label=False):
        P.append(dict(圖號=cid, 序列=series, 期間=period, x=x, 值=evaluate(expr, book), 單位=unit, 性質=kind, 標記=tag,
                      軸=axis, 畫法=draw, 標籤="是" if label else "", 來源=expr, 備註=note))

    def val(cid, series, period):
        for p in P:
            if (p["圖號"], p["序列"], p["期間"]) == (cid, series, period):
                return p["值"]
        raise KeyError((cid, series, period))

    ver = re.search(r"v\d+(\.\d+)*", book.name).group(0)
    asof = "-".join(re.match(r"(\d{4})(\d{2})", book.name).groups())  # 基準活頁簿檔名日期 → YYYY-MM

    # S1 加速器顆數與 GPU／ASIC 組成（P，最重要）
    u = "百萬顆（封裝）"
    s_base, s_sup, s_gpu, s_asic = "本庫基準：合計", "供給側讀數（不是本庫基準）：原始顆數合計", "本庫基準：GPU（NVIDIA＋AMD）", "本庫基準：ASIC"
    plat = [("bw", 4), ("rb", 5), ("ru", 6), ("hp", 7), ("amd", 8), ("tpu", 9), ("trn", 10), ("oth", 11)]
    for i, y in enumerate(YEARS):
        c = col("C", i)
        k = book.num(f"Coord!{c}38")
        lab = str(book.v(f"Coord!{c}37") or "")
        tags = []
        for key, _ in plat:
            kk = f"u_{key}_{y % 100}" if y <= 2028 else f"g29_{key}"
            t = book.in_tag(kk)[1]
            if t not in tags:
                tags.append(t)
        inp = ("輸入＝In 頁 M2 平台顆數" if y <= 2028 else "輸入＝2028 顆數 ×（1＋In 頁 M5 平台別成長）") + f"，標記：{'、'.join(tags)}"
        # 供給側讀數先畫、本庫基準後畫：2026–27 兩者同值，讓本庫基準的線在上層
        add("S1", s_sup, str(y), y, f"Units!{c}12", u, "基準", "Derived",
            f"八個平台原始顆數加總，不乘係數；不是本庫基準，只作對照（Coord 頁 A 節供給側讀數的顆數口徑）。{inp}",
            draw="線", label=k != 1)  # 係數為 1 的年份與本庫基準同值，只標一次
        add("S1", s_base, str(y), y, f"Units!{c}13", u, "基準", "Derived",
            f"＝原始顆數合計 × 基準係數 {fmt(k)}（Coord!{c}38）；該年標示：{lab}。{inp}", draw="線")  # 合計數字由堆疊柱頂端標出，不重複標
        gsum = "＋".join(f"Units!{c}{r}" for _, r in plat[:5])
        asum = "＋".join(f"Units!{c}{r}" for _, r in plat[5:])
        add("S1", s_gpu, str(y), y, f"（{gsum}）× Coord!{c}38", u, "基準", "Derived",
            "build_trend 換算：NVIDIA 四平台＋AMD 的原始顆數加總 × 該年基準係數（各平台同比例，Coord!G38）。" + inp,
            draw=S1_BAR, label=True)
        add("S1", s_asic, str(y), y, f"（{asum}）× Coord!{c}38", u, "基準", "Derived",
            "build_trend 換算：Google TPU＋AWS Trainium＋其他 ASIC 的原始顆數加總 × 該年基準係數（各平台同比例，Coord!G38）。" + inp,
            draw=S1_BAR, label=True)
        # GPU＋ASIC 必須等於活頁簿的基準合計（各平台同比例的換算沒有偏離活頁簿）
        if abs(P[-1]["值"] + P[-2]["值"] - val("S1", s_base, str(y))) > 1e-9:
            raise SystemExit(f"S1 {y}：GPU＋ASIC 與 Units!{c}13 不符")
    C.append(dict(
        圖號="S1", 標題="加速器一年出多少顆？GPU 和 ASIC 各占多少？", 原理類別="P", 屬性="最重要", 圖型="line", 單位=u,
        讀數=f"{fmt(val('S1', s_base, '2028'))} 百萬顆", 讀數說明=f"2028 年本庫基準合計（2028 年狀態：{book.v('Coord!E37')}）；供給側讀數 {fmt(val('S1', s_sup, '2028'))}",
        摘要=(f"柱是本庫基準的加速器年出貨（GPU＋ASIC），橘線是合計；藍線是供給側讀數，不是本庫基準。2028 年本庫 {fmt(val('S1', s_base, '2028'))}、"
              f"供給側 {fmt(val('S1', s_sup, '2028'))} 百萬顆，分歧還在對帳。全是估計，沒有實績。"),
        資料至=asof,
        圖說=(f"柱頂的數字是 GPU＋ASIC 相加（等於本庫基準合計）。藍色虛線「供給側讀數」不是本庫基準。柱與兩條合計線都是估計，沒有實績點；{book.v('Coord!D36')}。供給側讀數不是本庫基準，只作對照：2028–29 年本庫基準＝原始顆數 × 基準係數"
              f"（{fmt(book.num('Coord!E38'))}／{fmt(book.num('Coord!F38'))}），兩者的差距仍在三層對帳中。顆數輸入多為券商說法或假設，活頁簿沒有合計的低／高值，未畫區間。"),
        內頁錨點="#Units"))

    # S2 瓶頸使用率（P，最需追蹤）
    u = "需求 ÷ 供給（1＝滿載）"
    s_cw, s_hbm = "CoWoS 需求 ÷ 產能", "HBM 需求 ÷ 供給"
    sup27 = book.in_tag("hbm_sup27")
    for i, y in enumerate(YEARS):
        c = col("C", i)
        yy = y % 100
        add("S2", s_cw, str(y), y, f"Cap!{c}16", u, "基準", "Derived",
            f"＝Cap!{c}14 ÷ Cap!{c}15；產能＝前後兩年年底月產能平均 × 12 ×（1＋委外）。承重輸入："
            f"{book.in_note(f'cw_capend{yy - 1}')}、{book.in_note(f'cw_capend{yy}')}、{book.in_note('cw_osat')}", label=True)
        if y == 2026:
            hn = (f"{book.in_note('hbm_sup26')}；2026 年供給取本庫自己的需求（In 第 {book.in_row['hbm_sup26']} 列，v0.17 起），所以等於 1 是設定，不是量到的結果。"
                  f"Cap!G27 原文：{book.v('Cap!G27')}")
        else:
            hn = "承重輸入：" + book.in_note(f"hbm_sup{yy}") + "（供給成長）"
        add("S2", s_hbm, str(y), y, f"Cap!{c}21", u, "基準", "Derived", f"＝Cap!{c}19 ÷ Cap!{c}20；{hn}", label=True)
    C.append(dict(
        圖號="S2", 標題="哪裡會卡住？CoWoS 和 HBM 用到幾成？", 原理類別="P", 屬性="最需追蹤", 圖型="line", 單位=u,
        讀數=fmt(val("S2", s_hbm, "2027")), 讀數說明=f"2027 年 HBM 需求 ÷ 供給；CoWoS {fmt(val('S2', s_cw, '2027'))}",
        摘要=(f"比值超過 1 才算卡住。本庫基準逐年下降：2027 年 HBM {fmt(val('S2', s_hbm, '2027'))}、"
              f"CoWoS {fmt(val('S2', s_cw, '2027'))}。2026 年 HBM 等於 1 是設定，不是量到的。"),
        資料至=asof,
        圖說=(f"超過 1 才是瓶頸；但本庫的 HBM 出貨已取 MIN(需求, 供給)、顆數另有 HBM 截頂機制，比值本來就不易超過 1。"
              f"2026 年供給取本庫自己的需求（In 第 {book.in_row['hbm_sup26']} 列，v0.17 起），所以等於 1 是設定。"
              f"2027 年 HBM 供給成長的輸入區間很寬（{fmt(sup27[2])}～{fmt(sup27[3])}，基準 {fmt(book.num(sup27[0]))}；這是輸入的區間，不是比值的區間），"
              "點值低於 1 不代表區間內都低於 1。CoWoS 2028 年底產能是券商數字（利害關係方），2029 年底產能與 HBM 2028–29 供給成長是假設；"
              "活頁簿沒有比值的低／高值，未畫區間。"),
        內頁錨點="#Cap"))

    # S3 記憶體價格（I，最需追蹤）：月頻。Andy 2026-12-04 14:18「兩條都畫」：韓國銀行月指數（官方統計）與 TrendForce 月合約價（媒體轉述）同圖。
    # 三種單位（指數 2020＝100、美元、本庫路徑 2025Q1＝1）只有兩個軸，而且雙軸不能比水準（獨立核對意見）→ 月序列一律換算成
    # 「2025Q1 三個月平均＝1 的倍數」，與本庫季度路徑（本來就是 2025Q1＝1）同軸。換算只有除法，標 Derived，備註寫算式與原值。
    u = "倍（2025Q1＝1）"
    mdata = read_monthly()
    BASE_M = ("2025-01", "2025-02", "2025-03")

    def mx(per):  # 月資料放月底：2025-03 與 2025Q1 同在 2025.25
        yy, mm = per.split("-")
        return round(int(yy) + int(mm) / 12, 4)

    MSER = [("BOK_XPI_IC", BOK_CSV, "韓國積體電路出口物價指數（韓國銀行；含系統晶片）", "實績", "Verified"),
            ("TF_DDR4_8Gb", TF_CSV, "DDR4 8Gb 月合約價（TrendForce，經媒體報導）", "參照", "Interested-party"),
            ("TF_NAND_128Gb_MLC", TF_CSV, "NAND 128Gb MLC 月合約價（TrendForce，經媒體報導）", "參照", "Interested-party")]
    mrows, mbase, mgap, mname = {}, {}, {}, {}
    for key, fn, name, kind, tag in MSER:
        rows = [r for r in mdata[key] if r["值"] is not None]
        mgap[key] = [r["期間"] for r in mdata[key] if r["值"] is None]
        mrows[key], mname[key] = rows, name
        mbase[key] = month_base(key, fn)
        for i, r in enumerate(rows):
            raw_u = "（2020＝100）" if key == "BOK_XPI_IC" else " US$"
            rv = f"{r['值']:g}"  # 原值照資料檔寫，不取四位有效數字
            if key == "BOK_XPI_IC":
                note = (f"原值 {rv}{raw_u}；韓國銀行 ECOS：{r['統計表']}／{r['項目']}／{r['口徑']}；含記憶體與系統晶片，不是純記憶體報價；近月可能為暫定值。"
                        f"出處 {r['出處網址']}（取得日 {r['取得日']}）。{r['備註']}")
            else:
                note = f"原值 {rv}{raw_u}；{r['產品']}。{r['備註']}。出處 {r['出處網址']}"
            P.append(dict(圖號="S3", 序列=name, 期間=r["期間"][2:], x=mx(r["期間"]), 值=r["值"] / mbase[key], 單位=u, 性質=kind, 標記="Derived",
                          軸="左", 畫法="線", 標籤="是" if i == len(rows) - 1 else "",
                          來源=f"{DATA_REL}/{fn}｜{key}｜{r['期間']}｜÷2025Q1平均",
                          備註=f"算式：當月原值 ÷ 2025 年 1–3 月三個月原值的平均（{fmt(mbase[key])}）；換算只為了同軸比較，所以標 Derived；原值的標記是 {tag}。" + note))
    hdr = [str(book.v(f"Path!{col('C', i)}3")) for i in range(20)]
    if hdr[0] != "2025Q1" or book.num("Path!C4") != 1 or book.num("Path!C6") != 1:
        raise SystemExit("Path 頁的基期已不是 2025Q1＝1，請重看 S3 的同軸換算")
    s_pd, s_pn = "本庫季度路徑：一般 DRAM 合約價", "本庫季度路徑：NAND 合約價"
    for series, row, pre in ((s_pd, 4, "cq"), (s_pn, 6, "nq")):
        peak = max(range(20), key=lambda i: book.num(f"Path!{col('C', i)}{row}"))  # 只標最高的一季
        for i, per in enumerate(hdr):
            c = col("C", i)
            m = re.fullmatch(r"(\d{4})Q([1-4])", per)
            x = int(m.group(1)) + int(m.group(2)) / 4
            if i == 0:
                note = "基期＝1"
            else:
                key = f"{pre}_{i}" if f"{pre}_{i}" in book.in_row else f"{pre}B_{i}"
                note = f"＝前一季 ×（1＋季增）；本季季增輸入：{book.in_note(key)}"
                if pre == "nq" and per in ("2025Q2", "2025Q3", "2025Q4"):
                    note += f"。標記欄 Interested-party，來源說明為 Assumed（In!H{book.in_row['nq_1']} 原文：「2025Q2–Q4 為 Assumed」）；兩者矛盾，照實列出"
                if per == "2026Q4":
                    note += "。2026Q4 尚未結束，不是實際值"
            # 活頁簿沒有「哪幾季是實績」的欄位，而且指數是逐季連乘（任何一季不是實績，其後各點就不是）→ 一律標基準
            add("S3", series, per, x, f"Path!{c}{row}", u, "基準", "Derived", note, axis="左", draw="線", label=(i == peak and row == 4))

    bok, ddr, nand = mrows["BOK_XPI_IC"], mrows["TF_DDR4_8Gb"], mrows["TF_NAND_128Gb_MLC"]
    b1, d1, n1 = bok[-1], ddr[-1], nand[-1]
    mb, md, mn = (r["值"] / mbase[k] for r, k in ((b1, "BOK_XPI_IC"), (d1, "TF_DDR4_8Gb"), (n1, "TF_NAND_128Gb_MLC")))
    q3d, q3n = book.num("Path!I4"), book.num("Path!I6")
    if str(book.v("Path!I3")) != "2026Q3":
        raise SystemExit("Path!I3 不是 2026Q3")
    if not (md > mn > q3d > mb > 1 and q3d > q3n):
        raise SystemExit("S3 各序列倍數的大小順序已變（原：DDR4 > NAND > 本庫 DRAM 路徑 2026Q3 > 韓國銀行指數），請更新摘要與圖說")
    mom = [(bok[i]["期間"], bok[i]["值"] / bok[i - 1]["值"] - 1) for i in range(1, len(bok))]
    big = [m_ for m_ in mom if m_[1] > 0.10]
    top = max(mom, key=lambda m_: m_[1])
    down = [m_[0] for m_ in mom if m_[1] < 0]

    def raw_read(k):
        rows = mrows[k]
        a_, z_ = rows[0], rows[-1]
        gap = f"；缺 {'、'.join(mgap[k])}，留空不內插" if mgap[k] else ""
        return (f"{a_['產品']}：{a_['期間']} {fmt(a_['值'])} → {z_['期間']} {fmt(z_['值'])} US$"
                f"（最新一筆經〈{z_['報導媒體']}〉{z_['報導日']} 報導{gap}）")

    def q3avg(k):  # 與本庫 2026Q3 同季：2026 年 7–9 月三個月原值平均 ÷ 基期
        vals = [r["值"] for r in mrows[k] if r["期間"] in ("2026-07", "2026-08", "2026-09")]
        if len(vals) != 3:
            raise SystemExit(f"{k}：2026 年 7–9 月不齊，請更新 S3 圖說的同季比較")
        return sum(vals) / 3 / mbase[k]
    qb, qd, qn = q3avg("BOK_XPI_IC"), q3avg("TF_DDR4_8Gb"), q3avg("TF_NAND_128Gb_MLC")
    if not (qd > qn > q3d > qb and qn > q3n):
        raise SystemExit("S3 同季（2026Q3）倍數的大小順序已變，請更新圖說")
    summ = (f"倍數皆以 2025Q1＝1；口徑不同，不能判定路徑高低。韓國銀行晶片出口物價（含系統晶片）{b1['期間'][2:]} {fmt(mb)} 倍；"
            f"媒體轉述合約價 {d1['期間'][2:]}：舊規格 DDR4 {fmt(md)}、NAND {fmt(mn)}。虛線本庫 DRAM 26Q3 {fmt(q3d)}。")
    cap = ("四種序列同一個軸，單位都是「2025Q1＝1 的倍數」：月資料＝當月原值 ÷ 2025 年 1–3 月平均（換算只有這一步除法，標 Derived；各點備註有原值），"
           "本庫 Path 頁的季度路徑本來就以 2025Q1＝1。所以可以放在同一軸看各是基期的幾倍（1＝與 2025Q1 同價；不是「漲了幾倍」），但四條線的口徑不同，不是同一件東西的四個量測，圖不能判定本庫路徑偏高或偏低："
           f"同一季（2026Q3，月序列取 7–9 月平均）的倍數：韓國銀行指數 {fmt(qb)}、DDR4 {fmt(qd)}、NAND 128Gb MLC {fmt(qn)}，本庫路徑一般 DRAM {fmt(q3d)}、NAND {fmt(q3n)}。"
           ""
           f"(1) 藍色實線＝韓國銀行每月公布的積體電路出口物價指數（契約通貨基準，2020＝100；ECOS 統計表 402Y014、項目 309112AA，出處韓國銀行），"
           f"涵蓋記憶體與系統晶片，不是純記憶體報價；原值 {bok[0]['期間']} {bok[0]['值']:g} → {b1['期間']} {b1['值']:g}；近月可能是暫定值，日後會修正。"
           f"這段期間指數幾乎單向上漲（{len(mom)} 個月增率中只有 {'、'.join(down) if down else '0 個月'} 下跌），其中 {len(big)} 個月單月漲幅超過一成"
           f"（{'、'.join(m_[0] for m_ in big)}；最大是 {top[0]} 的 +{fmt(top[1] * 100)}%；月增率＝當月 ÷ 前月 − 1）；照原始月值畫，沒有做平滑。"
           "(2) 兩條第三方參照線＝TrendForce（DRAMeXchange）月均固定交易價，單一規格（DDR4 8Gb 是舊世代產品，漲幅不代表整體 DRAM；NAND 128Gb MLC 也是舊規格，不代表企業級 SSD 或整體 NAND），"
           f"全部是媒體報導轉述的二手數字，逐月數值、報導媒體與網址見 {DATA_REL}/{TF_CSV}：" + "；".join(raw_read(k) for k in ("TF_DDR4_8Gb", "TF_NAND_128Gb_MLC")) + "。"
           "(3) 兩條虛線＝本庫季度價格路徑（一般 DRAM、NAND 合約價的綜合指數），是本庫基準、不是實績："
           "活頁簿未標示實績與預估的分界，所以整條畫成基準。DRAM 只有 In 頁來源說明明寫「實際」的季是實際值，其餘季是 TrendForce 的區間；"
           "NAND 2025Q2–Q4 的來源說明寫 Assumed（標記欄卻是 Interested-party）；2026Q4 尚未結束；2027–28 是本庫依券商看法拆出的路徑，2029 是假設，未畫區間。只有一般 DRAM 那條標最高一季的數字（NAND 的最高季很接近，標了會重疊）。"
           "橫軸的月份寫成 YY-MM（25-01＝2025 年 1 月），月資料放在月底、季資料放在季底：季值是整季的水準卻畫在季底，上升段看起來會比月線晚一個多月。"
           "授權限制：韓國銀行著作權方針只允許「依公共資料法公布的提供對象公共資料」自由利用（須標出處），本統計是否在該清單內未能確認；"
           "TrendForce 是付費資料庫，數字只從公開媒體報導取得、授權不明。兩者都只畫換算後的倍數並逐筆標出處（Andy 2026-12-04 決定兩條都畫）。"
           + "HBM 單價另計（$/GB）：" + "、".join(f"{2025 + i} 年 {fmt(book.num(f'Mkt!{col(chr(67), i)}22'))}" for i in range(5)) + "。")
    C.append(dict(
        圖號="S3", 標題="記憶體價格是 2025Q1 的幾倍？和本庫路徑放在一起看", 原理類別="I", 屬性="最需追蹤", 圖型="line", 單位=u, 右軸單位="",
        讀數=f"{fmt(mb)} 倍", 讀數說明=(f"{b1['期間']} 韓國銀行晶片出口物價指數（含系統晶片）；媒體轉述的 {d1['期間']} 月合約價：DDR4 8Gb {fmt(md)} 倍、"
                                    f"NAND 128Gb MLC {fmt(mn)} 倍（都是舊世代單一規格，不代表整體記憶體）"),
        摘要=summ, 資料至=d1["期間"], 圖說=cap, 內頁錨點="#Path"))

    # S4 NVIDIA 季度實績對層級隱含值（A，最需追蹤）
    u = "US$B／季"
    s_act, s_lay = "NVIDIA 資料中心營收（公司季度實績）", "層級隱含全年值 ÷ 4"
    seeds = read_seed()
    for s in seeds:
        P.append(dict(圖號=s["圖號"], 序列=s["序列"], 期間=s["期間"], x=s["x"], 值=s["值"], 單位=s["單位"], 性質=s["性質"], 標記=s["標記"],
                      軸="", 畫法="柱", 標籤="是", 來源=f"{s['來源檔']}｜{s['工作表']}!{s['儲存格']}", 備註=s["備註"]))
    fyq = [("FY27", 2026, "D"), ("FY28", 2027, "E")]
    for fy, cy, c in fyq:
        for q in range(1, 5):
            x = round(cy + (3 * q + 1) / 12, 4)  # 會計季末：Q1＝4 月底、Q2＝7 月底、Q3＝10 月底、Q4＝次年 1 月底
            add("S4", s_lay, f"{fy}Q{q}", x, f"Recon!{c}88 ÷ 4", u, "基準", "Derived",
                f"build_trend 換算：Recon!{c}88（{cy} 日曆年層級隱含 NVIDIA 資料中心營收；R4 橋接 n3＝出貨年 NVIDIA 成本等值 GW × 每 GW 內容）"
                f"÷ 4，平均分攤、不含季節性。日曆年 {cy} 對 {fy} 四季，同 Recon F 節做法（Recon!D90 把 FY27 Q1＋Q2 當 2026 年的 6 個月）。"
                + ("2027 年 NVIDIA 顆數為自建估計（Coord!D36）。" if cy == 2027 else ""), draw="線", label=q == 1)
    acts = [p for p in P if p["圖號"] == "S4" and p["序列"] == s_act]
    la = max(acts, key=lambda p: p["x"])
    fy_ = la["期間"][:4]
    cum = [p for p in acts if p["期間"].startswith(fy_)]
    sum_a = sum(p["值"] for p in cum)
    sum_l = sum(val("S4", s_lay, p["期間"]) for p in cum)
    C.append(dict(
        圖號="S4", 標題="NVIDIA 實際營收跟得上本庫算出來的量嗎？", 原理類別="A", 屬性="最需追蹤", 圖型="line", 單位=u,
        讀數=f"{fmt(la['值'])} $B／季", 讀數說明=f"{la['期間']} 公司實績；層級隱含全年值 ÷ 4 為 {fmt(val('S4', s_lay, la['期間']))}",
        摘要=(f"柱是 NVIDIA 每季資料中心營收；虛線是本庫隱含全年值平分四季，成長年的前幾季本來就低於它。{fy_} 前 {len(cum)} 季實績合計 "
              f"{fmt(sum_a)}、虛線合計 {fmt(sum_l)} $B，實績是虛線的 {fmt(sum_a / sum_l * 100)}%。"),
        資料至="2026-11",
        圖說=(f"摘要的算式（都由 Trend 表的點重算）：{fy_} 實績合計＝{'＋'.join(fmt(p['值']) for p in cum)}＝{fmt(sum_a)}；"
              f"虛線合計＝{'＋'.join(fmt(val('S4', s_lay, p['期間'])) for p in cum)}＝{fmt(sum_l)}；比值＝{fmt(sum_a)} ÷ {fmt(sum_l)}＝{fmt(sum_a / sum_l * 100)}%，"
              f"差 {fmt(sum_l - sum_a)} $B。各季實績 ÷ 虛線：{'、'.join(p['期間'] + ' ' + fmt(p['值'] / val('S4', s_lay, p['期間']) * 100) + '%' for p in cum)}。"
              f"這個差距有多少來自季節性（全年值平分）、多少來自層級值偏高，本圖分不出來。柱是公司每季公布的資料中心營收，虛線是本庫隱含的全年值平均分成四季（不含季節性，成長年的前幾季會偏高）。"
              f"虛線在分界線左側的 FY27 Q1–Q3 也是層級值，不是實績。本庫的判定只算到 FY27 Q2（{book.v('Recon!D95')}）；FY27 Q3 取自 NVIDIA 個股模型，尚未滾入本庫。"),
        內頁錨點="#Recon"))

    # S5 市場金額（A，最重要）
    u = "US$B"
    hbm_ref, hbm_tag, hbm_lo, hbm_hi = book.in_tag("hbm_mkt25")
    hbm_row = book.in_row["hbm_mkt25"]
    for i, y in enumerate([2025] + YEARS):
        c = col("C", i)
        if y == 2025:  # 2025 年 HBM 市場是 In 頁輸入：市場規模估計，不是已公布實績 → 基準；In 頁有低／高就畫區間
            hn = (f"＝{book.in_note('hbm_mkt25')}。市場規模估計（Micron、Yole），非財報加總；標記照 In 頁標記欄抄，"
                  "但來源含賣方（Micron 為 HBM 供應商）")
            add("S5", "HBM 市場", str(y), y, f"Mkt!{c}23", u, "基準", hbm_tag, hn, **S5_R)
            if isinstance(hbm_lo, (int, float)) and isinstance(hbm_hi, (int, float)):
                add("S5", "HBM 市場", str(y), y, f"In!D{hbm_row}", u, "區間低", hbm_tag, "In 頁該列的低值；" + hn, **S5_R)
                add("S5", "HBM 市場", str(y), y, f"In!F{hbm_row}", u, "區間高", hbm_tag, "In 頁該列的高值；" + hn, **S5_R)
        else:
            pk = {2026: "hbm_p26", 2027: "hbm_p27", 2028: "hbm_p28_B", 2029: "hbm_p29_B"}[y]
            what = "單價輸入（$/GB）" if y == 2026 else "單價輸入是對前一年的年變動率（不是 $/GB；括號內的值與輸入區間都是年變動率）"
            add("S5", "HBM 市場", str(y), y, f"Mkt!{c}23", u, "基準", "Derived",
                f"＝出貨位元（Mkt!{c}20）× 單價（Mkt!{c}22）；{what}：" + book.in_note(pk), label=y in S5_LAB_SMALL, **S5_R)
        if y == 2025:
            add("S5", "晶圓前段設備（SEMI WFE）", str(y), y, f"Equip!{c}8", u, "基準", "Derived",
                f"由 2026 年新聞稿值與年增回推（Equip!A1）：{book.in_note('eq_s_wfe_26')}、{book.in_note('eq_g_wfe_26')}；活頁簿未標示為實績", **S5_R)
        elif y == 2026:
            add("S5", "晶圓前段設備（SEMI WFE）", str(y), y, f"Equip!{c}8", u, "基準", book.in_tag("eq_s_wfe_26")[1],
                f"{book.in_note('eq_s_wfe_26')}；SEMI 為設備商協會的預測", label=y in S5_LAB_SMALL, **S5_R)
        elif y <= 2028:
            add("S5", "晶圓前段設備（SEMI WFE）", str(y), y, f"Equip!{c}8", u, "基準", book.in_tag(f"eq_g_wfe_{y % 100}")[1],
                f"前一年 ×（1＋SEMI 年增）：{book.in_note(f'eq_g_wfe_{y % 100}')}", label=y in S5_LAB_SMALL, **S5_R)
        else:
            add("S5", "晶圓前段設備（SEMI WFE）", str(y), y, f"Equip!{c}8", u, "基準", "Derived",
                f"SEMI 沒有 2029 年預測，本庫外推：2028 ×（1＋{book.in_note('eq_g29')}）", label=y in S5_LAB_SMALL, **S5_R)
    for i, y in enumerate(YEARS):
        add("S5", "AI IT 資本支出", str(y), y, f"Deploy!{col('C', i)}5", u, "基準", "Derived",
            f"＝Σ 平台顆數 × 每顆 IT 資本支出（In 頁 M9；NVIDIA 世代取自 Tokenomics，其餘 Assumed）× 基準係數（Coord!{col('C', i)}38）",
            label=True, **S5_L)
        add("S5", "GPU／ASIC 晶片金額", str(y), y, f"Recon!{col('D', i)}41", u, "基準", "Derived",
            f"＝Σ 平台基準顆數 × 每顆金額（Recon D1 節；Recon!{col('D', i)}33:{col('D', i)}40）", label=True, **S5_L)
    C.append(dict(
        圖號="S5", 標題="這些量換成錢有多大？", 原理類別="A", 屬性="最重要", 圖型="line", 單位=u, 右軸單位=u,
        讀數=f"{fmt(val('S5', 'AI IT 資本支出', '2026'))} $B", 讀數說明="2026 年 AI IT 資本支出（本庫基準）",
        摘要=(f"柱（左軸）是 AI IT 資本支出與 GPU／ASIC 晶片金額：2026 年 {fmt(val('S5', 'AI IT 資本支出', '2026'))}、"
              f"{fmt(val('S5', 'GPU／ASIC 晶片金額', '2026'))} $B，這兩項 2028 到 2029 年幾乎持平。線（右軸，刻度較小）是 HBM 市場與晶圓前段設備。全是估計或預測，沒有實績。"),
        資料至=asof,
        圖說=("左右軸都是 US$B，但刻度不同：柱看左軸，線看右軸，線與柱不能比高低。"
              f"兩個柱 2028 到 2029 年持平，是基準係數由 {fmt(book.num('Coord!E38'))} 降到 {fmt(book.num('Coord!F38'))} 的結果（係數仍在三層對帳中）；HBM 市場與晶圓前段設備同期仍在增加。"
              + (f"2025 年 HBM 市場的輸入區間是 {fmt(hbm_lo)}～{fmt(hbm_hi)}（基準 {fmt(val('S5', 'HBM 市場', '2025'))}），區間很窄，圖上幾乎看不出來。"
                 if isinstance(hbm_lo, (int, float)) and isinstance(hbm_hi, (int, float)) else "")
              + "本圖全部是估計或預測，沒有實績點：年度金額＝顆數 × 單價或每顆內容，2025 年 HBM 市場是市場規模估計；"
              "晶圓前段設備是 SEMI（設備商協會）的預測、不只 AI，2025 年由 2026 年預測回推、2029 年為本庫外推。單價與每顆內容多為假設，未畫區間。"
              f"每 GW IT 資本支出 {fmt(book.num('Deploy!C6'))}→{fmt(book.num('Deploy!F6'))} $B（2026→2029）；組裝、電源、液冷、PCB 市場見各分頁。"),
        內頁錨點="#Deploy"))
    for c_ in C:
        c_.setdefault("右軸單位", "")
        if len(c_["摘要"]) > 120:
            raise SystemExit(f"{c_['圖號']} 摘要 {len(c_['摘要'])} 字，上限 120")
        if re.search(r"[A-Za-z_]+![A-Z]{1,3}[0-9]+", c_["摘要"]):
            raise SystemExit(f"{c_['圖號']} 摘要含儲存格位址")
    return ver, C, P


S1_BAR = "堆疊柱"          # S1 的 GPU／ASIC 畫法
S5_LAB_SMALL = (2026, 2029)  # S5 右軸兩條線（HBM、WFE）標這幾年
S5_L = dict(axis="左", draw="柱")   # 年度金額是流量：AI IT 資本支出與晶片金額畫並排柱
S5_R = dict(axis="右", draw="線")   # HBM、WFE 量級小很多，放右軸


def month_base(key, fn):
    """月序列的換算基期：2025 年 1–3 月三個月原值的平均（與本庫 Path 頁的 2025Q1＝1 對齊）；缺任何一個月即停。"""
    vals = [data_value(f"{DATA_REL}/{fn}", key, m) for m in ("2025-01", "2025-02", "2025-03")]
    if any(v is None for v in vals):
        raise SystemExit(f"{key}：2025 年 1–3 月有缺值，無法換算成 2025Q1＝1")
    return sum(vals) / 3


# ── 外部月資料（trend/data/*.csv）────────────────────────────────

_mcache = {}


def read_monthly():
    """回傳 {序列鍵: [列…]}（依期間排序）；值欄空白＝缺月（值為 None，不內插）。每列必有出處網址（缺月除外）。"""
    if _mcache:
        return _mcache
    for fn in (BOK_CSV, TF_CSV):
        with open(os.path.join(DATA, fn), encoding="utf-8-sig", newline="") as f:
            for n, r in enumerate(csv.DictReader(f), 2):
                if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", r["期間"] or ""):
                    raise SystemExit(f"{fn} 第 {n} 列：期間須為 YYYY-MM")
                raw = (r["值"] or "").strip()
                r["值"] = float(raw) if raw else None
                if r["值"] is not None and not (r.get("出處網址") or "").startswith("https://"):
                    raise SystemExit(f"{fn} 第 {n} 列：有值但缺出處網址")
                r["_檔"] = fn
                _mcache.setdefault(r["序列鍵"], []).append(r)
    for k, rows in _mcache.items():
        rows.sort(key=lambda r: r["期間"])
        if len({r["期間"] for r in rows}) != len(rows):
            raise SystemExit(f"{k}：期間重複")
    return _mcache


def data_value(rel, key, per):
    fn = os.path.basename(rel)
    if rel != f"{DATA_REL}/{fn}" or fn not in (BOK_CSV, TF_CSV):
        raise ValueError(f"不認得的資料檔 {rel}")
    for r in read_monthly().get(key, []):
        if r["期間"] == per and r["_檔"] == fn:
            return r["值"]
    raise ValueError(f"{fn} 找不到 {key}／{per}")


# ── 實績種子檔 ───────────────────────────────────────────────

SEED_COLS = ["圖號", "序列", "期間", "x", "值", "單位", "性質", "標記", "來源檔", "工作表", "儲存格", "備註"]
_ext = {}


def ext_value(relpath, sheet, cell):
    """repo 內其他模型檔的重算值。"""
    if relpath not in _ext:
        p = os.path.join(ROOT, relpath)
        if not os.path.isfile(p):
            raise SystemExit(f"來源檔不存在：{relpath}")
        _ext[relpath] = openpyxl.load_workbook(p, data_only=True)
    return _ext[relpath][sheet][cell].value


def read_seed():
    rows = []
    with open(SEED, encoding="utf-8-sig", newline="") as f:
        for n, r in enumerate(csv.DictReader(f), 2):
            for k in SEED_COLS:
                if k != "備註" and not (r.get(k) or "").strip():
                    raise SystemExit(f"seed_actuals.csv 第 {n} 列缺「{k}」（每列必有來源檔、工作表、儲存格）")
            r["x"], r["值"] = float(r["x"]), float(r["值"])
            src = ext_value(r["來源檔"], r["工作表"], r["儲存格"])
            if not isinstance(src, (int, float)) or abs(src - r["值"]) > 1e-9:
                raise SystemExit(f"seed_actuals.csv 第 {n} 列：值 {r['值']} 與 {r['來源檔']} {r['工作表']}!{r['儲存格']}＝{src!r} 不符")
            rows.append(r)
    return rows


# ── 逐點對回 ─────────────────────────────────────────────────

def verify(path: str) -> int:
    t = load_trend(path)
    base = str(t["meta"].get("基準活頁簿") or "")
    cur = open(os.path.join(MODEL, "CURRENT"), encoding="utf-8").read().strip()
    bad, n_base, n_ext, n_data = [], 0, 0, 0
    if base != cur:
        bad.append(f"趨勢活頁簿的基準活頁簿是 {base}，現行基準是 {cur}：基準已升版，須重產")
    bp = os.path.join(MODEL, base)
    if not os.path.isfile(bp):
        print(f"ERROR 找不到基準活頁簿 {base}")
        return 1
    book = Book(bp)
    for c in t["charts"]:
        for p in c["points"]:
            tagp = f"{c['圖號']}／{p['序列']}／{p['期間']}"
            src = str(p["來源"] or "")
            try:
                if src.split("｜")[0].endswith(".csv"):
                    rel, key, per, op = src.split("｜")
                    if per[2:] != str(p["期間"]):  # 圖上月份寫成 YY-MM
                        raise ValueError(f"來源期間 {per} 與該點期間 {p['期間']} 不同")
                    if op != "÷2025Q1平均":
                        raise ValueError(f"不認得的換算 {op}")
                    want = data_value(rel, key, per) / month_base(key, os.path.basename(rel))
                    n_data += 1
                elif "｜" in src:
                    rel, ref = src.split("｜", 1)
                    sheet, cell = ref.split("!")
                    want = ext_value(rel, sheet, cell)
                    n_ext += 1
                else:
                    want = evaluate(src, book)
                    n_base += 1
            except SystemExit as ex:
                bad.append(f"{tagp}：{ex}")
                continue
            except Exception as ex:
                bad.append(f"{tagp}：來源 {src!r} 無法對回（{ex}）")
                continue
            if not isinstance(want, (int, float)) or not isinstance(p["值"], (int, float)) or abs(want - p["值"]) > 1e-9 * max(1.0, abs(want)):
                bad.append(f"{tagp}：趨勢活頁簿 {p['值']!r} ≠ 來源 {src}＝{want!r}")
    for b in bad:
        print("ERROR", b)
    print(f"build_trend --verify：{os.path.basename(path)}｜對回基準活頁簿 {n_base} 點（{base}）｜對回其他模型檔 {n_ext} 點｜對回 trend/data 月資料 {n_data} 點｜不符 {len(bad)}")
    return 1 if bad else 0


def main():
    ap = argparse.ArgumentParser(description="Siliconomics 趨勢活頁簿")
    ap.add_argument("--verify", nargs="?", const="", default=None, metavar="趨勢活頁簿")
    ap.add_argument("--date", default=dt.date.today().strftime("%Y%m%d"))
    ap.add_argument("--seq", type=int, default=1)
    ap.add_argument("--out")
    a = ap.parse_args()
    if a.verify is not None:
        path = a.verify or os.path.join(HERE, open(os.path.join(HERE, "CURRENT"), encoding="utf-8").read().strip())
        sys.exit(verify(path))
    cur = open(os.path.join(MODEL, "CURRENT"), encoding="utf-8").read().strip()
    book = Book(os.path.join(MODEL, cur))
    ver, charts, points = build(book)
    out = a.out or os.path.join(HERE, f"{a.date}_Siliconomics_Trend_{ver}-t{a.seq}.xlsx")
    write_trend_xlsx(out, "Siliconomics", cur, charts, points, notes=[
        "來源欄寫成可重算的式子（工作表!儲存格；÷ 4＝年度值平均分成四季；（…＋…）× 係數＝加總後乘基準係數），指基準活頁簿；"
        "「檔案路徑｜工作表!儲存格」＝repo 內其他模型檔；「siliconomics/trend/data/<檔>.csv｜序列鍵｜期間」＝外部月資料（該列有出處網址）。"
        "siliconomics/trend/build_trend.py --verify 逐點對回。",
        "色帶只有 S5 的 2025 年 HBM 市場（直接等於 In 頁輸入）：基準活頁簿的低／高區間只在輸入層（In 頁 D、F 欄），沒有輸出層的低／高值；承重輸入的標記與區間寫在各點備註。",
        "S3 四種序列同軸，單位＝2025Q1＝1 的倍數：韓國銀行積體電路出口物價指數（官方統計，性質實績；含系統晶片）與 TrendForce 月均固定交易價（媒體轉述，性質參照）"
        "＝當月原值 ÷ 2025 年 1–3 月平均（換算後標 Derived；原值的標記——韓國銀行 Verified、TrendForce Interested-party——與算式、原值寫在各點備註）；本庫季度路徑整條標基準："
        "活頁簿沒有標示哪幾季是實績，且指數為逐季連乘。S4 的 FY27 Q3 實績取自 NVIDIA 個股模型，基準活頁簿的 Recon F 節只算到 FY27 Q2。"
        "S5 的 2025 年 HBM 市場是市場規模估計（標基準並畫 In 頁的低／高），不是實績。",
    ])
    if not a.out:
        open(os.path.join(HERE, "CURRENT"), "w", encoding="utf-8").write(os.path.basename(out) + "\n")
    by = {}
    for p in points:
        by.setdefault((p["圖號"], p["序列"], p["性質"]), 0)
        by[(p["圖號"], p["序列"], p["性質"])] += 1
    for (cid, s, k), n in by.items():
        print(f"  {cid}｜{s}｜{k} {n} 點")
    print(f"{out}（{len(charts)} 張圖、{len(points)} 點；基準 {cur}）")


if __name__ == "__main__":
    main()
