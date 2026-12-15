#!/usr/bin/env python3
"""Siliconomics 趨勢活頁簿產生器（網頁開頭趨勢帶的唯一資料來源）。

規格：docs/plan/nomics趨勢圖規格.md v2.0（五張圖＋五張表＋導讀；表上每個數字格登錄於 Trend_TableCells，--verify 逐格對回）與 v1.1（一張圖一列、摘要三行＋詳細說明折疊、雙軸、柱上標數字、價格類用月頻）；同時適用 docs/plan/高不確定性預估工作原則.md（實績與本庫基準分開畫）。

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
from trend_svg import COL_SEP, fmt, load_trend  # noqa: E402
from trend_xlsx import write_trend_xlsx  # noqa: E402

REF = re.compile(r"([A-Za-z_][A-Za-z0-9_]*)!([A-Z]{1,3}[0-9]+)")
EXPR_OK = re.compile(r"^[0-9A-Za-z_!＋－×÷（） .]+$")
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
    py = py.replace("＋", "+").replace("－", "-").replace("×", "*").replace("÷", "/").replace("（", "(").replace("）", ")")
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


# ── v2.0 五張表（Trend_Tables、Trend_TableRows；每個數字格另登錄於 Trend_TableCells）──────────────

TAG_ORDER = ["Verified", "Interested-party", "Analogy", "Assumed", "Derived"]
CELL_COLS = ["表號", "列序", "欄", "值", "來源"]
SUMMARY_MAX = 120


def tags_of(*texts) -> list[str]:
    """從 In 頁標記欄等原文抽出五種標記（依 TAG_ORDER 排序、去重）。"""
    s = " ".join(str(t or "") for t in texts)
    return [t for t in TAG_ORDER if t in s]


def eval_any(src: str, book: Book) -> float:
    """表格數字格的來源式：「repo 內檔案路徑｜工作表!儲存格」＝其他模型檔；其餘＝基準活頁簿的式子（evaluate）。"""
    if "｜" in src:
        rel, ref = src.split("｜", 1)
        sheet, cell = ref.split("!")
        v = ext_value(rel, sheet, cell)
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            raise ValueError(f"{src} 不是數字：{v!r}")
        return float(v)
    return evaluate(src, book)


def is_plain(src: str) -> bool:
    """直接抄一格（不是算式）。"""
    return bool(re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*![A-Z]{1,3}[0-9]+", src)) or ("｜" in src and "!" in src.split("｜", 1)[1])


def build_tables(book: Book, C: list[dict], P: list[dict], asof: str):
    tables, trows, tcells = [], [], []

    def N(expr):  # 數字格
        return {"v": eval_any(expr, book), "src": expr}

    def trow(tid, cells, tags, note="", hl=False, extra_src=""):
        n = len([r for r in trows if r["表號"] == tid]) + 1
        tg = [t for t in TAG_ORDER if t in tags]
        refs = []
        for i, c in enumerate(cells, 1):
            if isinstance(c, dict):
                if not is_plain(c["src"]) and "Derived" not in tg:
                    tg.append("Derived")
                tcells.append({"表號": tid, "列序": n, "欄": i, "值": c["v"], "來源": c["src"]})
                found = [c["src"]] if "｜" in c["src"] else [f"{a}!{b}" for a, b in REF.findall(c["src"])]
                for r_ in found:
                    if r_ not in refs:
                        refs.append(r_)
        tg = [t for t in TAG_ORDER if t in tg]
        base_refs = [r_ for r_ in refs if "｜" not in r_]
        ext_refs = [r_ for r_ in refs if "｜" in r_]
        src = "；".join(x for x in ([f"{book.name} " + "、".join(base_refs)] if base_refs else []) + ext_refs + ([extra_src] if extra_src else []))
        d = {"表號": tid, "列序": n, "強調": "是" if hl else "", "標記": "、".join(tg), "來源": src, "備註": note}
        for i, c in enumerate(cells, 1):
            d[f"欄{i}"] = c["v"] if isinstance(c, dict) else c
        trows.append(d)
        return d

    def cv(tid, label, i):  # 取表上某列某欄的值（摘要、導讀用）
        for r in trows:
            if r["表號"] == tid and r["欄1"] == label:
                return r[f"欄{i}"]
        raise KeyError((tid, label, i))

    def pv(cid, series, period):
        for p in P:
            if (p["圖號"], p["序列"], p["期間"]) == (cid, series, period):
                return p["值"]
        raise KeyError((cid, series, period))

    # 平台：Units 列、Recon D1 列、In 鍵
    PLAT = [("NVIDIA Blackwell", 4, 33, "bw"), ("NVIDIA Rubin", 5, 34, "rb"), ("NVIDIA Rubin Ultra", 6, 35, "ru"), ("NVIDIA Hopper", 7, 36, "hp"),
            ("AMD Instinct", 8, 37, "amd"), ("Google TPU", 9, 38, "tpu"), ("AWS Trainium", 10, 39, "trn"), ("其他 ASIC（MTIA、Maia 等）", 11, 40, "oth")]
    for i, (_, ur, rr, _k) in enumerate(PLAT):
        if not str(book.v(f"Recon!A{rr}")).strip().startswith("平台金額") or book.v(f"Units!B{ur}") != _k:
            raise SystemExit(f"Units 第 {ur} 列或 Recon 第 {rr} 列已不是 {_k}，請更新表1 的列位")

    # 表1 拆解：晶片金額＝顆數 × 每顆金額（各平台）
    t = "表1"
    for name, ur, rr, k in PLAT:
        tg = tags_of(*(book.in_tag(f"u_{k}_{y}")[1] for y in (26, 27, 28)))
        cnt = [N(f"Units!{c}{ur} × Coord!{c}38") for c in ("C", "D", "E")]
        per = N(f"Recon!E{rr} ÷ （Units!D{ur} × Coord!D38）") if cnt[1]["v"] > 0 else "—"
        trow(t, [name] + cnt + [per, N(f"Recon!E{rr}"), N(f"Recon!F{rr}")], tg,
             note=("顆數＝Units 頁原始顆數 × 該年基準係數（Coord 第 38 列；2026–27 為 1）；每顆金額＝2027 晶片金額（US$B）÷ 2027 基準顆數（百萬顆）＝千美元／顆。"
                   f"顆數輸入標記：{'、'.join(tg)}"
                   + ("；NVIDIA 金額為 NVIDIA 認列口徑（含自賣網通與軟體，In 頁 M28b）" if name.startswith("NVIDIA") and k in ("bw", "rb") else "")))
    trow(t, ["合計（本庫基準）", N("Units!C13"), N("Units!D13"), N("Units!E13"), N("Recon!E41 ÷ Units!D13"), N("Recon!E41"), N("Recon!F41")],
         ["Derived"], note="合計顆數＝Units 第 13 列（本庫基準）；平均每顆金額＝市場值 ÷ 合計顆數（千美元／顆）；市場值＝Recon 第 41 列", hl=True)
    for c_, y in (("C", 2026), ("D", 2027), ("E", 2028)):
        s_ = sum(r[f"欄{('C', 'D', 'E').index(c_) + 2}"] for r in trows if r["表號"] == t and r["列序"] <= len(PLAT))
        if abs(s_ - book.num(f"Units!{c_}13")) > 1e-6:
            raise SystemExit(f"表1 {y}：各平台基準顆數加總 {s_} ≠ Units!{c_}13")
    rb_per, tpu_per = cv(t, "NVIDIA Rubin", 5), cv(t, "Google TPU", 5)
    tot27, tot28 = cv(t, "合計（本庫基準）", 6), cv(t, "合計（本庫基準）", 7)
    s1 = (f"晶片金額＝顆數 × 每顆金額。2027 年每顆金額：NVIDIA Rubin 約 {fmt(rb_per)}、Google TPU 約 {fmt(tpu_per)} 千美元，"
          f"所以 ASIC 顆數多、金額少。合計 2027 年 {fmt(tot27)}、2028 年 {fmt(tot28)} US$B。")
    tables.append({"表號": t, "標題": "各平台一年出多少顆、每顆多少錢？", "原理類別": "A", "屬性": "最重要", "摘要": s1,
                   "欄名": COL_SEP.join(["平台", "2026 顆數（百萬）", "2027 顆數（百萬）", "2028 顆數（百萬）", "2027 每顆金額（千美元）", "2027 晶片金額（US$B）", "2028 晶片金額（US$B）"]),
                   "資料至": asof,
                   "圖說": ("拆解恆等式：平台晶片金額＝本庫基準顆數 × 每顆金額（Recon 頁 D1 節）。表上的「每顆金額」由 build_trend 以 2027 晶片金額 ÷ 2027 基準顆數反推（Derived），"
                          "不是另一個輸入；NVIDIA Blackwell、Rubin 用 NVIDIA 認列口徑（含 NVIDIA 自賣網通與軟體），ASIC 是晶片本身的金額，兩者口徑不同，每顆金額不能直接比較成本或效能。"
                          f"顆數是封裝數；2027 年 NVIDIA 顆數為自建估計（{book.v('Coord!D36')}）；2028 年本庫基準＝原始顆數 × 基準係數 {fmt(book.num('Coord!E38'))}，係數仍在三層對帳中。"
                          "Hopper 2027 年起為 0，不計每顆金額。活頁簿沒有金額的低／高值，未列區間。"),
                   "內頁錨點": "#Recon"})

    # 表2 並列比較：晶片金額由誰拿走（Recon D1 已建模個股＋殘差＝市場值）
    t = "表2"
    VEND = [("NVIDIA", 42), ("AMD", 43), ("Broadcom（ASIC）", 44), ("Marvell（ASIC）", 45), ("聯發科（ASIC）", 46), ("世芯（ASIC）", 47),
            ("其他（未建模；殘差）", 50)]
    for name, r in VEND:
        lab = str(book.v(f"Recon!A{r}"))
        if not (("殘差" in lab) if "殘差" in name else (name.split("（")[0] in lab)):
            raise SystemExit(f"Recon 第 {r} 列已不是 {name}（{lab}），請更新表2 的列位")
        note = str(book.v(f"Recon!B{r}") or "").strip()
        trow(t, [name] + [N(f"Recon!{c}{r}") for c in ("D", "E", "F", "G")] + [N(f"Recon!E{r} ÷ Recon!E41 × 100")], ["Derived"],
             note=("2027 占比＝該列 2027 金額 ÷ 市場值 × 100。" + note).strip(), hl=name == "NVIDIA")
    trow(t, ["合計（市場值）"] + [N(f"Recon!{c}41") for c in ("D", "E", "F", "G")] + [N("Recon!E41 ÷ Recon!E41 × 100")], ["Derived"],
         note="＝已建模個股加總＋殘差（Recon 第 53 列檢查為 0）")
    nv27, avgo27 = cv(t, "NVIDIA", 6), cv(t, "Broadcom（ASIC）", 6)
    if not nv27 > avgo27 > max(cv(t, n_, 6) for n_, _ in VEND[3:6]):
        raise SystemExit("表2：2027 占比的大小順序已變（原：NVIDIA > Broadcom > 其他 ASIC 夥伴），請更新摘要")
    s2 = (f"2027 年晶片金額 {fmt(cv(t, '合計（市場值）', 3))} US$B，NVIDIA 占 {fmt(nv27)}%，Broadcom 占 {fmt(avgo27)}%，"
          f"其餘 ASIC 夥伴各不到 {fmt(math_ceil(max(cv(t, n_, 6) for n_, _ in VEND[3:6])))}%。全是本庫估計，沒有實績。")
    tables.append({"表號": t, "標題": "GPU／ASIC 晶片金額由誰拿走？", "原理類別": "I", "屬性": "最重要", "摘要": s2,
                   "欄名": COL_SEP.join(["公司", "2026（US$B）", "2027（US$B）", "2028（US$B）", "2029（US$B）", "2027 占比（%）"]),
                   "資料至": asof,
                   "圖說": ("Recon 頁 D1 節：市場值＝Σ 平台基準顆數 × 每顆金額；已建模個股加總＋殘差＝市場值。NVIDIA、AMD 是自家平台金額；"
                          "Broadcom、Marvell、聯發科、世芯＝ASIC 設計服務份額（In 頁 M7，顆數口徑）× 基準顆數 × 夥伴每顆營收規格，是本庫推得，不是公司揭露。"
                          "創意在份額表沒有列，歸入殘差。殘差含客戶自研、華為昇騰與其他夥伴，以及夥伴規格與每顆金額之間的差（可為負）。"
                          f"2026 年由下往上的公司實績對帳狀態：{book.v('Recon!D81')}（主讀數 {fmt(book.num('Recon!D77'))}；見表5 與 S4）。"),
                   "內頁錨點": "#Recon"})

    # 表3 瓶頸：CoWoS、HBM、ABF 各年需求與供給
    t = "表3"
    Y4 = ("C", "D", "E", "F")
    rows3 = [
        ("CoWoS 需求", "千片", "Cap", 14, False, "Cap 第 14 列：各平台基準顆數 ÷ 每片封裝數＋其他用途"),
        ("CoWoS 可用產能", "千片", "Cap", 15, False, "台積電年底月產能（前後兩年平均）× 12 ×（1＋委外）；2026–28 年底產能為券商數字（Interested-party），2029 Assumed"),
        ("CoWoS 需求 ÷ 產能", "倍", "Cap", 16, True, "超過 1 才是瓶頸"),
        ("HBM 需求", "EB", "Cap", 19, False, "毛額、本庫基準（Mkt 頁）"),
        ("HBM 位元供給", "EB", "Cap", 20, False, "2026＝本庫自己的需求（設定），2027 起＝前一年 ×（1＋供給成長）"),
        ("HBM 需求 ÷ 供給", "倍", "Cap", 21, True, "超過 1 才是瓶頸；2026 等於 1 是設定"),
        ("ABF 需求指數", "2026＝1", "ABF", 13, False, "加速器、其他 AI、非 AI 三項加權"),
        ("ABF 有效供給指數", "2026＝1", "ABF", 28, False, "載板產能加權與味之素 ABF 膜上限取小"),
    ]
    for name, unit, sh, r, hl, note in rows3:
        trow(t, [name, unit] + [N(f"{sh}!{c}{r}") for c in Y4], ["Derived"], note=f"{sh} 第 {r} 列。{note}", hl=hl)
    trow(t, ["ABF 供需缺口（本庫）", "%"] + [N(f"ABF!{c}31 × 100") for c in Y4], ["Derived"],
         note="ABF 第 31 列 × 100；缺口 ÷ 供給，2026 年以外部缺口校準；正值＝短缺", hl=True)
    gr = [book.in_row[f"abf_gap_{y}"] for y in (26, 27, 28)]
    trow(t, ["ABF 供需缺口（外部兩來源中點）", "%"] + [N(f"In!E{r} × 100") for r in gr] + ["—"],
         tags_of(*(book.in_tag(f"abf_gap_{y}")[1] for y in (26, 27, 28))) + ["Interested-party"],
         note=("In 頁 abf_gap_26／27／28 × 100（兩來源中點：永豐、Tom's Hardware）；區間 " +
               "、".join(f"{2000 + y} 年 {fmt(book.in_tag(f'abf_gap_{y}')[2] * 100)}～{fmt(book.in_tag(f'abf_gap_{y}')[3] * 100)}%" for y in (26, 27, 28)) +
               "；外部沒有 2029 年值"))
    cw27, hb27 = cv(t, "CoWoS 需求 ÷ 產能", 4), cv(t, "HBM 需求 ÷ 供給", 4)
    ab27, ex27 = cv(t, "ABF 供需缺口（本庫）", 4), cv(t, "ABF 供需缺口（外部兩來源中點）", 4)
    if not (cw27 < 1 and hb27 < 1 and ex27 > ab27):
        raise SystemExit("表3：2027 年 CoWoS／HBM 比值已達 1 或 ABF 本庫缺口已不低於外部，請更新摘要")
    s3 = (f"本庫算出 2027 年 CoWoS 需求 ÷ 產能 {fmt(cw27)}、HBM {fmt(hb27)}，都低於 1。ABF 缺口本庫 {fmt(ab27)}%，"
          f"外部估計 {fmt(ex27)}%，兩者差很多，尚未對帳。")
    tables.append({"表號": t, "標題": "CoWoS、HBM、ABF 各年供給跟得上需求嗎？", "原理類別": "P", "屬性": "最需追蹤", "摘要": s3,
                   "欄名": COL_SEP.join(["項目", "單位", "2026", "2027", "2028", "2029"]), "資料至": asof,
                   "圖說": ("CoWoS 與 HBM 的比值同 S2（Cap 頁）；比值低於 1 表示本庫的需求在供給之內，不表示實際沒有缺貨：本庫 HBM 出貨已取 MIN(需求, 供給)，"
                          "顆數另有 HBM 截頂機制，比值本來就不易超過 1；2026 年 HBM 供給取本庫自己的需求，等於 1 是設定。"
                          "ABF 本庫缺口＝需求指數 ÷ 有效供給指數推得（2026 年以外部缺口校準），外部缺口是兩個來源的中點（Derived；來源含券商與媒體），"
                          "2027–28 年本庫值遠低於外部，原因（需求口徑、產能指數或膜上限）尚未診斷。"
                          f"2027 年 HBM 供給成長的輸入區間 {fmt(book.in_tag('hbm_sup27')[2] * 100)}%～{fmt(book.in_tag('hbm_sup27')[3] * 100)}%（見表5）；活頁簿沒有比值的低／高值。"),
                   "內頁錨點": "#Cap"})

    # 表4 每 GW 金額：市場 ÷ 本庫基準部署 GW（成本等值、出貨年）
    t = "表4"
    rows4 = [
        ("AI IT 資本支出（全部）", "Deploy", ("C", "D", "F"), 5, "Deploy 第 5 列；每 GW＝Deploy 第 6 列"),
        ("GPU／ASIC 晶片", "Recon", ("D", "E", "G"), 41, "Recon 第 41 列（表1、表2 的市場值）"),
        ("HBM", "Mkt", ("D", "E", "G"), 23, "Mkt 第 23 列＝出貨位元 × 單價"),
        ("AI 伺服器組裝（ODM 價）", "Rack", ("C", "D", "F"), 6, "Rack 第 6 列＝部署 GW × 每 GW ODM 整櫃價值；含上方晶片與記憶體的轉手金額"),
        ("AI 電源", "Rack", ("C", "D", "F"), 17, "Rack 第 17 列＝部署 GW × 每 kW 電源內容"),
        ("AI 液冷", "Rack", ("C", "D", "F"), 24, "Rack 第 24 列＝部署 GW × 每 GW 液冷內容 × 液冷滲透率"),
        ("AI 高速 PCB", "PGW", ("C", "D", "F"), 9, "PGW 第 9 列＝部署 GW × 每 GW PCB（不含價格指數）"),
        ("AI 高速 CCL", "PGW", ("C", "D", "F"), 16, "PGW 第 16 列＝部署 GW × 每 GW CCL（不含價格指數）"),
    ]
    GW = ("C", "D", "F")  # Deploy 第 7 列：2026、2027、2029
    for name, sh, cs, r, note in rows4:
        a, b, z = cs
        trow(t, [name, N(f"{sh}!{a}{r} ÷ Deploy!C7 × 1000"), N(f"{sh}!{b}{r} ÷ Deploy!D7 × 1000"), N(f"{sh}!{z}{r} ÷ Deploy!F7 × 1000"),
                 N(f"（{sh}!{z}{r} ÷ Deploy!F7） ÷ （{sh}!{a}{r} ÷ Deploy!C7） × 100 － 100"), N(f"{sh}!{a}{r}"), N(f"{sh}!{z}{r}")],
             ["Derived"],
             note=f"每 GW 金額＝市場 ÷ 本庫基準部署 GW（Deploy 第 7 列）× 1000（US$M／GW）；變化＝2029 每 GW ÷ 2026 每 GW × 100 − 100。{note}",
             hl=name.startswith("AI IT"))
    chg = {r["欄1"]: r["欄5"] for r in trows if r["表號"] == t}
    gw26, gw29 = book.num("Deploy!C7"), book.num("Deploy!F7")
    short = [("GPU／ASIC 晶片", "晶片"), ("HBM", "HBM"), ("AI 電源", "電源"), ("AI 液冷", "液冷"), ("AI 高速 PCB", "PCB"), ("AI 伺服器組裝（ODM 價）", "ODM 組裝")]
    sg = lambda v: ("+" if v >= 0 else "") + fmt(v)  # noqa: E731
    s4 = ("2026→2029 每 GW 金額：" + "、".join(f"{b} {sg(chg[a])}%" for a, b in short) +
          f"。同期部署 GW 由 {fmt(gw26)} 增到 {fmt(gw29)}。")
    tables.append({"表號": t, "標題": "每 GW 裡各項值多少錢？2026 到 2029 怎麼變？", "原理類別": "P", "屬性": "最重要", "摘要": s4,
                   "欄名": COL_SEP.join(["項目", "每 GW 2026（US$M）", "每 GW 2027（US$M）", "每 GW 2029（US$M）", "每 GW 變化 2026→2029（%）", "2026 市場（US$B）", "2029 市場（US$B）"]),
                   "資料至": asof,
                   "圖說": ("每 GW 金額＝該市場 ÷ 本庫基準部署 GW（成本等值、出貨年；Deploy 第 7 列）× 1000，由 build_trend 換算（Derived），各項用同一個分母，方便並列。"
                          "各項彼此重疊（AI IT 資本支出包含其餘各項；伺服器組裝的 ODM 價含晶片與記憶體轉手），不能相加。"
                          "讀法：每 GW 金額上升的項目，市場成長快於部署 GW；持平的項目，市場只隨部署 GW 走。"
                          "限制：本庫各市場都是「部署 GW（或顆數）× 每單位內容」，部署 GW 若下修，本庫各項會依同一比例下修；"
                          "電力受限時哪些零件比較抗跌，本表不能檢驗，只列出各項每 GW 金額的走勢。每 GW 內容多為假設或券商數字，未列區間。"),
                   "內頁錨點": "#Deploy"})

    # 表5 承重輸入與追蹤清單
    t = "表5"
    nv_last = max((p for p in P if p["圖號"] == "S4" and p["性質"] == "實績"), key=lambda p: p["x"])
    nv_src = nv_last["來源"]  # 檔案路徑｜工作表!儲存格
    trow(t, [f"NVIDIA 資料中心營收 {nv_last['期間']}", "US$B／季", N("Recon!D88 ÷ 4"), "—", "—", N(nv_src),
             "FY27 Q4（2026-11～2027-01）財報，慣例在 2 月下旬"],
         ["Verified", "Derived"],
         note=f"本庫值＝層級隱含 2026 日曆年 NVIDIA 資料中心營收 ÷ 4（同 S4 虛線）；最新實績＝NVIDIA 個股模型 Q 頁（公司 8-K；同 S4 柱）")
    trow(t, ["Broadcom XPU 營收 FY26 Q3", "US$B／季", N("Recon!D44 ÷ 4"), "—", "—", N("Recon!D60 × Recon!D58"),
             "FY26 Q4（季度截至 11 月初）財報，慣例在 12 月中；本庫尚未滾入"],
         ["Verified", "Interested-party", "Derived"],
         note=f"本庫值＝層級 Broadcom 2026 年 ASIC 金額 ÷ 4；最新實績＝AI 半導體營收 × XPU 比例（Recon 第 60、58 列；XPU 比例 {fmt(book.num('Recon!D58'))} 為法說口述的二手數字）")
    nvk = [book.in_row[f"u_{k}_27"] for k in ("bw", "rb", "ru")]
    trow(t, ["2027 年 NVIDIA 加速器顆數", "百萬顆", N("（Units!D4＋Units!D5＋Units!D6） × Coord!D38"),
             N("＋".join(f"In!D{r}" for r in nvk)), N("＋".join(f"In!F{r}" for r in nvk)), "—", "本庫註記：2027 年 2 月重估"],
         tags_of(*(book.in_tag(f"u_{k}_27")[1] for k in ("bw", "rb", "ru"))),
         note="Blackwell＋Rubin＋Rubin Ultra（Hopper 2027＝0）；區間＝In 頁三列低／高相加（自建估計，決策 S56）", hl=True)
    for key, name, unit, mult, nxt, note in (
            ("cw_capend27", "2027 年底 CoWoS 月產能", "千片／月", False, "台積電法說（慣例 1 月中）",
             "In 頁只有基準、沒有區間；來源：" + str(book.v(f"In!H{book.in_row['cw_capend27']}"))),
            ("hbm_sup27", "2027 年 HBM 位元供給成長", "%", True, "SK 海力士、三星、美光季報（1 月下旬起）", "本庫自算；"
             + str(book.v(f"In!J{book.in_row['hbm_sup27']}") or "")),
            ("hbm_p27", "2027 年 HBM 單價變動", "%", True, "同上；年約議價消息", "來源：" + str(book.v(f"In!H{book.in_row['hbm_p27']}"))),
            ("hbm_p28_B", "2028 年 HBM 單價變動", "%", True, "同上（2028 年約通常在 2027 下半年議定）", "來源：" + str(book.v(f"In!H{book.in_row['hbm_p28_B']}"))),
            ("cw_capend29", "2029 年底 CoWoS 月產能", "千片／月", False, "台積電法說；券商更新", "來源：" + str(book.v(f"In!H{book.in_row['cw_capend29']}")))):
        ref, tag, lo, hi = book.in_tag(key)
        r = book.in_row[key]
        m = " × 100" if mult else ""
        cells = [name, unit, N(f"In!E{r}{m}"),
                 N(f"In!D{r}{m}") if isinstance(lo, (int, float)) else "—", N(f"In!F{r}{m}") if isinstance(hi, (int, float)) else "—", "—", nxt]
        trow(t, cells, tags_of(tag), note=f"In 頁 {key}（第 {r} 列）{'× 100' if mult else ''}；{note}")
    nvb, nva = cv(t, f"NVIDIA 資料中心營收 {nv_last['期間']}", 3), cv(t, f"NVIDIA 資料中心營收 {nv_last['期間']}", 6)
    s5 = (f"{nv_last['期間']} NVIDIA 資料中心營收實績 {fmt(nva)}、本庫季均 {fmt(nvb)} US$B。區間最寬的是 2027 年 NVIDIA 顆數"
          f"（{fmt(cv(t, '2027 年 NVIDIA 加速器顆數', 4))}～{fmt(cv(t, '2027 年 NVIDIA 加速器顆數', 5))} 百萬顆）與 HBM 供給成長。")
    tables.append({"表號": t, "標題": "哪些假設最撐結論？下一個資料點何時出來？", "原理類別": "A", "屬性": "最需追蹤", "摘要": s5,
                   "欄名": COL_SEP.join(["項目", "單位", "本庫值", "區間低", "區間高", "最新實績", "下一個資料點"]), "資料至": "2026-11",
                   "圖說": ("前兩列是追蹤清單：本庫值（層級年度值平分四季，不含季節性）對公司最新一季實績；後六列是承重輸入與 In 頁的低／高區間。"
                          "「—」＝沒有該項（輸入沒有區間，或沒有可比的實績）。「下一個資料點」寫的是公司慣例的公布時間，不是已公告的日期。"
                          "NVIDIA 與 Broadcom 的季度實績和本庫值口徑：NVIDIA 為認列的資料中心營收（含網通與軟體）；Broadcom 為 AI 半導體營收 × XPU 比例。"
                          f"本庫的公司實績判定只算到 FY27 Q2（{book.v('Recon!D95')}）。"),
                   "內頁錨點": "#In"})

    # 導讀（≤150 字，先講結論；數字取自上面的表與圖）
    u27, u28 = pv("S1", "本庫基準：合計", "2027"), pv("S1", "本庫基準：合計", "2028")
    if not u28 < u27:
        raise SystemExit("導讀：2028 年本庫基準顆數已不低於 2027，請更新導讀")
    ratios = [r[f"欄{i}"] for r in trows if r["表號"] == "表3" and r["欄1"] in ("CoWoS 需求 ÷ 產能", "HBM 需求 ÷ 供給") for i in range(3, 7)]
    if max(ratios) > 1 or not all(cv("表3", "ABF 供需缺口（本庫）", i) < cv("表3", "ABF 供需缺口（外部兩來源中點）", i) for i in (4, 5)):
        raise SystemExit("導讀：CoWoS／HBM 比值已超過 1，或 ABF 本庫缺口已不低於外部，請更新導讀")
    intro = (f"本庫：2027 年加速器 {fmt(u27)} 百萬顆、晶片金額 {fmt(tot27)} US$B（NVIDIA 占 {fmt(nv27)}%）；"
             f"2028 年降到 {fmt(u28)} 百萬顆，仍在對帳。CoWoS、HBM 需求都在供給內；ABF 本庫缺口遠低於外部估計。"
             f"NVIDIA 最新一季 {fmt(nva)} US$B，低於本庫季均 {fmt(nvb)}。")
    if nva >= nvb:
        raise SystemExit("導讀：NVIDIA 最新一季實績已不低於本庫季均，請更新導讀")
    for t_ in tables:
        if len(t_["摘要"]) > SUMMARY_MAX:
            raise SystemExit(f"{t_['表號']} 摘要 {len(t_['摘要'])} 字，上限 {SUMMARY_MAX}")
    if len(intro) > 150:
        raise SystemExit(f"導讀 {len(intro)} 字，上限 150")
    return tables, trows, tcells, intro


def math_ceil(x):
    import math
    return math.ceil(x)


def add_cells_sheet(path: str, cells: list[dict]) -> None:
    """表上每個數字格的來源式（本層自有的第五張表；共用程式不讀它）。"""
    wb = openpyxl.load_workbook(path)
    ws = wb.create_sheet("Trend_TableCells")
    ws.append(CELL_COLS)
    for c in cells:
        ws.append([c[k] for k in CELL_COLS])
    for i, w in enumerate([7, 6, 5, 14, 90], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


def verify_tables(path: str, book: Book, bad: list[str]) -> int:
    """逐格對回：Trend_TableCells 每一格重算來源式，與該格登錄值、Trend_TableRows 的格值比對；表上每個數字格都必須登錄；算式格的列須標 Derived。"""
    from trend_svg import TROW_COLS, TROW_OPT, _rows
    wb = openpyxl.load_workbook(path, data_only=True)
    if "Trend_Tables" not in wb.sheetnames:
        return 0
    if "Trend_TableCells" not in wb.sheetnames:
        bad.append("有 Trend_Tables 但沒有 Trend_TableCells（表上數字無法對回）")
        return 0
    trows = _rows(wb["Trend_TableRows"], TROW_COLS, TROW_OPT)
    rowmap = {(r["表號"], int(r["列序"])): r for r in trows}
    cells = _rows(wb["Trend_TableCells"], CELL_COLS)
    seen, n = set(), 0
    for c in cells:
        key = (c["表號"], int(c["列序"]), int(c["欄"]))
        tag = f"{key[0]}／第 {key[1]} 列／欄{key[2]}"
        seen.add(key)
        r = rowmap.get(key[:2])
        if r is None:
            bad.append(f"{tag}：Trend_TableRows 沒有這一列")
            continue
        try:
            want = eval_any(str(c["來源"]), book)
        except (Exception, SystemExit) as ex:
            bad.append(f"{tag}：來源 {c['來源']!r} 無法對回（{ex}）")
            continue
        got = r.get(f"欄{key[2]}")
        for lab, v in (("登錄值", c["值"]), ("表格值", got)):
            if not isinstance(v, (int, float)) or abs(v - want) > 1e-9 * max(1.0, abs(want)):
                bad.append(f"{tag}：{lab} {v!r} ≠ 來源 {c['來源']}＝{want!r}")
        if not is_plain(str(c["來源"])) and "Derived" not in str(r["標記"]).split("、"):
            bad.append(f"{tag}：來源是算式，該列標記須含 Derived")
        n += 1
    for r in trows:
        for i in range(1, 9):
            v = r.get(f"欄{i}")
            if isinstance(v, (int, float)) and not isinstance(v, bool) and (r["表號"], int(r["列序"]), i) not in seen:
                bad.append(f"{r['表號']}／第 {r['列序']} 列／欄{i}：數字格 {v} 沒有登錄來源（Trend_TableCells）")
    return n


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
    n_cell = verify_tables(path, book, bad)
    for b in bad:
        print("ERROR", b)
    print(f"build_trend --verify：{os.path.basename(path)}｜對回基準活頁簿 {n_base} 點（{base}）｜對回其他模型檔 {n_ext} 點｜對回 trend/data 月資料 {n_data} 點"
          f"｜表格數字格 {n_cell} 格｜不符 {len(bad)}")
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
    asof = "-".join(re.match(r"(\d{4})(\d{2})", book.name).groups())
    tables, trows, tcells, intro = build_tables(book, charts, points, asof)
    out = a.out or os.path.join(HERE, f"{a.date}_Siliconomics_Trend_{ver}-t{a.seq}.xlsx")
    write_trend_xlsx(out, "Siliconomics", cur, charts, points, tables=tables, table_rows=trows, intro=intro, notes=[
        "v2.0 五張表：Trend_Tables、Trend_TableRows；表上每個數字格另登錄於 Trend_TableCells（表號、列序、欄、值、來源式），來源式的寫法同 Trend 表"
        "（另可用 －），build_trend.py --verify 逐格重算對回。表上的比值、每 GW 金額、加總由 build_trend 算出，該列標 Derived、備註寫算式。",
        "來源欄寫成可重算的式子（工作表!儲存格；÷ 4＝年度值平均分成四季；（…＋…）× 係數＝加總後乘基準係數），指基準活頁簿；"
        "「檔案路徑｜工作表!儲存格」＝repo 內其他模型檔；「siliconomics/trend/data/<檔>.csv｜序列鍵｜期間」＝外部月資料（該列有出處網址）。"
        "siliconomics/trend/build_trend.py --verify 逐點對回。",
        "色帶只有 S5 的 2025 年 HBM 市場（直接等於 In 頁輸入）：基準活頁簿的低／高區間只在輸入層（In 頁 D、F 欄），沒有輸出層的低／高值；承重輸入的標記與區間寫在各點備註。",
        "S3 四種序列同軸，單位＝2025Q1＝1 的倍數：韓國銀行積體電路出口物價指數（官方統計，性質實績；含系統晶片）與 TrendForce 月均固定交易價（媒體轉述，性質參照）"
        "＝當月原值 ÷ 2025 年 1–3 月平均（換算後標 Derived；原值的標記——韓國銀行 Verified、TrendForce Interested-party——與算式、原值寫在各點備註）；本庫季度路徑整條標基準："
        "活頁簿沒有標示哪幾季是實績，且指數為逐季連乘。S4 的 FY27 Q3 實績取自 NVIDIA 個股模型，基準活頁簿的 Recon F 節只算到 FY27 Q2。"
        "S5 的 2025 年 HBM 市場是市場規模估計（標基準並畫 In 頁的低／高），不是實績。",
    ])
    add_cells_sheet(out, tcells)
    if not a.out:
        open(os.path.join(HERE, "CURRENT"), "w", encoding="utf-8").write(os.path.basename(out) + "\n")
    by = {}
    for p in points:
        by.setdefault((p["圖號"], p["序列"], p["性質"]), 0)
        by[(p["圖號"], p["序列"], p["性質"])] += 1
    for (cid, s, k), n in by.items():
        print(f"  {cid}｜{s}｜{k} {n} 點")
    for t_ in tables:
        print(f"  {t_['表號']}｜{t_['標題']}｜{len([r for r in trows if r['表號'] == t_['表號']])} 列")
    print(f"{out}（{len(charts)} 張圖、{len(points)} 點、{len(tables)} 張表、{len(tcells)} 個數字格；基準 {cur}）")


if __name__ == "__main__":
    main()
