#!/usr/bin/env python3
"""Spotify Technology（NYSE SPOT）個股模型 v0.3：命題（Premium 訂閱數與提價能否持續、毛利率能否擴張；AI 生成音樂壓低版稅占比或稀釋平台內容）
＋營收分部（Premium＝訂閱數 × ARPU；Ad-Supported＝廣告 MAU × 廣告 ARPU）＋版稅結構（音樂版稅＋其他營收成本）→ 損益 → DCF／P/S 主腿 → 目標價（美元，每股）。

用法：
  python3 software_ai/spotify/build_spotify.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_spotify.py 逐案整本重算用）
本版未預設投資觀點。金額＝百萬歐元（IFRS），會計年度＝曆年；每股價值以現價日 EURUSD 換成美元（股票以美元交易）。
歷史數字取自 facts_spotify.py（同一份資料寫出 data/facts_spotify.csv）。樣板：software_ai/netflix/（訂閱＋廣告的串流樣板；版面、檢查與流程）。
Tokenomics：不適用（Spotify 不自建算力；AI 推薦與生成以雲端支出計入營業費用，無對應的 Tokenomics 名稱）。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_spotify as FN  # noqa: E402

VER = "0.3"
PXDATE = FN.PXDATE
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 21)
BUILDDATE = datetime.date(2026, 12, 29)
FYE26 = datetime.date(2026, 12, 31)
VDATE = os.environ.get("VDATE", "20261229")

args = sys.argv[1:]
OUT = args[0]
SENS = json.load(open(args[args.index("--sens") + 1], encoding="utf-8")) if "--sens" in args else None
OVR = {}
for i, a in enumerate(args):
    if a == "--set":
        k, v = args[i + 1].split("=", 1)
        try:
            OVR[k] = float(v)
        except ValueError:
            OVR[k] = datetime.date.fromisoformat(v)

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
RMG = FN.RMG
PSP = FN.PSP
RF = FN.PXRF
SEGS = ["prem", "ads"]
SNAME = {"prem": "Premium（訂閱）", "ads": "Ad-Supported（廣告）"}

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "Hist", "PL", "DCF", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
YRS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
C0 = 3
CL = [L(C0 + i) for i in range(10)]  # C..L；j=3 ＝ FY2026E（前三季實績＋第四季預測）


def put(ws, ref, v, font=None, fill=None, fmt=None, wrap=False):
    c = ws[ref]
    c.value = v
    if font: c.font = font
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    if wrap: c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


SG = FN.SINGLE

# =====================================================================================
# In 頁
# =====================================================================================
IN = S["In"]
INR = {}
IN_ROWS = []


def sec(title):
    IN_ROWS.append(("#", title))


import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def sg(key):
    return FN.SINGLE[key]


QKEYS_ORDER = ["rev", "cor", "gp", "rd", "sm", "ga", "opx", "oi", "finc", "fcost", "pbt", "tax", "ni", "dep", "amz", "da", "sbc", "ocf", "capex", "lease", "fcf", "buyb", "dil"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW

sec("A. 日期、現價、匯率、股數與資產負債（DCF 規格 v1.1.4 第 3a 節取數規則）")
inp("data_date", "資料截止日（最新財報＝Q3'26，2026-10-22 發布；Q4'26 預計 2027-02 公布）", "日期", None, DATADATE, None, "Derived", "最新季度實績 Q3'26；2026-12-21 前無新季度實績（G14 第 5 點）；2026-12-09 6-K 宣布裁員（已納入 Q4）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{FN.PXFILE} 價格日（Yahoo Finance 日線收盤）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "Q3'26 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "會計年度＝曆年")
inp("px", f"現價（SPOT，{PXD} 收盤，美元／股）", "美元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利）；單一來源", "0.00")
inp("fx", f"匯率 EURUSD（{PXD} 收盤，每 1 歐元的美元）", "美元／歐元", None, sg("fx")[1], None, "Verified", sg("fx")[5], "報表歐元；每股價值與 P/S 用此匯率換成美元（不預測匯率）", "0.0000")
inp("sh_out", "流通股數（2026-09-30；已發行 − 庫藏股）", "百萬股", None, "=@sh_iss@-@sh_trs@", None, "Derived", "期中報告附註：已發行 210,741,268、庫藏 5,215,814", "評價日之後的買回不計（現金與股數同一日）", "#,##0.000")
inp("sh_iss", "已發行普通股（2026-09-30）", "百萬股", None, sg("sh_iss")[1], None, "Verified", sg("sh_iss")[5], "", "#,##0.000")
inp("sh_trs", "庫藏股（2026-09-30）", "百萬股", None, sg("sh_trs")[1], None, "Verified", sg("sh_trs")[5], "", "#,##0.000")
inp("opt_n", "流通在外選擇權（2026-09-30）", "百萬股", None, sg("opt_n")[1], None, "Verified", sg("opt_n")[5], "庫藏股法", "#,##0.000")
inp("opt_k", "選擇權加權平均履約價（美元）", "美元", None, sg("opt_k")[1], None, "Verified", sg("opt_k")[5], "", "0.00")
inp("rsu_n", "流通在外限制型股票單位", "百萬股", None, sg("rsu_n")[1], None, "Verified", sg("rsu_n")[5], "", "#,##0.000")
inp("sh_val", "評價日股數（流通股＋選擇權庫藏股法增量＋RSU；低＝流通股、高＝流通股＋全部選擇權＋RSU）", "百萬股", 205.525454, "=@sh_out@+@opt_n@*MAX(0,1-@opt_k@/@px@)+@rsu_n@",
    210.755117, "Derived", "DCF 規格 v1.1.4 第 3a 節：取最接近完全攤薄的股數；選擇權以加權平均履約價、現價做庫藏股法", "Q3'26 稀釋加權股數 208.58（季內平均，不用）", "#,##0.000")
inp("cash_c", "現金及約當現金（2026-09-30）", "百萬歐元", None, sg("cash")[1], None, "Verified", sg("cash")[5], "", "#,##0")
inp("sti", "短期投資（2026-09-30）", "百萬歐元", None, sg("sti")[1], None, "Verified", sg("sti")[5], "", "#,##0")
inp("lti", "長期投資（騰訊音樂約 9% 股權 990＋其他 76；公允價值）", "百萬歐元", None, sg("lti_tme")[1] + sg("lti_oth")[1], None, "Verified", sg("lti_tme")[5], "非營運資產，股權橋加回；出售時的稅負未扣（未找到稅基）", "#,##0")
inp("lease_r", "應收融資租賃款（轉租辦公室；流動 11＋非流動 69；2026-09-30）", "百萬歐元", None, 80, None, "Verified", "2026 年第 3 季期中報告（6-K，2026-10-22）附註 7", "轉租的本金與利息不在營業利益與 FCFF 內，既然扣了全部租賃負債，這一筆要加回", "#,##0")
inp("lease_l", "租賃負債（2026-09-30；IFRS 16）", "百萬歐元", None, sg("lease_l")[1], None, "Verified", sg("lease_l")[5], "租賃本金付款列籌資活動、不在 FCFF 內，所以股權橋扣除", "#,##0")
inp("exch", "可交換票據（2026-09-30；Q1'26 已償還）", "百萬歐元", None, sg("exch")[1], None, "Verified", sg("exch")[5], "", "#,##0")
inp("debt0", "有息負債合計（租賃負債＋可交換票據）", "百萬歐元", None, "=@lease_l@+@exch@", None, "Derived", "上列兩項；無銀行借款與公司債", "期後無已宣告未付股利（公司不發股利）；企業併購的遞延對價列在應計費用、金額小（2025 年付 9），不另扣", "#,##0")

sec("B. 營收：Premium＝訂閱數 × ARPU；Ad-Supported＝廣告 MAU × 廣告 ARPU（FY2026E 第四季由 Q3'26 x 季節性推得）")
inp("h_q4", "Q4'26 分部營收相對『Q3'26 x (Q4'25 ÷ Q3'25)』的調整", "%", -0.03, 0.0, 0.03, "Assumed", "規則：第四季＝最新季 x 上年同期季節性（不外推改善或惡化）；公司 Q4 營收指引約 5,200（Interested-party，Recon 頁對照）", "", "0.0%")
inp("h_subs", "Q4'26 Premium 訂閱淨增相對 Q4'25 淨增（9 百萬）的調整", "%", -0.3, 0.0, 0.3, "Assumed", "規則：第四季淨增＝上年同期淨增；公司指引 Q4 約 +10 百萬（Interested-party）", "只影響 FY2026E 期末訂閱數與 ARPU 拆法，不影響 FY2026E 營收", "0%")
for k_, lab_, l27, b27, h27, l32, b32, h32, s_ in (
        ("sg", "Premium 訂閱數年增", 0.05, 0.085, 0.09, 0.02, 0.05, 0.07, "公司 2030 目標（投資人日 2026-05-21）：營收年複合成長 mid-teens、營業利益率高於 20%、毛利率 35%–40%（Interested-party，固定匯率）；v0.2 基準取原值與目標之間的折衷，高案＝目標達成。期末訂閱數 2024 +11.4%、2025 +10.3%、FY2026E +8.6%（Seg 頁）；新興市場占比上升"),
        ("ag", "Premium ARPU 年增（歐元，固定匯率）", 0.02, 0.06, 0.07, 0.01, 0.035, 0.055, "公司 2030 目標（投資人日 2026-05-21）：營收年複合成長 mid-teens、營業利益率高於 20%、毛利率 35%–40%（Interested-party，固定匯率）；v0.2 基準取原值與目標之間的折衷，高案＝目標達成。Q3'26 ARPU 4.95 歐元、年增 9.3%（固定匯率 7.5%），公司稱主因提價、部分被產品與市場組合抵銷（Interested-party）"),
        ("am", "廣告 MAU 年增", 0.05, 0.08, 0.11, 0.02, 0.04, 0.06, "期末廣告 MAU 2025 +12.0%、FY2026E 約 +11%（Seg 頁）")):
    inp(f"{k_}27", f"{lab_} FY2027（情境侵蝕前）", "%", l27, b27, h27, "Assumed", s_, "FY2027 起線性走到 FY2032 值", "0.0%")
    inp(f"{k_}32", f"{lab_} FY2032（FY2027 起線性；情境侵蝕前）", "%", l32, b32, h32, "Assumed", "無證據；滲透率上升後成長收斂", "", "0.0%")
inp("adg27_A", "情境 A：廣告 ARPU 年增 FY2027", "%", None, 0.06, None, "Assumed", "FY2025 廣告 ARPU 約 0.33 歐元／月、FY2026E 約 0.31（Derived，下滑）；公司稱自動化（程式化）通路是主要成長來源、價格偏軟（Interested-party）；A＝自動化通路帶動價格回升", "", "0%")
inp("adg27_B", "情境 B：同上", "%", None, 0.02, None, "Assumed", "同上；基準＝量增、價格持平略升", "", "0%")
inp("adg27_C", "情境 C：同上", "%", None, -0.02, None, "Assumed", "同上；C＝價格持續偏軟", "", "0%")
inp("adg32_A", "情境 A：廣告 ARPU 年增 FY2032（FY2027 起線性）", "%", None, 0.05, None, "Assumed", "無證據", "", "0%")
inp("adg32_B", "情境 B：同上", "%", None, 0.03, None, "Assumed", "同上", "", "0%")
inp("adg32_C", "情境 C：同上", "%", None, 0.01, None, "Assumed", "同上", "", "0%")
inp("erm_A", "情境 A：AI 內容稀釋與競爭對訂閱數年增的侵蝕（每年扣減，百分點）", "%", None, 0.0, None, "Assumed", "公司稱過去 12 個月移除逾 7,500 萬首垃圾曲目（含 AI 大量上傳，Interested-party）；YouTube Music、Apple Music 與 AI 音樂應用競爭；A＝AI 推薦與 AI DJ 使平台更好用、稀釋不明顯", "侵蝕＝AI 生成曲目稀釋內容品質、使用時間被短影音與 AI 應用分走", "0.0%")
inp("erm_B", "情境 B：同上", "%", None, 0.005, None, "Assumed", "同上；基準＝每年少 0.5 個百分點", "", "0.0%")
inp("erm_C", "情境 C：同上", "%", None, 0.015, None, "Assumed", "同上；C＝稀釋與競爭明顯", "", "0.0%")
inp("era_A", "情境 A：AI 內容稀釋與競爭對 ARPU 年增的侵蝕（每年扣減，百分點）", "%", None, 0.0, None, "Assumed", "提價空間取決於使用者黏著與獨特內容；A＝提價能力不變", "", "0.0%")
inp("era_B", "情境 B：同上", "%", None, 0.005, None, "Assumed", "同上", "", "0.0%")
inp("era_C", "情境 C：同上", "%", None, 0.015, None, "Assumed", "同上；C＝提價頻率下降", "", "0.0%")

sec("C. 成本與版稅結構：營收成本＝音樂版稅（占營收）＋其他營收成本（播客、有聲書、影音與交付）；營業費用")
inp("roy_usd", "2025 年支付給音樂產業（公司說法「超過 110 億美元」）", "百萬美元", None, sg("roy_usd")[1], None, "Interested-party", sg("roy_usd")[5] + "：" + sg("roy_usd")[4], "只給下限；用來估版稅占營收", "#,##0")
inp("fx25", "2025 年平均 EURUSD（換算版稅用）", "美元／歐元", 1.08, 1.13, 1.18, "Assumed", "2025 年歐元兌美元約在 1.03–1.18 之間（年中後多在 1.15–1.18）；未逐日平均", "只影響版稅與其他營收成本的拆分，不影響營收成本合計", "0.00")
inp("roy25", "音樂版稅占營收 FY2025（＝支付金額 ÷ 平均匯率 ÷ 營收）", "%", None, "=@roy_usd@/@fx25@/Hist!E4", None, "Derived", "上列兩項；營收取 Hist 頁 FY2025", "下限（公司稱「超過」）；FY2026E 沿用", "0.0%")
inp("drr_A", "情境 A：AI 生成音樂與市集計畫使版稅占營收每年下降（百分點）", "%", None, 0.006, None, "Assumed", "毛利率 FY2023 25.6% → FY2025 32.0% → 9M'26 33.1%（Hist、Q 頁）；公司稱毛利改善來自營收成長超過音樂成本（扣除市集計畫）（Interested-party）；A＝AI 生成與免版稅內容占比上升、廠牌議價力下降", "AI 受益端：供給暴增壓低版稅占比；留在公司的部分＝營收 x（FY2026 版稅率 − 當年版稅率）", "0.0%")
inp("drr_B", "情境 B：同上", "%", None, 0.003, None, "Assumed", "同上；基準＝延續市集計畫與有聲書組合，AI 效果有限", "", "0.0%")
inp("drr_C", "情境 C：同上", "%", None, 0.0, None, "Assumed", "同上；C＝廠牌要求 AI 曲目分潤或限制 AI 曲目，版稅占比不降", "", "0.0%")
inp("oc_d27", "其他營收成本占營收（播客、有聲書、影音內容、交付與支付）FY2027 相對 FY2026E 的變動（百分點）", "%", -0.009, -0.001, 0.009, "Assumed", "FY2025A 約 11.4%、FY2026E 約 9.9%（PL 頁，Derived＝營收成本率 − 版稅占比）；以 FY2026E 為錨，版稅與其他成本的切分（fx25）不改變合計成本率", "", "0.0%")
inp("oc_d32", "其他營收成本占營收 FY2032 相對 FY2026E 的變動（百分點；FY2027 起線性）", "%", -0.019, -0.004, 0.011, "Assumed", "無證據；交付成本規模化、內容成本隨影音擴張", "", "0.0%")
inp("opx_q4", "Q4'26 營業費用相對『Q3'26 x (Q4'25 ÷ Q3'25)』的調整", "%", -0.05, 0.0, 0.05, "Assumed", "Q4'25 含社會負擔 −50（股價下跌），Q4'26 指引含 6（Interested-party）", "另加裁員費用（restr）", "0.0%")
inp("restr", "Q4'26 裁員費用（約 400 人；公司估 40–45 百萬歐元）", "百萬歐元", 40, sg("restr")[1], 45, "Interested-party", sg("restr")[5] + "：" + sg("restr")[4], "一次性，只進 Q4'26 營業費用", "#,##0.0")
inp("opx32", "營業費用占營收 FY2032（研發＋行銷＋管理；由 FY2026E 線性）", "%", 0.13, 0.15, 0.19, "Assumed", "公司 2030 目標（投資人日 2026-05-21）：營收年複合成長 mid-teens、營業利益率高於 20%、毛利率 35%–40%（Interested-party，固定匯率）；v0.2 基準取原值與目標之間的折衷，高案＝目標達成。FY2023 29.0%、FY2024 21.4%、FY2025 19.2%、9M'26 18.8%（Hist、Q 頁）；2026 年雲端與 AI 支出推高（Interested-party）；2026-12 裁員約 5%", "", "0.0%")
inp("sbc_pct", "股份基礎薪酬占營收（近四季；營業利益已含）", "%", None, f"=Q!N{Qr['sbc']}/Q!N{Qr['rev']}", None, "Derived", "Q 頁近四季", "低於 15%，G13 延伸期收斂不適用；Recon 頁另列加回讀數", "0.00%")
inp("da_pct", "折舊攤銷占營收（物業設備、使用權資產、無形資產；Q1'26–Q3'26）", "%", None, f"=Q!M{Qr['da']}/Q!M{Qr['rev']}", None, "Derived", "Q 頁前三季", "持平", "0.00%")
inp("cx_pct", "資本支出占營收（FY2027 起）", "%", 0.002, 0.003, 0.006, "Assumed", "FY2025 0.35%、Q1'26–Q3'26 0.22%（Q 頁）；輕資產（雲端租用）", "", "0.0%")

inp("lease_pct", "新增租賃占營收（以近四季租賃本金付款推估，維持使用權資產不縮水所需）", "%", None, f"=Q!N{Qr['lease']}/Q!N{Qr['rev']}", None, "Derived", "Q 頁近四季", "折舊攤銷加回時含使用權資產折舊，原本沒有扣新增租賃，v0.2 補扣；既有租賃負債已在股權橋扣除，終值用稅後營業利益計、不含折舊加回，所以不再扣利息", "0.00%")
inp("tg_g", "公司 2030 目標：營收年複合成長（mid-teens，以 15% 表示）", "%", None, 0.15, None, "Interested-party", FN.SINGLE["tg_g"][5], "固定匯率；起算年公司沒寫，本檔以 FY2025 起算。只作對照", "0%")
inp("tg_om", "公司 2030 目標：營業利益率（高於）", "%", None, 0.20, None, "Interested-party", FN.SINGLE["tg_om"][5], "只作對照", "0%")
inp("tg_gm", "公司 2030 目標：毛利率（35%–40% 的下緣）", "%", None, 0.35, None, "Interested-party", FN.SINGLE["tg_gm"][5], "只作對照", "0%")

sec("E. 損益與現金流（比率參數基準＝持平於最近實績；G2 第 3 條）")
inp("y_cash", "現金與短期投資收益率（EPS 用）", "%", 0.015, 0.023, 0.03, "Assumed", "利息收入 Q3'26 56 x 4 ÷ 現金與短期投資 9,888 ≈ 2.3%（期中報告附註 4）", "只進 EPS，不進 FCFF", "0.0%")
inp("int_q", "租賃利息費用（Q3'26 單季）", "百萬歐元", None, 5, None, "Verified", FN.SRC["IR326"] + "（附註 4：Interest expense on lease liabilities 5）", "", "#,##0")
inp("fin_net", "財務淨額（年；現金收益 − 租賃利息；不預測匯兌與公允價值變動）", "百萬歐元", None, "=@y_cash@*(@cash_c@+@sti@)-4*@int_q@", None, "Derived", "上列", "只進損益與 EPS，不進 FCFF", "#,##0")
inp("tax", "稅率", "%", 0.20, 0.24, 0.28, "Assumed", "有效稅率 9M'26 24.5%（Q 頁）、Q3'26 26.5%；FY2025 0.5%（遞延所得稅資產認列）；盧森堡法定約 24.9%、瑞典 20.6%", "", "0.0%")
inp("wc_k", "營運資金增加占營收增量（負＝流入）", "%", -0.15, -0.08, 0.0, "Assumed", "應付版稅與應計費用隨營收成長：營運資金變動 FY2024 流入約 376（營收增量 2,426 的 15%）、FY2025 約 248（16%）、9M'26 約 91（6%）（現金流量表）", "", "0%")
inp("dps0", "每股股利（Spotify 不發股利）", "美元", None, 0, None, "Verified", FN.SRC["20F25"] + "（20-F：未曾宣告股利）", "收支關卡的股利項為 0；期後無已宣告未付股利", "0.00")

sec("F. 折現率與估值規則")
inp("rf", "無風險利率（德國 10 年期公債，2026-12-18；歐元現金流以歐元 rf 折現）", "%", 0.0268, 0.0318, 0.0368, "Verified", "Trading Economics 德國 10 年期公債頁（「eased to 3.18% on December 18, 2026」，2026-12-21 擷取）；第二來源 Deutsche Bundesbank 上市聯邦證券價格與殖利率日表（2026-12-17 剩餘 10 年 0 月 Bund 3.19%）", "比照 Publicis 以歐元區公債為 rf；共用檔 market_params 的 DE 為 3.31%（2026-12-02），本模型取現價同日讀數、不改共用檔。低／高＝∓0.5 個百分點", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], RF["source"], "寫入 In 頁（G4 第 3 條）")
inp("rf_us", "美國 10 年期公債（初版基準；只用於敏感度「美國 rf 版本」）", "%", None, sg("rf_us")[1], None, sg("rf_us")[6], sg("rf_us")[5], "Sens『美國 rf 版本』案以此取代 rf", "0.00%")
inp("beta_raw", "β 原始值（StockAnalysis 5 年）", "倍", None, sg("beta_ss")[1], None, "Verified", sg("beta_ss")[5] + "（" + sg("beta_ss")[3] + "）", "第二來源 Yahoo Finance Beta (5Y monthly) 1.44（2026-12-21 擷取）；差 0.02，維持 StockAnalysis", "0.00")
inp("beta", "β（Blume 調整＝0.67 x 原始＋0.33；低／高＝∓0.30）", "倍", 1.0082, "=0.67*@beta_raw@+0.33", 1.6082, "Derived", "上列 Blume 調整；區間對齊 docs/plan/自算產業β_20261105.md 的 ∓0.3 規則", "", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債（租賃）成本相對無風險利率的利差", "%", 0.005, 0.01, 0.02, "Assumed", "只有租賃負債；租賃利率未逐筆查證", "", "0.0%")
inp("g_tv", "永續成長率（名目）", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 規格第 3 節預設 3%（2–4%）", "", "0.0%")
inp("tv_reinv", "終值是否扣再投資（1＝扣 g÷RONIC；0＝不扣）", "旗標", 0, 1, None, "Assumed", "規格預設 RONIC＝WACC：新投資不創造價值，每年約三成稅後營業利益用於再投資", "低案 0：Spotify 是輕資產（資本支出加租賃約占營收 0.7%），成長幾乎不需要投資，扣再投資偏保守；2026-12-24 獨立挑戰後新增，只作敏感度", "0")
inp("rm_ps", "相對倍數 PS 讀數（歷史相對 PS 中位）", "倍", None, RMG["ps_reading"], None, "Derived", "software_ai/data/relmult_hist/out/spotify.json：ps_reading（窗口 20 季，同業 4 家）", "", "0.000")
inp("rm_psgh", "相對倍數 PSG 歷史中位（未乘成長比）", "倍", None, RMG["psg_stats"]["median"], None, "Derived", "同上：psg_stats.median", "", "0.000")
for k_, lab_ in (("pfg_nflx", "Netflix FY2027E（曆年）"), ("pfg_dis27", "Disney FY2027E（10 月制）"), ("pfg_dis28", "Disney FY2028E（10 月制）"), ("pfg_googl", "Alphabet FY2027E（曆年）"), ("pfg_meta", "Meta FY2027E（曆年）")):
    inp(k_, f"同業前瞻營收年增（共識）：{lab_}", "%", None, sg(k_)[1], None, "Interested-party", sg(k_)[5] + "：" + sg(k_)[4], "賣方預估；只用於下列同業中位前瞻年增", "0.0%")
_pf = sorted([sg("pfg_nflx")[1], 0.75 * sg("pfg_dis27")[1] + 0.25 * sg("pfg_dis28")[1], sg("pfg_googl")[1], sg("pfg_meta")[1]])
inp("rm_pg", "同業中位前瞻營收年增（曆年 2027；Disney 依重疊月數 9／12 x FY2027E＋3／12 x FY2028E；相對倍數成長比的分母）", "%", None,
    "=MEDIAN(@pfg_nflx@,9/12*@pfg_dis27@+3/12*@pfg_dis28@,@pfg_googl@,@pfg_meta@)", None, "Derived",
    "上列 StockAnalysis forecast 頁共識；分子＝本公司模型情境 B FY2027E 營收年增（歐元），同為曆年 2027",
    f"資料庫（近四季版，敏感度）用 TTM：本公司 {RMG['growth_ratio']['company_g']:.1%}（美元換算序列）÷ 同業中位 {RMG['growth_ratio']['peer_median_g']:.1%}", "0.0%")
inp("rm_geo_in", "相對倍數資料庫 geo_base（PS 讀數與 PSG 讀數幾何平均；PSG 成長比＝本公司 ÷ 同業 TTM 營收年增，分子分母同口徑）", "倍", None, RMG["geo_base"], None, "Derived",
    "software_ai/data/relmult_hist/out/spotify.json：geo_base（relmult_hist 同口徑讀數）", "", "0.000")
import math as _m, statistics as _st
_PW = "2024-03-31"
_pw_ps = [p_["rel"] for p_ in RMG["ps_series"] if p_["q"] >= _PW and p_.get("rel") is not None]
_pw_psg = [p_["rel"] for p_ in RMG["psg_series"] if p_["q"] >= _PW and p_.get("rel") is not None]
RM_PROF = dict(n_ps=len(_pw_ps), n_psg=len(_pw_psg), ps=_st.median(_pw_ps), psg=_st.median(_pw_psg) * RMG["growth_ratio"]["value"])
RM_PROF["geo"] = _m.sqrt(RM_PROF["ps"] * RM_PROF["psg"])
inp("rm_prof", f"獲利期窗口相對倍數（只取 {_PW[:7]} 以後 {RM_PROF['n_ps']} 季：PS 讀數 {RM_PROF['ps']:.3f} 與 PSG 讀數 {RM_PROF['psg']:.3f} 幾何平均；只當敏感度）", "倍", None, RM_PROF["geo"], None, "Derived",
    "software_ai/data/relmult_hist/out/spotify.json 的 ps_series、psg_series（q ≥ 2024-03-31）中位數；PSG 讀數乘資料庫 TTM 成長比", "2024 年起轉為穩定獲利；有效點 11 季（少於資料庫規格的 12 點），只當敏感度", "0.000")
inp("rel_fwd", "前瞻版相對倍數（PS 讀數與前瞻 PSG 讀數幾何平均；前瞻成長比＝模型情境 B FY2027E 營收年增 ÷ 同業中位前瞻年增；本版基準）", "倍", None, f"=SQRT(@rm_ps@*@rm_psgh@*(PL!G{{REVB}}/PL!F{{REVB}}-1)/@rm_pg@)", None, "Derived",
    "同上 psg_stats.median 乘本版前瞻成長比", "", "0.000")
inp("rm_min", "本公司近 20 季相對 P/S 最低值（相對倍數下限）", "倍", None, RMG["ps_stats"]["min"], None, "Derived", "software_ai/data/relmult_hist/out/spotify.json：ps_stats.min", "", "0.000")
inp("rm_max", "本公司近 20 季相對 P/S 最高值（相對倍數上限）", "倍", None, RMG["ps_stats"]["max"], None, "Derived", "software_ai/data/relmult_hist/out/spotify.json：ps_stats.max", "", "0.000")
inp("rel_sw", "相對倍數讀法（1＝前瞻成長比，基準；0＝近四季成長比，資料庫 geo_base）", "0／1", 0, 1, None, "Assumed", "歷史相對倍數規格第 5 節：成長比先用未來 12 個月、兩邊同期，且與 DCF 用同一個自家成長率；與 Netflix 一致", "v0.1 用近四季成長比（0），改列敏感度", "0")
inp("rel_adj", "同業倍數相對調整：相對倍數（成長比用模型 FY2027E 年增 ÷ 同業共識 FY2027 年增；限制在自家近 20 季相對 P/S 範圍）", "倍", max(RMG["sens"]["low"], RMG["ps_stats"]["min"]), "=MAX(@rm_min@,MIN(@rm_max@,IF(@rel_sw@=1,@rel_fwd@,@rm_geo_in@)))", min(RMG["sens"]["high"], RMG["ps_stats"]["max"]), "Derived",
    "software_ai/data/relmult_hist/out/spotify.json；規格 docs/plan/歷史相對倍數_PS與PSG.md 第 5 節", "低／高＝資料庫 sens.low／sens.high，超出自家歷史範圍時截到範圍內", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（低案：資料庫最近一季中位）", "倍", _pb, _pb, _dbm, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；高案改取資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；預設、可撤回", "三情境企業價值皆為正時不影響數值", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("g_q4rev", "公司指引：Q4'26 營收", "百萬歐元", None, sg("g_q4rev")[1], None, "Interested-party", sg("g_q4rev")[5], "只作對照，不進模型", "#,##0")
inp("g_q4gm", "公司指引：Q4'26 毛利率", "%", None, sg("g_q4gm")[1], None, "Interested-party", sg("g_q4gm")[5], "只作對照，不進模型", "0.0%")
inp("g_q4oi", "公司指引：Q4'26 營業利益（不含裁員費用）", "百萬歐元", None, sg("g_q4oi")[1], None, "Interested-party", sg("g_q4oi")[5], "只作對照，不進模型", "#,##0")
inp("g_q4subs", "公司指引：Q4'26 Premium 訂閱數", "百萬", None, sg("g_q4subs")[1], None, "Interested-party", sg("g_q4subs")[5], "只作對照，不進模型", "#,##0")
inp("cons_tp", "市場共識目標價", "美元", None, sg("cons_tp")[1], None, "Interested-party", sg("cons_tp")[5] + "：" + sg("cons_tp")[4], "來源誘因：賣方預估；只作對照，不進模型", "0.00")
inp("cons_rev26", "市場共識 FY2026 營收", "百萬歐元", None, sg("cons_rev26")[1], None, "Interested-party", sg("cons_rev26")[5], "只作對照", "#,##0")
inp("cons_rev27", "市場共識 FY2027 營收", "百萬歐元", None, sg("cons_rev27")[1], None, "Interested-party", sg("cons_rev27")[5], "只作對照", "#,##0")
inp("cons_oi26", "市場共識 FY2026 營業利益", "百萬歐元", None, sg("cons_oi26")[1], None, "Interested-party", sg("cons_oi26")[5], "只作對照", "#,##0")
inp("cons_eps27", "市場共識 FY2027 EPS（歐元）", "歐元", None, sg("cons_eps27")[1], None, "Interested-party", sg("cons_eps27")[5], "口徑為非 IFRS；只作對照", "0.00")

NAMES_SCN = {"adg27_A", "adg27_B", "adg27_C", "adg32_A", "adg32_B", "adg32_C", "erm_A", "erm_B", "erm_C", "era_A", "era_B", "era_C", "drr_A", "drr_B", "drr_C", "tpw_A", "tpw_B", "tpw_C"}
SENS_SKIP = set()
SENS_NOMODEL = {"cons_tp", "cons_rev26", "cons_rev27", "cons_oi26", "cons_eps27", "g_q4rev", "g_q4gm", "g_q4oi", "g_q4subs", "rm_ps", "rm_psgh", "rm_geo_in", "rel_fwd", "beta_raw", "rf_us", "rm_prof", "roy_usd", "rm_min", "rm_max", "tg_g", "tg_om", "tg_gm"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_spotify.py（寫出 data/facts_spotify.csv）、data/research_spotify.md。金額百萬歐元（IFRS），會計年度＝曆年；每股價值以現價日 EURUSD 換成美元。Tokenomics：不適用（見 README）。", None)
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因／說明"]):
    put(IN, f"{L(j+1)}3", h, BOLD, HDR)
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        r += 1
        continue
    INR[row[0]] = r
    r += 1


def rsub(v):
    if not isinstance(v, str): return v
    return re.sub(r"@(\w+)@", lambda m: f"E{INR[m.group(1)]}", v)


IN_LAST = 0
IN_FIX = []
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        put(IN, f"A{r}", row[1], BOLD)
        r += 1
        continue
    key, label, unit, lo, base, hi, tag, src, note, fmt = row
    put(IN, f"A{r}", key); put(IN, f"B{r}", label); put(IN, f"C{r}", unit)
    base, lo, hi = rsub(base), rsub(lo), rsub(hi)
    if key in OVR:
        base = OVR[key]
    for col, v in (("D", lo), ("E", base), ("F", hi)):
        if v is None: continue
        isf = isinstance(v, str) and v.startswith("=")
        c = put(IN, f"{col}{r}", v, BLUE if col == "E" and not isf else None, YEL if tag == "Assumed" and col == "E" else None)
        if isinstance(v, datetime.date): c.number_format = "yyyy-mm-dd"
        elif fmt: c.number_format = fmt
        if isf and "{REVB}" in v: IN_FIX.append(f"{col}{r}")
    if key == "tp_date": IN[f"E{r}"].number_format = "yyyy-mm-dd"
    put(IN, f"G{r}", tag); put(IN, f"H{r}", src); put(IN, f"I{r}", note)
    IN_LAST = r
    r += 1
r += 1
put(IN, f"A{r}", "J. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", BOLD)
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "標記", "說明"]):
    put(IN, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SCN_ROWS = {}
for k, lab, unit, kA, kB, kC, fm in (("scn_adg27", "廣告 ARPU 年增 FY2027", "%", "adg27_A", "adg27_B", "adg27_C", "0%"),
                                      ("scn_adg32", "廣告 ARPU 年增 FY2032", "%", "adg32_A", "adg32_B", "adg32_C", "0%"),
                                      ("scn_erm", "AI 稀釋與競爭對訂閱數年增的侵蝕（百分點／年）", "%", "erm_A", "erm_B", "erm_C", "0.0%"),
                                      ("scn_era", "AI 稀釋與競爭對 ARPU 年增的侵蝕（百分點／年）", "%", "era_A", "era_B", "era_C", "0.0%"),
                                      ("scn_drr", "版稅占營收每年下降（百分點／年）", "%", "drr_A", "drr_B", "drr_C", "0.0%"),
                                      ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在廣告 ARPU、AI 稀釋與競爭侵蝕（訂閱數、ARPU）與版稅占比下降分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14; IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁：合併季度
# =====================================================================================
Q = S["Q"]
put(Q, "A1", "Q — 歷史事實（Spotify 股東更新財務報表，SEC 6-K 附件 99.1；逐列來源。百萬歐元，IFRS）", BOLD)
put(Q, "A2", "季別＝曆年季（Q4'24＝2024-12 季 … Q3'26＝2026-09 季）。L＝FY2025（Q1'25–Q4'25）、M＝Q1'26–Q3'26 實績、N＝近四季（Q4'25–Q3'26）、O＝Q4'26 預測（Seg 頁與 In 頁）、P＝FY2026E（M＋O）。"
         "毛利＝營收 − 營收成本；營業費用＝研發＋行銷＋管理；折舊攤銷＝物業設備與使用權資產折舊＋無形資產攤銷；自由現金流＝營業現金流 − 資本支出（Derived；公司定義另扣受限現金變動，差 0–2）。全文逐列見 data/facts_spotify.csv。", None)
QH = ["鍵", "指標", "單位"] + [f"{q}（{e}）" for q, e in zip(FN.QS, FN.QEND)] + ["FY2025", "Q1'26–Q3'26", "近四季", "Q4'26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}   # D..K
cD, cE, cF, cG, cH, cI, cJ, cK = (L(4 + i) for i in range(8))
QLAB2 = {"gp": "毛利（＝營收 − 營收成本；Derived）", "opx": "營業費用（＝研發＋行銷＋管理；Derived）", "da": "折舊攤銷合計（Derived）", "fcf": "自由現金流（＝營業現金流 − 資本支出；Derived）"}
DERQ = {"gp": lambda c: f"={c}{QROW['rev']}-{c}{QROW['cor']}", "opx": lambda c: f"={c}{QROW['rd']}+{c}{QROW['sm']}+{c}{QROW['ga']}",
        "da": lambda c: f"={c}{QROW['dep']}+{c}{QROW['amz']}", "fcf": lambda c: f"={c}{QROW['ocf']}-{c}{QROW['capex']}"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k)); put(Q, f"C{rr}", "百萬股" if k == "dil" else "百萬歐元")
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            put(Q, f"{QC[q]}{rr}", v, BLUE, None, "#,##0.0")
    else:
        for q in FN.QS:
            put(Q, f"{QC[q]}{rr}", DERQ[k](QC[q]), None, None, "#,##0.0")
    if k != "dil":
        put(Q, f"L{rr}", f"=SUM({cE}{rr}:{cH}{rr})", None, None, "#,##0.0")
        put(Q, f"M{rr}", f"=SUM({cI}{rr}:{cK}{rr})", None, None, "#,##0.0")
        put(Q, f"N{rr}", f"=SUM({cH}{rr}:{cK}{rr})", None, None, "#,##0.0")
        put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0.0")
    tag = "Derived" if k in DERQ else "Verified"
    put(Q, f"Q{rr}", tag)
    put(Q, f"R{rr}", "由上列 Derived" if tag == "Derived" else FN.SRC["Q326"] + "（各季取該季或下一年同季股東更新的三個月欄；網址見 facts_spotify.csv）")
O_ = lambda k: f"O{QROW[k]}"
QSR = QROW["dil"] + 3
put(Q, f"A{QSR}", "單點事實（facts_spotify.py 的 SINGLE；數值＝D 欄）", BOLD)
for j, h in enumerate(["鍵", "指標", "單位", "數值", "期間／日期", "口徑", "標記", "出處", "來源誘因"]):
    put(Q, f"{L(j+1)}{QSR+1}", h, BOLD, HDR)
rr = QSR + 2
for k, (m, v, u, p, b, s_, t, inc) in FN.SINGLE.items():
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", m); put(Q, f"C{rr}", u); put(Q, f"D{rr}", v, BLUE); put(Q, f"E{rr}", p); put(Q, f"F{rr}", b); put(Q, f"G{rr}", t); put(Q, f"H{rr}", s_); put(Q, f"I{rr}", inc)
    rr += 1
put(Q, f"A{rr+1}", "未找到清單（不估計）", BOLD)
for i_, nf in enumerate(FN.NOTFOUND):
    put(Q, f"A{rr+2+i_}", f"未找到：{nf}")
Q.column_dimensions["B"].width = 50

# =====================================================================================
# Seg 頁：分部營收與成本（季度實績）、用戶指標、Q4'26E
# =====================================================================================
SE_ = S["Seg"]
put(SE_, "A1", "Seg — 報告分部（Premium、Ad-Supported；百萬歐元）。C–J＝Q4'24–Q3'26 季度實績，K＝FY2025、L＝Q1'26–Q3'26、M＝Q4÷Q3 季節性（2025）、N＝Q4'26E、O＝FY2026E", BOLD)
put(SE_, "A2", "口徑：公司 2026-01-01 起把部分營收活動由 Ad-Supported 移到 Premium，並重編 2023 年起各期。Q1'25–Q3'26 為重編後（2026 年期中報告分部附註）；Q4'24 為重編前；Q4'25 營收為重編後、成本為重編前（重編只搬移約 7–15 百萬歐元／季）。"
         "Q4'26E 規則：分部營收＝Q3'26 x (Q4'25 ÷ Q3'25) x (1＋h_q4)；分部成本率＝Q3'26 成本率＋（Q4'25 − Q3'25 成本率，同為重編前口徑）。")
SH = ["鍵", "項目"] + list(FN.QS) + ["FY2025", "Q1'26–Q3'26", "Q4÷Q3 季節性（2025）", "Q4'26E", "FY2026E", "標記", "來源"]
for j, h in enumerate(SH):
    put(SE_, f"{L(j+1)}3", h, BOLD, HDR)
RC = {q: L(3 + i) for i, q in enumerate(FN.QS)}   # C..J
SEGK = ["prem", "ads", "srev", "c_prem", "c_ads", "scor", "gm_prem", "gm_ads"]
SGR = {k: 4 + i for i, k in enumerate(SEGK)}
SLAB = {"prem": "Premium（訂閱）營收", "ads": "Ad-Supported（廣告）營收", "srev": "合併營收（分部合計）", "c_prem": "Premium 營收成本", "c_ads": "Ad-Supported 營收成本",
        "scor": "營收成本（分部合計）", "gm_prem": "Premium 毛利率", "gm_ads": "Ad-Supported 毛利率"}
for k in SEGK:
    rr = SGR[k]
    put(SE_, f"A{rr}", k); put(SE_, f"B{rr}", SLAB[k])
    pct = k.startswith("gm_")
    fm = "0.0%" if pct else "#,##0.0"
    cols = [RC[q] for q in FN.QS] + ["K", "L", "N", "O"]
    if k in FN.SEG:
        for q, v in zip(FN.QS, FN.SEG[k]):
            put(SE_, f"{RC[q]}{rr}", v, BLUE, None, fm)
        put(SE_, f"P{rr}", "Verified"); put(SE_, f"Q{rr}", FN.SRC["IR326"] + "；" + FN.SRC["20F25"] + "（逐季見 facts_spotify.csv）")
    elif k in ("srev", "scor"):
        a, b = ("prem", "ads") if k == "srev" else ("c_prem", "c_ads")
        for c in [RC[q] for q in FN.QS] + ["N"]:
            put(SE_, f"{c}{rr}", f"={c}{SGR[a]}+{c}{SGR[b]}", None, None, fm)
        put(SE_, f"P{rr}", "Derived")
    else:
        a, b = ("prem", "c_prem") if k == "gm_prem" else ("ads", "c_ads")
        for c in cols:
            put(SE_, f"{c}{rr}", f"=1-{c}{SGR[b]}/{c}{SGR[a]}", None, None, fm)
        put(SE_, f"P{rr}", "Derived")
    if not pct:
        put(SE_, f"K{rr}", f"=SUM(D{rr}:G{rr})", None, None, fm)
        put(SE_, f"L{rr}", f"=SUM(H{rr}:J{rr})", None, None, fm)
        put(SE_, f"O{rr}", f"=L{rr}+N{rr}", None, None, fm)
# 重編前口徑（第四季季節性用）
OLD0 = SGR["gm_ads"] + 2
put(SE_, f"A{OLD0}", "重編前口徑 Q3'25 與 Q4'25（只用於第四季成本率季節性；同一口徑）", BOLD)
for j, h in enumerate(["鍵", "項目", "Q3'25（重編前）", "Q4'25（重編前）", "成本率差（Q4 − Q3）"]):
    put(SE_, f"{L(j+1)}{OLD0+1}", h, BOLD, HDR)
OLD = {}
for i_, (k, nm) in enumerate((("o_prem", "Premium 營收"), ("o_cprem", "Premium 營收成本"), ("o_ads", "Ad-Supported 營收"), ("o_cads", "Ad-Supported 營收成本"))):
    rr = OLD0 + 2 + i_
    OLD[k] = rr
    put(SE_, f"A{rr}", k); put(SE_, f"B{rr}", nm + "（重編前）")
    put(SE_, f"C{rr}", FN.OLD_Q325[i_], BLUE, None, "#,##0"); put(SE_, f"D{rr}", FN.OLD_Q425[i_], BLUE, None, "#,##0")
    put(SE_, f"F{rr}", "Verified"); put(SE_, f"G{rr}", FN.SRC["IR325"] + "；" + FN.SRC["20F25"])
for k, num, den in (("o_cprem", "o_cprem", "o_prem"), ("o_cads", "o_cads", "o_ads")):
    rr = OLD[k]
    put(SE_, f"E{rr}", f"=D{rr}/D{OLD[den]}-C{rr}/C{OLD[den]}", None, None, "0.00%")
# 第四季預測
for k in ("prem", "ads"):
    rr = SGR[k]
    put(SE_, f"M{rr}", f"=G{rr}/F{rr}-1", None, None, "0.0%")
    put(SE_, f"N{rr}", f"=J{rr}*(1+M{rr})*(1+{I('h_q4')})", None, None, "#,##0.0")
for k, rk, ok in (("c_prem", "prem", "o_cprem"), ("c_ads", "ads", "o_cads")):
    rr = SGR[k]
    put(SE_, f"M{rr}", f"=E{OLD[ok]}", None, None, "0.00%")
    put(SE_, f"N{rr}", f"=N{SGR[rk]}*(J{rr}/J{SGR[rk]}+M{rr})", None, None, "#,##0.0")
rr = OLD0 + 7
SEGCHK = rr
put(SE_, f"A{rr}", "檢查：分部合計 − Q 頁合併營收（Q4'24–Q3'26 各季）")
for q, qc in zip(FN.QS, [cD, cE, cF, cG, cH, cI, cJ, cK]):
    put(SE_, f"{RC[q]}{rr}", f"={RC[q]}{SGR['srev']}-Q!{qc}{QROW['rev']}", None, None, "0.000")
rr += 1
SEGCOR_CHK = rr
put(SE_, f"A{rr}", "檢查：分部成本合計 − Q 頁營收成本（Q4'24–Q3'26 各季）")
for q, qc in zip(FN.QS, [cD, cE, cF, cG, cH, cI, cJ, cK]):
    put(SE_, f"{RC[q]}{rr}", f"={RC[q]}{SGR['scor']}-Q!{qc}{QROW['cor']}", None, None, "0.000")
rr += 1
SEG_EB_CHK = rr
put(SE_, f"A{rr}", "檢查：FY2025 分部合計 − Hist 頁 FY2025 營收")
put(SE_, f"K{rr}", f"=K{SGR['srev']}-Hist!E4", None, None, "0.000")
# 用戶指標
rr += 2
KP0 = rr
put(SE_, f"A{rr}", "用戶指標（百萬；期末）與推得 ARPU（歐元／月）：C＝Q4'23，D–K＝Q4'24–Q3'26，L＝Q4'26E（訂閱數＝Q3'26＋Q4'25 淨增 x (1＋h_subs)；廣告 MAU＝Q3'26＋Q4'25 淨增）", BOLD)
for j, h in enumerate(["鍵", "項目"] + FN.KQ + ["Q4'26E", "標記"]):
    put(SE_, f"{L(j+1)}{rr+1}", h, BOLD, HDR)
KR = {}
KC = [L(3 + i) for i in range(len(FN.KQ))]   # C..K
for i_, k in enumerate(("mau", "subs", "admau")):
    r_ = rr + 2 + i_
    KR[k] = r_
    put(SE_, f"A{r_}", k); put(SE_, f"B{r_}", FN.KLAB[k])
    for c, v in zip(KC, FN.KPI[k]):
        put(SE_, f"{c}{r_}", v, BLUE, None, "#,##0")
    put(SE_, f"M{r_}", "Verified")
put(SE_, f"L{KR['subs']}", f"=K{KR['subs']}+(H{KR['subs']}-G{KR['subs']})*(1+{I('h_subs')})", None, None, "#,##0.0")
put(SE_, f"L{KR['admau']}", f"=K{KR['admau']}+(H{KR['admau']}-G{KR['admau']})", None, None, "#,##0.0")
r_ = rr + 5
KR["arpu"] = r_
put(SE_, f"A{r_}", "arpu"); put(SE_, f"B{r_}", "推得 Premium ARPU（＝Premium 營收 ÷ 期初期末平均訂閱數 ÷ 3；Derived）")
for i_, q in enumerate(FN.QS):
    if i_ == 0: continue
    c = KC[i_ + 1]; p = KC[i_]
    put(SE_, f"{c}{r_}", f"={RC[q]}{SGR['prem']}/(({p}{KR['subs']}+{c}{KR['subs']})/2)/3", None, None, "0.00")
put(SE_, f"M{r_}", "Derived")
r_ += 1
KR["arpu_rep"] = r_
put(SE_, f"A{r_}", "arpu_rep"); put(SE_, f"B{r_}", "公司揭露 Premium ARPU（Q4'24、Q4'25 為重編前口徑；公司以日平均訂閱數計）")
for i_, q in enumerate(FN.QS):
    if q in FN.ARPU_REP:
        put(SE_, f"{KC[i_ + 1]}{r_}", FN.ARPU_REP[q], BLUE, None, "0.00")
put(SE_, f"M{r_}", "Verified")
SE_.column_dimensions["B"].width = 44
# Q 頁 Q4'26 預測（O 欄）
put(Q, O_("rev"), f"=Seg!N{SGR['srev']}", None, None, "#,##0.0")
put(Q, O_("cor"), f"=Seg!N{SGR['scor']}", None, None, "#,##0.0")
put(Q, O_("gp"), f"={O_('rev')}-{O_('cor')}", None, None, "#,##0.0")
put(Q, O_("opx"), f"={cK}{QROW['opx']}*({cH}{QROW['opx']}/{cG}{QROW['opx']})*(1+{I('opx_q4')})+{I('restr')}", None, None, "#,##0.0")
put(Q, O_("oi"), f"={O_('gp')}-{O_('opx')}", None, None, "#,##0.0")
put(Q, O_("finc"), f"={I('y_cash')}*({I('cash_c')}+{I('sti')})/4", None, None, "#,##0.0")
put(Q, O_("fcost"), f"={I('int_q')}", None, None, "#,##0.0")
put(Q, O_("pbt"), f"={O_('oi')}+{O_('finc')}-{O_('fcost')}", None, None, "#,##0.0")
put(Q, O_("tax"), f"=MAX(0,{O_('pbt')})*{I('tax')}", None, None, "#,##0.0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "#,##0.0")
put(Q, O_("da"), f"={cK}{QROW['da']}", None, None, "#,##0.0")
put(Q, O_("sbc"), f"={cK}{QROW['sbc']}", None, None, "#,##0.0")
put(Q, O_("capex"), f"={cK}{QROW['capex']}", None, None, "#,##0.0")
put(Q, O_("fcf"), f"={O_('ni')}+{O_('da')}+{O_('sbc')}-{O_('capex')}", None, None, "#,##0.0")
for k in ("rd", "sm", "ga", "dep", "amz", "ocf", "lease", "buyb"):
    Q[f"O{QROW[k]}"].value = None; Q[f"P{QROW[k]}"].value = None
put(Q, f"S{QROW['fcf']}", "Q4'26E 自由現金流＝淨利＋折舊攤銷＋股份薪酬 − 資本支出（不含營運資金變動）")
put(Q, f"S{QROW['opx']}", "Q4'26E 營業費用＝Q3'26 x (Q4'25 ÷ Q3'25) x (1＋opx_q4)＋裁員費用 restr")

# =====================================================================================
# Hist 頁：年度歷史（FY2023–FY2025）
# =====================================================================================
HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2023–FY2025；曆年；百萬歐元，IFRS）。取自 Q4'24、Q4'25 股東更新（年度欄）與 20-F 分部附註（重編前口徑）", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬歐元")
    for j, v in enumerate(vals):
        put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0.0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", FN.YSRC_K.get(k, "Spotify Q4'24、Q4'25 股東更新（SEC 6-K 附件 99.1）年度欄"))
    rr += 1
put(HS, "H3", "來源誘因", BOLD, HDR)
for k, lab, fn in (("y_gp", "毛利（Derived）", lambda c: f"={c}{HR_['y_rev']}-{c}{HR_['y_cor']}"),
                   ("y_opx", "營業費用（Derived）", lambda c: f"={c}{HR_['y_rd']}+{c}{HR_['y_sm']}+{c}{HR_['y_ga']}"),
                   ("y_da", "折舊攤銷合計（Derived）", lambda c: f"={c}{HR_['y_dep']}+{c}{HR_['y_amz']}"),
                   ("y_gm", "毛利率（Derived）", lambda c: f"={c}{HR_['y_gp']}/{c}{HR_['y_rev']}"),
                   ("y_gmp", "Premium 毛利率（重編前；Derived）", lambda c: f"=1-{c}{HR_['y_cprem']}/{c}{HR_['y_prem']}"),
                   ("y_gma", "Ad-Supported 毛利率（重編前；Derived）", lambda c: f"=1-{c}{HR_['y_cads']}/{c}{HR_['y_ads']}"),
                   ("y_opr", "營業費用占營收（Derived）", lambda c: f"={c}{HR_['y_opx']}/{c}{HR_['y_rev']}"),
                   ("y_fcf", "自由現金流（＝營業現金流 − 資本支出；Derived）", lambda c: f"={c}{HR_['y_ocf']}-{c}{HR_['y_capex']}"),
                   ("y_etr", "有效稅率（Derived）", lambda c: f"=IF({c}{HR_['y_pbt']}<=0,\"N/M\",{c}{HR_['y_tax']}/{c}{HR_['y_pbt']})")):
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "%" if k in ("y_gm", "y_gmp", "y_gma", "y_opr", "y_etr") else "百萬歐元")
    for c in "CDE":
        put(HS, f"{c}{rr}", fn(c), None, None, "0.0%" if k in ("y_gm", "y_gmp", "y_gma", "y_opr", "y_etr") else "#,##0.0")
    put(HS, f"F{rr}", "Derived")
    rr += 1
put(HS, f"A{rr}", "檢查：營收 − 營收成本 − 營業費用 − 營業利益（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_rev']}-{c}{HR_['y_cor']}-{c}{HR_['y_opx']}-{c}{HR_['y_oi']}", None, None, "0.000")
HCHK1 = rr
rr += 1
put(HS, f"A{rr}", "檢查：FY2025 營收 − Q 頁四季加總")
put(HS, f"E{rr}", f"=E{HR_['y_rev']}-Q!L{QROW['rev']}", None, None, "0.000")
HCHK2 = rr
rr += 1
put(HS, f"A{rr}", "檢查：分部營收合計（重編前）− 營收（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_prem']}+{c}{HR_['y_ads']}-{c}{HR_['y_rev']}", None, None, "0.000")
HCHK3 = rr
HS.column_dimensions["A"].width = 56
assert HR_["y_rev"] == 4

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（百萬歐元；三情境 A／B／C；FY2023A–FY2025A 合併實績，FY2026E＝前三季實績＋第四季預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組：Premium 營收＝平均訂閱數 x ARPU x 12；訂閱數年增＝路徑 − 情境侵蝕（erm）、ARPU 年增＝路徑 − 情境侵蝕（era）；Ad-Supported 營收＝平均廣告 MAU x 廣告 ARPU x 12（廣告 ARPU 依情境成長）。"
             "版稅結構：營收成本＝音樂版稅（營收 x 版稅占比）＋其他營收成本（營收 x 其他成本率）；版稅占比＝FY2025 推得值 − 情境每年下降幅度（drr）x 年數。營業費用占營收。"
             "AI 淨效果＝留在公司的版稅節省 − 侵蝕造成的 Premium 營收損失 x 貢獻率（1 − 版稅占比 − 其他成本率）。FY2024A 分部為重編前口徑、FY2025A 起為重編後；ARPU 以期初期末平均訂閱數推得（Derived）。", None)
HRW = 4
put(PL, f"A{HRW}", "項目", BOLD, HDR); put(PL, f"B{HRW}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HRW}", y, BOLD, HDR)
TR, CR = 5, 6
put(PL, f"A{TR}", "年度序號 t（FY2026＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{CR}", "收斂比例（FY2027＝0，FY2032＝1）"); put(PL, f"B{CR}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 3)
    put(PL, f"{CL[j]}{CR}", f"=MAX(0,{CL[j]}{TR}-1)/5", None, None, "0.000")


def path(a, b, col, row=CR):
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${row})"


BLOCK = ["subs", "arpu", "prem", "admau", "adarpu", "ads", "rev", "chk_seg", "roy_r", "roy", "oc_r", "ocor", "cor", "gp", "gm", "ai_kept",
         "opx_r", "opx", "oi", "om", "ebit", "sbc", "da", "capex", "fac", "ero_loss", "ai_net", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {"subs": ("Premium 訂閱數（期末）", "百萬"), "arpu": ("Premium ARPU（歐元／月；期初期末平均訂閱數推得）", "歐元"), "prem": ("Premium（訂閱）營收", "百萬歐元"),
         "admau": ("廣告支持 MAU（期末）", "百萬"), "adarpu": ("廣告 ARPU（歐元／月；期初期末平均廣告 MAU 推得）", "歐元"), "ads": ("Ad-Supported（廣告）營收", "百萬歐元"),
         "rev": ("合併營收", "百萬歐元"), "chk_seg": ("檢查：分部合計 − 合併營收", "百萬歐元"),
         "roy_r": ("音樂版稅占營收（FY2025 由公司支付金額推得；預測＝FY2025 − 情境下降 x 年數）", "%"), "roy": ("音樂版稅（估）", "百萬歐元"),
         "oc_r": ("其他營收成本占營收（播客、有聲書、影音、交付與支付）", "%"), "ocor": ("其他營收成本", "百萬歐元"),
         "cor": ("營收成本（音樂版稅＋其他營收成本）", "百萬歐元"), "gp": ("毛利", "百萬歐元"), "gm": ("毛利率", "%"),
         "ai_kept": ("其中留在公司的版稅節省（AI 生成音樂與市集計畫；＝營收 x (FY2026 版稅占比 − 當年)）", "百萬歐元"),
         "opx_r": ("營業費用占營收", "%"), "opx": ("營業費用（研發＋行銷＋管理）", "百萬歐元"),
         "oi": ("營業利益（IFRS；含股份薪酬與社會負擔）", "百萬歐元"), "om": ("營業利益率", "%"), "ebit": ("EBIT（DCF 用＝營業利益；股份薪酬計為費用）", "百萬歐元"),
         "sbc": ("股份基礎薪酬（營業利益內含；加回對照用）", "百萬歐元"), "da": ("折舊攤銷", "百萬歐元"), "capex": ("資本支出（購置物業及設備）", "百萬歐元"),
         "fac": ("侵蝕累積係數（無侵蝕 Premium 營收 ÷ 實際）", "倍"), "ero_loss": ("AI 稀釋與競爭侵蝕造成的 Premium 營收損失", "百萬歐元"),
         "ai_net": ("AI 淨效果（營業利益層：版稅節省 − 侵蝕損失 x 貢獻率）", "百萬歐元"),
         "nonop": ("財務淨額（實績年含匯兌與可交換票據公允價值變動；預測年＝In 頁 fin_net）", "百萬歐元"), "pbt": ("稅前利益", "百萬歐元"),
         "tax": ("所得稅", "百萬歐元"), "ni": ("稅後淨利", "百萬歐元"), "eps": ("EPS（淨利 ÷ 評價日股數，歐元／股；不預測買回）", "歐元")}
PCT = {"om", "gm", "roy_r", "oc_r", "opx_r"}
PR = {}
row = 9
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}（{'樂觀' if s=='A' else '基準' if s=='B' else '保守'}）", BOLD, HDR)
    row += 1
    rows = {}
    for k in BLOCK:
        rows[k] = row
        put(PL, f"A{row}", LABEL[k][0]); put(PL, f"B{row}", LABEL[k][1])
        row += 1
    PR[s] = rows
    row += 1
STD0 = row
scn = lambda s, key: f"In!$E${INR[key + '_' + s]}"
HY = lambda c, k: f"Hist!{c}{HR_[k]}"
KS = lambda c, k: f"Seg!{c}{KR[k]}"
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        if j < 3:
            hc = "CDE"[j]
            f["rev"] = f"={HY(hc, 'y_rev')}"; f["cor"] = f"={HY(hc, 'y_cor')}"; f["opx"] = f"={HY(hc, 'y_opx')}"
            f["oi"] = f"={HY(hc, 'y_oi')}"; f["sbc"] = f"={HY(hc, 'y_sbc')}"; f["da"] = f"={HY(hc, 'y_da')}"; f["capex"] = f"={HY(hc, 'y_capex')}"
            f["nonop"] = f"={HY(hc, 'y_finc')}-{HY(hc, 'y_fcost')}"; f["pbt"] = f"={HY(hc, 'y_pbt')}"; f["tax"] = f"={HY(hc, 'y_tax')}"; f["ni"] = f"={HY(hc, 'y_ni')}"
            f["subs"] = f"={KS(['C', 'D', 'H'][j], 'subs')}"; f["admau"] = f"={KS(['C', 'D', 'H'][j], 'admau')}"
            if j < 2:
                f["prem"] = f"={HY(hc, 'y_prem')}"; f["ads"] = f"={HY(hc, 'y_ads')}"
            else:
                f["prem"] = f"=Seg!K{SGR['prem']}"; f["ads"] = f"=Seg!K{SGR['ads']}"
                f["roy_r"] = f"={I('roy25')}"
        else:
            if j == 3:
                f["rev"] = f"=Q!P{QROW['rev']}"; f["cor"] = f"=Q!P{QROW['cor']}"; f["opx"] = f"=Q!P{QROW['opx']}"
                f["oi"] = f"=Q!P{QROW['oi']}"; f["sbc"] = f"=Q!P{QROW['sbc']}"; f["da"] = f"=Q!P{QROW['da']}"; f["capex"] = f"=Q!P{QROW['capex']}"
                f["nonop"] = f"=Q!P{QROW['finc']}-Q!P{QROW['fcost']}"; f["tax"] = f"=Q!P{QROW['tax']}"
                f["prem"] = f"=Seg!O{SGR['prem']}"; f["ads"] = f"=Seg!O{SGR['ads']}"
                f["subs"] = f"={KS('L', 'subs')}"; f["admau"] = f"={KS('L', 'admau')}"
                f["roy_r"] = f"={I('roy25')}"
                f["fac"] = 1
            else:
                f["subs"] = f"={p}{R['subs']}*(1+{path('sg27', 'sg32', c)}-{scn(s, 'erm')})"
                f["arpu"] = f"={p}{R['arpu']}*(1+{path('ag27', 'ag32', c)}-{scn(s, 'era')})"
                f["prem"] = f"=({p}{R['subs']}+{c}{R['subs']})/2*{c}{R['arpu']}*12"
                f["admau"] = f"={p}{R['admau']}*(1+{path('am27', 'am32', c)})"
                f["adarpu"] = f"={p}{R['adarpu']}*(1+{scn(s, 'adg27')}+({scn(s, 'adg32')}-{scn(s, 'adg27')})*{c}${CR})"
                f["ads"] = f"=({p}{R['admau']}+{c}{R['admau']})/2*{c}{R['adarpu']}*12"
                f["rev"] = f"={c}{R['prem']}+{c}{R['ads']}"
                f["roy_r"] = f"=${CL[3]}{R['roy_r']}-{scn(s, 'drr')}*{c}${TR}"
                f["oc_r"] = f"=${CL[3]}{R['oc_r']}+{path('oc_d27', 'oc_d32', c)}"
                f["ocor"] = f"={c}{R['rev']}*{c}{R['oc_r']}"
                f["cor"] = f"={c}{R['roy']}+{c}{R['ocor']}"
                f["ai_kept"] = f"={c}{R['rev']}*(${CL[3]}{R['roy_r']}-{c}{R['roy_r']})"
                f["opx_r"] = f"=${CL[3]}{R['opx_r']}+({I('opx32')}-${CL[3]}{R['opx_r']})*{c}${TR}/6"
                f["opx"] = f"={c}{R['rev']}*{c}{R['opx_r']}"
                f["oi"] = f"={c}{R['gp']}-{c}{R['opx']}"
                f["sbc"] = f"={I('sbc_pct')}*{c}{R['rev']}"
                f["da"] = f"={I('da_pct')}*{c}{R['rev']}"
                f["capex"] = f"={I('cx_pct')}*{c}{R['rev']}"
                f["nonop"] = f"={I('fin_net')}"
                f["tax"] = f"=MAX(0,{c}{R['pbt']})*{I('tax')}"
                f["fac"] = f"={p}{R['fac']}*(1+{scn(s, 'erm')})*(1+{scn(s, 'era')})"
                f["ero_loss"] = f"={c}{R['prem']}*({c}{R['fac']}-1)"
                f["ai_net"] = f"={c}{R['ai_kept']}-{c}{R['ero_loss']}*(1-{c}{R['roy_r']}-{c}{R['oc_r']})"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"
            f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["eps"] = f"={c}{R['ni']}/{I('sh_val')}"
        if 1 <= j <= 3:
            f["arpu"] = f"={c}{R['prem']}/(({p}{R['subs']}+{c}{R['subs']})/2)/12"
            f["adarpu"] = f"={c}{R['ads']}/(({p}{R['admau']}+{c}{R['admau']})/2)/12"
        if j >= 2:
            f["roy"] = f"={c}{R['rev']}*{c}{R['roy_r']}"
        if 2 <= j <= 3:
            f["oc_r"] = f"={c}{R['cor']}/{c}{R['rev']}-{c}{R['roy_r']}"
            f["ocor"] = f"={c}{R['cor']}-{c}{R['roy']}"
        f["chk_seg"] = f"={c}{R['prem']}+{c}{R['ads']}-{c}{R['rev']}"
        f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        f["ebit"] = f"={c}{R['oi']}"
        f["gp"] = f"={c}{R['rev']}-{c}{R['cor']}"
        f["gm"] = f"={c}{R['gp']}/{c}{R['rev']}"
        if j <= 3:
            f["opx_r"] = f"={c}{R['opx']}/{c}{R['rev']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.00" if k in ("arpu", "fac", "eps") else ("0.000" if k == "adarpu" else "#,##0.0"))
for ref in IN_FIX:
    IN[ref].value = IN[ref].value.replace("{REVB}", str(PR["B"]["rev"]))

# 標準損益表（情境 B）
row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；IFRS 合併，百萬歐元，EPS 歐元／股）", BOLD, HDR)
row += 1
put(PL, f"A{row}", "項目", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{row}", y, BOLD, HDR)
STDH = row
row += 1
RB = PR["B"]
IX = {}
std_def = [("rev", "營收", "百萬歐元", lambda c, j: f"={c}{RB['rev']}"), ("yoy", "營收年增率", "%", lambda c, j: (f"={c}{{rev}}/{CL[j-1]}{{rev}}-1" if j > 0 else None)),
           ("cogs", "營業成本（營收成本，含音樂版稅）", "百萬歐元", lambda c, j: f"={c}{RB['cor']}"), ("gp", "毛利", "百萬歐元", lambda c, j: f"={c}{RB['gp']}"), ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
           ("opx", "營業費用", "百萬歐元", lambda c, j: f"={c}{RB['opx']}"), ("oi", "營業利益", "百萬歐元", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（財務淨額）", "百萬歐元", lambda c, j: f"={c}{RB['nonop']}"), ("pti", "稅前利益", "百萬歐元", lambda c, j: f"={c}{RB['pbt']}"),
           ("tax", "所得稅", "百萬歐元", lambda c, j: f"={c}{RB['tax']}"),
           ("ni", "稅後淨利（合計）", "百萬歐元", lambda c, j: f"={c}{RB['ni']}"), ("nia", "稅後淨利（歸屬母公司）", "百萬歐元", lambda c, j: f"={c}{RB['ni']}"),
           ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（淨利 ÷ 評價日股數，歐元／股；FY2023A–FY2025A 未列，實績稀釋 EPS 見股東更新）", "歐元", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
for k, lab, unit, fn in std_def:
    IX[k] = row
    row += 1
for k, lab, unit, fn in std_def:
    rr_ = IX[k]
    put(PL, f"A{rr_}", lab); put(PL, f"B{rr_}", unit)
    for j in range(10):
        c = CL[j]
        v = fn(c, j)
        if v is None: continue
        cell = put(PL, f"{c}{rr_}", v.format(**IX))
        cell.number_format = "0.0%" if unit == "%" else ("0.00" if k == "eps" else "#,##0.0")
put(PL, f"A{row}", "比率（表尾）", BOLD)
row += 1
RID = {}
for k, lab in (("r_rev", "營收年增率"), ("r_gm", "毛利率"), ("r_opm", "營業利益率"), ("r_nm", "淨利率"), ("r_niy", "淨利年增率")):
    RID[k] = row
    put(PL, f"A{row}", lab); put(PL, f"B{row}", "%")
    for j in range(10):
        c = CL[j]
        v = {"r_rev": (f"={c}{IX['rev']}/{CL[j-1]}{IX['rev']}-1" if j else None), "r_gm": f"={c}{IX['gm']}", "r_opm": f"={c}{IX['opm']}", "r_nm": f"={c}{IX['nm']}",
             "r_niy": (f"=IF({CL[j-1]}{IX['ni']}<=0,\"N/M\",{c}{IX['ni']}/{CL[j-1]}{IX['ni']}-1)" if j else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：IFRS 合併；營業利益含股份薪酬與社會負擔（隨股價波動的薪資稅）。實績年財務淨額含匯兌、可交換票據公允價值變動（2025 年上半年損失約 700），預測年只計現金收益減租賃利息。FY2025 稅率約 0.5%（遞延所得稅資產認列）。EPS＝淨利 ÷ 評價日股數（不預測買回）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × FY2023A–FY2032E；差額，百萬歐元）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：版稅＋其他營收成本 − 營收成本（絕對值最大者，FY2025A 起）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['roy']}+{c}{PR[s]['ocor']}-{c}{PR[s]['cor']})" for c in CL[2:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股份薪酬已計為費用、不加回；虧損年度不認列稅盾；百萬歐元）", BOLD)
put(DC, "A2", "金額百萬歐元。期中折現；FY2026 只計評價日（2026-09-30）之後的第四季 stub（Q 頁 O 欄：營業利益、折舊攤銷、資本支出）。IFRS 16 下租賃本金付款不在 FCFF 內：既有租賃負債在股權橋扣除，未來新增租賃以近四季本金付款占營收比推估、併入資本支出列扣除。NOPAT＝EBIT − MAX(0, EBIT) x 稅率（DCF 規格 v1.1）。收支關卡取全年 FCFF。", None)
put(DC, "A4", "項目", BOLD, HDR); put(DC, "B4", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(DC, f"{CL[j]}4", y, BOLD, HDR)
put(DC, "A5", "期間占比（FY2026＝評價日至年底；其餘 1；FY2026 PV 用 stub 現金流，不乘此比例）")
put(DC, "A6", "折現期間（年，期中）")
put(DC, "A7", "折現因子（WACC）")
for j in range(3, 10):
    c = CL[j]
    if j == 3:
        put(DC, f"{c}5", f"=({I('fye26')}-{I('val_date')})/365", None, None, "0.000")
        put(DC, f"{c}6", f"={c}5/2", None, None, "0.000")
    else:
        put(DC, f"{c}5", 1, None, None, "0.000")
        put(DC, f"{c}6", f"=${CL[3]}5+{j-4}+0.5", None, None, "0.000")
    put(DC, f"{c}7", f"=1/(1+Val!$B$WACCROW)^{c}6", None, None, "0.0000")
DR = {}
row = 9
for s in "ABC":
    put(DC, f"A{row}", f"情境 {s}", BOLD, HDR)
    row += 1
    rows = {}
    for k, lab in (("oi", "EBIT（營業利益；股份薪酬計為費用；不含財務收入）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) × 稅率（虧損年度不認列稅盾）"), ("da", "＋折舊攤銷"),
                   ("cx", "− 資本支出與新增租賃（租賃本金付款推估）"), ("wc", "− 營運資金增加（負＝流入）"), ("fcff", "FCFF"),
                   ("stub", "FY2026 第四季 stub FCFF（Q4 EBIT 稅後 ＋ 折舊攤銷 − Q4 資本支出）"), ("pv", "FCFF 現值（FY2026 取 stub）"), ("int", "稅後利息（只算租賃負債 x 稅前負債成本 x (1 − 稅率)；未計現金利息收入，故偏保守）"),
                   ("div", "股利（Spotify 不發股利＝每股股利 x 流通股數 ÷ 匯率）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
        rows[k] = row
        put(DC, f"A{row}", lab)
        row += 1
    DR[s] = rows
    R = PR[s]
    for j in range(3, 10):
        c = CL[j]; p = CL[j - 1]
        put(DC, f"{c}{rows['oi']}", f"=PL!{c}{R['ebit']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['nopat']}", f"={c}{rows['oi']}-MAX(0,{c}{rows['oi']})*{I('tax')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['da']}", f"=PL!{c}{R['da']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['capex']}+{I('lease_pct')}*PL!{c}{R['rev']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        if j == 3:
            put(DC, f"{c}{rows['stub']}", f"=Q!O{QROW['oi']}-MAX(0,Q!O{QROW['oi']})*{I('tax')}+Q!O{QROW['da']}-Q!O{QROW['capex']}-{I('lease_pct')}*Q!O{QROW['rev']}-{c}{rows['wc']}*{c}5", None, None, "#,##0.0")
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['stub']}*{c}$7", None, None, "#,##0.0")
        else:
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*(Val!$B$KDROW)*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}*{I('sh_out')}/{I('fx')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['gap']}", f"={c}{rows['fcff']}-{c}{rows['int']}-{c}{rows['div']}", None, None, "#,##0.0")
    row += 1
DC.column_dimensions["A"].width = 60

# =====================================================================================
# CF 頁：收支關卡
# =====================================================================================
CF = S["CF"]
put(CF, "A1", "CF — 收支關卡（個股模型原則第 10 節第 63 條）：FY2026–FY2030 五年 FCFF − 稅後利息 − 股利 合計；三情境並排，B 為基準（百萬歐元）", BOLD)
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub；FY2026 含前三季實績期間）；股利＝0（Spotify 不發股利）；買回屬可裁量，不計入。稅後利息只算租賃負債利息，未計現金利息收入，故偏保守。")
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(CF, f"{L(j+1)}4", h, BOLD, HDR)
CFR = {}
rr = 5
for k, lab in (("fcff", "FY2026–FY2030 FCFF 合計"), ("int", "FY2026–FY2030 稅後利息 合計"), ("div", "FY2026–FY2030 股利 合計")):
    CFR[k] = rr
    put(CF, f"A{rr}", lab)
    for s, c in zip("ABC", "BCD"):
        put(CF, f"{c}{rr}", f"=SUM(DCF!{CL[3]}{DR[s][k]}:{CL[7]}{DR[s][k]})", None, None, "#,##0.0")
    rr += 1
CFR["gate"] = rr
put(CF, f"A{rr}", "收支關卡 A／B／C（FY2026–FY2030 FCFF − 稅後利息 − 股利 合計，百萬歐元）", BOLD)
for s, c in zip("ABC", "BCD"):
    put(CF, f"{c}{rr}", f"={c}{CFR['fcff']}-{c}{CFR['int']}-{c}{CFR['div']}", None, None, "#,##0.0")
CF.column_dimensions["A"].width = 70
# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
FXI = I("fx")
put(V, "A1", "Val — 目標價（股價基準日＋12 個月；美元／股）＝DCF（情境加權）x 權重 ＋ Comparable（同業中位 P/S x 相對倍數 x TTM 營收，情境加權）x 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），歐元現金流，評價日 2026-09-30，推到目標時點；股權橋＝EV＋現金及短期投資＋長期投資（騰訊音樂股權等）− 租賃負債，每股歐元以現價日 EURUSD 換成美元（不預測匯率）。"
         "Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），除以流通股數（基本；不加淨現金），同樣換成美元。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
r = 4
put(V, f"A{r}", "0.3 結論", BOLD); r += 1
for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k in ("tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "tier", "val_rating", "gate_val", "gate_chk", "rec"):
    VR[k] = r; r += 1
r += 1
put(V, f"A{r}", "0.2 折現率", BOLD); r += 1
for k, lab in (("rf", "無風險利率（德國 10 年期公債）"), ("rf_flag", "無風險利率基準日 vs 現價基準日（相差超過 2 個交易日標逾期）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ke", "股權成本 ke"), ("kd", "稅前負債成本（無風險利率＋利差）"),
               ("kdat", "稅後負債成本（租賃）"), ("emkt", "股權市值（百萬美元，現價 x 評價日股數）"), ("dmkt", "有息負債（百萬美元，租賃負債 x 匯率）"), ("we", "股權權重"), ("wacc", "WACC"),
               ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境；百萬歐元，每股值為美元）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝MAX(0, FY2032 NOPAT x (1 + g))（持續虧損不外推到永續）"), ("tv", "永續價值＝NOPAT(FY2033) x (1 − 再投資旗標 x g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋現金及短期投資（2026-09-30）"),
               ("lti", "＋長期投資（騰訊音樂股權等，公允價值）與應收融資租賃款"), ("debt", "− 租賃負債（有息負債）"), ("eqv", "股權價值（百萬歐元）"), ("shv", "每股價值（美元，評價日；歐元每股 x EURUSD）"), ("shvf", "加權用每股價值（美元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（美元；現金＋長期投資 − 租賃負債）"), ("dcf12", "DCF 情境價值推到 12 個月後（美元；加權用每股價值 x (1+ke) − 股利）"),
               ("tvck", "終值假設是否自洽（DCF 規格 v1.1 檢查列）：終端年（FY2032）EBIT 為正且情境企業價值排序 A≥B≥C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 股數（G6，與 PS／PSG 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（歷史 PS 與 PSG 讀數幾何平均，成長比用前瞻）"),
               ("ttm_el", "目標日在 FY2027 內已過比例（TTM＝比例 x FY2027E ＋ (1 − 比例) x FY2026E）"), ("rel", "相對倍數（前瞻成長比，Derived；rel_sw＝0 改近四季版 geo_base）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["sh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("ttm_t", "目標時點 TTM 營收（百萬歐元）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（百萬歐元）"), ("ps_ps", "主腿每股價值（美元，目標時點）＝Comparable 主腿")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", f"同業逐家：P/S（主腿；TTM 營收口徑，{PXD} 現價，資料日逐家標示）", BOLD); r += 1
VR["peh"] = r
for j, h in enumerate(["同業", "P/S（TTM）", "P/S 資料日", "會計準則與計價", "逾期", "群組", "TTM 營收季末"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
VR["peers"] = {}
for tk_, d_ in PSP["peers"].items():
    VR["peers"][tk_] = r
    put(V, f"A{r}", d_["name"]); put(V, f"B{r}", d_["ps"], BLUE, None, "0.00"); put(V, f"C{r}", datetime.date.fromisoformat(d_["d"]), None, None, "yyyy-mm-dd")
    put(V, f"D{r}", d_["acct"])
    put(V, f"E{r}", f'=IF(C{r}<{I("px_date")},"逾期（資料日早於現價日）","")'); put(V, f"F{r}", d_["grp"]); put(V, f"G{r}", d_["q"])
    r += 1
VR["peer_end"] = r - 1
r += 1
put(V, f"A{r}", "本公司現行倍數 vs 同業（G2 第 6 條，第 47 條）", BOLD); r += 1
for k, lab in (("own_ps", "本公司現行 P/S（現價 x 流通股〔基本〕÷（近四季營收 x EURUSD）；與同業 P/S 及歷史相對倍數庫同為基本股數口徑）"), ("own_ratio", "本公司現行倍數 ÷ 同業中位數"), ("own_rerate", "隱含重估（Comparable 目標價 ÷ 現價 − 1）"),
               ("own_pe", "本公司現行本益比（現價 ÷（情境 B FY2027E EPS x EURUSD））"),
               ("rm_geo", "歷史相對倍數資料庫 geo_base（TTM 成長比；PS 與 PSG 兩讀數幾何平均；Derived）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x TTM 成長比；資料庫）"),
               ("rm_g", f"　TTM 成長比（本公司 ÷ 同業中位的 TTM 營收年增；取 {RMG['growth_ratio']['quarter']} 季，同業 {RMG['growth_ratio']['n_peers']} 家：{'、'.join(RMG['growth_ratio']['peers_used'])}）"), ("rm_cg", f"　本公司 TTM 營收年增（{RMG['growth_ratio']['quarter']}；資料商美元換算序列，含匯率）"), ("rm_pg", "　同業中位 TTM 營收年增"), ("rm_div", "　兩讀數差異（相對；資料庫）"),
               ("rm_fg", "　本版前瞻成長比（模型情境 B FY2027E 營收年增〔歐元〕÷ 同業中位前瞻〔曆年 2027〕年增，In 頁 rm_pg）"), ("rm_fpsg", "　本版前瞻 PSG 讀數（PSG 歷史中位 x 前瞻成長比）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "DCF 與 Comparable 落差分解（情境 B，每股，美元；G2 第 8 條）", BOLD); r += 1
for k, lab in (("gp_gap", "落差＝Comparable − DCF（目標時點；加權用 DCF）"), ("gp_sbc", "其中股票薪酬（加回版 DCF − 標準 DCF；評價日每股；P/S 主腿為股權口徑、不扣股票薪酬）"),
               ("gp_lev", "其中槓桿（P/S 主腿不加非營運資產 − DCF 含淨現金與長期投資；每股）"),
               ("gp_rerate", "其中相對倍數重估（相對倍數由現行本公司÷同業中位回到 rel_mult 的主腿每股差）"),
               ("gp_mult", "其中倍數與口徑（現行 P/S 乘目標時點 TTM 營收 − 加回版 DCF 企業價值，每股）"),
               ("gp_time", "其中時點（DCF 由評價日推到目標時點並扣股利的差；P/S 主腿直接在目標時點）"), ("gp_chk", "檢查：分項合計 − 落差"),
               ("gp_dcfmult", "DCF 隱含 P/S（DCF 目標時點股權價值 ÷（TTM 營收 x EURUSD））")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（分母＝情境 B 模型 EPS x EURUSD）"),
               ("gate_A", "收支合計 A（百萬歐元，CF 頁）"), ("gate_B", "收支合計 B"), ("gate_C", "收支合計 C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（營業利益層：版稅節省 − 侵蝕損失 x 貢獻率）FY2032E：A／B／C（百萬歐元）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "留在公司的版稅節省 FY2032E：A／B／C（百萬歐元）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E：情境 A − 情境 C（百萬歐元）"); r += 1
VR["kl_B"] = r; put(V, f"A{r}", "AI 稀釋與競爭侵蝕造成的 Premium 營收損失 FY2032E：A／B／C（百萬歐元）"); r += 1
VR["kn_B"] = r; put(V, f"A{r}", "FY2032E 營業利益率：A／B／C"); r += 1
VR["gm32"] = r; put(V, f"A{r}", "FY2032E 毛利率：A／B／C"); r += 1
VR["ai_ref"] = r; put(V, f"A{r}", "訂閱與廣告：FY2032E Premium 訂閱數（B＝百萬，情境 B）、Premium ARPU（C＝歐元／月，情境 B）、廣告占營收（D）"); r += 1

put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['rf_flag']}", f'=IF(ABS(NETWORKDAYS(MIN({I("rf_date")},{I("px_date")}),MAX({I("rf_date")},{I("px_date")}))-1)>2,"逾期（取值日 '+RF['date']+'）","未逾期（取值日 '+RF['date']+'）")')
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"=B{VR['rf']}+{I('kd_sp')}", None, None, "0.00%")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}*{FXI}", None, None, "#,##0")
put(V, f"B{VR['kdat']}", f"=B{VR['kd']}*(1-{I('tax')})", None, None, "0.00%")
put(V, f"B{VR['emkt']}", f"={I('px')}*{I('sh_val')}", None, None, "#,##0")
put(V, f"B{VR['we']}", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})", None, None, "0.0%")
put(V, f"B{VR['wacc']}", f"=B{VR['we']}*B{VR['ke']}+(1-B{VR['we']})*B{VR['kdat']}", None, None, "0.00%")
put(V, f"B{VR['ronic']}", f"=B{VR['wacc']}", None, None, "0.00%")
put(V, f"B{VR['g']}", f"={I('g_tv')}", None, None, "0.0%")
for j in range(3, 10):
    DC[f"{CL[j]}7"].value = DC[f"{CL[j]}7"].value.replace("WACCROW", str(VR["wacc"]))
    for s in "ABC":
        c_ = DC[f"{CL[j]}{DR[s]['int']}"]
        c_.value = c_.value.replace("KDROW", str(VR["kd"]))
SCOL = {"A": "B", "B": "C", "C": "D"}
Tyrs = f"(({I('tp_date')}-{I('val_date')})/365)"
put(V, f"B{VR['rel']}", f"={I('rel_adj')}", None, None, "0.00")
put(V, f"B{VR['ps_med']}", f"={I('ps_med_in')}", None, None, "0.00")
put(V, f"C{VR['ps_med']}", f"=MEDIAN(B{VR['peers'][list(PSP['peers'])[0]]}:B{VR['peer_end']})", None, None, "0.00")
put(V, f"D{VR['ps_med']}", f'=IF(ABS(C{VR["ps_med"]}-B{VR["ps_med"]})<0.005,"核對：與同業表中位一致","核對：不一致（高案覆寫或表內更動）")')
put(V, f"B{VR['ps_x']}", f"=B{VR['ps_med']}*B{VR['rel']}", None, None, "0.000")
put(V, f"B{VR['ttm_el']}", f"=({I('tp_date')}-{I('fye26')})/365", None, None, "0.000")
NONOP_KEYS = ("ncash", "lti", "debt")
for s in "ABC":
    c = SCOL[s]; D_ = DR[s]; R = PR[s]
    nsum = "+".join(f"{c}{VR[k]}" for k in NONOP_KEYS)
    put(V, f"{c}{VR['pvx']}", f"=SUM(DCF!{CL[3]}{D_['pv']}:{CL[9]}{D_['pv']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['nop33']}", f"=MAX(0,DCF!{CL[9]}{D_['nopat']}*(1+$B${VR['g']}))", None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-{I('tv_reinv')}*$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f'=IF({c}{VR["ev"]}<=0,"N/M",{c}{VR["pvtv"]}/{c}{VR["ev"]})', None, None, "0.0%")
    put(V, f"{c}{VR['evf']}", f"=IF({I('ev_floor')}=1,MAX(0,{c}{VR['ev']}),{c}{VR['ev']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ncash']}", f"={I('cash_c')}+{I('sti')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['lti']}", f"={I('lti')}+{I('lease_r')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-{I('debt0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{nsum}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['eqv']}/{I('sh_val')}*{FXI}", None, None, "0.00")
    put(V, f"{c}{VR['shvf']}", f"=({c}{VR['evf']}+{nsum})/{I('sh_val')}*{FXI}", None, None, "0.00")
    put(V, f"{c}{VR['nonop_ps']}", f"=({nsum})/{I('sh_val')}*{FXI}", None, None, "0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shvf']}*(1+$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{CL[4]}{R['rev']}+(1-$B${VR['ttm_el']})*PL!{CL[3]}{R['rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{I('sh_out')}*{FXI}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_kept']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl_B']}", f"=PL!{CL[9]}{R['ero_loss']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kn_B']}", f"=PL!{CL[9]}{R['om']}", None, None, "0.0%")
    put(V, f"{c}{VR['gm32']}", f"=PL!{CL[9]}{R['gm']}", None, None, "0.0%")
_ebt = [f"PL!{CL[9]}{PR[s]['ebit']}" for s in "ABC"]
put(V, f"B{VR['tvck']}", f'=IF(AND({_ebt[0]}>0,{_ebt[1]}>0,{_ebt[2]}>0,B{VR["ev"]}>=C{VR["ev"]},C{VR["ev"]}>=D{VR["ev"]}),"自洽","終值假設不自洽：該情境 DCF 不作估值依據")')
put(V, f"B{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['subs']}", None, None, "#,##0")
put(V, f"C{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['arpu']}", None, None, "0.00")
put(V, f"D{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['ads']}/PL!{CL[9]}{PR['B']['rev']}", None, None, "0.0%")
put(V, f"B{VR['own_ps']}", f"={I('px')}*{I('sh_out')}/(Q!N{QROW['rev']}*{FXI})", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['own_pe']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['px']}/(PL!{CL[4]}{PR['B']['eps']}*{FXI}))", None, None, "0.0")
for k_, v_, f_ in (("rm_geo", RMG["geo_base"], "0.000"), ("rm_ps", RMG["ps_reading"], "0.000"), ("rm_psg", RMG["psg_reading"], "0.000"), ("rm_g", RMG["growth_ratio"]["value"], "0.000"),
                   ("rm_cg", RMG["growth_ratio"]["company_g"], "0.0%"), ("rm_pg", RMG["growth_ratio"]["peer_median_g"], "0.0%"), ("rm_div", RMG["divergence"], "0.0%")):
    put(V, f"B{VR[k_]}", v_, BLUE, None, f_)
put(V, f"B{VR['rm_fg']}", f"=(PL!G{PR['B']['rev']}/PL!F{PR['B']['rev']}-1)/{I('rm_pg')}", None, None, "0.000")
put(V, f"B{VR['rm_fpsg']}", f"={I('rm_psgh')}*B{VR['rm_fg']}", None, None, "0.000")
put(V, f"B{VR['wsum']}", f"={I('tpw_A')}+{I('tpw_B')}+{I('tpw_C')}", None, None, "0%")
put(V, f"B{VR['per']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['tp']}/(PL!{CL[4]}{PR['B']['eps']}*{FXI}))", None, None, "0.0")
put(V, f"B{VR['tpdcf']}", f"={I('tpw_A')}*B{VR['dcf12']}+{I('tpw_B')}*C{VR['dcf12']}+{I('tpw_C')}*D{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['tpcomp']}", f"={I('tpw_A')}*B{VR['ps_ps']}+{I('tpw_B')}*C{VR['ps_ps']}+{I('tpw_C')}*D{VR['ps_ps']}", None, None, "0.00")
put(V, f"B{VR['tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "0.00")
put(V, f"B{VR['px']}", f"={I('px')}", None, None, "0.00")
put(V, f"B{VR['cons']}", f"={I('cons_tp')}", None, None, "0.00")
put(V, f"B{VR['up']}", f"=B{VR['tp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['upc']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['tier']}", f'=IF(B{VR["up"]}>0.5,"> +50%",IF(B{VR["up"]}>0.25,"+25% 至 +50%",IF(B{VR["up"]}>=-0.25,"−25% 至 +25%",IF(B{VR["up"]}>=-0.5,"−50% 至 −25%","< −50%"))))')
put(V, f"B{VR['val_rating']}", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
put(V, f"B{VR['gate_val']}", f"=B{VR['gate_B']}", None, None, "#,##0.0")
put(V, f"B{VR['gate_chk']}", f'=IF(B{VR["gate_val"]}<0,"不通過","通過")')
put(V, f"B{VR['rec']}", f'=IF(AND(B{VR["gate_val"]}<0,OR(B{VR["val_rating"]}="買進",B{VR["val_rating"]}="強力買進")),"收支不足",B{VR["val_rating"]})')
notes = {"tpdcf": "三情境 DCF 推到目標時點（無股利），依權重 25／50／25 加權", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 流通股數（基本）x EURUSD；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"SPOT {PXD} 收盤（Yahoo Finance 日線，單一來源）", "cons": "StockAnalysis（頁面更新 2026-11-09）：41 位分析師平均；只作對照",
         "up": "", "upc": "", "tier": "五級固定規則", "val_rating": "僅依上檔空間級距", "gate_val": "同 CF 頁收支關卡 B（FY2026–FY2030 FCFF − 稅後利息 − 股利，百萬歐元）", "gate_chk": "合計小於 0＝不通過；先看收支再看估值（原則第 63 條）", "rec": "收支關卡不通過且估值評等為買進或強力買進時為收支不足（原則第 63 條）；其餘＝估值評等"}
labs = {"tpdcf": "DCF 目標價（情境加權）", "tpcomp": "Comparable 目標價（P/S 主腿，情境加權）", "tp": "目標價（DCF 與 Comparable 加權）", "px": f"現價（{PXD} 收盤）", "cons": "市場共識目標價（對照）",
        "up": "上檔空間：加權目標價", "upc": "上檔空間：Comparable 目標價", "tier": "上檔空間級距", "val_rating": "估值評等（依加權目標價上檔空間）", "gate_val": "入不敷出判定用收支合計（百萬歐元，FY2026–FY2030）", "gate_chk": "入不敷出判定", "rec": "投資建議"}
for k in labs:
    put(V, f"A{VR[k]}", labs[k]); put(V, f"E{VR[k]}", notes[k])
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 70; V.column_dimensions["D"].width = 40

# =====================================================================================
# RevDCF
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2028–FY2032 統一 EBIT 利益率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2028–FY2032 EBIT 利益率為線性（EBIT 為正時），故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2032 利益率線性變動。現價隱含 EV＝現價市值 ÷ EURUSD 扣現金、短期投資與長期投資，加租賃負債（百萬歐元）。另列 Comparable 的隱含倍數與現價的對照。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（美元）"), ("eqt", "現價隱含股權價值（百萬美元）"), ("evr", "現價隱含企業價值 EV（百萬歐元；扣現金、短期投資與長期投資，加租賃負債）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 EBIT 利益率"), ("m0", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"), ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷（目標時點 TTM 營收 x EURUSD））"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬歐元）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}/{FXI}-{I('cash_c')}-{I('sti')}-{I('lti')}-{I('lease_r')}+{I('debt0')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RBd['rev']}*(1-{I('tax')})+DCF!{c}{DB['da']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['wc']})*DCF!{c}$7")
    parts.append(f"({m})*PL!{CL[9]}{RBd['rev']}*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-{I('tv_reinv')}*Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr("0"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr("1"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RBd['ebit']}/PL!{c}{RBd['rev']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['ps_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"={I('px')}*{I('sh_out')}/(Val!C{VR['ttm_t']}*{FXI})", None, None, "0.00")
put(RV, f"B{RVR['smod']}", f"=Val!B{VR['ps_x']}", None, None, "0.00")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RBd['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 EBIT 利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型情境 B 平均 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 百萬歐元，現價 P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC_ = S["Recon"]
put(RC_, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC_, "A2", "公司指引（Q3'26 股東更新，2026-10-22）：Q4'26 營收約 52 億歐元、毛利率 33.8%、營業利益 820（不含 2026-12-09 宣布的裁員費用 40–45）、Premium 訂閱數 316 百萬、MAU 818 百萬。共識：StockAnalysis（頁面更新 2026-11-09）。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "指引或共識", "差距（模型 ÷ 對照 − 1）", "說明"]):
    put(RC_, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, yr, mod, cons, note, fm in (("q4rev", "Q4'26 營收", "Q4'26E", f"=Q!O{QROW['rev']}", f"={I('g_q4rev')}", "對照公司指引（Interested-party；指引為整數億歐元）", "#,##0.0"),
                                        ("q4gm", "Q4'26 毛利率", "Q4'26E", f"=Q!O{QROW['gp']}/Q!O{QROW['rev']}", f"={I('g_q4gm')}", "對照公司指引", "0.0%"),
                                        ("q4oi", "Q4'26 營業利益（模型含裁員費用；對照＝指引 − 裁員費用）", "Q4'26E", f"=Q!O{QROW['oi']}", f"={I('g_q4oi')}-{I('restr')}", "指引 820 未含裁員費用；對照值已扣", "#,##0.0"),
                                        ("q4subs", "Q4'26 Premium 訂閱數（百萬）", "Q4'26E", f"=Seg!L{KR['subs']}", f"={I('g_q4subs')}", "對照公司指引", "#,##0.0"),
                                        ("rev26", "合併營收", "FY2026E", f"=PL!{CL[3]}{RBd['rev']}", f"={I('cons_rev26')}", "共識：StockAnalysis 平均", "#,##0.0"),
                                        ("oi26", "營業利益", "FY2026E", f"=PL!{CL[3]}{RBd['oi']}", f"={I('cons_oi26')}", "共識：StockAnalysis 年度表（可能不含裁員費用）", "#,##0.0"),
                                        ("rev27", "合併營收", "FY2027E", f"=PL!{CL[4]}{RBd['rev']}", f"={I('cons_rev27')}", "共識：StockAnalysis 摘要框", "#,##0.0"),
                                        ("eps27", "EPS（歐元／股）", "FY2027E", f"=PL!{CL[4]}{RBd['eps']}", f"={I('cons_eps27')}", "模型為 IFRS、以評價日股數、不預測買回；共識為非 IFRS，口徑不同", "0.00")):
    RCR[k] = r
    put(RC_, f"A{r}", lab); put(RC_, f"B{r}", yr)
    put(RC_, f"C{r}", mod, None, None, fm)
    put(RC_, f"D{r}", cons, None, None, fm); put(RC_, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    put(RC_, f"F{r}", note)
    r += 1
r += 1


def FX(*parts):
    """組公式：字串＝文字常值（每段 ≤ 200 字元，超過自動拆段以 & 串接，G11 第 8 條）；('e', 運算式)＝運算式。"""
    out = []
    for p in parts:
        if isinstance(p, tuple):
            out.append(p[1])
        else:
            t = p.replace('"', '""')
            for i in range(0, len(t), 200):
                out.append('"' + t[i:i + 200] + '"')
    return "=" + "&".join(out)


def e(x): return ("e", x)


T0 = lambda ref, f: e(f'TEXT({ref},"{f}")')
RCR["t30"] = r
put(RC_, f"A{r}", "公司 2030 目標（投資人日 2026-05-21，Interested-party）vs 模型 FY2030E", BOLD)
for c_, h_ in zip("BCDEF", ("情境 A", "情境 B", "情境 C", "公司目標", "說明")):
    put(RC_, f"{c_}{r}", h_, BOLD)
r += 1
for k, lab, fn_, tk_, note, fm in (("t30g", "營收年複合成長 FY2025–FY2030E", lambda R_: f"=(PL!{CL[7]}{R_['rev']}/PL!{CL[2]}{R_['rev']})^(1/5)-1", "tg_g", "公司說 mid-teens，以 15% 表示；公司口徑為固定匯率，模型不預測匯率", "0.0%"),
                                   ("t30m", "營業利益率 FY2030E", lambda R_: f"=PL!{CL[7]}{R_['om']}", "tg_om", "公司目標為高於 20%", "0.0%"),
                                   ("t30gm", "毛利率 FY2030E", lambda R_: f"=PL!{CL[7]}{R_['gm']}", "tg_gm", "公司目標 35%–40%，列下緣", "0.0%")):
    RCR[k] = r
    put(RC_, f"A{r}", lab)
    for s_, c_ in zip("ABC", "BCD"): put(RC_, f"{c_}{r}", fn_(PR[s_]), None, None, fm)
    put(RC_, f"E{r}", f"={I(tk_)}", None, None, fm); put(RC_, f"F{r}", note)
    r += 1
r += 1
RCR["arm"] = r
put(RC_, f"A{r}", "推得 Premium ARPU（歐元／月）vs 公司揭露 ARPU（Q1'26–Q3'26，同為重編後口徑）", BOLD)
for c_, h_ in zip("CDEF", ("推得 ARPU（Derived，期初期末平均訂閱數）", "公司揭露 ARPU（Verified，日平均訂閱數）", "差距", "說明")):
    put(RC_, f"{c_}{r}", h_, BOLD)
r += 1
for q, col in (("Q1'26", "I"), ("Q2'26", "J"), ("Q3'26", "K")):
    put(RC_, f"A{r}", q); put(RC_, f"C{r}", f"=Seg!{col}{KR['arpu']}", None, None, "0.00"); put(RC_, f"D{r}", f"=Seg!{col}{KR['arpu_rep']}", None, None, "0.00")
    put(RC_, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    put(RC_, f"F{r}", "平均方式不同（模型取期初期末平均，公司取日平均）；年度 ARPU 同法推得")
    r += 1
r += 1
RCR["tpc"] = r
put(RC_, f"A{r}", "目標價對照（Interested-party，賣方預估）", BOLD); r += 1
put(RC_, f"A{r}", "共識平均目標價（StockAnalysis，頁面更新 2026-11-09）"); put(RC_, f"D{r}", f"={I('cons_tp')}", None, None, "0.00"); put(RC_, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC_, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC_, f"F{r}", "41 位分析師；中位 648.85、低 453.19、高 740.14")
r += 2
RCR["rv"] = r
put(RC_, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC_, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC_, f"C{r}", SOL["label"] if SOL else "待 sens_spotify.py 反解"); put(RC_, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
r += 1
RCR["solve_val"] = r
put(RC_, f"A{r}", "反解值（整本重算，割線法）"); put(RC_, f"C{r}", SOL["x"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC_, f"D{r}", SOL["base"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC_, f"E{r}", "=IF(D{0}=\"\",\"\",C{0}/D{0}-1)".format(r), None, None, "0.0%"); put(RC_, f"F{r}", "C＝反解值、D＝基準、E＝相對基準")
r += 1
RCR["solve_chk"] = r
put(RC_, f"A{r}", "反解後加權目標價（核對：應等於現價）"); put(RC_, f"C{r}", SOL["tp"] if SOL else None, None, None, "0.00"); put(RC_, f"D{r}", f"=Val!B{VR['px']}", None, None, "0.00"); put(RC_, f"F{r}", "本列為重算靜態值，In 頁改動後須重跑敏感度與反解腳本")
r += 2
RCR["sbc"] = r
put(RC_, f"A{r}", "DCF（股票薪酬加回）讀數（G4 第 2 條；只作對照，不進加權目標價；股票薪酬占營收取近四季 Derived）", BOLD); r += 1
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C", "說明"]):
    put(RC_, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SB = {}
for k, lab in (("pv", "股票薪酬加回的明確期現值（百萬歐元）"), ("tv", "股票薪酬加回的永續價值現值（百萬歐元）"), ("eqv", "股權價值（加回後；EV 下限依 ev_floor；百萬歐元）"), ("shv", "每股價值（美元，評價日）"), ("d12", "推到目標時點（美元）")):
    SB[k] = r; put(RC_, f"A{r}", lab); r += 1
for s_, c_ in zip("ABC", "BCD"):
    Rr, Dd = PR[s_], DR[s_]
    put(RC_, f"{c_}{SB['pv']}", "=" + "+".join(f"{I('sbc_pct')}*PL!{CL[j]}{Rr['rev']}*DCF!{CL[j]}$5*DCF!{CL[j]}$7" for j in range(3, 10)), None, None, "#,##0.0")
    put(RC_, f"{c_}{SB['tv']}", f"={I('sbc_pct')}*PL!{CL[9]}{Rr['rev']}*(1+Val!$B${VR['g']})*(1-{I('tv_reinv')}*Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(RC_, f"{c_}{SB['eqv']}", f"=Val!{c_}{VR['eqv']}-Val!{c_}{VR['ev']}+IF({I('ev_floor')}=1,MAX(0,Val!{c_}{VR['ev']}+{c_}{SB['pv']}+{c_}{SB['tv']}),Val!{c_}{VR['ev']}+{c_}{SB['pv']}+{c_}{SB['tv']})", None, None, "#,##0.0")
    put(RC_, f"{c_}{SB['shv']}", f"={c_}{SB['eqv']}/{I('sh_val')}*{FXI}", None, None, "0.00")
    put(RC_, f"{c_}{SB['d12']}", f"={c_}{SB['shv']}*(1+Val!$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
put(RC_, f"E{SB['pv']}", "股票薪酬加回＝占營收比 x 營收，加到 FCFF（FY2026 取第四季約四分之一年）；永續價值同比例")
RCR["sbc_tp"] = r
put(RC_, f"A{r}", "DCF 目標價（股票薪酬加回，情境加權）"); put(RC_, f"B{r}", f"={I('tpw_A')}*B{SB['d12']}+{I('tpw_B')}*C{SB['d12']}+{I('tpw_C')}*D{SB['d12']}", None, None, "0.00"); put(RC_, f"E{r}", "對照：標準 DCF 目標價見 Val 頁；不進加權目標價"); r += 1
RCR["sbc_tp2"] = r
put(RC_, f"A{r}", "加權目標價（以加回後 DCF 代入，診斷對照）"); put(RC_, f"B{r}", f"={I('w_dcf')}*B{RCR['sbc_tp']}+(1-{I('w_dcf')})*Val!B{VR['tpcomp']}", None, None, "0.00"); put(RC_, f"E{r}", "只作對照"); r += 2
_ttm = f"C{VR['ttm_t']}"
_sh = I('sh_out')   # P/S 主腿與落差分解用流通股數（基本）；DCF 每股仍用稀釋
put(V, f"B{VR['gp_gap']}", f"=C{VR['ps_ps']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_sbc']}", f"=Recon!C{SB['shv']}-C{VR['shvf']}", None, None, "0.00")
put(V, f"B{VR['gp_lev']}", f"=-C{VR['nonop_ps']}", None, None, "0.00")
put(V, f"B{VR['gp_rerate']}", f"=B{VR['ps_med']}*(B{VR['rel']}-B{VR['own_ratio']})*{_ttm}/{_sh}*{FXI}", None, None, "0.00")
put(V, f"B{VR['gp_mult']}", f"=B{VR['own_ratio']}*B{VR['ps_med']}*{_ttm}/{_sh}*{FXI}-(Recon!C{SB['shv']}-C{VR['nonop_ps']})", None, None, "0.00")
put(V, f"B{VR['gp_time']}", f"=C{VR['shvf']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_chk']}", f"=B{VR['gp_sbc']}+B{VR['gp_lev']}+B{VR['gp_rerate']}+B{VR['gp_mult']}+B{VR['gp_time']}-B{VR['gp_gap']}", None, None, "0.000")
put(V, f"B{VR['gp_dcfmult']}", f"=C{VR['dcf12']}*{_sh}/({_ttm}*{FXI})", None, None, "0.00")
for _k in ("gp_sbc", "gp_lev", "gp_rerate", "gp_mult", "gp_time"):
    put(V, f"E{VR[_k]}", {"gp_sbc": "＝Recon 頁加回版每股價值（情境 B，評價日）− 標準 DCF 加權用每股價值（G12 第 3 條）", "gp_lev": "＝−情境 B 非營運資產每股（DCF 含淨現金與長期投資、P/S 主腿不加）",
                          "gp_rerate": "＝同業中位 P/S x (rel_mult − 現行本公司÷同業中位) x 目標時點 TTM 營收 ÷ 股數 x EURUSD；rel_mult＝In 頁相對倍數", "gp_mult": "＝現行 P/S（本公司÷同業中位 x 同業中位）x 目標時點 TTM 營收 ÷ 股數 x EURUSD − 加回版 DCF 企業價值每股（含下限）",
                          "gp_time": "＝加權用每股價值（評價日）− DCF 推到目標時點"}[_k])
put(RC_, f"A{r}", "未找到：音樂版稅金額與占比（只有「支付超過 110 億美元」的說法）、AI 生成曲目播放占比與費率、Q4'24 與 FY2023–FY2024 重編後分部、各地區營收與 ARPU、FY2027–FY2028 共識明細（見研究包）。")
RC_.column_dimensions["A"].width = 70; RC_.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。組合案另列：侵蝕組合案（情境 B 侵蝕改用情境 C 值）、版稅組合案、美國 rf 版本、相對倍數近四季版（rel_sw＝0）、獲利期窗口與現行倍數。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，百萬歐元）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_DEF = []
for row_ in IN_ROWS:
    if row_[0] == "#": continue
    k, lab, unit, lo, base, hi = row_[:6]
    if k in NAMES_SCN or k in SENS_SKIP or k in SENS_NOMODEL: continue
    for side, v in (("低", lo), ("高", hi)):
        if v is None or (not isinstance(base, str) and base == v): continue
        if isinstance(v, str): continue
        if k == "ps_med_in" and side == "低": continue
        SENS_DEF.append((k, side, {k: v}, lab, f"基準 → {v}"))
SENS_DEF.append(("rel_adj,ps_only", "高", {"rel_adj": RMG["sens"]["ps_only"]}, "相對倍數只用 PS 讀數（歷史相對中位）", f"rel_adj＝{RMG['sens']['ps_only']:.3f}"))
SENS_DEF.append(("rel_adj,psg_only", "低", {"rel_adj": RMG["sens"]["psg_only"]}, "相對倍數只用 PSG 讀數（資料庫 TTM 成長比）", f"rel_adj＝{RMG['sens']['psg_only']:.3f}"))
SENS_DEF.append(("rel_adj,one", "高", {"rel_adj": 1.0}, "相對倍數＝1.00（G16 第 3 節第 5 條診斷案）", "rel_adj＝1.000"))
_own = PSP["own_ps"] / PSP["peer_median_ps"]
SENS_DEF.append(("rel_adj,now", "高", {"rel_adj": round(_own, 4)}, "相對倍數＝現行本公司÷同業中位（市場現在給的相對倍數；診斷案）", f"rel_adj＝{_own:.3f}"))
for k_, lo_, hi_, lab_ in (("adg27_B", -0.02, 0.06, "情境 B 廣告 ARPU 年增 FY2027（低＝C 值、高＝A 值）"), ("adg32_B", 0.01, 0.05, "情境 B 廣告 ARPU 年增 FY2032（低＝C 值、高＝A 值）"),
                            ("erm_B", 0.015, 0.0, "情境 B 訂閱數年增侵蝕（低＝C 值 1.5 個百分點、高＝A 值 0）"), ("era_B", 0.015, 0.0, "情境 B ARPU 年增侵蝕（低＝C 值、高＝A 值）"),
                            ("drr_B", 0.0, 0.006, "情境 B 版稅占比每年下降（低＝C 值 0、高＝A 值 0.6 個百分點）")):
    SENS_DEF.append((k_ + ",scn", "低", {k_: lo_}, lab_, f"{k_}＝{lo_}"))
    SENS_DEF.append((k_ + ",scn", "高", {k_: hi_}, lab_, f"{k_}＝{hi_}"))
SENS_DEF.append(("tpw,bear", "低", {"tpw_A": 0.0, "tpw_B": 0.5, "tpw_C": 0.5}, "情境權重改為 A／B／C＝0／50／50", "tpw＝0／0.5／0.5"))
SENS_DEF.append(("tpw,bull", "高", {"tpw_A": 0.5, "tpw_B": 0.5, "tpw_C": 0.0}, "情境權重改為 A／B／C＝50／50／0", "tpw＝0.5／0.5／0"))
SENS_DEF.append(("grow_bull", "高", {"sg27": 0.09, "sg32": 0.07, "ag27": 0.07, "ag32": 0.055}, "成長組合案：訂閱數與 ARPU 年增 FY2027、FY2032 全取高值", "sg27＝0.09、sg32＝0.07、ag27＝0.07、ag32＝0.055"))
SENS_DEF.append(("grow_bear", "低", {"sg27": 0.05, "sg32": 0.02, "ag27": 0.02, "ag32": 0.01}, "成長組合案：訂閱數與 ARPU 年增 FY2027、FY2032 全取低值", "sg27＝0.05、sg32＝0.02、ag27＝0.02、ag32＝0.01"))
SENS_DEF.append(("margin_bull", "高", {"opx32": 0.13, "oc_d32": -0.019, "drr_B": 0.006}, "利潤率組合案：營業費用率 FY2032 13%、其他營收成本率 FY2032 較 FY2026E 降 1.9 個百分點、版稅占比每年降 0.6 個百分點", "opx32＝0.13、oc_d32＝−0.019、drr_B＝0.006"))
SENS_DEF.append(("all_bull", "高", {"sg27": 0.09, "sg32": 0.07, "ag27": 0.07, "ag32": 0.055, "opx32": 0.13, "oc_d32": -0.019, "drr_B": 0.006, "beta": 1.0082}, "多頭全組合：成長與利潤率全取高值、β 取低值（檢查現價需要多少條件同時成立）", "成長組合高＋利潤率組合高＋β＝1.008"))
_T30 = {"sg27": 0.09, "sg32": 0.07, "ag27": 0.07, "ag32": 0.055, "opx32": 0.13}
SENS_DEF.append(("tgt2030", "高", _T30, "公司 2030 目標達成：成長與營業費用率全取高值", "sg27＝0.09、sg32＝0.07、ag27＝0.07、ag32＝0.055、opx32＝0.13"))
SENS_DEF.append(("tgt2030,prof", "高", {**_T30, "rel_adj": round(RM_PROF["geo"], 6)}, "公司 2030 目標達成，且相對倍數取獲利期窗口", f"同上＋rel_adj＝{RM_PROF['geo']:.3f}"))
SENS_DEF.append(("tgt2030,noreinv", "高", {**_T30, "tv_reinv": 0}, "公司 2030 目標達成，且終值不扣再投資", "同 tgt2030＋tv_reinv＝0"))
SENS_DEF.append(("ero_bear", "低", {"erm_B": 0.015, "era_B": 0.015}, "侵蝕組合案：情境 B 的訂閱數與 ARPU 侵蝕改用情境 C 值（erm_B＝era_B＝0.015）", "erm_B、era_B＝C 值"))
SENS_DEF.append(("roy_bull", "高", {"drr_B": 0.006, "oc_d32": -0.019}, "版稅組合案：情境 B 版稅占比每年降 0.6 個百分點（A 值）且其他營收成本率取低值（drr_B＝0.006、oc_d32＝−0.019）", "drr_B＝0.006、oc_d32＝−0.019"))
SENS_DEF.append(("rf_us", "低", {"rf": sg("rf_us")[1]}, f"美國 rf 版本：rf 改用美國 10 年期 {sg('rf_us')[1]:.2%}（{sg('rf_us')[3]}；初版基準）", f"rf＝{sg('rf_us')[1]}"))
SENS_DEF.append(("rel_adj,prof", "高", {"rel_adj": round(RM_PROF["geo"], 6)}, f"相對倍數只取獲利期窗口（{_PW[:7]} 以後 {RM_PROF['n_ps']} 季）", f"rel_adj＝{RM_PROF['geo']:.3f}"))
r = 4
SE_ROWS = []
sj = (SENS or {}).get("cases", {})
for k, side, ov, lab, st in SENS_DEF:
    put(SE, f"A{r}", f"{lab}：{side}")
    put(SE, f"B{r}", st)
    put(SE, f"C{r}", side)
    cs = sj.get(f"{k}|{side}")
    if cs:
        put(SE, f"D{r}", cs["tp"], None, None, "0.00"); put(SE, f"H{r}", cs["gate"], None, None, "#,##0.0"); put(SE, f"I{r}", cs["dcf"], None, None, "0.00"); put(SE, f"J{r}", cs["rec"])
    put(SE, f"E{r}", f'=IF(D{r}="","",D{r}/$D$BASEROW-1)', None, None, "0.0%")
    put(SE, f"F{r}", k)
    put(SE, f"G{r}", "重算值（sens_spotify.py）" if cs else "未重算")
    SE_ROWS.append(r)
    r += 1
SE_END = r - 1
r += 1
SE_BASE = r
put(SE, f"A{r}", "基準加權目標價（美元）"); put(SE, f"D{r}", f"=Val!B{VR['tp']}", None, None, "0.00")
for rr_ in SE_ROWS:
    SE[f"E{rr_}"].value = SE[f"E{rr_}"].value.replace("BASEROW", str(SE_BASE))
r += 1
SE_STALE = r
put(SE, f"A{r}", "Sens 重跑時的基準加權目標價（美元）"); put(SE, f"D{r}", (SENS or {}).get("base_tp"), None, None, "0.00")
r += 1
num_inputs = [(row_[0], row_) for row_ in IN_ROWS if row_[0] != "#"]
SE_FP = r
put(SE, f"A{r}", "In 頁輸入指紋（現值：基準欄 E 數值型輸入的加權和）")
_fpk = [(i_, k) for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR and k not in ("px", "rf", "fx")]
terms = [f"{(i_ % 7) + 1}*In!E{INR[k]}" for i_, k in _fpk]
put(SE, f"D{r}", "=" + "+".join(terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）"); put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_spotify.py；現價、匯率與 rf 不入指紋，每週換價不觸發 STALE）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
_nd = dict(num_inputs)
fp_val = sum(((i_ % 7) + 1) * _nd[k][4] for i_, k in _fpk)
BUILD_ID = "spotify-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
put(SE, f"A{r}", "build_id（README、Sens、HTML 三處相同）"); put(SE, f"D{r}", BUILD_ID)
r += 2
SE_TORN = r
put(SE, f"A{r}", "龍捲風圖說明：|相對基準| ≥ 10% 的案例列在前，未達者摺疊；全部案例見上表。", None)
SE.column_dimensions["A"].width = 70


# =====================================================================================
# README
# =====================================================================================
RD = S["README"]
Vv = lambda k, col="B": f"Val!{col}{VR[k]}"
_GR = RMG["growth_ratio"]
_so = (SENS or {}).get("cases", {}).get("rel_adj,ps_only|高")


def _tier(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


DIR_UNDET = False
DIR_TXT = ""
if _so and SENS:
    _px = sg("px")[1]
    _tb, _tp_ = SENS["base_tp"], _so["tp"]
    _ub, _up_ = _tb / _px - 1, _tp_ / _px - 1
    DIR_UNDET = _tier(_ub) != _tier(_up_)
    DIR_TXT = (f"基準加權目標價 {_tb:.2f} 美元、上檔空間 {_ub:+.1%}、評等 {_tier(_ub)}；只用 PS 讀數（相對倍數 {RMG['sens']['ps_only']:.3f}）加權目標價 {_tp_:.2f} 美元、上檔空間 {_up_:+.1%}、評等 {_tier(_up_)}。")
DIR_BANNER = ("方向未定（兩讀數評等落在不同級距）：" + DIR_TXT + " 判準於看結果前寫定：兩讀數評等不同級距即標方向未定並列兩讀數，不另換方法；主表仍依規格取基準。") if DIR_UNDET else ""
PB_ = PR["B"]
put(RD, "A1", FX("Spotify（SPOT）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), "（本版未預設投資觀點；Tokenomics：不適用）"))
put(RD, "A2", ("方向未定（兩讀數評等不同級距，並列見 A51）。" if DIR_UNDET else "") + f"v0.3（{BUILDDATE.isoformat()}）：股權價值加回轉租辦公室的應收融資租賃款 80 百萬歐元；評價日後的 2026 年第 4 季現金流補上營運資金流入。v0.2（2026-12-21）：納入公司 2030 目標（成長與營業費用率基準往目標移動約一半）；相對倍數成長比改用前瞻、與 DCF 同一個成長率；同業比較改除以流通股數；現金流補扣新增租賃。v0.1（2026-12-21）：樣板＝Netflix v0.1（訂閱＋廣告的串流樣板；版面、檢查與流程）；依 G16 規則與 DCF 標準規格 v1.1.4。會計年度＝曆年：FY2026E＝前三季實績（Q1'26–Q3'26）＋第四季預測。報表歐元，每股價值以現價日 EURUSD 換成美元。"
              f"市場輸入建置時讀資料檔：SPOT 與 EURUSD {PXD} 收盤（Yahoo Finance）、德國 10 年期公債 {RF['value']:.2%}（{RF['date']}，Trading Economics；Bundesbank 前一日 3.19%；歐元現金流用歐元 rf）、同業中位 P/S 取 {PXD} 現價口徑（{len(PSP['peers'])} 家）、歷史相對倍數方法 v2（成長比用模型 FY2027E 年增 ÷ 同業共識 FY2027 年增；資料庫近四季版 geo_base {RMG['geo_base']:.3f} 與獲利期窗口列敏感度）。"
              "營收拆兩個報告分部：Premium＝訂閱數 x ARPU、Ad-Supported＝廣告 MAU x 廣告 ARPU；營收成本拆成音樂版稅與其他營收成本。DCF（標準 FCFF）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%。")
put(RD, "A3", FX("命題（營運因果）：(1) 對上投資主軸——軟體地圖「內容、串流與 IP」次產業，AI 方向「分歧」。受益面：AI 生成音樂讓曲目供給暴增，若播放能導向低費率或自有內容（市集計畫、AI 音樂政策），音樂版稅占營收可下降；毛利率 FY2023 25.6% → FY2025 32.0% → 2026 前三季 33.1%（Verified）持續改善，原因可能是版稅結構（推論：公司只說營收成長超過音樂成本，未揭露版稅占比）。"
              "侵蝕面：同一股力量也可能稀釋平台內容、讓使用時間被 YouTube 與短影音分走（公司稱 2025-09 前 12 個月移除逾 7,500 萬首垃圾曲目，Interested-party）。黏著面：AI DJ 近 1 億 Premium 用戶使用、Prompted Playlist 擴到美加（Interested-party）。"
              "營運因果：Premium 營收＝平均訂閱數 x ARPU x 12；營收成本＝版稅占比 x 營收＋其他營收成本；AI 淨效果＝留在公司的版稅節省 − 侵蝕造成的 Premium 營收損失 x 貢獻率。"
              f"核心問題：Premium 訂閱數與漲價能否續增（Q3'26 訂閱數 {FN.KPI['subs'][-1]} 百萬、年增 {FN.KPI['subs'][-1] / FN.KPI['subs'][-5] - 1:.1%}（{FN.KPI['subs'][-5]} 百萬起算）；ARPU 4.95 歐元、年增 9.3%，Verified），毛利率能否繼續擴張。"
              "(2) 市場定價 vs 模型：現價隱含 FY2028–FY2032 EBIT 利益率約 ", T0(f"RevDCF!B{RVR['m1']}", "0%"), "，模型情境 B 平均 ", T0(f"RevDCF!B{RVR['m0']}", "0%"), "；現行 P/S 是同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍，歷史相對中位只有 ", T0(Vv("rm_ps"), "0.00"), " 倍（歷史窗口含 2021–2024 虧損期）。市值由 2025-06 季末約 1,573 億美元降到 2026-09 季末約 1,002 億美元，之後回升（Verified）。"
              "(3) 訂閱數與 ARPU 年增、版稅占比下降速度、侵蝕幅度與營業費用率路徑皆為 [Assumed]。"))
put(RD, "A4", FX("核心問題的數字：FY2032E AI 淨效果（營業利益層：留在公司的版稅節省 − 侵蝕損失 x 貢獻率）三情境 ", T0(Vv("ai_B"), "#,##0"), "／", T0(Vv("ai_B", "C"), "#,##0"), "／", T0(Vv("ai_B", "D"), "#,##0"),
                 " 百萬歐元；其中版稅節省 ", T0(Vv("ai_net"), "#,##0"), "／", T0(Vv("ai_net", "C"), "#,##0"), "／", T0(Vv("ai_net", "D"), "#,##0"), "、侵蝕造成的 Premium 營收損失 ",
                 T0(Vv("kl_B"), "#,##0"), "／", T0(Vv("kl_B", "C"), "#,##0"), "／", T0(Vv("kl_B", "D"), "#,##0"), "；FY2032E 毛利率 ", T0(Vv("gm32"), "0.0%"), "／", T0(Vv("gm32", "C"), "0.0%"), "／", T0(Vv("gm32", "D"), "0.0%"),
                 "、營業利益率 ", T0(Vv("kn_B"), "0.0%"), "／", T0(Vv("kn_B", "C"), "0.0%"), "／", T0(Vv("kn_B", "D"), "0.0%"),
                 "；情境 B FY2032E Premium 訂閱數約 ", T0(Vv("ai_ref"), "#,##0"), " 百萬、ARPU ", T0(Vv("ai_ref", "C"), "0.00"), " 歐元／月（廣告占營收 ", T0(Vv("ai_ref", "D"), "0.0%"), "）。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 美元（SPOT，",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤）；" + ("方向未定：只用 PS 讀數時評等不同（見 A51）；" if DIR_UNDET else "") + "收支合計（FY2026–FY2030，情境 B）", T0(Vv("gate_B"), "#,##0"), " 百萬歐元（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（美元）；市場共識目標價 ", T0(Vv("cons"), "0.00"), " 美元（Interested-party，對照）。"))
put(RD, "A7", FX("觀察二：現價隱含企業價值 ", T0(f"RevDCF!B{RVR['evr']}", "#,##0"), " 百萬歐元，隱含 FY2028–FY2032 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，模型情境 B 為 ",
                 T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "；WACC ", T0(Vv("wacc"), "0.00%"), "（德國 10 年期無風險利率 ", T0(I("rf"), "0.00%"), "、β ", T0(I("beta"), "0.00"), "），永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"), "。"))
put(RD, "A8", FX("觀察三（毛利與版稅）：情境 B 毛利率 FY2025A ", T0(f"PL!{CL[2]}{PB_['gm']}", "0.0%"), " → FY2026E ", T0(f"PL!{CL[3]}{PB_['gm']}", "0.0%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['gm']}", "0.0%"),
                 "；音樂版稅占營收 FY2025A ", T0(f"PL!{CL[2]}{PB_['roy_r']}", "0.0%"), "（由公司支付金額推得）→ FY2032E ", T0(f"PL!{CL[9]}{PB_['roy_r']}", "0.0%"), "，其他營收成本占營收 FY2026E ", T0(f"PL!{CL[3]}{PB_['oc_r']}", "0.0%"),
                 " → FY2032E ", T0(f"PL!{CL[9]}{PB_['oc_r']}", "0.0%"), "；營業利益率 FY2026E ", T0(f"PL!{CL[3]}{PB_['om']}", "0.0%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['om']}", "0.0%"), "。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 美元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"),
                 "；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍；Comparable 假設回到 ", T0(Vv("rel"), "0.00"), " 倍。"))
put(RD, "A10", FX("觀察五（成長）：情境 B 營收年增 FY2026E ", T0(f"PL!{CL[3]}{IX['yoy']}", "0.0%"), "、FY2027E ", T0(f"PL!{CL[4]}{IX['yoy']}", "0.0%"), "、FY2032E ", T0(f"PL!{CL[9]}{IX['yoy']}", "0.0%"),
                  "；FY2027E 營收 ", T0(f"Recon!C{RCR['rev27']}", "#,##0"), " 百萬歐元，對共識 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "；Q4'26E 營收對公司指引 ", T0(f"Recon!E{RCR['q4rev']}", "+0.0%;-0.0%"), "、營業利益對指引（扣裁員費用）", T0(f"Recon!E{RCR['q4oi']}", "+0.0%;-0.0%"), "。"))
put(RD, "A11", FX(("方向未定。" if DIR_UNDET else ""), "橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）；DCF ", T0(Vv("tpdcf"), "0.00"), "、Comparable ", T0(Vv("tpcomp"), "0.00"),
                  " 美元。訂閱數與 ARPU 成長、侵蝕、廣告 ARPU、版稅占比下降、其他營收成本、營業費用率與永續成長率為 Assumed。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，美元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含淨現金與長期投資每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "；P/S 主腿不加）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "）。"))
put(RD, "A13", "情境分化依據：A／B／C 只在廣告 ARPU 年增（FY2027 +6%／+2%／−2%、FY2032 +5%／+3%／+1%）、AI 內容稀釋與競爭對訂閱數年增與 ARPU 年增的侵蝕（每年各扣 0／0.5／1.5 個百分點）、版稅占營收每年下降（0.6／0.3／0 個百分點）分化；"
              "訂閱數、ARPU、廣告 MAU 的基準路徑與其他營收成本、營業費用率三情境相同。依據：公司稱毛利改善來自營收成長超過音樂成本（扣除市集計畫）、自動化廣告通路是成長主力但價格偏軟、AI DJ 近 1 億 Premium 用戶使用、已移除逾 7,500 萬首垃圾曲目（均為 Interested-party）。分化幅度為判斷，不是觀測值；權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格與樣板的偏離：(1) 報表歐元：DCF 以歐元現金流折現，每股價值以現價日 EURUSD 換美元，不預測匯率；折現率用德國 10 年期公債（歐元現金流配歐元 rf，比照 Publicis），初版的美國 10 年期列 Sens「美國 rf 版本」案；(2) 版稅金額未揭露，FY2025 版稅占營收由公司「支付超過 110 億美元」推得（Interested-party＋Assumed 平均匯率），只影響版稅與其他營收成本的拆分；"
              "(3) EBIT（DCF）＝IFRS 營業利益（股份薪酬與社會負擔計為費用）；IFRS 16 租賃本金付款不在 FCFF 內，股權橋扣租賃負債 452，現金流另扣新增租賃（v0.2）；(4) 相對倍數的成長比＝模型 FY2027E 年增 ÷ 同業前瞻中位，同為曆年 2027；資料庫近四季版 geo_base 列在 Sens（rel_sw＝0）；"
              "(5) 收支關卡期間 FY2026–FY2030；股利為 0；(6) 長期投資（騰訊音樂約 9% 股權 990、其他 76）以公允價值加回，未扣出售稅負；(7) FY2024A 分部為重編前口徑，FY2025A 起為重編後。")
put(RD, "A15", "路線歸屬：Spotify 屬 AI 軟體地圖「內容、串流與 IP」次產業（AI 方向分歧）；模型檔放 software_ai/spotify。整合由主持者依 README.md「整合待辦」處理。")
put(RD, "A16", "已知限制：音樂版稅金額與占比、AI 生成曲目播放占比、Q4'24 與 FY2023–FY2024 重編後分部、各地區營收與 ARPU、FY2027–FY2028 共識明細均未找到（見 research_spotify.md）；匯率不預測；德國 10 年期 rf 為非官方收盤（Trading Economics）並以 Bundesbank 前一日讀數對照。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家；β 頁面快照 2026-11-20、共識頁面更新 2026-11-09。逾期值仍列入，下次改版更新。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("Seg→Q→PL", "Q3'26 分部營收 x 上年同期季節性（h_q4）、Q3'26 成本率＋季節性差", "Q4'26E 與 FY2026E 分部營收與毛利", "最新季水準持平；不外推改善或惡化"),
       ("In→PL", "訂閱數年增（sg27、sg32）、ARPU 年增（ag27、ag32）、情境侵蝕（erm、era）", "Premium 訂閱數、ARPU、Premium 營收", "訂閱數↑或 ARPU↑→Premium 營收↑；侵蝕↑→兩者↓"),
       ("In→PL", "廣告 MAU 年增（am27、am32）、廣告 ARPU 情境成長（adg27／adg32）", "Ad-Supported 營收", "廣告 MAU 或 ARPU↑→廣告營收↑"),
       ("In→PL", "版稅占營收（roy25；情境下降 drr）、其他營收成本率變動（oc_d27、oc_d32；以 FY2026E 為錨）", "音樂版稅、其他營收成本、毛利率", "版稅占比↓→毛利率↑→營業利益↑"),
       ("In→PL", "營業費用率路徑（opx32）、Q4 裁員費用", "營業利益", "營運槓桿"),
       ("In→DCF", "營運資金占營收增量（wc_k，負＝流入）、資本支出率", "FCFF", "應付版稅隨營收成長→營運資金流入"),
       ("PL→DCF", "EBIT、折舊攤銷、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數、EURUSD", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（SPOT，{FN.PXFILE}，Yahoo Finance，單一來源）；EURUSD {sg('fx')[1]}（{PXD}）；德國 10 年期公債 {RF['value']:.2%}（{RF['date']}，Trading Economics；Bundesbank 2026-12-17 3.19%）；同業 P/S {PXD}（peer_ps.d/{FN.PX.DATE}/spotify.csv）；β StockAnalysis 5 年 {sg('beta_ss')[1]}（{sg('beta_ss')[3]}；Yahoo Finance 5 年月線 1.44）。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 美元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF({Vv("ev","C")}<0,"是","否")'), "；現價隱含企業價值為負：", e(f'IF(RevDCF!B{RVR["evr"]}<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'), "）；終值自洽檢查：", e(Vv("tvck")), "；永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"),
                  e(f'IF({Vv("tvsh","C")}>0.8,"（超過 80%，標示）","")'), "。FY2026 營收對共識 ", T0(f"Recon!E{RCR['rev26']}", "+0.0%;-0.0%"), "、Q4'26 營收對公司指引 ", T0(f"Recon!E{RCR['q4rev']}", "+0.0%;-0.0%"), "（10% 界線：",
                  e(f'IF(ABS(Recon!E{RCR["rev26"]})>0.1,"觸發","未觸發")'), "）。診斷：WACC ", T0(Vv("wacc"), "0.00%"), "（β ", T0(I("beta"), "0.00"), "）；DCF 與 Comparable 的差距見觀察四。"))
put(RD, "A31", "重判觸發點：(1) Q4'26（預計 2027-02 公布）Premium 訂閱數低於指引 316 百萬或 2027 年第一季指引的訂閱淨增明顯放慢；(2) 毛利率連續兩季低於上年同期（版稅結構惡化或影音、有聲書成本吃掉改善）；(3) 主要唱片公司續約條款改變版稅率或 AI 曲目分潤；(4) 再次大規模提價後流失率上升；(5) 騰訊音樂股價大幅變動（股權橋含約 9.9 億歐元騰訊音樂股權）。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("AI 生成曲目稀釋內容、使用時間被分走", "是（訂閱數與 ARPU 侵蝕 erm、era，三情境）", "已移除逾 7,500 萬首垃圾曲目；短影音與 AI 音樂應用競爭", "訂閱淨增、MAU 淨增"),
         ("唱片公司議價力（版稅率上升）", "是（版稅占比下降 drr 三情境；C＝不降）", "三大唱片公司掌握多數曲庫；AI 曲目分潤談判", "毛利率、Premium 毛利率"),
         ("廣告價格偏軟", "是（廣告 ARPU 三情境）", "公司稱音樂廣告價格偏軟、靠曝光量成長", "Ad-Supported 營收年增、毛利率"),
         ("營業費用再升（雲端與 AI 支出、行銷）", "是（營業費用率 opx32 區間）", "2026 年排除匯率與社會負擔後營業費用年增約 19%", "營業費用年增、裁員進度"),
         ("社會負擔隨股價波動", "否（不預測股價）", "股價每變動 10% 約影響單季 20 百萬歐元", "股價"),
         ("匯率", "否（固定匯率）", "約 37% 營收來自美國；每股價值以現價日匯率換美元", "EURUSD")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Seg／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{VDATE}_Spotify個股模型_v{VER}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，PS 與 PSG，方法 v2）：資料庫 geo_base ", T0(Vv("rm_geo"), "0.000"), "（PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "、PSG 讀數 ", T0(Vv("rm_psg"), "0.000"),
                  "，兩讀數差 ", T0(Vv("rm_div"), "0%"), e(f'IF({Vv("rm_div")}>0.3,"，大於 30%","，未超過 30%")'),
                  f"）。TTM 成長比 {_GR['value']:.3f}＝本公司 TTM 營收年增 {_GR['company_g']:.1%}（報表幣別歐元：資料商美元序列以季末 EURUSD 換回；方法 v2）÷ 同業中位 {_GR['peer_median_g']:.1%}（{_GR['quarter']} 季同業 {_GR['n_peers']} 家）。本版相對倍數改用前瞻成長比（In 頁 rel_sw＝1）＝", T0(Vv("rel"), "0.000"), "，資料庫近四季版只當敏感度：模型情境 B FY2027E 營收年增（歐元）÷ 同業中位前瞻年增（StockAnalysis 共識，曆年 2027）＝", T0(Vv("rm_fg"), "0.000"),
                  "，前瞻 PSG 讀數 ", T0(Vv("rm_fpsg"), "0.000"), "，前瞻版相對倍數 ", T0(I("rel_fwd"), "0.000"), "。獲利期窗口（只當敏感度）：只取 2024-03 以後 ", str(RM_PROF['n_ps']), " 季，相對倍數 ", T0(I("rm_prof"), "0.000"), "。同業名單在看結果前定好：訂閱制串流（Netflix）、串流與內容 IP（Disney）、音樂串流直接競爭者與影音廣告（Alphabet／YouTube Music）、注意力與短影音（Meta）；騰訊音樂、環球音樂、華納音樂、Sirius XM、Apple 不在本批收盤檔（缺）。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 美元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 美元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 美元；股份薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived；低於 15%，G13 延伸期收斂不適用），主模型已計為費用，加回讀數只作對照。"))
put(RD, "A43", FX("股數（DCF 規格第 3a 節）：基準＝2026-09-30 流通股 ", T0(I("sh_out"), "#,##0.000"), " 百萬（已發行 − 庫藏）＋選擇權 ", T0(I("opt_n"), "#,##0.000"), " 百萬（加權履約價 ", T0(I("opt_k"), "0.00"), " 美元）以現價做庫藏股法＋RSU ", T0(I("rsu_n"), "0.000"), "＝",
                  T0(I("sh_val"), "#,##0.000"), " 百萬股（Derived）；Sens 低案＝流通股、高案＝全部選擇權與 RSU。現金、長期投資、租賃負債與股數同為 2026-09-30；評價日後買回（2026 年至 10-21 共 11 億美元）不計。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑）乘相對倍數乘目標日 TTM 營收（歐元 x EURUSD），除以流通股數（基本；不加淨現金、無非控制權益）。股數口徑：P/S 倍數與由它換算的每股價值都用基本流通股（v0.2 改，原除以稀釋股數）；DCF 每股價值除以稀釋股數（庫藏股法）；WACC 權重與反向 DCF 的現價股權價值亦用稀釋股數。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。本公司 TTM 營收以現價日 EURUSD 換美元；歷史序列（relmult_hist.py）的年增以季末 EURUSD 換回歐元報表幣別後計（方法 v2，換匯表已收錄 SPOT）。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：現金流為歐元，rf 用德國 10 年期 " + f"{RF['value']:.2%}（{RF['date']}，Trading Economics；第二來源 Bundesbank 2026-12-17 剩餘 10 年 Bund 3.19%；共用檔 market_params_{FN.PX.DATE}.json 的 DE 為 3.31%、2026-12-02，未改共用檔）" + f"；初版的美國 10 年期 {sg('rf_us')[1]:.2%}（美國財政部）改列 Sens「美國 rf 版本」案。ERP 5%，β＝StockAnalysis 5 年 {sg('beta_ss')[1]} 的 Blume 調整（區間 ∓0.30；第二來源 Yahoo Finance 1.44）。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：Spotify 的 AI 需求端證據（均為公司說法，Interested-party）：AI DJ 近 1 億 Premium 用戶使用、Prompted Playlist（以文字指揮推薦演算法）、Taste Profile、與 Muse AI 代理整合；2026 年營業費用成長主因含雲端與 AI 支出；AI 音樂政策（冒名、垃圾過濾、AI 揭露）。Spotify 不自建 AI 算力，向雲端購買。")
put(RD, "A48", "未找到／未查（缺哪個數字）：音樂版稅金額與占營收比例；AI 生成曲目的播放占比與費率；Q4'24、FY2023–FY2024 重編後分部；各地區營收與 ARPU；FY2027–FY2028 共識明細；第二個股價來源。")
put(RD, "A49", "量測到的事實（Verified，逐列見 Q、Seg、Hist 頁與 facts_spotify.csv）：季度與年度 IFRS 科目、分部營收與成本（8 季）、MAU、訂閱數、廣告 MAU、公司揭露 ARPU、資產負債表、股數與選擇權、騰訊音樂股權公允價值、租賃負債；Interested-party：版稅支付說法、公司指引、AI 產品說法、裁員費用估計、共識；"
              "Derived：毛利、營業費用、ARPU、廣告 ARPU、版稅占比、比率參數、β（Blume）、相對倍數；Assumed（區間見 In 頁）：訂閱數、ARPU、廣告 MAU 與廣告 ARPU 成長、侵蝕、版稅占比下降、其他營收成本率、營業費用率、稅率、營運資金、ERP、永續成長率、情境權重。")
put(RD, "A50", "DCF 標準規格 v1.1.4 套用：(1) NOPAT＝EBIT − MAX(0, EBIT) x 稅率；(2) Val 頁『終值假設是否自洽』檢查列；(3) 第 3a 節：現金與短期投資、長期投資計入，有息負債＝租賃負債（可交換票據已於 Q1'26 償還），選擇權庫藏股法；無非控制權益；期後無已宣告未付股利；併購遞延對價金額小、未另扣。")
if DIR_UNDET:
    put(RD, "A51", DIR_BANNER)
_SC = list((SENS or {}).get("cases", {}).items())
_NG = [(k, v) for k, v in _SC if isinstance(v.get("gate"), (int, float)) and v["gate"] < 0]
put(RD, "A52", FX("失效條件（可觀察）：收支關卡（FY2026–FY2030 FCFF − 稅後利息 − 股利，情境 B ", T0(Vv("gate_B"), "#,##0"), " 百萬歐元）", e(Vv("gate_chk")), "；敏感度 ", str(len(_SC)), " 案中收支關卡不通過 ", str(len(_NG)), " 案。",
                  "估值評等（", e(Vv("val_rating")), "）的推翻條件見重判觸發點與 Recon 頁反解。"))
put(RD, "A53", "待判斷（交專案負責人）：(1) 歷史相對倍數窗口（20 季）含 2021–2024 虧損期，PS 讀數 0.54 倍遠低於現行 0.98 倍；獲利期窗口（2024-03 以後 11 季）列 Sens，主表的 PS 與 PSG 讀數仍取 20 季（屬共用方法，本版未改）；"
              "(2) relmult_hist.py 的 FX_CONV 已加 SPOT（歐元報表），本公司 TTM 年增改以歐元計；Netflix 的同業名單含 SPOT，Netflix 下次重跑 relmult_hist 時其 geo_base 會由 1.969 變為 1.653（本版未重跑 Netflix）；"
              "(3) 折現率改用德國 10 年期（歐元現金流），美國 rf 版本列 Sens（rf_us）；德國 rf 為非官方收盤，以 Bundesbank 前一日讀數對照；"
              "(4) 同業名單是否加入騰訊音樂、環球音樂、華納音樂、Sirius XM（需補收盤檔與歷史倍數原始檔）；"
              "(5) 版稅占比由公司「支付超過 110 億美元」（下限）與 2025 年平均匯率（Assumed）推得，只影響版稅與其他成本的切分，不影響合計成本率；"
              "(6) 整本重算反解：見 Recon 頁；多頭全組合案（成長與利潤率全取高值、β 取低值）的評等見 Sens 頁。")
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_spotify.py → data/facts_spotify.csv、data/research_spotify.md"),
                              ("官方資料", "Spotify 股東更新（SEC EDGAR 6-K 附件 99.1，Q4'24–Q3'26）、6-K 期中財務報告（Q1'25–Q3'26，IFRS 附註與分部）、20-F（FY2024、FY2025）、6-K（2026-12-09 裁員）；URL 見 facts_spotify.csv 出處欄"),
                              ("現價與匯率", f"software_ai/data/px/closes_{FN.PX.DATE}.csv（SPOT、FX_EURUSD 與同業 NFLX、DIS、GOOGL、META；每週換價）；markets/invest_map/data/closes_extra_20261221_b2.csv（同值）"),
                              ("利率與 β", "Trading Economics 德國 10 年期公債頁（2026-12-18 3.18%）與 Deutsche Bundesbank 上市聯邦證券日表（2026-12-17）；美國財政部 10 年期 2026-12-18（只用於敏感度）；StockAnalysis 統計頁與 Yahoo Finance（β）"),
                              ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw、peer_ps.d/{FN.PX.DATE}/spotify.csv、out/spotify.json）；同業前瞻成長沿用 software_ai/netflix/facts_netflix.py 同批擷取"),
                              ("AI 政策", "Music Business Worldwide 2025-09-25（公司 AI 音樂政策與移除垃圾曲目）；StockAnalysis 預估頁（頁面更新 2026-11-09）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW, "SGR": SGR, "KR": KR,
          "SEGCHK": SEGCHK, "SEGCOR_CHK": SEGCOR_CHK, "SEG_EB_CHK": SEG_EB_CHK, "HCHK1": HCHK1, "HCHK2": HCHK2, "HCHK3": HCHK3, "HR_": HR_,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
