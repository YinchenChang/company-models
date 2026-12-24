#!/usr/bin/env python3
"""美圖公司（港交所 1357）個股模型 v0.2：命題（AI 功能推動付費訂閱：付費用戶數 x ARPPU；免費大模型工具的商品化壓力）＋營收類型（影像與設計產品、廣告、其他）→ 損益 → DCF／P/S 主腿 → 目標價（港元）。

用法：
  python3 software_ai/meitu/build_meitu.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_meitu.py 逐案整本重算用）
本版未預設投資觀點。金額＝百萬人民幣（IFRS，會計年度＝曆年），每股值先以人民幣算、再以 In 頁港元兌人民幣轉為港元；用戶與付費用戶為百萬。
美圖只出半年報：Q 頁為半年欄（1H25、2H25、1H26、2H26E）。歷史數字取自 facts_meitu.py（寫出 data/facts_meitu.csv）。寫死的輸入由 data/inputs/in.csv 擁有（tools/textdb/textdb_inputs.py）。
樣板：software_ai/kuaishou/（港股、人民幣）與 software_ai/meituan/（同批結構）；與樣板的差異見 README.md。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_meitu as FN  # noqa: E402

VER = "0.2"
VDATE = os.environ.get("VDATE", "20261224")
PXDATE = FN.PXDATE
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 6, 30)
DATADATE = datetime.date(2026, 12, 21)   # 最新財報 1H26（2026-08-26 公布）；3Q26 部分營運數據由投資者日披露（2026-10-26，媒體轉述）
BUILDDATE = datetime.date(2026, 12, 24)
FYE26 = datetime.date(2026, 12, 31)
RFDATE = datetime.date.fromisoformat(str(FN.PXRF_CN["date"])[:10])
OUTNAME = f"{VDATE}_美圖公司個股模型_v{VER}"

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

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "Hist", "PL", "DCF", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
YRS = ["FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
NY = len(YRS)
C0 = 3
CL = [L(C0 + i) for i in range(NY)]  # C..K；j=0..8 ＝ FY2024..FY2032；j=2 ＝ FY2026E
J26 = 2
c24, c25, c26, c27, c28 = CL[0], CL[1], CL[2], CL[3], CL[4]
c30, c32 = CL[6], CL[8]


def put(ws, ref, v, font=None, fill=None, fmt=None, wrap=False):
    c = ws[ref]
    c.value = v
    if font: c.font = font
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    if wrap: c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


# ---- 事實序列與衍生常數（Python 端只用來設敏感度低／高值與說明，不進主模型公式）----
HD = FN.HDATA
YOYH = {k: HD[k][2] / HD[k][0] - 1 for k in ("img", "ad", "oth")}
OPX_H1 = (HD["sm"][2] + HD["ga"][2] + HD["rd"][2]) / HD["rev"][2]
COGS_H1 = HD["cogs"][2] / HD["rev"][2]
SBC_PCT = (HD["sbc"][1] + HD["sbc"][2]) / (HD["rev"][1] + HD["rev"][2])
OINC_PCT = (HD["oinc"][1] + HD["oinc"][2]) / (HD["rev"][1] + HD["rev"][2])
FIN2 = HD["fin"][2] * 2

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
    if tag == "Interested-party" and not note: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def sg(key):
    return FN.SINGLE[key]


D1, DFY = FN.DOC["1H26"], FN.DOC["FY25"]
# Q 頁列號（先於 In 頁決定，In 公式引用）
QKEYS_ORDER = ["rev", "img", "ad", "oth", "cogs", "gp", "sm", "ga", "rd", "opx", "oinc", "ebit_x", "ogain", "cbx", "imp", "oi", "fin", "eqm", "pbt", "tax", "ni", "chk_ni", "sbc", "gm", "em"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW
# Q 頁欄：D..F＝1H25、2H25、1H26；G＝FY2025；H＝近十二個月（2H25＋1H26）；I＝2H26E；J＝FY2026E
QC = {h: L(4 + i) for i, h in enumerate(FN.HS)}
h1_25, h2_25, h1_26 = "D", "E", "F"
# Hist 頁營運指標欄（期末）：C＝FY2024、D＝1H25、E＝FY2025、F＝1H26
OPC = {"FY2024": "C", "1H25": "D", "FY2025": "E", "1H26": "F"}

sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最新財報＝1H26，2026-08-26 公布；公司不出季報；3Q26 影像與設計收入年增與付費用戶由投資者日披露，媒體轉述）", "日期", None, DATADATE, None, "Derived", "最新實績 2026 中期業績公告（2026-08-26）；下一份為 2026 年度業績（約 2027-03）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", "Yahoo Finance 日線收盤的價格日（本批收盤檔）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "1H26 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "曆年制")
inp("px", f"現價（{PXD} 收盤，港元）", "港元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利）；單一來源；建置時讀收盤檔、不寫死", "0.000")
inp("fxh", f"港元兌人民幣（1 人民幣折合港元；{FN.PXUSDHKD['date']} 收盤交叉）", "港元/人民幣", 1.14, sg("fxh")[1], 1.20, "Derived", sg("fxh")[4] + "；" + sg("fxh")[5], "目標價由人民幣換算港元：只影響港元表示。低／高＝約 ±2.5%", "0.0000")
inp("sh_iss", "已發行股份（含庫存股，2026-06-30）", "百萬股", None, 4586.17928, None, "Verified", D1 + "；2026 中期業績公告：已發行 4,586,179,280 股", "", "#,##0.000")
inp("sh_tre", "庫存股（2026-06-30；回購未註銷）", "百萬股", None, 63.0025, None, "Verified", D1 + "；庫存股 63,002,500 股", "對照用；流通股改用 2026-10-31 月報表（下一列）", "#,##0.000")
inp("sh_out", "流通股數（不含庫存股；2026-10-31 證券變動月報表，最新可得）", "百萬股", None, 4508.588728, None, "Verified", FN.DOC["MR10"] + "；2026-10 證券變動月報表（轉載）：流通股 4,508,588,728 股（已發行 4,587,531,228 − 庫存股 78,942,500）", "v0.1 修正：原用 2026-06-30 的 4,523.177（上兩列相減）；2026-07 至 10 月回購 15.94 百萬股、期權行使 1.35 百萬股。期後回購用掉的現金（10 月一個月約 0.29 億港元）未從 2026-06-30 類現金扣除，與期後股利同屬評價日後的現金流出", "#,##0.000")
inp("dil", "稀釋係數（1H26 攤薄調整股數 ÷ 加權基本股數；公司庫藏股法結果）", "%", 0.003, 0.0049, 0.008, "Derived",
    "1H26 攤薄 4,561.474 − 基本 4,539.285＝22.2（0.49%，" + D1 + "）；FY2025 0.79%（" + DFY + "）；低＝0.3%、高＝FY2025 0.79% 約整",
    "本列不含可換股債券的換股數（現價低於換股價 6.00 港元）；現金流折現逐情境加計，見 Val 頁股權橋與 cb_conv", "0.00%")
inp("sh_val", "評價日完全稀釋股數", "百萬股", None, "=(@sh_out@+@cb_sh@*IF(@cb_conv@=1,1,0))*(1+@dil@)", None, "Derived", "（流通股＋可換股債券換股數，只在 cb_conv＝1 時計入）x（1＋稀釋係數）", "現價口徑：基準不含換股數。現金流折現逐情境的股數在 Val 頁股權橋", "#,##0.000")
inp("cash_c", "現金及現金等價物（2026-06-30）", "百萬人民幣", None, 1359.983, None, "Verified", D1 + "；簡明合併資產負債表", "", "#,##0.0")
inp("tdep", "定期存款（流動 2,287.3＋非流動 695.0）", "百萬人民幣", None, 2982.327, None, "Verified", D1, "", "#,##0.0")
inp("wmp_st", "短期理財（以公允價值計量且其變動計入損益，流動）", "百萬人民幣", None, 115.846, None, "Verified", D1, "", "#,##0.0")
inp("oth_st", "其他短期投資", "百萬人民幣", None, 257.401, None, "Verified", D1, "", "#,##0.0")
inp("wmp_st2", "短期理財（按攤餘成本，流動）", "百萬人民幣", None, 68.753, None, "Verified", D1 + "；附註：短期投資合計 442.000＝理財（公允價值計量）115.846＋理財（攤餘成本）68.753＋其他投資 257.401", "v0.1 修正：原類現金漏列此項", "#,##0.0")
inp("wmp_lt", "長期理財（按攤餘成本）", "百萬人民幣", None, 34.572, None, "Verified", D1, "", "#,##0.0")
inp("cash_like", "類現金合計（現金＋定存＋短期理財（兩類）＋其他短期投資＋長期理財；不含受限制現金 1.9）", "百萬人民幣", None, "=@cash_c@+@tdep@+@wmp_st@+@wmp_st2@+@oth_st@+@wmp_lt@", None, "Derived", "上列六項相加", "", "#,##0.0")
inp("fv_nc", "非流動金融資產（以公允價值計量；策略股權投資）", "百萬人民幣", None, 1072.301, None, "Verified", D1, "以非上市股權為主；1H26 其他收益淨額 201.2 多為其公允價值變動", "#,##0.0")
inp("fvoci", "以公允價值計量且其變動計入其他綜合收益的金融資產", "百萬人民幣", None, 15.875, None, "Verified", D1 + "；簡明合併資產負債表", "金額小；與非流動金融資產同乘估值係數", "#,##0.0")
inp("eq_inv", "於聯營公司及合營企業的投資（權益法）", "百萬人民幣", None, 1142.215, None, "Verified", D1 + "；簡明合併資產負債表；含深圳護家科技（HBN）約 23.81%", "權益法帳面值；權益法損益只進損益表、不進核心經營利潤與 DCF，故在股權橋另計（v0.1 修正：原橋漏列）", "#,##0.0")
inp("nonop_inv", "非營業投資帳面合計（非流動金融資產＋其他綜合收益金融資產＋聯營及合營投資）", "百萬人民幣", None, "=@fv_nc@+@fvoci@+@eq_inv@", None, "Derived", "上列三項相加", "股權橋乘估值係數 fv_hc", "#,##0.0")
inp("fv_hc", "非營業投資估值係數（相對帳面；非流動金融資產、其他綜合收益金融資產、聯營及合營投資同用）", "倍", 0.6, 0.8, 1.0, "Assumed", "帳面為管理層估計之公允價值（第三層為主）；變現折價無揭露", "低案 0.6、高案＝帳面", "0.00")
inp("bor", "借款", "百萬人民幣", None, 60.0, None, "Verified", D1, "", "#,##0.0")
inp("cb", "可換股債券（阿里巴巴認購；帳面）", "百萬人民幣", None, 1422.169, None, "Verified", D1 + "；" + FN.DOC["CB"], "本金 2.5 億美元、票息 1%、2028-12-31 到期；換股價 6.00 港元。現金流折現逐情境判斷：該情境每股價值高於換股價就視為換股，否則當債務", "#,##0.0")
inp("cb_face", "可換股債券面額（2.5 億美元，以現價日美元兌人民幣換算；敏感度對照）", "百萬人民幣", None, round(250 * FN.PXUSDCNY["rate"], 3), None, "Derived", FN.DOC["CB"] + f"；本金 250,000,000 美元 x 美元兌人民幣 {FN.PXUSDCNY['rate']:.4f}（{FN.PXUSDCNY['date']} 收盤）", "只供「以面額計」敏感度案（cb＝面額）；基準用帳面", "#,##0.0")
inp("cb_sh", "可換股債券全部轉換的換股數", "百萬股", None, 327.370375, None, "Verified", D1 + "；附註：倘可轉股債券於 2026-06-30 已悉數轉換，將發行 327,370,375 股", "發行公告（2025-05-20）的 335,513,916 股是「本金加至到期全部利息」按 6.00 港元與 1 美元兌 7.8178 港元全數轉換的上限；評價日轉換以中期公告數為準（v0.1 修正：原記 335.5）", "#,##0.000")
inp("cb_px", "可換股債券換股價", "港元", None, 6.0, None, "Verified", FN.DOC["CB"] + "；初始換股價每股 6.00 港元；持有人可隨時換股，公司沒有強制贖回權", "", "0.00")
inp("cb_conv", "可換股債券處理方式（2＝逐情境：該情境每股價值高於換股價就換股；0＝三情境都當債務；1＝三情境都換股；3＝逐情境換股、但折現率不變）", "旗標", None, 2, None, "Derived", "持有人在價值高於換股價時必然換股，所以高於 6 港元的部分要和新股東分；歷史相對倍數_PS與PSG.md 第 5 節第 9 條", "同業比較每股約 3 港元，低於換股價，基準當債務、不計換股數", "0")
inp("debt0", "有息負債（借款＋可換股債券；cb_conv＝1 時可換股債券歸零；現價口徑）", "百萬人民幣", None, "=@bor@+@cb@*IF(@cb_conv@=1,0,1)", None, "Derived", "上列兩項", "", "#,##0.0")
inp("lease", "租賃負債（IFRS 16，流動＋非流動）", "百萬人民幣", None, 40.727, None, "Verified", D1, "金額小；列債務與 FCFF 口徑一致", "#,##0.0")
inp("lease_in", "租賃負債是否列入淨債務（0＝否；1＝是）", "旗標", 0, 1, None, "Assumed", "DCF 規格 3a 預設全額計入；低案＝不計", "", "0")
inp("nci_v", "非控制性權益（帳面，2026-06-30；負值）", "百萬人民幣", None, -37.044, None, "Verified", D1, "只在 DCF 股權橋扣一次（負值＝加回）；P/S 主腿乘出來就是歸屬股東的市值，v0.2 起不再扣", "#,##0.0")

sec("B. 影像與設計產品：付費訂閱用戶（MAU x 付費率）x ARPPU；生活場景應用與生產力應用（AI 原生）分列")
inp("q3_g", "3Q26 影像與設計收入年增（投資者日披露，媒體轉述）", "%", None, 0.282, None, "Interested-party", FN.SINGLE["q3_g"][5], "收入約 10 億人民幣；1H26 年增 30.9%，第三季放慢", "0.0%")
inp("q3_subs", "付費訂閱用戶合計（2026-09-30）", "百萬", None, 19.83, None, "Interested-party", FN.SINGLE["q3_subs"][5], "單季增加 1.39 百萬；只用來推估年底付費率", "0.00")
inp("q3_subp", "其中生產力應用付費用戶（2026-09-30）", "百萬", None, 2.39, None, "Interested-party", FN.SINGLE["q3_subp"][5], "年增 18.3%；生活場景＝合計 − 生產力＝17.44 百萬", "0.00")
inp("g_h2img", "影像與設計 2H26E 年增（＝3Q26 年增持平）", "%", 0.25, "=@q3_g@", 0.31, "Derived", "In 頁 q3_g；v0.1 用 1H26 年增 30.9%，第三季已放慢到 28.2%", "低 25%＝第四季再放慢；高 31%＝回到 1H26 年增", "0.0%")
inp("mau_l26", "生活場景應用 MAU（FY2026E 期末月）", "百萬", 240, 249, 255, "Assumed", "FY2024 244、1H25 257、FY2025 252、1H26 249（Hist 頁）；基準＝1H26 持平", "", "0")
inp("pen_l26", "生活場景應用付費率（FY2026E 期末）", "%", 0.071, 0.0725, 0.074, "Assumed", "2026-09-30 生活場景付費用戶 17.44 百萬 ÷ MAU 249 百萬＝7.0%（In 頁 q3_subs、q3_subp；MAU 沿用 1H26）；第四季假設再升約 0.25 個百分點，約為第三季速度的一半（v0.1 為 6.8%，已低於第三季讀數）", "", "0.0%")
inp("mau_p26", "生產力應用 MAU（FY2026E 期末月）", "百萬", 33, 36, 40, "Assumed", "FY2024 22、FY2025 24、1H26 33（年增 43.5%，逾 8 成在中國內地以外）", "", "0")
inp("pen_p26", "生產力應用付費率（FY2026E 期末）", "%", 0.066, 0.068, 0.070, "Assumed", "2026-09-30 生產力付費用戶 2.39 百萬 ÷ FY2026E 期末 MAU 36 百萬＝6.6%；第四季假設小幅增加（v0.1 為 7.5%，1H26 7.1%）", "", "0.0%")
inp("arppu_r", "生產力應用 ARPPU ÷ 生活場景應用 ARPPU", "倍", 1.3, 1.5, 1.7, "Interested-party", sg("arppu_ratio")[5] + "；" + sg("arppu_ratio")[4], "管理層自揭 KPI 經媒體轉述（約高 50%）；只用於把影像與設計收入拆成兩類應用，不改變合計", "0.00")
inp("pen0", "反事實付費率：若無 AI 功能，生活場景應用付費率停在 FY2024 水準", "%", 0.040, 0.046, 0.055, "Assumed",
    "FY2024 生活場景付費率 4.6%（Verified）；公司把付費率上升歸因於 AI 功能（Interested-party），無對照實驗", "只用於拆出「AI 帶動」的收入，不改變營收合計", "0.0%")
inp("gl_A", "情境 A：生活場景應用 MAU 年增（FY2027 起）", "%", None, 0.01, None, "Assumed", "FY2024→1H26 由 244 到 249，大致持平；A＝AI 新功能帶回流量", "", "0.0%")
inp("gl_B", "情境 B：同上", "%", None, 0.0, None, "Assumed", "同上；基準持平", "", "0.0%")
inp("gl_C", "情境 C：同上", "%", None, -0.03, None, "Assumed", "同上；C＝豆包、即夢等免費大模型工具分走修圖與生成需求", "", "0.0%")
inp("penl32_A", "情境 A：生活場景應用付費率 FY2032E", "%", None, 0.095, None, "Assumed", "無證據；FY2024 4.6%→1H26 6.5%，每年升約 1.3 個百分點（每半年約 0.6）；A＝由 FY2026E 7.25% 起每年升約 0.4 個百分點（約為歷史速度的三分之一）", "", "0.0%")
inp("penl32_B", "情境 B：同上", "%", None, 0.085, None, "Assumed", "同上；基準＝由 FY2026E 7.25% 起每年升約 0.2 個百分點", "", "0.0%")
inp("penl32_C", "情境 C：同上", "%", None, 0.06, None, "Assumed", "同上；C＝免費工具商品化，付費率回落到 FY2025 水準", "", "0.0%")
inp("adj_pen", "生活場景付費率 FY2032E 平移（三情境同加；敏感度與反解用）", "pt", -0.015, 0.0, 0.015, "Assumed", "首要承重變數的單一參數敏感度；基準 0", "", "0.0%")
inp("gp27_A", "情境 A：生產力應用 MAU 年增 FY2027", "%", None, 0.35, None, "Assumed", "FY2025 +9%、1H26 年增 +43.5%（海外 AI 應用）；A＝海外 AI 應用留存良好", "", "0%")
inp("gp27_B", "情境 B：同上", "%", None, 0.25, None, "Assumed", "同上；基準", "", "0%")
inp("gp27_C", "情境 C：同上", "%", None, 0.10, None, "Assumed", "同上；C＝海外留存差、投放效率下降", "", "0%")
inp("gp32_A", "情境 A：生產力應用 MAU 年增 FY2032（FY2027 起線性）", "%", None, 0.12, None, "Assumed", "無證據", "", "0%")
inp("gp32_B", "情境 B：同上", "%", None, 0.08, None, "Assumed", "同上", "", "0%")
inp("gp32_C", "情境 C：同上", "%", None, 0.0, None, "Assumed", "同上", "", "0%")
inp("penp32_A", "情境 A：生產力應用付費率 FY2032E", "%", None, 0.10, None, "Assumed", "FY2025 9.0%、1H26 7.1%（Hist 頁）；A＝回到並超過 FY2025", "", "0.0%")
inp("penp32_B", "情境 B：同上", "%", None, 0.085, None, "Assumed", "同上；基準", "", "0.0%")
inp("penp32_C", "情境 C：同上", "%", None, 0.06, None, "Assumed", "同上；C＝通用 AI 工具替代，付費意願下降", "", "0.0%")
inp("arl_A", "情境 A：生活場景應用 ARPPU 年增（FY2027 起）", "%", None, 0.03, None, "Assumed", "FY2025 推得年 ARPPU 約 189 人民幣、1H26 年化約 188（Hist 頁，Derived），近兩年持平；A＝AI 高階方案提價", "", "0.0%")
inp("arl_B", "情境 B：同上", "%", None, 0.01, None, "Assumed", "同上；基準", "", "0.0%")
inp("arl_C", "情境 C：同上", "%", None, -0.02, None, "Assumed", "同上；C＝免費工具壓價", "", "0.0%")

sec("C. 廣告與其他")
inp("g_h2ad", "廣告 2H26E 年增（＝1H26 年增持平）", "%", YOYH["ad"] - 0.06, f"=Q!{h1_26}{Qr['ad']}/Q!{h1_25}{Qr['ad']}-1", YOYH["ad"] + 0.06, "Derived", "1H26 廣告 414.7 對 1H25 433.5（−4.4%）", "", "0.0%")
inp("ad_g27", "廣告年增：FY2027", "%", -0.10, -0.03, 0.03, "Assumed", "FY2025 −1.3%、1H26 −4.4%；生活場景 MAU 持平、公司把版位讓給訂閱", "", "0.0%")
inp("ad_g32", "廣告年增：FY2032（FY2027 起線性）", "%", -0.05, 0.0, 0.03, "Assumed", "無證據", "", "0.0%")
inp("oth_g", "其他收入年增（2H26E 起）", "%", 0.0, 0.05, 0.10, "Assumed", "FY2025 62.1、1H26 29.1（+3.9%）；金額小", "", "0.0%")

sec("D. 成本：算力成本（AI 生成與推論）與非算力成本分列；營業費用")
inp("ocogs", "非算力銷售成本占營收（FY2025；支付通道、分成、人員等）", "%", None, f"=(Hist!D{{y_cogs}}-Hist!D{{y_comp}})/Hist!D{{y_rev}}", None, "Derived", "（FY2025 銷售成本 1,019.9 − 算力、頻寬、儲存與 API 成本 414.9）÷ 營收 3,858.7（Hist 頁）", "預測期持平", "0.0%")
inp("cogs_h2", "2H26E 銷售成本占營收（＝1H26）", "%", COGS_H1 - 0.02, f"=Q!{h1_26}{Qr['cogs']}/Q!{h1_26}{Qr['rev']}", COGS_H1 + 0.03, "Derived", "1H26 631.3 ÷ 2,212.8＝28.5%；1H25 24.7%（毛利率 75.3% → 71.5%，公司稱算力與 API 成本上升）", "", "0.0%")
inp("cc32_A", "情境 A：算力成本占影像與設計收入 FY2032E", "%", None, 0.12, None, "Assumed", "FY2024 16.1%、FY2025 14.0%（414.9 ÷ 2,954.0，Derived）；逾 96% 輸出由自研模型生成；A＝單位算力成本降幅大於用量增幅", "", "0.0%")
inp("cc32_B", "情境 B：同上", "%", None, 0.15, None, "Assumed", "同上；基準＝約持平 FY2026E", "", "0.0%")
inp("cc32_C", "情境 C：同上", "%", None, 0.20, None, "Assumed", "同上；C＝AI 生成用量（1H26 算力點消耗 +113%）增長快於單位成本下降，且為留住用戶不能漲價", "", "0.0%")
inp("opx_h2", "2H26E 營業費用（銷售、行政、研發）占營收（＝1H26）", "%", OPX_H1 - 0.03, f"=Q!{h1_26}{Qr['opx']}/Q!{h1_26}{Qr['rev']}", OPX_H1 + 0.03, "Derived", "1H26 1,023.5 ÷ 2,212.8＝46.3%；FY2025 51.7%（不含可換股債券非現金開支 511.8）", "", "0.0%")
inp("opx32", "營業費用占營收 FY2032E（FY2026E 起線性）", "%", 0.38, 0.42, 0.46, "Assumed", "FY2024 59.6%（1,784.6 ÷ 2,996.2＝59.56%）、FY2025 51.7%、1H26 46.3%（營運槓桿）；研發含自研模型人員", "", "0.0%")
inp("oinc_pct", "其他收入（營業外補助等）占營收（近十二個月）", "%", None, OINC_PCT, None, "Derived", "（2H25 5.5＋1H26 5.7）÷ 近十二個月營收（Q 頁）", "", "0.00%")
inp("fin_net", "財務收支淨額與權益法損益（年；1H26 x 2）", "百萬人民幣", FIN2 * 2, FIN2, 0.0, "Derived", "1H26 財務收益 52.2 − 財務成本 71.8（含可換股債券利息與攤銷）", "只影響 EPS 與損益表", "#,##0.0")
inp("tax", "稅率（NOPAT 與預測期損益）", "%", 0.15, 0.17, 0.25, "Assumed", "1H26 有效稅率 17.2%（128.1 ÷ 745.6）；FY2025 23.0%（含不可扣除的可換股債券開支）；高新技術企業 15%、法定 25%", "", "0.0%")
inp("da_g", "FY2026E 折舊攤銷相對 FY2025 年增", "%", 0.0, 0.05, 0.15, "Assumed", "FY2025 79.4（折舊 67.3＋攤銷 12.1）；1H26 未單列（未找到）", "", "0%")
inp("capex_h2", "資本開支 2H26E（DCF stub 用）", "百萬人民幣", 15, 30, 60, "Assumed", "1H26 16.3、FY2025 49.9、FY2024 53.0（算力以雲端租用為主，自有資本開支小）", "", "#,##0.0")
inp("capex_pct", "資本開支占營收（FY2027 起）", "%", 0.007, 0.012, 0.02, "Assumed", "FY2024 1.8%、FY2025 1.3%、1H26 0.7%", "", "0.0%")
inp("life", "折舊年限", "年", 3, 4, 6, "Assumed", "公司未揭露加權年限（未找到）", "", "0")
inp("wc_k", "營運資金增加占營收增量", "%", -0.10, -0.05, 0.0, "Assumed", "訂閱預收（合約負債）隨訂閱成長而增加，營運資金為負；歷史比率未逐項計算", "", "0%")
inp("dps0", "每股股利（近一年宣派：FY2025 末期 0.05＋FY2026 中期 0.067，港元）", "港元", None, "=0.05+0.067", None, "Derived", DFY + "；" + D1, "股息由股份溢價派付；約為經調整歸母淨利 40%（公司說法）；2025-02 特別股息 0.109 為一次性、不計", "0.000")
inp("dps_g", "每股股利年增", "%", 0.0, 0.10, 0.15, "Assumed", "無正式政策；FY2024 0.0552 → FY2025 0.095 港元", "", "0%")
inp("sbc_pct", "股票薪酬占營收（近十二個月；DCF 加回對照用，不進主模型）", "%", None, SBC_PCT, None, "Derived", "近十二個月股票薪酬 ÷ 營收（Q 頁）", "主模型已把股票薪酬計為費用；Recon 並列加回讀數", "0.00%")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（中國 10 年期公債，{RFDATE.isoformat()}）", "%", None, sg("rf_cn")[1], None, sg("rf_cn")[6], sg("rf_cn")[5], f"現金流是人民幣，無風險利率跟現金流幣別走，和騰訊、快手、美團、阿里巴巴同一口徑（規格第 5 節第 7 條）；非官方收盤、單一來源。香港 10 年期 {sg('rf_hk')[1]:.2%} 列 Sens（rf,hk 案）", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, RFDATE, None, "Interested-party", sg("rf_cn")[5], "Trading Economics 頁面敘述日期")
inp("beta", "β（StockAnalysis 與 Yahoo Finance 5 年 β 1.39，Blume 調整）", "倍", 1.0, "=0.67*1.39+0.33", 1.5, "Derived", FN.DOC["SA_STAT"] + "；" + FN.DOC["YF"] + "（兩個來源同為 1.39，視為同一路徑）",
    "低＝1.00（港股同業快手 Blume 1.18、騰訊 0.83 的中位，對照）、高＝1.50；對恒生指數迴歸的美圖 β 未找到", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%；樣板快手、美團同用 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.005, 0.015, 0.03, "Assumed", "可換股債券票息 1%，但帳面以實際利率攤銷（1H26 財務成本 71.8 主要為其利息與攤銷，年化約 10%）；有息負債只占資本約 9%", "", "0.0%")
inp("g_tv", "永續成長率", "%", 0.015, 0.025, 0.035, "Assumed", "DCF 標準規格預設 3%，取 2.5%；阿里巴巴、美團用 2.0%，改用 2.0% 對目標價幾乎沒有影響（RONIC＝WACC）", "", "0.0%")
inp("rel_adj", "同業倍數相對調整：相對倍數（本公司 ÷ 同業；只有 PS 讀數，半年報、PSG 無成長比）", "倍", RMG["sens"]["low"], RMG["geo_base"], RMG["sens"]["high"], "Derived", "software_ai/data/relmult_hist/out/meitu.json：geo_base；" + RMG["base_source"] + "；規格 docs/plan/歷史相對倍數_PS與PSG.md", "低／高＝歷史相對 PS 最低／最高", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（高案：資料庫最近一季中位）", "倍", None, _pb, _dbm, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；高案改取歷史資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；快手 2026-12-24 已停用同一下限，本檔三情境企業價值都是正值，開關不影響結果", "只影響 EV 小於 0 的情境", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "市場共識平均目標價（2026-10-02 資料，港元）", "港元", None, 7.72, None, "Interested-party", sg("cons_tp")[5] + "；" + sg("cons_tp")[4], "來源誘因：賣方預估；只作對照，不進模型", "0.00")

NAMES_SCN = {f"{p}_{s}" for p in ("gl", "penl32", "gp27", "gp32", "penp32", "arl", "cc32", "tpw") for s in "ABC"}
SENS_SKIP = set()
SENS_NOMODEL = {"sbc_pct", "q3_subs", "q3_subp"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_meitu.py（寫出 data/facts_meitu.csv）、research_meitu.md；寫死的輸入由 data/inputs/in.csv 擁有。金額百萬人民幣，用戶百萬；每股值先以人民幣算、再轉港元；曆年制、半年報。", None)
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因／說明"]):
    put(IN, f"{L(j+1)}3", h, BOLD, HDR)
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        r += 1
        continue
    INR[row[0]] = r
    r += 1

# Hist 頁列號（In 頁 ocogs 公式引用）
HKEYS = list(FN.YDATA)
HR_ = {k: 4 + i for i, k in enumerate(HKEYS)}


def rsub(v):
    if not isinstance(v, str):
        return v
    v = re.sub(r"@(\w+)@", lambda m: f"E{INR[m.group(1)]}", v)
    return v.replace("{y_cogs}", str(HR_["y_cogs"])).replace("{y_comp}", str(HR_["y_comp"])).replace("{y_rev}", str(HR_["y_rev"]))


r = 4
IN_LAST = 0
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
for k, lab, unit, pre, fm in (("scn_gl", "生活場景應用 MAU 年增", "%", "gl", "0.0%"), ("scn_penl", "生活場景應用付費率 FY2032E", "%", "penl32", "0.0%"),
                              ("scn_arl", "生活場景應用 ARPPU 年增", "%", "arl", "0.0%"), ("scn_gp27", "生產力應用 MAU 年增 FY2027", "%", "gp27", "0%"),
                              ("scn_gp32", "生產力應用 MAU 年增 FY2032", "%", "gp32", "0%"), ("scn_penp", "生產力應用付費率 FY2032E", "%", "penp32", "0.0%"),
                              ("scn_cc", "算力成本占影像與設計收入 FY2032E", "%", "cc32", "0.0%"), ("scn_w", "情境權重", "%", "tpw", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, s in zip("DEF", "ABC"):
        put(IN, f"{col}{r}", f"=E{INR[pre + '_' + s]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {pre}_A／{pre}_B／{pre}_C；三情境在 AI 帶動的付費率與 ARPPU（首要）、海外 AI 生產力應用成長與留存、算力成本分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14
IN.column_dimensions["B"].width = 60
IN.column_dimensions["H"].width = 60
IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁（半年）
# =====================================================================================
Q = S["Q"]
put(Q, "A1", "Q — 半年歷史事實（美圖公司業績公告；逐列來源。百萬人民幣，公告千元 ÷ 1,000；持續經營業務口徑）", BOLD)
put(Q, "A2", "D＝1H25（2026 中期公告重列比較數）、E＝2H25（FY2025 − 1H25，Derived）、F＝1H26、G＝FY2025、H＝近十二個月（2H25＋1H26）、I＝2H26E（In 頁成長率與比率）、J＝FY2026E（F＋I）。公司不出季報。全文逐列見 data/facts_meitu.csv。", None)
QH = ["鍵", "指標", "單位"] + FN.HS + ["FY2025", "近十二個月", "2H26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
DERIVQ = {"gp": "={c}{rev}-{c}{cogs}", "opx": "={c}{sm}+{c}{ga}+{c}{rd}", "ebit_x": "={c}{gp}-{c}{opx}+{c}{oinc}", "oi": "={c}{ebit_x}+{c}{ogain}+{c}{cbx}+{c}{imp}",
          "pbt": "={c}{oi}+{c}{fin}+{c}{eqm}", "chk_ni": "={c}{pbt}-{c}{tax}-{c}{ni}", "gm": "={c}{gp}/{c}{rev}", "em": "={c}{ebit_x}/{c}{rev}"}
QLAB2 = {"gp": "毛利（Derived）", "opx": "營業費用合計（銷售＋行政＋研發；Derived）", "ebit_x": "核心經營利潤（毛利 − 營業費用 ＋ 其他收入；不含其他收益、可換股債券開支與減值；Derived；DCF 用）",
         "oi": "經營利潤（含其他收益與一次性項目；Derived）", "pbt": "除稅前利潤（Derived；與公告核對見 chk_ni）", "chk_ni": "檢查：除稅前利潤 − 所得稅 − 期內利潤（應為 0）",
         "gm": "毛利率（Derived）", "em": "核心經營利潤率（Derived）"}
PCTQ = {"gm", "em"}
cH = ["D", "E", "F"]
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k)
    put(Q, f"B{rr}", QLAB2.get(k) or FN.HLAB.get(k, k))
    put(Q, f"C{rr}", "%" if k in PCTQ else "百萬人民幣")
    fm = "0.0%" if k in PCTQ else "#,##0.0"
    if k in FN.HDATA:
        for c, v in zip(cH, FN.HDATA[k]):
            put(Q, f"{c}{rr}", v, BLUE, None, fm)
        put(Q, f"G{rr}", f"=D{rr}+E{rr}", None, None, fm)
        put(Q, f"H{rr}", f"=E{rr}+F{rr}", None, None, fm)
        put(Q, f"J{rr}", f"=F{rr}+I{rr}", None, None, fm)
    if k in DERIVQ:
        for c in cH + ["G", "H", "I", "J"]:
            put(Q, f"{c}{rr}", DERIVQ[k].format(c=c, **QROW), None, None, fm)
    tag = "Derived" if k in DERIVQ else "Verified"
    put(Q, f"K{rr}", tag)
    put(Q, f"L{rr}", "由上列 Derived" if tag == "Derived" else "美圖公司業績公告（中期：" + D1 + "；年度：" + DFY + "）；" + FN.HBASIS.get(k, "1H25、1H26 為公告值，2H25＝FY2025 − 1H25"))
R_ = QROW
I_ = lambda k: f"I{R_[k]}"
put(Q, I_("img"), f"=E{R_['img']}*(1+{I('g_h2img')})", None, None, "#,##0.0")
put(Q, I_("ad"), f"=E{R_['ad']}*(1+{I('g_h2ad')})", None, None, "#,##0.0")
put(Q, I_("oth"), f"=E{R_['oth']}*(1+{I('oth_g')})", None, None, "#,##0.0")
put(Q, I_("rev"), f"={I_('img')}+{I_('ad')}+{I_('oth')}", None, None, "#,##0.0")
put(Q, I_("cogs"), f"={I_('rev')}*{I('cogs_h2')}", None, None, "#,##0.0")
put(Q, I_("opx"), f"={I_('rev')}*{I('opx_h2')}", None, None, "#,##0.0")
put(Q, f"J{R_['opx']}", f"=F{R_['opx']}+I{R_['opx']}", None, None, "#,##0.0")
put(Q, I_("oinc"), f"={I_('rev')}*{I('oinc_pct')}", None, None, "#,##0.0")
for k in ("ogain", "cbx", "imp", "eqm"):
    put(Q, I_(k), "=0", None, None, "#,##0.0")
put(Q, I_("fin"), f"={I('fin_net')}/2", None, None, "#,##0.0")
put(Q, I_("tax"), f"=MAX(0,{I_('pbt')})*{I('tax')}", None, None, "#,##0.0")
put(Q, I_("ni"), f"={I_('pbt')}-{I_('tax')}", None, None, "#,##0.0")
put(Q, I_("chk_ni"), "", None, None, None)
for k in ("sm", "ga", "rd", "sbc"):
    Q[f"I{R_[k]}"].value = None; Q[f"J{R_[k]}"].value = None
QSR = QROW["em"] + 3
put(Q, f"A{QSR}", "單點事實（facts_meitu.py 的 SINGLE；數值＝D 欄）", BOLD)
for j, h in enumerate(["鍵", "指標", "單位", "數值", "期間／日期", "口徑", "標記", "出處", "來源誘因"]):
    put(Q, f"{L(j+1)}{QSR+1}", h, BOLD, HDR)
QS1 = {}
rr = QSR + 2
for k, (m, v, u, p, b, s_, t, inc) in FN.SINGLE.items():
    QS1[k] = rr
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", m); put(Q, f"C{rr}", u); put(Q, f"D{rr}", v, BLUE); put(Q, f"E{rr}", p); put(Q, f"F{rr}", b); put(Q, f"G{rr}", t); put(Q, f"H{rr}", s_); put(Q, f"I{rr}", inc)
    rr += 1
put(Q, f"A{rr+1}", "未找到清單（不估計）", BOLD)
for i_, nf in enumerate(FN.NOTFOUND):
    put(Q, f"A{rr+2+i_}", f"未找到：{nf}")
Q.column_dimensions["B"].width = 50

# =====================================================================================
# Hist 頁：年度歷史（FY2024–FY2025）與期末營運指標
# =====================================================================================
HS_ = S["Hist"]
put(HS_, "A1", "Hist — 年度歷史（FY2024 重列、FY2025；百萬人民幣，持續經營業務）與期末營運指標（百萬用戶）。取 2025 年度業績公告", BOLD)
for j, h in enumerate(["項目", "單位", "FY2024", "FY2025", "標記", "來源"]):
    put(HS_, f"{L(j+1)}3", h, BOLD, HDR)
for k, (lab, vals) in FN.YDATA.items():
    rr = HR_[k]
    put(HS_, f"A{rr}", lab); put(HS_, f"B{rr}", "百萬人民幣")
    for j, v in enumerate(vals):
        put(HS_, f"{L(3+j)}{rr}", round(v, 3), BLUE, None, "#,##0.0")
    put(HS_, f"E{rr}", "Verified"); put(HS_, f"F{rr}", "美圖公司 2025 年度業績公告（" + DFY + "）")
rr = max(HR_.values()) + 1
HX = {}
for k, lab, f_, fm in (("chk_rev", "檢查：影像與設計＋廣告＋其他 − 合併營收", "={c}{y_img}+{c}{y_ad}+{c}{y_oth}-{c}{y_rev}", "0.000"),
                       ("chk_pbt", "檢查：各項合計 − 除稅前利潤", "={c}{y_rev}-{c}{y_cogs}-{c}{y_sm}-{c}{y_ga}-{c}{y_rd}+{c}{y_oinc}+{c}{y_ogain}+{c}{y_cbx}+{c}{y_imp}+{c}{y_fin}+{c}{y_eqm}-{c}{y_pbt}", "0.000"),
                       ("core", "核心經營利潤（毛利 − 營業費用 ＋ 其他收入；Derived）", "={c}{y_rev}-{c}{y_cogs}-{c}{y_sm}-{c}{y_ga}-{c}{y_rd}+{c}{y_oinc}", "#,##0.0"),
                       ("core_m", "核心經營利潤率（Derived）", "=({c}{y_rev}-{c}{y_cogs}-{c}{y_sm}-{c}{y_ga}-{c}{y_rd}+{c}{y_oinc})/{c}{y_rev}", "0.0%"),
                       ("gm", "毛利率（Derived）", "=1-{c}{y_cogs}/{c}{y_rev}", "0.0%"),
                       ("cc", "算力成本占影像與設計收入（Derived）", "={c}{y_comp}/{c}{y_img}", "0.0%")):
    HX[k] = rr
    put(HS_, f"A{rr}", lab)
    for c in "CD":
        put(HS_, f"{c}{rr}", f_.format(c=c, **HR_), None, None, fm)
    rr += 1
rr += 1
put(HS_, f"A{rr}", "期末營運指標（百萬；公司營運數據，Verified）", BOLD)
rr += 1
for j, h in enumerate(["項目", "單位", "FY2024", "1H25", "FY2025", "1H26", "標記", "來源"]):
    put(HS_, f"{L(j+1)}{rr}", h, BOLD, HDR)
rr += 1
OR_ = {}
for k, (lab, vals) in FN.OPS.items():
    OR_[k] = rr
    put(HS_, f"A{rr}", lab); put(HS_, f"B{rr}", "百萬")
    for j, v in enumerate(vals):
        put(HS_, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0.00")
    put(HS_, f"G{rr}", "Verified"); put(HS_, f"H{rr}", "美圖公司業績公告（年度：" + DFY + "；中期：" + D1 + "）")
    rr += 1
for k, lab, f_ in (("subs", "付費訂閱用戶合計（期末）", "={c}{subs_l}+{c}{subs_p}"), ("pen_l", "生活場景應用付費率（Derived）", "={c}{subs_l}/{c}{mau_l}"),
                   ("pen_p", "生產力應用付費率（Derived）", "={c}{subs_p}/{c}{mau_p}"), ("pen", "整體付費率（Derived）", "=({c}{subs_l}+{c}{subs_p})/({c}{mau_l}+{c}{mau_p})")):
    OR_[k] = rr
    put(HS_, f"A{rr}", lab); put(HS_, f"B{rr}", "百萬" if k == "subs" else "%")
    for c in "CDEF":
        put(HS_, f"{c}{rr}", f_.format(c=c, **OR_), None, None, "#,##0.00" if k == "subs" else "0.0%")
    put(HS_, f"G{rr}", "Derived")
    rr += 1
HARP = rr
put(HS_, f"A{rr}", "生活場景應用年 ARPPU（FY2025；＝影像與設計收入 ÷（生活場景平均付費用戶 ＋ ARPPU 倍數 x 生產力平均付費用戶），人民幣／年）")
put(HS_, f"D{rr}", f"=D{HR_['y_img']}/((C{OR_['subs_l']}+E{OR_['subs_l']})/2+{I('arppu_r')}*(C{OR_['subs_p']}+E{OR_['subs_p']})/2)", None, None, "0.0"); put(HS_, f"G{rr}", "Derived")
rr += 1
HARP2 = rr
put(HS_, f"A{rr}", "生活場景應用年 ARPPU（1H26 年化；1H26 影像與設計收入 x 2 ÷ 同上平均付費用戶，人民幣／年）")
put(HS_, f"D{rr}", f"=Q!F{QROW['img']}*2/((E{OR_['subs_l']}+F{OR_['subs_l']})/2+{I('arppu_r')}*(E{OR_['subs_p']}+F{OR_['subs_p']})/2)", None, None, "0.0"); put(HS_, f"G{rr}", "Derived")
HS_.column_dimensions["A"].width = 60

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收推導與損益（百萬人民幣；三情境 A／B／C；FY2024A–FY2025A 實績，FY2026E＝1H26 實績＋2H26E 預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組（AI 原生應用與代理：訂閱制影像與設計工具）：影像與設計收入＝Σ（生活場景、生產力）平均付費用戶 x 年 ARPPU；付費用戶＝MAU x 付費率。"
    "AI 帶動收入＝生產力應用收入（AI 原生：美圖設計室、開拍、Vmake、MVLAND 等）＋ 生活場景應用收入 x（1 − 反事實付費率 ÷ 實際付費率）。"
    "銷售成本＝非算力成本率 x 營收 ＋ 算力成本率 x 影像與設計收入（算力、頻寬、儲存與第三方 API）。AI 淨效果（毛利層）＝AI 帶動收入 x（1 − 非算力成本率）− 算力成本（算力全數歸給 AI，偏保守）。"
    "核心經營利潤＝毛利 − 營業費用 ＋ 其他收入；DCF 用核心經營利潤，其他收益（投資公允價值變動）、可換股債券非現金開支與減值只進損益表。", None)
HRW = 4
put(PL, f"A{HRW}", "項目", BOLD, HDR); put(PL, f"B{HRW}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HRW}", y, BOLD, HDR)
TR, SR_, CR = 5, 6, 7
put(PL, f"A{TR}", "年度序號 t（FY2026＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{SR_}", "路徑比例（FY2026＝0，FY2032＝1）"); put(PL, f"B{SR_}", "比例")
put(PL, f"A{CR}", "成長率收斂比例（FY2027＝0，FY2032＝1）"); put(PL, f"B{CR}", "比例")
for j in range(NY):
    put(PL, f"{CL[j]}{TR}", j - J26)
    put(PL, f"{CL[j]}{SR_}", f"=MAX(0,{CL[j]}{TR})/6", None, None, "0.000")
    put(PL, f"{CL[j]}{CR}", f"=MAX(0,{CL[j]}{TR}-1)/5", None, None, "0.000")

BLOCK = ["mau_l", "pen_l", "subs_l", "mau_p", "gpg", "pen_p", "subs_p", "subs", "arppu_l", "arppu_p", "img_l", "img_p", "img", "chk_img",
         "pen_avg", "ai_l", "ai_img", "ai_sh", "ad", "oth", "rev", "chk_seg",
         "cc", "comp", "ocg", "cogs", "gp", "gm", "opx_p", "opx", "oinc", "ebit", "em", "ai_net", "chk_oi",
         "ogain", "oi", "om", "da", "capex", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {"mau_l": ("生活場景應用 MAU（期末）", "百萬"), "pen_l": ("生活場景應用付費率（期末）", "%"), "subs_l": ("生活場景應用付費用戶（期末）", "百萬"),
         "mau_p": ("生產力應用 MAU（期末；AI 原生、逾 8 成在海外）", "百萬"), "gpg": ("生產力應用 MAU 年增", "%"), "pen_p": ("生產力應用付費率（期末）", "%"),
         "subs_p": ("生產力應用付費用戶（期末）", "百萬"), "subs": ("付費訂閱用戶合計（期末）", "百萬"),
         "arppu_l": ("生活場景應用年 ARPPU（人民幣／年）", "人民幣"), "arppu_p": ("生產力應用年 ARPPU（＝倍數 x 生活場景）", "人民幣"),
         "img_l": ("生活場景應用收入（平均付費用戶 x ARPPU）", "百萬人民幣"), "img_p": ("生產力應用收入（AI 原生；平均付費用戶 x ARPPU）", "百萬人民幣"),
         "img": ("影像與設計產品收入", "百萬人民幣"), "chk_img": ("檢查：影像與設計收入 − 兩類應用收入合計", "百萬人民幣"),
         "pen_avg": ("生活場景應用平均付費率（平均付費用戶 ÷ 平均 MAU）", "%"),
         "ai_l": ("AI 帶動：生活場景應用付費率高於反事實的收入", "百萬人民幣"), "ai_img": ("AI 帶動的影像與設計收入（生產力應用＋生活場景 AI 帶動）", "百萬人民幣"),
         "ai_sh": ("AI 帶動收入占影像與設計收入", "%"), "ad": ("廣告收入", "百萬人民幣"), "oth": ("其他收入", "百萬人民幣"), "rev": ("合併營收", "百萬人民幣"),
         "chk_seg": ("檢查：營收類型合計 − 合併營收", "百萬人民幣"),
         "cc": ("算力成本率（占影像與設計收入）", "%"), "comp": ("算力、頻寬、儲存與 API 成本", "百萬人民幣"), "ocg": ("非算力銷售成本", "百萬人民幣"),
         "cogs": ("銷售成本", "百萬人民幣"), "gp": ("毛利", "百萬人民幣"), "gm": ("毛利率", "%"), "opx_p": ("營業費用率（銷售、行政、研發）", "%"),
         "opx": ("營業費用（銷售、行政、研發）", "百萬人民幣"), "oinc": ("其他收入（營業外補助等）", "百萬人民幣"),
         "ebit": ("核心經營利潤（DCF 用；不含其他收益、可換股債券開支與減值）", "百萬人民幣"), "em": ("核心經營利潤率", "%"),
         "ai_net": ("AI 淨效果（毛利層）＝AI 帶動收入 x（1 − 非算力成本率）− 算力成本", "百萬人民幣"),
         "chk_oi": ("檢查：毛利 − 營業費用 ＋ 其他收入 − 核心經營利潤", "百萬人民幣"),
         "ogain": ("其他收益、可換股債券開支與減值（只進損益表）", "百萬人民幣"), "oi": ("經營利潤（IFRS 口徑，含其他收益與一次性項目）", "百萬人民幣"), "om": ("經營利潤率", "%"),
         "da": ("折舊攤銷", "百萬人民幣"), "capex": ("資本開支", "百萬人民幣"), "nonop": ("財務收支淨額與權益法損益", "百萬人民幣"),
         "pbt": ("除稅前利潤", "百萬人民幣"), "tax": ("所得稅", "百萬人民幣"), "ni": ("期間利潤（持續經營）", "百萬人民幣"), "eps": ("EPS（期間利潤 ÷ 完全稀釋股數，人民幣）", "人民幣")}
PCT = {"pen_l", "gpg", "pen_p", "pen_avg", "ai_sh", "cc", "gm", "opx_p", "em", "om"}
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
QJ = lambda k: f"Q!$J${QROW[k]}"
HC = {0: "C", 1: "D"}
OPC2 = {0: "C", 1: "E"}     # Hist 營運指標欄：FY2024→C、FY2025→E
for s in "ABC":
    R = PR[s]
    for j in range(NY):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        if j < J26:
            hc, oc = HC[j], OPC2[j]
            for k, hk in (("img", "y_img"), ("ad", "y_ad"), ("oth", "y_oth"), ("rev", "y_rev"), ("cogs", "y_cogs"), ("comp", "y_comp")):
                f[k] = f"=Hist!{hc}{HR_[hk]}"
            for k, ok in (("mau_l", "mau_l"), ("subs_l", "subs_l"), ("mau_p", "mau_p"), ("subs_p", "subs_p")):
                f[k] = f"=Hist!{oc}{OR_[ok]}"
            f["pen_l"] = f"={c}{R['subs_l']}/{c}{R['mau_l']}"; f["pen_p"] = f"={c}{R['subs_p']}/{c}{R['mau_p']}"; f["subs"] = f"={c}{R['subs_l']}+{c}{R['subs_p']}"
            f["chk_seg"] = f"={c}{R['img']}+{c}{R['ad']}+{c}{R['oth']}-{c}{R['rev']}"
            f["cc"] = f"={c}{R['comp']}/{c}{R['img']}"
            f["ocg"] = f"={c}{R['cogs']}-{c}{R['comp']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["gm"] = f"={c}{R['gp']}/{c}{R['rev']}"
            f["opx"] = f"=Hist!{hc}{HR_['y_sm']}+Hist!{hc}{HR_['y_ga']}+Hist!{hc}{HR_['y_rd']}"; f["opx_p"] = f"={c}{R['opx']}/{c}{R['rev']}"
            f["oinc"] = f"=Hist!{hc}{HR_['y_oinc']}"
            f["ebit"] = f"=Hist!{hc}{HX['core']}"; f["em"] = f"={c}{R['ebit']}/{c}{R['rev']}"
            f["chk_oi"] = f"={c}{R['gp']}-{c}{R['opx']}+{c}{R['oinc']}-{c}{R['ebit']}"
            f["ogain"] = f"=Hist!{hc}{HR_['y_ogain']}+Hist!{hc}{HR_['y_cbx']}+Hist!{hc}{HR_['y_imp']}"
            f["oi"] = f"={c}{R['ebit']}+{c}{R['ogain']}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            f["nonop"] = f"=Hist!{hc}{HR_['y_fin']}+Hist!{hc}{HR_['y_eqm']}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["tax"] = f"=Hist!{hc}{HR_['y_tax']}"; f["ni"] = f"=Hist!{hc}{HR_['y_ni']}"
            f["da"] = f"=Hist!{hc}{HR_['y_da']}"; f["capex"] = f"=Hist!{hc}{HR_['y_capex']}"
            if j == 1:
                f["arppu_l"] = f"=Hist!D{HARP}"; f["arppu_p"] = f"={I('arppu_r')}*{c}{R['arppu_l']}"
                f["img_l"] = f"=({p}{R['subs_l']}+{c}{R['subs_l']})/2*{c}{R['arppu_l']}"; f["img_p"] = f"=({p}{R['subs_p']}+{c}{R['subs_p']})/2*{c}{R['arppu_p']}"
                f["chk_img"] = f"={c}{R['img']}-{c}{R['img_l']}-{c}{R['img_p']}"
        else:
            first = j == J26
            if first:
                f["mau_l"] = f"={I('mau_l26')}"; f["pen_l"] = f"={I('pen_l26')}"
                f["mau_p"] = f"={I('mau_p26')}"; f["gpg"] = f"={c}{R['mau_p']}/{p}{R['mau_p']}-1"; f["pen_p"] = f"={I('pen_p26')}"
                f["img"] = f"={QJ('img')}"
                f["arppu_l"] = f"={c}{R['img']}/(({p}{R['subs_l']}+{c}{R['subs_l']})/2+{I('arppu_r')}*({p}{R['subs_p']}+{c}{R['subs_p']})/2)"
                f["ad"] = f"={QJ('ad')}"; f["oth"] = f"={QJ('oth')}"; f["rev"] = f"={QJ('rev')}"
                f["cogs"] = f"={QJ('cogs')}"; f["ocg"] = f"={I('ocogs')}*{c}{R['rev']}"; f["comp"] = f"={c}{R['cogs']}-{c}{R['ocg']}"; f["cc"] = f"={c}{R['comp']}/{c}{R['img']}"
                f["opx"] = f"={QJ('opx')}"; f["opx_p"] = f"={c}{R['opx']}/{c}{R['rev']}"; f["oinc"] = f"={QJ('oinc')}"
                f["ebit"] = f"={c}{R['gp']}-{c}{R['opx']}+{c}{R['oinc']}"
                f["chk_oi"] = f"={c}{R['ebit']}-{QJ('ebit_x')}"
                f["ogain"] = f"={QJ('ogain')}+{QJ('cbx')}+{QJ('imp')}"
                f["nonop"] = f"={QJ('fin')}+{QJ('eqm')}"; f["tax"] = f"={QJ('tax')}"
                f["da"] = f"={p}{R['da']}*(1+{I('da_g')})"; f["capex"] = f"=Q!D{QS1['capex_h126']}+{I('capex_h2')}"
            else:
                f["mau_l"] = f"={p}{R['mau_l']}*(1+{scn(s,'gl')})"
                f["pen_l"] = f"={I('pen_l26')}+({scn(s,'penl32')}+{I('adj_pen')}-{I('pen_l26')})*{c}${SR_}"
                f["gpg"] = f"={scn(s,'gp27')}+({scn(s,'gp32')}-{scn(s,'gp27')})*{c}${CR}"
                f["mau_p"] = f"={p}{R['mau_p']}*(1+{c}{R['gpg']})"
                f["pen_p"] = f"={I('pen_p26')}+({scn(s,'penp32')}-{I('pen_p26')})*{c}${SR_}"
                f["arppu_l"] = f"={p}{R['arppu_l']}*(1+{scn(s,'arl')})"
                f["img"] = f"={c}{R['img_l']}+{c}{R['img_p']}"
                f["ad"] = f"={p}{R['ad']}*(1+{I('ad_g27')}+({I('ad_g32')}-{I('ad_g27')})*{c}${CR})"
                f["oth"] = f"={p}{R['oth']}*(1+{I('oth_g')})"
                f["rev"] = f"={c}{R['img']}+{c}{R['ad']}+{c}{R['oth']}"
                f["cc"] = f"=${c26}{R['cc']}+({scn(s,'cc32')}-${c26}{R['cc']})*{c}${SR_}"
                f["comp"] = f"={c}{R['cc']}*{c}{R['img']}"; f["ocg"] = f"={I('ocogs')}*{c}{R['rev']}"; f["cogs"] = f"={c}{R['ocg']}+{c}{R['comp']}"
                f["opx_p"] = f"=${c26}{R['opx_p']}+({I('opx32')}-${c26}{R['opx_p']})*{c}${SR_}"
                f["opx"] = f"={c}{R['opx_p']}*{c}{R['rev']}"; f["oinc"] = f"={I('oinc_pct')}*{c}{R['rev']}"
                f["ebit"] = f"={c}{R['gp']}-{c}{R['opx']}+{c}{R['oinc']}"
                f["chk_oi"] = f"={c}{R['gp']}-{c}{R['opx']}+{c}{R['oinc']}-{c}{R['ebit']}"
                f["ogain"] = 0
                f["nonop"] = f"={I('fin_net')}"
                f["tax"] = f"=MAX(0,{c}{R['pbt']})*{I('tax')}"
                f["capex"] = f"={c}{R['rev']}*{I('capex_pct')}"
                f["da"] = f"={p}{R['da']}+({p}{R['capex']}-{p}{R['da']})/{I('life')}"
            f["subs_l"] = f"={c}{R['mau_l']}*{c}{R['pen_l']}"; f["subs_p"] = f"={c}{R['mau_p']}*{c}{R['pen_p']}"; f["subs"] = f"={c}{R['subs_l']}+{c}{R['subs_p']}"
            if not first:
                f["gpg"] = f["gpg"]
            f["arppu_p"] = f"={I('arppu_r')}*{c}{R['arppu_l']}"
            f["img_l"] = f"=({p}{R['subs_l']}+{c}{R['subs_l']})/2*{c}{R['arppu_l']}"; f["img_p"] = f"=({p}{R['subs_p']}+{c}{R['subs_p']})/2*{c}{R['arppu_p']}"
            f["chk_img"] = f"={c}{R['img']}-{c}{R['img_l']}-{c}{R['img_p']}"
            f["chk_seg"] = f"={c}{R['img']}+{c}{R['ad']}+{c}{R['oth']}-{c}{R['rev']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["gm"] = f"={c}{R['gp']}/{c}{R['rev']}"
            f["em"] = f"={c}{R['ebit']}/{c}{R['rev']}"
            f["oi"] = f"={c}{R['ebit']}+{c}{R['ogain']}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["eps"] = f"={c}{R['ni']}/{I('sh_val')}"
        if j >= 1:
            f["pen_avg"] = f"=({p}{R['subs_l']}+{c}{R['subs_l']})/({p}{R['mau_l']}+{c}{R['mau_l']})"
            f["ai_l"] = f"={c}{R['img_l']}*MAX(0,1-{I('pen0')}/{c}{R['pen_avg']})"
            f["ai_img"] = f"={c}{R['img_p']}+{c}{R['ai_l']}"
            f["ai_sh"] = f"={c}{R['ai_img']}/{c}{R['img']}"
            f["ai_net"] = f"={c}{R['ai_img']}*(1-{I('ocogs')})-{c}{R['comp']}"
        if j == 1:
            f["gpg"] = f"={c}{R['mau_p']}/{p}{R['mau_p']}-1"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.0" if k in ("arppu_l", "arppu_p") else ("0.00" if k in ("eps", "mau_l", "mau_p", "subs_l", "subs_p", "subs") else "#,##0.0"))

# 標準損益表（情境 B）
row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；IFRS 合併，持續經營，百萬人民幣，EPS 人民幣）", BOLD, HDR)
row += 1
put(PL, f"A{row}", "項目", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{row}", y, BOLD, HDR)
STDH = row
row += 1
RB = PR["B"]
IX = {}
std_def = [("rev", "營收", "百萬人民幣", lambda c, j: f"={c}{RB['rev']}"), ("yoy", "營收年增率", "%", lambda c, j: (f"={c}{{rev}}/{CL[j-1]}{{rev}}-1" if j > 0 else None)),
           ("cogs", "營業成本（COGS）", "百萬人民幣", lambda c, j: f"={c}{RB['cogs']}"), ("gp", "毛利", "百萬人民幣", lambda c, j: f"={c}{RB['gp']}"),
           ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
           ("opx", "營業費用（淨，含其他收入與其他收益、一次性項目）", "百萬人民幣", lambda c, j: f"={c}{RB['gp']}-{c}{RB['oi']}"), ("oi", "營業利益", "百萬人民幣", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額：財務收支與權益法）", "百萬人民幣", lambda c, j: f"={c}{RB['nonop']}"), ("pti", "稅前利益", "百萬人民幣", lambda c, j: f"={c}{RB['pbt']}"),
           ("tax", "所得稅", "百萬人民幣", lambda c, j: f"={c}{RB['tax']}"),
           ("ni", "稅後淨利（持續經營）", "百萬人民幣", lambda c, j: f"={c}{RB['ni']}"), ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（持續經營淨利 ÷ 完全稀釋股數，人民幣；FY2024A–FY2025A 見公告）", "人民幣", lambda c, j: (f"={c}{RB['eps']}" if j >= J26 else None))]
for k, lab, unit, fn in std_def:
    IX[k] = row
    row += 1
for k, lab, unit, fn in std_def:
    rr_ = IX[k]
    put(PL, f"A{rr_}", lab); put(PL, f"B{rr_}", unit)
    for j in range(NY):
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
    for j in range(NY):
        c = CL[j]
        v = {"r_rev": (f"={c}{IX['rev']}/{CL[j-1]}{IX['rev']}-1" if j else None), "r_gm": f"={c}{IX['gm']}", "r_opm": f"={c}{IX['opm']}", "r_nm": f"={c}{IX['nm']}",
             "r_niy": (f'=IF({CL[j-1]}{IX["ni"]}<=0,"N/M",{c}{IX["ni"]}/{CL[j-1]}{IX["ni"]}-1)' if j else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：IFRS 合併、持續經營業務（2025 年終止的美妝供應鏈業務已扣除；FY2024 為重列值），非經調整。營業利益含其他收益（投資公允價值變動）、FY2025 可換股債券非現金開支 511.8 與減值；預測期這些項目基準 0。營業費用為殘差（毛利 − 營業利益）。FY2026E＝1H26 實績＋2H26E 預測。稅率 17%（Assumed）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額，百萬人民幣）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：訂閱恆等式（影像與設計＝兩類應用合計）差額（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_img']})" for c in CL[1:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：毛利 − 營業費用 ＋ 其他收入 − 核心經營利潤（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_oi']})" for c in CL) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
FC = list(range(J26, NY))   # FY2026E..FY2032E
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股票薪酬已計為費用、不加回）", BOLD)
put(DC, "A2", "金額百萬人民幣。期中折現；FY2026 只計評價日（2026-06-30）之後的 2H26 stub（FY2026E 核心經營利潤 − 1H26 實績，折舊取半年、資本開支取 In 頁 2H26E）。NOPAT＝EBIT − MAX(0, EBIT) x 稅率。EBIT＝核心經營利潤（不含其他收益、可換股債券開支與減值），金融資產已在股權橋。收支關卡取全年 FCFF。", None)
put(DC, "A4", "項目", BOLD, HDR); put(DC, "B4", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(DC, f"{CL[j]}4", y, BOLD, HDR)
put(DC, "A5", "期間占比（FY2026＝評價日至年底；其餘 1；FY2026 PV 用 stub 現金流，不乘此比例）")
put(DC, "A6", "折現期間（年，期中）")
put(DC, "A7", "折現因子（WACC）")
for j in FC:
    c = CL[j]
    if j == J26:
        put(DC, f"{c}5", f"=({I('fye26')}-{I('val_date')})/365", None, None, "0.000")
        put(DC, f"{c}6", f"={c}5/2", None, None, "0.000")
    else:
        put(DC, f"{c}5", 1, None, None, "0.000")
        put(DC, f"{c}6", f"=${c26}5+{j-J26-1}+0.5", None, None, "0.000")
    put(DC, f"{c}7", f"=1/(1+Val!$B$WACCROW)^{c}6", None, None, "0.0000")
DR = {}
row = 9
for s in "ABC":
    put(DC, f"A{row}", f"情境 {s}", BOLD, HDR)
    row += 1
    rows = {}
    for k, lab in (("oi", "營業利益（EBIT＝核心經營利潤）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) x 稅率"), ("da", "＋折舊攤銷"), ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2026 2H stub FCFF（2H26E EBIT x (1−稅率) ＋ 半年折舊 − 2H26E 資本開支 − 半年營運資金增加）"), ("pv", "FCFF 現值（FY2026 取 stub；折現率為可換股債券當債務的 WACC，換股情境的現值在 Val 頁另算）"),
                   ("int", "稅後淨利息（只算有息負債 x 稅前負債成本 x (1 − 稅率)；未計類現金利息收入，故偏保守）"),
                   ("div", "股利（每股股利 ÷ 港元兌人民幣 x 流通股數）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
        rows[k] = row
        put(DC, f"A{row}", lab)
        row += 1
    DR[s] = rows
    R = PR[s]
    put(DC, f"{c25}{rows['da']}", f"=PL!{c25}{R['da']}", None, None, "#,##0.0")
    put(DC, f"{c25}{rows['cx']}", f"=PL!{c25}{R['capex']}", None, None, "#,##0.0")
    for j in FC:
        c = CL[j]; p = CL[j - 1]
        put(DC, f"{c}{rows['oi']}", f"=PL!{c}{R['ebit']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['nopat']}", f"={c}{rows['oi']}-MAX(0,{c}{rows['oi']})*{I('tax')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['da']}", f"=PL!{c}{R['da']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['capex']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        if j == J26:
            e2 = f"(PL!{c}{R['ebit']}-Q!F{QROW['ebit_x']})"
            put(DC, f"{c}{rows['stub']}", f"={e2}-MAX(0,{e2})*{I('tax')}+PL!{c}{R['da']}/2-{I('capex_h2')}-{c}{rows['wc']}/2", None, None, "#,##0.0")
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['stub']}*{c}$7", None, None, "#,##0.0")
        else:
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*(Val!$B$KDROW)*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}/{I('fxh')}*(1+{I('dps_g')})^{j-J26}*({I('sh_out')}+{I('cb_sh')}*IF({I('cb_conv')}=1,1,0))", None, None, "#,##0.0")
        put(DC, f"{c}{rows['gap']}", f"={c}{rows['fcff']}-{c}{rows['int']}-{c}{rows['div']}", None, None, "#,##0.0")
    row += 1
DC.column_dimensions["A"].width = 60

# =====================================================================================
# CF 頁：收支關卡
# =====================================================================================
CF = S["CF"]
put(CF, "A1", "CF — 收支關卡（個股模型原則第 10 節第 63 條）：FY2026–FY2030 五年 FCFF − 稅後利息 − 股利 合計；三情境並排，B 為基準", BOLD)
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub）；股利＝近一年宣派每股股利 0.117 港元按 In 頁年增。稅後淨利息只算有息負債利息，未計類現金（約 47.5 億人民幣）的利息收入，收支關卡因此偏保守。")
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(CF, f"{L(j+1)}4", h, BOLD, HDR)
CFR = {}
rr = 5
for k, lab in (("fcff", "FY2026–FY2030 FCFF 合計"), ("int", "FY2026–FY2030 稅後利息 合計"), ("div", "FY2026–FY2030 股利 合計")):
    CFR[k] = rr
    put(CF, f"A{rr}", lab)
    for s, c in zip("ABC", "BCD"):
        put(CF, f"{c}{rr}", f"=SUM(DCF!{c26}{DR[s][k]}:{c30}{DR[s][k]})", None, None, "#,##0.0")
    rr += 1
CFR["gate"] = rr
put(CF, f"A{rr}", "收支關卡 A／B／C（FY2026–FY2030 FCFF − 稅後利息 − 股利 合計，百萬人民幣）", BOLD)
for s, c in zip("ABC", "BCD"):
    put(CF, f"{c}{rr}", f"={c}{CFR['fcff']}-{c}{CFR['int']}-{c}{CFR['div']}", None, None, "#,##0.0")
CF.column_dimensions["A"].width = 70

# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
put(V, "A1", "Val — 目標價（股價基準日＋12 個月；港元）＝DCF（情境加權）x 權重 ＋ Comparable（同業中位 P/S x 相對倍數 x TTM 營收，情境加權）x 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），評價日 2026-06-30，推到目標時點；人民幣估值以 In 頁港元兌人民幣轉為港元。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），除以流通股數（基本）；乘出來就是歸屬股東的市值，不扣非控制性權益。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
r = 4
put(V, f"A{r}", "0.3 結論", BOLD); r += 1
for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k in ("tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "tier", "val_rating", "gate_val", "gate_chk", "rec"):
    VR[k] = r; r += 1
r += 1
put(V, f"A{r}", "0.2 折現率", BOLD); r += 1
for k, lab in (("rf", "無風險利率（中國 10 年期公債；現金流為人民幣）"), ("rf_flag", "無風險利率基準日 vs 現價基準日（相差超過 2 個交易日標逾期）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ke", "股權成本 ke"), ("kd", "稅前負債成本（無風險利率＋利差）"),
               ("kdat", "稅後負債成本"), ("emkt", "股權市值（百萬人民幣，現價 ÷ 港元兌人民幣 x 完全稀釋股數）"), ("dmkt", "有息負債加租賃負債（百萬人民幣；租賃依旗標）"), ("we", "股權權重"), ("wacc", "WACC"),
               ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("cbev", "判斷用：可換股債券當債務時的企業價值"), ("cbps", "判斷用：可換股債券當債務時的每股價值（港元，評價日）"), ("cbflag", "可換股債券是否換股（1＝換股：不扣債、加換股數、從債務權重移到股權權重）"), ("waccs", "本情境 WACC（換股情境的可換股債券算股權）"), ("pvx", "明確期 FCFF 現值（含 stub；本情境 WACC）"), ("nop33", "FY2033 NOPAT＝MAX(0, FY2032 NOPAT x (1 + g))（持續虧損不外推到永續）"), ("tv", "永續價值＝NOPAT(FY2033) x (1 − g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋類現金（現金、定存、理財（公允價值與攤餘成本）與其他短期投資；2026-06-30）"), ("fvnc", "＋非營業投資（非流動金融資產＋其他綜合收益金融資產＋聯營及合營投資，帳面 x 估值係數）"), ("debt", "− 有息負債（借款＋可換股債券；該情境換股時只剩借款）"),
               ("lease", "− 租賃負債（旗標 lease_in＝1 時）"), ("nci", "− 非控制性權益"), ("shdcf", "每股除數（百萬股，稀釋；換股時加 327.37 百萬股）"), ("eqv", "股權價值"), ("shr", "每股價值（人民幣，評價日）"), ("shv", "每股價值（港元，評價日）"), ("shvf", "加權用每股價值（港元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（港元；類現金、非營業投資 − 有息負債 − 租賃 − 非控制性權益）"), ("dcf12", "DCF 情境價值推到 12 個月後（港元；加權用每股價值 x (1+ke) − 股利）"),
               ("tvchk", "終值自洽檢查（DCF 規格 v1.1 第 4 節：終端年 EBIT 為負或三情境 EV 排序與情境好壞不一致時標示）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 股數（G6，與 PS／PSG 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（歷史 PS 與 PSG 幾何平均）"),
               ("ttm_el", "目標日在 FY2027 內已過比例（TTM＝比例 x FY2027E ＋ (1 − 比例) x FY2026E）"), ("rel", "相對倍數（歷史 PS 與 PSG 幾何平均，Derived）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["sh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("ttm_t", "目標時點 TTM 營收（百萬人民幣）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（百萬人民幣；市值口徑，不扣非控制性權益）"), ("ps_ps", "主腿每股價值（港元，目標時點）＝Comparable 主腿")):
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
for k, lab in (("own_ps", "本公司現行 P/S（股權市值 ÷ 近四季營收）"), ("own_ratio", "本公司現行倍數 ÷ 同業中位數"), ("own_rerate", "隱含重估（Comparable 目標價 ÷ 現價 − 1）"),
               ("own_pe", "本公司現行本益比（現價 ÷ 情境 B FY2027E EPS）"),
               ("rm_geo", "歷史相對倍數基準 相對倍數（PS 與 PSG 兩讀數幾何平均；Derived，歷史相對倍數資料庫）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x 成長比）"),
               ("rm_g", "　成長比（本公司 ÷ 同業中位的 TTM 營收年增；半年報取不到）"), ("rm_cg", "　本公司 TTM 營收年增（半年報，資料庫未計）"), ("rm_pg", "　同業中位 TTM 營收年增"), ("rm_div", "　兩讀數差異（相對）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "DCF 與 Comparable 落差分解（情境 B，每股，港元；G2 第 8 條）", BOLD); r += 1
for k, lab in (("gp_gap", "落差＝Comparable − DCF（目標時點；加權用 DCF）"), ("gp_sbc", "其中股票薪酬（加回版 DCF − 標準 DCF；評價日每股；P/S 主腿為股權口徑、不扣股票薪酬）"),
               ("gp_lev", "其中槓桿（− DCF 含的非營運淨資產；P/S 主腿不加淨現金；每股）"),
               ("gp_rerate", "其中相對倍數重估（相對倍數由現行本公司÷同業中位回到 rel_mult 的主腿每股差）"),
               ("gp_mult", "其中倍數與口徑（現行 P/S 乘目標時點 TTM 營收 − 加回版 DCF 企業價值，每股）"),
               ("gp_time", "其中時點（DCF 由評價日推到目標時點並扣股利的差；P/S 主腿直接在目標時點）"), ("gp_chk", "檢查：分項合計 − 落差"),
               ("gp_dcfmult", "DCF 隱含 P/S（DCF 目標時點股權價值 ÷ TTM 營收）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（分母＝情境 B 模型，港元換算）"),
               ("gate_A", "收支合計 A（百萬人民幣，CF 頁）"), ("gate_B", "收支合計 B"), ("gate_C", "收支合計 C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（毛利層，AI 帶動收入 x (1 − 非算力成本率) − 算力成本）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "AI 帶動的影像與設計收入 FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E 毛利層：情境 A − 情境 C（百萬人民幣）"); r += 1
VR["ero_B"] = r; put(V, f"A{r}", "付費訂閱用戶合計 FY2032E：A／B／C（百萬）"); r += 1
VR["mc28"] = r; put(V, f"A{r}", "核心經營利潤率 FY2028E：A／B／C"); r += 1
VR["clc32"] = r; put(V, f"A{r}", "影像與設計產品收入 FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["sh32"] = r; put(V, f"A{r}", "AI 帶動收入占影像與設計收入 FY2032E：A／B／C"); r += 1

put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['rf_flag']}", f'=IF(ABS(NETWORKDAYS(MIN({I("rf_date")},{I("px_date")}),MAX({I("rf_date")},{I("px_date")}))-1)>2,"逾期（取值日 {RFDATE.isoformat()}）","未逾期")')
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"=B{VR['rf']}+{I('kd_sp')}", None, None, "0.00%")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}+{I('lease')}*{I('lease_in')}", None, None, "#,##0")
put(V, f"B{VR['kdat']}", f"=B{VR['kd']}*(1-{I('tax')})", None, None, "0.00%")
put(V, f"B{VR['emkt']}", f"={I('px')}/{I('fxh')}*{I('sh_val')}", None, None, "#,##0")
put(V, f"B{VR['we']}", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})", None, None, "0.0%")
put(V, f"B{VR['wacc']}", f"=B{VR['we']}*B{VR['ke']}+(1-B{VR['we']})*B{VR['kdat']}", None, None, "0.00%")
put(V, f"B{VR['ronic']}", f"=B{VR['wacc']}", None, None, "0.00%")
put(V, f"B{VR['g']}", f"={I('g_tv')}", None, None, "0.0%")
for j in FC:
    DC[f"{CL[j]}7"].value = DC[f"{CL[j]}7"].value.replace("WACCROW", str(VR["wacc"]))
    for s in "ABC":
        c_ = DC[f"{CL[j]}{DR[s]['int']}"]
        c_.value = c_.value.replace("KDROW", str(VR["kd"]))
SCOL = {"A": "B", "B": "C", "C": "D"}
Tyrs = f"(({I('tp_date')}-{I('val_date')})/365)"
# 同業比較每股用流通股數（基本）：同業與歷史 P/S 都是市值 ÷ 營收，市值用基本股數；美圖持續回購，股數淨減少，用最新流通股（DCF 仍用稀釋）
SHB = "(" + I('sh_out') + "+" + I('cb_sh') + "*IF(" + I('cb_conv') + "=1,1,0))"
put(V, f"B{VR['rel']}", f"={I('rel_adj')}", None, None, "0.00")
put(V, f"B{VR['ps_med']}", f"={I('ps_med_in')}", None, None, "0.00")
put(V, f"C{VR['ps_med']}", f"=MEDIAN(B{VR['peers'][list(PSP['peers'])[0]]}:B{VR['peer_end']})", None, None, "0.00")
put(V, f"D{VR['ps_med']}", f'=IF(ABS(C{VR["ps_med"]}-B{VR["ps_med"]})<0.005,"核對：與同業表中位一致","核對：不一致（高案覆寫或表內更動）")')
put(V, f"B{VR['ps_x']}", f"=B{VR['ps_med']}*B{VR['rel']}", None, None, "0.000")
put(V, f"B{VR['ttm_el']}", f"=({I('tp_date')}-DATE(2026,12,31))/365", None, None, "0.000")
for s in "ABC":
    c = SCOL[s]; D_ = DR[s]; R = PR[s]
    _w = f"{c}{VR['waccs']}"
    _tv0 = f"{c}{VR['nop33']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})*DCF!{c32}7*(1+$B${VR['wacc']})^(-0.5)"
    put(V, f"{c}{VR['cbev']}", f"=SUM(DCF!{c26}{D_['pv']}:{c32}{D_['pv']})+{_tv0}", None, None, "#,##0.0")
    # 換股情境的可換股債券是股權：資本權重同步移到股權，否則等於拿「有便宜債務」的折現率去折「沒有這筆債」的公司
    _e = f"({I('px')}/{I('fxh')}*({I('sh_out')}+{I('cb_sh')})*(1+{I('dil')}))"; _d = f"({I('bor')}+{I('lease')}*{I('lease_in')})"
    put(V, _w, f"=IF(AND({c}{VR['cbflag']}=1,{I('cb_conv')}<>3),({_e}*$B${VR['ke']}+{_d}*$B${VR['kdat']})/({_e}+{_d}),$B${VR['wacc']})", None, None, "0.00%")
    put(V, f"{c}{VR['pvx']}", f"=DCF!{c26}{D_['stub']}/(1+{_w})^DCF!{c26}6+" + "+".join(f"DCF!{CL[j]}{D_['fcff']}/(1+{_w})^DCF!{CL[j]}6" for j in FC if j != J26), None, None, "#,##0.0")
    put(V, f"{c}{VR['nop33']}", f"=MAX(0,DCF!{c32}{D_['nopat']}*(1+$B${VR['g']}))", None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-$B${VR['g']}/{_w})/({_w}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}/(1+{_w})^(DCF!{c32}6+0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f'=IF({c}{VR["ev"]}<=0,"N/M",{c}{VR["pvtv"]}/{c}{VR["ev"]})', None, None, "0.0%")
    put(V, f"{c}{VR['evf']}", f"=IF({I('ev_floor')}=1,MAX(0,{c}{VR['ev']}),{c}{VR['ev']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ncash']}", f"={I('cash_like')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['fvnc']}", f"={I('nonop_inv')}*{I('fv_hc')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-({I('bor')}+{I('cb')}*(1-{c}{VR['cbflag']}))", None, None, "#,##0.0")
    # 可換股債券逐情境判斷（規格第 5 節第 9 條）：未換股時每股價值高於換股價，持有人必然換股，債務消失、股數增加
    put(V, f"{c}{VR['cbps']}", f"=(IF({I('ev_floor')}=1,MAX(0,{c}{VR['cbev']}),{c}{VR['cbev']})+{c}{VR['ncash']}+{c}{VR['fvnc']}-{I('bor')}-{I('cb')}+{c}{VR['lease']}+{c}{VR['nci']})/({I('sh_out')}*(1+{I('dil')}))*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['cbflag']}", f"=IF({I('cb_conv')}>=2,IF({c}{VR['cbps']}>{I('cb_px')},1,0),{I('cb_conv')})", None, None, "0")
    put(V, f"{c}{VR['shdcf']}", f"=({I('sh_out')}+{I('cb_sh')}*{c}{VR['cbflag']})*(1+{I('dil')})", None, None, "#,##0.0")
    put(V, f"{c}{VR['lease']}", f"=-{I('lease')}*{I('lease_in')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['nci']}", f"=-{I('nci_v')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['lease']}+{c}{VR['nci']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shr']}", f"={c}{VR['eqv']}/{c}{VR['shdcf']}", None, None, "0.00")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['shr']}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['shvf']}", f"=({c}{VR['evf']}+{c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['lease']}+{c}{VR['nci']})/{c}{VR['shdcf']}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['nonop_ps']}", f"=({c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['lease']}+{c}{VR['nci']})/{c}{VR['shdcf']}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shvf']}*(1+$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
    put(V, f"{c}{VR['tvchk']}", f'=IF(OR(DCF!{c32}{D_["oi"]}<0,$B${VR["ev"]}<$C${VR["ev"]},$C${VR["ev"]}<$D${VR["ev"]}),"終值假設不自洽：該情境 DCF 不作估值依據","自洽")')
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{c27}{R['rev']}+(1-$B${VR['ttm_el']})*PL!{c26}{R['rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{SHB}*{I('fxh')}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{c32}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{c32}{R['ai_img']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ero_B']}", f"=PL!{c32}{R['subs']}", None, None, "0.00")
    put(V, f"{c}{VR['mc28']}", f"=PL!{c28}{R['em']}", None, None, "0.0%")
    put(V, f"{c}{VR['clc32']}", f"=PL!{c32}{R['img']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['sh32']}", f"=PL!{c32}{R['ai_sh']}", None, None, "0.0%")
put(V, f"B{VR['own_ps']}", f"={I('px')}/{I('fxh')}*{SHB}/Q!H{QROW['rev']}", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"E{VR['own_ps']}", f"股數口徑：流通股數（基本），與同業檔 own_ps {PSP['own_ps']:.3f} 相同")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['own_pe']}", f"=IF(PL!{c27}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['px']}/(PL!{c27}{PR['B']['eps']}*{I('fxh')}))", None, None, "0.0")
for k_, v_, f_ in (("rm_geo", RMG["geo_base"], "0.000"), ("rm_ps", RMG["ps_reading"], "0.000"), ("rm_psg", RMG["psg_reading"], "0.000"), ("rm_g", (RMG["growth_ratio"] or {}).get("value"), "0.000"),
                   ("rm_cg", (RMG["growth_ratio"] or {}).get("company_g"), "0.0%"), ("rm_pg", (RMG["growth_ratio"] or {}).get("peer_median_g"), "0.0%"), ("rm_div", RMG["divergence"], "0.0%")):
    put(V, f"B{VR[k_]}", v_ if v_ is not None else "不適用（半年報：只用 PS 讀數）", BLUE if v_ is not None else None, None, f_)
put(V, f"B{VR['wsum']}", f"={I('tpw_A')}+{I('tpw_B')}+{I('tpw_C')}", None, None, "0%")
put(V, f"B{VR['per']}", f"=IF(PL!{c27}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['tp']}/(PL!{c27}{PR['B']['eps']}*{I('fxh')}))", None, None, "0.0")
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
notes = {"tpdcf": "三情境 DCF 推到目標時點（扣期間股利），依權重 25／50／25 加權；人民幣估值以港元兌人民幣換算", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 流通股數（基本）；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"{PXD} 收盤（Yahoo Finance 日線，單一來源）", "cons": "StockAnalysis 13 位分析師，資料日 2026-10-02；只作對照",
         "up": "", "upc": "", "tier": "五級固定規則", "val_rating": "僅依上檔空間級距", "gate_val": "同 CF 頁收支關卡 B（FY2026–FY2030 FCFF − 稅後利息 − 股利）", "gate_chk": "合計小於 0＝不通過；先看收支再看估值（原則第 63 條）", "rec": "收支關卡不通過且估值評等為買進或強力買進時為收支不足（原則第 63 條）；其餘＝估值評等"}
labs = {"tpdcf": "DCF 目標價（情境加權）", "tpcomp": "Comparable 目標價（P/S 主腿，情境加權）", "tp": "目標價（DCF 與 Comparable 加權）", "px": f"現價（{PXD} 收盤）", "cons": "市場共識目標價（2026-10 資料，對照）",
        "up": "上檔空間：加權目標價", "upc": "上檔空間：Comparable 目標價", "tier": "上檔空間級距", "val_rating": "估值評等（依加權目標價上檔空間）", "gate_val": "入不敷出判定用收支合計（百萬人民幣，FY2026–FY2030）", "gate_chk": "入不敷出判定", "rec": "投資建議"}
for k in labs:
    put(V, f"A{VR[k]}", labs[k]); put(V, f"E{VR[k]}", notes[k])
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 70; V.column_dimensions["D"].width = 40


# =====================================================================================
# RevDCF
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2028–FY2032 統一核心經營利潤率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2028–FY2032 利潤率為線性（以 EBIT x (1 − 稅率) 計），故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。另以同一方法反解「情境 B 營收要打幾折」：利潤率照情境 B，FY2028–FY2032 營收與 EBIT 同乘一個係數 k，回答「市場定價隱含的訂閱收入規模」。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（港元）"), ("eqt", "現價隱含股權價值（百萬人民幣）"), ("evr", "現價隱含企業價值 EV（扣類現金與非營業投資，加有息負債、非控制性權益；租賃依旗標）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 核心經營利潤率"), ("m0", "模型情境 B FY2028–FY2032 平均核心經營利潤率"),
               ("mcpre", "對照：1H26 核心經營利潤率（實績）"), ("mc25", "對照：FY2025 核心經營利潤率（實績）"),
               ("kev0", "EV(營收係數 k＝0)"), ("kev1", "EV(營收係數 k＝1，＝情境 B)"), ("k1", "現價隱含 FY2028–FY2032 營收為情境 B 的幾倍（利潤率照情境 B）"),
               ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬人民幣）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = CL[4:9]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.000")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-{I('cash_like')}-{I('nonop_inv')}*{I('fv_hc')}+{I('debt0')}+{I('lease')}*{I('lease_in')}+{I('nci_v')}", None, None, "#,##0")


def ev_expr(ebit, k="1"):
    parts = [f"SUM(DCF!{c26}{DB['pv']}:{c27}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({ebit(c)})*(1-{I('tax')})+({k})*(DCF!{c}{DB['da']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['wc']}))*DCF!{c}$7")
    parts.append(f"({ebit(c32)})*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{c32}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr(lambda c: f"0*PL!{c}{RBd['rev']}"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr(lambda c: f"1*PL!{c}{RBd['rev']}"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RBd['em']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['mcpre']}", f"=Q!F{QROW['em']}", None, None, "0.0%")
put(RV, f"B{RVR['mc25']}", f"=Hist!D{HX['core_m']}", None, None, "0.0%")
put(RV, f"B{RVR['kev0']}", "=" + ev_expr(lambda c: f"0*PL!{c}{RBd['ebit']}", "0"), None, None, "#,##0")
put(RV, f"B{RVR['kev1']}", "=" + ev_expr(lambda c: f"1*PL!{c}{RBd['ebit']}", "1"), None, None, "#,##0")
put(RV, f"B{RVR['k1']}", f"=(B{RVR['evr']}-B{RVR['kev0']})/(B{RVR['kev1']}-B{RVR['kev0']})", None, None, "0.00")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['ps_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"={I('px')}/{I('fxh')}*{SHB}/Val!C{VR['ttm_t']}", None, None, "0.00")
put(RV, f"B{RVR['smod']}", f"=Val!B{VR['ps_x']}", None, None, "0.00")
put(RV, f"B{RVR['rv0']}", f"=PL!{c28}{RBd['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 核心經營利潤率約 "&TEXT(B{RVR["m1"]},"0.0%")&"（模型情境 B "&TEXT(B{RVR["m0"]},"0.0%")&"、1H26 實績 "&TEXT(B{RVR["mcpre"]},"0.0%")&"）；或利潤率照情境 B 時，FY2028–FY2032 營收約為情境 B 的 "&TEXT(B{RVR["k1"]},"0.00")&" 倍；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 百萬人民幣，現價 P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC, "A2", "公司指引：沒有數值指引（1H26 公告只稱維持穩健財務表現）。共識：StockAnalysis 預測頁資料日 2026-10-02（S&P Global 彙整，13 位分析師）。本頁只作對照。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "共識／賣方", "差距（模型 ÷ 共識 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, mod, cons, note, fm in (("rev26", "合併營收", f"=PL!{c26}{RBd['rev']}", sg("cons_rev26")[1], "共識：StockAnalysis（2026-10-02 資料）", "#,##0.0"),
                                    ("oi26", "核心經營利潤", f"=PL!{c26}{RBd['ebit']}", None, "共識：未找到", "#,##0.0"),
                                    ("eps26", "EPS（人民幣）", f"=PL!{c26}{RBd['eps']}", None, "共識為經調整 EPS 0.29（口徑不同，不比）", "0.000"),
                                    ("rev27", "合併營收", f"=PL!{c27}{RBd['rev']}", sg("cons_rev27")[1], "共識：StockAnalysis 摘要卡", "#,##0.0"),
                                    ("img27", "影像與設計產品收入", f"=PL!{c27}{RBd['img']}", None, "共識：未找到", "#,##0.0"),
                                    ("oi27", "核心經營利潤", f"=PL!{c27}{RBd['ebit']}", None, "共識：未找到", "#,##0.0"),
                                    ("eps27", "EPS（人民幣）", f"=PL!{c27}{RBd['eps']}", None, "共識為經調整 EPS 0.37（口徑不同，不比）", "0.000"),
                                    ("subs27", "付費訂閱用戶（期末，百萬）", f"=PL!{c27}{RBd['subs']}", None, "共識：未找到", "0.00")):
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2026E" if k.endswith("26") else "FY2027E")
    put(RC, f"C{r}", mod, None, None, fm)
    if cons is None:
        put(RC, f"D{r}", "未找到"); put(RC, f"E{r}", "—")
    else:
        put(RC, f"D{r}", cons, BLUE, None, fm); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    put(RC, f"F{r}", note)
    r += 1
r += 1
RCR["gd"] = r
put(RC, f"A{r}", "公司指引：無數值指引（Interested-party，只作對照）", BOLD)
r += 2
RCR["q4"] = r
put(RC, f"A{r}", "2H26E 年增（模型）vs 1H26 年增（實績）：影像與設計、廣告、合併；核心經營利潤率", BOLD); r += 1
for k_, lab in (("img", "影像與設計產品"), ("ad", "廣告"), ("rev", "合併營收"), ("em", "核心經營利潤率（模型 2H26E vs 1H26 實績）")):
    put(RC, f"A{r}", lab)
    if k_ == "em":
        put(RC, f"C{r}", f"=Q!I{QROW['ebit_x']}/Q!I{QROW['rev']}", None, None, "0.0%"); put(RC, f"D{r}", f"=Q!F{QROW[k_]}", None, None, "0.0%"); put(RC, f"F{r}", "C＝模型 2H26E；D＝1H26 實績（Q 頁）")
    else:
        put(RC, f"C{r}", f"=Q!I{QROW[k_]}/Q!E{QROW[k_]}-1", None, None, "0.0%"); put(RC, f"D{r}", f"=Q!F{QROW[k_]}/Q!D{QROW[k_]}-1", None, None, "0.0%"); put(RC, f"F{r}", "C＝模型 2H26E 年增；D＝1H26 實績年增（Q 頁）")
    r += 1
r += 1
RCR["h1"] = r
put(RC, f"A{r}", "1H26 實績占模型 FY2026E", BOLD); r += 1
RCR["h1v"] = r
put(RC, f"A{r}", "1H26 營收實績（百萬人民幣）"); put(RC, f"C{r}", f"=Q!F{QROW['rev']}", None, None, "#,##0.0"); put(RC, f"F{r}", "Q 頁（Verified）")
r += 1
put(RC, f"A{r}", "1H26 占模型 FY2026E 營收比例"); put(RC, f"C{r}", f"=C{RCR['h1v']}/C{RCR['rev26']}", None, None, "0.0%"); put(RC, f"F{r}", "FY2025 上半年占 47.0%；占比明顯低於此代表 2H26E 偏高")
r += 2
RCR["tpc"] = r
put(RC, f"A{r}", "目標價對照（Interested-party，賣方預估）", BOLD); r += 1
put(RC, f"A{r}", "共識平均目標價（2026-10-02 資料，港元）"); put(RC, f"D{r}", sg("cons_tp")[1], BLUE, None, "0.00"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", "StockAnalysis 預測頁（網址見 facts_meitu.csv）；中位 7.01、低 4.50、高 13.34")
r += 2
RCR["rv"] = r
put(RC, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC, f"C{r}", SOL["label"] if SOL else "待 sens_meitu.py 反解"); put(RC, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
r += 1
RCR["solve_val"] = r
_nosol = bool(SOL) and not SOL.get("converged", True)
put(RC, f"A{r}", "反解值（整本重算，割線法）"); put(RC, f"C{r}", "無解" if _nosol else (SOL["x"] if SOL else None), None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"D{r}", SOL["base"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"E{r}", "=IF(D{0}=\"\",\"\",IF(D{0}=0,C{0},C{0}/D{0}-1))".format(r), None, None, "0.0%"); put(RC, f"F{r}", ("無解：單一營運輸入推不到現價；割線法最後一步的值只作紀錄：" + f"{SOL['x']:.4f}") if _nosol else "C＝反解值、D＝基準、E＝相對基準（基準為 0 時顯示反解值本身）")
r += 1
RCR["solve_chk"] = r
put(RC, f"A{r}", "反解後加權目標價（核對：應等於現價；無解時為最後一步）"); put(RC, f"C{r}", SOL["tp"] if SOL else None, None, None, "0.000"); put(RC, f"D{r}", f"=Val!B{VR['px']}", None, None, "0.000"); put(RC, f"F{r}", "本列為重算靜態值，In 頁改動後須重跑敏感度與反解腳本")
r += 2
RCR["sbc"] = r
put(RC, f"A{r}", "DCF（股票薪酬加回）讀數（G4 第 2 條；只作對照，不進加權目標價；股票薪酬占營收取近十二個月 Derived）", BOLD); r += 1
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C", "說明"]):
    put(RC, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SB = {}
Tyrs = f"(({I('tp_date')}-{I('val_date')})/365)"
for k, lab in (("pv", "股票薪酬加回的明確期現值"), ("tv", "股票薪酬加回的永續價值現值"), ("eqv", "股權價值（加回後；EV 下限依 ev_floor）"), ("shv", "每股價值（港元，評價日）"), ("d12", "推到目標時點（港元）")):
    SB[k] = r; put(RC, f"A{r}", lab); r += 1
for s_, c_ in zip("ABC", "BCD"):
    Rr, Dd = PR[s_], DR[s_]
    put(RC, f"{c_}{SB['pv']}", "=" + "+".join(f"{I('sbc_pct')}*PL!{CL[j]}{Rr['rev']}*DCF!{CL[j]}$5/(1+Val!{c_}${VR['waccs']})^DCF!{CL[j]}$6" for j in FC), None, None, "#,##0.0")
    put(RC, f"{c_}{SB['tv']}", f"={I('sbc_pct')}*PL!{c32}{Rr['rev']}*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!{c_}${VR['waccs']})/(Val!{c_}${VR['waccs']}-Val!$B${VR['g']})/(1+Val!{c_}${VR['waccs']})^(DCF!{c32}$6+0.5)", None, None, "#,##0.0")
    put(RC, f"{c_}{SB['eqv']}", f"=Val!{c_}{VR['eqv']}-Val!{c_}{VR['ev']}+IF({I('ev_floor')}=1,MAX(0,Val!{c_}{VR['ev']}+{c_}{SB['pv']}+{c_}{SB['tv']}),Val!{c_}{VR['ev']}+{c_}{SB['pv']}+{c_}{SB['tv']})", None, None, "#,##0.0")
    put(RC, f"{c_}{SB['shv']}", f"={c_}{SB['eqv']}/Val!{c_}{VR['shdcf']}*{I('fxh')}", None, None, "0.00")
    put(RC, f"{c_}{SB['d12']}", f"={c_}{SB['shv']}*(1+Val!$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
put(RC, f"E{SB['pv']}", "股票薪酬加回＝占營收比 x 營收，加到 FCFF（FY2026 取 2H 約半年）；永續價值同比例")
RCR["sbc_tp"] = r
put(RC, f"A{r}", "DCF 目標價（股票薪酬加回，情境加權）"); put(RC, f"B{r}", f"={I('tpw_A')}*B{SB['d12']}+{I('tpw_B')}*C{SB['d12']}+{I('tpw_C')}*D{SB['d12']}", None, None, "0.00"); put(RC, f"E{r}", "對照：標準 DCF 目標價見 Val 頁；不進加權目標價"); r += 1
RCR["sbc_tp2"] = r
put(RC, f"A{r}", "加權目標價（以加回後 DCF 代入，診斷對照）"); put(RC, f"B{r}", f"={I('w_dcf')}*B{RCR['sbc_tp']}+(1-{I('w_dcf')})*Val!B{VR['tpcomp']}", None, None, "0.00"); put(RC, f"E{r}", "只作對照"); r += 2
_ttm = f"C{VR['ttm_t']}"
_fx = I('fxh'); _sh = SHB
put(V, f"B{VR['gp_gap']}", f"=C{VR['ps_ps']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_sbc']}", f"=Recon!C{SB['shv']}-C{VR['shvf']}", None, None, "0.00")
put(V, f"B{VR['gp_lev']}", f"=-C{VR['nonop_ps']}", None, None, "0.00")
put(V, f"B{VR['gp_rerate']}", f"=B{VR['ps_med']}*(B{VR['rel']}-B{VR['own_ratio']})*{_ttm}/{_sh}*{_fx}", None, None, "0.00")
put(V, f"B{VR['gp_mult']}", f"=B{VR['own_ratio']}*B{VR['ps_med']}*{_ttm}/{_sh}*{_fx}-(Recon!C{SB['shv']}-C{VR['nonop_ps']})", None, None, "0.00")
put(V, f"B{VR['gp_time']}", f"=C{VR['shvf']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_chk']}", f"=B{VR['gp_sbc']}+B{VR['gp_lev']}+B{VR['gp_rerate']}+B{VR['gp_mult']}+B{VR['gp_time']}-B{VR['gp_gap']}", None, None, "0.000")
put(V, f"B{VR['gp_dcfmult']}", f"=(C{VR['dcf12']}/{_fx})*({I('sh_out')}+{I('cb_sh')}*C{VR['cbflag']})/{_ttm}", None, None, "0.00")
for _k in ("gp_sbc", "gp_lev", "gp_rerate", "gp_mult", "gp_time"):
    put(V, f"E{VR[_k]}", {"gp_sbc": "＝Recon 頁加回版每股價值（情境 B，評價日）− 標準 DCF 加權用每股價值（G12 第 3 條）", "gp_lev": "＝−情境 B 非營運資產每股（DCF 含、P/S 主腿不加）",
                          "gp_rerate": "＝同業中位 P/S x (rel_mult − 現行本公司÷同業中位) x 目標時點 TTM 營收 ÷ 股數；rel_mult＝In 頁相對倍數", "gp_mult": "＝現行 P/S（本公司÷同業中位 x 同業中位）x 目標時點 TTM 營收 ÷ 股數 − 加回版 DCF 企業價值每股（含下限）",
                          "gp_time": "＝加權用每股價值（評價日）− DCF 推到目標時點並扣股利"}[_k])
put(RC, f"A{r}", "未找到：2026-11 月底流通股數、對恒生指數迴歸的美圖 β、影像與設計收入的訂閱與非訂閱拆分、兩類應用各自收入、海外收入、1H26 折舊攤銷、季度數據（公司不出季報）、財報後共識更新、3Q26 完整損益、免費大模型工具對付費轉換的量化證據（見研究包第 9 節）。")
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。組合案另列：情境 B 訂閱與算力路徑改用情境 A 或 C、三情境同受免費工具商品化（付費率 6%、ARPPU −2%）、無風險利率改用香港 10 年期、同業去掉 Adobe、β 改用港股同業中位、相對倍數＝1 或本公司現行相對值、終值替代法（g＝0）。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，百萬人民幣）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_DEF = []
for row_ in IN_ROWS:
    if row_[0] == "#": continue
    k, lab, unit, lo, base, hi = row_[:6]
    if k in NAMES_SCN or k in SENS_SKIP or k in SENS_NOMODEL: continue
    for side, v in (("低", lo), ("高", hi)):
        if v is None or (not isinstance(base, str) and base == v): continue
        if isinstance(v, str): continue
        SENS_DEF.append((k, side, {k: v}, lab, f"基準 → {v}"))
_own_rel = PSP["own_ps"] / PSP["peer_median_ps"]
SENS_DEF.append(("rel_adj,one", "高", {"rel_adj": 1.0}, "相對倍數＝1.00（與同業中位同倍數）", "rel_adj＝1.00"))
SENS_DEF.append(("rel_adj,own", "高", {"rel_adj": round(_own_rel, 4)}, "相對倍數＝本公司現行相對值（市場不重估）", f"rel_adj＝{_own_rel:.3f}"))
_IB = {x[0]: x[4] for x in IN_ROWS if x[0] != "#"}   # In 頁基準值（情境 A／C 路徑由 In 頁讀，不另寫數值）
_DRV = [("gl", "生活場景應用 MAU 年增"), ("penl32", "生活場景應用付費率 FY2032E"), ("arl", "生活場景應用 ARPPU 年增"), ("gp27", "生產力應用 MAU 年增 FY2027"),
        ("gp32", "生產力應用 MAU 年增 FY2032"), ("penp32", "生產力應用付費率 FY2032E"), ("cc32", "算力成本率 FY2032E")]
for p_, lab_ in _DRV:   # 單一驅動：情境 B 的該驅動改用情境 C（低）或情境 A（高）的值
    for side, s_ in (("低", "C"), ("高", "A")):
        v = _IB[f"{p_}_{s_}"]
        SENS_DEF.append((f"{p_}_B,{s_}", side, {f"{p_}_B": v}, f"情境 B 的{lab_}改用情境 {s_} 值", f"{p_}_B＝{v}"))
_C = {f"{p_}_B": _IB[f"{p_}_C"] for p_, _ in _DRV}
_A = {f"{p_}_B": _IB[f"{p_}_A"] for p_, _ in _DRV}
SENS_DEF.append((",".join(_C), "低", _C, "情境 B 訂閱與算力路徑改用情境 C（免費工具商品化、海外留存差）", "；".join(f"{k}＝{v}" for k, v in _C.items())))
SENS_DEF.append((",".join(_A), "高", _A, "情境 B 訂閱與算力路徑改用情境 A（AI 功能持續帶動付費）", "；".join(f"{k}＝{v}" for k, v in _A.items())))
_CO = {**_C, "opx32": 0.46}
SENS_DEF.append((",".join(_CO), "低", _CO, "營業費用率停在 46%，且情境 B 訂閱與算力路徑改用情境 C（兩項同時發生）", "opx32＝0.46；情境 B 訂閱與算力＝情境 C 值"))
_K = {f"{p}_{s}": _IB[f"{p}_C"] for s in "AB" for p in ("penl32", "arl")}
SENS_DEF.append((",".join(_K), "低", _K, f"三情境同受免費大模型工具商品化：生活場景付費率 FY2032E 與 ARPPU 年增皆取情境 C 值（{_IB['penl32_C']:.1%}、{_IB['arl_C']:+.0%}）", "penl32、arl：A／B 改用情境 C 值"))
_CC = {f"cc32_{s}": _IB["cc32_C"] for s in "AB"}
SENS_DEF.append((",".join(_CC), "低", _CC, f"三情境算力成本率 FY2032E 皆取情境 C 值 {_IB['cc32_C']:.0%}（AI 生成用量增加、單位成本不降）", "cc32：A／B 改用情境 C 值"))
SENS_DEF.append(("rf,hk", "高", {"rf": FN.SINGLE["rf_hk"][1]}, f"無風險利率改用香港 10 年期 {FN.SINGLE['rf_hk'][1]:.2%}（v0.1 口徑；與人民幣現金流幣別不同；利差不變）", f"rf＝{FN.SINGLE['rf_hk'][1]:.4f}"))
_pxa = sorted(v["ps"] for k, v in PSP["peers"].items() if k != "ADBE"); _pmed = (_pxa[(len(_pxa) - 1) // 2] + _pxa[len(_pxa) // 2]) / 2
SENS_DEF.append(("ps_med_in,exadbe", "低", {"ps_med_in": _pmed}, "同業去掉 Adobe，只剩快手與騰訊（相對倍數不變，歷史係數沒有重算）", f"ps_med_in＝{_pmed:.3f}"))
SENS_DEF.append(("rf,ps_med_in", "低", {"rf": FN.SINGLE["rf_hk"][1], "ps_med_in": _pmed}, "無風險利率用香港公債，且同業去掉 Adobe（兩項同時）", f"rf＝{FN.SINGLE['rf_hk'][1]:.4f}；ps_med_in＝{_pmed:.3f}"))
_bp = round(((0.67 * FN.SINGLE["beta_ks"][1] + 0.33) + (0.67 * FN.SINGLE["beta_tc"][1] + 0.33)) / 2, 4)   # Blume 調整（0.67、0.33 為公式常數）
SENS_DEF.append(("beta,peer", "低", {"beta": _bp}, f"β＝港股同業快手、騰訊 Blume β 的中位 {_bp:.3f}（對照）", f"beta＝{_bp:.4f}"))
SENS_DEF.append(("cb_conv,zero", "低", {"cb_conv": 0}, "可換股債券三情境都當債務（v0.2 前次口徑）", "cb_conv＝0"))
SENS_DEF.append(("cb_conv,one", "高", {"cb_conv": 1}, "可換股債券三情境都視為換股（同業比較也加計換股數）", "cb_conv＝1"))
SENS_DEF.append(("cb_conv,off", "高", {"cb_conv": 3}, "可換股債券逐情境換股，但折現率仍把它算成便宜債務", "cb_conv＝3"))
SENS_DEF.append(("cb,face", "低", {"cb": _IB["cb_face"]}, f"有息負債：可換股債券以面額 2.5 億美元計（{_IB['cb_face']:,.1f} 百萬人民幣，帳面 {_IB['cb']:,.1f}）", f"cb＝{_IB['cb_face']:.3f}"))
SENS_DEF.append(("g_tv,alt", "低", {"g_tv": 0.0}, "終值替代法：g＝0（永續價值＝NOPAT ÷ WACC，等同不成長的 FCFF 型）", "g_tv＝0"))
r = 4
SE_ROWS = []
sj = (SENS or {}).get("cases", {})
for k, side, ov, lab, st in SENS_DEF:
    put(SE, f"A{r}", f"{lab}：{side}")
    put(SE, f"B{r}", st)
    put(SE, f"C{r}", side)
    cs = sj.get(f"{k}|{side}")
    if cs:
        put(SE, f"D{r}", cs["tp"], None, None, "0.000"); put(SE, f"H{r}", cs["gate"], None, None, "#,##0.0"); put(SE, f"I{r}", cs["dcf"], None, None, "0.000"); put(SE, f"J{r}", cs["rec"])
    put(SE, f"E{r}", f'=IF(D{r}="","",D{r}/$D$BASEROW-1)', None, None, "0.0%")
    put(SE, f"F{r}", k)
    put(SE, f"G{r}", "重算值（sens_meitu.py）" if cs else "未重算")
    SE_ROWS.append(r)
    r += 1
SE_END = r - 1
r += 1
SE_BASE = r
put(SE, f"A{r}", "基準加權目標價（港元）"); put(SE, f"D{r}", f"=Val!B{VR['tp']}", None, None, "0.000")
for rr_ in SE_ROWS:
    SE[f"E{rr_}"].value = SE[f"E{rr_}"].value.replace("BASEROW", str(SE_BASE))
r += 1
SE_STALE = r
put(SE, f"A{r}", "Sens 重跑時的基準加權目標價（港元）"); put(SE, f"D{r}", (SENS or {}).get("base_tp"), None, None, "0.000")
r += 1
num_inputs = [(row_[0], row_) for row_ in IN_ROWS if row_[0] != "#"]
SE_FP = r
put(SE, f"A{r}", "In 頁輸入指紋（現值：基準欄 E 數值型輸入的加權和）")
terms = [f"{(i_ % 7) + 1}*In!E{INR[k]}" for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR]
put(SE, f"D{r}", "=" + "+".join(terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）"); put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_meitu.py）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
fp_val = sum(((i_ % 7) + 1) * row_[4] for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR)
BUILD_ID = "meitu-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
put(SE, f"A{r}", "build_id（README、Sens、HTML 三處相同）"); put(SE, f"D{r}", BUILD_ID)
r += 2
SE_TORN = r
put(SE, f"A{r}", "龍捲風圖說明：|相對基準| ≥ 10% 的案例列在前，未達者摺疊；全部案例見上表。情境專屬鍵（gl_／penl32_／gp27_／gp32_／penp32_／arl_／cc32_／tpw_）不另列單一參數案：三情境並排已涵蓋，另以組合案與 adj_pen 平移案表達。", None)
SE.column_dimensions["A"].width = 70

# =====================================================================================
# README
# =====================================================================================
RD = S["README"]
Vv = lambda k, col="B": f"Val!{col}{VR[k]}"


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
PB = PR["B"]
HL = lambda k: f"Hist!{{c}}{OR_[k]}"
put(RD, "A1", FX("美圖公司（1357）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), "（本版未預設投資觀點；不讀 Tokenomics：影像與影片生成算力不在其範圍，改用公司揭露的算力成本）"))
put(RD, "A2", f"v0.2（{BUILDDATE.isoformat()}）：滾入 2026-10-26 投資者日的 3Q26 資料（影像與設計年增 28.2%、付費用戶 19.83 百萬），年底付費率與下半年成長照第三季調整；同業比較改用流通股數、不再扣非控制性權益；無風險利率由香港公債改為中國公債，跟現金流幣別一致。命題與結構：軟體地圖「AI 原生應用與代理」次產業，AI 方向「受益」——亞太少數已獲利、靠 AI 功能推動付費訂閱成長的應用。營收按公司揭露的收入類型：影像與設計產品（訂閱為主；1H26 VIP 訂閱占總收入 " + f"{FN.SINGLE['vip_share'][1]:.1%}" + "，媒體轉述公司資料，Interested-party）、廣告、其他（segments.json）。"
    "影像與設計收入＝付費用戶（MAU x 付費率；生活場景應用與生產力應用分列）x 年 ARPPU；AI 帶動收入（生產力應用全數＋生活場景付費率高於反事實的部分）與算力成本明列。DCF（標準 FCFF，v1.1.4）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%。"
    f"市場輸入：現價與匯率 {PXD} 收盤（Yahoo Finance）、中國 10 年期公債 " + f"{sg('rf_cn')[1]:.2%}（{RFDATE.isoformat()}，Interested-party）、同業 P/S {PXD} 現價口徑（{len(PSP['peers'])} 家）。貨幣：模型以人民幣計算，目標價以港元兌人民幣換算。不適用：算力與 Wattonomics、Tokenomics、三層協調。")
put(RD, "A3", FX("命題：美圖把 AI 修圖、AI 生成與海外 AI 生產力應用做成付費功能，付費訂閱用戶由 FY2024 末 ", T0(f"Hist!C{OR_['subs']}", "0.00"), " 百萬增到 1H26 ", T0(f"Hist!F{OR_['subs']}", "0.00"),
                 " 百萬，生活場景付費率由 ", T0(f"Hist!C{OR_['pen_l']}", "0.0%"), " 升到 ", T0(f"Hist!F{OR_['pen_l']}", "0.0%"), "，影像與設計收入 1H26 年增 ", T0(f"Q!F{QROW['img']}/Q!D{QROW['img']}-1", "0.0%"), "、3Q26 ", T0(I("q3_g"), "0.0%"),
                 "，核心經營利潤率 1H26 ", T0(f"Q!F{QROW['em']}", "0.0%"), "。代價是算力：毛利率由 1H25 ", T0(f"Q!D{QROW['gm']}", "0.0%"), " 降到 1H26 ", T0(f"Q!F{QROW['gm']}", "0.0%"),
                 "。市場現在以 P/S ", T0(Vv("own_ps"), "0.00"), " 倍定價（同業中位 ", T0(Vv("ps_med"), "0.00"), "）；以 WACC 反解，現價只隱含 FY2028–FY2032 核心經營利潤率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，低於 1H26 實績——等於假設訂閱成長停下、利潤率回落 [推論]。模型把付費率、海外生產力應用成長與 ARPPU 寫成三情境，並把免費大模型工具（豆包、通義、即夢）的商品化壓力放進情境 C。"))
put(RD, "A4", FX("核心問題：付費用戶與 ARPPU 能否持續成長、海外 AI 應用能否留住用戶，免費大模型工具會不會壓縮付費意願？FY2032E 付費用戶 A／B／C＝", T0(Vv("ero_B"), "0.0"), "／", T0(Vv("ero_B", "C"), "0.0"), "／", T0(Vv("ero_B", "D"), "0.0"),
                 " 百萬；AI 帶動收入占影像與設計收入 ", T0(Vv("sh32"), "0%"), "／", T0(Vv("sh32", "C"), "0%"), "／", T0(Vv("sh32", "D"), "0%"), "；AI 淨效果（毛利層）", T0(Vv("ai_B"), "#,##0"), "／", T0(Vv("ai_B", "C"), "#,##0"), "／", T0(Vv("ai_B", "D"), "#,##0"),
                 " 百萬人民幣。現價隱含 FY2028–FY2032 核心經營利潤率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "（模型情境 B ", T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "），或利潤率照情境 B 時營收只需情境 B 的 ", T0(f"RevDCF!B{RVR['k1']}", "0.00"), " 倍。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.000"), " 港元（",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤，單一來源）；收支合計 ", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（港元）。WACC ", T0(Vv("wacc"), "0.00%"), "（可換股債券當債務時；換股的情境為 ", T0(f"Val!C{VR['waccs']}", "0.00%"), "；β ", T0(Vv("beta"), "0.00"), "、中國 10 年期公債 ", T0(Vv("rf"), "0.00%"), "）。"))
put(RD, "A7", FX("觀察二：訂閱的可觀察量——1H26 付費用戶年增 19.7%、生活場景付費率 ", T0(f"Hist!F{OR_['pen_l']}", "0.0%"), "；生產力應用 MAU 由 FY2025 ", T0(f"Hist!E{OR_['mau_p']}", "0"), " 百萬增到 ", T0(f"Hist!F{OR_['mau_p']}", "0"),
                 " 百萬，但付費率由 ", T0(f"Hist!E{OR_['pen_p']}", "0.0%"), " 降到 ", T0(f"Hist!F{OR_['pen_p']}", "0.0%"), "（新用戶尚未轉付費，海外留存待驗證）；生活場景年 ARPPU 約 ", T0(f"Hist!D{HARP}", "0"), "（FY2025）、", T0(f"Hist!D{HARP2}", "0"), "（1H26 年化）人民幣，兩年持平。"))
put(RD, "A8", FX("觀察三：AI 的成本面——算力、頻寬、儲存與 API 成本 FY2025 414.9 百萬人民幣（占影像與設計收入 ", T0(f"Hist!D{HX['cc']}", "0.0%"), "），模型 FY2026E ", T0(f"PL!{c26}{PB['cc']}", "0.0%"),
                 "；情境 A／C 的 FY2032E 算力成本率 ", T0(f"In!E{INR['cc32_A']}", "0%"), "／", T0(f"In!E{INR['cc32_C']}", "0%"), "；FY2028E 核心經營利潤率 A／B／C＝", T0(Vv("mc28"), "0.0%"), "／", T0(Vv("mc28", "C"), "0.0%"), "／", T0(Vv("mc28", "D"), "0.0%"), "。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 港元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "（G12 第 3 條，合計核對 ", T0(Vv("gp_chk"), "0.000"), "）。"))
put(RD, "A10", FX("觀察五：FY2026E 營收 ", T0(f"Recon!C{RCR['rev26']}", "#,##0"), " 百萬人民幣（共識 4,780，Interested-party，差 ", T0(f"Recon!E{RCR['rev26']}", "+0.0%;-0.0%"), "），1H26 實績占 ", T0(f"Recon!C{RCR['h1v'] + 1}", "0.0%"), "；FY2027E 營收 ", T0(f"Recon!C{RCR['rev27']}", "#,##0"),
                  "（共識 5,850，差 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "）。"))
put(RD, "A11", FX("橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.000"), "）。承重在生活場景付費率路徑與 ARPPU [Assumed]、海外生產力應用成長與留存 [Assumed]、算力成本率 [Assumed]；Comparable 腿另依相對倍數由現行回到歷史中位。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，港元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含非營運淨資產每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "，P/S 主腿不加淨現金）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"),
                  "）；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍。"))
put(RD, "A13", "情境分化依據：A／B／C 只在訂閱與 AI 驅動分化。生活場景應用：MAU 年增 +1%／0%／−3%、FY2032E 付費率 9.5%／8.5%／6.0%（1H26 6.5%）、ARPPU 年增 +3%／+1%／−2%；生產力應用（AI 原生、逾 8 成用戶在海外）：MAU 年增 FY2027 35%／25%／10% 收斂到 FY2032 12%／8%／0%、FY2032E 付費率 10%／8.5%／6%；算力成本占影像與設計收入 FY2032E 12%／15%／20%。"
    "依據：付費用戶 FY2024 12.61 → FY2025 16.91 → 1H26 18.44 百萬、生活場景付費率 4.6% → 5.9% → 6.5%、生產力 MAU 22 → 24 → 33 百萬（Verified）；公司稱付費用戶中逾 46% 使用 AI 功能、AI 生產力應用 ARR 約 6.2 億人民幣、算力點消耗 1H26 +113%（Interested-party）。情境 C 對應免費大模型工具（豆包、通義、即夢）壓縮付費意願：本模型沒有找到量化證據，C 的幅度是假設。廣告、其他收入、營業費用率三情境相同。權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格的偏離：(1) 營收按公司揭露的收入類型（影像與設計產品、廣告、其他）推導，公司未揭露 IFRS 8 多分部；(2) 半年報：Q 頁為半年欄，FY2026E＝1H26 實績＋2H26E（影像與設計用 3Q26 年增，其餘用 1H26 年增），評價日 2026-06-30；"
    "(3) 其他收益（投資公允價值變動）、FY2025 可換股債券非現金開支 511.8 與減值不入核心經營利潤（DCF 用），預測期基準 0；(4) 可換股債券（阿里巴巴，換股價 6.00 港元）逐情境判斷：該情境每股價值高於 6 港元就視為換股（加 327.37 百萬股、不扣債），否則當債務（帳面）；敏感度另列三情境都當債務、都換股、以面額計；(5) ARPPU 以全部影像與設計收入計（含少量非訂閱收入）；"
    "(6) 生活場景與生產力應用的 ARPPU 比用公司說法 1.5 倍（Interested-party）拆分；(7) 同業只有 3 家（快手、騰訊、Adobe；Canva 未上市不列），不足 8 家不做迴歸；(8) 歷史相對倍數只有 PS 讀數（半年報、PSG 無成長比）；(9) 股價與匯率為單一來源；(10) 無風險利率用中國 10 年期公債，為非官方收盤、單一來源；香港口徑列 Sens。")
put(RD, "A15", "不適用：算力與 Wattonomics、Tokenomics（影像與影片生成的每張／每秒算力成本不在 Tokenomics v22 的 token 名稱範圍；本模型改用公司揭露的算力、頻寬、儲存與 API 成本 FY2025 414.9 百萬人民幣作校準，標 Verified）；三層協調（非 Siliconomics 覆蓋）；G13（股票薪酬占營收約 3%，低於 15%）不適用。")
put(RD, "A16", "已知限制：公司不出季報，財務報表實績到 1H26（2026-06-30）；3Q26 只有投資者日披露的影像與設計年增與付費用戶，取自媒體轉述、未讀到原始簡報；兩類應用各自收入、海外收入金額、訂閱與非訂閱拆分未揭露；免費大模型工具對付費轉換的影響沒有量化證據；2026-11 起的回購股數未取得（見 research_meitu.md 第 9 節）。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家（Val 同業表逐家標示）。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "生活場景 MAU 年增、付費率路徑、ARPPU 年增", "生活場景付費用戶與收入", "付費率↑、ARPPU↑→影像與設計收入↑；首要承重"),
       ("In→PL", "生產力應用 MAU 年增與付費率、ARPPU 倍數", "生產力應用（AI 原生）收入", "海外 AI 應用成長與留存↑→收入↑"),
       ("In→PL", "反事實付費率", "AI 帶動收入（拆分，不改合計）", "實際付費率高於反事實的部分歸給 AI"),
       ("In→PL", "算力成本率路徑、非算力成本率", "銷售成本與毛利", "AI 生成用量↑、單位成本↓的淨結果"),
       ("In→PL", "廣告與其他收入成長、營業費用率路徑", "合併營收、核心經營利潤", "營業費用率↓→利潤率↑（營運槓桿）"),
       ("PL→DCF", "EBIT、折舊、資本開支、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（Yahoo Finance 日線，本批收盤檔，單一來源）；港元兌人民幣 {FN.FXH:.4f}（美元兌港元 {FN.PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {FN.PXUSDCNY['rate']:.4f}，{FN.PXUSDHKD['date']} 收盤）；中國 10 年期公債 {sg('rf_cn')[1]:.2%}（{RFDATE.isoformat()}，非官方收盤、單一來源）；同業 P/S（快手、騰訊、Adobe）{PXD} 現價口徑，資料日逾期 {PSP['n_stale']} 家；β 為 2026-10／11 頁面；共識為 2026-10-02 資料；最新財報 1H26（2026-08-26）。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 港元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF(MIN({Vv("ev","B")},{Vv("ev","C")},{Vv("ev","D")})<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'),
                  "）；FY2027 營收對共識 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "（10% 界線：", e(f'IF(ABS(Recon!E{RCR["rev27"]})>0.1,"觸發","未觸發")'), "）；終值自洽：", e(f'IF(COUNTIF(Val!B{VR["tvchk"]}:D{VR["tvchk"]},"自洽")=3,"三情境皆自洽",IF({Vv("tvchk","B")}="自洽","","情境 A 不自洽 ")&IF({Vv("tvchk","C")}="自洽","","情境 B 不自洽 ")&IF({Vv("tvchk","D")}="自洽","","情境 C 不自洽"))'),
                  "。折現率：WACC ", T0(Vv("wacc"), "0.00%"), "＝中國 10 年期公債 ", T0(Vv("rf"), "0.00%"), "、β ", T0(Vv("beta"), "0.00"), "（StockAnalysis 與 Yahoo Finance 同為 1.39 的 Blume 值）、ERP 5%、永續成長 ", T0(Vv("g"), "0.0%"),
                  "；永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0%"), "。Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "）；現行相對值 ", T0(Vv("own_ratio"), "0.00"),
                  " 見 Sens「市場不重估」案。恆等式（營收類型合計、訂閱恆等式、核心經營利潤、落差分解）皆為零，評等差異來自經濟判斷而非公式錯誤。"))
put(RD, "A31", "重判觸發點：(1) 2026 年度業績（約 2027-03 下旬）：付費用戶是否到 FY2026E 假設（生活場景付費率 7.25%、生產力應用 MAU 36 百萬）、毛利率是否續降；(2) 生產力應用付費率是否回升（1H26 7.1%）；(3) 豆包、通義、即夢等免費工具在修圖與設計場景的用戶數與美圖生活場景 MAU 的走勢；(4) ARPPU 是否開始下滑；(5) 股價與匯率第二來源核對後與本版差超過 2%。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("免費大模型工具商品化影像生成", "是（情境 C 付費率 6%、ARPPU −2%、MAU −3%；Sens 三情境同受商品化案）", "豆包、通義、即夢免費提供修圖與生成；沒有找到對美圖付費轉換的量化證據", "生活場景 MAU、付費率、ARPPU"),
         ("海外 AI 生產力應用留存", "是（生產力應用 MAU 年增與付費率）", "1H26 生產力 MAU 年增 43.5% 但付費率由 9.0% 降到 7.1%", "生產力應用付費率、ARR"),
         ("算力成本上升壓毛利", "是（算力成本率路徑）", "毛利率 1H25 75.3% → 1H26 71.5%；算力點消耗 +113%", "毛利率、算力與 API 成本"),
         ("廣告收入續降", "是（廣告年增 −3% 收斂到 0%）", "1H26 −4.4%", "廣告收入"),
         ("阿里巴巴可換股債券與合作", "是（逐情境：樂觀與基準情境視為換股，保守情境當債務）", "換股價 6.00 港元高於現價、低於樂觀與基準情境的現金流折現價值；到期 2028-12-31 須償還約 2.5 億美元", "股價相對換股價、合作進展"),
         ("監管（生成式 AI 內容備案、資料出境）", "否", "海外應用與國內生成式 AI 服務都受監管", "監管公告")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{OUTNAME}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，方法 v2）：相對倍數基準＝PS 讀數 ", T0(Vv("rm_geo"), "0.000"), "（本公司 ÷ 同業中位的歷史 P/S 相對值中位，", f"{RMG['ps_stats']['n']} 個半年點，最低 {RMG['ps_stats']['min']:.2f}、最高 {RMG['ps_stats']['max']:.2f}）",
                  "。美圖只出半年報：TTM 營收年增需前一年同期，raw 檔半年點無法對到同業季度序列的年增，成長比取不到，PSG 讀數不計（共用工具「只用 PS」規則，與 Publicis 相同）。本公司 raw 檔的 P/S 由本模型自算（市值 ÷ 以期末匯率換成港元的 TTM 營收），因資料商 P/S 欄對半年報公司只用半年營收；2023-12、2024-06 兩點與資料商值一致。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 港元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 港元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 港元；股票薪酬近十二個月占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived），主模型已計為費用，加回讀數只作對照，不進加權目標價。"))
put(RD, "A44", "G6 口徑一致：Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑）乘相對倍數乘目標日 TTM 營收，除以流通股數（基本），再以港元兌人民幣換算。敏感度：相對倍數低案、高案、＝1.00、＝本公司現行相對值，另加「同業 P/S＝資料庫最近一季中位」案（G7，即 ps_med_in 高案）。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者於 Val 同業表標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。同業 3 家：" + "、".join(f"{v['name'].split('（')[0]} {v['ps']:.2f}" for v in PSP["peers"].values()) + "，中位就是 " + sorted(PSP["peers"].values(), key=lambda v: v["ps"])[1]["name"].split("（")[0] + " 一家，同業比較等於用這一家的倍數；去掉 Adobe 的結果列在 Sens。名單在看結果前定好：快手（中國消費者 AI 應用，可靈）、騰訊（中國消費者網路平台）、Adobe（全球影像與設計訂閱）；Canva 未上市不列；Picsart、Lightricks 未上市。"))
put(RD, "A46", "無風險利率（規格第 5 節第 7 條）：美圖現金流為人民幣，用中國 10 年期公債 " + f"{FN.SINGLE['rf_cn'][1]:.2%}" + "，讀共用利率檔 market_params_" + FN.PX.DATE + ".json，和騰訊、快手、美團、阿里巴巴一致。v0.1 用香港 10 年期 3.94%，是唯一的例外，2026-12-24 改正；香港口徑的結果列 Sens（rf,hk 案），兩種口徑評等不同，閱讀頁並列。ERP 5%；β＝StockAnalysis 與 Yahoo Finance 5 年 β 同為 1.39 的 Blume 值 1.26（兩來源相同，視為同一路徑；港股同業中位 1.005 列 Sens）；永續成長 2.5%。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：美圖公開的 AI 需求端證據——逾 96% 輸出由自研模型生成、第三方 API 成本約為影像與設計收入的中個位數百分比、算力點消耗 1H26 +113%、FY2025 雲端算力成本 231.6 百萬人民幣（近半用於推論）；待依共用規則經交流送出。")
put(RD, "A48", "未找到／未查（缺哪個數字）：2026-11 月底流通股數；對恒生指數迴歸的美圖 β；影像與設計收入的訂閱與非訂閱拆分；兩類應用各自收入；海外收入；1H26 折舊攤銷；季度數據（公司不出季報）；財報後共識；免費大模型工具對付費轉換的量化證據。其餘事實與來源逐列見 facts_meitu.csv。")
put(RD, "A49", "量測到的事實（Verified，來源逐列見 Q 頁與 facts_meitu.csv）：半年與年度收入類型、成本與費用、損益、資產負債表、股數、付費用戶與 MAU（兩類應用）、算力成本（FY2025）、可換股債券條款；Derived：2H25（年度減上半年）、近十二個月比率、ARPPU、稀釋係數；Interested-party：ARPPU 倍數、AI 生產力應用 ARR、AI 使用比例、算力點消耗、共識、香港 10 年期（Trading Economics）；"
    "自訂假設（Assumed，區間見 In 頁）：三情境 MAU、付費率、ARPPU、算力成本率路徑、FY2026E 期末用戶、反事實付費率、廣告與其他收入成長、營業費用率、稅率、資本開支、折舊年限、營運資金、股利成長、ERP、永續成長率、情境權重。")
put(RD, "A50", "（v0.1 紀錄，2026-12-21）首版：1H26 實績已滾入（2026-08-26 公告）；同業與歷史倍數為本版新建（raw：MEITU，本模型自算半年點 P/S；同業 KUAISHOU、TENCENT、ADBE 沿用資料庫）。")
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 44, 45, 46, 47, 48, 49, 50, 51]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_meitu.py → data/facts_meitu.csv、research_meitu.md"),
                              ("官方資料", "美圖公司 2026 中期業績公告、2025 年度業績公告、可換股債券公告、證券變動月報表（轉載）；網址見 facts_meitu.csv 出處欄"), ("現價與匯率", f"Yahoo Finance 日線，{PXD}（{FN.CLOSES_EXTRA}；software_ai/data/px/closes_{FN.PX.DATE}.csv）"),
                              ("利率與 β", f"中國 10 年期公債（market_params_{FN.PX.DATE}.json）、Trading Economics 香港 10 年期（2026-12-18，對照）、StockAnalysis 統計頁、Yahoo Finance"), ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw、peer_ps.d/{FN.PX.DATE}/meitu.csv、out/meitu.json）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW, "OR": OR_, "HX": HX,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB, "OUTNAME": OUTNAME}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
