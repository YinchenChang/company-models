#!/usr/bin/env python3
"""Kakao（035720）個股模型 v0.2：命題（原型 A，按廣告計價：KakaoTalk 開啟次數 x 每次開啟廣告營收）＋官方營收分部 → 損益 → DCF／P/S → 目標價。

用法：
  python3 software_ai/kakao/build_kakao.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_kakao.py 逐案整本重算用）
本版未預設投資觀點（工作單 G 節）。金額＝十億韓元（K-IFRS，會計年度＝曆年），除非另註。歷史數字取自 facts_kakao.py（同一份資料寫出 data/facts_kakao.csv）。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_kakao as FN  # noqa: E402

VER = "0.4"
PXDATE = FN.PXDATE            # 現價日＝data/px/closes_<日期>.csv 的價格日（G14：不寫死）
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 2)   # 財報實績資料截止：截至 2026-12-02 無 3Q26 之後的新季度實績
BUILDDATE = datetime.date(2026, 12, 29)
FYE26 = datetime.date(2026, 12, 31)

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
            OVR[k] = datetime.date.fromisoformat(v)   # 日期型輸入（供影響拆解整本重算用）

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
SNAP = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKV = SNAP["source"]["version"]
TKI = SNAP["items"]
RMG = FN.RMG     # software_ai/data/relmult_hist/out/kakao.json（方法 v2）groups.all，建置時直接讀
PSP = FN.PSP     # software_ai/data/relmult_hist/out/peer_ps_<現價日>_kakao.json
RF = FN.PXRF
# 規格第 5 節第 3 條：係數夾在自身近 20 季相對 P/S 的最低到最高
REL_BASE = min(max(RMG["geo_base"], RMG["ps_stats"]["min"]), RMG["ps_stats"]["max"])
FXQ = FN.PXFX
_v = lambda k: TKI[k]["values"]
tk_luna = _v("IF_FullCostDefault_Luna")["GB300 NVL72"]["基準"]
tk_def = _v("IF_FullCostDefault_Terra")["GB300 NVL72"]["基準"]
tk_tok = _v("IF_TaskTokFresh")[0] + _v("IF_TaskTokCached")[0] + _v("IF_TaskTokDec")[0]
tk_mult2 = _v("IF_TaskTokMult")[1]
tk_mkt = (_v("IF_TaskTokFresh")[0] * _v("IF_PriceFresh_Terra") + _v("IF_TaskTokCached")[0] * _v("IF_PriceCached_Terra") + _v("IF_TaskTokDec")[0] * _v("IF_PriceOut_Terra")) / tk_tok

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "Hist", "PL", "DCF", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
YRS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
C0 = 3
CL = [L(C0 + i) for i in range(10)]  # C..L；j=0..9 ＝ FY2023..FY2032；j=3 ＝ FY2026E


def put(ws, ref, v, font=None, fill=None, fmt=None, wrap=False):
    c = ws[ref]
    c.value = v
    if font: c.font = font
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    if wrap: c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


IN = S["In"]
IN_ROWS = []


def sec(title):
    IN_ROWS.append(("#", title))


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def sg(key):
    return FN.SINGLE[key]


SNAPSRC = "data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6，import_tokenomics.py --check 通過）"
FSRC = FN.FS + "（Kakao IR Fact Sheet 3Q26）"

# =====================================================================================
# In 頁（公式中 @鍵@ ＝同頁基準欄 E 的列、#鍵# ＝Q 頁該鍵的列號）
# =====================================================================================
sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最新財報＝3Q26，2026-11-05 發布；截至 2026-12-02 推定無新季度實績，IR 公告頁未能複查）", "日期", None, DATADATE, None, "Derived", "最新季度實績 3Q26 擷取日 2026-11-29；12-02 前未見新季度實績（依季報節奏推定，IR 實績公告頁未能開啟複查，G14 第 5 點）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/closes_{FN.PX.DATE}.csv 價格日（Yahoo Finance 日線收盤）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "3Q26 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "曆年制")
inp("px", f"現價（{PXD} 收盤）", "韓元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利）；單一來源，建置時讀資料檔、不寫死", "#,##0")
inp("sh_out", "流通股數（扣庫藏）", "百萬股", None, 442.471669, None, "Verified", "Kakao 2026 年第 3 季報告書（DART）第 14–15 頁：已發行 443,000,510 − 庫藏 528,841（2026-09-30）", "2026-11-05 決議買回並註銷 1,500 億韓元，未入模型", "0.000")
inp("dil", "稀釋係數（庫藏股獎酬；選擇權庫藏股法）", "%", 0.0, 0.00083, 0.01, "Derived", "Kakao 2026 年第 3 季報告書（DART）附註 17、21：庫藏股獎酬 368,246 股 ÷ 流通股；選擇權 4,177,757 股最低履約價 35,454 韓元、可轉債轉換價 37,648 韓元，都高於現價，不稀釋", "", "0.000%")
inp("sh_val", "評價日完全稀釋股數", "百萬股", None, "=@sh_out@*(1+@dil@)", None, "Derived", "流通股 ×（1＋稀釋係數）", "", "0.000")
inp("cash0", "現金及約當現金（合併，2026-09-30）", "十億韓元", None, sg("cash")[1], None, "Verified", FSRC, "現金及約當現金 7,746.3＋存放款 441.3；含子公司與客戶資金（下一列扣除）", "#,##0.0")
inp("cash_cust", "客戶信託與受限資金（自現金扣除）", "十億韓元", None, 2739.122, None, "Verified", "Kakao 2026 年第 3 季報告書（DART）第 180–182、186 頁：電子支付信託 2,497.725＋其他受限現金 20.881＋證券客戶存款 183.580＋交易所與質押存款 36.936", "屬客戶或不能動用；流動公允價值金融資產中的證券客戶資金 1,856.8 本來就沒有計入", "#,##0.0")
inp("sti", "短期金融商品（扣除受限部分）", "十億韓元", None, 1775.147, None, "Verified", "Kakao 2026 年第 3 季報告書（DART）第 58 頁 1,823.438 − 第 180–181 頁受限部分 48.291", "可動用的定存類資產，前版漏計", "#,##0.0")
inp("cash_hc", "現金折減比例（子公司資金不可上繳；客戶與受限資金已先扣除）", "%", 0.0, 0.0, 0.30, "Assumed", "客戶與受限資金已按季報告扣除；其餘子公司現金是否能上繳母公司沒有揭露，基準不折減，高案 30%", "只作敏感度", "0%")
inp("debt0", "借款（短期＋長期，2026-09-30）", "十億韓元", None, sg("std")[1] + sg("ltd")[1], None, "Verified", FSRC + "：短期 957.0＋長期 409.0", "債務本金；用於淨現金與資本結構權重", "#,##0.0")
inp("lease_liab", "租賃負債（流動＋非流動，2026-09-30）", "十億韓元", None, sg("lease_cur")[1] + sg("lease_lt")[1], None, "Verified", sg("lease_cur")[5] + "；流動 328,755＋非流動 1,443,678 百萬韓元＝1,772.4 十億韓元", "lease_on＝0 時用於估算租賃利息；lease_on＝1 時於橋接扣除", "#,##0.0")
inp("lease_on", "租賃處理切換（0＝營業租賃式：租賃現金支出自 FCFF 扣除、租賃負債不扣；1＝債務式：不扣現金支出、扣租賃負債）", "0／1", 0, 0, 1, "Assumed", "G2 第 5 條要求同批一致並註明；Kakao 為 K-IFRS，租賃資本化（折舊與利息分列），本模型基準採營業租賃式（3Q26 租賃負債 1,772.4 已取得，作 lease_on＝1 對照用）", "高案＝1 為對照", "0")
inp("nci_v", "非控制權益帳面值（2026-09-30；只供並列對照）", "十億韓元", None, sg("nci")[1], None, "Verified", FSRC + "（合併財務狀況表）", "v0.3 起不進目標價：DCF 改扣市值口徑 nci_mv，P/S 主腿不扣", "#,##0.0")
inp("kp_mcap", "Kakao Pay 市值（2026-12）", "十億韓元", None, 4513, None, "Derived", "2026-12-24 檢查報告所列市值（單一來源，未另行覆核）", "", "#,##0")
inp("kp_nci", "Kakao Pay 少數股東比例", "%", None, 0.5392, None, "Verified", "Kakao 2026 年第 3 季報告書（DART）第 398–399 頁：Kakao 持股 46.08%", "", "0.0%")
inp("sm_mcap", "SM Entertainment 市值（2026-12）", "十億韓元", None, 2058, None, "Derived", "2026-12-24 檢查報告所列市值（單一來源，未另行覆核）", "", "#,##0")
inp("sm_nci", "SM Entertainment 少數股東比例", "%", None, 0.585, None, "Verified", "Kakao 2026 年第 3 季報告書（DART）第 398–399 頁：合併持股 41.5%（母公司 21.61%）", "未再拆 Kakao Entertainment 自身的少數股東，偏低估", "0.0%")
inp("mob_na", "Kakao Mobility 淨資產", "十億韓元", None, 1200, None, "Derived", "2026-12-08 起出表報導整理（https://sateconomy.co.kr/news/view/1065621267906034 ）；無市價，以淨資產代替", "估值未揭露，非公允價值", "#,##0")
inp("mob_nci", "Kakao Mobility 少數股東比例", "%", None, 0.428, None, "Verified", "https://byline.network/2026/12/08_291828873/ （Kakao 持股 57.2%）", "", "0.0%")
inp("nci_mv", "非控制權益（市值口徑估計；DCF 股權橋扣除）", "十億韓元", 3180.23, "=@kp_mcap@*@kp_nci@+@sm_mcap@*@sm_nci@+@mob_na@*@mob_nci@", 5000, "Assumed", "三家子公司市值或淨資產乘少數股東比例；低＝3Q26 帳面 3,180.2，高＝加計未列入的 Kakao Entertainment 等（判斷）", "持股改市價後，少數股東的部分也要同口徑；Kakao Entertainment 未計入", "#,##0.0")
inp("ps_nci_on", "同業 P/S 法是否仍扣非控制權益帳面（0＝不扣；1＝前版扣法，只作對照）", "旗標", None, 0, 1, "Derived", "software_ai/docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 2 條：市值型 P/S 乘合併營收得到的已是母公司股東的市值", "兩種扣法的目標價與評等並列於 Val 頁末", "0")
inp("eqm_inc", "權益法投資年化收益（4Q25–3Q26）", "十億韓元", 40, "=Q!N#eqm#", 130, "Derived", "Q 頁近四季權益法損益 12.6＋42.0＋31.3＋0.7＝86.6（Kakao Bank 等）；權益法投資帳面價值 2,594.6（季報告）", "只作預測期營業外收益（不入 EBIT，不影響目標價）；持股價值改用市價 eqm_val", "#,##0.0")
inp("kb_mcap", "Kakao Bank 市值（2026-12-24）", "十億韓元", None, 10419, None, "Verified", "https://alphasquare.co.kr/home/stock/stock-summary?code=323410", "單一來源；晚現價日數日", "#,##0")
inp("kb_stake", "Kakao 對 Kakao Bank 持股（2026-09-30）", "%", None, 0.2718, None, "Verified", "Kakao 2026 年第 3 季報告書（DART）第 398–399 頁", "", "0.00%")
inp("oth_assoc", "其他關聯與合資企業投資（帳面值，2026-09-30）", "十億韓元", None, 732.87, None, "Verified", "Kakao 2026 年第 3 季報告書（DART）第 59、81–84 頁：權益法投資合計 2,594.606 − Kakao Bank 1,861.736", "損益不在營業利益內，所以另計；沒有市價，用帳面值", "#,##0.0")
inp("fvoci_l1", "有市場報價的非營業金融資產（2026-09-30，公允價值）", "十億韓元", 0, 907.616, None, "Verified", "Kakao 2026 年第 3 季報告書（DART）附註公允價值層級表（第 68 頁前後）：其他綜合損益按公允價值衡量之金融資產 987.629，其中第一層級（活絡市場報價）907.616", "評價損益列在不得重分類至損益的項目，屬權益工具；公司未揭露逐檔組成，未扣潛在處分稅，低案設 0；第三層級 80.0 與損益按公允價值的非流動資產 546.3 多為未上市股權，不計入", "#,##0.0")
inp("eqm_val", "持股價值（Kakao Bank 市價＋其他關聯企業帳面值＋有市場報價的金融資產）", "十億韓元", 3130, "=@kb_mcap@*@kb_stake@+@oth_assoc@+@fvoci_l1@", None, "Derived", "上列各項相乘相加；低＝整體打 7 折", "v0.2 以權益法收益 86.6 乘 10 倍（866）近似，低估有市價的 Kakao Bank 持股", "#,##0.0")
inp("mob_cut", "Kakao Mobility 出表：同業 P/S 法營收扣除比例", "%", None, 0.0, 0.094, "Interested-party", "公司 2026-12-08 公告預計轉為關聯企業、待外部查核確認（https://news.mtn.co.kr/article/2026120906510737252 ）；9M26 占營收 9.4%", "基準 0：尚未確認。高案只動 P/S 法；現金流折現端以持股價值大致補回，淨額未定", "0.0%")
inp("tpg_claim", "TPG 國際仲裁求償（自 DCF 股權價值扣除）", "十億韓元", None, 0, 1500, "Interested-party", "https://view.asiae.co.kr/en/article/2026112310095010255 ：TPG 向 ICC 求償 1.5 兆韓元以上，公司全盤否認", "高案＝全額敗訴；求償方主張，不是估計值，不進基準", "#,##0")

sec("B. 營收：Talk Biz 廣告（命題模組：KakaoTalk 開啟次數 x 每次開啟廣告營收）")
inp("mau", "KakaoTalk 韓國月活（3Q26，月平均）", "百萬人", None, "=Q!J#mau_kr#", None, "Interested-party", FN.QSRC["mau_kr"], "公司自揭 KPI", "0.000")
inp("opens", "每人每日開啟 KakaoTalk 次數", "次/日", 30, sg("opens")[1], 80, "Interested-party", sg("opens")[5], "公司稱「平均每日開啟 50 次以上」，為下限；來源誘因：管理層說明黏著度；只影響每次開啟營收與推論成本的拆分，不影響校準年營收", "0")
inp("q0", "KakaoTalk 年開啟次數 FY2026（十億次／年）＝月活 x 每日開啟 x 365", "十億次", None, "=@mau@*@opens@*365/1000", None, "Derived", "上列兩項相乘", "推論成本與 q0 成正比", "0.0")
inp("gq", "開啟次數年增（FY2027 起）", "%", -0.01, 0.005, 0.02, "Assumed", "月活 1Q25–3Q26 由 49.10 增至 49.68 百萬（年增約 1.2%，Q 頁）；韓國人口已近飽和", "", "0.0%")
inp("sigma", "AI 暴露廣告占 Talk Biz 廣告與訂閱比例", "%", 0.4, 0.6, 0.8, "Assumed", "Talk Bizboard、聊天分頁展示廣告等在聊天入口的部分；公司未揭露 Talk DA、Business Message 各自金額（未找到）", "判斷值", "0%")
inp("al0", "每次開啟廣告曝光數（FY2026，分解用）", "個", None, 0.05, None, "Assumed", "未揭露；僅作四因子分解，CPC 由校準反推（Derived）", "只作分解，校準年營收固定，不進敏感度", "0.000")
inp("ctr0", "廣告點擊率（FY2026，分解用）", "%", None, 0.01, None, "Assumed", "未揭露；同上", "", "0.0%")
inp("al_g", "每次開啟廣告曝光數年增", "%", -0.01, 0.005, 0.02, "Assumed", "無證據", "", "0.0%")
inp("ctr_g", "點擊率年增", "%", -0.01, 0.005, 0.02, "Assumed", "無證據", "", "0.0%")
inp("cpc_g", "每次點擊價格（CPC）年增", "%", 0.0, 0.035, 0.06, "Assumed", "無證據；廣告 3Q26 年增 10.9%（Q 頁，簡報圖表讀值）含量與價", "三因子合計每次開啟營收年增約 4.5%", "0.0%")
inp("g_q4ads", "廣告與訂閱 Q4 26E 年增", "%", 0.04, 0.09, 0.14, "Assumed", "3Q26 +10.9%（391.5 對 353.0）；4Q25 基期 400.0 為簡報圖表讀值（Derived）", "", "0.0%")
inp("s26", "FY2026 由 AI 回答（Kakao AI 服務）的開啟次數占比", "%", 0.001, 0.004, 0.01, "Assumed", "公司只給 AI 月活 2026 年底目標 10 百萬人（Interested-party）；每次互動 token 與占開啟比例未揭露", "", "0.0%")
inp("sai_A", "情境 A：FY2032 AI 回答占開啟次數比例", "%", None, 0.06, None, "Assumed", "無證據；A＝Kakao AI 成為聊天內主要入口且變現順暢", "", "0.0%")
inp("sai_B", "情境 B：同上", "%", None, 0.03, None, "Assumed", "同上；基準", "", "0.0%")
inp("sai_C", "情境 C：同上", "%", None, 0.03, None, "Assumed", "同上；C＝占比相同但每則 AI 回答變現差", "", "0.0%")
inp("al_R", "AI 回答開啟的廣告負載相對值", "倍", 0.6, 0.8, 1.0, "Assumed", "AI 對話介面廣告位較少；無揭露", "", "0.00")
inp("ctr_R", "AI 對話廣告 CTR 相對值", "倍", 1.0, 1.30, 1.30, "Analogy", "Kakao 未揭露；類比 Naver 2Q26 簡報稱 AI 簡報廣告 CTR +30%（Interested-party，非隨機對照；software_ai/naver 模型 In 頁）", "類比他社自揭，非 Kakao 證據；低案 1.0＝無提升", "0.00")
inp("cpc_R", "AI 回答開啟的每次點擊價格相對值", "倍", 0.9, 1.0, 1.1, "Assumed", "無揭露", "", "0.00")
inp("rai_A", "情境 A：AI 回答開啟的每次開啟營收相對值 R", "倍", None, 1.5, None, "Assumed", "無證據；A＝AI 對話中的商務與廣告導流高於一般聊天開啟", "", "0.00")
inp("rai_B", "情境 B：R＝廣告負載 x CTR x CPC 相對值", "倍", None, "=@al_R@*@ctr_R@*@cpc_R@", None, "Derived", "上列三項相乘（0.8 x 1.30 x 1.0）", "", "0.00")
inp("rai_C", "情境 C：同上", "倍", None, 0.7, None, "Assumed", "無證據；C＝AI 回答取代原本會出現廣告的聊天流程而廣告位被壓縮", "", "0.00")
inp("lam_A", "情境 A：FY2032 外部 AI（ChatGPT、Gemini 等）分流占開啟比例", "%", None, 0.0, None, "Assumed", "無證據；KakaoTalk 為通訊入口，分流屬判斷", "", "0%")
inp("lam_B", "情境 B：同上", "%", None, 0.01, None, "Assumed", "同上", "", "0%")
inp("lam_C", "情境 C：同上", "%", None, 0.04, None, "Assumed", "同上", "", "0%")
inp("oa27", "其他廣告（非 AI 暴露）年增：FY2027", "%", 0.04, 0.09, 0.14, "Assumed", "廣告 3Q26 年增 10.9%；無證據", "", "0.0%")
inp("oa32", "其他廣告年增：FY2032", "%", 0.01, 0.04, 0.07, "Assumed", "線性收斂；無證據", "", "0.0%")

sec("C. 營收：商務、Platform Others、Content")
inp("g_q4com", "Talk Biz 商務 Q4 26E 年增", "%", 0.03, 0.10, 0.16, "Assumed", "3Q26 年增 15.7%（241.4 對 208.7，Derived）；4Q25 基期 253.4 偏高", "", "0.0%")
inp("g_q4po", "Platform Others Q4 26E 年增", "%", 0.08, 0.18, 0.25, "Assumed", "3Q26 +20.9%、2Q26 年增見 Q 頁", "", "0.0%")
inp("g_q4mus", "Music Q4 26E 年增", "%", -0.12, -0.03, 0.03, "Assumed", "3Q26 −10.1%、2Q26 +7.8%；單季波動大", "", "0.0%")
inp("g_q4sto", "Story Q4 26E 年增", "%", -0.20, -0.14, -0.05, "Assumed", "3Q26 −16.9%、2Q26 −15.8%", "", "0.0%")
inp("g_q4med", "Media Q4 26E 年增", "%", 0.05, 0.20, 0.40, "Assumed", "3Q26 +49.0%（基期 95.8）；單季波動大", "", "0.0%")
inp("com27", "商務年增：FY2027", "%", 0.04, 0.09, 0.14, "Assumed", "3Q26 +15.7%（Derived）起步，收斂", "", "0.0%")
inp("com32", "商務年增：FY2032", "%", 0.02, 0.05, 0.08, "Assumed", "線性收斂；無證據", "", "0.0%")
inp("po27", "Platform Others 年增：FY2027", "%", 0.08, 0.16, 0.22, "Assumed", "3Q26 +20.9%；Mobility、Pay 各自金額未找到", "", "0.0%")
inp("po32", "Platform Others 年增：FY2032", "%", 0.02, 0.06, 0.10, "Assumed", "線性收斂", "", "0.0%")
inp("mus27", "Music 年增：FY2027", "%", -0.03, 0.03, 0.08, "Assumed", "近四季 Music 營收 526.0／485.5／558.4／508.3，無趨勢", "", "0.0%")
inp("mus32", "Music 年增：FY2032", "%", 0.0, 0.03, 0.06, "Assumed", "持平於 FY2027 假設", "", "0.0%")
inp("sto27", "Story 年增：FY2027", "%", -0.12, -0.06, 0.0, "Assumed", "近四季 −17% 至 −9%（Q 頁）；降幅收斂", "", "0.0%")
inp("sto32", "Story 年增：FY2032", "%", -0.04, 0.0, 0.04, "Assumed", "線性收斂至持平", "", "0.0%")
inp("med27", "Media 年增：FY2027", "%", 0.04, 0.12, 0.20, "Assumed", "3Q26 起 Media 營收明顯墊高（142.8），無揭露原因", "", "0.0%")
inp("med32", "Media 年增：FY2032", "%", 0.01, 0.04, 0.08, "Assumed", "線性收斂", "", "0.0%")
inp("gcom_A", "情境 A：商務年增相對基準的加減（FY2027 起，百分點）", "%", None, 0.02, None, "Assumed", "商務與 AI 對話導購相互強化；無證據", "", "0.0%")
inp("gcom_B", "情境 B：同上", "%", None, 0.0, None, "Assumed", "基準", "", "0.0%")
inp("gcom_C", "情境 C：同上", "%", None, -0.03, None, "Assumed", "外部 AI 導購分流商務；無證據", "", "0.0%")

sec("D. 推論成本（只讀 Tokenomics 快照；不自行估 token 價格）")
inp("tok_base", "每次 AI 回答 token 數（一般聊天總 token＝新鮮輸入＋快取輸入＋decode）", "token", None, tk_tok, None, "Analogy", f"Tokenomics {TKV} IF_TaskTokFresh／IF_TaskTokCached／IF_TaskTokDec 第 1 項（{SNAPSRC}）", "G2 第 1 條不適用：Kakao 未揭露 token 量與互動數，無可校準的揭露；類比聊天基數", "#,##0")
inp("tok_mult", "任務倍數（IF_TaskTokMult 第 1／2 項）", "倍", 1.0, 1.0, tk_mult2, "Analogy", f"Tokenomics {TKV} IF_TaskTokMult 第 2 項 {tk_mult2:.2f}", "對應哪個任務類別待 AI供應鏈 確認", "0.00")
inp("p1", "token 單價級距 1：下游預設全成本（IF_FullCostDefault_Luna，GB300 基準）", "US$/M", None, tk_luna, None, "Analogy", f"Tokenomics {TKV}；Luna（小模型）對應 Kakao Kanana 小模型為類比，待 AI供應鏈 登錄", "自行服務的全成本口徑", "0.0000")
inp("p2", "token 單價級距 2：下游預設全成本（IF_FullCostDefault_Terra，GB300 基準）", "US$/M", None, tk_def, None, "Analogy", f"Tokenomics {TKV}；Terra（中低層）對應為類比", "自行服務的全成本口徑（基準）", "0.0000")
inp("p3", "token 單價級距 3：市場價（Terra 新鮮／快取／輸出牌價依每次回答 token 加權）", "US$/M", None, tk_mkt, None, "Analogy", f"Tokenomics {TKV} IF_PriceFresh／Cached／Out_Terra 依 IF_TaskTok 第 1 項加權（1,500／1,000／500 token）；公式 (1500x0.8+1000x0.04+500x4)/3000", "對外購買時的價格，僅作上界", "0.0000")
inp("ptok_idx", "採用的單價級距（1／2／3）", "級", 1, 2, 3, "Analogy", "選擇哪一層 token 價格屬類比（G2 第 1 條）", "高案（3）為只動成本一邊的上界，不含聯動", "0")
inp("r_link", "價格與成本聯動：單價級距每高於 2 一級，R 上調量", "倍", 0.0, 0.0, 0.08, "Assumed", "高價模型品質較佳換得較高變現（G2 第 2 條聯動案）；無證據", "只與單價級距 3 同時改才有效果，見 Sens 聯動案", "0.00")
inp("route", "模型組合：改走低價模型（級距 1）的開啟比例", "%", 0.0, 0.0, 0.5, "Assumed", "路由到便宜模型（G2 第 2 條模型組合案）", "", "0%")
inp("route_pen", "路由到低價模型的品質代價：R 下修量（全數改走時）", "倍", 0.05, 0.10, 0.20, "Assumed", "無證據", "只與路由比例同時改才有效果，見 Sens 組合案", "0.00")
inp("fx", f"韓元兌美元（{FXQ['date']} 收盤）", "韓元/US$", 1300, sg("fx")[1], 1600, "Verified", sg("fx")[5], "僅換算推論成本；低／高案 1,300／1,600 維持前版區間（基準 1,327 位於其內）", "#,##0")

sec("E. 損益與現金流（比率參數基準＝持平於最近四季實績；收斂只放敏感度，G2 第 3 條）")
inp("m_oi", "營業利益率（持續營業，近四季 4Q25–3Q26）", "%", 0.09, "=Q!N#oi#/Q!N#rev#", 0.14, "Derived", "近四季營業利益 944.7 ÷ 營收 8,169.2（Q 頁，持續營業重編口徑）；分部（Platform、Content）營業利益未揭露（未找到）", "基準持平（G3 第 1 條：公司指引 FY2026 營業利益率 10%（Interested-party）低於近四季，單季已 11–13%，不延伸趨勢）", "0.0%")
inp("m_drift", "營業利益率漂移：FY2032 相對基準的百分點（FY2027 起線性）", "%", -0.02, 0.0, 0.03, "Assumed", "基準不放改善路徑；只放敏感度（G2 第 3 條）", "", "0.0%")
inp("cogs_pct", "營業成本率（Cost of Revenue，近四季）", "%", 0.34, "=Q!N#cogs#/Q!N#rev#", 0.40, "Derived", "近四季營業成本 ÷ 營收（Q 頁）；3Q26 單季 37.9%", "營業成本為公司損益表科目", "0.0%")
inp("m_inc", "AI 增量營收的流入營業利益比（邊際）", "%", 0.50, 0.75, 0.90, "Assumed", "廣告增量邊際利益高；無揭露", "", "0%")
inp("m_lost", "AI 侵蝕（損失營收）的流出營業利益比（邊際）", "%", 0.70, 0.85, 0.95, "Assumed", "損失的廣告固定成本不減；無揭露", "", "0%")
inp("ai_loss0", "AI 分部營業損失（近四季 4Q25–3Q26，取正值）", "十億韓元", None, -sum(FN.QDATA["oi_ai"][-4:]), None, "Interested-party", sg("ai_loss")[5] + "；46＋55＋57＋64＝222（內部分部：4Q25 −46、1Q26 −55、2Q26 −57、3Q26 −64）", "管理層自訂內部分部口徑；已含於基準的持平營業利益率內（基準不另扣）", "#,##0.0")
inp("ai_loss_g", "AI 分部虧損隨 AI 月活擴大：FY2027 起額外增加的虧損占近四季 AI 虧損比例（一次墊高、之後名目持平）", "%", 0.0, 0.0, 0.39, "Interested-party", "3Q25 −46 → 3Q26 −64，年增 +39%（Kakao IR 簡報 p.22，內部分部）；公司 AI 月活 2026 年底目標 1,000 萬（Interested-party）", "高案＝+39%（只有一年的觀測，不外推複利）：FY2027 起營業利益再減 222 x 39%＝86.6 十億韓元／年（名目持平）；基準 0＝既有虧損已在持平利益率內。來源誘因：管理層內部劃分", "0%")
inp("tax", "稅率（韓國法人稅最高級距 25%，含地方稅 10% 附加＝27.5%；2026 年起）", "%", 0.22, 0.275, 0.31, "Assumed", "KPMG Korean Tax Brief 2025 Tax Reform（assets.kpmg.com/content/dam/kpmgsites/kr/pdf/2026/tkc/korean-tax-brief/2025-Tax-Reform_ENG.pdf）：2025-12-02 國會通過，2026-01-01 起開始的會計年度最高級距（課稅所得逾 3,000 億韓元）由 24% 調為 25%；EY Global Tax News 2026-01-26（globaltaxnews.ey.com/news/2026-0126-korea-enacts-2026-tax-reform-bill）確認 10% 地方所得稅附加，25% x 1.1＝27.5%（原 24% x 1.1＝26.4%）。25% 只適用逾 3,000 億韓元部分（200 億至 3,000 億為 22%），取最高級距為偏保守；FY2025 有效稅率因減損與遞延稅項波動大（2Q26 單季 46%），不採；公司實際稅率未查證", "舊版 26.4%（2025 年以前稅率）；低案 22% 約當中間級距", "0.0%")
inp("fin_inc", "預測期淨財務收益（近四季金融收益 − 金融費用）", "十億韓元", 40, "=Q!N#fininc#-Q!N#finexp#", 120, "Derived", "近四季淨財務收益 1.2＋42.7＋27.9＋10.8＝82.5（Q 頁）；不入 EBIT", "", "#,##0.0")
inp("da0", "折舊攤銷 FY2026（近四季：含使用權資產與無形資產）", "十億韓元", None, "=Q!N#da#", None, "Derived", "近四季營業費用中折舊攤銷（Q 頁）", "", "#,##0.0")
inp("capex_pct", "資本支出占營收（近四季 681 ÷ 營收）", "%", 0.06, "=Q!N#capex#/Q!N#rev#", 0.11, "Derived", "簡報 p.23 資本支出（有形＋無形）近四季", "", "0.0%")
inp("lease_pct", "租賃現金支出占營收（代理）", "%", 0.03, sg("lease_cash_pct")[1], 0.055, "Derived", sg("lease_cash_pct")[5], "以 3Q26 租賃負債流動部分 328.755 ÷ TTM 營收近似年度本金，利息未計；現金流量表租賃還款未取得", "0.0%")
inp("life", "折舊年限（資本支出與租賃）", "年", 3, 5, 8, "Assumed", "未揭露資產結構；以近四季折舊攤銷 ÷（資本支出＋租賃）粗估落在 5 至 7 年", "D&A 隨前期（資本支出＋租賃）以年限滾動", "0")
inp("wc_k", "營運資金增加占營收增量", "%", 0.0, 0.03, 0.08, "Assumed", "歷史比率未找到（StockAnalysis 含金融子公司，不可用）", "", "0%")
inp("dps0", "每股股利（FY2025 實績，FY2026 起以成長率推）", "韓元", None, sg("dps")[1], None, "Derived", sg("dps")[5], "", "#,##0")
inp("dps_g", "每股股利年增", "%", 0.0, 0.05, 0.10, "Assumed", "無公司政策可循（2025–2027 股東回報政策未逐條查）", "", "0%")
inp("sbc_pct", "股票薪酬占營收（只作對照，不進模型）", "%", 0.0, "=" + repr(sg("sbc_q")[1] * 4) + "/Q!N#rev#", 0.01, "Derived", sg("sbc_q")[5], "只作對照，不進模型；年化＝五季平均 x 4；Recon 並列 DCF（股票薪酬加回）讀數（G4 第 2 條）", "0.00%")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（韓國 10 年期國債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）：取現價日同日；Trading Economics 非官方收盤、單一來源，故標記不是 Verified", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）")
inp("beta", "β（StockAnalysis 5 年月 1.14，Blume 調整）", "倍", 0.9, "=0.67*" + repr(sg("beta_ss")[1]) + "+0.33", 1.4, "Derived", sg("beta_ss")[5], "單一來源（第二來源未取得）；低高區間為判斷", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.003, 0.006, 0.015, "Assumed", "未逐檔查證公司債利率", "", "0.0%")
inp("g_tv", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格預設 3%", "", "0.0%")
inp("rel_adj", "同業倍數相對調整 相對倍數（本公司 ÷ 同業；歷史 PS 讀數）", "倍", RMG["sens"]["low"], REL_BASE, RMG["sens"]["high"], "Derived", "software_ai/data/relmult_hist/out/kakao.json（方法 v2，建置時直接讀）：geo_base；" + RMG["base_source"] + "；規格 docs/plan/歷史相對倍數_PS與PSG.md", "G5 第 1 條：低／高＝sens.low／sens.high；PSG 有效點 10 個，少於 12，只採 PS 讀數（PSG 讀數僅供參考）。raw/KAKAO.txt 2025 三季 P/S 已補 2024Q4 單季營收（規格第 4 節 C）。G6：Comparable 主腿為 P/S 口徑，與此相對值同口徑", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_dbq = PSP["db_last_quarter"]["q"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S：基準取 {PXD} 現價中位；對照案取資料庫最近一季中位", "倍", (_dbm if _dbm < _pb else None), _pb, (_dbm if _dbm > _pb else None), "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價；對照案改取歷史資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）。Val 同業表有核對列", "0.00")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "市場共識平均目標價（財報前，2026-10-19）", "韓元", None, sg("cons_tp")[1], None, "Interested-party", sg("cons_tp")[5], "來源誘因：賣方預估；只作對照，不進模型", "#,##0")

NAMES_SCN = {"sai_A", "sai_B", "sai_C", "rai_A", "rai_B", "rai_C", "lam_A", "lam_B", "lam_C", "gcom_A", "gcom_B", "gcom_C", "tpw_A", "tpw_B", "tpw_C"}
SENS_SKIP = {"r_link", "route_pen"}
SENS_NOMODEL = {"sbc_pct"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_kakao.py（寫出 data/facts_kakao.csv）、data/research_kakao.md；推論成本只讀 data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6）。金額十億韓元，EPS 與股價韓元。曆年制，FY2026＝2026-01～2026-12。", None)
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因／說明"]):
    put(IN, f"{L(j+1)}3", h, BOLD, HDR)
QKEYS_ORDER = ["rev", "platform", "talkbiz", "ads", "comm", "pothers", "content", "music", "story", "media", "labor", "cogs", "outs", "mkt", "da", "finop", "misc", "opex", "oi", "onoi", "onoe",
               "fininc", "finexp", "eqm", "nonop", "pbt", "tax", "ni_c", "ni_d", "ni", "ni_p", "ni_nci", "oi_core", "oi_sub", "oi_ai", "capex", "mau_kr", "emp"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
INR = {}
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        r += 1
        continue
    INR[row[0]] = r
    r += 1


def resolve(v):
    if isinstance(v, str) and v.startswith("="):
        v = re.sub(r"@(\w+)@", lambda m: f"E{INR[m.group(1)]}", v)
        v = re.sub(r"#(\w+)#", lambda m: str(QROW[m.group(1)]), v)
    return v


r = 4
IN_LAST = 0
for row in IN_ROWS:
    if row[0] == "#":
        put(IN, f"A{r}", row[1], BOLD)
        r += 1
        continue
    key, label, unit, lo, base, hi, tag, src, note, fmt = row
    put(IN, f"A{r}", key); put(IN, f"B{r}", label); put(IN, f"C{r}", unit)
    base = resolve(base)
    if key in OVR:
        base = OVR[key]
    for col, v in (("D", lo), ("E", base), ("F", hi)):
        if v is None: continue
        isf = isinstance(v, str) and v.startswith("=")
        c = put(IN, f"{col}{r}", v, BLUE if col == "E" and not isf else None, YEL if tag == "Assumed" and col == "E" else None)
        if isinstance(v, datetime.date): c.number_format = "yyyy-mm-dd"
        elif fmt: c.number_format = fmt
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
for k, lab, unit, kA, kB, kC, fm in (("scn_sai", "FY2032 AI 回答占開啟次數比例", "%", "sai_A", "sai_B", "sai_C", "0.0%"),
                                      ("scn_rai", "AI 回答開啟的每次開啟營收相對值 R", "倍", "rai_A", "rai_B", "rai_C", "0.00"),
                                      ("scn_lam", "FY2032 外部 AI 分流占開啟比例", "%", "lam_A", "lam_B", "lam_C", "0%"),
                                      ("scn_gcom", "商務年增相對基準加減（百分點）", "%", "gcom_A", "gcom_B", "gcom_C", "0.0%"),
                                      ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境在 AI 驅動（AI 回答占比、每次開啟營收相對值、外部分流）與商務成長加減分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14
IN.column_dimensions["B"].width = 60
IN.column_dimensions["H"].width = 60
IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁
# =====================================================================================
Q = S["Q"]
put(Q, "A1", "Q — 歷史事實（Kakao IR Fact Sheet 3Q26，持續營業重編口徑；逐列來源。十億韓元；1Q25–3Q26 七季）", BOLD)
put(Q, "A2", "L＝FY2025（1Q25–4Q25 加總，重編口徑）、M＝9M26 實績、N＝近四季（4Q25–3Q26）、O＝Q4 26E（In 頁成長率與近四季利益率）、P＝FY2026E（M＋O）。Kakao Games（2026-06-19 起）與 Kakao Healthcare 已列停業單位，FY2025 原報營收 8,099 與重編四季加總 7,669.5 不同（Hist 頁用原報）。全文逐列見 data/facts_kakao.csv。", None)
QH = ["鍵", "指標", "單位"] + FN.QS + [""] + ["FY2025", "9M26A", "近四季", "Q4 26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}   # D..J
cA, cB, cC, cD4, cE, cF, cG = (L(4 + i) for i in range(7))   # 1Q25 .. 3Q26 的欄字母
FLOW = set(QKEYS_ORDER) - {"mau_kr", "emp"}
Q4G = {"ads": "g_q4ads", "comm": "g_q4com", "pothers": "g_q4po", "music": "g_q4mus", "story": "g_q4sto", "media": "g_q4med"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k)
    put(Q, f"B{rr}", FN.QLAB.get(k, {"nonop": "營業外淨額（稅前利益 − 營業利益；Derived）"}.get(k, k)))
    put(Q, f"C{rr}", FN.QUNIT.get(k, "十億韓元"))
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            if v is not None:
                put(Q, f"{QC[q]}{rr}", v, BLUE, None, "0.0")
    if k == "comm":
        for q in FN.QS[2:]:
            c = QC[q]; put(Q, f"{c}{rr}", f"={c}{QROW['talkbiz']}-{c}{QROW['ads']}", None, None, "0.0")
    if k == "nonop":
        for q in FN.QS:
            c = QC[q]; put(Q, f"{c}{rr}", f"={c}{QROW['pbt']}-{c}{QROW['oi']}", None, None, "0.0")
    if k in FLOW:
        has4 = k not in ("ads", "comm", "oi_core", "oi_sub", "oi_ai", "capex")
        if has4: put(Q, f"L{rr}", f"=SUM({cA}{rr}:{cD4}{rr})", None, None, "0.0")
        put(Q, f"M{rr}", f"=SUM({cE}{rr}:{cG}{rr})", None, None, "0.0")
        put(Q, f"N{rr}", f"=SUM({cD4}{rr}:{cG}{rr})", None, None, "0.0")
        put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "0.0")
    if k in Q4G:
        put(Q, f"O{rr}", f"={cD4}{rr}*(1+{I(Q4G[k])})", None, None, "0.0")
    tag = FN.QTAG.get(k, "Derived" if k in ("comm", "nonop") else "Verified")
    put(Q, f"Q{rr}", tag)
    put(Q, f"R{rr}", FN.QSRC.get(k, FN.SRC_Q) if k in FN.QDATA else "由上列 Derived")
    if tag == "Interested-party": put(Q, f"S{rr}", FN.QINC.get(k, ""))
R_ = QROW
put(Q, f"O{R_['talkbiz']}", f"=O{R_['ads']}+O{R_['comm']}", None, None, "0.0")
put(Q, f"O{R_['platform']}", f"=O{R_['talkbiz']}+O{R_['pothers']}", None, None, "0.0")
put(Q, f"O{R_['content']}", f"=O{R_['music']}+O{R_['story']}+O{R_['media']}", None, None, "0.0")
put(Q, f"O{R_['rev']}", f"=O{R_['platform']}+O{R_['content']}", None, None, "0.0")
put(Q, f"O{R_['oi']}", f"={I('m_oi')}*O{R_['rev']}", None, None, "0.0")
put(Q, f"O{R_['cogs']}", f"={I('cogs_pct')}*O{R_['rev']}", None, None, "0.0")
put(Q, f"O{R_['nonop']}", f"=({I('eqm_inc')}+{I('fin_inc')})/4", None, None, "0.0")
put(Q, f"O{R_['pbt']}", f"=O{R_['oi']}+O{R_['nonop']}", None, None, "0.0")
put(Q, f"O{R_['tax']}", f"=O{R_['pbt']}*{I('tax')}", None, None, "0.0")
put(Q, f"O{R_['ni_c']}", f"=O{R_['pbt']}-O{R_['tax']}", None, None, "0.0")
put(Q, f"P{R_['ni_c']}", f"=M{R_['ni_c']}+O{R_['ni_c']}", None, None, "0.0")
for k in ("labor", "outs", "mkt", "da", "finop", "misc", "opex", "onoi", "onoe", "fininc", "finexp", "eqm", "ni_d", "ni", "ni_p", "ni_nci", "oi_core", "oi_sub", "oi_ai", "capex"):
    for c in "OP": Q[f"{c}{R_[k]}"].value = None
put(Q, f"L{R_['capex']}", None)
QSR = QROW["emp"] + 3
put(Q, f"A{QSR}", "單點事實（facts_kakao.py 的 SINGLE；數值＝D 欄）", BOLD)
for j, h in enumerate(["鍵", "指標", "單位", "數值", "期間／日期", "口徑", "標記", "出處", "來源誘因"]):
    put(Q, f"{L(j+1)}{QSR+1}", h, BOLD, HDR)
QS1 = {}
rr = QSR + 2
for k, (m_, v, u, p, b, s_, t, inc) in FN.SINGLE.items():
    QS1[k] = rr
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", m_); put(Q, f"C{rr}", u); put(Q, f"D{rr}", v, BLUE); put(Q, f"E{rr}", p); put(Q, f"F{rr}", b); put(Q, f"G{rr}", t); put(Q, f"H{rr}", s_); put(Q, f"I{rr}", inc)
    rr += 1
put(Q, f"A{rr+1}", "未找到清單（不估計）", BOLD)
for i_, nf in enumerate(FN.NOTFOUND):
    put(Q, f"A{rr+2+i_}", f"未找到：{nf}")
Q.column_dimensions["B"].width = 50

HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2021–FY2025；原報／IR 彙編口徑，含 Kakao Games 與 Healthcare，與 Q 頁持續營業重編口徑不連續）", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "十億韓元")
    for j, v in enumerate(vals):
        if v is not None: put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0.0")
    put(HS, f"H{rr}", "Verified（FY2023 營業利益為 Derived：媒體第二來源）"); put(HS, f"I{rr}", FN.YSRC[k])
    rr += 1
HS.column_dimensions["A"].width = 60

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（十億韓元；三情境 A／B／C；FY2023A–FY2025A 實績，FY2026E＝9M26 實績＋Q4 預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組（原型 A，按廣告計價）：Talk Biz 廣告與訂閱中 AI 暴露部分＝KakaoTalk 開啟次數 x（1 − 外部分流）x 每次開啟營收 x（1 + AI 回答占比 x（R − 1））；每次開啟營收＝廣告負載 x 點擊率 x 每次點擊價格。AI 淨效果＝增量（Q・s・(R−1)・u）− 侵蝕（−λ・Q・u）− 推論成本（Q・s・token・單價・匯率）。損益平衡 R*＝1 + 推論成本 ÷ 單位營收。官方分部＝Platform（Talk Biz［廣告與訂閱、商務］、Platform Others）與 Content（Music、Story、Media）；分部營業利益未揭露，營業利益以合併近四季利益率持平計。FY2023A–FY2024A 為原報口徑（含已停業單位），FY2025A 起為持續營業重編口徑，兩者不連續；該兩年只列營收與營業利益。", None)
HRW = 4
put(PL, f"A{HRW}", "項目", BOLD, HDR); put(PL, f"B{HRW}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HRW}", y, BOLD, HDR)
TR, SR_, CR = 5, 6, 7
put(PL, f"A{TR}", "年度序號 t（FY2026＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{SR_}", "AI 爬升比例（FY2026＝0，FY2032＝1）"); put(PL, f"B{SR_}", "比例")
put(PL, f"A{CR}", "成長率收斂比例（FY2027＝0，FY2032＝1）"); put(PL, f"B{CR}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 3)
    put(PL, f"{CL[j]}{SR_}", f"=MAX(0,{CL[j]}{TR})/6", None, None, "0.000")
    put(PL, f"{CL[j]}{CR}", f"=MAX(0,{CL[j]}{TR}-1)/5", None, None, "0.000")


def path(a, b, col):
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${CR})"


BLOCK = ["q", "lam", "sh", "reff", "al", "ctr", "cpc", "u", "base", "ero", "inc", "ads_exp", "chk_id", "oth_ads", "ads", "comm", "tbiz", "pot", "plat", "mus", "sto", "med", "cont", "rev",
         "chk_tb", "chk_seg", "inf", "ai_net", "rstar", "dinc", "dinf", "ai_oi", "oi", "om", "cogs", "gp", "opx", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {"q": ("KakaoTalk 年開啟次數 Q（總，未扣外部分流）", "十億次"), "lam": ("外部 AI 分流占比 λ", "%"), "sh": ("AI 回答占開啟次數比例 s", "%"), "reff": ("AI 回答開啟的每次開啟營收相對值 R（含聯動與路由）", "倍"),
         "al": ("每次開啟廣告曝光數（廣告負載）", "個"), "ctr": ("廣告點擊率 CTR", "%"), "cpc": ("每次點擊價格 CPC（校準年由營收反推）", "韓元"), "u": ("每次開啟營收 u＝廣告負載 x CTR x CPC", "韓元"),
         "base": ("基礎營收 Q・u（無 AI 差異、無侵蝕）", "十億韓元"), "ero": ("AI 侵蝕：外部 AI 分流損失 −λ・Q・u", "十億韓元"), "inc": ("AI 增量：(1−λ)・Q・u・s・(R−1)", "十億韓元"),
         "ads_exp": ("AI 暴露廣告（聊天入口展示廣告等）", "十億韓元"), "chk_id": ("檢查：AI 暴露廣告 − Q(1−λ)u(1+s(R−1))", "十億韓元"), "oth_ads": ("其他廣告與訂閱（非 AI 暴露）", "十億韓元"),
         "ads": ("廣告與訂閱（Ads & Subscription）", "十億韓元"), "comm": ("商務（Commerce）", "十億韓元"), "tbiz": ("Talk Biz", "十億韓元"), "pot": ("Platform Others", "十億韓元"),
         "plat": ("Platform", "十億韓元"), "mus": ("Music", "十億韓元"), "sto": ("Story", "十億韓元"), "med": ("Media", "十億韓元"), "cont": ("Content", "十億韓元"), "rev": ("合併營收", "十億韓元"),
         "chk_tb": ("檢查：子線合計 − 分部（廣告＋商務 − Talk Biz）", "十億韓元"), "chk_seg": ("檢查：分部合計 − 合併營收", "十億韓元"),
         "inf": ("推論成本（Kakao AI 自用，讀 Tokenomics 全成本）", "十億韓元"), "ai_net": ("AI 淨效果（營收層：增量 + 侵蝕 − 推論成本；不含既有 AI 分部虧損）", "十億韓元"), "rstar": ("損益平衡 R*（增量剛好抵推論成本）", "倍"),
         "dinc": ("AI 增量相對 FY2026 校準年", "十億韓元"), "dinf": ("推論成本相對 FY2026 校準年", "十億韓元"),
         "ai_oi": ("AI 淨效果（營業利益層，相對 FY2026：增量 x 邊際 + 侵蝕 x 邊際 − 推論成本；不含既有 AI 分部虧損）", "十億韓元"),
         "oi": ("營業利益", "十億韓元"), "om": ("營業利益率", "%"), "cogs": ("營業成本（Cost of Revenue，含推論成本增量）", "十億韓元"),
         "gp": ("毛利（營收 − 營業成本）", "十億韓元"), "opx": ("營業費用（殘差＝毛利 − 營業利益）", "十億韓元"), "nonop": ("營業外淨額", "十億韓元"), "pbt": ("稅前利益（持續營業）", "十億韓元"), "tax": ("所得稅", "十億韓元"),
         "ni": ("稅後淨利（持續營業，合計；歸屬母公司拆分未入模型）", "十億韓元"), "eps": ("EPS（持續營業合計淨利 ÷ 完全稀釋股數，韓元）", "韓元")}
PCT = {"lam", "sh", "ctr", "om"}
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
QP = lambda k: f"Q!$P${QROW[k]}"
QLc = lambda k: f"Q!$L${QROW[k]}"
tokx = f"({I('tok_base')}*{I('tok_mult')})"
pidx = f"MIN(3,MAX(1,{I('ptok_idx')}))"
pbase = f"CHOOSE({pidx},{I('p1')},{I('p2')},{I('p3')})"
peff = f"((1-{I('route')})*{pbase}+{I('route')}*{I('p1')})"
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        if j < 2:
            hc = "E" if j == 0 else "F"
            f["rev"] = f"=Hist!{hc}{HR_['y_rev']}"; f["oi"] = f"=Hist!{hc}{HR_['y_oi']}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        elif j == 2:
            f["rev"] = f"={QLc('rev')}"; f["oi"] = f"={QLc('oi')}"; f["cogs"] = f"={QLc('cogs')}"; f["nonop"] = f"={QLc('nonop')}"; f["tax"] = f"={QLc('tax')}"
            f["tbiz"] = f"={QLc('talkbiz')}"; f["pot"] = f"={QLc('pothers')}"; f["plat"] = f"={QLc('platform')}"
            f["mus"] = f"={QLc('music')}"; f["sto"] = f"={QLc('story')}"; f["med"] = f"={QLc('media')}"; f["cont"] = f"={QLc('content')}"
            f["chk_seg"] = f"={c}{R['plat']}+{c}{R['cont']}-{c}{R['rev']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        else:
            first = j == 3
            f["q"] = f"={I('q0')}" if first else f"={p}{R['q']}*(1+{I('gq')})"
            f["lam"] = 0 if first else f"={scn(s,'lam')}*{c}${SR_}"
            f["sh"] = f"={I('s26')}+({scn(s,'sai')}-{I('s26')})*{c}${SR_}"
            f["reff"] = f"={scn(s,'rai')}+{I('r_link')}*MAX(0,{pidx}-2)-{I('route_pen')}*{I('route')}"
            if first:
                f["ads_exp"] = f"={I('sigma')}*{QP('ads')}"
                f["u"] = f"={c}{R['ads_exp']}/({c}{R['q']}*(1+{c}{R['sh']}*({c}{R['reff']}-1)))"
                f["al"] = f"={I('al0')}"; f["ctr"] = f"={I('ctr0')}"; f["cpc"] = f"={c}{R['u']}/({c}{R['al']}*{c}{R['ctr']})"
                f["oth_ads"] = f"=(1-{I('sigma')})*{QP('ads')}"
                f["ads"] = f"={QP('ads')}"; f["comm"] = f"={QP('comm')}"; f["tbiz"] = f"={QP('talkbiz')}"; f["pot"] = f"={QP('pothers')}"; f["plat"] = f"={QP('platform')}"
                f["mus"] = f"={QP('music')}"; f["sto"] = f"={QP('story')}"; f["med"] = f"={QP('media')}"; f["cont"] = f"={QP('content')}"; f["rev"] = f"={QP('rev')}"
                f["dinc"] = 0; f["dinf"] = 0
                f["oi"] = f"={QP('oi')}"; f["cogs"] = f"={QP('cogs')}"; f["nonop"] = f"={QP('nonop')}"; f["tax"] = f"={QP('tax')}"
            else:
                f["al"] = f"={p}{R['al']}*(1+{I('al_g')})"; f["ctr"] = f"={p}{R['ctr']}*(1+{I('ctr_g')})"; f["cpc"] = f"={p}{R['cpc']}*(1+{I('cpc_g')})"
                f["u"] = f"={c}{R['al']}*{c}{R['ctr']}*{c}{R['cpc']}"
                f["ads_exp"] = f"={c}{R['base']}+{c}{R['ero']}+{c}{R['inc']}"
                f["oth_ads"] = f"={p}{R['oth_ads']}*(1+{path('oa27','oa32',c)})"
                f["ads"] = f"={c}{R['ads_exp']}+{c}{R['oth_ads']}"
                f["comm"] = f"={p}{R['comm']}*(1+{path('com27','com32',c)}+{scn(s,'gcom')})"
                f["tbiz"] = f"={c}{R['ads']}+{c}{R['comm']}"
                f["pot"] = f"={p}{R['pot']}*(1+{path('po27','po32',c)})"
                f["plat"] = f"={c}{R['tbiz']}+{c}{R['pot']}"
                f["mus"] = f"={p}{R['mus']}*(1+{path('mus27','mus32',c)})"; f["sto"] = f"={p}{R['sto']}*(1+{path('sto27','sto32',c)})"; f["med"] = f"={p}{R['med']}*(1+{path('med27','med32',c)})"
                f["cont"] = f"={c}{R['mus']}+{c}{R['sto']}+{c}{R['med']}"
                f["rev"] = f"={c}{R['plat']}+{c}{R['cont']}"
                f["dinc"] = f"={c}{R['inc']}-$F{R['inc']}"; f["dinf"] = f"={c}{R['inf']}-$F{R['inf']}"
                f["oi"] = f"=({I('m_oi')}+{I('m_drift')}*{c}${CR})*({c}{R['rev']}-{c}{R['dinc']}-{c}{R['ero']})+{I('m_inc')}*{c}{R['dinc']}+{I('m_lost')}*{c}{R['ero']}-{c}{R['dinf']}-{I('ai_loss_g')}*{I('ai_loss0')}"
                f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}+{c}{R['dinf']}"
                f["nonop"] = f"={I('eqm_inc')}+{I('fin_inc')}"
                f["tax"] = f"={c}{R['pbt']}*{I('tax')}"
            f["base"] = f"={c}{R['q']}*{c}{R['u']}"
            f["ero"] = f"=-{c}{R['lam']}*{c}{R['base']}"
            f["inc"] = f"=(1-{c}{R['lam']})*{c}{R['base']}*{c}{R['sh']}*({c}{R['reff']}-1)"
            f["chk_id"] = f"={c}{R['ads_exp']}-{c}{R['q']}*(1-{c}{R['lam']})*{c}{R['u']}*(1+{c}{R['sh']}*({c}{R['reff']}-1))"
            f["chk_tb"] = f"={c}{R['ads']}+{c}{R['comm']}-{c}{R['tbiz']}"
            f["chk_seg"] = f"={c}{R['plat']}+{c}{R['cont']}-{c}{R['rev']}"
            f["inf"] = f"={c}{R['q']}*(1-{c}{R['lam']})*{c}{R['sh']}*{tokx}*{peff}*{I('fx')}/1000000"
            f["ai_net"] = f"={c}{R['inc']}+{c}{R['ero']}-{c}{R['inf']}"
            f["rstar"] = f"=IF({c}{R['sh']}*{c}{R['base']}*(1-{c}{R['lam']})=0,0,1+{c}{R['inf']}/({c}{R['sh']}*{c}{R['base']}*(1-{c}{R['lam']})))"
            f["ai_oi"] = f"={I('m_inc')}*{c}{R['dinc']}+{I('m_lost')}*{c}{R['ero']}-{c}{R['dinf']}"
            f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["eps"] = f"={c}{R['ni']}*1000/{I('sh_val')}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.000" if k in ("reff", "rstar", "al", "u") else ("#,##0" if k in ("eps", "cpc") else "#,##0.0"))

# 標準損益表（情境 B）
row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；K-IFRS 合併，十億韓元，EPS 韓元）", BOLD, HDR)
row += 1
put(PL, f"A{row}", "項目", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{row}", y, BOLD, HDR)
STDH = row
row += 1
RB = PR["B"]
IX = {}
g2 = lambda ref: (lambda c, j: (ref(c) if j >= 2 else None))
std_def = [("rev", "營收", "十億韓元", lambda c, j: f"={c}{RB['rev']}"), ("yoy", "營收年增率", "%", lambda c, j: (f"={c}{{rev}}/{CL[j-1]}{{rev}}-1" if j > 0 else None)),
           ("cogs", "營業成本（COGS）", "十億韓元", g2(lambda c: f"={c}{RB['cogs']}")), ("gp", "毛利", "十億韓元", g2(lambda c: f"={c}{RB['gp']}")), ("gm", "毛利率", "%", g2(lambda c: f"={c}{{gp}}/{c}{{rev}}")),
           ("opx", "營業費用", "十億韓元", g2(lambda c: f"={c}{RB['opx']}")), ("oi", "營業利益", "十億韓元", lambda c, j: f"={c}{RB['oi']}"), ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額）", "十億韓元", g2(lambda c: f"={c}{RB['nonop']}")), ("pti", "稅前利益", "十億韓元", g2(lambda c: f"={c}{RB['pbt']}")), ("tax", "所得稅", "十億韓元", g2(lambda c: f"={c}{RB['tax']}")),
           ("ni", "稅後淨利（持續營業，合計）", "十億韓元", g2(lambda c: f"={c}{RB['ni']}")), ("nm", "淨利率", "%", g2(lambda c: f"={c}{{ni}}/{c}{{rev}}")),
           ("eps", "EPS（持續營業合計淨利 ÷ 完全稀釋股數；FY2023A–FY2025A 未入模型）", "韓元", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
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
        cell.number_format = "0.0%" if unit == "%" else ("#,##0" if k == "eps" else "#,##0.0")
put(PL, f"A{row}", "比率（表尾）", BOLD)
row += 1
RID = {}
for k, lab in (("r_rev", "營收年增率"), ("r_gm", "毛利率"), ("r_opm", "營業利益率"), ("r_nm", "淨利率"), ("r_niy", "淨利年增率")):
    RID[k] = row
    put(PL, f"A{row}", lab); put(PL, f"B{row}", "%")
    for j in range(10):
        c = CL[j]
        v = {"r_rev": (f"={c}{IX['rev']}/{CL[j-1]}{IX['rev']}-1" if j else None), "r_gm": (f"={c}{IX['gm']}" if j >= 2 else None), "r_opm": f"={c}{IX['opm']}", "r_nm": (f"={c}{IX['nm']}" if j >= 2 else None),
             "r_niy": (f"={c}{IX['ni']}/{CL[j-1]}{IX['ni']}-1" if j >= 3 else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：K-IFRS（GAAP 口徑，非 Non-GAAP 調整後），持續營業。營業成本取公司損益表 Cost of Revenue，營業費用為殘差（人事、委外、行銷、折舊攤銷等）；FY2023A–FY2024A 為原報口徑（含已停業的 Kakao Games、Healthcare），只列營收與營業利益；FY2025A 起為持續營業重編口徑（營收 7,669.5 對原報 8,099），兩者不連續。FY2026E＝9M26 實績＋Q4 預測。預測期營業外淨額＝權益法收益＋淨財務收益；停業單位損益、歸屬母公司拆分未入模型，EPS 以持續營業合計淨利計（偏高：未扣非控制權益淨利）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額＝分部合計 − 合併營收，十億韓元）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[2:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：AI 恆等式（AI 暴露廣告）差額（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_id']})" for c in CL[3:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：子線合計 − 分部（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_tb']})" for c in CL[3:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 租賃現金支出 − 營運資金增加；股票薪酬不加回，加回讀數見 Recon）", BOLD)
put(DC, "A2", "金額十億韓元。期中折現；FY2026 只計評價日（2026-09-30）之後的 Q4 stub（占比＝評價日至年底天數 ÷ 365）。折舊攤銷（含使用權資產）隨前期（資本支出＋租賃）滾動：D&A(t)＝D&A(t−1)＋((資本支出＋租賃)(t−1)−D&A(t−1))÷折舊年限；FY2026 起點＝近四季折舊攤銷。租賃處理：lease_on＝0（基準）租賃現金支出自 FCFF 扣除、租賃負債不扣；lease_on＝1 不扣現金支出、橋接扣租賃負債。", None)
put(DC, "A4", "項目", BOLD, HDR); put(DC, "B4", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(DC, f"{CL[j]}4", y, BOLD, HDR)
put(DC, "A5", "期間占比（FY2026＝評價日至年底；其餘 1）")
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
    for k, lab in (("oi", "營業利益（EBIT；不含權益法損益）"), ("nopat", "NOPAT＝EBIT ×（1 − 稅率）"), ("da", "＋折舊攤銷"), ("cx", "− 資本支出"), ("ls", "− 租賃現金支出（本金；營業租賃式時）"), ("li", "− 租賃利息（稅後；租賃負債 x 稅前負債成本，隨營收成長；營業租賃式時）"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("pv", "FCFF 現值（含 stub 占比）"), ("int", "稅後淨利息（借款 x 稅前負債成本 x (1 − 稅率)）"), ("div", "股利（每股股利 x 股數）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
        rows[k] = row
        put(DC, f"A{row}", lab)
        row += 1
    DR[s] = rows
    R = PR[s]
    for j in range(3, 10):
        c = CL[j]; p = CL[j - 1]
        put(DC, f"{c}{rows['oi']}", f"=PL!{c}{R['oi']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['nopat']}", f"={c}{rows['oi']}*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['da']}", f"={I('da0')}" if j == 3 else f"={p}{rows['da']}+(({p}{rows['cx']}+PL!{p}{R['rev']}*{I('lease_pct')})-{p}{rows['da']})/{I('life')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['rev']}*{I('capex_pct')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['ls']}", f"=PL!{c}{R['rev']}*{I('lease_pct')}*(1-{I('lease_on')})", None, None, "#,##0.0")
        # IFRS 16：營業利益已扣使用權資產折舊、未扣租賃利息；租賃負債不列債務時，利息要在預測期與終值都扣（規格 G6）
        put(DC, f"{c}{rows['li']}", f"={I('lease_liab')}*(Val!$B$KDROW)*(1-{I('tax')})*PL!{c}{R['rev']}/Q!$N${QROW['rev']}*(1-{I('lease_on')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['cx']}-{c}{rows['ls']}-{c}{rows['li']}-{c}{rows['wc']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$5*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*(Val!$B$KDROW)*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}*(1+{I('dps_g')})^{j-2}*{I('sh_out')}/1000", None, None, "#,##0.0")
        put(DC, f"{c}{rows['gap']}", f"={c}{rows['fcff']}-{c}{rows['int']}-{c}{rows['div']}", None, None, "#,##0.0")
    row += 1
DC.column_dimensions["A"].width = 60

CF = S["CF"]
put(CF, "A1", "CF — 收支關卡（個股模型原則第 10 節第 63 條）：FY2026–FY2030 五年 FCFF − 稅後利息 − 股利 合計；三情境並排，B 為基準", BOLD)
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub）；股利＝每股股利 x 流通股數；股票回購 1,500 億韓元（2026-11-05 決議）未入表。")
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
put(CF, f"A{rr}", "收支關卡 A／B／C（FY2026–FY2030 FCFF − 稅後利息 − 股利 合計，十億韓元）", BOLD)
for s, c in zip("ABC", "BCD"):
    put(CF, f"{c}{rr}", f"={c}{CFR['fcff']}-{c}{CFR['int']}-{c}{CFR['div']}", None, None, "#,##0.0")
CF.column_dimensions["A"].width = 70

# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
put(V, "A1", "Val — 目標價（股價基準日＋12 個月）＝DCF（情境加權）x 權重 ＋ Comparable（同業中位 P/S x 相對倍數 x TTM 營收，情境加權）x 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.0），評價日 2026-09-30，推到目標時點；Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），不再扣非控制權益；同業前瞻本益比未取得，本版無前瞻本益比對照列。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
r = 4
put(V, f"A{r}", "0.3 結論", BOLD); r += 1
for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k in ("tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "tier", "val_rating", "gate_val", "gate_chk", "rec"):
    VR[k] = r; r += 1
r += 1
put(V, f"A{r}", "0.2 折現率", BOLD); r += 1
for k, lab in (("rf", "無風險利率"), ("rf_flag", "無風險利率基準日 vs 現價基準日（相差超過 2 個交易日標逾期）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ke", "股權成本 ke"), ("kd", "稅前負債成本（無風險利率＋利差）"), ("kdat", "稅後負債成本"),
               ("emkt", "股權市值（十億韓元）"), ("dmkt", "借款（十億韓元）"), ("we", "股權權重"), ("wacc", "WACC"), ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝（FY2032 NOPAT − 稅後租賃利息）x (1 + g)"), ("tv", "永續價值＝NOPAT(FY2033) x (1 − g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV"), ("ncash", "＋淨現金（（現金 − 客戶與受限資金＋短期金融商品）x (1 − 折減) − 借款；2026-09-30）"), ("lease", "− 租賃負債（租賃處理切換為債務式時；基準 0）"), ("eqm", "＋持股價值（Kakao Bank 市價＋其他關聯企業帳面值＋有市場報價的金融資產）"),
               ("nci", "− 非控制權益（市值口徑估計）"), ("tpg", "− TPG 仲裁求償（基準 0，未判定）"), ("eqv", "股權價值"), ("shv", "每股價值（韓元，評價日）"), ("nonop_ps", "其中非營運資產每股（淨現金、權益法投資 − 非控制權益）"), ("dcf12", "DCF 情境價值推到 12 個月後（x (1+ke) − 股利）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 基本股數（G6，與 PS 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期；6 家，不做迴歸）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（歷史 PS 讀數）"), ("ttm_el", "目標日在 FY2027 內已過比例（TTM＝比例 x FY2027E ＋ (1 − 比例) x FY2026E）"),
               ("ntm_w", "NTM 中 FY2027E 權重 w＝(FY2027 年底 − 目標日) ÷ 365（只用於本公司現行本益比）"), ("rel", "相對倍數（歷史 PS 讀數，Derived）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["sh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("ttm_t", "目標時點 TTM 營收（十億韓元）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（十億韓元；市值型倍數，不再扣非控制權益）"), ("ps_ps", "主腿每股價值（韓元，目標時點；÷ 基本股數）＝Comparable 主腿")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", f"同業逐家：P/S（主腿；TTM 營收口徑，{PXD} 現價，資料日逐家標示）", BOLD); r += 1
VR["peh"] = r
for j, h in enumerate(["同業", "P/S（TTM）", "P/S 資料日", "與現價日相差", "P/S 逾期", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
PEERS = [("NAVER", "NAVER（035420）", "韓國搜尋與商務"), ("LYCORP", "LY Corporation（4689）", "日本"), ("GOOGL", "Alphabet（GOOGL）", "US GAAP"),
         ("META", "Meta（META）", "US GAAP"), ("PINS", "Pinterest（PINS）", "US GAAP"), ("CYBERAGENT", "CyberAgent（4751）", "日本廣告與遊戲")]
VR["peers"] = {}
for k, nm, note in PEERS:
    VR["peers"][k] = r
    put(V, f"A{r}", nm); put(V, f"B{r}", PSP["peers"][k]["ps"], BLUE, None, "0.00"); put(V, f"C{r}", datetime.date.fromisoformat(PSP["peers"][k]["d"]), None, None, "yyyy-mm-dd")
    put(V, f"D{r}", f'=NETWORKDAYS(MIN(C{r},{I("px_date")}),MAX(C{r},{I("px_date")}))-1')
    put(V, f"E{r}", f'=IF(C{r}<{I("px_date")},"逾期（資料日早於現價日）","")'); put(V, f"F{r}", note)
    r += 1
VR["peer_end"] = r - 1
r += 1
put(V, f"A{r}", "本公司現行倍數 vs 同業（G2 第 6 條，第 47 條）", BOLD); r += 1
for k, lab in (("own_pe", "本公司現行前瞻本益比（現價 ÷ 情境 B 的 NTM EPS，分母期間＝NTM；對照）"), ("own_ps", "本公司現行 P/S（現價 x 流通股 ÷ 近四季營收）"), ("own_ratio", "本公司現行 P/S ÷ 同業中位 P/S"), ("own_rerate", "隱含重估（Comparable 目標價 ÷ 現價 − 1）"),
               ("rm_geo", "歷史相對倍數基準 相對倍數（只用 PS 讀數：PSG 有效點 10 個，不足 12；Derived，歷史相對倍數資料庫）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x 成長比；有效點 10 個，不足 12，僅供參考）"),
               ("rm_g", "　成長比（本公司 ÷ 同業中位的 TTM 營收年增）"), ("rm_cg", "　本公司 TTM 營收年增（2026-06-30）"), ("rm_pg", "　同業中位 TTM 營收年增"), ("rm_div", "　兩讀數差異（相對）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "DCF 與 Comparable 落差分解（情境 B，每股，韓元，目標時點；G2 第 8 條、G12 第 3 條；全部公式）", BOLD); r += 1
for k, lab in (("gp_gap", "總落差＝Comparable − DCF（目標時點，情境 B）"),
               ("gp_sbc", "其中股票薪酬項＝DCF（股票薪酬加回）− DCF（標準）：P/S 主腿是股權口徑、不扣股票薪酬，標準 DCF 把它當費用"),
               ("gp_lev", "其中槓桿項＝−DCF 含的非營運資產（淨現金＋權益法投資，滾到目標時點）：DCF 股權價值加上它，P/S 主腿（股權口徑）不另加；非控制權益只在 DCF 扣，落在殘差"),
               ("gp_remult", "其中相對倍數重估＝（主腿倍數 − 本公司現行 P/S）x 目標時點 TTM 營收 ÷ 股數：相對倍數由現行值回到歷史相對倍數基準所隱含的重估"),
               ("gp_res", "其中其餘（殘差）＝總落差 − 上列三項：DCF 營運價值與同業現行倍數隱含營運價值之差（成長、利益率、折現率、終值假設的分歧，含 DCF 推到目標時點與股利的處理）；分不出來，不再拆"),
               ("gp_chk", "檢查：分項合計 − 落差"),
               ("gp_dcfmult", "DCF 隱含 P/S（DCF 目標時點股權價值 ÷ TTM 營收）"),
               ("gp_nonop", "備註：DCF 非營運資產每股（評價日，淨現金＋權益法投資，未扣非控制權益）"),
               ("gp_nonop_nci", "備註：同上扣非控制權益後（＝0.1 彙總的非營運資產每股；非控制權益只在 DCF 扣）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（分母＝情境 B 模型）"),
               ("gate_A", "收支合計 A（十億韓元，CF 頁）"), ("gate_B", "收支合計 B"), ("gate_C", "收支合計 C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（營業利益，相對 FY2026；不含既有 AI 分部虧損）FY2032E：A／B／C（十億韓元）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "AI 淨效果（營收層，增量 + 侵蝕 − 推論成本；不含既有 AI 分部虧損）FY2032E：A／B／C（十億韓元）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E 營業利益（不含既有 AI 分部虧損）：情境 A − 情境 C（十億韓元）"); r += 1

r += 1
put(V, f"A{r}", "兩種扣法並列（規格第 5 節第 2 條）：同業 P/S 法若照前版再扣一次非控制權益帳面值", BOLD); r += 1
for k, lab in (("alt_c", "並列對照：扣非控制權益的同業法每股（韓元）"), ("alt_tp", "並列對照：扣非控制權益的兩法平均（韓元）"), ("alt_up", "並列對照：扣非控制權益的上檔"), ("alt_rt", "並列對照：扣非控制權益的評等"), ("nonop_net", "並列對照：淨現金與持股扣掉少數股東與租賃負債後的淨額（十億韓元）"), ("nonop_pct", "並列對照：上列淨額占市值比例")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1

put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['rf_flag']}", f'=IF(ABS(NETWORKDAYS(MIN({I("rf_date")},{I("px_date")}),MAX({I("rf_date")},{I("px_date")}))-1)>2,"逾期","未逾期（取值日 '+RF['date']+'）")')
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"=B{VR['rf']}+{I('kd_sp')}", None, None, "0.00%")
put(V, f"B{VR['kdat']}", f"=B{VR['kd']}*(1-{I('tax')})", None, None, "0.00%")
put(V, f"B{VR['emkt']}", f"={I('px')}*{I('sh_val')}/1000", None, None, "#,##0")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}", None, None, "#,##0")
put(V, f"B{VR['we']}", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})", None, None, "0.0%")
put(V, f"B{VR['wacc']}", f"=B{VR['we']}*B{VR['ke']}+(1-B{VR['we']})*B{VR['kdat']}", None, None, "0.00%")
put(V, f"B{VR['ronic']}", f"=B{VR['wacc']}", None, None, "0.00%")
put(V, f"B{VR['g']}", f"={I('g_tv')}", None, None, "0.0%")
for j in range(3, 10):
    DC[f"{CL[j]}7"].value = DC[f"{CL[j]}7"].value.replace("WACCROW", str(VR["wacc"]))
    for s in "ABC":
        for k_ in ("int", "li"):
            c_ = DC[f"{CL[j]}{DR[s][k_]}"]
            c_.value = c_.value.replace("KDROW", str(VR["kd"]))
SCOL = {"A": "B", "B": "C", "C": "D"}
Tyrs = f"(({I('tp_date')}-{I('val_date')})/365)"
w_ntm = f"B{VR['ntm_w']}"
put(V, f"B{VR['ntm_w']}", f"=(DATE(2027,12,31)-{I('tp_date')})/365", None, None, "0.000")
put(V, f"B{VR['rel']}", f"={I('rel_adj')}", None, None, "0.00")
put(V, f"B{VR['ps_med']}", f"={I('ps_med_in')}", None, None, "0.00")
put(V, f"C{VR['ps_med']}", f"=MEDIAN(B{VR['peers']['NAVER']}:B{VR['peer_end']})", None, None, "0.00")
put(V, f"D{VR['ps_med']}", f'=IF(ABS(C{VR["ps_med"]}-B{VR["ps_med"]})<0.005,"核對：與同業表中位一致","核對：不一致（高案覆寫或表內更動）")')
put(V, f"B{VR['ps_x']}", f"=B{VR['ps_med']}*B{VR['rel']}", None, None, "0.000")
put(V, f"B{VR['ttm_el']}", f"=({I('tp_date')}-DATE(2026,12,31))/365", None, None, "0.000")
for s in "ABC":
    c = SCOL[s]; D_ = DR[s]; R = PR[s]
    put(V, f"{c}{VR['pvx']}", f"=SUM(DCF!{CL[3]}{D_['pv']}:{CL[9]}{D_['pv']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['nop33']}", f"=(DCF!{CL[9]}{D_['nopat']}-DCF!{CL[9]}{D_['li']})*(1+$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f"={c}{VR['pvtv']}/{c}{VR['ev']}", None, None, "0.0%")
    put(V, f"{c}{VR['ncash']}", f"=({I('cash0')}-{I('cash_cust')}+{I('sti')})*(1-{I('cash_hc')})-{I('debt0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['lease']}", f"=-{I('lease_on')}*{I('lease_liab')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqm']}", f"={I('eqm_val')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['nci']}", f"=-{I('nci_mv')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tpg']}", f"=-{I('tpg_claim')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{c}{VR['ncash']}+{c}{VR['lease']}+{c}{VR['eqm']}+{c}{VR['nci']}+{c}{VR['tpg']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['eqv']}*1000/{I('sh_val')}", None, None, "#,##0")
    put(V, f"{c}{VR['nonop_ps']}", f"=({c}{VR['ncash']}+{c}{VR['lease']}+{c}{VR['eqm']}+{c}{VR['nci']})*1000/{I('sh_val')}", None, None, "#,##0")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shv']}*(1+$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "#,##0")
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{CL[4]}{R['rev']}+(1-$B${VR['ttm_el']})*PL!{CL[3]}{R['rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}*(1-{I('mob_cut')})-{I('ps_nci_on')}*{I('nci_v')}", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}*1000/{I('sh_out')}", None, None, "#,##0")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "#,##0")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_oi']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
put(V, f"B{VR['gp_gap']}", f"=C{VR['ps_ps']}-C{VR['dcf12']}", None, None, "#,##0")
put(V, f"B{VR['gp_lev']}", f"=-(C{VR['ncash']}+C{VR['lease']}+C{VR['eqm']})*1000/{I('sh_val')}*(1+B{VR['ke']})^{Tyrs}", None, None, "#,##0")
put(V, f"B{VR['gp_remult']}", f"=(B{VR['ps_x']}-B{VR['own_ps']})*C{VR['ttm_t']}*1000/{I('sh_out')}", None, None, "#,##0")
put(V, f"B{VR['gp_dcfmult']}", f"=C{VR['dcf12']}*{I('sh_val')}/1000/C{VR['ttm_t']}", None, None, "0.00")
put(V, f"B{VR['gp_nonop']}", f"=(C{VR['ncash']}+C{VR['lease']}+C{VR['eqm']})*1000/{I('sh_val')}", None, None, "#,##0")
put(V, f"B{VR['gp_nonop_nci']}", f"=C{VR['nonop_ps']}", None, None, "#,##0")
put(V, f"B{VR['own_pe']}", f"={I('px')}/(({w_ntm}*PL!{CL[4]}{PR['B']['eps']})+(1-{w_ntm})*PL!{CL[5]}{PR['B']['eps']})", None, None, "0.0")
put(V, f"B{VR['own_ps']}", f"={I('px')}*{I('sh_out')}/1000/Q!N{QROW['rev']}", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
for k_, v_, f_ in (("rm_geo", RMG["geo_base"], "0.000"), ("rm_ps", RMG["ps_reading"], "0.000"), ("rm_psg", RMG["psg_reading"], "0.000"), ("rm_g", RMG["growth_ratio"]["value"], "0.000"),
                   ("rm_cg", RMG["growth_ratio"]["company_g"], "0.0%"), ("rm_pg", RMG["growth_ratio"]["peer_median_g"], "0.0%"), ("rm_div", RMG["divergence"], "0.0%")):
    put(V, f"B{VR[k_]}", v_ if v_ is not None else "不適用（PSG 有效點不足）", BLUE, None, f_)
put(V, f"B{VR['wsum']}", f"={I('tpw_A')}+{I('tpw_B')}+{I('tpw_C')}", None, None, "0%")
put(V, f"B{VR['per']}", f"=B{VR['tp']}/PL!{CL[4]}{PR['B']['eps']}", None, None, "0.0")
put(V, f"B{VR['tpdcf']}", f"={I('tpw_A')}*B{VR['dcf12']}+{I('tpw_B')}*C{VR['dcf12']}+{I('tpw_C')}*D{VR['dcf12']}", None, None, "#,##0")
put(V, f"B{VR['tpcomp']}", f"={I('tpw_A')}*B{VR['ps_ps']}+{I('tpw_B')}*C{VR['ps_ps']}+{I('tpw_C')}*D{VR['ps_ps']}", None, None, "#,##0")
put(V, f"B{VR['tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "#,##0")
put(V, f"B{VR['px']}", f"={I('px')}", None, None, "#,##0")
put(V, f"B{VR['alt_c']}", f"=B{VR['tpcomp']}-(1-{I('ps_nci_on')})*{I('nci_v')}*1000/{I('sh_out')}", None, None, "#,##0")
put(V, f"B{VR['alt_tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['alt_c']}", None, None, "#,##0")
put(V, f"B{VR['alt_up']}", f"=B{VR['alt_tp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['alt_rt']}", f'=IF(B{VR["alt_up"]}>0.5,"強力買進",IF(B{VR["alt_up"]}>0.25,"買進",IF(B{VR["alt_up"]}>=-0.25,"中立",IF(B{VR["alt_up"]}>=-0.5,"放空","強力放空"))))')
put(V, f"B{VR['nonop_net']}", f"=C{VR['ncash']}+C{VR['eqm']}+C{VR['nci']}-{I('lease_liab')}", None, None, "#,##0")
put(V, f"B{VR['nonop_pct']}", f"=B{VR['nonop_net']}/B{VR['emkt']}", None, None, "0.0%")
put(V, f"B{VR['cons']}", f"={I('cons_tp')}", None, None, "#,##0")
put(V, f"B{VR['up']}", f"=B{VR['tp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['upc']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['tier']}", f'=IF(B{VR["up"]}>0.5,"> +50%",IF(B{VR["up"]}>0.25,"+25% 至 +50%",IF(B{VR["up"]}>=-0.25,"−25% 至 +25%",IF(B{VR["up"]}>=-0.5,"−50% 至 −25%","< −50%"))))')
put(V, f"B{VR['val_rating']}", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
put(V, f"B{VR['gate_val']}", f"=B{VR['gate_B']}", None, None, "#,##0.0")
put(V, f"B{VR['gate_chk']}", f'=IF(B{VR["gate_val"]}>=0,"通過（FY2026–FY2030 FCFF 扣稅後利息與股利合計為正）","不通過（資金缺口，不得買進）")')
put(V, f"B{VR['rec']}", f'=IF(AND(B{VR["gate_val"]}<0,OR(B{VR["val_rating"]}="買進",B{VR["val_rating"]}="強力買進")),"收支不足",B{VR["val_rating"]})')
notes = {"tpdcf": "三情境 DCF 推到目標時點（扣期間股利），依權重 25／50／25 加權", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 基本股數；情境加權",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"{PXD} 收盤", "cons": "S&P Global 25 位分析師，2026-10-19，財報前；只作對照（Recon）",
         "up": "", "upc": "", "tier": "五級固定規則", "val_rating": "僅依上檔空間級距", "gate_val": "同 CF 頁收支關卡 B（FY2026–FY2030 FCFF − 稅後利息 − 股利）", "gate_chk": "先看收支再看估值（個股模型原則第 10 節第 63 條）；合計 ≥ 0 為通過", "rec": "收支關卡不通過且估值評等為買進以上時為收支不足"}
labs = {"tpdcf": "DCF 目標價（情境加權）", "tpcomp": "Comparable 目標價（P/S 主腿，情境加權）", "tp": "目標價（DCF 與 Comparable 加權）", "px": f"現價（{PXD} 收盤）", "cons": "市場共識目標價（財報前，對照）",
        "up": "上檔空間：加權目標價", "upc": "上檔空間：Comparable 目標價", "tier": "上檔空間級距", "val_rating": "估值評等（依加權目標價上檔空間）", "gate_val": "入不敷出判定用收支合計（十億韓元，FY2026–FY2030）", "gate_chk": "收支關卡判定", "rec": "投資建議"}
for k in labs:
    put(V, f"A{VR[k]}", labs[k]); put(V, f"E{VR[k]}", notes[k])
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 70; V.column_dimensions["D"].width = 40

# =====================================================================================
# RevDCF
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2028–FY2032 統一營業利益率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2028–FY2032 營業利益率為線性，故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2032 營業利益率線性變動。另列 Comparable 的隱含倍數與現價的對照。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（韓元）"), ("eqt", "現價隱含股權價值（十億韓元；以 ke 倒推 12 個月前＝現價）"), ("evr", "現價隱含企業價值 EV（扣淨現金與權益法投資，加非控制權益與租賃負債處理）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 營業利益率"), ("m0", "模型情境 B FY2028–FY2032 平均營業利益率"), ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（十億韓元）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "#,##0")
put(RV, f"B{RVR['eqt']}", f"=B{RVR['px']}*{I('sh_val')}/1000", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-(({I('cash0')}-{I('cash_cust')}+{I('sti')})*(1-{I('cash_hc')})-{I('debt0')})+{I('lease_on')}*{I('lease_liab')}-{I('eqm_val')}+{I('nci_mv')}+{I('tpg_claim')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RBd['rev']}*(1-{I('tax')})+DCF!{c}{DB['da']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['ls']}-DCF!{c}{DB['li']}-DCF!{c}{DB['wc']})*DCF!{c}$7")
    parts.append(f"(({m})*PL!{CL[9]}{RBd['rev']}*(1-{I('tax')})-DCF!{CL[9]}{DB['li']})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr("0"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr("1"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RBd['om']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['ps_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"=B{RVR['px']}*{I('sh_out')}/1000/Val!C{VR['ttm_t']}", None, None, "0.00")
put(RV, f"B{RVR['smod']}", f"=Val!B{VR['ps_x']}", None, None, "0.00")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RBd['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 營業利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型情境 B 平均 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 十億韓元，P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC, "A2", "公司指引：FY2026 營收成長 10% 以上、營業利益率 10%（基準年口徑未載明；Interested-party）。共識：S&P Global 經 StockAnalysis 2026-10-19（財報前，3Q26 於 11-05 發布；EPS 為 non-GAAP 口徑）；GAAP 營業利益與 EPS 共識未找到。共識口徑為分析師自訂，與本模型 K-IFRS 持續營業合計口徑不逐項相比。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "共識（財報前）", "差距（模型 ÷ 共識 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, mod, cons, note, fm in (("rev26", "合併營收", f"=PL!{CL[3]}{RBd['rev']}", sg("cons_rev26")[1], "共識為財報前；重編持續營業口徑是否已反映未核", "#,##0.0"),
                                    ("eps26", "EPS（韓元）", f"=PL!{CL[3]}{RBd['eps']}", sg("cons_eps26")[1], "模型 EPS 為持續營業合計淨利（含非控制權益）；共識為 non-GAAP", "#,##0"),
                                    ("rev27", "合併營收", f"=PL!{CL[4]}{RBd['rev']}", sg("cons_rev27")[1], "", "#,##0.0"),
                                    ("eps27", "EPS（韓元）", f"=PL!{CL[4]}{RBd['eps']}", sg("cons_eps27")[1], "同上", "#,##0")):
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2026E" if k.endswith("26") else "FY2027E")
    put(RC, f"C{r}", mod, None, None, fm); put(RC, f"D{r}", cons, BLUE, None, fm); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", note)
    r += 1
r += 1
RCR["gd"] = r
put(RC, f"A{r}", "公司指引對照（Interested-party，只作對照）", BOLD); r += 1
RCR["gd_rev_new"] = r
put(RC, f"A{r}", "FY2026E 營收年增（模型 ÷ FY2025 重編持續營業 − 1）"); put(RC, f"C{r}", f"=PL!{CL[3]}{RBd['rev']}/PL!{CL[2]}{RBd['rev']}-1", None, None, "0.0%"); put(RC, f"D{r}", sg("guid_rev")[1], BLUE, None, "0.0%"); put(RC, f"F{r}", "指引「10% 以上」；基準年口徑未載明，兩種口徑並列")
r += 1
RCR["gd_rev_old"] = r
put(RC, f"A{r}", "FY2026E 營收年增（模型 ÷ FY2025 原報 8,099 − 1；含已停業單位的舊基期）"); put(RC, f"C{r}", f"=PL!{CL[3]}{RBd['rev']}/Hist!G{HR_['y_rev']}-1", None, None, "0.0%"); put(RC, f"D{r}", sg("guid_rev")[1], BLUE, None, "0.0%"); put(RC, f"F{r}", "新舊口徑差距見 Q 頁說明")
r += 1
RCR["gd_opm"] = r
put(RC, f"A{r}", "FY2026E 營業利益率（模型）對指引 10%"); put(RC, f"C{r}", f"=PL!{CL[3]}{RBd['om']}", None, None, "0.0%"); put(RC, f"D{r}", sg("guid_opm")[1], BLUE, None, "0.0%"); put(RC, f"E{r}", f'=TEXT((C{r}-D{r})*100,"+0.0;-0.0")&" 個百分點"'); put(RC, f"F{r}", "E 欄為比率之差，單位個百分點（不是「模型 ÷ 共識 − 1」的相對差距）；9M26 實績已 11.7%，指引偏保守")
r += 2
RCR["h1"] = r
put(RC, f"A{r}", "9M26 實績占模型 FY2026E", BOLD); r += 1
RCR["h1v"] = r
put(RC, f"A{r}", "9M26 營收實績（十億韓元）"); put(RC, f"C{r}", f"=Q!M{QROW['rev']}", None, None, "#,##0.0"); put(RC, f"F{r}", "Q 頁（Verified）")
r += 1
put(RC, f"A{r}", "9M26 占模型 FY2026E 營收比例"); put(RC, f"C{r}", f"=C{RCR['h1v']}/C{RCR['rev26']}", None, None, "0.0%"); put(RC, f"F{r}", "9M 占比約 73% 至 75% 為合理；過高代表 Q4 預測偏低")
r += 2
RCR["tpc"] = r
put(RC, f"A{r}", "目標價對照（財報前，Interested-party，賣方預估）", BOLD); r += 1
for k in ("tp_kis", "cons_tp"):
    put(RC, f"A{r}", sg(k)[0]); put(RC, f"D{r}", sg(k)[1], BLUE, None, "#,##0"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "#,##0"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", sg(k)[4] + "；出處見 Q 頁單點事實與事實總帳")
    r += 1
r += 1
RCR["rv"] = r
put(RC, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC, f"C{r}", SOL["label"] if SOL else "待 sens_kakao.py 反解"); put(RC, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
r += 1
RCR["solve_val"] = r
put(RC, f"A{r}", "反解值（整本以 LibreOffice 重算，割線法）"); put(RC, f"C{r}", SOL["x"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"D{r}", SOL["base"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"E{r}", "=IF(D{0}=\"\",\"\",C{0}/D{0}-1)".format(r), None, None, "0.0%"); put(RC, f"F{r}", "C＝反解值、D＝基準、E＝相對基準")
r += 1
RCR["solve_chk"] = r
put(RC, f"A{r}", "反解後加權目標價（核對：應等於現價）"); put(RC, f"C{r}", SOL["tp"] if SOL else None, None, None, "#,##0"); put(RC, f"D{r}", f"=Val!B{VR['px']}", None, None, "#,##0"); put(RC, f"F{r}", "本列為重算靜態值，In 頁改動後須重跑敏感度與反解腳本")
r += 2
RCR["sbc"] = r
put(RC, f"A{r}", "DCF（股票薪酬加回）讀數（G4 第 2 條；只作對照，不進加權目標價；股票薪酬占營收比 Derived，五季平均年化）", BOLD); r += 1
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C", "說明"]):
    put(RC, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SB = {}
for k, lab in (("pv", "股票薪酬加回的明確期現值"), ("tv", "股票薪酬加回的永續價值現值"), ("eqv", "股權價值（加回後）"), ("shv", "每股價值（韓元，評價日）"), ("d12", "推到目標時點（韓元）")):
    SB[k] = r; put(RC, f"A{r}", lab); r += 1
for s_, c_ in zip("ABC", "BCD"):
    Rr, Dd = PR[s_], DR[s_]
    put(RC, f"{c_}{SB['pv']}", "=" + "+".join(f"{I('sbc_pct')}*PL!{CL[j]}{Rr['rev']}*DCF!{CL[j]}$5*DCF!{CL[j]}$7" for j in range(3, 10)), None, None, "#,##0.0")
    put(RC, f"{c_}{SB['tv']}", f"={I('sbc_pct')}*PL!{CL[9]}{Rr['rev']}*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(RC, f"{c_}{SB['eqv']}", f"=Val!{c_}{VR['eqv']}+{c_}{SB['pv']}+{c_}{SB['tv']}", None, None, "#,##0.0")
    put(RC, f"{c_}{SB['shv']}", f"={c_}{SB['eqv']}*1000/{I('sh_val')}", None, None, "#,##0")
    put(RC, f"{c_}{SB['d12']}", f"={c_}{SB['shv']}*(1+Val!$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "#,##0")
put(RC, f"E{SB['pv']}", "股票薪酬加回＝占營收比 x 營收，加到 FCFF；永續價值同比例")
RCR["sbc_tp"] = r
put(RC, f"A{r}", "DCF 目標價（股票薪酬加回，情境加權）"); put(RC, f"B{r}", f"={I('tpw_A')}*B{SB['d12']}+{I('tpw_B')}*C{SB['d12']}+{I('tpw_C')}*D{SB['d12']}", None, None, "#,##0"); put(RC, f"E{r}", "對照：標準 DCF 目標價見 Val 頁；不進加權目標價"); r += 1
RCR["sbc_tp2"] = r
put(RC, f"A{r}", "加權目標價（以加回後 DCF 代入，診斷對照）"); put(RC, f"B{r}", f"={I('w_dcf')}*B{RCR['sbc_tp']}+(1-{I('w_dcf')})*Val!B{VR['tpcomp']}", None, None, "#,##0"); put(RC, f"E{r}", "只作對照"); r += 2
RCR["gp_t"] = r
put(RC, f"A{r}", "落差分解中受股票薪酬影響的三項（Val 頁顯示用；股票薪酬加回只作對照，不進模型，故這三項在本頁計算）", BOLD); r += 1
RCR["gp_sbc"] = r
put(RC, f"A{r}", "股票薪酬項＝DCF（股票薪酬加回，情境 B，目標時點）− DCF（標準，情境 B）"); put(RC, f"B{r}", f"=C{SB['d12']}-Val!C{VR['dcf12']}", None, None, "#,##0"); put(RC, f"E{r}", "每股韓元；P/S 主腿是股權口徑、不扣股票薪酬"); r += 1
RCR["gp_res"] = r
put(RC, f"A{r}", "其餘（殘差）＝總落差 − 股票薪酬項 − 槓桿項 − 相對倍數重估"); put(RC, f"B{r}", f"=Val!B{VR['gp_gap']}-B{RCR['gp_sbc']}-Val!B{VR['gp_lev']}-Val!B{VR['gp_remult']}", None, None, "#,##0"); put(RC, f"E{r}", "分不出來的部分，不再拆"); r += 1
RCR["gp_chk"] = r
put(RC, f"A{r}", "檢查：標準 DCF ＋ 四項 − Comparable（應為 0）"); put(RC, f"B{r}", f"=Val!C{VR['dcf12']}+B{RCR['gp_sbc']}+Val!B{VR['gp_lev']}+Val!B{VR['gp_remult']}+B{RCR['gp_res']}-Val!C{VR['ps_ps']}", None, None, "0.000"); r += 2
put(V, f"B{VR['gp_sbc']}", f"=Recon!B{RCR['gp_sbc']}", None, None, "#,##0")
put(V, f"B{VR['gp_res']}", f"=Recon!B{RCR['gp_res']}", None, None, "#,##0")
put(V, f"B{VR['gp_chk']}", f"=Recon!B{RCR['gp_chk']}", None, None, "0.000")
put(RC, f"A{r}", "未找到：FY2021 營業利益與 FY2021–FY2024 年度分部、1Q25–2Q25 廣告與商務拆分、非控制權益組成、第二來源 β、GAAP 共識、3Q26 財報後共識、營運資金歷史（見研究包第 9 節）。")
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。聯動與組合案（G2 第 2 條）：單一成本側的高價案是上界，價格與成本聯動案、模型組合案另列。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，十億韓元）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_DEF = []
for row_ in IN_ROWS:
    if row_[0] == "#": continue
    k, lab, unit, lo, base, hi = row_[:6]
    if k in NAMES_SCN or k in SENS_SKIP or k in SENS_NOMODEL: continue
    for side, v in (("低", lo), ("高", hi)):
        if v is None or (not isinstance(base, str) and base == v): continue
        if isinstance(v, str): continue
        ex = "（上界：只動成本一邊）" if k == "ptok_idx" and side == "高" else ""
        SENS_DEF.append((k, side, {k: v}, lab + ex, f"基準 → {v}"))
SENS_DEF.append(("ptok_idx,r_link", "高", {"ptok_idx": 3, "r_link": 0.08}, "價格與成本聯動：token 單價取市場價級距，同時 R 上調 0.08（高價模型換得較高變現）", "ptok_idx＝3；r_link＝0.08"))
SENS_DEF.append(("route", "高", {"route": 0.5}, "模型組合：50% 開啟路由到低價模型（品質代價 R 下修依 In 頁基準）", "route＝0.5"))
SENS_DEF.append(("route,route_pen", "高", {"route": 0.5, "route_pen": 0.20}, "模型組合：50% 路由到低價模型，品質代價加重（R 全數下修 0.20）", "route＝0.5；route_pen＝0.20"))
SENS_DEF.append(("route,route_pen", "低", {"route": 0.5, "route_pen": 0.05}, "模型組合：50% 路由到低價模型，品質代價輕微（R 全數下修 0.05）", "route＝0.5；route_pen＝0.05"))
SENS_DEF.append(("nci_mv,cash_hc", "低", {"nci_mv": 5000, "cash_hc": 0.30}, "非控制權益取高案且現金折減 30%（兩個資產負債表保守項同時發生）", "nci_mv＝5,000；cash_hc＝30%"))
SENS_DEF.append(("nci_mv,cash_hc,m_oi", "低", {"nci_mv": 5000, "cash_hc": 0.30, "m_oi": 0.10}, "現金折減 30%、非控制權益取高案、營業利益率回到公司指引 10%", "nci_mv＝5,000；cash_hc＝30%；m_oi＝10%"))
SENS_DEF.append(("m_oi,guide", "低", {"m_oi": 0.10}, "營業利益率取公司 FY2026 指引 10%", "m_oi＝10%"))
SENS_DEF.append(("mob_cut,tpg_claim", "低", {"mob_cut": 0.094, "tpg_claim": 1500}, "Mobility 出表且 TPG 求償全額敗訴", "mob_cut＝9.4%；tpg_claim＝1,500"))
SENS_DEF.append(("eqm_val,old", "低", {"eqm_val": 866}, "持股改回前版算法（權益法收益 86.6 乘 10 倍）", "eqm_val＝866"))
r = 4
SE_ROWS = []
sj = (SENS or {}).get("cases", {})
for k, side, ov, lab, st in SENS_DEF:
    put(SE, f"A{r}", f"{lab}：{side}")
    put(SE, f"B{r}", st)
    put(SE, f"C{r}", side)
    cs = sj.get(f"{k}|{side}")
    if cs:
        put(SE, f"D{r}", cs["tp"], None, None, "#,##0"); put(SE, f"H{r}", cs["gate"], None, None, "#,##0.0"); put(SE, f"I{r}", cs["dcf"], None, None, "#,##0"); put(SE, f"J{r}", cs["rec"])
    put(SE, f"E{r}", f'=IF(D{r}="","",D{r}/$D$BASEROW-1)', None, None, "0.0%")
    put(SE, f"F{r}", k)
    put(SE, f"G{r}", "重算值（sens_kakao.py）" if cs else "未重算")
    SE_ROWS.append(r)
    r += 1
SE_END = r - 1
r += 1
SE_BASE = r
put(SE, f"A{r}", "基準加權目標價（韓元）"); put(SE, f"D{r}", f"=Val!B{VR['tp']}", None, None, "#,##0")
for rr_ in SE_ROWS:
    SE[f"E{rr_}"].value = SE[f"E{rr_}"].value.replace("BASEROW", str(SE_BASE))
r += 1
SE_STALE = r
put(SE, f"A{r}", "Sens 重跑時的基準加權目標價（韓元）"); put(SE, f"D{r}", (SENS or {}).get("base_tp"), None, None, "#,##0")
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
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_kakao.py）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
fp_val = sum(((i_ % 7) + 1) * row_[4] for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR)
BUILD_ID = "kakao-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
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
PPL = lambda k, j=9, s="B": f"PL!{CL[j]}{PR[s][k]}"
put(RD, "A1", f'="Kakao（035720）個股模型 v{VER}｜build_id "&Sens!D{SE_BID}&"｜資料截止日 "&TEXT({I("data_date")},"yyyy-mm-dd")&"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜評價日 "&TEXT({I("val_date")},"yyyy-mm-dd")&"｜目標時點 "&TEXT({I("tp_date")},"yyyy-mm-dd")&"（本版未預設投資觀點；Tokenomics 快照 {TKV}）"')
put(RD, "A2", f"v0.4 要點（{BUILDDATE.isoformat()}）：依 2026 年第 3 季報告書，現金扣除客戶信託與受限資金 2,739 十億韓元、加計短期金融商品 1,775；Dunamu 已於 2026 年 5 月全數出售，不再計入；其他關聯企業按帳面 733 計入；股數、稀釋與子公司持股改用原文。v0.3 要點（2026-12-24）：(1) 同業 P/S 法不再扣非控制權益，每股改除基本股數，兩種扣法並列於 Val 頁末；(2) Kakao Bank 與 Dunamu 持股由收益乘 10 倍（866 十億韓元）改按市價與交易價（約 3,447）；(3) 現金流折現扣的非控制權益改市值口徑估計（約 4,165，原帳面 3,180）；(4) 預測期與終值補扣租賃利息；(5) 新增 Kakao Mobility 出表與 TPG 求償兩個敏感度案，都不進基準；(6) 分割日更新為 2027-03-01。市場輸入：現價與匯率 {PXD} 收盤、韓國 10 年期國債 {RF['value']:.2%}（{RF['date']}，{RF['tag']}）、同業 P/S 同日現價口徑（{len(PSP['peers'])} 家，逾期 {PSP['n_stale']} 家）、歷史相對倍數方法 v2（基準 {REL_BASE:.3f}）。非控制權益比例中 Kakao Pay 54% 與 SM 59% 為估計，未取得原文。持續營業口徑：Kakao Games 與 Kakao Healthcare 已列停業單位，FY2025A 起為重編口徑。各版沿革見資料夾 README。")
put(RD, "A3", "命題：AI 進入 KakaoTalk 後，每次開啟的廣告營收變化＝AI 對話帶來的營收增量（AI 回答開啟的廣告負載、點擊率與價格相對值，扣除版面擠壓）減去外部 AI 分流造成的侵蝕，再減去自用推論成本；三情境檢驗淨效果的正負與大小。")
put(RD, "A4", f'="核心問題：FY2032E 的 AI 淨效果（營收層）三情境為 "&TEXT({Vv("ai_net")},"#,##0")&"／"&TEXT({Vv("ai_net","C")},"#,##0")&"／"&TEXT({Vv("ai_net","D")},"#,##0")&" 十億韓元（A／B／C），損益平衡 R* 在基準為 "&TEXT({PPL("rstar")},"0.00")&"（R 基準 "&TEXT({PPL("reff")},"0.00")&"）。"')
put(RD, "A5", f'="投資建議："&{Vv("rec")}&"（估值評等 "&{Vv("val_rating")}&"）；加權目標價 "&TEXT({Vv("tp")},"#,##0")&" 韓元，上檔空間 "&TEXT({Vv("up")},"+0.0%;-0.0%")&"，現價 "&TEXT({I("px")},"#,##0")&"（"&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤）；收支合計 "&TEXT({Vv("gate_B")},"#,##0")&" 十億韓元。"')
put(RD, "A6", f'="觀察一：目標價 "&TEXT({Vv("tp")},"#,##0")&"＝DCF "&TEXT({Vv("tpdcf")},"#,##0")&" x "&TEXT({I("w_dcf")},"0%")&"＋Comparable（P/S 主腿）"&TEXT({Vv("tpcomp")},"#,##0")&" x "&TEXT(1-{I("w_dcf")},"0%")&"；三情境 "&TEXT({Vv("t_A")},"#,##0")&"／"&TEXT({Vv("t_B")},"#,##0")&"／"&TEXT({Vv("t_C")},"#,##0")&"。若 P/S 主腿照前版再扣非控制權益，為 "&TEXT({Vv("alt_tp")},"#,##0")&"（"&TEXT({Vv("alt_up")},"+0.0%;-0.0%")&"，"&{Vv("alt_rt")}&"）。"')
put(RD, "A7", f'="觀察二：現價隱含 FY2028–FY2032 營業利益率 "&TEXT(RevDCF!B{RVR["m1"]},"0.0%")&"，模型為 "&TEXT(RevDCF!B{RVR["m0"]},"0.0%")&"；基準利益率持平於近四季 "&TEXT({I("m_oi")},"0.0%")&"（公司指引 FY2026 為 10%）。"')
put(RD, "A8", f'="觀察三：FY2032E 推論成本情境 B "&TEXT({PPL("inf")},"0.0")&" 十億韓元，占廣告與訂閱營收 "&TEXT({PPL("inf")}/{PPL("ads")},"0.00%")&"；對照 AI 內部分部近四季營業損失 222 十億韓元（Interested-party，含人事與研發），推論成本只是其中一小部分；三個單價級距差距小，主導的是 R 與分流。"')
put(RD, "A9", f'="觀察四：DCF 與 Comparable 落差 "&TEXT({Vv("gp_gap")},"#,##0")&" 韓元（Comparable − DCF，情境 B）＝股票薪酬項 "&TEXT(Recon!B{RCR["gp_sbc"]},"+#,##0;-#,##0")&"＋槓桿項（DCF 含淨現金與權益法投資、P/S 主腿不加） "&TEXT({Vv("gp_lev")},"+#,##0;-#,##0")&"＋相對倍數由現行回到歷史相對倍數基準的重估 "&TEXT({Vv("gp_remult")},"+#,##0;-#,##0")&"＋其餘（殘差）"&TEXT(Recon!B{RCR["gp_res"]},"+#,##0;-#,##0")&"；DCF 的非營運資產每股 "&TEXT({Vv("gp_nonop")},"#,##0")&"（評價日，未扣非控制權益）。"')
put(RD, "A10", f'="觀察五：FY2026E 營收 "&TEXT(Recon!C{RCR["rev26"]},"#,##0")&" 對財報前共識 "&TEXT(Recon!D{RCR["rev26"]},"#,##0")&" 為 "&TEXT(Recon!E{RCR["rev26"]},"+0.0%;-0.0%")&"；FY2027E 營收差 "&TEXT(Recon!E{RCR["rev27"]},"+0.0%;-0.0%")&"。"')
put(RD, "A11", f'="橫幅："&{Vv("rec")}&"；加權目標價 "&TEXT({Vv("tp")},"#,##0")&" 韓元（上檔空間 "&TEXT({Vv("up")},"+0.0%;-0.0%")&"，現價 "&TEXT({I("px")},"#,##0")&"）。AI 淨效果三情境分化；開啟次數與利益率路徑為 Assumed。"')
put(RD, "A12", f'="落差歸因（情境 B，每股，目標時點）：Comparable − DCF ＝ "&TEXT({Vv("gp_gap")},"+#,##0;-#,##0")&" 韓元＝股票薪酬項 "&TEXT(Recon!B{RCR["gp_sbc"]},"+#,##0;-#,##0")&"＋槓桿項（DCF 含淨現金與權益法投資、P/S 主腿不加） "&TEXT({Vv("gp_lev")},"+#,##0;-#,##0")&"＋相對倍數由現行回到歷史相對倍數基準的重估 "&TEXT({Vv("gp_remult")},"+#,##0;-#,##0")&"＋其餘（殘差）"&TEXT(Recon!B{RCR["gp_res"]},"+#,##0;-#,##0")&"（全部公式，合計為總落差）；DCF 隱含 P/S "&TEXT({Vv("gp_dcfmult")},"0.00")&" 倍，Comparable 主腿 P/S "&TEXT({Vv("ps_x")},"0.00")&" 倍（同業中位 "&TEXT({Vv("ps_med")},"0.00")&" x 相對倍數 "&TEXT({Vv("rel")},"0.00")&"）；本公司現行 P/S "&TEXT({Vv("own_ps")},"0.00")&" 倍，為同業中位的 "&TEXT({Vv("own_ratio")},"0.00")&" 倍。"')
put(RD, "A13", "情境分化依據：A／B／C 在三個 AI 驅動與商務成長分化——FY2032 AI 回答占開啟次數比例（A 6%／B 3%／C 3%）、AI 回答開啟的每次開啟營收相對值 R（1.5／1.04／0.7）、外部 AI 分流占比（0%／1%／4%）、商務年增加減（+2／0／−3 個百分點）。依據：公司只揭露 AI 服務月活 2026 年底目標 1,000 萬（Interested-party）與 AI 內部分部虧損（3Q26 −64，3Q25 −46），無互動數、token 量與 AI 廣告營收；R 的基準以 Naver 2Q26 簡報 CTR +30% 為類比（非 Kakao 證據）。分化幅度為判斷，不是觀測值。其他分部成長三情境相同。權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格的偏離：(1) 股數取 2026 年第 3 季報告書（2026-09-30），選擇權與可轉債都在價外，只計庫藏股獎酬；(2) 非控制權益取 3Q26 帳面值 3,180.2 十億韓元（只供對照），DCF 改扣市值口徑估計，P/S 主腿不扣；歸屬母公司淨利拆分與停業單位損益未入模型，EPS 以持續營業合計淨利計，高於母公司 EPS；(3) 比率參數（營業利益率、營業成本率）基準持平於近四季，改善只放敏感度（G2 第 3 條；G3 第 1 條）；分部營業利益未揭露，營業利益以合併計；營運資金歷史比率未找到，取 Assumed 3%（G3 第 2 條）；(4) 現金 8,187 十億韓元先扣客戶信託與受限資金 2,739、加短期金融商品 1,775，其餘子公司現金不折減，Sens 列 30% 折減；流動公允價值金融資產與非流動金融投資未計入；(5) 租賃：基準採營業租賃式（租賃現金支出以 3Q26 租賃負債流動部分 328.755 近似，自 FCFF 扣除，另扣稅後租賃利息，租賃負債不扣），lease_on＝1 為對照（3Q26 租賃負債 1,772.4＝328,755＋1,443,678 百萬韓元，Fact Sheet）；(6) Comparable 的同業有 6 家，不足 8 家不做迴歸；歷史相對倍數只用 PS 讀數（PSG 有效點 10 個，少於 12）；同業 P/S 6 家資料日均為現價日（逾期 0 家）；(7) 人的分割（Kakao X：Kakao AI；2026-12-08 再延後：臨時股東會 2027-02-12、分割日 2027-03-01、重新上市 2027-03-23，比例 61.13：38.87）未入模型：目標時點在分割之後，本模型目標價是分割前每股、兩家合計的價值，不能與分割後單一檔股價直接相比；方向未判斷（分割後兩家各自的市場估值與控股折價變化無證據）；1,500 億韓元庫藏股買回（2026-11-05 決議）約占市值 1.1%（150 十億 ÷ 13,888 十億），股數與期限未定、未入模型：以高於每股價值買回則每股價值微降、低於則微升，量級上限約 1.1% 乘價差；(8) 持股價值＝Kakao Bank 市價 x 27.18% ＋ 其他關聯企業帳面值；(9) 稅率 27.5%（2026 年起最高級距 25% 含地方稅，KPMG 與 EY 查證，Assumed）；(10) 現金組成「待查」：Kakao Pay 證券客戶資金、受限現金等未逐項取得，基準不折減。")
put(RD, "A15", "不適用：算力與 Wattonomics、Tokenomics 自用 AI 讀法 2（Kakao 的自用推論成本在命題模組，只讀 Tokenomics 全成本，標類比）；三層協調（Coord 頁、C0、兩個讀數）：非 Siliconomics 覆蓋；前瞻本益比 Comparable 與 SOTP（同業前瞻本益比未取得、分部營業利益未揭露）。")
put(RD, "A16", "已知限制：廣告曝光與點擊資料、AI 互動數與 token 量、分部營業利益、FY2021–FY2024 分部營收、1Q25–2Q25 廣告與商務拆分、非控制權益組成、第二來源 β、GAAP 共識均未找到（見 data/research_kakao.md 第 9 節）；FY2023A–FY2024A 為原報口徑（含已停業單位），與 FY2025A 起的持續營業口徑不連續。")
put(RD, "A17", f'="逾期標示（G2 第 10 條，與現價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 相差超過 2 個交易日者）：無風險利率 "&{Vv("rf_flag")}&"；同業 P/S 逾期 "&COUNTIF(Val!E{VR["peers"]["NAVER"]}:E{VR["peer_end"]},"逾期*")&" 家（同業 P/S 6 家資料日均為現價日）。逾期倍數若有，仍列入中位數，下次改版更新。"')
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "月活、每日開啟、廣告負載、點擊率、每次點擊價格、AI 回答占比、R、外部分流", "AI 暴露廣告（基礎＋侵蝕＋增量）", "分流↑→營收↓；R 高於 1 且占比↑→營收↑"),
       ("In→PL", "AI 回答占比、token 數、單價級距（Tokenomics）、匯率、路由比例", "推論成本", "用量或單價↑→成本↑，計入營業成本"),
       ("In→PL", "商務、Platform Others、Music、Story、Media 成長；商務情境加減", "各分部營收與合併營收", "成長率由 FY2027 起點線性收斂到 FY2032"),
       ("In→PL", "近四季營業利益率（Derived）、AI 邊際流入流出", "營業利益", "利益率持平，AI 影響只加減相對 FY2026 的增減"),
       ("PL→DCF", "營業利益、折舊（滾動）、資本支出、租賃、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−租賃−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業 P/S、相對倍數、持股市價、非控制權益", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A28", "市場資料日期、失效條件與風險登錄", BOLD)
put(RD, "A29", f"市場資料日期：現價與匯率 {PXD} 收盤（Yahoo Finance 日線，資料檔 closes_{FN.PX.DATE}.csv）；韓國 10 年期國債 {RF['value']:.2%}（{RF['date']}，Trading Economics，非官方收盤、單一來源，標記 {RF['tag']}）；同業 P/S（主腿）{PXD} 現價口徑，{len(PSP['peers'])} 家、資料日逾期 {PSP['n_stale']} 家；共識 2026-10-19（財報前）。")
put(RD, f"A30", f'="合理性關卡診斷（G3 第 3 條）：DCF 目標價 "&TEXT({Vv("tpdcf")},"#,##0")&" 為現價的 "&TEXT({Vv("tpdcf")}/{Vv("px")},"0.00")&" 倍（界線 0.25 至 4 倍："&IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")&"）；EV 為負："&IF({Vv("ev","C")}<0,"是","否")&"；評等 "&{Vv("val_rating")}&"（強力評等："&IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")&"）；FY2027 營收對財報前共識 "&TEXT(Recon!E{RCR["rev27"]},"+0.0%;-0.0%")&"（公司無年度營收指引金額，改對共識，界線 10%）；FY2026 營收成長 "&TEXT(Recon!C{RCR["gd_rev_new"]},"0.0%")&"（重編基期）／"&TEXT(Recon!C{RCR["gd_rev_old"]},"0.0%")&"（原報基期）對指引 10% 以上，營業利益率 "&TEXT(Recon!C{RCR["gd_opm"]},"0.0%")&" 對指引 10%。診斷：Comparable 主腿（P/S，"&TEXT({Vv("tpcomp")},"#,##0")&"）與 DCF（"&TEXT({Vv("tpdcf")},"#,##0")&"）的落差（情境 B "&TEXT({Vv("gp_gap")},"#,##0")&" 韓元）拆為：股票薪酬項 "&TEXT(Recon!B{RCR["gp_sbc"]},"+#,##0;-#,##0")&"、槓桿項 "&TEXT({Vv("gp_lev")},"+#,##0;-#,##0")&"（DCF 股權價值含淨現金與權益法投資每股 "&TEXT({Vv("gp_nonop")},"#,##0")&"，P/S 主腿為股權口徑不另加）、相對倍數重估 "&TEXT({Vv("gp_remult")},"+#,##0;-#,##0")&"、其餘 "&TEXT(Recon!B{RCR["gp_res"]},"+#,##0;-#,##0")&"；主腿 P/S "&TEXT({Vv("ps_x")},"0.00")&" 倍（同業中位 "&TEXT({Vv("ps_med")},"0.00")&" x 相對倍數 "&TEXT({Vv("rel")},"0.00")&"），DCF 隱含 P/S "&TEXT({Vv("gp_dcfmult")},"0.00")&" 倍；現金折減未入基準。結論：不是建模錯誤（恆等式與分部對帳為零），關卡未觸發時不需另做反證；主導變數見 Recon 頁反解。"')
put(RD, "A31", "(1) Talk Biz 廣告成長由 10% 以上降至個位數、或商務成長轉負：基準的成長路徑失效。(2) AI 內部分部虧損擴大（3Q26 −64 十億韓元）而無對應營收揭露：AI 單位經濟需重估。(3) 人的分割（Kakao X：Kakao AI，分割日 2027-03-01）完成，或 Kakao Bank、Kakao Pay 持股與合併範圍變動：非控制權益與權益法價值需重估。(4) 現金中客戶資金或受限比例揭露：淨現金需折減。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("TPG 國際仲裁（求償 1.5 兆韓元以上）", "只入 Sens", "2026-11-23 公告；公司全盤否認，結果與時程不明", "ICC 仲裁進度、是否提列準備"),
         ("外部 AI 取代聊天入口廣告", "是（情境外部分流）", "KakaoTalk 為通訊入口，月活 49.7 百萬、日開啟 50 次以上（Interested-party）", "Talk Biz 廣告年增、月活"),
         ("AI 對話壓縮廣告位", "是（R 與廣告負載相對值）", "CTR 相對值以 Naver 自揭為類比，非 Kakao 證據", "AI 服務廣告營收揭露"),
         ("推論成本", "是", "讀 Tokenomics 全成本；AI 內部分部虧損遠大於模型推論成本，其餘為人事與研發", "AI 分部損益、基礎設施費用"),
         ("子公司（Kakao Pay、Kakao Mobility）價值與合併範圍", "部分（持股按市價、非控制權益按市值估計；出表只入 Sens）", "Mobility 預計轉為關聯企業，待外部查核確認", "非控制權益、權益法損益"),
         ("利益率下行（行銷、AI 投入）", "否（基準持平，低案入 Sens）", "近四季利益率 11.6%，單季 3Q26 11.5%", "營業利益率、AI 分部損益")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A41", f'="歷史相對倍數（G4，PS 與 PSG）：相對倍數 基準＝PS 讀數 "&TEXT({Vv("rm_geo")},"0.00")&"（PSG 有效點 10 個，少於 12，PSG 讀數 "&TEXT({Vv("rm_psg")},"0.00")&" 僅供參考、不採，故不計兩讀數差）；Comparable 主腿為 P/S 口徑（G6），與 PS 相對值同口徑。本公司 TTM 營收年增 "&TEXT({Vv("rm_cg")},"0.0%")&" 對同業中位 "&TEXT({Vv("rm_pg")},"0.0%")&"（成長比 "&TEXT({Vv("rm_g")},"0.00")&"）。歷史資料修正（2026-11-30 主串，規格第 4 節 C）：先前讀到的「2025-12-31 TTM 營收 +37% 重編跳升使成長比失真」診斷是錯的，真正原因是資料商缺 2024Q4 單季營收，使 2025-03／06／09 三季 TTM 只加總 3 季、P/S 高估約 40%；已改以季度損益表單季營收加 Kakao 2025-02-13 新聞稿 2024Q4 連結營收 1 兆 9,591 億韓元自算四季 TTM，並補 2024-12-31 點，PS 讀數由 0.96 降為 "&TEXT({Vv("rm_geo")},"0.00")&"，成長比由 3.09 降為 "&TEXT({Vv("rm_g")},"0.00")&"。Sens 低／高案取 sens.low／sens.high（"&TEXT({RMG["sens"]["low"]},"0.00")&"／"&TEXT({RMG["sens"]["high"]},"0.00")&"）。"')
put(RD, "A42", f'="DCF（股票薪酬加回）對照：每股價值 "&TEXT(Recon!C{SB["shv"]},"#,##0")&" 韓元（情境 B），目標價 "&TEXT(Recon!B{RCR["sbc_tp"]},"#,##0")&" 韓元（情境加權），標準 DCF "&TEXT({Vv("tpdcf")},"#,##0")&"；股票薪酬占營收 "&TEXT({I("sbc_pct")},"0.00%")&"（五季平均年化，Derived）。只作對照，不進加權目標價。"')
put(RD, "A44", f"G6 口徑一致：歷史 PS 相對值已含利潤率差，不能再套前瞻本益比；Comparable 主腿因此為同業中位 P/S（{PXD} 現價口徑，資料日早於現價日者標逾期）乘相對倍數乘目標日 TTM 營收，不扣非控制權益（市值型倍數），除以基本股數。同業前瞻本益比未取得，無前瞻本益比對照列。敏感度：低案、高案（相對倍數 sens.low／sens.high）與「同業 P/S＝資料庫最近一季中位」案（G7）；只用 PSG 的案不適用（PSG 有效點 10 個，不足 12）。另加 Sens 案「AI 分部虧損隨 AI 月活擴大」（高案 +39%，Interested-party）；AI 淨效果各列不含既有 AI 分部虧損。")
put(RD, "A45", f'="G7 同業 P/S：中位數改取 {PXD} 現價口徑 "&TEXT({Vv("ps_med")},"0.00")&"（資料庫最近一季 {_dbq} 為 {_dbm:.2f}）；資料日早於現價日者於 Val 同業表標逾期（"&COUNTIF(Val!E{VR["peers"]["NAVER"]}:E{VR["peer_end"]},"逾期*")&" 家）。敏感度加一案：同業 P/S＝資料庫最近一季中位。"')
put(RD, "A40", f"工作表：README／In／Q／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{BUILDDATE:%Y%m%d}_Kakao個股模型_v{VER}.xlsx 與 .html。")
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_kakao.py → data/facts_kakao.csv、data/research_kakao.md"), ("Tokenomics 快照", f"data/tokenomics_snapshot_v22.6.json（{TKV}；import_tokenomics.py --check 通過）"),
                              ("官方資料", "Kakao IR Fact Sheet 3Q26、IR Presentation 3Q26、新聞稿（kakaocorp.com）；URL 見 facts_kakao.csv 出處欄"), ("現價與利率", f"software_ai/data/px/closes_{FN.PX.DATE}.csv（{PXD} 收盤）、software_ai/data/market_params_{FN.PX.DATE}.json"),
                              ("共識與同業", f"StockAnalysis／S&P Global（2026-10-19）；同業 P/S software_ai/data/relmult_hist/out/peer_ps_{FN.PX.DATE}_kakao.json；相對倍數 out/kakao.json")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"]}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
