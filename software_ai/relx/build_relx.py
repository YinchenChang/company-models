#!/usr/bin/env python3
"""RELX 個股模型 v0.3（垂直資訊樣板：專有資料訂閱 × 模型替代；以 thomsonreuters 為樣板；命題＋營收分部 → 損益表 → FCFF DCF＋Comparable）。
報表幣別英鎊（IFRS，12 月制，半年報＋季度營運更新）；現價為 NYSE ADR（1 ADR＝1 股）美元，以 FX_GBPUSD 換算，目標價以美元表示。
用法：python3 build_relx.py <raw.xlsx> [--sens data/sens_v03_20261229.json] [--kreq data/kreq_v03.json] [--rowmap rowmap.json] [--set 鍵=值 ...]
所有計算為活公式；輸入在 In 頁（藍字）。LibreOffice 重算後才有快取值。
"""
import csv, datetime, hashlib, importlib.util, json, os, sys
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

OUT = sys.argv[1]
SENS = sys.argv[sys.argv.index("--sens") + 1] if "--sens" in sys.argv else None
KREQ = sys.argv[sys.argv.index("--kreq") + 1] if "--kreq" in sys.argv else None
ROWMAP = sys.argv[sys.argv.index("--rowmap") + 1] if "--rowmap" in sys.argv else None
SETS = {}
for _i, _a in enumerate(sys.argv):
    if _a == "--set":
        _k, _v = sys.argv[_i + 1].split("=", 1)
        SETS[_k] = _v if "-" in _v[1:] else float(_v)   # 日期（YYYY-MM-DD）或數值；只供影響拆解與回復用
VER, VDATE = "0.3", "20261229"
_HERE = os.path.dirname(os.path.abspath(__file__)); _SA = os.path.dirname(_HERE)
RHD = os.path.join(_SA, "data", "relmult_hist")
# G14／G16：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）：現價與匯率與 rf（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）
_PXP = os.path.join(_SA, "data", "tools", "px.py")
_sp = importlib.util.spec_from_file_location("swai_px", _PXP); PX = importlib.util.module_from_spec(_sp); _sp.loader.exec_module(PX)
PXC, FXC, FXE = PX.close("RELX"), PX.fx("GBPUSD"), PX.fx("EURUSD")
PXD = datetime.date.fromisoformat(PXC["date"]); FXD = datetime.date.fromisoformat(FXC["date"])
PXS = PXD.isoformat(); PXF = "closes_%s.csv" % PX.DATE
MP_US = PX.rf("US")
try:                                   # market_params 有英國列時讀它（工作單 G16 第 2 節第 2 條）；沒有就失敗，不得靜默用寫死值（G16 核對 M3）
    MP = PX.rf("UK"); UK_SELF = False
except KeyError:
    sys.exit("建置失敗：software_ai/data/market_params_%s.json 沒有英國（UK）無風險利率列；請先由主線程補入該檔（value、date、source、tag），本程式不使用備援值。" % PX.DATE)
RFD = datetime.date.fromisoformat(MP["date"])
PPDATE = PX.DATE
PPF = "peer_ps_%s_relx.json" % PPDATE
_PPJ = json.load(open(os.path.join(RHD, "out", PPF), encoding="utf-8"))
PP = _PPJ["companies"]["relx"]["groups"]["all"]
PPD = _PPJ["as_of"]
_RMJ = json.load(open(os.path.join(RHD, "out", "relx.json"), encoding="utf-8"))
RM = _RMJ["groups"]["all"]; RM_METHOD = _RMJ["method_version"].split("（")[0]
PPCSV = list(csv.DictReader(open(os.path.join(RHD, "peer_ps.d", PPDATE, "relx.csv"), encoding="utf-8-sig")))
TK = json.load(open(os.path.join(_HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]


def blend(tier, i):  # Tokenomics v22.6：每次嘗試新鮮／快取／decode token 的混合價（US$/M token），workload 欄 C–G 的第 i 欄
    f, c, o = (TKI[f"IF_Price{x}_{tier}"]["values"] for x in ("Fresh", "Cached", "Out"))
    tf, tc, td = (TKI[k]["values"][i] for k in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec"))
    return (tf * f + tc * c + td * o) / (tf + tc + td)


PT_LO, PT_BASE, PT_HI = round(blend("Luna", 2), 4), round(blend("Sol", 2), 4), round(blend("Sol", 1), 4)
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"

# ---------------------------------------------------------------- 歷史資料（Python 常數；進 Q 頁，公式只引用 Q 頁）
D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
KFD = "RELX 官網 Key financial data 頁（2026-12-06 快取；五年表，2023、2024 已重編）"
R25 = "RELX 2025 年度業績新聞稿（2026-02-12）與簡報 2025-results-presentation.pdf；2025 年報財務報表（2026-02-19）note 2"
H126 = "RELX 2026 上半年業績新聞稿（2026-07-23；first-half-results-2026-pressrelease.pdf）與簡報 2026-first-half-presentation.pdf"
TU10 = "RELX 2026-10-22 交易更新（新聞稿與逐字稿）"
YR = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
SEGY = {  # 營收（£M）FY2021..FY2025；2023、2024 為重編後（Print & print-related 單列）；FY2021–FY2022 Print 含在 STM 與 Legal 內（官網表空白）
    "risk": (2474, 2909, 3224, 3336, 3485), "stm": (2649, 2909, 2581, 2624, 2714), "legal": (1587, 1782, 1655, 1718, 1806),
    "exh": (534, 953, 1115, 1239, 1186), "prt": (None, None, 586, 517, 399), "rev": (7244, 8553, 9161, 9434, 9590)}
SEGA = {  # 調整後營業利益（£M）；Print & print-related 與未分配成本：FY2023–FY2025 合併列（217＋(−11)＝206；185＋(−8)＝177；253＋(−12)＝241）
    "risk": (915, 1078, 1170, 1233, 1305), "stm": (1001, 1100, 940, 981, 1035), "legal": (326, 372, 360, 381, 415),
    "exh": (10, 162, 319, 398, 410), "prt": (None, None, 241, 206, 177), "unal": (-42, -29, None, None, None), "aop": (2210, 2683, 3030, 3199, 3342)}
# 半年（£M）：H1 2025（2026 上半年簡報比較欄）、H1 2026；H2 2025＝FY2025 − H1 2025（Derived）
H1_25 = {"risk": 1748, "stm": 1323, "legal": 900, "exh": 581, "prt": 189}; H1_26 = {"risk": 1810, "stm": 1370, "legal": 959, "exh": 575, "prt": 157}
A1_25 = {"risk": 660, "stm": 491, "legal": 188, "exh": 234, "prt": 79}; A1_26 = {"risk": 697, "stm": 519, "legal": 208, "exh": 226, "prt": 77}
SEGK = ("risk", "stm", "legal", "exh", "prt")
H2_25 = {k: SEGY[k][4] - H1_25[k] for k in SEGK}; A2_25 = {k: SEGA[k][4] - A1_25[k] for k in SEGK}
REV_H1_25, REV_H1_26 = 4741, 4871
AOP_H1_25, AOP_H1_26 = 1652, 1727
TTM_REV = {k: SEGY[k][4] - H1_25[k] + H1_26[k] for k in SEGK}; TTM_A = {k: SEGA[k][4] - A1_25[k] + A1_26[k] for k in SEGK}
MTTM = {k: TTM_A[k] / TTM_REV[k] for k in SEGK}; MH2 = {k: A2_25[k] / H2_25[k] for k in SEGK}
assert sum(H1_25.values()) == REV_H1_25 and sum(H1_26.values()) == REV_H1_26 and sum(A1_25.values()) == AOP_H1_25 and sum(A1_26.values()) == AOP_H1_26
assert sum(SEGY[k][4] for k in SEGK) == 9590 and sum(SEGA[k][4] for k in SEGK) == 3342 and sum(TTM_REV.values()) == 9720 and sum(TTM_A.values()) == 3342 - 1652 + 1727
for _i in (2, 3, 4):
    assert sum(SEGY[k][_i] for k in SEGK) == SEGY["rev"][_i]
    assert sum(SEGA[k][_i] for k in SEGK) == SEGA["aop"][_i]
UG9M = {"risk": 0.08, "stm": 0.06, "legal": 0.10, "exh": 0.04, "grp": 0.07}   # 2026 前九個月基礎（underlying）營收成長（交易更新 2026-10-22；Verified，公司定義）
UGH1 = {"risk": 0.08, "stm": 0.06, "legal": 0.10, "exh": 0.06, "grp": 0.07}   # 2026 上半年基礎成長（H1 簡報）
LAB = {"risk": "Risk", "stm": "Scientific, Technical & Medical", "legal": "Legal", "exh": "Exhibitions", "prt": "Print & print-related"}

INP = []


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------------------------------------------------------- In 頁輸入
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s 代號 RELX（Yahoo Finance 日線收盤；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 收盤；NYSE ADR，1 ADR＝1 普通股）" % PXS, "US$/ADR", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 RELX：%s（單一來源，未還原股利；全批統一，G14）。ADR 比例查證：RELX 2025 年度 Form 20-F 封面「American Depositary Shares (each representing one RELX PLC ordinary share)」、NYSE 代號 RELX；2025 年報 Shareholder Information 頁「Ratio to ordinary shares 1:1」（兩處）" % (PXF, PXC["source"]))
add("fx", "匯率 FX_GBPUSD（US$ 每 £1）", "US$/£", None, FXC["rate"], None, D0, "software_ai/data/px/%s 代號 FX_GBPUSD（%s 收盤；%s；經 data/tools/px.py 讀取）。目標價以美元表示：英鎊價值 × 此匯率（假設匯率不變；不做遠期）" % (PXF, FXC["date"], FXC["source"]))
add("fx_date", "匯率日期", "日期", None, FXD, None, D0, "software_ai/data/px/%s FX_GBPUSD 價格日" % PXF)
# v0.2（2026-12-24）：股數改取 2026-12-01 投票權公告（2026 年買回 22.5 億英鎊已於 12-04 完成），與下面的現金滾動（扣掉下半年買回支出）同步
add("sh_out", "基本流通股數（扣庫藏股與員工福利信託；2026-12-01 投票權公告）", "M股", None, 1734.5, None, D0, "RELX 2026-12-01 Total Voting Rights 公告（6-K；https://www.sec.gov/Archives/edgar/data/929869/000092986926000082/relx-ex99d6.htm）：投票權股數 1,738,250,888（已扣庫藏股 4,469,675）；再扣員工福利信託約 3.3M 與 12-01 至 12-04 買回尾數約 0.4M（Derived）＝1,734.5M。買回完成：2026-12-04 公告「87.9 million shares at a total cost of £2.25 billion」（https://www.sec.gov/Archives/edgar/data/929869/000092986926000084/relx-ex99d1.htm）。舊值 1,749.8M 為 2026-06-30（Sens 另有舊口徑案）")
add("sh_0630", "對照：2026-06-30 基本流通股數（舊口徑；Sens 用）", "M股", None, 1749.8, None, D0, H126 + "：2026-06-30 發行 1,831.8M，庫藏與員工福利信託合計 78.7M，淨流通 1,749.8M")
add("sh_dil", "對照：H1 2026 加權稀釋股數（Sens 用；DCF 規格 3a 並列）", "M股", None, 1794.1, None, D0, H126 + "：2026 上半年加權平均稀釋股數 1,794.1M。與評價股數（2026-06-30 淨流通 1,749.8M 加 RSP 與選擇權淨稀釋）差約 2.4%，差距主要來自上半年買回使期末股數低於期間加權平均；採用哪一個待專案負責人裁示，基準維持期末口徑（現價日前已買回的股數不應再計入）")
add("rsp", "RSP（限制性股票計畫，時間型；全額計入）", "M股", None, 0.926, None, D0, "RELX 2025 年度 Form 20-F Item 6（counts at February 11, 2026）：RSP 926,392；扣沒收率未揭露（未扣）")
add("ltip", "LTIP（績效型；基準不計入；只放 Sens＝全數達標）", "M股", None, 0.0, 4.373, AS, "20-F Item 6（2026-02-11）：LTIP 4,372,922 條件式獎勵（TSR 20%／EPS 40%／ROIC 40%）；沒有達標機率證據，基準 0（工作單 G12 第 1 條）；高端＝全數達標（Assumed）")
add("opt_n", "選擇權與員工購股流通數（ESOS 7.153M＋SAYE 1.414M＋ESPP 0.314M＋荷蘭計畫 0.140M）", "M股", None, 9.021, None, D0, "20-F Item 6（2026-02-11）：ESOS 6,663,639（£12.55–40.73）；UK SAYE 1,413,660（£13.568–32.776）；ESPP 314,201（US$34.944）；歐元計畫 ESOS 489,648（€15.285–17.785）與荷蘭選擇權 139,855（€15.625–19.39）")
add("opt_k", "選擇權加權履約價（庫藏股法）", "£/股", 12.55, 26.0, 40.73, AS, "加權履約價未揭露（未找到；年報購股權附注未取得）；取 ESOS 區間 £12.55–40.73 中段約 26（Assumed）；整組淨稀釋約 0.1% 以下，區間見 Sens")
add("cash", "現金及約當現金（2026-06-30）", "£M", None, 220, None, D0, H126 + " 資產負債表：現金 220（2025-12-31 為 131）")
add("debt", "債務（銀行與債券借款帳面值；不含租賃；2026-06-30）", "£M", None, 8787, None, D0, H126 + "：負債合計 8,906（流動 2,343＋非流動 6,563）含租賃 119，故借款 8,787（8,906−119）。帳面值含避險公允價值調整；2025 年報附注 21：公允價值避險債務帳面 1,519＋相關交換 60＝1,579，本金 1,584，故帳面加衍生淨額約等於本金（2026-06-30 本金未取得）")
# v0.2：資產負債表日（6-30）到評價日之間的現金流補進淨現金（舊版兩邊都沒算）；股數已反映買回，買回支出必須同步扣
add("oth_inv", "其他投資（創投與其他；2026-06-30）", "£M", None, 159, None, D0, H126 + "：資產負債表 Other investments 159；收益不在調整後營業利益與自由現金流內，另計")
add("fcf_h2", "2026 下半年自由現金流（股利前、利息與稅後；取 2025 下半年實績）", "£M", 1050, 1167, 1280, DE, "2025 全年 2,313（2025 年度業績）減 2025 上半年 1,146（2026 上半年新聞稿比較欄 Free cash flow before dividends）＝1,167；2026 上半年 1,163 對去年同期 1,146，年增 1.5%，故不加成長（Derived）；區間約 ±10%。依評價日距 2026-06-30 的天數按比例計入")
add("bb_h2", "2026-07-01 至 12-04 已支付的庫藏股買回", "£M", None, 500, None, DE, "全年 £2.25bn（2026-12-04 公告）減上半年 £1,750M（2026 上半年新聞稿 Share repurchases）＝500（兩端皆 Verified，相減 Derived）；2027-01-04 起另有 £250M 計畫，未入模型（股數與現金都未動）")
# v0.2：匯率口徑一致。模型營收是 1 英鎊兌約 1.345 美元時期的英鎊金額，換回美元卻用現匯；美元升值使美元營收換成的英鎊變多，兩邊必須用同一匯率
add("usd_rev", "美元計價營收占比（以北美營收占比代替）", "比例", 0.50, 0.59, 0.70, DE, "2026 上半年北美營收 2,878÷4,871＝59%（2026 上半年新聞稿 Geographical market；Verified 相除）；公司沒有直接揭露美元營收占比，STM 在其他地區也有美元計價（可能偏低）、北美含加拿大（可能偏高）；區間為 Assumed")
add("fx_rev", "模型英鎊營收所含的平均匯率（US$ 每 £1）", "US$/£", 1.33, 1.345, 1.35, DE, "2026 上半年損益平均 1.35（2026 上半年新聞稿附註 10，Verified）；下半年營收以 2025 下半年為基期、匯率中性外推，該期平均約 1.34（2025 全年 1.32 與上半年 1.30 反推）；兩半年平均 1.345")
add("usd_debt", "淨債務中隨美元升值而變大的占比", "比例", 0.30, 0.38, 0.50, DE, "RELX 2025 年報附注 21（第 177 頁）與財務長報告（第 68 頁）：含公允價值避險的借款中美元 3,507、歐元 3,680、英鎊 50、其他 30；其中兩筆各約 372 的美元債已換成歐元與日圓，實際美元約 2,763÷7,267＝38%；2026-06 又發行 15 億歐元，占比會再低")
add("eur_debt", "淨債務中隨歐元升貶而變動的占比", "比例", 0.50, 0.56, 0.65, DE, "RELX 2025 年報附注 21（第 177 頁）與財務長報告（第 68 頁）：歐元 3,680＋換入 372＝4,052÷7,267＝56%；2026-06 又發行 15 億歐元，占比會再高")
add("fx_eur", "匯率 EURUSD（US$ 每 €1；與現價同日）", "US$/€", None, FXE["rate"], None, D0, "software_ai/data/px/%s 代號 FX_EURUSD" % PXF)
add("fx_eur_bs", "2026-06-30 資產負債表匯率（€ 每 £1）", "€/£", None, 1.16, None, D0, "2026 上半年新聞稿附註 10")
add("fx_bs", "2026-06-30 資產負債表匯率（US$ 每 £1）", "US$/£", None, 1.33, None, D0, "2026 上半年新聞稿附註 10（Statement of financial position）；同文揭露淨債務 £8,733M＝US$11,615M，相除 1.330")
add("lease", "租賃負債（IFRS 16；流動 32＋非流動 87）", "£M", None, 119, None, D0, H126 + "；IFRS 16 不分融資／營業租賃，全額計入（公司 EBITDA 已排除租賃成本，口徑一致）")
add("deriv", "避險衍生工具淨額（公允價值避險負債 73 − 未指定避險之交叉貨幣利率交換資產 26）", "£M", None, 47, None, D0, H126 + " 淨債務組成；公司淨債務 8,733＝現金 220 − 債務 8,787 − 租賃 119 − 衍生淨額 47 的絕對值（模型內核對，見 Val 頁）")
add("nd_co", "公司揭露淨債務（2026-06-30；核對用）", "£M", None, 8733, None, D0, H126 + "：Net debt 8,733（淨債務／EBITDA 2.3 倍；現金 220、債務含租賃 8,906、避險衍生負債 73、交叉貨幣交換資產 26）；本模型 In 頁各項相加後須等於此數（Val 頁核對列）")
add("div_int", "已宣告中期股利（2026 年 20.9 便士；除息日 2026-08-06 早於現價日；9-10 已付）", "£/股", None, 0.209, None, D0, H126 + "：中期股利 20.9p（19.5p），除息 2026-08-06、發放 2026-09-10；6-30 現金仍含此筆，現價已除息，故視為類債（流通股 × 每股）")
add("nci", "非控制權益（帳面；2026-06-30）", "£M", None, 17, None, D0, H126 + " 資產負債表：非控制權益 17（2025-12-31 為 24）；只在 DCF 扣一次（P/S 的市值已是母公司股東的部分，Comparable 不再扣；規格第 5 節第 2 條）")
add("dps", "每股股利（最近一次已發放的年度股利總額：FY2025 普通股股利）", "£/股", None, 0.675, None, D0, KFD + "：2025 年普通股股利 67.5p（interim 19.5p＋final 48.0p）；2025 年現金流量表股利支出 £1,181M；DCF 規格 3a：取最近一次已發放年度股利，不以發放率推估")
add("rf", "無風險利率（英國 10 年期公債殖利率；現金流為英鎊）", "比例", MP["value"] - 0.005, MP["value"], MP["value"] + 0.005, MP["tag"], ("software_ai/data/market_params_%s.json（px.rf(\"UK\")；全批統一）：" % PX.DATE if not UK_SELF else "market_params_%s.json 沒有 UK 列，自取（不改共用資料檔）：" % PX.DATE) + "%s；%s；區間為 ±0.5 個百分點（本模型沿用區間；Sens 另有 rf＝美國 10 年期的幣別錯配案）" % (MP["source"], MP.get("note", "")), "單一非官方來源（資料商頁面），未與英格蘭銀行或 DMO 數據交叉核對，故不標 Verified；資料商無持倉誘因，誘因為零但可靠度未驗")
add("rf_us", "對照：美國 10 年期公債殖利率（Sens 的幣別錯配案；現金流為英鎊、現價為美元 ADR）", "比例", None, MP_US["value"], None, MP_US["tag"], "software_ai/data/market_params_%s.json US（%s；%s）；若改用此值＝以美元利率折現英鎊現金流（幣別錯配），只作 Sens 對照" % (PX.DATE, MP_US["date"], MP_US["source"]))
add("rf_date", "無風險利率資料日期", "日期", None, RFD, None, MP["tag"], "英國 10 年期公債殖利率資料日（%s）" % MP["date"], "單一非官方來源（資料商頁面），未與英格蘭銀行或 DMO 數據交叉核對，故不標 Verified；資料商無持倉誘因，誘因為零但可靠度未驗")
add("data_date", "資料截止日（市場輸入）", "日期", None, PXD, None, D0, "市場輸入截止日（現價、匯率、rf、同業 P/S）；財報最新期為 2026 上半年（截至 2026-06-30，2026-07-23 公布）與 2026-10-22 交易更新（只有基礎營收成長率，無金額）；2026-12-07 查 RELX 官網結果頁，10-22 之後沒有新的財務公布")
add("build_date", "成品日", "日期", None, datetime.date(2026, 12, 29), None, D0, "本版建置日")
add("beta_raw", "Beta（5 年；兩來源中位數；美元 ADR 報酬）", "—", 0.26, 0.27, 0.9, D0, "兩來源：StockAnalysis 5 年 β 0.28（頁面資料日 2026-10-26）、Yahoo Finance 5 年月 β 0.26（頁面快取 2026-09-17，價格日 9 月 16 日）；取中位數 0.27（Blume 後 0.51）；高端 0.9 為假設（資訊服務同業的典型水準，未查核）。β 約 0.3 對含 AI 替代風險的資訊服務公司偏低，列為承重輸入；β 為 ADR 美元報酬對美股指數，與英鎊現金流有幣別錯配")
add("beta_lse", "對照：倫敦上市普通股（LON:REL）5 年 β（Sens 用）", "—", None, 0.28, None, D0, "StockAnalysis LON:REL 統計頁 Beta (5Y) 0.28（頁面資料日 2026-10-24）；頁面未載明基準指數（FTSE 或其他），單一來源，Yahoo 對應頁未取得；與 ADR β 同為約 0.3，不能說明幣別錯配的影響")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前負債信用利差（相對 rf）", "比例", 0.005, 0.010, 0.020, AS, "公司債 2025-03 發行美元 5 年期 4.75%、10 年期 5.25%（2025 年報財報附注 21；Verified）；發行日無風險利率未取得，利差無法推出；2026 上半年平均毛債務利率 3.6%（H1 新聞稿；歷史票面）；利差取 1.0%（Assumed，區間 0.5–2.0%）；負債權重約 13%，對 WACC 影響小")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC")
add("ronic_alt", "對照：RONIC 減 WACC 的利差，改用公司揭露的稅後投入資本報酬率 15.4%（Sens 用）", "比例", None, 0.081, None, AN, "RELX 2025 年度業績：Return on invested capital 15.4%（含商譽，2024 年 14.8%；https://www.sec.gov/Archives/edgar/data/929869/000092986926000008/relx-20260201xex99d1.htm）減模型 WACC 約 7.3%；假設歷史報酬率永續維持，只作對照，不進基準（基準依規格 RONIC＝WACC）")
add("tax", "稅率（用於 NOPAT）", "比例", 0.21, 0.23, 0.25, DE, "2026 上半年：調整後有效稅率 22.8%（H1 簡報）；IFRS 稅費 348÷稅前 1,523＝22.9%（H1 新聞稿，Derived）；FY2025 IFRS 有效稅率 24.4%（年報附注，英國法定加權 25.0%）；取 23%，區間 21–25%")
add("wacc_adj", "WACC 平移（加在計算出的 WACC 上；DCF 規格 4 節 WACC ±1 點；RONIC 隨之平移）", "比例", -0.01, 0.0, 0.01, AS, "DCF 標準規格 v1.1.4 第 4 節：WACC ±1 點敏感度；基準 0")
add("tv_alt", "終值方法開關：0＝NOPAT×(1+g)×(1−g/RONIC)（基準）；1＝最後預測年度 FCFF×(1+g)（替代法；Sens 用）", "0／1", 0, 0, 1, AS, "DCF 標準規格 v1.1.4 第 4 節替代法；替代法不假設再投資率，終端年 FCFF÷NOPAT 約 1.02 對基準公式隱含 0.59，故讀數較高，只作對照")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
add("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位數；乘在同業中位 P／S 上）", "倍", RM["sens"]["low"], RM["geo_base"], RM["sens"]["high"], DE,
    "讀 software_ai/data/relmult_hist/out/relx.json（方法 %s；產生日 %s）：geo_base＝%.4f（%s）。半年報公司以涵蓋期間計（規格第 1 節 2026-12-07）：%d 個半年點涵蓋 %.2f 年（≥5 年即有效），PS 讀數 %.3f；PSG 讀數取不到（成長比取不到，有效點 %d）。sens.low／sens.high＝%.4f／%.4f（PS 序列單季最小與最大）；Sens 另列「相對倍數＝1.00」對照案。同業 S&P Global、Verisk 的歷史營收與 TRI 缺的四季已於 2026-12-24 依 SEC 申報更正（更正前基準 0.624、高端 0.938，高端是 2026-06-30 缺 S&P Global 造成的假值）" % (RM_METHOD, _RMJ["generated"], RM["geo_base"], RM["base_source"], RM["valid_points"]["ps"], RM["valid_points"]["ps_cover_years"], RM["ps_reading"], RM["valid_points"]["psg"], RM["sens"]["low"], RM["sens"]["high"]))
add("ps_peer", "同業中位 P／S（現價日；Comparable 主腿）", "倍", None, PP["peer_median_ps"], None, DE, "software_ai/data/relmult_hist/out/%s（價格＝%s 收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；市值÷最新 TTM 營收；同業 %d 家中位數；逾期 %d 家：%s）" % (PPF, PPD, PPDATE, PP["n_peers"], PP["n_stale"], "、".join(PP["stale"]) or "無"))
add("ps_peer_date", "同業 P／S 價格日（目標日；個別同業逾期見說明）", "日期", None, datetime.date.fromisoformat(PPD), None, DE, "peer_ps JSON as_of；逾期同業 %s（照原則第 15 條標示）" % ("、".join(PP["stale"]) or "無"))
PSR_ = {r_["代號"]: r_ for r_ in PPCSV}
import statistics as _st
PS_SUB = _st.median(float(PSR_[t]["市值（百萬，幣別同左）"]) / float(PSR_[t]["最新 TTM 營收（百萬）"]) for t in ("TRI", "WKL", "FDS"))
add("ps_peer_sub", "同業中位 P／S：只用 TRI、WKL、FDS（法律稅務資訊與資料服務類；Sens 用）", "倍", None, PS_SUB, None, DE, "TRI、WKL、FDS 三家 P／S（peer_ps %s 檔）中位數；排除指數與評等類 MCO、SPGI 與 VRSK。注意：換同業組後相對倍數 rel_mult（%.3f）未重算，只作方向參考；WKL 只有半年資料" % (PPDATE, RM["geo_base"]))
add("ps_peer_db", "同業中位 P／S：資料庫最近一季中位（對照；Sens 用）", "倍", None, PP["db_last_quarter"]["median"], None, DE, "peer_ps JSON db_last_quarter（季末 %s，%d 家）；相對現價日逾期（資料庫尚無 2026-09-30）" % (PP["db_last_quarter"]["q"], PP["db_last_quarter"]["n_peers"]))
add("rel_one", "相對倍數：＝1.00 對照（Sens 用；舊版預設值，非量測值）", "倍", None, 1.0, None, AS, "本批前一版曾因有效點不足退到 1.00；改以涵蓋期間計後基準為量測值 %.3f，此列只作對照案" % RM["geo_base"])
# 分部基期（Verified）與 H2 假設
GH2 = {"risk": (0.04, 0.07, 0.09), "stm": (0.03, 0.06, 0.08), "legal": (0.06, 0.09, 0.11), "exh": (-0.05, 0.0, 0.05), "prt": (-0.25, -0.15, -0.08)}
GH2_SRC = {"risk": "2026 前九個月基礎成長 8%、H1 基礎 8%（reported +4%、cc +7%）；H2 取基礎成長減 1 點（組合與處分，H1 的基礎與固定匯率差約 1 點）、匯率中性＝7%",
           "stm": "前九個月基礎 6%、H1 基礎 6%（reported +4%、cc +6%）；H2 取 6%、匯率中性",
           "legal": "前九個月基礎 10%、H1 基礎 10%（reported +7%、cc +9%）；H2 取基礎減 1 點＝9%、匯率中性",
           "exh": "前九個月基礎 +4%（H1 +6%，中東受影響約 3 點，Q4 預期影響相近；CFO）；H1 reported −1%（活動日程）；H2 取 reported 0%",
           "prt": "Print & print-related：FY2024 −12%、FY2025 −23%、H1 2026 −17%（reported，Derived）；H2 取 −15%"}
for k in SEGK:
    add("h1_" + k, f"{LAB[k]} 營收：2026 上半年", "£M", None, H1_26[k], None, D0, H126 + " 分部表（revenue by segment）")
    add("h2b_" + k, f"{LAB[k]} 營收：2025 下半年（基期）", "£M", None, H2_25[k], None, DE, "FY2025（%s）減 H1 2025（%s 比較欄）；兩端皆 Verified，相減為 Derived" % (R25, H126))
    add("gh2_" + k, f"{LAB[k]} 2026 下半年營收年增（英鎊報表值，相對 2025 下半年）", "比例", GH2[k][0], GH2[k][1], GH2[k][2], AS, GH2_SRC[k] + "（Assumed；指引只作參照：公司稱全年基礎營收成長強勁，不反推）")
    add("ah1_" + k, f"{LAB[k]} 調整後營業利益：2026 上半年" + ("（含未分配成本）" if k == "prt" else ""), "£M", None, A1_26[k], None, D0, H126 + " 分部表（adjusted operating profit）")
    add("mh2_" + k, f"{LAB[k]} 2026 下半年調整後營業利益率（取 2025 下半年實績；下半年季節性）", "比例", MH2[k] - 0.02, MH2[k], MH2[k] + 0.02, DE, "（FY2025 − H1 2025）調整後營業利益 ÷（FY2025 − H1 2025）營收＝%d÷%d（%s；%s）" % (A2_25[k], H2_25[k], R25, H126))
add("da_h1", "折舊與其他攤銷（不含收購無形資產攤銷）：2026 上半年", "£M", None, 265, None, D0, H126 + " 自由現金流表：Depreciation and other amortisation 265（EBITDA 1,992＝調整後營業利益 1,727＋265）")
add("da_ratio", "折舊與其他攤銷占營收（預測用）", "比例", 0.050, 0.054, 0.058, DE, "FY2025 504÷9,590＝5.3%%（%s）；H1 2026 265÷4,871＝5.4%%（Derived）" % R25)
add("acq_h1", "收購無形資產攤銷：2026 上半年", "£M", None, 118, None, D0, H126 + "：Amortisation of acquired intangibles 118（H1 2025 為 123）")
add("acq_h2", "收購無形資產攤銷：2026 下半年（假設）", "£M", 105, 115, 120, AS, "H1 118、FY2025 全年 248；下半年取略低於上半年")
add("acq_dec", "收購攤銷逐年衰減率（FY2027 起；不含新併購）", "比例/年", 0.04, 0.08, 0.18, AS, "H1 2026 對 H1 2025 −4%、FY2025 對 FY2024 −4%；預測期不含併購，攤銷隨既有資產（2025 年底帳面 1,397）到期加速遞減；區間涵蓋兩者")
add("adj_oth", "其他調整項（調整後營業利益到 IFRS 營業利益的差，扣除收購攤銷後；現金性質，不加回）", "£M/年", 25, 55, 85, DE, "FY2025：3,342−3,027−248＝67；FY2024：3,199−2,861−258＝80；H1 2026：1,727−1,585−118＝24；H1 2025：1,652−1,490−123＝39（Derived；%s；%s）；取 55" % (R25, H126))
add("capex_pct", "資本支出占營收（現金資本支出＋租賃本金償還）", "比例", 0.052, 0.058, 0.065, DE, "FY2025 資本支出 525（PP&E 21＋內部開發無形 504）÷9,590＝5.5%；H1 2026 292÷4,871＝6.0%；租賃本金 H1 2026 16（約 0.3%／半年）併入；公司「典型平均約 5%」只作參照（Interested-party）")
add("wc_k", "營運資金流入占營收增量比例", "比例", -0.10, 0.0, 0.10, AS, "公司調整後現金流轉換率 FY2023–FY2025 98%%／97%%／99%%（%s）：調整後營業利益加折舊攤銷減資本支出後與調整後現金流相差無系統性方向（FY2025 約 −20、含租賃本金與營運資金）；取 0，區間 ±10%%" % KFD)
add("sbc_pct", "股票薪酬占營收（現金流量表口徑；只用於 DCF 加回對照與落差分解；不進目標價）", "比例", 0.005, 0.007, 0.009, DE, "FY2025 63÷9,590＝0.66%、FY2024 66÷9,434＝0.70%（年報附注 5）；H1 2026 35÷4,871＝0.72%（H1 新聞稿）；遠低於 G13 門檻 15%，G13 不適用")
add("oth26", "FY2026 業外淨額（淨利息＋其他財務；調整後口徑）", "£M", -310, -290, -260, DE, "H1 2026 調整後淨利息 138（H1 新聞稿）；H2 因 2026 年債務增加（淨債務 6-30 為 8,733）取約 150；Derived／Assumed 混合，標 Derived")
add("oth_run", "FY2027 起每年業外淨額（淨利息）", "£M", -350, -310, -270, AS, "毛債務 8,906 × 平均利率 3.6%（H1 2026）≈ 320，減利息收入；買回以借款融資下債務可能再增")
add("sh26", "FY2026 加權稀釋股數（僅用於 EPS 顯示）", "M股", 1755, 1767, 1790, DE, "H1 2026 加權稀釋 1,794.1M（H1 新聞稿）；6-30 淨流通 1,749.8M 起續買回；取約 1,767")
add("bb", "FY2027 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.02, 0.04, AS, "2025 年流通股 1,855.9→1,819.0M（−2.0%）；2026 H1 −3.8%；公司稱買回是維持槓桿的平衡項（CFO，Interested-party）；僅影響 EPS 顯示")
# 命題模組（原型 S：專有資料訂閱 × 模型替代；變數待 unit_economics 擴充）
add("s_ttm_legal", "Legal：GenAI 平台（Lexis+ 含 Protégé）占 ACV 比例：近四季平均（已內含於 TTM 利潤率）", "比例", 0.30, 0.40, 0.50, AS, "公司未揭露占 ACV 比例；CFO 2026-10-22：「美國市場採用逾 50%（以營收加權）」（Interested-party）、2026-07-23 CEO：「新銷售價值約 90%、續約價值約 3/4 來自 Lexis+ 含 Protégé」；近四季平均取 40%（Assumed）")
add("s_ttm_stm", "STM：GenAI 產品（LeapSpace、Scopus AI、Sherpath AI）占 ACV 比例：近四季平均", "比例", 0.0, 0.015, 0.05, AS, "CFO 2026-10-22：LeapSpace「對營收的影響在現階段不重大」（Interested-party）；比例未揭露，Assumed")
add("s_ttm_risk", "Risk：GenAI 產品占 ACV 比例：近四季平均", "比例", 0.0, 0.04, 0.10, AS, "Risk 的 AI 多為長期內嵌的分析與決策工具（10-22 新聞稿），GenAI 占比未揭露，未找到；Assumed")
add("s_end26_legal", "Legal：GenAI 平台占 ACV 比例：FY2026 年底", "比例", 0.50, 0.55, 0.65, AS, "美國採用逾 50%（CFO 2026-10-22，營收加權；美國占 Legal 營收 68%）；續約價值約 3/4（CEO 2026-07-23）；年底取 55%")
add("s_end26_stm", "STM：GenAI 產品占 ACV 比例：FY2026 年底", "比例", 0.0, 0.03, 0.08, AS, "LeapSpace 使用者 3–6 月約倍增、營收影響不重大（CFO）；CEO：「採用曲線與 Legal 形狀相似但較慢」；比例 Assumed")
add("s_end26_risk", "Risk：GenAI 產品占 ACV 比例：FY2026 年底", "比例", 0.0, 0.05, 0.15, AS, "同上；Assumed")
add("adopt_stm", "STM 的 GenAI 占比增速相對 Legal 的倍數", "倍", 0.1, 0.3, 0.6, AS, "CEO 2026-07-23：STM 採用曲線與 Legal 相似但較慢，決策週期長約 50%；倍數 Assumed")
add("adopt_risk", "Risk 的 GenAI 占比增速相對 Legal 的倍數", "倍", 0.1, 0.3, 0.6, AS, "無揭露；Risk 營收 62% 為交易型（H1 2026 簡報；FY2025 為 61%），GenAI 以訂閱產品為主；Assumed")
add("rec_legal", "Legal 訂閱營收占比（把 ACV 占比轉為營收占比的代理）", "比例", 0.80, 0.84, 0.88, D0, "H1 2026 簡報分部頁：Legal 訂閱 84%（FY2025 85%）")
add("rec_stm", "STM 訂閱營收占比", "比例", 0.74, 0.78, 0.82, D0, "H1 2026 簡報：STM 訂閱 78%（FY2025 80%）")
add("rec_risk", "Risk 訂閱營收占比", "比例", 0.34, 0.38, 0.42, D0, "H1 2026 簡報：Risk 訂閱 38%（FY2025 39%）；其餘為交易型")
add("s_max", "GenAI 產品占 ACV 比例上限", "比例", 0.70, 0.85, 1.0, AS, "無證據；上限只影響遠期")
add("dec", "GenAI 占比年增點數逐年衰減係數", "倍", 0.5, 0.7, 0.9, AS, "無證據；判斷題")
add("gs_risk", "Risk 客戶／交易量毛成長（未扣替代）", "比例/年", 0.02, 0.04, 0.06, AS, "公司未揭露量與價；基礎營收成長 FY2025 +8%、H1 2026 +8%（Verified）無法拆出量與價")
add("gs_stm", "STM 訂閱客戶與稿件量毛成長", "比例/年", 0.0, 0.02, 0.04, AS, "基礎成長 FY2025 +5%、H1 2026 +6%；投稿量年增逾 20%（CFO 2026-10-22，Interested-party）但發表量「無變化」；量價無法拆")
add("gs_legal", "Legal 客戶毛成長（未扣替代）", "比例/年", 0.01, 0.03, 0.05, AS, "基礎成長 FY2025 +9%、H1 2026 +10%；量價無法拆")
add("pu_risk", "Risk 每客戶年費的非 GenAI 價格與組合提升", "比例/年", 0.02, 0.035, 0.05, AS, "無揭露；判斷題")
add("pu_stm", "STM 每客戶年費的非 GenAI 價格與組合提升", "比例/年", 0.015, 0.03, 0.045, AS, "無揭露；判斷題")
add("pu_legal", "Legal 每客戶年費的非 GenAI 價格與組合提升", "比例/年", 0.02, 0.035, 0.05, AS, "CFO 2026-10-22：升級到新平台「支出有提升」（幅度未揭露）；Assumed")
add("e_legal", "Legal 對通用模型／AI 原生工具替代的暴露係數", "倍", 0.7, 1.0, 1.3, AS, "以 Legal 為 1.00 基準；通用模型與 Harvey、Legora 類工具直接挑戰法律檢索與起草（CEO：不打算成為「千億美元工作流與軟體產業」的領導者；Interested-party）")
add("e_stm", "STM 對替代的暴露係數", "倍", 0.3, 0.6, 0.9, AS, "Elsevier 內容與期刊出版（投稿量年增逾 20%）；通用模型可直接取得部分研究內容（CFO：「他人當然有可能取得特定內容集」），但專有內容與同行評審；假設")
add("e_risk", "Risk 對替代的暴露係數", "倍", 0.1, 0.3, 0.5, AS, "專有交易與身分資料加分析（保險、詐欺、身分）；通用模型無法複製資料；假設")
add("g_exh", "Exhibitions 營收成長（FY2027 起；不受 AI 模型替代；與 AI 命題分開）", "比例/年", 0.0, 0.05, 0.08, AS, "基礎成長 FY2025 +8%、H1 2026 +6%、前九個月 +4%（中東影響約 3 點）；reported FY2025 −4%（活動日程與處分）；Assumed")
add("g_prt", "Print & print-related 營收成長（FY2027 起）", "比例/年", -0.25, -0.15, -0.08, AS, "FY2024 −12%、FY2025 −23%、H1 2026 −17%（reported，Derived）；剩餘衰退區間 Assumed")
add("tok_k", "每 1,000 美元 GenAI 產品營收對應的年 token 量", "M token／US$1k", 10, 30, 100, AS, "公司未揭露 token 量或推論成本金額（未找到）；CFO 2026-07-23：「token 成本在上升，但仍不到我們整體成本基礎的 1%」「使用上較不耗 token」（Interested-party，涵蓋全公司）：整體成本基礎約 £6.3B（營收 9,720−調整後營業利益 3,417）→ 上限約 £63M；以基準 30 與 Sol 混合價計約 £36M（0.4%），符合上限；高端 100 超過該上限（約 £120M，等於假設該說法不成立）；基準 30 為判斷題（承重 Assumed）")
add("ptok", "向模型商購買的每百萬 token 混合價（Sol 層級、workload E 的新鮮／快取／輸出組合；類比）", "US$/M token", PT_LO, PT_BASE, PT_HI, AN, "Tokenomics v22.6：IF_PriceFresh／Cached／Out_Sol 依 IF_TaskTokFresh／Cached／Dec 的 workload E（6,840／18,360／2,400 token）加權＝%.4f；低端＝Luna 層級同組合 %.4f（路由到便宜模型）；高端＝Sol workload D 輸出佔比高的組合 %.4f（上界：只動成本一邊）。RELX 實際向誰、以何價購買未揭露（CFO：客戶「希望我們幫助管理整體 token 消耗」），故標類比" % (PT_BASE, PT_LO, PT_HI))
add("px_dec", "每百萬 token 市場價逐年變動（FY2027 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準 0（不降價，保守）；低端每年降 25%")
SC = {
    "rho": ("客戶人力與席位被替代的年縮減率（以 Legal 暴露＝1.00 計；FY2027 起）", "比例/年", 0.005, 0.015, 0.04, AS, "無揭露；到目前為止基礎成長未見放緩（Legal FY2025 +9%→H1 2026 +10%→前九個月 +10%，Verified）；三情境以替代率分化", ""),
    "ds0": ("GenAI 產品占 ACV 比例 FY2027 增加點數（之後逐年衰減；Legal 基準）", "比例", 0.10, 0.08, 0.04, AS, "Legal 美國採用已逾 50%，後續為尾端與非美國市場；三情境為採用速度假設", ""),
    "prem": ("GenAI 產品相對傳統產品的每客戶年費溢價（以占比增加點數乘之成為年費提升）", "倍", 0.35, 0.30, 0.20, AS, "CFO：升級新平台「支出有提升」（幅度未揭露，未找到）；溢價幅度 Assumed", ""),
    "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
# 利潤率基準（TTM 持平）
for k in SEGK:
    add("m_" + k, f"{LAB[k]} 調整後營業利益率（近四季 TTM，含已內含的推論成本；全期持平）" + ("（含未分配成本）" if k == "prt" else ""), "比例", MTTM[k] - 0.02, MTTM[k], MTTM[k] + 0.02, DE, "（FY2025 − H1 2025 ＋ H1 2026）分部調整後營業利益 ÷ 同期營收：%d÷%d（%s；%s；原則第 35 條：比率以最近實績為起點、改善路徑只放 Sens）" % (TTM_A[k], TTM_REV[k], R25, H126))

for _k, _v in SETS.items():
    for _i, _row in enumerate(INP):
        if _row[0] == _k:
            INP[_i] = _row[:4] + ((datetime.date.fromisoformat(_v) if isinstance(_v, str) else _v),) + _row[5:]

ws = SH["In"]
ws["A1"] = "RELX 個股模型 v0.3 輸入頁（藍字＝輸入；黑字＝公式）。金額 £M（英鎊報表，IFRS），會計年度＝曆年（FY2026＝2026-01-01～2026-12-31）；現價為美元 ADR（1 ADR＝1 普通股），經 FX_GBPUSD 換算。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 _A／_B／_C）由「情境驅動對照」節並列。本版未做事前驗證。"
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因"], 1):
    c = ws.cell(3, j, h); c.font = BOLD; c.fill = HDR
IR = {}
r = 4
for key, label, unit, lo, base, hi, tag, src, inc in INP:
    IR[key] = r
    ws.cell(r, 1, key); ws.cell(r, 2, label); ws.cell(r, 3, unit)
    for col, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = ws.cell(r, col, v); c.font = BLUE
            if isinstance(v, datetime.date): c.number_format = "yyyy-mm-dd"
    ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
    r += 1
for pre, (label, unit, a, b, c_, tag, src, inc) in SC.items():
    for s, v in zip("ABC", (a, b, c_)):
        k = f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}"
        IR[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, f"情境 {s}：{label}"); ws.cell(r, 3, unit)
        ws.cell(r, 5, v).font = BLUE
        ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
        r += 1
r += 1
ws.cell(r, 1, "J. 情境驅動對照（純展示；A 樂觀／B 基準／C 保守）").font = BOLD
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A", "情境 B", "情境 C", "標記", "說明"], 1):
    ws.cell(r, j, h).font = BOLD
SCN_H = r
r += 1
SCN_ROWS = {}
for pre, key in (("rho", "scn_rho"), ("ds0", "scn_ds0"), ("prem", "scn_prem"), ("tp_w", "scn_w")):
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks):
        ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r
    r += 1


def I(key):
    return f"In!$E${IR[key]}"


def _fp():
    return hashlib.sha256(json.dumps([(k, (ws.cell(IR[k], 5).value if not isinstance(ws.cell(IR[k], 5).value, datetime.date) else str(ws.cell(IR[k], 5).value))) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]


fp0 = _fp()

# ---------------------------------------------------------------- Q 頁（公司公布的歷史數字；每格一列出處）
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025"]
Q = SH["Q"]
Q["A1"] = "Q 頁：公司公布的歷史數字（£M，IFRS）；FY2023 與 FY2024 為 2025 年報重編後（Print & print-related 單列）；FY2021–FY2022 的 Print 含在 STM 與 Legal 內（官網表空白）。每列單一標記；Interested-party 列有來源誘因。"
Q["A2"] = "RELX 只有半年報（1 月與 7 月公布）與季度營運更新（4 月、10 月；只有基礎營收成長率、沒有金額），故本頁以半年為最小期間；H2＝全年減上半年（Derived）。"
QH_ = ["指標"] + YR + ["單位", "來源", "標記", "來源誘因"]
for j, h in enumerate(QH_, 1):
    Q.cell(3, j, h).font = BOLD
QR = {}
rr = 4


def qrow(key, lab, vals, unit, src, tag, inc=""):
    global rr
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in enumerate(vals, 2):
        if v is not None:
            Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 7, unit); Q.cell(rr, 8, src); Q.cell(rr, 9, tag); Q.cell(rr, 10, inc)
    rr += 1


for k in SEGK:
    qrow(k, LAB[k] + " 營收", SEGY[k], "£M", KFD + "；FY2025：" + R25, D0)
qrow("rev", "合併營收", SEGY["rev"], "£M", KFD + "；" + R25, D0)
Q.cell(rr, 1, "核對：分部合計 − 合併營收（應為 0）"); QR["chk"] = rr
for j, col in enumerate("BCDEF", 2):
    Q.cell(rr, j, f"={col}{QR['risk']}+{col}{QR['stm']}+{col}{QR['legal']}+{col}{QR['exh']}+{col}{QR['prt']}-{col}{QR['rev']}")
rr += 1
for k in SEGK:
    qrow("a_" + k, LAB[k] + " 調整後營業利益" + ("（含 Print 與未分配成本合併列；FY2021–FY2022 Print 未單列，見下列未分配）" if k == "prt" else ""), SEGA[k], "£M", KFD + "；FY2025：" + R25, D0)
qrow("a_unal", "未分配中央成本與其他（FY2021–FY2022 單列；FY2023 起併入 Print 列）", (SEGA["unal"][0], SEGA["unal"][1], None, None, None), "£M", KFD, D0)
qrow("aop", "調整後營業利益（合計）", SEGA["aop"], "£M", KFD, D0)
Q.cell(rr, 1, "核對：分部調整後營業利益合計 − 合計（應為 0）"); QR["chk_a"] = rr
for j, col in enumerate("BCDEF", 2):
    Q.cell(rr, j, f"={col}{QR['a_risk']}+{col}{QR['a_stm']}+{col}{QR['a_legal']}+{col}{QR['a_exh']}+{col}{QR['a_prt']}+{col}{QR['a_unal']}-{col}{QR['aop']}")
rr += 1
qrow("ebitda", "EBITDA（公司定義＝調整後營業利益＋折舊與其他攤銷）", (2697, 3174, 3544, 3724, 3846), "£M", KFD, D0)
qrow("repop", "營業利益（IFRS 報表）", (1884, 2323, 2682, 2861, 3027), "£M", KFD, D0)
qrow("pbt", "稅前利益（IFRS）", (1797, 2113, 2295, 2557, 2750), "£M", KFD, D0)
qrow("ni", "歸屬股東淨利（IFRS）", (1471, 1634, 1781, 1934, 2065), "£M", KFD, D0)
qrow("eps_rep", "每股盈餘（IFRS 基本；便士）", (76.3, 85.2, 94.1, 103.6, 112.6), "便士", KFD, D0)
qrow("eps_adj", "調整後每股盈餘（便士）", (87.6, 102.2, 114.0, 120.1, 128.5), "便士", KFD, D0)
qrow("dps_h", "普通股每股股利（便士）", (49.8, 54.6, 58.8, 63.0, 67.5), "便士", KFD, D0)
qrow("ndebt", "淨債務（年底；含租賃與衍生工具）", (6017, 6604, 6446, 6563, 7201), "£M", KFD, D0)
qrow("ug", "基礎（underlying）營收成長（合併；公司定義）", (0.07, 0.09, 0.08, 0.07, 0.07), "比例", KFD, D0)
qrow("da_c", "折舊與其他攤銷（不含收購無形資產攤銷）", (None, None, None, 525, 504), "£M", R25 + "（簡報現金流頁）", D0)
qrow("acq_c", "收購無形資產攤銷", (None, None, None, 258, 248), "£M", "2025 年度業績新聞稿：reported operating profit 含 £248M（£258M）收購無形資產攤銷", D0)
qrow("capex_c", "資本支出（現金；PP&E＋內部開發無形資產）", (None, None, None, 484, 525), "£M", R25 + "；現金流量表：FY2025 21＋504、FY2024 20＋464", D0)
qrow("sbc", "股票薪酬費用（現金流量表口徑）", (None, None, None, 66, 63), "£M", "2025 年報財務報表附注 5（Personnel）", D0)
qrow("tax_c", "所得稅費用（IFRS）", (None, None, None, 613, 672), "£M", "2025 年報財務報表 p.138", D0)
qrow("oth_c", "稅前利益減營業利益（淨財務成本＋處分與其他非營業）", (None, None, None, -304, -277), "£M", "2025 年報財務報表 p.138：FY2025 淨財務成本 −286、處分與其他 +9；FY2024 −298、−6（相減為 Derived）", DE)
qrow("sh_c", "加權稀釋股數（M；FY2025＝歸屬股東淨利÷稀釋 EPS 1.120 英鎊；FY2024 稀釋 EPS 1.031）", (None, None, None, 1875.9, 1843.8), "M股", "2025 年報財務報表 p.138（稀釋 EPS 112.0p／103.1p）與歸屬股東淨利 2,065／1,934 相除（Derived）；公司另揭露基本加權平均 1,834.4M／1,865.9M", DE)
qrow("fcf", "自由現金流（公司定義）", (None, None, None, 2126, 2313), "£M", R25, D0)
qrow("divp", "普通股股利支付（現金）", (None, None, None, 1121, 1181), "£M", "2025 年報現金流量表 p.140", D0)
qrow("bbk", "普通股買回（現金）", (None, None, None, 1000, 1500), "£M", "2025 年報現金流量表 p.140", D0)
qrow("acq", "併購支出（總對價）", (None, None, None, 195, 270), "£M", R25, D0)
qrow("shy", "年底流通股數（扣庫藏與信託；M）", (None, None, None, 1855.9, 1819.0), "M股", R25 + "（簡報股數頁）；FY2025 與 20-F 封面 1,819,061,446 一致", D0)
qrow("emp", "員工數（FY2025 平均 FTE）", (None, None, None, None, 37000), "人", "2025 年報財務報表附注 5（Risk 11,400／STM 9,700／Legal 11,800／Exhibitions 3,300／Print 200／公司 600）", D0)
rr += 1
# 半年表
Q.cell(rr, 1, "半年（£M）").font = BOLD
for j, h in enumerate(["指標", "H1 2025", "H2 2025", "H1 2026", "TTM（H2 2025＋H1 2026）", "", "單位", "來源", "標記", "來源誘因"], 1):
    Q.cell(rr + 1, j, h).font = BOLD
QQ = {}
rr += 2
SRC_H = "H1＝" + H126 + "；H2 2025＝FY2025 − H1 2025（Derived）；TTM＝H2 2025＋H1 2026（Derived）"
fy25col = "F"
for k in SEGK:
    QQ[k] = rr
    Q.cell(rr, 1, f"半年營收：{LAB[k]}")
    Q.cell(rr, 2, H1_25[k]).font = BLUE; Q.cell(rr, 3, f"={fy25col}{QR[k]}-B{rr}"); Q.cell(rr, 4, H1_26[k]).font = BLUE; Q.cell(rr, 5, f"=C{rr}+D{rr}")
    Q.cell(rr, 7, "£M"); Q.cell(rr, 8, SRC_H); Q.cell(rr, 9, DE)
    rr += 1
QQ["rev"] = rr
Q.cell(rr, 1, "半年營收：合併")
Q.cell(rr, 2, REV_H1_25).font = BLUE; Q.cell(rr, 3, f"={fy25col}{QR['rev']}-B{rr}"); Q.cell(rr, 4, REV_H1_26).font = BLUE; Q.cell(rr, 5, f"=C{rr}+D{rr}")
Q.cell(rr, 7, "£M"); Q.cell(rr, 8, SRC_H); Q.cell(rr, 9, D0)
rr += 1
QQ["chk"] = rr
Q.cell(rr, 1, "核對：半年分部合計 − 合併（應為 0）")
for j, col in enumerate("BCDE", 2):
    Q.cell(rr, j, f"={col}{QQ['risk']}+{col}{QQ['stm']}+{col}{QQ['legal']}+{col}{QQ['exh']}+{col}{QQ['prt']}-{col}{QQ['rev']}")
rr += 1
for k in SEGK:
    QQ["a_" + k] = rr
    Q.cell(rr, 1, f"半年調整後營業利益：{LAB[k]}" + ("（含未分配成本）" if k == "prt" else ""))
    Q.cell(rr, 2, A1_25[k]).font = BLUE; Q.cell(rr, 3, f"={fy25col}{QR['a_'+k]}-B{rr}"); Q.cell(rr, 4, A1_26[k]).font = BLUE; Q.cell(rr, 5, f"=C{rr}+D{rr}")
    Q.cell(rr, 7, "£M"); Q.cell(rr, 8, SRC_H); Q.cell(rr, 9, DE)
    rr += 1
QQ["aop"] = rr
Q.cell(rr, 1, "半年調整後營業利益：合計")
Q.cell(rr, 2, AOP_H1_25).font = BLUE; Q.cell(rr, 3, f"={fy25col}{QR['aop']}-B{rr}"); Q.cell(rr, 4, AOP_H1_26).font = BLUE; Q.cell(rr, 5, f"=C{rr}+D{rr}")
Q.cell(rr, 7, "£M"); Q.cell(rr, 8, SRC_H); Q.cell(rr, 9, D0)
rr += 1
QQ["chk_a"] = rr
Q.cell(rr, 1, "核對：半年分部調整後營業利益合計 − 合計（應為 0）")
for j, col in enumerate("BCDE", 2):
    Q.cell(rr, j, f"={col}{QQ['a_risk']}+{col}{QQ['a_stm']}+{col}{QQ['a_legal']}+{col}{QQ['a_exh']}+{col}{QQ['a_prt']}-{col}{QQ['aop']}")
rr += 1
QQ["ttm"] = rr
Q.cell(rr, 1, "TTM 營收（H2 2025 至 H1 2026；£M）"); Q.cell(rr, 2, f"=E{QQ['rev']}"); Q.cell(rr, 7, "£M"); Q.cell(rr, 8, "上列 H2 2025 加 H1 2026"); Q.cell(rr, 9, DE)
rr += 1
for k, lab in (("grp", "合併"), ("risk", "Risk"), ("stm", "STM"), ("legal", "Legal"), ("exh", "Exhibitions")):
    QQ["ug_" + k] = rr
    Q.cell(rr, 1, f"基礎營收成長（underlying；公司定義，固定匯率並排除併購處分）：{lab}")
    Q.cell(rr, 2, UGH1[k]).font = BLUE; Q.cell(rr, 3, UG9M[k]).font = BLUE
    Q.cell(rr, 7, "比例（B 欄＝2026 上半年；C 欄＝2026 前九個月）"); Q.cell(rr, 8, "上半年：" + H126 + "；前九個月：" + TU10 + "（只有成長率，沒有金額；Q3 單季成長率未揭露）"); Q.cell(rr, 9, D0)
    rr += 1


def QH(key, y):
    return f"Q!${'EF'[HIST.index(y)]}${QR[key]}"


# ---------------------------------------------------------------- Seg 頁（命題模組＋營收分部）
S = SH["Seg"]
S["A1"] = "命題模組（垂直資訊樣板；原型 S 為底）：Risk、STM、Legal 各分部營收＝客戶（量）指數 × 每客戶年費；AI 淨效果＝GenAI 產品加價與滲透帶來的營收增量 − 通用模型與 AI 原生工具替代造成的客戶縮減（侵蝕）− 推論成本（Tokenomics 市場價）。Exhibitions 與 Print & print-related 不受 AI 模型替代，單列成長，與命題分開。"
S["A2"] = "FY2026 為上半年實績加下半年假設，三情境相同；情境分化自 FY2027 起（替代率 rho、GenAI 占比增加點數 ds0、年費溢價 prem）。自建變數（待 unit_economics 擴充）：客戶指數、每客戶年費溢價 prem、GenAI 占 ACV 比例 s（Legal、STM、Risk 各自）、暴露係數 e、每 US$1k GenAI 營收 token 量 tok_k。報表幣別英鎊；推論成本占 GenAI 營收比與幣別無關。"
S["A3"] = "營收匯率係數（FY2027 起；＝1＋美元營收占比×（模型營收所含匯率÷現匯−1）；利潤率不變，成本同比例換算）"
S["B3"] = f"=1+{I('usd_rev')}*({I('fx_rev')}/{I('fx')}-1)"; S["B3"].number_format = "0.0000"
FXC = "$B$3"
SEGLAB = ["ds", "s_legal", "s_stm", "s_risk", "cf_risk", "up_risk", "risk", "cf_stm", "up_stm", "stm", "cf_legal", "up_legal", "legal", "big3", "exh", "prt", "rev", "genai_rev", "inf", "inf_full", "extra", "incr", "eros", "net", "chk1"]
LABS = {"ds": "Legal 的 GenAI 占比年增點數 ds（STM、Risk 乘各自倍數）", "s_legal": "Legal：GenAI 平台占 ACV 比例 s（期末）", "s_stm": "STM：GenAI 產品占 ACV 比例 s（期末）", "s_risk": "Risk：GenAI 產品占 ACV 比例 s（期末）",
        "cf_risk": "Risk：無 AI 對照路徑（無加價、無替代）", "up_risk": "Risk：有加價、無替代", "risk": "Risk", "cf_stm": "Scientific, Technical & Medical：無 AI 對照路徑", "up_stm": "Scientific, Technical & Medical：有加價、無替代", "stm": "Scientific, Technical & Medical",
        "cf_legal": "Legal：無 AI 對照路徑", "up_legal": "Legal：有加價、無替代", "legal": "Legal", "big3": "AI 暴露三分部合計（Risk＋STM＋Legal）", "exh": "Exhibitions（不受 AI 模型替代；單列成長）", "prt": "Print & print-related（衰退中；單列成長）",
        "rev": "合併營收", "genai_rev": "GenAI 產品營收（Σ s × 訂閱占比 × 分部營收）", "inf": "AI 淨效果之三：推論成本（全額；Tokenomics 市場價）",
        "inf_full": "對照：以模型商全成本計的推論成本（IF_FullCostDefault_Sol，只作成本下限，不進模型）", "extra": "推論成本中超出 TTM 利潤率已內含的部分（進 PL）",
        "incr": "AI 淨效果之二：GenAI 加價營收增量（有加價無替代 − 對照）", "eros": "AI 淨效果之一：替代侵蝕（有加價無替代 − 有替代）", "net": "AI 淨效果（增量 − 侵蝕 − 推論成本）",
        "chk1": "檢查：三分部＋Exhibitions＋Print − 合併營收"}
SR = {}
SCNAME = {"A": "樂觀：替代低、GenAI 採用快且溢價高", "B": "基準", "C": "保守：替代高、採用慢且溢價低"}
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{SCNAME[s]}）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "£M 除另註")
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items():
        S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        P_ = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            for k in SEGK:
                S[R(k)] = f"={QH(k, y)}"
            S[R("big3")] = f"={R('risk')}+{R('stm')}+{R('legal')}"; S[R("rev")] = f"={R('big3')}+{R('exh')}+{R('prt')}"
            S[R("chk1")] = f"={R('rev')}-{QH('rev', y)}"
            continue
        n = YEARS.index(y) - YEARS.index("FY2026")
        if y == "FY2026":
            for k in SEGK:
                S[R(k)] = f"={I('h1_'+k)}+{I('h2b_'+k)}*(1+{I('gh2_'+k)})"
            for k in ("risk", "stm", "legal"):
                S[R("cf_" + k)] = f"={R(k)}"; S[R("up_" + k)] = f"={R(k)}"
                S[R("s_" + k)] = f"={I('s_end26_'+k)}"
            S[R("ds")] = None
        else:
            fxc = f"*{FXC}" if n == 1 else ""   # FY2027 起營收改用現匯（v0.2）
            S[R("ds")] = f"=MIN({I('ds0_'+s)}*{I('dec')}^{n-1},{I('s_max')}-{P_('s_legal')})"
            for k, ad in (("risk", I("adopt_risk")), ("stm", I("adopt_stm")), ("legal", "1")):
                S[R("s_" + k)] = f"=MIN({I('s_max')},{P_('s_'+k)}+{ad}*{R('ds')})"
                S[R("cf_" + k)] = f"={P_('cf_'+k)}*(1+{I('gs_'+k)})*(1+{I('pu_'+k)}){fxc}"
                S[R("up_" + k)] = f"={P_('up_'+k)}*(1+{I('gs_'+k)})*(1+{I('pu_'+k)}+{I('prem_'+s)}*{ad}*{R('ds')}){fxc}"
                S[R(k)] = f"={P_(k)}*(1+{I('gs_'+k)}-{I('rho_'+s)}*{I('e_'+k)})*(1+{I('pu_'+k)}+{I('prem_'+s)}*{ad}*{R('ds')}){fxc}"
            S[R("exh")] = f"={P_('exh')}*(1+{I('g_exh')}){fxc}"
            S[R("prt")] = f"={P_('prt')}*(1+{I('g_prt')}){fxc}"
        S[R("big3")] = f"={R('risk')}+{R('stm')}+{R('legal')}"
        S[R("rev")] = f"={R('big3')}+{R('exh')}+{R('prt')}"
        S[R("genai_rev")] = "=" + "+".join(f"{R('s_'+k)}*{I('rec_'+k)}*{R(k)}" for k in ("legal", "stm", "risk"))
        S[R("inf")] = f"={R('genai_rev')}*{I('tok_k')}*{I('ptok')}*(1+{I('px_dec')})^{n}/1000"
        S[R("inf_full")] = f"={R('genai_rev')}*{I('tok_k')}*{TKI['IF_FullCostDefault_Sol']['values']['VR200 NVL72']['基準']}/1000"
        S[R("extra")] = f"={R('inf')}-(" + "+".join(f"{I('s_ttm_'+k)}*{I('rec_'+k)}*{R(k)}" for k in ("legal", "stm", "risk")) + f")*{I('tok_k')}*{I('ptok')}/1000"
        S[R("incr")] = f"=({R('up_risk')}+{R('up_stm')}+{R('up_legal')})-({R('cf_risk')}+{R('cf_stm')}+{R('cf_legal')})"
        S[R("eros")] = f"=({R('up_risk')}+{R('up_stm')}+{R('up_legal')})-{R('big3')}"
        S[R("net")] = f"={R('incr')}-{R('eros')}-{R('inf')}"
        S[R("chk1")] = f"={R('big3')}+{R('exh')}+{R('prt')}-{R('rev')}"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：Tokenomics 價格兩欄：(1) 向模型商購買的市場價（In 頁 ptok，IF_Price*_Sol 依 workload 混合；低端 Luna 層級、高端 Sol 輸出佔比高）進模型；(2) 全成本（IF_FullCostDefault_Sol，VR200 基準）只列為「模型商自己做這件事的成本下限」對照。公司未揭露 token 量與推論成本金額（未找到；CFO 稱 token 成本不到整體成本基礎的 1%），tok_k 為承重 Assumed。").font = BOLD

# ---------------------------------------------------------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表（IFRS，£M）：官方報告分部為 Risk、Scientific, Technical & Medical（STM）、Legal、Exhibitions，另有 Print & print-related（2025 年起單列的衰退中業務；調整後營業利益與未分配成本合併列示）。"
P["A2"] = "公司按性質列示費用、不報毛利：本頁「營業成本」＝營收減 EBITDA（EBITDA＝調整後營業利益＋折舊與其他攤銷，公司定義）；「毛利」＝EBITDA 層級；「營業費用」＝折舊與其他攤銷＋收購無形資產攤銷＋其他調整項（IFRS 營業利益＝調整後營業利益減收購攤銷與其他調整項）。FY2024A–FY2025A 取自 Q 頁；FY2026E 為上半年實績加下半年假設；FY2027E–FY2032E 為情境預測。"
PLB = ["rev", "aopx", "inf", "aop", "da_o", "ebitda", "cogs", "gp", "opex", "acq", "adjo", "ebit", "da", "capex", "nopat", "dwc", "fcff", "sbc", "fcf_u", "oth", "fcf_cf", "fcfl", "ebt", "taxx", "ni", "shs", "eps"]
PLL = {"rev": "營收", "aopx": "分部調整後營業利益合計（TTM 利潤率；含 Print 與未分配；含已內含推論成本）", "inf": "推論成本中超出 TTM 已含的部分", "aop": "調整後營業利益（公司定義）", "da_o": "折舊與其他攤銷（不含收購無形資產攤銷）",
       "ebitda": "EBITDA（調整後營業利益＋折舊與其他攤銷）", "cogs": "營業成本（營收減 EBITDA）", "gp": "毛利（EBITDA 層級）", "opex": "營業費用（折舊攤銷＋收購攤銷＋其他調整項）",
       "acq": "收購無形資產攤銷", "adjo": "其他調整項（現金性質）", "ebit": "營業利益（IFRS）", "da": "折舊與攤銷合計（含收購攤銷；FCFF 加回）", "capex": "資本支出（含租賃本金）",
       "nopat": "NOPAT（營業利益 − MAX(0,營業利益)×稅率；虧損年度不認列稅盾；股票薪酬不加回）", "dwc": "營運資金增加（負值＝流入）", "fcff": "無槓桿自由現金流 FCFF", "sbc": "股票薪酬（DCF 加回對照用）",
       "fcf_u": "無槓桿、股票薪酬加回的自由現金流（FCFF＋股票薪酬）", "fcf_cf": "有槓桿公司口徑自由現金流（FCFF＋股票薪酬＋稅後業外淨額；僅供對照）", "fcfl": "收支關卡用自由現金流（FCFF＋稅後業外淨額−股利）",
       "oth": "業外淨額（淨財務成本＋其他非營業）", "ebt": "稅前利益", "taxx": "所得稅", "ni": "歸屬股東稅後淨利（預測期少數股權約 £4M／年，忽略）", "shs": "稀釋股數（M）", "eps": "EPS（IFRS 稀釋，英鎊）"}
PR = {}
BASE0 = 70
for si, s in enumerate("ABC"):
    r0 = BASE0 + si * (len(PLB) + 4)
    P.cell(r0, 1, f"情境 {s} 損益與現金流").font = BOLD
    for y, c in YC.items():
        P[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); P[f"{c}{r0+1}"].font = BOLD
    rows = {k: r0 + 2 + i for i, k in enumerate(PLB)}
    PR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items():
        P.cell(rw, 1, f"情境 {s}｜{PLL[k]}")
    sr = SR[s]
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            P[R("rev")] = f"=Seg!{c}{sr['rev']}"
            P[R("aopx")] = f"={QH('aop', y)}"; P[R("inf")] = 0; P[R("aop")] = f"={QH('aop', y)}"
            P[R("da_o")] = f"={QH('da_c', y)}"; P[R("ebitda")] = f"={QH('ebitda', y)}"; P[R("cogs")] = f"={R('rev')}-{R('ebitda')}"; P[R("gp")] = f"={R('ebitda')}"
            P[R("acq")] = f"={QH('acq_c', y)}"; P[R("ebit")] = f"={QH('repop', y)}"; P[R("adjo")] = f"={R('aop')}-{R('ebit')}-{R('acq')}"
            P[R("opex")] = f"={R('gp')}-{R('ebit')}"; P[R("da")] = f"={R('da_o')}+{R('acq')}"
            P[R("capex")] = f"={QH('capex_c', y)}"; P[R("sbc")] = f"={QH('sbc', y)}"
            P[R("taxx")] = f"={QH('tax_c', y)}"; P[R("ebt")] = f"={QH('pbt', y)}"; P[R("ni")] = f"={QH('ni', y)}"
            P[R("oth")] = f"={QH('oth_c', y)}"; P[R("shs")] = f"={QH('sh_c', y)}"; P[R("eps")] = f"={R('ni')}/{R('shs')}"
            continue
        n = YEARS.index(y) - YEARS.index("FY2026")
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"
        h1sum = "(" + "+".join(I("h1_" + k) for k in SEGK) + ")"
        if y == "FY2026":
            P[R("aopx")] = "=" + "+".join(f"{I('ah1_'+k)}+(Seg!{c}{sr[k]}-{I('h1_'+k)})*{I('mh2_'+k)}" for k in SEGK)
            P[R("inf")] = 0
            P[R("da_o")] = f"={I('da_h1')}+{I('da_ratio')}*({R('rev')}-{h1sum})"
            P[R("acq")] = f"={I('acq_h1')}+{I('acq_h2')}"
            P[R("oth")] = f"={I('oth26')}"
        else:
            P[R("aopx")] = "=" + "+".join(f"Seg!{c}{sr[k]}*{I('m_'+k)}" for k in SEGK)
            P[R("inf")] = f"=Seg!{c}{sr['extra']}"
            P[R("da_o")] = f"={I('da_ratio')}*{R('rev')}"
            P[R("acq")] = f"={Pv('acq')}*(1-{I('acq_dec')})"
            P[R("oth")] = f"={I('oth_run')}"
        P[R("aop")] = f"={R('aopx')}-{R('inf')}"
        P[R("ebitda")] = f"={R('aop')}+{R('da_o')}"
        P[R("cogs")] = f"={R('rev')}-{R('ebitda')}"
        P[R("gp")] = f"={R('ebitda')}"
        P[R("adjo")] = f"={I('adj_oth')}"
        P[R("opex")] = f"={R('da_o')}+{R('acq')}+{R('adjo')}"
        P[R("ebit")] = f"={R('gp')}-{R('opex')}"
        P[R("da")] = f"={R('da_o')}+{R('acq')}"
        P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"
        P[R("nopat")] = f"={R('ebit')}-MAX(0,{R('ebit')})*{I('tax')}"
        P[R("dwc")] = f"=-{I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('dwc')}"
        P[R("sbc")] = f"={R('rev')}*{I('sbc_pct')}"
        P[R("fcf_u")] = f"={R('fcff')}+{R('sbc')}"
        P[R("fcf_cf")] = f"={R('fcf_u')}+{R('oth')}*(1-{I('tax')})"
        P[R("fcfl")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*{I('sh_out')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("shs")] = f"={I('sh26')}" if y == "FY2026" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni')}/{R('shs')}"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（GAAP 稀釋，英鎊）", "淨利年增率"]
P.cell(4, 1, "標準損益表（IFRS；£M，EPS 為英鎊；情境 B）：FY2024A–FY2025A 實績、FY2026E–FY2032E 預測").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2024" else f"={c}{STR['營收']}/Q!D{QR['rev']}-1"
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"
    P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f'=IF(ISNUMBER({c}{STR["毛利"]}),{c}{STR["毛利"]}/{c}{STR["營收"]},"未找到")'
    P[f"{c}{STR['營業費用']}"] = f"={ref('opex')}"
    P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f'=IF(ISNUMBER({c}{STR["營業利益"]}),{c}{STR["營業利益"]}/{c}{STR["營收"]},"未找到")'
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"
    P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"
    P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni')}"
    P[f"{c}{STR['淨利率']}"] = f'=IF(ISNUMBER({c}{STR["稅後淨利"]}),{c}{STR["稅後淨利"]}/{c}{STR["營收"]},"未找到")'
    P[f"{c}{STR['EPS（GAAP 稀釋，英鎊）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f'=IF(AND(ISNUMBER({c}{STR["稅後淨利"]}),ISNUMBER({p}{STR["稅後淨利"]})),{c}{STR["稅後淨利"]}/{p}{STR["稅後淨利"]}-1,"未找到")' if y != "FY2024" else f"={c}{STR['稅後淨利']}/Q!D{QR['ni']}-1"
P.cell(STR["淨利年增率"] + 1, 1, "稅後淨利為歸屬股東淨利；EPS 為稀釋（FY2024–FY2025 以淨利÷稀釋 EPS 反推股數，Derived）。FY2026E 營業利益為上半年實績 1,585 加下半年模型值（調整後營業利益減收購攤銷與其他調整項）；預測期不預測併購與處分損益。")
P.cell(23, 1, "分部營收（情境 B；官方報告分部）").font = BOLD
SEGP = {"營收合計": "rev", "Risk": "risk", "Scientific, Technical & Medical": "stm", "Legal": "legal", "Exhibitions": "exh", "Print & print-related": "prt"}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw
    P.cell(rw, 1, lab)
    for y, c in YC.items():
        P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
CK = 24 + len(SEGP) + 2
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
P.cell(CK, 1, "檢查：分部合計 − 合併營收")
P.cell(CK + 1, 1, "檢查：三分部＋Exhibitions＋Print − 合併營收（三情境）")
P.cell(CK + 2, 1, "檢查：分部合計 − 公司揭露合併營收（FY2024–FY2025）")
P.cell(CK + 3, 1, "檢查：Q 頁半年與年度分部合計 − 合併")
for y, c in YC.items():
    P[f"{c}{CK}"] = f"=ABS({c}{SPR['Risk']}+{c}{SPR['Scientific, Technical & Medical']}+{c}{SPR['Legal']}+{c}{SPR['Exhibitions']}+{c}{SPR['Print & print-related']}-{c}{SPR['營收合計']})"
    P[f"{c}{CK+1}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s_]['chk1']})" for s_ in "ABC") + ")"
    if y in HIST:
        P[f"{c}{CK+2}"] = f"=ABS({c}{SPR['營收合計']}-{QH('rev', y)})"
    else:
        P[f"{c}{CK+2}"] = 0
    P[f"{c}{CK+3}"] = 0
P[f"E{CK+3}"] = f"=ABS(Q!B{QQ['chk']})+ABS(Q!C{QQ['chk']})+ABS(Q!D{QQ['chk']})+ABS(Q!E{QQ['chk']})+ABS(Q!B{QQ['chk_a']})+ABS(Q!C{QQ['chk_a']})+ABS(Q!D{QQ['chk_a']})+ABS(Q!E{QQ['chk_a']})+SUMPRODUCT(ABS(Q!B{QR['chk']}:F{QR['chk']}))+SUMPRODUCT(ABS(Q!B{QR['chk_a']}:F{QR['chk_a']}))"
CHK_ROWS = (CK, CK + 3)

# ---------------------------------------------------------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格 v1.1.4）：明確期 FY2026E 剩餘期間（評價日至年底）～FY2032E（無延伸期）；永續價值 ＝ NOPAT(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現；永續價值視為 FY2032 年底的價值。評價日＝股價基準日。三情境各算一次。現金流與折現率皆為英鎊（£M）。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄，不讀敏感度欄）。"
DR = {}
EXP = YEARS[2:]
for si, s in enumerate("ABC"):
    r0 = 4 + si * 9
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(["fcff", "frac", "t", "df", "pv"])}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in EXP:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(["fcff", "frac", "t", "df", "pv"], ["FCFF（£M）", "計入比例（FY2026 只計評價日之後）", "折現時點（年）", "折現因子", "現值（£M）"]):
        Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in EXP:
        c = YC[y]
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"

# ---------------------------------------------------------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "fx", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "val_rec", "gate", "gate_b", "gate_chk", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "othinv", "cashr", "ndebt", "debtfx", "netcash", "nd_chk", "sh", "shb", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "rv", "psm", "ps_eq", "psc12", "mult_note", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "peerh", "pe1", "pe2", "pe3", "pe4", "pe5", "pe6", "pe_med", "pe_n", "pe_own", "pe_ratio", "pe_reval", "sp7", "dh", "d_sbc", "d_lev", "d_mult", "d_tot", "uh", "u_dcf", "u_comp", "u_adj", "u_tot", "sp8", "sbh", "sb_pvx", "sb_tvpv", "sb_ev", "sb_eq", "sb_vps0", "sb_dcf12", "sb_tp", "sb_up", "sb_tpw",
         "sp9", "tvh", "tv_ebit", "tv_rank", "tv_ratio", "tv_flag"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF，英鎊現金流與英國公債 rf）與 Comparable（P／S 主腿：同業中位 P／S × rel_mult × 目標日 TTM 營收，再 ÷ 基本流通股數）加權；英鎊價值乘 FX_GBPUSD 換成美元 ADR 目標價（1 ADR＝1 股）。目標價為 12 個月後（評價日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "口徑一致：PS 歷史相對值已內含本公司與同業的利潤率差，故主腿用 P／S，不套在盈餘型倍數（工作單 G6）。同業 P／S 取 " + PPF + "（價格日 " + PPD + "；逾期 " + str(PP["n_stale"]) + " 家" + ("：" + "、".join(PP["stale"]) if PP["stale"] else "") + "）；P／S 一律股權口徑。同業家數 6，不做迴歸；WKL 只有半年資料；同業會計準則見下表。相對倍數基準為歷史 PS 讀數 %.3f（半年報公司以涵蓋期間計，量測值）；1.00 只作 Sens 對照（見 README 診斷）。" % RM["geo_base"])
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


FXI = I("fx")
vrow("px", "現價（US$／ADR；1 ADR＝1 普通股）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("fx", "匯率 FX_GBPUSD（US$ 每 £1；英鎊價值換美元）", f"={FXI}", f"={I('fx_date')}"); V[f"C{VR['fx']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
wr = lambda s: I("tp_w" + s)
vrow("dcf_tp", "DCF 目標價（情境加權；US$）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P／S 主腿；情境加權；US$）", f"={wr('A')}*C{VR['psc12']}+{wr('B')}*D{VR['psc12']}+{wr('C')}*E{VR['psc12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；US$）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
vrow("val_rec", "估值評等（依上檔空間五級；未套收支關卡）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
vrow("gate", "收支關卡（FY2027–FY2031 自由現金流扣股利合計；£M；情境 A／B／C）", None, *(f"=SUM(PL!F{PR[s_]['fcfl']}:J{PR[s_]['fcfl']})" for s_ in "ABC"))
vrow("gate_b", "入不敷出判定用（情境 B 收支合計；£M）", f"=D{VR['gate']}")
vrow("gate_chk", "收支關卡判定", f'=IF(B{VR["gate_b"]}>=0,"通過（FY2027–FY2031 自由現金流扣股利合計為正）","不通過（資金缺口，不得買進）")')
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["val_rec"]}="買進",B{VR["val_rec"]}="強力買進")),"收支不足",B{VR["val_rec"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF；英鎊現金流）").font = BOLD
vrow("ke", "股權成本 ke（英國 10 年期公債 rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差 1.0%；利差為 Assumed）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（£M；現價÷匯率×評價股數）", f"={I('px')}/{FXI}*B{VR['sh']}")
vrow("dmkt", "債務＋租賃負債＋衍生淨額（£M）", f"={I('debt')}+{I('lease')}+{I('deriv')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}+{I('wacc_adj')}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（2026-06-30 資產負債表滾到評價日；£M）").font = BOLD
vrow("cashx", "現金及約當現金（2026-06-30）", f"={I('cash')}")
vrow("othinv", "＋其他投資（創投等；2026-06-30 帳面值）", f"={I('oth_inv')}")
vrow("cashr", "＋2026-07-01 至評價日的自由現金流（按天數比例）− 已支付買回", f"={I('fcf_h2')}*MIN(1,({I('px_date')}-DATE(2026,6,30))/184)-{I('bb_h2')}")
vrow("debtfx", "淨債務的匯率重估（公司淨債務×〔美元占比×（6-30 匯率÷現匯−1）＋歐元占比×（6-30 匯率÷現匯−1）〕；美元與歐元各用對英鎊匯率）", f"={I('nd_co')}*({I('usd_debt')}*({I('fx_bs')}/{FXI}-1)+{I('eur_debt')}*({I('fx_eur_bs')}/({FXI}/{I('fx_eur')})-1))")
vrow("ndebt", "債務＋租賃負債＋衍生淨額＋已宣告中期股利（流通股×每股；已除息、現金仍在 6-30 餘額內）＋非控制權益", f"={I('debt')}+{I('lease')}+{I('deriv')}+{I('div_int')}*{I('sh_out')}+{I('nci')}")
vrow("netcash", "淨現金（負值＝淨債務）", f"=B{VR['cashx']}+B{VR['othinv']}+B{VR['cashr']}-B{VR['ndebt']}-B{VR['debtfx']}")
vrow("nd_chk", "核對：（債務＋租賃＋衍生淨額−現金）減公司揭露淨債務 8,733（應為 0）", f"={I('debt')}+{I('lease')}+{I('deriv')}-{I('cash')}-{I('nd_co')}")
vrow("shb", "基本流通股數（M；Comparable 每股用，與同業及歷史 P／S 的市值口徑一致）", f"={I('sh_out')}")
vrow("sh", "評價股數（M；DCF 每股用）＝流通股＋RSP＋LTIP（基準 0）＋選擇權庫藏股法淨股數", f"={I('sh_out')}+{I('rsp')}+{I('ltip')}+MAX(0,{I('opt_n')}*(1-{I('opt_k')}/({I('px')}/{FXI})))")
vrow("dps", "期間股利（US$/股；持有期間；FY2025 全年股利 67.5p × 匯率）", f"={I('dps')}*{FXI}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境；£M，每股為 US$）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
TVT = lambda s_: f"DCF!K{DR[s_]['pv']+1}"
for si, s in enumerate("ABC"):
    col = "CDE"[si]
    pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!E{pvr}:K{pvr})"
    V[f"{col}{VR['tvpv']}"] = f"=IF({I('tv_alt')}=1,PL!K{PR[s]['fcff']}*(1+$B${VR['g']}),PL!K{PR[s]['nopat']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']}))/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^{TVT(s)}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}*{FXI}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f'=IF({col}{VR["ev"]}>0,{col}{VR["tvpv"]}/{col}{VR["ev"]},"N/M")'
    V[f"{col}{VR['rv']}"] = f"=((DATE(2026,12,31)-{I('px_date')})/365)*PL!E{PR[s]['rev']}+(1-(DATE(2026,12,31)-{I('px_date')})/365)*PL!F{PR[s]['rev']}"
    V[f"{col}{VR['psm']}"] = f"={I('ps_peer')}*{I('cm_adj')}"
    V[f"{col}{VR['ps_eq']}"] = f"={col}{VR['rv']}*{col}{VR['psm']}"
    V[f"{col}{VR['psc12']}"] = f"={col}{VR['ps_eq']}/$B${VR['shb']}*{FXI}"   # v0.2：市值型 P/S 得到的已是母公司股東市值，不再扣非控制權益；除以基本股數
vrow("pvx", "明確期 FCFF 現值（£M）"); vrow("tvpv", "永續價值現值（£M）"); vrow("ev", "企業價值 EV（£M）"); vrow("eq", "股權價值（EV＋淨現金；£M）")
vrow("vps0", "每股價值（評價日；US$；英鎊價值×匯率）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（目標日 TTM 營收 × 同業中位 P／S × rel_mult）").font = BOLD
vrow("rv", "目標日 TTM 營收（FY2026E 剩餘天數與 FY2027E 按日數加權；£M）")
vrow("psm", "套用倍數（同業中位 P／S，價格日 " + PPD + "，逾期 " + str(PP["n_stale"]) + " 家；分母期間 TTM；×rel_mult）")
vrow("ps_eq", "P／S 股權價值（目標日；£M；不加淨現金、不扣非控制權益）"); vrow("psc12", "Comparable 情境目標價（P／S 主腿；US$；股權價值÷基本流通股數×匯率）")
vrow("mult_note", "註：本公司無盈餘型倍數對照列（同業 EV／FCF、P／FCF 未蒐集；列為未查項目，見 README），Comparable 只有 P／S 主腿。")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
V[f"C{VR['wa']}"] = f"={wr('A')}"; V[f"D{VR['wa']}"] = f"={wr('B')}"; V[f"E{VR['wa']}"] = f"={wr('C')}"; V.cell(VR["wa"], 1, "情境權重 A／B／C")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）", None, *(f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['psc12']}" for c in "CDE"))
vrow("wc", "各情境上檔空間", None, *(f"={c}{VR['wb']}/$B${VR['px']}-1" for c in "CDE"))
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({I('tp_wA')}*C{VR['wb']}+{I('tp_wB')}*D{VR['wb']}+{I('tp_wC')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["peerh"], 1, "同業 P／S（StockAnalysis；市值÷TTM 營收；家數 6，少於 8 不做迴歸）").font = BOLD
for j, h in enumerate(["P／S（TTM 分母）", "市值（百萬，幣別見備註）", "TTM 營收（百萬）", "收盤價日", "會計準則", "租賃處理與備註", "逾期（相對現價日超過 2 個交易日）"], 2):
    V.cell(VR["peerh"], j, h).font = BOLD
PSROWS = {r_["代號"]: r_ for r_ in PPCSV}
PEERS = [("Thomson Reuters（TRI；USD）", "TRI", "IFRS", "IFRS 16 租賃（股權口徑 P／S 不受影響）；40-F／6-K 申報"),
         ("Wolters Kluwer（WKL；EUR）", "WKL", "IFRS", "同上；半年報；市值為 EUR"),
         ("Verisk（VRSK）", "VRSK", "US GAAP", "營業租賃不計入債務（US GAAP）"),
         ("FactSet（FDS）", "FDS", "US GAAP", "營業租賃不計入債務；會計年度 8 月"),
         ("S&P Global（SPGI）", "SPGI", "US GAAP", "營業租賃不計入債務"),
         ("Moody's（MCO）", "MCO", "US GAAP", "營業租賃不計入債務")]
for i, (nm, tk, acc, ls) in enumerate(PEERS):
    r_ = VR[f"pe{i+1}"]; d_ = PSROWS[tk]
    V.cell(r_, 1, nm)
    V.cell(r_, 3, float(d_["市值（百萬，幣別同左）"])).font = BLUE; V.cell(r_, 4, float(d_["最新 TTM 營收（百萬）"])).font = BLUE
    V.cell(r_, 2, f"=C{r_}/D{r_}")
    V.cell(r_, 5, datetime.date.fromisoformat(d_["價格日"])).number_format = "yyyy-mm-dd"; V.cell(r_, 5).font = BLUE
    V.cell(r_, 6, acc); V.cell(r_, 7, ls)
    V.cell(r_, 8, f'=IF(NETWORKDAYS(E{r_},{I("px_date")})-1>2,"逾期","")')
vrow("pe_med", "同業中位數 P／S（TTM）", f"=MEDIAN(B{VR['pe1']}:B{VR['pe6']})")
vrow("pe_n", "家數", f"=COUNT(B{VR['pe1']}:B{VR['pe6']})"); V[f"B{VR['pe_n']}"].number_format = "0"
r_ = VR["pe_own"]; V.cell(r_, 1, "RELX 自身（%s）P／S（以英鎊計：市值＝現價÷匯率×流通股數；TTM 營收取公司半年報口徑，見 Q 頁；共用同業檔的 RELX 列以美元頁面營收 12,900 計，匯率口徑與本模型不同，不採）" % PXS)
V.cell(r_, 3, f"={I('px')}/{FXI}*{I('sh_out')}"); V.cell(r_, 4, f"=Q!B{QQ['ttm']}"); V.cell(r_, 2, f"=C{r_}/D{r_}")
V.cell(r_, 5, PXD).number_format = "yyyy-mm-dd"; V.cell(r_, 6, "IFRS"); V.cell(r_, 7, "IFRS 16 租賃（不影響股權口徑 P／S）；市值與營收皆為英鎊")
vrow("pe_ratio", "本公司現行 P／S ÷ 同業中位數", f"=B{VR['pe_own']}/B{VR['pe_med']}")
vrow("pe_reval", "調整後 Comparable 需要的相對重估（rel_mult ÷ 本公司現行相對值 − 1；僅供對照）", f"={I('cm_adj')}/B{VR['pe_ratio']}-1")
V.cell(VR["dh"], 1, "DCF 與 Comparable 的落差分解（情境 B；US$／股；公式）").font = BOLD
vrow("d_sbc", "股票薪酬：DCF 把股票薪酬當費用、不加回（DCF 加回讀數 − DCF）", f"=D{VR['sb_dcf12']}-D{VR['dcf12']}")
vrow("d_lev", "槓桿與淨債務：DCF 以 EV＋淨現金（負）取股權，P／S 主腿為股權口徑不另扣（−淨現金÷股數×(1+ke)×匯率）", f"=-B{VR['netcash']}/B{VR['sh']}*(1+B{VR['ke']})*{FXI}")
vrow("d_mult", "倍數與口徑殘差（P／S 主腿相對 DCF；含利潤率差、rel_mult、成長與時點、折現）", f"=D{VR['psc12']}-D{VR['dcf12']}-B{VR['d_sbc']}-B{VR['d_lev']}")
vrow("d_tot", "落差合計（Comparable 目標價 − DCF 目標價；情境 B）", f"=D{VR['psc12']}-D{VR['dcf12']}")
V.cell(VR["sbh"], 1, "DCF（股票薪酬加回）讀數：只作對照，不進加權目標價（工作單 G5 第 3 條）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbh']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]
    V[f"{col}{VR['sb_pvx']}"] = f"={col}{VR['pvx']}+SUMPRODUCT(PL!E{PR[s_]['sbc']}:K{PR[s_]['sbc']},DCF!E{DR[s_]['frac']}:K{DR[s_]['frac']},DCF!E{DR[s_]['df']}:K{DR[s_]['df']})"
    V[f"{col}{VR['sb_tvpv']}"] = f"=IF({I('tv_alt')}=1,(PL!K{PR[s_]['fcff']}+PL!K{PR[s_]['sbc']})*(1+$B${VR['g']}),(PL!K{PR[s_]['nopat']}+PL!K{PR[s_]['sbc']})*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']}))/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^{TVT(s_)}"
    V[f"{col}{VR['sb_ev']}"] = f"={col}{VR['sb_pvx']}+{col}{VR['sb_tvpv']}"
    V[f"{col}{VR['sb_eq']}"] = f"={col}{VR['sb_ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['sb_vps0']}"] = f"={col}{VR['sb_eq']}/$B${VR['sh']}*{FXI}"
    V[f"{col}{VR['sb_dcf12']}"] = f"={col}{VR['sb_vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
V.cell(VR["sb_pvx"], 1, "加回後明確期現值（FCFF＋股票薪酬；£M）"); V.cell(VR["sb_tvpv"], 1, "加回後永續價值現值（(NOPAT＋股票薪酬)×(1−g÷RONIC)；£M）")
V.cell(VR["sb_ev"], 1, "加回後企業價值（£M）"); V.cell(VR["sb_eq"], 1, "加回後股權價值（£M）"); V.cell(VR["sb_vps0"], 1, "加回後每股價值（評價日；US$；股數未計股票薪酬稀釋）")
V.cell(VR["sb_dcf12"], 1, "加回後 DCF 情境目標價（12 個月後；US$）")
vrow("sb_tp", "DCF（股票薪酬加回）目標價（情境加權；US$；不進加權目標價）", f"={wr('A')}*C{VR['sb_dcf12']}+{wr('B')}*D{VR['sb_dcf12']}+{wr('C')}*E{VR['sb_dcf12']}")
vrow("sb_up", "DCF（股票薪酬加回）目標價相對現價", f"=B{VR['sb_tp']}/B{VR['px']}-1")
vrow("sb_tpw", "對照：以加回版 DCF 取代 DCF 的加權目標價（US$；僅對照）", f"={I('w_dcf')}*B{VR['sb_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
V.cell(VR["uh"], 1, "上檔空間三段歸因（原則第 47 條；加權上檔空間＝三項合計）").font = BOLD
vrow("u_dcf", "DCF 貢獻（DCF 目標價權重 ×（DCF 目標價 ÷ 現價 − 1））", f"={I('w_dcf')}*(B{VR['dcf_tp']}/B{VR['px']}-1)")
vrow("u_comp", "未調整 Comparable 貢獻（rel_mult＝1 的 Comparable）", f"=(1-{I('w_dcf')})*(B{VR['comp_tp']}/{I('cm_adj')}/B{VR['px']}-1)")
vrow("u_adj", "相對倍數調整貢獻（rel_mult − 1 的部分；基準為歷史相對倍數）", f"=(1-{I('w_dcf')})*(B{VR['comp_tp']}-B{VR['comp_tp']}/{I('cm_adj')})/B{VR['px']}")
vrow("u_tot", "加權上檔空間（檢查：等於上列三項合計）", f"=B{VR['u_dcf']}+B{VR['u_comp']}+B{VR['u_adj']}")
V.cell(VR["tvh"], 1, "終值自洽檢查（DCF 規格 v1.1；只標示，不擋建置）").font = BOLD
vrow("tv_ebit", "終端年（FY2032）營業利益是否為正（情境 A／B／C）", None, *(f'=IF(PL!K{PR[s_]["ebit"]}>0,"是","否")' for s_ in "ABC"))
vrow("tv_rank", "三情境企業價值排序與情境好壞一致（A≥B≥C）", f'=IF(AND(C{VR["ev"]}>=D{VR["ev"]},D{VR["ev"]}>=E{VR["ev"]}),"一致","不一致")')
vrow("tv_ratio", "終端年（FY2032）FCFF÷NOPAT（情境 A／B／C；B 欄＝永續價值公式隱含的 1−g÷RONIC；本模型無延伸期，兩者可不連續，為既有現象）", f"=1-B{VR['g']}/B{VR['ronic']}", *(f"=PL!K{PR[s_]['fcff']}/PL!K{PR[s_]['nopat']}" for s_ in "ABC"))
vrow("tv_flag", "終值假設是否自洽", f'=IF(AND(C{VR["tv_ebit"]}="是",D{VR["tv_ebit"]}="是",E{VR["tv_ebit"]}="是",B{VR["tv_rank"]}="一致"),"終值假設自洽（三情境終端年營業利益為正、企業價值排序與情境好壞一致）","終值假設不自洽：該情境 DCF 不作估值依據")')
for s in "ABC":
    d = DR[s]
    for y in EXP:
        c = YC[y]; i = YEARS.index(y) - 2
        if y == "FY2026":
            Dp[f"{c}{d['frac']}"] = f"=(DATE(2026,12,31)-{I('px_date')})/365"
            Dp[f"{c}{d['t']}"] = f"={c}{d['frac']}/2"
        else:
            Dp[f"{c}{d['frac']}"] = 1
            Dp[f"{c}{d['t']}"] = f"=$E{d['frac']}+{i-1}+0.5"
        Dp[f"{c}{d['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{d['t']}"
        Dp[f"{c}{d['pv']}"] = f"={c}{d['fcff']}*{c}{d['frac']}*{c}{d['df']}"
    Dp.cell(d["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；實際日數：FY2032 年底−評價日，÷365；＝最後預測年度年底）"); Dp[f"K{d['pv']+1}"] = f"=(DATE(2032,12,31)-{I('px_date')})/365"
    Dp.cell(d["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊攤銷−資本支出−營運資金增加）−FCFF（應為 0）")
    for y in EXP:
        c = YC[y]
        Dp[f"{c}{d['pv']+2}"] = f"={c}{d['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']})"
Dp.cell(33, 1, "終值自洽檢查（v1.1）：見 Val 頁「終值自洽檢查」各列；DCF 各情境終端年營業利益、FCFF÷NOPAT 與企業價值排序在該處。").font = BOLD

# ---------------------------------------------------------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；隱含 WACC 需整本重算，本版未做（Sens 頁有 WACC 相關案例）。金額 £M。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（股權價值；£M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（£M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
           ("ev0", "情境 B 企業價值（£M）"), ("ev_imp", "現價隱含的企業價值（£M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B；FCFF 與營收同比例）"),
           ("mult_imp", "現價隱含的 P／S（現價市值÷目標日 TTM 營收，情境 B）"), ("mult_peer", "同業中位數 P／S（TTM）"), ("ps", "分部加總：不適用（Comparable 以全公司 P／S；分部間倍數差未建模）")]
for i, (k, lab) in enumerate(rv_rows):
    RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})/{FXI}*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in EXP)
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!K{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}/{FXI}*Val!B{VR['sh']}-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=Val!B{VR['emkt']}/Val!D{VR['rv']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['pe_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------------------------------------------------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司展望與市場共識（公司只給定性展望、沒有數字指引；共識為 Interested-party，只作參照、不作基準；找不到者寫「未找到」）。口徑不同者不判定差異。"
RCR = {}
rec_rows = [
 ("h1", "1. 合併層：FY2026（情境 B；公司展望為定性）", None),
 ("rev26", "營收（£M）：公司無數字指引；賣方共識營收 10.1B（£；StockAnalysis 2026-11-25，S&P Global 資料）", ("=PL!E%d" % STR["營收"], "未找到", "未找到", 10100, "共識為 Interested-party，口徑可比性未驗；不反推；公司 2026-10-22 展望：全年基礎營收成長強勁")),
 ("gr26", "營收年增率（reported，英鎊）：H1 2026 reported +2.7%（4,871÷4,741）至基礎 +7%（前九個月）", ("=PL!E%d" % STR["營收年增率"], 4871 / 4741 - 1, 0.07, "未找到", "H1 reported 與基礎之差約 4 點（匯率約 −2、組合與處分約 −2；H1 簡報）；下半年是否延續為模型假設（gh2_*）；公司展望只作參照")),
 ("aop26", "調整後營業利益（£M）：公司無數字指引；展望為 Risk、STM、Legal 利潤成長高於營收成長", ("=PL!E%d" % PR["B"]["aop"], "未找到", "未找到", "未找到", "共識 EPS 見下列；調整後營業利益共識未找到（付費牆）")),
 ("capex26", "資本支出占營收：公司典型平均約 5%（2025 簡報）；H1 2026 約 6%", ("=In!E%d" % IR["capex_pct"], 0.05, 0.06, "未找到", "模型含租賃本金約 0.3 個百分點；現金資本支出口徑略低")),
 ("h2", "2. 共識（口徑不同，不判定）", None),
 ("c1", "EPS 共識（調整後）2026：1.42 英鎊（高 1.51、低 1.39；16 位分析師；StockAnalysis 2026-11-25）", ("—", None, None, 1.42, "本模型為 IFRS 稀釋 EPS，不與調整後共識直接比較；FY2027 共識未取得（付費牆）")),
 ("c2", "賣方平均目標價：US$45.9（低 31、高 57、中位 49.7；4 家；StockAnalysis 2026-11-25，S&P Global）", ("=Val!B%d" % VR["tp"], None, None, 45.9, "只有 4 家；2026-12-07 之後的更新未取得")),
]
r = 3
for k, lab, spec in rec_rows:
    RCR[k] = r
    Rc.cell(r, 1, lab)
    if spec is None:
        Rc.cell(r, 1).font = BOLD
        for j, h in enumerate(["本模型", "展望低", "展望高", "共識", "說明"], 2): Rc.cell(r, j, h).font = BOLD
    else:
        for j, v in enumerate(spec, 2):
            if v is not None: Rc.cell(r, j, v)
    r += 1
Rc.cell(r + 1, 1, "3. 同業日期與口徑").font = BOLD
Rc.cell(r + 2, 1, "同業 P／S 價格日 " + PPD + "（收盤價讀 data/px/" + PXF + "，股數與 TTM 營收讀 data/px/peer_fundamentals_" + PPDATE + ".csv；逾期 " + str(PP["n_stale"]) + " 家）；家數 6，少於 8 不做迴歸；WKL 只有半年資料，歷史 PS 以涵蓋期間計有效（10 個半年點涵蓋約 5 年），rel_mult 基準＝PS 讀數（PSG 取不到；診斷見 README）。未取得 NTM 口徑倍數，以 TTM 代理。")
Rc.cell(r + 3, 1, "4. 最新已公布財報為 2026 上半年（截至 2026-06-30，2026-07-23 公布）；2026-10-22 交易更新只有基礎營收成長率（前九個月）；FY2026 全年業績預計 2027-02 公布。")
Rc.cell(r + 4, 1, "5. 分部口徑：2025 年報起 Print & print-related 單列（FY2023、FY2024 已重編）；FY2021–FY2022 的 Print 含在 STM 與 Legal 內，與重編後不可逐項比較。基礎成長（underlying）為公司定義（固定匯率並排除併購與處分），與英鎊報表成長不同。")
Rc.cell(r + 5, 1, "6. 未找到清單：見 README「未找到／未查」與 research_relx.md 第 9 節；另 GenAI 營收與占 ACV 比例的書面揭露、token 量與推論成本金額、客戶或席位數、2026-11-30 的流通股數、重編前後 FY2027 共識皆未找到。")
Rc.cell(r + 7, 1, "7. 其他對照與註記").font = BOLD
Rc.cell(r + 8, 1, "Lexis+ 含 Protégé 採用：CFO（2026-10-22）「美國市場採用逾 50%（以營收加權）」、CEO（2026-07-23）「新銷售價值約 90%、續約價值約 3/4」；Interested-party 口述，定義與涵蓋範圍未揭露；STM 的 LeapSpace「營收影響不重大」。")
Rc.cell(r + 9, 1, "CFO（2026-07-23）：token 成本不到整體成本基礎的 1%；整體成本基礎約 £6.3B（營收 9,720−調整後營業利益 3,417）→ 約 £63M 上限；模型以基準 tok_k 與 Sol 混合價計算的推論成本見 Seg 頁。")
Rc.cell(r + 10, 1, "債務成本對照：2025-03 發行美元 5 年期 4.75%、10 年期 5.25%（Verified）；2026 上半年平均毛債務利率 3.6%；模型 kd＝英國 10 年期 rf＋利差 1.0%（Assumed；本版 " + format((MP["value"] + 0.01) * 100, ".2f") + "%）。")
Rc.cell(r + 6, 1, "評價日（" + PXS + "）與資產負債表日（2026-06-30）之間 %d 天的自由現金流、買回與已發放的中期股利，v0.2 起已滾進淨現金（Val 頁；自由現金流取 2025 下半年實績按天數比例，買回取公司公告，股利列類債）。永續價值折現期用實際日數。" % (PXD - datetime.date(2026, 6, 30)).days)
RCR["dom_h"] = r + 12
Rc.cell(r + 12, 1, "8. 主導變數反解：使加權目標價＝現價所需的值（整本重算割線法；原則第 4 條；不是評等門檻）").font = BOLD
for j, h in enumerate(["基準值", "反解值", "單位", "說明"], 2): Rc.cell(r + 13, j, h).font = BOLD
kq = json.load(open(KREQ, encoding="utf-8")) if KREQ else None
for i_, row_ in enumerate(kq["rows"] if kq else []):
    for j, v in enumerate([row_["base"], row_["solved"], row_["unit"], row_["note"]], 2): Rc.cell(r + 14 + i_, j, v)
    Rc.cell(r + 14 + i_, 1, row_["label"])
nk = len(kq["rows"]) if kq else 0
if kq: Rc.cell(r + 14 + nk, 1, "反解結果對應輸入指紋 " + str(kq["fingerprint"]) + "；" + ("與本檔一致" if kq["fingerprint"] == fp0 else "與本檔不一致（過期，須重跑）"))
Rc.cell(r + 14 + nk + 2, 1, "9. DCF 股票薪酬加回對照（不進加權目標價）").font = BOLD
Rc.cell(r + 14 + nk + 3, 1, f'="DCF（股票薪酬加回）每股價值（評價日）：情境 A／B／C＝"&TEXT(Val!C{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!D{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!E{VR["sb_vps0"]},"0.00")&" 美元；不加回＝"&TEXT(Val!C{VR["vps0"]},"0.00")&"／"&TEXT(Val!D{VR["vps0"]},"0.00")&"／"&TEXT(Val!E{VR["vps0"]},"0.00")&" 美元"')
Rc.cell(r + 14 + nk + 4, 1, f'="DCF（股票薪酬加回）目標價（情境加權）"&TEXT(Val!B{VR["sb_tp"]},"0.00")&" 美元，相對現價 "&TEXT(Val!B{VR["sb_up"]},"0.0%")&"；不加回 DCF 目標價 "&TEXT(Val!B{VR["dcf_tp"]},"0.00")&" 美元；股票薪酬占營收約 "&TEXT({I("sbc_pct")},"0.0%")&"（遠低於 G13 門檻 15%，G13 不適用）。"')

# ---------------------------------------------------------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "白話標籤欄為「驅動」。群組：Tokenomics 每 MW 持有成本（IF_HoldEcon；he_all）本模型不適用：資訊服務公司不持有算力，推論成本為向模型商購買。"
fp = fp0
BUILD_ID = f"relx-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（美元）", "投資建議"], 1):
    Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []; SEROW = {}
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); SEROW[(case["key"], case["side"])] = rr; rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用。psg_only 案：PSG 有效點 0（資料庫為 null），未列；相對倍數＝1.00 對照案列為 cm_adj 的「1.00」案（rel_one）。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------------------------------------------------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_PriceFresh／Cached／Out_Luna／Terra／Sol、IF_TaskTokFresh／Cached／Dec、IF_FullCostDefault_Sol（data/tokenomics_snapshot_v22.6.json；tk_names.txt）"),
            ("研究包", "software_ai/relx/data/research_relx.md、facts_relx.csv"),
            ("公司申報", "RELX 2026 上半年業績新聞稿與簡報（2026-07-23）；2026-10-22 交易更新與逐字稿；2025 年度業績新聞稿與簡報（2026-02-12）；2025 年報財務報表（2026-02-19）；2025 Form 20-F；官網 Key financial data 頁（2026-12-06 快取）"),
            ("同業倍數", "software_ai/data/relmult_hist/out/" + PPF + "（來源檔 peer_ps.d/" + PPDATE + "/relx.csv；價格＝" + PXF + "，股數與 TTM 營收見 data/px/peer_fundamentals_" + PPDATE + ".csv）；歷史相對倍數 out/relx.json（方法 " + RM_METHOD + "）"),
            ("市場資料", "現價與匯率：software_ai/data/px/" + PXF + "（RELX、FX_GBPUSD，" + PXS + "）；無風險利率：" + ("英國 10 年期（market_params 無 UK 列，自取 Trading Economics，" + MP["date"] + "，標 Interested-party；美國 10 年期 5.08% 為 Sens 對照）" if UK_SELF else "software_ai/data/market_params_" + PX.DATE + ".json（UK，" + MP["date"] + "）")),
            ("本版事前驗證", "未做（工作單 G11：本版未做先驗）")]
for i, (a, b2) in enumerate(src_rows, 3):
    So.cell(i, 1, a); So.cell(i, 2, b2)
So.cell(2, 1, "項目"); So.cell(2, 2, "內容")

# ---------------------------------------------------------------- README 頁
Rm = SH["README"]
Rm["A1"] = (f'="RELX 個股模型 v{VER}｜資料截止 "&TEXT({I("data_date")},"yyyy-mm-dd")&"（最新已公布財報為 2026 上半年，截至 2026-06-30）｜成品日 "&TEXT({I("build_date")},"yyyy-mm-dd")&"｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。報表幣別英鎊，目標價以美元表示（ADR 現價與 FX_GBPUSD）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
SB = SR["B"]
Rm["A3"] = (f'="命題：專有資料訂閱 × 模型替代。Risk、STM、Legal 營收＝客戶（量）指數 × 每客戶年費；AI 淨效果＝GenAI 產品加價與滲透的營收增量 − 通用模型與 AI 原生工具替代造成的客戶縮減 − 推論成本；Exhibitions（不受 AI 模型替代）與 Print 另列。情境 B 在 FY2032 的 AI 淨效果為 "&TEXT(Seg!K{SB["net"]}/1000,"0.00")&" 十億英鎊（營收增量 "&TEXT(Seg!K{SB["incr"]}/1000,"0.00")&" − 替代侵蝕 "&TEXT(Seg!K{SB["eros"]}/1000,"0.00")&" − 推論成本 "&TEXT(Seg!K{SB["inf"]}/1000,"0.00")&"）。"')
Rm["A4"] = "命題的可證偽指標：Legal 與 STM 的基礎營收成長（連續兩期低於 8% 與 5% 即須重估替代率）、Lexis+ 含 Protégé 採用比例與升級後支出提升、LeapSpace 等 STM AI 產品的營收貢獻、調整後營業利益率（含 LLM 成本）、token 成本占成本基礎比例（CFO 稱不到 1%）；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在替代率落在情境 A 到 C 區間、每 1,000 美元 GenAI 營收的 token 量 "&TEXT({I("tok_k")},"0")&" 百萬為 Assumed、價格取 Tokenomics 市場價且不降價、相對倍數取歷史 PS 讀數 "&TEXT({I("cm_adj")},"0.00")&" 的基準假設下）："&{VB("rec")}&"；估值評等 "&{VB("val_rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（匯率 "&TEXT({VB("fx")},"0.0000")&"，"&TEXT({I("fx_date")},"yyyy-mm-dd")&"），上檔空間 "&TEXT({VB("up")},"0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）；收支關卡（FY2027–FY2031 自由現金流扣股利合計，情境 B）"&TEXT({VB("gate_b")}/1000,"0.0")&" 十億英鎊"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 落差 "&TEXT({VB("d_tot")},"0.0")&" 美元＝股票薪酬 "&TEXT({VB("d_sbc")},"0.0")&"、淨債務口徑 "&TEXT({VB("d_lev")},"0.0")&"、倍數與口徑殘差 "&TEXT({VB("d_mult")},"0.0")&"。"')
Rm["A7"] = (f'="二、情境 B FY2026 營收 "&TEXT(PL!E{STR["營收"]}/1000,"0.00")&" 十億英鎊（reported 年增 "&TEXT(PL!E{STR["營收年增率"]},"0.0%")&"；上半年 reported +2.7%、基礎 +7%；賣方共識 10.1B，Interested-party）；AI 暴露三分部 FY2027 營收年增 "&TEXT(Seg!F{SB["big3"]}/Seg!E{SB["big3"]}-1,"0.0%")&"（其中匯率換算 "&TEXT(Seg!B3-1,"+0.0%;-0.0%")&"；FY2026 "&TEXT(Seg!E{SB["big3"]}/Seg!D{SB["big3"]}-1,"0.0%")&"）；Exhibitions 不受 AI 模型替代，FY2026 reported "&TEXT(Seg!E{SB["exh"]}/Seg!D{SB["exh"]}-1,"0.0%")&"。"')
Rm["A8"] = (f'="三、情境 B FY2032 推論成本全額 "&TEXT(Seg!K{SB["inf"]}/Seg!K{SB["genai_rev"]},"0.0%")&" 占 GenAI 產品營收（公司未揭露 token 量，tok_k 為承重 Assumed，基準 "&TEXT({I("tok_k")},"0")&"，區間見 Sens；CFO 稱 token 成本不到整體成本基礎的 1%）；以模型商全成本計僅約 "&TEXT(Seg!K{SB["inf_full"]}/Seg!K{SB["genai_rev"]},"0.0%")&"（只作下限對照）。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、上檔空間 "&TEXT({VB("u_tot")},"0.0%")&"＝DCF 貢獻 "&TEXT({VB("u_dcf")},"0.0%")&"＋未調整 Comparable 貢獻 "&TEXT({VB("u_comp")},"0.0%")&"＋相對倍數調整貢獻 "&TEXT({VB("u_adj")},"0.0%")&"；相對倍數 rel_mult＝"&TEXT({I("cm_adj")},"0.00")&"（歷史 PS 讀數，過去五年最高 "&TEXT(In!F{IR["cm_adj"]},"0.00")&"；PSG 讀數取不到；Sens 另列 1.00 對照案），套在同業中位 P／S 上（口徑一致，G6）；本公司現行 P／S 為同業中位數的 "&TEXT({VB("pe_ratio")},"0.00")&" 倍。"')
Rm["A12"] = "v1.3 展示層"
_up, _tp, _px = VB("up"), VB("tp"), VB("px")
Rm["B30"] = f"=MIN(ABS({_up}-0.5),ABS({_up}-0.25),ABS({_up}+0.25),ABS({_up}+0.5))*100"
Rm["B31"] = f"=(((0.75*{_px}-{I('w_dcf')}*{VB('dcf_tp')})/(1-{I('w_dcf')})))/{VB('comp_tp')}*{I('cm_adj')}"
_s_lo = SEROW.get(("cm_adj", "低")); _s_one = SEROW.get(("cm_adj", "1.00"))
_lo_txt = (f'TEXT(Sens!D{_s_lo},"0.00")&" 美元、評等"&Sens!I{_s_lo}' if _s_lo else '"（未跑）"')
_one_txt = (f'TEXT(Sens!D{_s_one},"0.00")&" 美元、評等"&Sens!I{_s_one}' if _s_one else '"（未跑）"')
Rm["A30"] = (f'="評等邊界說明：加權上檔空間 "&TEXT({_up},"+0.0%;-0.0%")&"，距放空邊界（−25%）"&TEXT(B30,"0.0")&" 個百分點。成立條件：評等中立只在加權目標價高於現價的 75%（"&TEXT(0.75*{_px},"0.00")&" 美元）時成立；其餘輸入為基準時，相對倍數低於約 "&TEXT(B31,"0.000")&"（基準 "&TEXT({I("cm_adj")},"0.000")&"，歷史 PS 讀數）評等即轉放空；只動這一個輸入的 Sens 低端 {RM["sens"]["low"]:.3f} 讀數 "&{_lo_txt}&"；相對倍數＝1.00 對照案 "&{_one_txt}&"。重判觸發點：(1) 現價高於 "&TEXT({_tp}/0.75,"0.00")&" 美元（較現價 "&TEXT({_tp}/0.75/{_px}-1,"+0.0%;-0.0%")&"）；(2) 每週換價後同業中位 P／S 下降使 Comparable 目標價下修；(3) FY2026 全年業績（預計 2027-02）使營收或利潤率偏離本模型；任一發生即重跑。"')
Rm["A13"] = (f'="RELX："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"0.0%")&"）；本版未做事前驗證。"&IF(B30<5," 加權上檔距放空邊界只差 "&TEXT(B30,"0.0")&" 個百分點（成立條件與重判觸發點見估值章）。","")')
Rm["A14"] = "本版要點"
Rm["A15"] = "官方報告分部四個（Risk、Scientific, Technical & Medical、Legal、Exhibitions）加 2025 年報起單列的 Print & print-related（衰退中）；Exhibitions 不受 AI 模型替代，預測與 AI 命題分開；調整後營業利益與未分配成本在 Print 列合併揭露。"
Rm["A16"] = "命題變數（客戶指數、年費溢價 prem、GenAI 占 ACV 比例 s（Legal、STM、Risk 各自）、暴露係數 e、tok_k）為本模型自建，標「待 unit_economics 擴充」；公司不揭露客戶或席位數，營收只能以指數表示；GenAI 占 ACV 比例未揭露（只有 Legal 美國採用逾 50% 的口述）。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.6 快照（價格為 IF_Price*_Sol 依 workload 混合，標類比），不自行估 token 價格；公司未揭露推論成本金額（CFO：不到成本基礎的 1%），tok_k 為承重 Assumed。"
Rm["A18"] = "未做事項：事前驗證（本版跳過）；三層基準協調不適用：非 Siliconomics 覆蓋；Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照不適用：RELX 不自建算力；併購與處分不入預測。"
Rm["A19"] = (f'="DCF（股票薪酬加回）每股價值（情境 B，評價日）"&TEXT({VB("sb_vps0","D")},"0.00")&" 美元、目標價（情境加權）"&TEXT({VB("sb_tp")},"0.00")&" 美元（相對現價 "&TEXT({VB("sb_up")},"0.0%")&"），不加回的 DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&" 美元；僅作對照，不進加權目標價。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價與匯率 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率（英國 10 年期）日期 "&TEXT({I("rf_date")},"yyyy-mm-dd")&IF(NETWORKDAYS({I("rf_date")},{I("px_date")})-1>2,"（逾期）","（相差 "&(NETWORKDAYS({I("rf_date")},{I("px_date")})-1)&" 個交易日）")&"；同業 P／S 價格日 "&TEXT(MIN(Val!E{VR["pe1"]}:E{VR["pe6"]}),"yyyy-mm-dd")&" 至 "&TEXT(MAX(Val!E{VR["pe1"]}:E{VR["pe6"]}),"yyyy-mm-dd")&"，逾期 "&COUNTIF(Val!H{VR["pe1"]}:H{VR["pe6"]},"逾期")&" 家；股數取 2026-12-01 投票權公告，淨債務取 2026-06-30 半年報並滾到評價日（加下半年自由現金流、減已支付買回、美元債依現匯重估）；財報最新期為 2026 上半年，2026-10-22 交易更新只有成長率。"')
Rm["A22"] = (f'="主要失效條件（可觀察）：Legal 基礎營收成長連續兩期低於 8%；Lexis+ 含 Protégé 採用比例停滯；STM 投稿量成長轉負或 AI 產品未帶來營收；Exhibitions 中東影響擴大；每 1,000 美元 GenAI 營收的推論成本超過本頁基準 "&TEXT(Seg!K{SB["inf"]}/Seg!K{SB["genai_rev"]},"0.0%")&"。"')
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("通用模型與 AI 原生法律與研究工具替代（Harvey、Legora、Anthropic 與 OpenAI 的專業外掛）", "是", "rho 三情境與暴露係數（Legal 1.0、STM 0.6、Risk 0.3）", "Legal 與 STM 基礎成長、Lexis+ 採用比例"), ("推論成本侵蝕利潤率", "是", "tok_k、ptok 與 Tokenomics 市場價", "分部調整後營業利益率；token 成本占成本基礎比例"),
         ("定價模式（訂閱為主；Legal 84%、STM 78%、Risk 38%）與升級新平台的支出提升", "部分", "以每客戶年費溢價 prem 與 GenAI 占比代理；升級幅度未揭露", "升級客戶的支出提升、續約價值中新平台占比"), ("Exhibitions 中東活動風險與活動日程", "部分", "單列成長 g_exh 與 H2 假設；不納入 AI 命題", "Exhibitions 基礎成長（前九個月 +4%）、中東影響約 3 點"), ("英國庫藏股買回與槓桿（淨債務／EBITDA 2.3 倍；目標 2.0–2.5 倍）", "部分", "股數取 12-01 投票權公告；淨債務由 6-30 滾到評價日（已扣下半年買回 £500M）；2027 年新計畫未計", "每月 Total Voting Rights 公告、淨債務／EBITDA")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "gh2_*、gs_*、pu_*、e_*、rho_A／B／C、ds0_A／B／C、prem_A／B／C、s_end26_*、adopt_*、tok_k、ptok、px_dec、g_exh、g_prt", "分部營收（客戶指數×年費；Exhibitions 與 Print 單列）、GenAI 營收、推論成本、AI 淨效果", "客戶指數 × 每客戶年費（含 GenAI 溢價）−替代 → 三分部；GenAI 營收 × token × 市場價 → 推論成本"),
      ("PL", "m_*（TTM 利潤率）、mh2_*、da_ratio、acq_*、adj_oth、capex_pct、wc_k、tax、oth_run", "調整後營業利益、EBITDA、營業利益、FCFF、淨利、EPS", "分部營收 × 利潤率 − 超額推論成本 → 調整後營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、ps_peer、fx", "WACC、DCF、Comparable、加權目標價（美元）、評等", "FCFF 折現（英鎊）＋同業 P／S × rel_mult × TTM 營收 → 加權 → 乘匯率"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.3（2026-12-29）：淨債務匯率重估改依年報的債務幣別（美元約 38%、歐元約 56%），不再假設全為美元；加計其他投資 159 百萬英鎊；補入兩項歐元選擇權計畫。v0.2（2026-12-24）：營收與換算匯率改同一口徑（美元營收依現匯換英鎊、美元債重估）；股數與淨現金滾到評價日；同業法改除基本股數、不再扣非控制權益；同業中位改用持續經營口徑的 SPGI、TRI；逐項影響見 README.md。v0.1（2026-12-07，G16）首版；垂直資訊樣板複製（Thomson Reuters）；報表幣別英鎊、現價為 NYSE ADR 美元；市場輸入讀資料檔（2026-12-04）；英國 10 年期公債殖利率因 market_params 無 UK 列而自取；未做事前驗證。"
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
for name, rng in (("PL_hdr", "PL!$C$5:$K$5"),):
    wb.defined_names[name] = DefinedName(name, attr_text=rng)
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "QQ": QQ, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
