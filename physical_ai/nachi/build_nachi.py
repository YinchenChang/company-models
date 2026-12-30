# 不二越 Nachi-Fujikoshi（6474.T）個股模型 v0.2 — AI實體應用 Project（線 2a 工業機器人；另有工具、工具機、軸承、油壓、特殊鋼）
# 用法：python3 physical_ai/nachi/build_nachi.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
# 會計年度：11 月決算，日本基準；FY2026＝2025-12-01～2026-11-30（公司稱 2026年11月期／2026年度）。
# 金額：十億日圓（¥B）；股數：百萬股；EPS、股價：日圓。
# 結構：README、In、Hist、Q（事業別實績與公司計畫）、PL（三情境：命題模組（機器人）→ 官方分部與產品子列 → 標準損益表 → 現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 多角化：機器人（實體 AI 分部）占營收約一成，照建整家模型；比重寫在 README、Val 與「對帳」頁。
# 本模型適用 docs/plan/高不確定性預估工作原則.md；DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md（評價日 2026-08-31＝最近取得的資產負債表日）。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261224"
NAME = f"{DATE}_不二越個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
TS25 = "公司 2025年11月期 決算短信〔日本基準〕（連結）（2026-01-08）https://www2.jpx.co.jp/disc/64740/081220260108530497_tse-acedjpsm-64740-20260108530497-ixbrl.htm"
TS2Q = "公司 2026年11月期 第2四半期（中間期）決算短信〔日本基準〕（連結）（2026-07-14）https://www2.jpx.co.jp/disc/64740/081220260713592304_tse-scedjpsy-64740-20260713592304-ixbrl.htm"
GAIYO = "公司 2026年11月期 中間決算概要（2026-07-14；事業別營收與營業利益、通期計畫、受注、匯率）https://www.nachi-fujikoshi.co.jp/dcms_media/other/20260714_2.pdf"
EDB = "EDINET DB 不二越 FY2026 第 3 季決算摘要（公司決算短信 2026-10-05 的轉述；億日圓精度）https://edinetdb.jp/company/E01603/earnings/FY2026-Q3"
SAI = "stockanalysis.com Nachi-Fujikoshi income statement（資料商標準化口徑；頁面 2026-11-29）https://stockanalysis.com/quote/tyo/6474/financials/income-statement/"
SAB = "stockanalysis.com Nachi-Fujikoshi balance sheet（最新欄 2026-08-31；頁面 2026-11-29）https://stockanalysis.com/quote/tyo/6474/financials/balance-sheet/"
SAC = "stockanalysis.com Nachi-Fujikoshi cash flow statement（頁面 2026-11-29）https://stockanalysis.com/quote/tyo/6474/financials/cash-flow-statement/"
SAS = "stockanalysis.com Nachi-Fujikoshi statistics（資料商；頁面報價日 2026-09-28）https://stockanalysis.com/quote/tyo/6474/statistics/"
SPLIT = "股票分割：2026-11-27 起 1 股分為 5 股（Business Insider Japan 2026-12 分割一覽 https://businessinsider.jp/article/2612-list-of-6-stocks-with-a-stock-split-around-nov-and-dec；Yahoo Finance 6474.T 分割紀錄 2026-11-27 5:1，markets/invest_map/data/closes_extra_20261222_strong.csv.splits.txt）；本模型每股數字一律換成分割後口徑（原值 ÷ 5，股數 × 5）"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
JGB10 = "日本財務省 國債金利情報 10 年：2026-11-02 2.817%（與本專案 Nabtesco、Fanuc、NSK、THK、SMC 模型同一取值，跨模型一致；逾期）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
OWN = "本專案其他個股模型（立場：內部估計，不是市場共識）"
L2A = "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx"

# ---------------- 線 2a 下游取數（以 ID 取數） ----------------
def line_vals():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L2A), data_only=True); ws = wb["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and k.startswith("IR."):
            out[k] = (ws.cell(r, 5).value, r, ws.cell(r, 8).value)
    return out
LV = line_vals()
LSC = {"A": ("hi", "高"), "B": ("base", "基準"), "C": ("lo", "低")}

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

# 產品子列：(鍵, 名稱, 所屬分部鍵, FY2026 公司計畫, 成長族)
PROD = [("tool", "工具", "mt", 38.7, "gmt"), ("mach", "工作機械", "mt", 12.5, "gmt"), ("robo", "ロボット（機器人）", "mt", 31.4, None),
        ("bear", "ベアリング（軸承）", "pt", 88.5, "gpt"), ("hydr", "油圧機器", "pt", 47.3, "gpt"), ("carh", "カーハイドロリクス（車用油壓）", "pt", 18.6, "gpt"),
        ("stel", "特殊鋼", "ot", 16.15, "got"), ("misc", "その他", "ot", 1.85, "got")]
SEG = [("mt", "機械工具事業", 6.1), ("pt", "部品事業", 7.6), ("ot", "その他の事業", 1.6)]
SEGN = dict((k, n) for k, n, _ in SEG)

sec("A. FY2026（2026年11月期）錨點：公司計畫（2026-07-14 上修，2026-10-05 第 3 季決算維持；Interested-party）")
for k, n, sg, v, _f in PROD:
    inp(f"guid_{k}", f"公司計畫：FY2026 {n}營收（{SEGN[sg]}子列）", "¥B", None, v, None, "Interested-party", GAIYO + f"：通期計画 {n} {v*1000:,.0f} 百萬日圓",
        "H1 實績與前年同期見 Q 頁", CO)
inp("guid_rev", "公司計畫：FY2026 合併營收", "¥B", None, 255.0, None, "Interested-party", TS2Q + "：通期 255,000 百萬日圓（+8.1%；期初計畫 243,000）",
    "第 3 季累計 1,923 億日圓、進度 75.4%（" + EDB + "）", CO)
for k, n, v in SEG:
    inp(f"guid_op_{k}", f"公司計畫：FY2026 {n}營業利益", "¥B", None, v, None, "Interested-party", GAIYO + f"：通期計画 {n} 営業利益 {v*1000:,.0f} 百萬日圓", "", CO)
inp("guid_op", "公司計畫：FY2026 合併營業利益", "¥B", None, 15.3, None, "Interested-party", TS2Q + "：通期 15,300 百萬日圓（+56.6%；期初計畫 12,100）",
    "第 3 季累計 115 億日圓、進度 74.9%（" + EDB + "）；H1 增益要因：售價適正化 +20 億、操業度 +11 億、匯率 +9 億、材料漲價 −18 億（" + GAIYO + "）", CO)
inp("guid_ord", "公司計畫：FY2026 經常利益", "¥B", None, 13.3, None, "Interested-party", TS2Q + "：通期 13,300 百萬日圓", "第 3 季累計 109 億日圓（" + EDB + "）", CO)
inp("guid_ni", "公司計畫：FY2026 歸屬母公司淨利", "¥B", None, 7.5, None, "Interested-party", TS2Q + "：通期 7,500 百萬日圓；EPS 344.20 日圓", "第 3 季累計 66 億日圓、進度 88.4%（" + EDB + "）", CO)
inp("guid_eps", "公司計畫：FY2026 每股盈餘（分割後口徑）", "¥", None, 68.84, None, "Derived", TS2Q + "：344.20 日圓（分割前）÷ 5；" + SPLIT, "只用於現行前瞻 P/E 對照", CO)
inp("guid_da", "公司計畫：FY2026 折舊費", "¥B", None, 18.5, None, "Interested-party", GAIYO + "：通期計画 減価償却費 18,500 百萬日圓", "FY2025 實績 18,707；H1 8,852", CO)
inp("guid_cx", "公司計畫：FY2026 設備投資", "¥B", None, 16.0, None, "Interested-party", GAIYO + "：通期計画 設備投資 16,000 百萬日圓", "FY2025 實績 9,911（公司口徑）；H1 6,811；現金流量表資本支出 FY2025 8,213（" + SAC + "）", CO)
inp("divd_fy26", "FY2026 每股股利（期末一次；公司預想；分割後口徑）", "¥", None, 22.0, None, "Derived", TS2Q + "：期末 110 日圓（分割前；期初預想 100）÷ 5；" + SPLIT, "FY2025 實績 100（分割前）", CO)
inp("gm_fy26", "FY2026 毛利率（毛利 ÷ 營收）", "%", 0.225, 0.235, 0.245, "Assumed",
    "公司未給毛利計畫；FY2025 22.45%、截至 2026-05 的近 12 個月 23.49%（" + SAI + "）", "只決定毛利與銷管費用的拆分；營業利益由分部利益加總，不受本列影響")
inp("nci_fc", "非支配股東損益（FY2026 起每年）", "¥B", -0.2, 0.1, 0.4, "Assumed", "FY2023 0.037、FY2024 −0.603、FY2025 −0.063（" + TS25 + "；" + SAI + "）", "公司未給計畫")
inp("extr_fy26", "FY2026 特別損益淨額", "¥B", -1.0, 0.0, 0.5, "Assumed", "公司未給計畫；FY2024 +0.493、FY2025 −0.258（特別利益含投資有價證券出售益，特別損失含結構改革費用；" + TS25 + "）", "FY2026 所得稅由計畫淨利反推，本列只改變稅與特別損益的拆分")
inp("g_anc", "FY2026 實績相對公司計畫（營收、營業利益、淨利同比例）", "%", -0.03, 0.0, 0.03, "Assumed", "基準＝公司計畫（第 3 季累計進度營收 75.4%、營業利益 74.9%）", "年度於 2026-11-30 結束，實績預計 2027-01 公布；低／高 ±3%")

sec("B. 命題模組：機器人營收＝前一年 ×（全球工業機器人裝機年增；線 2a 下游取數）×（1＋不二越份額與價格年變化）×（1＋FY2027 循環偏離）")
for y in range(2026, 2033):
    for s in SC:
        code, nm = LSC[s]
        v, row, src = LV[f"IR.inst.global.{y}.{code}"]
        inp(f"inst_fy{str(y)[2:]}_{s}", f"情境 {s}：全球工業機器人裝機（含協作）{y}（線 2a；{nm}情境）", "台", None, v, None, "Derived",
            f"{L2A} 下游取數!E{row}（ID IR.inst.global.{y}.{code}；線模型來源格 {src}）", "IFR 新裝機口徑、日曆年；本模型以日曆年對 11 月期會計年度（相差一個月）；只取年增率")
for s, v, lo, hi, note in (("A", 0.02, None, None, "樂觀：FY2026 公司計畫機器人 +24.4%，高於線 2a 2026 基準裝機年增（+8.6%），份額回升延續"),
                           ("B", 0.0, -0.03, 0.03, "基準：份額與價格持平；公司機器人營收歷史只有 FY2025（250 億日圓）與 FY2026 計畫兩點，份額趨勢未取得"),
                           ("C", -0.03, None, None, "保守：中國國產品牌占中國裝機 55%（線 2a 下游取數 IR.share.china_domestic.2025），日系中小整機廠在中國承壓")):
    inp(f"shr_{s}", f"情境 {s}：不二越機器人份額＋價格年變化（FY2027–FY2032 每年）", "%/年", lo, v, hi, "Assumed", note, "與線模型無對應變數（線 2a 不給個別廠商份額）")
for s, v, lo, hi, note in (("A", 0.05, None, None, "樂觀：受注延續（JARA 訂單 ÷ 生產連續四季 > 1.1；線 2a 追蹤指標!H5:H8）"),
                           ("B", 0.0, -0.08, 0.08, "基準：無偏離；H1 FY2026 機器人營收 139 億日圓只達通期計畫 314 億的 44%，H2 需 175 億"),
                           ("C", -0.10, None, None, "保守：汽車產線投資回落；FY2025 機械工具營收因中國機器人需求減少而 −5.3%（" + TS25 + "）")):
    inp(f"rcyc_{s}", f"情境 {s}：FY2027 機器人營收相對線 2a 裝機年增的循環偏離（只作用於 FY2027）", "%", lo, v, hi, "Assumed", note,
        "自設值，與線模型不一致：線 2a 低情境沒有負成長年，本列補上單一公司的循環下行")

sec("C. 其他產品線營收年增（同一分部內的非機器人子列同一成長率；FY2027 與 FY2028–FY2032 兩段）")
GTXT = {
    "gmtn": ("FY2027", "工具、工作機械", (0.06, 0.03, -0.05), (-0.02, 0.07), "FY2026 計畫：工具 +13.3%（北美需求）、工作機械 −10.7%（" + GAIYO + "）"),
    "gmtl": ("FY2028–FY2032", "工具、工作機械", (0.04, 0.025, 0.01), (0.0, 0.04), "名目機械需求；無公司中期數字（未取得）"),
    "gptn": ("FY2027", "部品（軸承、油壓、車用油壓）", (0.05, 0.02, -0.04), (-0.02, 0.05), "FY2026 計畫：軸承 +3.6%、油壓機器 +19.0%、車用油壓 −15.8%（" + GAIYO + "）"),
    "gptl": ("FY2028–FY2032", "部品（軸承、油壓、車用油壓）", (0.035, 0.02, 0.005), (0.0, 0.035), "名目車產與建機、產機需求；無公司中期數字（未取得）"),
    "gotn": ("FY2027", "其他（特殊鋼等）", (0.05, 0.02, -0.05), (-0.03, 0.05), "FY2026 計畫：特殊鋼 +22.9%（" + GAIYO + "）"),
    "gotl": ("FY2028–FY2032", "其他（特殊鋼等）", (0.03, 0.015, 0.0), (0.0, 0.03), "無公司中期數字（未取得）"),
}
for f, (yl, who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{who}營收年增 {yl}", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 約 2–7pt 設定", "")

sec("D. 損益結構（日本基準；分部營業利益 → 合併營業利益；毛利與銷管為拆分）")
inp("mm_mt", "機械工具事業邊際營業利益率（Δ分部營業利益 ÷ Δ分部營收，相對 FY2026）", "x", 0.08, 0.15, 0.25, "Assumed",
    "FY2025→FY2026 計畫：(6.1 − 4.279) ÷ (82.6 − 73.407) ＝ 19.8%（Derived；" + GAIYO + "）", "基準 15%。核對：公司第 3 季決算概要（2026-10-05）https://www.nachi-fujikoshi.co.jp/dcms_media/other/20261005_jp2.pdf：前三季營業利益 3.810 對去年同期 2.498、營收 60.6 對 54.6 → 邊際 21.7%（Derived）；第 3 季單季利益率 7.5%，已高於全年計畫的 7.4%。全公司操業度貢獻 2.6 十億日圓 ÷ 扣除售價後的營收增量約 13.9 ≒ 19%；營收下滑的 FY2023→24 為 21%、FY2023→25 為 7%。取 15% 是刻意低於今年實績，扣掉售價與循環初段的一次性效果")
inp("mm_pt", "部品事業邊際營業利益率", "x", 0.05, 0.12, 0.25, "Assumed",
    "FY2025→FY2026 計畫：(7.6 − 4.998) ÷ (154.4 − 147.255) ＝ 36.4%（Derived；含售價適正化與結構改革的一次性改善）", "基準 12%。核對：公司第 3 季決算概要（2026-10-05）https://www.nachi-fujikoshi.co.jp/dcms_media/other/20261005_jp2.pdf：前三季營業利益 5.950 對去年同期 3.700、營收 117.1 對 108.5 → 邊際 26.3%（Derived；含漲價）；第 3 季單季利益率 5.5%，已高於全年計畫的 4.9%。取 12% 約為今年實績的一半，保守理由同機械工具")
inp("mm_ot", "其他事業邊際營業利益率", "x", 0.05, 0.12, 0.25, "Assumed",
    "FY2025→FY2026 計畫：(1.6 − 0.480) ÷ (18.0 − 15.240) ＝ 40.6%（Derived；操業度回升）", "基準取 12%")
for s, v, lo, hi in (("A", 0.005, None, None), ("B", 0.0, -0.01, 0.005), ("C", -0.010, None, None)):
    inp(f"madj_{s}", f"情境 {s}：FY2027 起各分部營業利益率額外調整（售價、材料、中國同業競爭）", "pt", lo, v, hi, "Assumed",
        "合併營業利益率：FY2021 6.4%、FY2022 6.6%、FY2023 4.5%、FY2024 2.8%、FY2025 4.1%、FY2026 計畫 6.0%（" + SAI + "；" + TS2Q + "）", "C：材料漲價無法轉嫁、中國價格競爭")
inp("sga_el", "銷管費用對營收的彈性（費用年增 ÷ 營收年增）", "x", 0.3, 0.5, 0.8, "Assumed", "銷管費用 FY2023 43.962、FY2024 43.623、FY2025 43.176（營收下滑時幾乎不動；" + TS25 + "）",
       "只決定毛利與銷管費用的拆分，不影響營業利益")
inp("nonop", "營業外損益淨額（FY2027 起；經常利益 − 營業利益）", "¥B", -2.5, -1.8, -1.0, "Assumed", "FY2026 計畫隱含 −2.0（＝13.3 − 15.3，Derived）；FY2025 −1.403、FY2024 −2.400（" + TS25 + "）", "有息負債約 950 億日圓，利息費用 FY2025 1.07")
inp("extr_fc", "特別損益淨額（FY2027 起）", "¥B", -0.5, 0.0, 0.3, "Assumed", "FY2023 −0.029、FY2024 +0.493、FY2025 −0.258（" + SAI + "）", "投資有價證券出售益與結構改革費用互抵，基準 0")
inp("tax_w", "有效稅率（FY2027 起；NOPAT 亦用）", "%", 0.31, 0.36, 0.42, "Assumed", "實績 FY2023 40.9%、FY2024 41.9%、FY2025 36.1%（" + SAI + "）；FY2026 計畫隱含約 43%（(13.3 − 7.5 − 0.1) ÷ 13.3，Derived）",
    "日本法定實效約 30.6%；歷史偏高（海外虧損子公司未認列稅損，原因未查核）")

sec("E. 現金流與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.062, 0.068, 0.073, "Derived", "FY2026 計畫 18.5 ÷ 255.0 ＝ 7.3%；FY2025 18.707 ÷ 235.903 ＝ 7.9%（" + GAIYO + "）", "設備投資連年低於折舊，折舊率緩降（Assumed）")
inp("fc_cx", "資本支出 ÷ 營收（FY2027 起）", "%", 0.050, 0.063, 0.075, "Assumed", "FY2026 計畫 16.0 ÷ 255.0 ＝ 6.3%；FY2025 公司口徑 9.911（4.2%）、FY2023 現金流量表 16.387（6.2%）（" + GAIYO + "；" + SAC + "）", "公司中期設備投資計畫未取得")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.30, 0.45, 0.55, "Derived", "2026-08-31：（應收 65.350＋存貨 72.826 − 應付 24.085）＝114.1，約為近 12 個月營收的 45%（" + SAB + "）",
    "FY2025 年底為 99.6（63.697＋68.291 − 32.369）；2025-11 → 2026-08 已增加 14.5，高於模型 FY2026 全年值（見 README 限制）")
inp("pay_r", "配息率（FY2027 起；股利 ÷ 歸屬母公司淨利）", "%", 0.25, 0.33, 0.40, "Assumed", "FY2026 預想 110 ÷ 344.20 ＝ 32%；FY2025 100 ÷ 233.48 ＝ 43%；公司方針為安定配當（" + TS25 + "）", "只進收支關卡，不進 DCF；自家股買回（FY2025 36.9 億日圓）不計入收支關卡")

sec("F. 估值輸入（評價日 2026-08-31＝最近取得的資產負債表日；目標時點 2027-11-20）")
inp("px", "股價（2026-11-20 收盤；分割調整）", "¥", None, 899.0, None, "Verified", YCL + "：6474.T 2026-11-20 收盤 4,495（分割前）；Yahoo 分割調整後 899（markets/invest_map/data/closes_extra_20261222_strong.csv）", "未還原股利。資料商頁面 2026-09-28 報價 5,530；之後全球 AI 與機械股回落")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_iss", "已發行股數（含自己株式；分割後口徑）", "百萬股", None, 124.596715, None, "Derived", TS2Q + "：24,919,343 股（分割前）× 5；" + SPLIT, "")
inp("sh_trs", "自己株式（2026-05-31；分割後口徑）", "百萬股", None, 15.61553, None, "Derived", TS2Q + "：3,123,106 股（分割前；2025-11-30 3,140,988）× 5", "2026-06 以後的買回未取得")
inp("sh_v", "評價日股數（已發行 − 自己株式）", "百萬股", None, "=sh_iss-sh_trs", None, "Derived", "DCF 標準規格第 3 節；潛在股式調整後 EPS 公司未列（無稀釋性證券）", "資料商 21.80 百萬股（分割前口徑，× 5 ＝ 109.0；" + SAS + "）")
inp("cash_v", "現金及約當現金（2026-08-31）", "¥B", None, 39.006, None, "Verified", SAB + "：39,006 百萬日圓", "資料商轉錄第 3 季決算短信，未直接對照原文")
inp("debt_v", "有息負債（2026-08-31；短期 31.952＋一年內到期長期 12.275＋長期 50.867）", "¥B", None, "=31.952+12.275+50.867", None, "Verified", SAB + "：總負債 95,094 百萬日圓",
    "公司口徑有利子負債 2026-05-31 94,104（" + GAIYO + "）")
inp("lease_v", "租賃負債代理（若未含在有息負債內）", "¥B", 0.0, 0.0, 3.1, "Assumed", "2026-08-31 資料商未單列租賃負債（未取得）；FY2025 年底租賃負債 1.165＋1.943 ＝ 3.1（" + TS25 + "）", "高案 3.1")
inp("inv_v", "投資有價證券（2025-11-30 帳面）", "¥B", None, 29.619, None, "Verified", TS25 + "：投資有価証券 29,619 百萬日圓（2024-11-30 27,102）", "2026-08-31 數字未取得；資料商「長期投資」54.6 含退休給付資產等，不採用")
inp("inv_k", "投資有價證券計入比例（稅後、流動性折價）", "x", 0.0, 0.7, 1.0, "Assumed", "基準 0.7：出售利得課稅約三成；公司 FY2024–25 每年出售並認列出售益 31–36 億日圓（" + SAI + "）", "低案 0＝不計非營業資產")
inp("mi_v", "非支配股東權益（2026-08-31）", "¥B", None, 3.792, None, "Verified", SAB + "：3,792 百萬日圓", "帳面值，未調整為市值")
inp("stub_frac", "Stub 期（2026-08-31 → FY2026 年底 2026-11-30）占 FY2026 FCFF 比例", "年", None, "=(DATE(2026,11,30)-DATE(2026,8,31))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac")
inp("rf", "無風險利率（日本 10 年期國債）", "%", None, 0.02817, None, "Verified", JGB10, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "日本國家風險溢酬", "%", None, 0.0091, None, "Verified", "Damodaran 國家風險溢酬（2026-01-05）：日本 0.91%（與本專案日本個股同值）", "")
inp("beta", "β（不二越、NSK、THK 5 年 β，Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*0.64+0.33,0.67*0.55+0.33,0.67*0.76+0.33)", "=E{r}+0.3", "Derived",
    SAS + "：不二越 5 年 β 0.64；NSK 0.55、THK 0.76（physical_ai/nsk 模型 In!beta 說明）", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt；FY2025 利息費用 1.072 ÷ 有息負債約 86 ＝ 1.2%（" + SAI + "），取較保守", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt）", "pt", -0.01, 0.0, 0.02, "Assumed", "負債占資本約一半，WACC 低；高案 +2pt 檢驗結論對折現率的依賴", "")
inp("dps_tgt", "評價日到目標時點之每股股利（FY2026 期末 22（分割後；分割前 110），2027-02 支付）", "¥", None, "=divd_fy26", None, "Assumed", TS2Q + "：期末 110；無中間配當", "FY2027 期末股利於 2028-02 支付，在目標時點之後")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,8,31))/365", None, "Derived", "2026-08-31 → 2027-11-20", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺不二越對同業的歷史前瞻 P/E 比值）", "第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業前瞻 P/E（2026-11-20 收盤 ÷ 該同業在本專案個股模型 README 所列情境 B 次年度 EPS；Comparable 取用年度 FY2028）")
PEERS = [("pe_fanuc", "Fanuc 6954（機器人、CNC）", 5047.0, 287.8, "physical_ai/fanuc/README.md「FY2027 情境 B … EPS 287.8」（3 月期，FY2027＝2028 年 3 月期）"),
         ("pe_nab", "Nabtesco 6268（精密減速機）", 3105.0, 220.1, "physical_ai/nabtesco/README.md 營收分部表 EPS FY2027 220.1（12 月期）"),
         ("pe_nsk", "NSK 6471（軸承）", 892.5, 79.5, "physical_ai/nsk/README.md（v0.2）標準損益表 持續營業 EPS FY2027 79.5（3 月期，FY2027＝2028 年 3 月期）"),
         ("pe_thk", "THK 6481（線性導軌）", 4249.0, 418.0, "physical_ai/thk/README.md 持續營業 EPS FY2027 418（12 月期）"),
         ("pe_nidec", "Nidec 6594（馬達）", 1644.0, 124.0, "physical_ai/nidec/README.md EPS FY2028 124（該模型稱呼 FY2028＝2028 年 3 月期，與他家 FY2027 同期間）"),
         ("pe_smc", "SMC 6273（氣動元件）", 55300.0, 3819.3, "physical_ai/smc/README.md EPS FY2027 3,819（3 月期，FY2027＝2028 年 3 月期）"),
         ("pe_sha", "Schaeffler SHA0.DE（軸承；歐元）", 4.83, 0.383, "physical_ai/schaeffler/README.md（v0.2）EPS FY2027 0.383 歐元（12 月期）")]
for k, lab, p, e, src in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, f"={p}/{e}", None, "Derived", f"2026-11-20 收盤 {p:,.2f}（{YCL}）÷ 模型情境 B EPS {e:,.2f}（{src}）",
        "分母口徑：本專案模型情境 B EPS（同口徑；不是賣方共識）；會計口徑：日本基準或 IFRS（P/E 為股權口徑）", OWN)
PEV = [p / e for _k, _l, p, e, _s in PEERS]
PE_MED = 0.4 * statistics.median(PEV[i] for i in (0, 1, 4, 5)) + 0.6 * statistics.median(PEV[i] for i in (2, 3, 6))
inp("pe_med", "同業前瞻 P/E（兩組中位數照分部獲利加權；7 家；進 Comparable）", "x", 13.1, "=w_fa*MEDIAN(pe_fanuc,pe_nab,pe_nidec,pe_smc)+(1-w_fa)*MEDIAN(pe_nsk,pe_thk,pe_sha)", 21.0, "Derived",
    "機器人與工廠自動化 4 家中位數 × 機械工具分部獲利占比 ＋ 軸承與線性 3 家中位數 × 其餘占比。未納入：安川電機 6506（其模型 README 未列 EPS，同口徑分母未取得）、川崎重工 7012 與埃斯頓 002747（本專案無同口徑 EPS 或模型未列）、Keyence（感測器）、哈默納科（離群）",
    "低＝同業最低（THK）；高＝同業最高（Fanuc），皆為 12 月 23 日收盤口徑；少於約 8 家不做迴歸。7 家直接取中位數會落在 Nidec，把只占四成獲利的機器人與自動化倍數套到整家公司")
inp("pe_self", "不二越現行前瞻 P/E（現價 ÷ FY2026 公司計畫 EPS）", "x", None, "=px/guid_eps", None, "Derived", "現價 ÷ 68.84（分割後口徑）；資料商 2026-09-28 頁面前瞻 P/E 15.27（價 5,530 分割前，賣方 NTM）", "只作對照，不進模型", DV)
inp("cons_tp", "賣方平均目標價（2 位；資料商 2026-09-28 頁面，第 3 季決算前；分割後口徑）", "¥", None, 914.0, None, "Interested-party", SAS + "：4,570（分割前）÷ 5 ＝ 914、共識 Hold（2 位分析師）", "只作對照，不進模型；財報前，只作歷史對照", SELL)
inp("w_fa", "同業倍數權重：機械工具分部占 FY2026 計畫分部營業利益", "x", 0.30, 0.40, 0.50, "Derived", "公司 FY2026 計畫分部營業利益：機械工具 61 億、部品 76 億、その他 16 億日圓 → 61 ÷ 153 ＝ 40%", "用來加權兩組同業本益比；低高 ±10 個百分點")


def nu(t):
    """含「未取得」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未取得" in t else t


FAM = ([(f"inst_fy{str(y)[2:]}", f"全球工業機器人裝機 {y}（線 2a；A＝高、B＝基準、C＝低）") for y in range(2026, 2033)] +
       [("shr", "不二越機器人份額＋價格年變化"), ("rcyc", "FY2027 機器人循環偏離"),
        ("gmtn", "工具、工作機械營收年增 FY2027"), ("gmtl", "工具、工作機械營收年增 FY2028–FY2032"),
        ("gptn", "部品營收年增 FY2027"), ("gptl", "部品營收年增 FY2028–FY2032"),
        ("gotn", "其他事業營收年增 FY2027"), ("gotl", "其他事業營收年增 FY2028–FY2032"), ("madj", "FY2027 起分部營業利益率調整")])


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額 ¥B、股數百萬股、EPS 與股價日圓"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            if isinstance(v, str): v = v.replace("{r}", str(r))
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, nu(s1)); IN.cell(r, 9, nu(s2)); IN.cell(r, 10, nu(inc))
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 60

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度；¥B；11 月期，日本基準）。FY2023＝2023年11月期、FY2024＝2024年11月期、FY2025＝2025年11月期。公式只引用本頁（定義名稱 h_*）；營業利益＝毛利 − 銷管費用（公司口徑）"
    hdr(H, 2, ["項目", "FY2023（2023年11月期）", "FY2024（2024年11月期）", "FY2025（2025年11月期）", "標記", "來源"])
    NA = "未取得"
    HR = [("h_rev", "營收", 265.464, 239.892, 235.903, "Verified", TS25 + "（FY2024、FY2025）；FY2023 " + SAI),
          ("h_cogs", "營業成本", 209.627, 189.632, 182.954, "Verified", TS25 + "；FY2023 " + SAI),
          ("h_gp", "毛利", "=B3-B4", "=C3-C4", "=D3-D4", "Derived", "營收 − 營業成本"),
          ("h_sga", "銷售及管理費用", 43.962, 43.623, 43.176, "Verified", TS25 + "；FY2023 " + SAI),
          ("h_op", "營業利益", "=B5-B6", "=C5-C6", "=D5-D6", "Derived", "毛利 − 銷管；與決算短信 FY2024 6,636、FY2025 9,773 百萬日圓相符（差 0.001 為捨入）"),
          ("h_ord", "經常利益", 11.028, 4.236, 8.370, "Verified", TS25 + "（FY2024 4,236、FY2025 8,370）；FY2023 取資料商「EBT excl. unusual」11,028（" + SAI + "）"),
          ("h_nonop", "營業外損益淨額（經常利益 − 營業利益）", "=B8-B7", "=C8-C7", "=D8-D7", "Derived", "FY2025：營業外收益 2.392 − 營業外費用 3.795"),
          ("h_pbt", "稅前利益", 10.999, 4.729, 8.111, "Verified", SAI + "；FY2025＝8.370＋3.153 − 3.411（" + TS25 + "）"),
          ("h_ext", "特別損益淨額（稅前 − 經常）", "=B10-B8", "=C10-C8", "=D10-D8", "Derived", "FY2024：特別利益 4.877 − 特別損失 4.384；FY2025：3.153 − 3.411"),
          ("h_tax", "所得稅", 4.493, 1.981, 2.924, "Verified", TS25 + "；FY2023 " + SAI),
          ("h_nci", "非支配股東損益", 0.037, -0.603, -0.063, "Verified", TS25 + "（FY2024 △603、FY2025 △63）；FY2023 " + SAI),
          ("h_ni", "歸屬母公司淨利", 6.469, 3.351, 5.250, "Verified", TS25 + "；FY2023 " + SAI),
          ("h_eps", "基本 EPS（日圓；分割後口徑）", 55.38, 28.82, 46.696, "Derived", TS25 + "；FY2023 " + SAI + "；原值 276.90／144.10／233.48 ÷ 5（2026-11-27 一拆五）"),
          ("h_da", "折舊攤銷", 19.473, 20.013, 18.707, "Verified", SAI + "；FY2025 與公司決算概要 18,707 相符"),
          ("h_cx", "資本支出（現金流量表）", 16.387, 11.517, 8.213, "Verified", SAC + "；公司口徑設備投資 FY2025 9.911"),
          ("h_seg_mt", "機械工具事業 營收", NA, 77.500, 73.407, "Verified", TS25 + "：分部資訊（FY2023 未取得）"),
          ("h_seg_pt", "部品事業 營收", NA, 146.398, 147.255, "Verified", TS25),
          ("h_seg_ot", "その他の事業 營收", NA, 15.993, 15.240, "Verified", TS25),
          ("h_op_mt", "機械工具事業 營業利益", NA, 3.879, 4.279, "Verified", TS25),
          ("h_op_pt", "部品事業 營業利益", NA, 1.664, 4.998, "Verified", TS25),
          ("h_op_ot", "その他の事業 營業利益", NA, 1.070, 0.480, "Verified", TS25)] + \
         [(f"h_{k}", f"{n} 營收", NA, NA, v, "Verified", GAIYO + "：2025年度通期実績（FY2023、FY2024 產品別未取得）")
          for (k, n, _sg, _g, _f), v in zip(PROD, (34.158, 13.998, 25.250, 85.419, 39.742, 22.093, 13.143, 2.097))]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    hx = 3 + len(HR) + 1
    H.cell(hx, 1, "FY2022（2022年11月期）對照：營收／歸屬母公司淨利（只用於 FY2023 年增率）")
    H.cell(hx, 2, 258.097).font = BLUE; H.cell(hx, 3, 12.237).font = BLUE; H.cell(hx, 5, "Verified"); H.cell(hx, 6, SAI)
    dn("h_rev_22", f"Hist!$B${hx}"); dn("h_ni_22", f"Hist!$C${hx}")
    H.column_dimensions["A"].width = 44

    # ---------------- Q（官方分部與產品子列：實績與公司計畫） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（機械工具、部品、その他）與產品子列：FY2025 實績、H1 FY2025、H1 FY2026 實績與 FY2026 公司計畫（¥B；公司 2026年11月期中間決算概要）"
    hdr(Q, 2, ["項目", "FY2025 實績", "H1 FY2025", "H1 FY2026", "FY2026 公司計畫", "標記", "來源", "來源誘因"])
    QD = [("機械工具事業 營收", 73.407, 37.064, 39.010, 82.6), ("子列：工具", 34.158, 16.578, 18.918, 38.7), ("子列：工作機械", 13.998, 7.796, 6.163, 12.5), ("子列：ロボット（機器人）", 25.250, 12.689, 13.928, 31.4),
          ("部品事業 營收", 147.255, 71.483, 76.817, 154.4), ("子列：ベアリング（軸承）", 85.419, 41.716, 43.883, 88.5), ("子列：油圧機器", 39.742, 18.442, 23.639, 47.3), ("子列：カーハイドロリクス（車用油壓）", 22.093, 11.324, 9.295, 18.6),
          ("その他の事業 營收", 15.240, 7.338, 9.004, 18.0), ("子列：特殊鋼", 13.143, 6.350, 7.843, 16.15), ("子列：その他", 2.097, 0.988, 1.160, 1.85),
          ("合併營收", 235.903, 115.887, 124.832, 255.0)]
    for i, row in enumerate(QD, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:]): Q.cell(i, 2 + j, v).font = BLUE
        Q.cell(i, 6, "Interested-party"); Q.cell(i, 7, GAIYO + "（實績欄為公司財報數字，計畫欄為公司計畫）"); Q.cell(i, 8, CO)
    q = 3 + len(QD)
    Q.cell(q, 1, "檢查：分部合計 − 合併營收（應為 0）")
    for c in "BCDE": Q[f"{c}{q}"] = f"=ROUND({c}3+{c}7+{c}11-{c}14,3)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "機械工具＋部品＋その他 − 合併；±0.001 為百萬日圓捨入"); q += 1
    Q.cell(q, 1, "檢查：產品子列合計 − 三分部合計（應為 0）")
    for c in "BCDE": Q[f"{c}{q}"] = f"=ROUND(SUM({c}4:{c}6)+SUM({c}8:{c}10)+SUM({c}12:{c}13)-({c}3+{c}7+{c}11),3)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "±0.002 為百萬日圓捨入"); q += 1
    QO = [("機械工具事業 營業利益", 4.279, 1.648, 2.191, 6.1), ("部品事業 營業利益", 4.998, 2.192, 3.738, 7.6), ("その他の事業 營業利益", 0.480, 0.344, 0.779, 1.6), ("合併營業利益", 9.773, 4.213, 6.769, 15.3),
          ("經常利益", 8.370, 2.957, 6.130, 13.3), ("歸屬母公司淨利", 5.250, 1.875, 3.395, 7.5), ("受注高（合計）", 237.164, 115.614, 129.158, None),
          ("機器人占合併營收", "=B6/B14", "=C6/C14", "=D6/D14", "=E6/E14")]
    QR = {}
    for row in QO:
        Q.cell(q, 1, row[0]); QR[row[0]] = q
        for j, v in enumerate(row[1:]):
            if v is None: Q.cell(q, 2 + j, "未取得"); continue
            c = Q.cell(q, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
            else: c.number_format = "0.0%"
        if row[0].startswith("機器人占"): Q.cell(q, 6, "Derived"); Q.cell(q, 7, "機器人營收 ÷ 合併營收")
        else: Q.cell(q, 6, "Interested-party"); Q.cell(q, 7, GAIYO + "；" + TS2Q); Q.cell(q, 8, CO)
        q += 1
    Q.cell(q, 1, "第 3 季累計（2025-12～2026-08）：營收／營業利益／經常利益／淨利（十億日圓；億日圓精度）")
    for j, v in enumerate((192.3, 11.5, 10.9, 6.6)): Q.cell(q, 2 + j, v).font = BLUE
    Q.cell(q, 6, "Interested-party"); Q.cell(q, 7, nu(EDB + "；公司第 3 季決算短信與決算概要原文未取得（事業別第 3 季數字未取得）")); Q.cell(q, 8, CO); q += 1
    Q.cell(q, 1, "註：H1 FY2026 營業利益增減要因（億日圓）：售價適正化 +20、操業度改善 +11、匯率 +9、成本降低 +5、材料漲價 −18、固定費等 −1，合計 +26。公司計畫匯率：美元 154、歐元 180、人民幣 21.7 日圓")
    Q.column_dimensions["A"].width = 46

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（機器人＝線 2a 全球裝機年增 × 份額與價格）→ 官方分部與產品子列 → 標準損益表（日本基準）→ 現金流（¥B；FY2023–FY2025 實績（11 月期）、FY2026 公司計畫 ×(1＋實績偏離)、FY2027 起模型）"
    PR = {}
    rr = 3
    PK = [f"s_{k}" for k, *_ in PROD]
    KEYS, LAB = [], []
    for sg, sn, _ in SEG:
        for k, n, g_, _v, _f in PROD:
            if g_ == sg:
                KEYS.append(f"s_{k}"); LAB.append(f"營收：{n}（{sn}子列{'；命題模組' if k == 'robo' else ''}）")
        KEYS.append(f"seg_{sg}"); LAB.append(f"營收：{sn}（報告分部）")
    KEYS += ["rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "sga", "opex", "op", "opm", "op_mt", "op_pt", "op_ot", "op_adj", "fin", "ord", "ext", "pbt", "tax", "cont", "nci", "ni", "nim",
             "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad", "instg", "robsh", "robop"]
    LAB += ["營收（合併）", "檢查：分部合計 − 合併營收", "檢查：產品子列合計 − 分部合計", "營收年增率", "營業成本", "毛利", "毛利率", "銷售及管理費用", "營業費用（＝銷售及管理費用）",
            "營業利益", "營業利益率", "分部營業利益：機械工具事業", "分部營業利益：部品事業", "分部營業利益：その他の事業", "分部營業利益調整額（合併 − 三分部合計）",
            "業外：營業外損益淨額（其他收入淨額）", "經常利益", "特別損益淨額", "稅前利益", "所得稅", "稅後淨利（含非支配）", "非支配股東損益", "稅後淨利（歸屬母公司）", "淨利率",
            "平均股數（百萬股）", "EPS（基本，日圓）", "淨利年增率", "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利",
            "自由現金流扣股利（收支關卡用）", "參考：全球工業機器人裝機年增（線 2a）", "參考：機器人占合併營收", "參考：機器人占合併營業利益（假設機器人利益率＝機械工具分部利益率）"]
    SEGP = {sg: [f"s_{k}" for k, _n, g_, _v, _f in PROD if g_ == sg] for sg, *_ in SEG}
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            segsum = "+".join(cell(f"seg_{sg}") for sg, *_ in SEG)
            subsum = "+".join(cell(k) for k in PK)
            opsum = "+".join(cell(f"op_{sg}") for sg, *_ in SEG)
            if y <= 2025:
                yy = str(y)[2:]
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("sga", "sga"), ("op", "op"), ("fin", "nonop"), ("ord", "ord"), ("ext", "ext"), ("pbt", "pbt"), ("tax", "tax"),
                              ("nci", "nci"), ("ni", "ni"), ("eps", "eps"), ("da", "da"), ("cx", "cx"), ("seg_mt", "seg_mt"), ("seg_pt", "seg_pt"), ("seg_ot", "seg_ot"),
                              ("op_mt", "op_mt"), ("op_pt", "op_pt"), ("op_ot", "op_ot")) + tuple((f"s_{k}", k) for k, *_ in PROD):
                    w(k, f"=h_{hk}_{yy}")
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opex", f"={cell('sga')}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", f"={cell('ni')}/{cell('eps')}*1000")
                w("chk1", f'=IF(ISNUMBER({cell("seg_mt")}),ROUND({segsum}-{cell("rev")},3),"未取得")')
                w("chk2", f'=IF(ISNUMBER({cell("s_tool")}),ROUND({subsum}-({segsum}),3),"未取得")')
                w("op_adj", f'=IF(ISNUMBER({cell("op_mt")}),{cell("op")}-({opsum}),"未取得")')
                w("robsh", f'=IF(ISNUMBER({cell("s_robo")}),{cell("s_robo")}/{cell("rev")},"未取得")')
                w("robop", f'=IF(ISNUMBER({cell("s_robo")}),{cell("op_mt")}*{cell("s_robo")}/{cell("seg_mt")}/{cell("op")},"未取得")')
                if y == 2023:
                    w("gr", f"={cell('rev')}/h_rev_22-1"); w("nig", f"={cell('ni')}/h_ni_22-1")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M\")")
                continue
            if y == 2026:
                for k, *_ in PROD: w(f"s_{k}", f"=guid_{k}*(1+g_anc)")
                for sg, *_ in SEG: w(f"op_{sg}", f"=guid_op_{sg}*(1+g_anc)")
                w("op_adj", f"=guid_op*(1+g_anc)-({opsum})")
                w("gp", f"=gm_fy26*{cell('rev')}"); w("sga", f"={cell('gp')}-{cell('op')}")
                w("fin", "=guid_ord-guid_op"); w("ext", "=extr_fy26"); w("nci", "=nci_fc")
                w("tax", f"={cell('pbt')}-(guid_ni*(1+g_anc)+nci_fc)")
                w("da", "=guid_da"); w("cx", "=guid_cx"); w("div", f"=divd_fy26*{cell('sh')}/1000")
            else:
                per = "n" if y == 2027 else "l"
                for k, _n, _sg, _v, f in PROD:
                    if f: w(f"s_{k}", f"={prev('s_' + k)}*(1+{f}{per}_{s})")
                w("s_robo", f"={prev('s_robo')}*(1+{cell('instg')})*(1+shr_{s})" + (f"*(1+rcyc_{s})" if y == 2027 else ""))
                for sg, *_ in SEG:
                    w(f"op_{sg}", f"=$F{R['op_' + sg]}+mm_{sg}*({cell('seg_' + sg)}-$F{R['seg_' + sg]})+madj_{s}*{cell('seg_' + sg)}")
                w("op_adj", 0)
                w("sga", f"=$F{R['sga']}*(1+sga_el*({cell('rev')}/$F{R['rev']}-1))"); w("gp", f"={cell('op')}+{cell('sga')}")
                w("fin", "=nonop"); w("ext", "=extr_fc"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", "=nci_fc")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}"); w("div", f"=pay_r*{cell('ni')}")
            yy = str(y)[2:]; py = str(y - 1)[2:]
            if y >= 2027: w("instg", f"=inst_fy{yy}_{s}/inst_fy{py}_{s}-1")
            for sg, *_ in SEG: w(f"seg_{sg}", "=" + "+".join(cell(k) for k in SEGP[sg]))
            w("rev", f"={segsum}")
            w("chk1", f"=ROUND({segsum}-{cell('rev')},6)"); w("chk2", f"=ROUND({subsum}-({segsum}),6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("op", f"={opsum}+{cell('op_adj')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}"); w("opex", f"={cell('sga')}")
            w("ord", f"={cell('op')}+{cell('fin')}"); w("pbt", f"={cell('ord')}+{cell('ext')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("robsh", f"={cell('s_robo')}/{cell('rev')}")
            w("robop", f"={cell('op_mt')}*{cell('s_robo')}/{cell('seg_mt')}/{cell('op')}")
        P.cell(R["s_tool"], 2, "FY2026＝公司計畫；FY2027 起＝前一年 ×(1＋該分部成長率)")
        P.cell(R["s_robo"], 2, "命題模組：前一年 ×(1＋全球裝機年增)×(1＋份額與價格變化)×(1＋FY2027 循環偏離)")
        P.cell(R["op_mt"], 2, "FY2027 起＝FY2026 ＋ 邊際利益率 × Δ分部營收 ＋ 情境利益率調整 × 分部營收")
        P.cell(R["gp"], 2, "FY2026＝毛利率假設 × 營收；FY2027 起＝營業利益 ＋ 銷管費用（拆分用）")
        P.cell(R["sga"], 2, "FY2026＝毛利 − 營業利益；FY2027 起＝FY2026 ×(1＋彈性 × 營收相對 FY2026 增幅)")
        P.cell(R["tax"], 2, "FY2026＝稅前 −（計畫淨利＋非支配）（Derived）；FY2027 起＝稅前 × 有效稅率")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 有效稅率)；股票報酬未揭露重大金額（不加回）")
        P.cell(R["div"], 2, "FY2026＝每股 22（110 ÷ 5，分割後口徑）× 股數；FY2027 起＝配息率 × 淨利")
        for k in ("gr", "gm", "opm", "nim", "nig", "instg", "robsh", "robop"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
        dn(f"pl_robo_{s}", f"PL!$C${PR[s]['s_robo']}:$L${PR[s]['s_robo']}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-08-31，明確期 FY2027–FY2032（11 月期，期中慣例：FY2027 折現約 0.75 年），Stub＝FY2026 FCFF × 評價日到年底的年數；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（¥B）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（有息負債＋租賃代理）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資（2026-08-31）＝現金 − 有息負債 − 租賃代理 − 非支配 ＋ 投資有價證券 × 計入比例"; D["B10"] = "=cash_v-debt_v-lease_v-mi_v+inv_k*inv_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v+lease_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.0"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}*(1-tax_w)"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底，2032-11-30）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（2026-08-31）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × 年數比例；2026-09 至 2026-11）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 尚待買回金額（無公告中的買回額度；未取得）", 0),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v*1000"),
                 ("DCF 情境價值推到目標時點（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到目標時點）", f"=((B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^(stub_frac+6))+B{t+5}+B{t+6}+B{t+7})/sh_v*1000*(1+ke)^t_tgt-dps_tgt")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（預設權重一半）＋ Comparable（同業前瞻 P/E 中位數 × 情境 FY2028 EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到目標時點", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 情境 FY2028 EPS", [f"=pe_med*PL!H{PR[s]['eps']}" for s in SC],
                "取用年度 FY2028（2028年11月期＝2027-12 至 2028-11，幾乎就是目標價時點往後 12 個月）；同業倍數＝現價 ÷ 各模型情境 B 次年度 EPS")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（日圓）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_cons = one("市場共識目標價（賣方 2 位平均；資料商 2026-09-28 頁面）", "=cons_tp", "只作對照（Interested-party；第 3 季決算前）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（¥B；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"#,##0")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-08-31 → 目標時點 2027-11-20，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027")
    r_pe2 = one("現行前瞻 P/E（現價 ÷ FY2026 公司計畫 EPS）÷ 同業中位數", "=pe_self/pe_med", "只作對照；分母口徑不同（公司計畫對模型 EPS）")
    r_pb = one("現價 ÷ 每股淨資產（2026-05-31 自己資本 177.886 ÷ 股數）", "=px/(177.886/sh_v*1000)", "只作對照；自己資本取自中間期決算短信")
    r_tvb = one("DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_rob1 = one("實體 AI 分部（機器人）占 FY2026 合併營收（公司計畫）", f"=PL!F{PR['B']['robsh']}", "FY2025 實績見 PL 頁")
    r_rob2 = one("實體 AI 分部（機器人）占估值比重（＝占情境 B FY2027 合併營業利益；推估）", f"=PL!G{PR['B']['robop']}",
                 "公司不揭露機器人營業利益；假設機器人利益率＝機械工具分部利益率（Assumed）。DCF 與 Comparable 都以全公司單一折現率與單一倍數計，故占估值≈占利益")
    r_mt = one("機械工具事業占情境 B FY2027 三分部營業利益", f"=PL!G{PR['B']['op_mt']}/(PL!G{PR['B']['op_mt']}+PL!G{PR['B']['op_pt']}+PL!G{PR['B']['op_ot']})")
    r_pt = one("部品事業占情境 B FY2027 三分部營業利益", f"=PL!G{PR['B']['op_pt']}/(PL!G{PR['B']['op_mt']}+PL!G{PR['B']['op_pt']}+PL!G{PR['B']['op_ot']})")
    r_g1 = one("同業子群中位數：機器人與 FA（Fanuc、Nabtesco、Nidec、SMC）", "=MEDIAN(pe_fanuc,pe_nab,pe_nidec,pe_smc)", "以 w_fa 加權進目標價")
    r_g2 = one("同業子群中位數：軸承與線性（NSK、THK、Schaeffler）", "=MEDIAN(pe_nsk,pe_thk,pe_sha)", "以 1 − w_fa 加權進目標價")
    r_y27 = one("年度口徑對照：Comparable 若用 FY2027 EPS（情境加權，日圓）", "=pe_med*rel_k*(" + "+".join(f"w_{s}*PL!G{PR[s]['eps']}" for s in SC) + ")", "不進加權")
    r_y27t = one("年度口徑對照：用 FY2027 時的加權目標價（日圓）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_y27}", "不進加權")
    r_m7 = one("同業挑法對照：7 家直接取中位數時的加權目標價（日圓；FY2028 EPS）", f"=w_dcf*B{r_dcft}+(1-w_dcf)*B{r_cmpt}/pe_med*MEDIAN(pe_fanuc,pe_nab,pe_nidec,pe_smc,pe_nsk,pe_thk,pe_sha)", "不進加權")
    for rr_ in (r_y27, r_y27t, r_m7): V[f"B{rr_}"].number_format = "#,##0"
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_rob1, r_rob2, r_mt, r_pt, r_tvb): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk,
              rob1=r_rob1, rob2=r_rob2, mt=r_mt, pt=r_pt, g1=r_g1, g2=r_g2, pb=r_pb, tvb=r_tvb, y27=r_y27, y27t=r_y27t, m7=r_m7)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司計畫、市場共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收", f"=PL!F{B_['rev']}", "=guid_rev", "公司計畫（Interested-party）；產品子列合計"),
          ("FY2026 機械工具事業營收", f"=PL!F{B_['seg_mt']}", 82.6, "公司計畫"),
          ("FY2026 部品事業營收", f"=PL!F{B_['seg_pt']}", 154.4, "公司計畫"),
          ("FY2026 その他の事業營收", f"=PL!F{B_['seg_ot']}", 18.0, "公司計畫"),
          ("FY2026 營業利益", f"=PL!F{B_['op']}", "=guid_op", "公司計畫"),
          ("FY2026 經常利益", f"=PL!F{B_['ord']}", "=guid_ord", "公司計畫"),
          ("FY2026 歸屬母公司淨利", f"=PL!F{B_['ni']}", "=guid_ni", "公司計畫"),
          ("FY2026 EPS（模型 B）vs 公司計畫 EPS", f"=PL!F{B_['eps']}", "=guid_eps", "股數口徑：模型用 2026-05-31 股數，公司用期中平均"),
          ("FY2027 EPS（模型 B）vs 賣方共識", f"=PL!G{B_['eps']}", "未找到", "賣方逐年共識 EPS 未找到（資料商頁面僅有前瞻 P/E 15.27，2026-09-28）"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 2 位平均（資料商 2026-09-28，第 3 季決算前；只作歷史對照）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}" if b_ != "未找到" else "未找到"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，build_nachi.py 批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（build_nachi.py 以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，日圓）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，日圓）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整）。毛利率、銷管彈性、特別損益（FY2026）與配息率的案例對目標價為零或接近零：營業利益由分部利益加總決定，毛利與銷管只是拆分；FY2026 所得稅由計畫淨利反推；配息率只進收支關卡。線 2a 裝機的情境 B 列不另設區間（線模型低／高已作情境 C／A）。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品「下游取數」頁；與線模型不一致的自設值標明理由，不靜默改口徑）；末段為多角化說明（實體 AI 分部比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    def lv(y, code): return LV[f"IR.inst.global.{y}.{code}"]
    rec = []
    for y in (2026, 2027, 2029, 2032):
        a, b_, c_ = lv(y, "lo"), lv(y, "base"), lv(y, "hi")
        rec.append((f"全球工業機器人裝機（含協作）{y}（低／基準／高）", "2a", f"{a[0]/1e4:,.1f} 萬／{b_[0]/1e4:,.1f} 萬／{c_[0]/1e4:,.1f} 萬", "台", "IFR 新裝機口徑、日曆年",
                    f"{L2A} 下游取數!E{a[1]}、E{b_[1]}、E{c_[1]}（ID IR.inst.global.{y}.lo／base／hi）", "Derived",
                    f"In inst_fy{str(y)[2:]}_C／_B／_A → PL 機器人子列（年增率）", "一致（照取；2028、2030、2031 同法，見 In 頁）；本模型以日曆年對 11 月期會計年度"))
    cn = LV["IR.share.china_domestic.2025"]; jo = LV["IR.cycle.jara.orders_fc.2026"]; cy = LV["IR.cycle.cn_prod.ytd_yoy"]
    rec += [("中國裝機國產品牌占比 2025", "2a", f"{cn[0]:.0%}", "%", "IFR", f"{L2A} 下游取數!E{cn[1]}（ID IR.share.china_domestic.2025）", "Verified", "shr_C 說明（未進公式）", "一致（只作情境 C 份額流失的依據）"),
            ("中國工業機器人產量 2026 年 1–9 月年增", "2a", f"{cy[0]:+.1%}", "%", "國家統計局產量口徑", f"{L2A} 下游取數!E{cy[1]}（ID IR.cycle.cn_prod.ytd_yoy）", "Verified", "未進公式（對照 FY2026 公司計畫機器人 +24.4%）", "一致"),
            ("JARA 2026 全年受注預測", "2a", f"{jo[0]/1e3:,.0f}", "十億日圓", "含非會員", f"{L2A} 下游取數!E{jo[1]}（ID IR.cycle.jara.orders_fc.2026）", "Interested-party", "rcyc_A 說明（未進公式）", "一致"),
            ("不二越機器人份額＋價格年變化（shr_A／B／C）", "2a", "+2%／0%／−3%", "%/年", "自設", "線 2a 無個別廠商份額變數", "Assumed", "PL 機器人子列", "自設（線模型無對應）：公司機器人營收只有 FY2025 與 FY2026 計畫兩點，份額趨勢未取得"),
            ("FY2027 機器人循環偏離（rcyc_A／B／C）", "2a", "+5%／0%／−10%", "%", "自設", "線 2a 低情境 2027 裝機年增仍為正", "Assumed", "PL 機器人子列 FY2027", "不一致（自設）：線模型低情境沒有負成長年；FY2025 公司機械工具營收因中國機器人需求減少 −5.3%，單一公司需有循環下行情境"),
            ("每台機器人售價、不二越出貨台數", "2a", "未取得", "台、日圓", "—", "公司不揭露台數；線 2a 輸入頁的本體均價未用", "—", "未進公式", "未使用：機器人營收以金額年增推導，不拆台數 × 單價（缺公司台數）"),
            ("人形機器人相關變數", "2b", "未使用", "—", "—", "—", "—", "無", "未使用：公司未揭露人形機器人營收、產品或客戶（未找到）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "多角化說明（補充工作單第 5 點）").font = BOLD; m += 1
    RE.cell(m, 1, "實體 AI 分部（機器人）占 FY2025 實績營收"); RE.cell(m, 3, f"=PL!E{PR['B']['robsh']}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "PL 頁"); RE.cell(m, 9, "公司決算概要：機器人 252.5 億 ÷ 合併 2,359.0 億日圓"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部（機器人）占 FY2026 公司計畫營收"); RE.cell(m, 3, f"=Val!B{r_rob1}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司計畫：機器人 314 億 ÷ 合併 2,550 億日圓"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部（機器人）占估值比重（推估）"); RE.cell(m, 3, f"=Val!B{r_rob2}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司不揭露機器人營業利益；假設機器人利益率＝機械工具分部利益率，占情境 B FY2027 合併營業利益的比例；區間：機器人利益率為分部的 0.5–1.5 倍時約為本值的 0.5–1.5 倍"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "評等主要由哪個分部決定"); RE.cell(m, 3, '="部品事業占情境 B FY2027 三分部營業利益 "&TEXT(Val!B' + str(r_pt) + ',"0%")&"、機械工具事業 "&TEXT(Val!B' + str(r_mt) + ',"0%")&"（其中機器人約 "&TEXT(Val!B' + str(r_rob2) + ',"0%")&"）"')
    RE.cell(m, 9, "評等由全公司利益率（部品與機械工具的邊際利益率、情境利益率調整）、折現率與同業倍數決定；機器人份額單一驅動的反解見 Recon 頁")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("中國機器人需求再度下滑、國產品牌價格競爭", "是（rcyc_C、shr_C）", "情境 C：FY2027 機器人 −10% 偏離、份額每年 −3%", "公司機器人季營收、JARA 對中國出口、中國國家統計局月產量"),
             ("汽車產線投資回落（點焊、搬運機器人與車用軸承、車用油壓的主要用戶）", "是（gptn_C、gmtn_C）", "情境 C", "日系車廠資本支出、車用油壓營收（FY2026 計畫 −15.8%）"),
             ("售價適正化無法延續、材料漲價", "是（madj_C、mm_*）", "情境 C 利益率 −1pt；H1 FY2026 售價 +20 億、材料 −18 億日圓", "季度營業利益增減要因（公司決算概要）"),
             ("單一大客戶（商社通路）占營收一成以上：岡谷鋼機約 12–13%", "否", "經銷通路而非終端需求，流失情境缺證據；占比數字取自公司檔案（外部、未經本模型查核，不作依據）", "有價證券報告書「主要な販売先」"),
             ("匯率（美元、歐元、人民幣）", "否", "公司計畫匯率美元 154、歐元 180、人民幣 21.7 日圓；H1 匯率對營業利益 +9 億日圓；未逐年建模", "USDJPY、EURJPY、CNYJPY"),
             ("折現率偏低使 DCF 偏高（負債占資本約一半、β 低）", "是（wacc_adj、beta、erp、tv_alt）", "Sens 列 WACC +2pt 案與終值替代法", "有息負債水準、公司債利率"),
             ("投資有價證券跌價或不出售", "部分（inv_k 0–1）", "帳面 296 億日圓（2025-11-30），計入七成", "決算短信投資有價證券餘額、出售益"),
             ("稅率偏高（歷史 36–42%，FY2026 計畫隱含約 43%）", "部分（tax_w 區間 31–42%）", "原因未查核", "年度有效稅率"),
             ("人形機器人或實體 AI 新業務", "否", "公司未揭露相關營收（未找到）；不建子列", "公司新產品發表、中期經營計畫")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([TS25 + "；PDF https://assets.finboard.net/tdnet-filings/20260108530497.pdf", TS2Q, GAIYO, EDB, SAI, SAB, SAC, SAS, YCL, JGB10,
                            L2A + "（下游取數、追蹤指標）", "physical_ai/map/profiles/6474.md（公司檔案；背景，數字未作依據）",
                            "同業 EPS：physical_ai/fanuc、nabtesco、nsk、thk、nidec、smc、schaeffler 各 README.md（情境 B EPS）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"不二越 Nachi-Fujikoshi（6474.T）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-11-29（2026年11月期第 3 季決算 2026-10-05；事業別利益另以第 3 季決算概要核對）；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 日圓）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：不二越是工具、工具機、機器人、軸承、油壓與特殊鋼的綜合機械廠，機器人（汽車產線點焊與搬運見長）只占營收約一成；股價由全公司營業利益率能否從谷底回到並超過過去高點決定，機器人循環是其中一個驅動，不是主要的價值來源"
    RD["A4"] = (f'="在機器人份額持平（情境 B）、機械工具與部品邊際營業利益率 "&TEXT(mm_mt,"0%")&"／"&TEXT(mm_pt,"0%")&"、同業前瞻 P/E（照分部獲利加權）"&TEXT(pe_med,"0.0")&" 倍、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 日圓（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億日圓）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 日圓。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：2027-01 公布的 FY2026 實績營業利益低於公司計畫 153 億日圓，或 FY2027 公司計畫營業利益低於 FY2026；機器人季營收年增轉負；部品事業營業利益率回落到 4% 以下；有息負債回升使淨負債對自己資本比超過 0.4 倍"
    RD["A7"] = (f'="多角化：實體 AI 分部（機器人）占 FY2026 公司計畫營收 "&TEXT(Val!B{r_rob1},"0.0%")&"、占估值約 "&TEXT(Val!B{r_rob2},"0.0%")&"（假設機器人利益率等於機械工具分部利益率的推估）；部品事業占情境 B FY2027 分部營業利益 "&TEXT(Val!B{r_pt},"0%")&"、機械工具事業 "&TEXT(Val!B{r_mt},"0%")&"。評等主要由部品與機械工具的全公司利益率、折現率與同業倍數決定，不是由機器人決定。範圍：全公司三個報告分部、八條產品子列；Comparable 取用年度 FY2028；不讀算力線模型。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：利益率回升能否支持高於現價的目標價？答：情境 B FY2027 EPS "&TEXT(PL!G{PR["B"]["eps"]},"#,##0")&" 日圓，現價為其 "&TEXT(px/PL!G{PR["B"]["eps"]},"0.0")&" 倍，同業（照分部獲利加權）"&TEXT(pe_med,"0.0")&" 倍；加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 日圓，其中 DCF 腿在 WACC "&TEXT(wacc,"0.0%")&" 下終值占企業價值 "&TEXT(Val!B{r_tvb},"0%")&"，對折現率敏感。問：機器人有多重要？答：機器人占情境 B FY2027 合併營收 "&TEXT(PL!G{PR["B"]["robsh"]},"0.0%")&"、占估值約 "&TEXT(Val!B{r_rob2},"0.0%")&"（推估），結論不靠機器人（模型輸出，非獨立證據）。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_nachi")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 24):
        chunk = srcs[i:i + 24]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_nachi"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
            if row[0] == "pe_med": d["pem"] = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="nachi_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def in_val(k, col):
    for row in ROWS:
        if row[0] == k:
            return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

CASES = [  # (鍵, 驅動白話)
    ("g_anc", "FY2026 實績相對公司計畫"), ("shr_B", "機器人份額＋價格年變化（情境 B）"), ("rcyc_B", "FY2027 機器人循環偏離（情境 B）"),
    ("gmtn_B", "工具、工作機械營收年增 FY2027（情境 B）"), ("gmtl_B", "工具、工作機械營收年增 FY2028–32（情境 B）"),
    ("gptn_B", "部品營收年增 FY2027（情境 B）"), ("gptl_B", "部品營收年增 FY2028–32（情境 B）"),
    ("gotn_B", "其他事業營收年增 FY2027（情境 B）"), ("gotl_B", "其他事業營收年增 FY2028–32（情境 B）"),
    ("mm_mt", "機械工具邊際營業利益率"), ("mm_pt", "部品邊際營業利益率"), ("mm_ot", "其他事業邊際營業利益率"), ("madj_B", "分部營業利益率調整（情境 B）"),
    ("gm_fy26", "FY2026 毛利率"), ("sga_el", "銷管費用彈性"), ("nci_fc", "非支配股東損益"), ("extr_fy26", "FY2026 特別損益"), ("nonop", "營業外損益淨額"), ("extr_fc", "特別損益淨額（FY2027 起）"), ("tax_w", "有效稅率"),
    ("fc_da", "折舊 ÷ 營收"), ("fc_cx", "資本支出 ÷ 營收"), ("fc_wc", "營運資金 ÷ 營收增量"), ("pay_r", "配息率"), ("lease_v", "租賃負債代理"), ("inv_k", "投資有價證券計入比例"),
    ("beta", "β"), ("erp", "股權風險溢酬"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC 調整"), ("w_dcf", "DCF 權重"), ("pe_med", "同業前瞻 P/E（加權）"), ("w_fa", "同業倍數權重：機械工具分部獲利占比")]
BETA_B = statistics.median([0.67 * 0.64 + 0.33, 0.67 * 0.55 + 0.33, 0.67 * 0.76 + 0.33])
FXD = {"pe_med": PE_MED}


def solve_batch(key, lo, hi, targets, px0):
    """格點批次重算（13 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 7 點細格點精修一次。"""
    import numpy as np
    xs = list(np.linspace(lo, hi, 13))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, 7)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(7)]
        j = next(i for i in range(6) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    """補充工作單第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta": v = BETA_B + (-0.3 if side == "lo" else 0.3)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = FXD.get(k, BETA_B if k == "beta" else None)
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("madj_B", 0.0, -0.08, 0.06, "情境 B 的 FY2027 起各分部營業利益率調整（其他不變，整本重算；情境 A／C 不動）"),
                                    ("shr_B", 0.0, -0.40, 0.40, "情境 B 機器人份額＋價格年變化（FY2027–FY2032 每年；情境 A／C 不動）"),
                                    ("wacc_adj", 0.0, -0.015, 0.09, "WACC 調整（三情境同動；只影響 DCF 腿）"),
                                    ("pe_med", base["pem"], 0.0, 40.0, "同業前瞻 P/E 中位數（Comparable；DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower], px0)
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint())
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="nachif_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    OUT = os.path.join(dist, NAME)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個名稱，不合規 {len(bad)} 個", bad); assert not bad, bad
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names))
    json.dump(dict(company="nachi", ticker="6474.T", model_sheet="Q",
                   official_segments=[dict(name=n, label=l, period="FY2025（2025年11月期）實績", value=v, unit="¥B", source=TS25 + "；" + GAIYO)
                                      for n, l, v in (("機械工具事業", "機械工具事業 營收", 73.407), ("部品事業", "部品事業 營收", 147.255), ("その他の事業", "その他の事業 營收", 15.240))],
                   sublines=[dict(parent="機械工具事業", labels=["子列：工具", "子列：工作機械", "子列：ロボット（機器人）"]),
                             dict(parent="部品事業", labels=["子列：ベアリング（軸承）", "子列：油圧機器", "子列：カーハイドロリクス（車用油壓）"]),
                             dict(parent="その他の事業", labels=["子列：特殊鋼", "子列：その他"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：產品子列合計 − 三分部合計（應為 0）"],
                   note="官方報告分部三個（機械工具、部品、その他）；產品子列八條為公司決算概要固定揭露。機器人（命題模組）是機械工具事業的子列。Q 頁列 FY2025 實績、H1 與 FY2026 公司計畫；PL 頁三情境另有兩條核對列。FY2023 分部與 FY2023–24 產品子列未取得。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:8]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.1f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['dcfr'])))} | {f0(g(chr(66+i)+str(VR['cu'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.1f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f0(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    YS = range(2023, 2033)
    D = wb["DCF"]
    peers = "、".join(f"{lab.split('（')[0]} {p/e:.1f}" for _k, lab, p, e, _s in PEERS)
    txt = f"""# physical_ai/nachi — 不二越 Nachi-Fujikoshi（6474.T）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

東證 Prime 上市（亞太掛牌）；11 月決算（日本基準）。FY2026＝2026年11月期（2025-12-01～2026-11-30，公司計畫年度）、FY2025＝2025年11月期（實績）。所屬線：線 2a 工業機器人（`physical_ai/lines/industrial_robot/`）。本 README 的數字由 `build_nachi.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 多角化（先讀）
{RD['A7'].value}

- 機器人占營收：FY2025 實績 {P[f"E{PR['B']['robsh']}"].value*100:.1f}%（252.5 億 ÷ 2,359.0 億日圓）、FY2026 公司計畫 {g(f"B{VR['rob1']}")*100:.1f}%（314 億 ÷ 2,550 億日圓）。
- 機器人占估值：約 {g(f"B{VR['rob2']}")*100:.1f}%（Assumed：公司不揭露機器人營業利益，假設機器人利益率等於機械工具分部利益率；機器人利益率為分部的 0.5–1.5 倍時，比重約為此值的 0.5–1.5 倍）。
- 評等主要由部品事業（占情境 B FY2027 分部營業利益 {g(f"B{VR['pt']}")*100:.0f}%）與機械工具事業（{g(f"B{VR['mt']}")*100:.0f}%）的利益率回升、折現率與同業倍數決定；機器人份額單一驅動的反解見下方「反解」。

## 未取得與限制（先讀）
- **第 3 季（2026-10-05）決算短信與決算概要原文未取得**：第 3 季累計營收 1,923 億、營業利益 115 億、經常利益 109 億、淨利 66 億日圓取自資料商轉述（億日圓精度）；事業別（含機器人）數字只到中間期（2026-07-14 決算概要）。2026-08-31 資產負債表取自資料商轉錄，未直接對照原文。
- **未取得**：FY2023 分部營收與 FY2023–24 產品別營收；機器人營業利益、出貨台數、地區別與用途別；公司中期經營計畫數字；FY2026 毛利計畫（毛利率 23.5% 為 Assumed，只影響毛利與銷管的拆分）；2026-08-31 投資有價證券與租賃負債；賣方逐年共識 EPS（未找到）。
- **DCF 腿對折現率敏感**：負債占資本約一半、β 低，WACC 只有 {wb['DCF']['B7'].value*100:.2f}%，與永續成長率 {wb['DCF']['B8'].value*100:.2f}% 相差不到 2 個百分點；情境 B 終值占企業價值 {g(f"B{VR['tvb']}")*100:.0f}%。WACC +2pt 的案例與終值替代法見敏感度表；結論應連同 Comparable 腿（{f0(cmp_)} 日圓，上檔 {pc(cmp_/inv('px')-1)}）一起讀。
- 營運資金：2025-11 → 2026-08 實際已增加約 14.5（十億日圓；應付帳款下降），高於模型 FY2026 全年值 {P[f"F{PR['B']['dwc']}"].value:,.1f}；若 FY2026 用 14.5，收支關卡合計約少 6，仍為正。
- 同業前瞻 P/E 依補充工作單第 4 點：分子為收盤價（下列倍數是 2026-11-20 收盤的值；估值用的已換到最新收盤），分母為各同業在本專案個股模型 README 所列情境 B EPS（同口徑、同期間；不是賣方共識）。7 家：{peers}。兩項第一輪只寫成限制、沒有改的地方，這次直接改：(1) 7 家裡 4 家是機器人與工廠自動化股，但機械工具只占 FY2026 計畫分部營業利益 40%，改成兩組中位數照分部獲利加權（{inv('pe_med'):.1f} 倍）；7 家直接取中位數時加權目標價為 {f0(g(f"B{VR['m7']}"))}。(2) 倍數改乘 FY2028 每股盈餘（目標時點往後 12 個月）；若仍用 FY2027，加權目標價為 {f0(g(f"B{VR['y27t']}"))}。未納入：安川電機（其模型 README 未列 EPS）、川崎重工與埃斯頓（無同口徑 EPS）、Keyence、哈默納科。少於約 8 家不做迴歸。
- **Comparable 取用年度：FY2028**（2028年11月期＝2027-12 至 2028-11；目標價是 12 個月後（2027-12-23）的價格，前瞻倍數要乘那個時點往後 12 個月的盈餘，約等於 FY2028；第一輪用 FY2027，比 DCF 少算一年）。
- rf、CRP 沿用較早取值（跨模型一致，逾期）。賣方平均目標價 {f0(inv('cons_tp'))}（2 位，2026-09-28 頁面，第 3 季決算前）只作歷史對照。公司檔案中的大客戶占比等外部數字未經本模型查核，不作依據。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價只有模型 FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨資產的 {g(f"B{VR['pb']}"):.2f} 倍；公司 FY2026 計畫已上修一次（營收 2,430 → 2,550 億、營業利益 121 → 153 億日圓），第 3 季累計進度約 75%。**結論主要建立在 Assumed 與 Derived 輸入上**：各分部邊際營業利益率（15%／12%／12%）、FY2027 起的分部成長率、同業倍數（本專案模型 EPS 口徑）與由 CAPM 得到的低 WACC；公司計畫本身是 Interested-party。機器人（線 2a 裝機年增 × 份額）不是承重項。

## 估值（評價日 2026-08-31；目標時點＝股價基準日後 12 個月）
| 情境 | DCF（推到目標時點） | Comparable（P/E × FY2028 EPS） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，¥B） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 日圓**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {inv('px'):,.0f}（{str(inv('px_date'))[:10]} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"C{VR['gate']}"):,.1f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）50%＋Comparable 50%（同業 7 家、兩組中位數照分部獲利加權 {inv('pe_med'):.2f} 倍 × 各情境 FY2028 EPS）。相對倍數係數 1.00（未調整：缺歷史相對倍數）。子群中位數：機器人與 FA {g(f"B{VR['g1']}"):.1f} 倍、軸承與線性 {g(f"B{VR['g2']}"):.1f} 倍。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍；現行前瞻 P/E（現價 ÷ FY2026 公司計畫 EPS 68.84，分割後口徑）{inv('pe_self'):.2f} 倍。淨負債與投資（現金 − 有息負債 − 非支配＋投資有價證券 × 0.7）{D['B10'].value:,.1f}（十億日圓）。

## 營收與標準損益（情境 B，¥B；FY2023–25 實績、FY2026 公司計畫、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 工具 | {yr('B','s_tool')} |
| 工作機械 | {yr('B','s_mach')} |
| 機器人（命題模組） | {yr('B','s_robo')} |
| 機械工具事業 | {yr('B','seg_mt')} |
| 軸承 | {yr('B','s_bear')} |
| 油壓機器 | {yr('B','s_hydr')} |
| 車用油壓 | {yr('B','s_carh')} |
| 部品事業 | {yr('B','seg_pt')} |
| その他の事業 | {yr('B','seg_ot')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（日圓） | {yr('B','eps','{:,.0f}')} |
| 機器人占合併營收 | {yr('B','robsh','{:.1%}')} |

- FY2023 分部與 FY2023–24 產品別未取得（列為「—」）。FY2026 分部營業利益計畫：機械工具 61 億、部品 76 億、その他 16 億日圓。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 機器人（命題模組）：前一年 ×（線 2a 全球裝機年增；A＝高、B＝基準、C＝低情境）×（1＋份額與價格年變化 +2%／0%／−3%）×（FY2027 循環偏離 +5%／0%／−10%）。FY2026 起點＝公司計畫 314 億日圓（+24.4%；H1 只達 44%）。
- 其他產品線年增（A／B／C）：工具與工作機械 FY2027 6%／3%／−5%、之後 4%／2.5%／1%；部品 FY2027 5%／2%／−4%、之後 3.5%／2%／0.5%；其他 FY2027 5%／2%／−5%、之後 3%／1.5%／0%。
- 分部營業利益＝FY2026 計畫＋邊際利益率（機械工具 15%、部品 12%、其他 12%）× Δ分部營收＋情境利益率調整（A +0.5pt、C −1.0pt）× 分部營收。情境 B FY2032 合併營業利益率 {P[f"L{PR['B']['opm']}"].value*100:.1f}%（歷史高點 FY2022 6.6%、FY2026 計畫 6.0%）。
- 業外 −1.8、稅率 36%（歷史 36–42%）；折舊 6.8%、資本支出 6.3%、營運資金 45% × 營收增量；配息率 33%。
- 折現：rf 2.817%（逾期）、β {inv('beta'):.3f}、ERP 5%、CRP 0.91%、kd＝rf＋0.5pt、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):.3f} 百萬股。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 分部邊際利益率與情境調整（mm_mt、mm_pt、madj） | 公司季度決算概要的事業別營業利益、營業利益增減要因（售價、材料、操業度） |
| 折現率（beta、wacc_adj） | 有息負債（公司計畫年底 883 億日圓）、借款利率、股價 β |
| 同業 P/E（pe_med） | 同業股價與各模型 EPS 改版；賣方共識 EPS（取得後替換） |
| 機器人份額與循環（shr、rcyc） | 公司機器人季營收（H2 FY2026 需 175 億日圓）、JARA 季度受注、中國月產量 |
| 部品成長（gptn、gptl） | 軸承、油壓機器、車用油壓季營收；日系車產 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 2a：全球工業機器人裝機（含協作）2026–2032 低／基準／高（下游取數 ID `IR.inst.global.<年>.lo／base／hi`）→ In `inst_fy26`–`inst_fy32` 的情境 C／B／A，照取，只用年增率；以日曆年對 11 月期會計年度。
- 與線模型不一致的自設值：(1) `rcyc`（FY2027 機器人循環偏離 +5%／0%／−10%）——線 2a 低情境沒有負成長年，單一公司需有循環下行；(2) `shr`（份額與價格 +2%／0%／−3%）——線模型無個別廠商份額。
- 只作依據、未進公式：中國國產品牌占比 55%（`IR.share.china_domestic.2025`）、中國產量 1–9 月 +29.1%、JARA 2026 受注預測。每台售價與出貨台數未取得，機器人營收不拆台數 × 單價。線 2b（人形）未使用：公司未揭露相關營收。

## 檔案
- `build_nachi.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/nachi`、`python3 tools/company_html/check_company_html.py physical_ai/nachi`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`。

## 版本紀錄
- {VER}（2026-12-24）：以第 3 季事業別利益核對邊際利益率（機械工具 15%、部品 12% 低於今年前三季實績 21.7%、26.3%，不改）；同業 NSK、Schaeffler 的分母改用兩檔 v0.2 的每股盈餘（同業中位數不變）；同業倍數由 7 家直接取中位數改為照分部獲利加權兩組中位數，並改乘 FY2028 每股盈餘。現價 {inv('px'):,.0f}（{str(inv('px_date'))[:10]} 收盤）；加權目標價 {f0(tp)}、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}、投資建議 {g(f"B{VR['rec']}")}。同一收盤下前版為 1,742、+53.7%、強力買進。
- v0.1（2026-11-29）：初版；現價 4,495（2026-11-20 收盤，分割前口徑）；加權目標價 8,381、上檔 +86.5%、估值評等 強力買進、投資建議 強力買進。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    OUT = main()
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
