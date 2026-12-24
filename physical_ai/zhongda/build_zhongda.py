# 中大力德（002896.SZ，深圳證券交易所）個股模型 v0.2 建置腳本
# 產出：physical_ai/zhongda/dist/20261224_中大力德個股模型_v0.2.xlsx（LibreOffice 重算後的成品，含公式與快取值）
# 結構：命題模組（Thesis：精密減速器內的「機器人行星減速器」子列＝線 6 機器人行星減速機市場（五線歸因）× 本公司金額份額；
#       其餘為減速電機、智能執行單元、工業用精密減速器等既有業務）→ 官方產品分部（減速電機／精密減速器／智能執行單元／配件／其他業務）
#       → 標準損益表 → FCFF DCF＋同業 P/E。
# 敏感度：每個案例覆寫 In 頁基準欄後整本重建、LibreOffice 重算（整本重算，不用閉式近似）；反解同法以二分搜尋。
# 規格：docs/plan/個股模型原則_命題加營收分部.md、docs/plan/個股DCF標準規格.md、docs/plan/高不確定性預估工作原則.md；
#       physical_ai/docs/20261123_工作單_新建個股模型第二批起.md、20261129_工作單_第四批補充.md（具名儲存格命名、跨頁範圍公式寫法）。
#       實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics 協調檔。
# 用法：python3 physical_ai/zhongda/build_zhongda.py   （需要 soffice；暫存於家目錄下 zhongda_build）
import glob
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
NAME = f"20261224_中大力德個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
HOMEDIR = os.path.expanduser("~")
TMP = os.path.join(HOMEDIR, "zhongda_build")
LO = ["soffice", f"-env:UserInstallation=file://{HOMEDIR}/lo_zhongda", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML"]

L4 = os.path.join(ROOT, "physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx")
L6 = os.path.join(ROOT, "physical_ai/lines/components/dist/20261116_共用零組件單位經濟_v0.1.xlsx")
L4N, L6N = (os.path.relpath(p, ROOT) for p in (L4, L6))

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
HDRF = PatternFill("solid", fgColor="DDEBF7")
SECF = PatternFill("solid", fgColor="F2F2F2")
WRAP = Alignment(wrap_text=True, vertical="top")

# ---------------- 出處 ----------------
S_PX = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv：002896.SZ；未還原股利）"
S_AR = "公司 2025 年年度報告全文（2026-04-16 公告；https://disc.static.szse.cn/disc/disk03/finalpage/2026-04-16/134ab42c-679a-4486-8851-df587edb1754.PDF，本輪讀取前半部）：分產品營收與毛利率、分地區、產銷量、前五名客戶、利潤分配預案、總股本、非經常性損益、扣非淨利、購建長期資產現金、在建工程"
S_SINA = "新浪財經 中大力德財務報表頁（https://money.finance.sina.com.cn/corp/go.php/vFD_ProfitStatement/stockid/002896/ctrl/2025/displaytype/4.phtml 與同站 2023、2024、2026 年利潤表、2026 年資產負債表、2025 年現金流量表頁，2026-11-30 讀取；資料商轉錄法定財報，單位萬元）"
S_Q3 = "西南證券 中大力德 2026 年三季報點評（東方財富研報頁 https://data.eastmoney.com/report/info/AP202611091831541251.html，2026-11 上旬）：前三季營收 9.32 億元（+21.88%）、歸母淨利 0.52 億元（−9.27%）、扣非 0.38 億元（−13.87%）；第 3 季營收 3.36 億元（+34.90%）、歸母淨利 0.24 億元（+122.62%）、毛利率 25.53%；前三季經營現金流 −0.65 億元；RV 募投項目產能利用率 34.5%；具身智能一代行星減速器量產銷售、關節模組送樣；泰國廠房基本完工（公司三季報原文未直接讀取）"
S_CONS = "同花順 F10 盈利預測頁（http://basic.10jqka.com.cn/002896/worth.html，截至 2026-11-09，6 個月內 3 家：光大 2026-09-01、西南 2026-08-30、群益 2026-06-25）：2026／2027／2028 年 EPS 均值 0.42／0.52／0.62 元、淨利均值 0.81／1.01／1.22 億元、營收均值 12.21／14.50／16.87 億元；頁面未列目標價"
S_DZ = "西南證券同篇報告與證券時報網報導：2026-09-28 公布定增預案，擬募資不超過 5.3 億元（具身智能關節模組 2.5 億、工業分布式執行單元 1.5 億、研發中心 0.3 億、補充流動資金 1.0 億）；2026-10-16 臨時股東會通過；尚待交易所審核與證監會註冊"
S_SAP = "資料商 stockanalysis.com statistics 頁（https://stockanalysis.com/quote/she/002896/statistics/，頁面報價日 2026-10-09，收盤 56.87 元）：5 年 β 0.25、總股本 196.52 百萬股、前瞻 P/E 無（n/a）"
S_PEER = "同業前瞻 P/E 與 β：取自本專案既有個股模型的同口徑數字（physical_ai/inovance、zhaowei、tuopu、shuanghuan 由 physical_ai/keli 模型 Comp 頁轉引；nabtesco 模型 In 頁 pe_self；harmonic_drive 模型 Comp 頁本公司列；hengli 模型 Comp 頁本公司列；leaderdrive、moons 模型 Comp 頁本公司列；五洲新春取 wuzhou 模型）"
S_RF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與 zhaowei、sanhua、tuopu、keli 等模型同一取值，跨模型一致）"
S_CRP = "Damodaran 國家風險溢酬（2026-01-05）：China CRP 0.91%（與 zhaowei、keli 等模型同一取值）"
S_CLOSE = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
IP_BRK = "券商研究報告：有銷售研究與維持評等的誘因；歷史數字為轉錄，預測為券商自設"
IP_SA = "資料商彙整賣方共識，財報前的值未必更新"
IP_CO = "發行公司說法，有股價與融資誘因"


# ---------------- 線模型取數（以鍵與數值比對找列，不以列號） ----------------
def _ds_rows(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ds = wb["下游取數"]
    out = {}
    for r in range(1, ds.max_row + 1):
        k = ds.cell(r, 1).value
        if isinstance(k, str) and k not in out: out[k] = (r, [ds.cell(r, c).value for c in range(1, 10)])
    return wb, out


def line_data():
    cl = openpyxl.utils.get_column_letter
    wb4, l4 = _ds_rows(L4)
    wb6, l6 = _ds_rows(L6)
    ws = wb6["計算"]; wi = wb6["輸入"]
    d = {"u": {}, "m": {}, "rv": {}, "ship": {}}
    rv_rows = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "RV"]
    pl_rows = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "PL"]
    price_r = pl_rows[0]   # 行星減速機單價路徑（美元／顆）
    r26, v26 = l6["RV 減速機市場規模 2026"]
    for s, c in (("C", 1), ("B", 2), ("A", 3)):   # v[1]=低 v[2]=基準 v[3]=高
        tgt = v26[c]
        mr_rv = [r for r in rv_rows if isinstance(ws.cell(r, 3).value, (int, float)) and abs(ws.cell(r, 3).value - tgt) < 1e-6]
        assert len(mr_rv) == 1, ("線 6 計算頁找不到與下游取數 RV 2026 市場一致的列", s, tgt)
        mr = mr_rv[0] + 1
        assert ws.cell(mr, 1).value == "PL", ("RV 市場列下一列不是行星減速機", mr)
        ur = max(r for r in pl_rows if r < mr)
        for y in range(2026, 2033):
            c_ = 3 + y - 2026
            u, p, m = ws.cell(ur, c_).value, ws.cell(price_r, c_).value, ws.cell(mr, c_).value
            assert abs(u * p / 100 - m) < 1e-6, ("線 6 行星需求量 × 單價 ≠ 市場規模", s, y)
            d["u"][(y, s)] = (u, f"{L6N} 計算!{cl(c_)}{ur}")
            d["m"][(y, s)] = (m, f"{L6N} 計算!{cl(c_)}{mr}")
    att = pl_rows[-1]   # 2030 五線歸因列：L＝合計、M＝人形占比
    assert abs(ws.cell(att, 12).value - d["m"][(2030, "B")][0]) < 1e-6, "線 6 行星 2030 歸因合計 ≠ 基準市場"
    d["hum_sh"] = (ws.cell(att, 13).value, f"{L6N} 計算!M{att}")
    d["att"] = (ws.cell(att, 12).value, f"{L6N} 計算!L{att}")
    ir = [r for r in range(1, wi.max_row + 1) if wi.cell(r, 1).value == "PL"]
    prr = [r for r in ir if "美元" in str(wi.cell(r, 3).value)][0]
    d["p6"] = [(wi.cell(prr, c).value, f"{L6N} 輸入!{cl(c)}{prr}") for c in (4, 5, 6)]
    d["pd6"] = [(wi.cell(prr, c).value, f"{L6N} 輸入!{cl(c)}{prr}") for c in (7, 8, 9)]
    for y in (2026, 2030, 2032):
        r, v = l6[f"RV 減速機市場規模 {y}"]
        for s, c, col in (("A", 3, "D"), ("B", 2, "C"), ("C", 1, "B")):
            d["rv"][(y, s)] = (v[c], f"{L6N} 下游取數!{col}{r}（RV 減速機市場規模 {y}）")
    for y in (2026, 2030):
        r, v = l4[f"SHIP_{y}"]; d["ship"][y] = (v[3], f"{L4N} 下游取數!D{r}（SHIP_{y}）")
    return d


LD = line_data()

# ---------------- In 頁輸入 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 來源誘因, 說明)
IN = [
    ("sec", "1. 市場資料與日期"),
    ("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", S_PX, "", "資料截止日 2026-11-30；股價 2026-11-20；成品日 2026-12-24"),
    ("px", "現價（2026-11-20 收盤，A 股）", "元", None, 48.36, None, "Verified", S_PX, "", "csv 值 48.360001"),
    ("val_date", "評價日", "日期", None, "=DATE(2026,12,31)", None, "Assumed", "本專案慣例：評價日 2026-12-31（會計年度＝日曆年，FY2026 在評價日已結束）", "", "折現期間由評價日起算"),
    ("tp_date", "目標時點（px_date 後 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "＝EDATE(px_date,12)（原則第 10 節第 26 條）", "", ""),
    ("bs_date", "資產負債表日", "日期", None, "=DATE(2026,9,30)", None, "Verified", S_SINA, "", "2026 年三季報資產負債表（資料商轉錄）"),
    ("stub_frac", "Stub 期（資產負債表日→評價日）", "年", None, "=(val_date-bs_date)/365", None, "Derived", "＝(評價日 − 資產負債表日) ÷ 365", "", "Stub FCFF＝FY2026 FCFF × stub_frac"),
    ("sh_v", "評價日股數（總股本）", "百萬股", None, 196.52267, None, "Verified", S_AR + "：總股本 196,522,670 股（2025-12-31；2024 年度每 10 股轉增 3 股後）；" + S_SINA + "：2026-09-30 股本 19,652.27 萬元", "", "股權激勵與可轉債：未找到；定增未完成，基準不計（見 h_iss）"),
    ("fx", "美元兌人民幣（2026-11-20）", "元／美元", None, 6.6665, None, "Verified", S_CLOSE + "：CNY=X", "", "把線 6 行星減速機市場（美元）換成人民幣"),
    ("cash_v", "現金（2026-09-30：貨幣資金）", "百萬元", None, 78.0366, None, "Verified", S_SINA + "：貨幣資金 7,803.66 萬元；無交易性金融資產", "", ""),
    ("ltinv_v", "長期股權投資（2026-09-30）", "百萬元", None, 3.4326, None, "Verified", S_SINA + "：343.26 萬元", "", "聯營企業，以帳面值計"),
    ("inv_k", "長期投資計入淨現金的比例", "%", 0.5, 1.0, None, "Assumed", "基準以帳面值全額計入；低案打五折（未上市股權流動性低）", "", "金額小"),
    ("debt_v", "有息負債（2026-09-30：短期借款＋一年內到期的非流動負債＋租賃負債）", "百萬元", None, "=409.2242+6.0882+4.5449", None, "Verified", S_SINA + "：短期借款 40,922.42 萬元、一年內到期的非流動負債 608.82 萬元、租賃負債 454.49 萬元；無長期借款與應付債券", "", "只計有息借款與融資租賃（本專案口徑）；一年內到期的非流動負債明細未取得，視為租賃與借款"),
    ("nci_bk", "少數股東權益帳面值（2026-09-30）", "百萬元", None, 1.7426, None, "Verified", S_SINA + "：174.26 萬元", "", "本專案口徑：少數股東權益一律以帳面值從股權價值扣除"),
    ("cons_eps", "資料商共識 2027 年 EPS（對照用）", "元", None, 0.52, None, "Interested-party", S_CONS, IP_SA, "只用於 Recon 與 Comp 的對照列，不進目標價；賣方目標價未找到"),
    ("sec", "2. 實績錨（FY2026＝2026 年，會計年度＝日曆年）"),
    ("rev_9m", "2026 年 1–9 月營收", "百萬元", None, 932.1, None, "Verified", S_Q3 + "；" + S_SINA + "（2025 年 1–9 月 764.81 × 1.2188＝932.15）", "", "公司公告原文未直接讀取；億元兩位小數轉錄，模型取 932.1"),
    ("g_9m", "2026 年 1–9 月營收年增", "%", None, 0.2188, None, "Verified", S_Q3, "", ""),
    ("qtr4_g", "2026 年第 4 季營收年增", "%", 0.05, 0.20, 0.35, "Assumed", "第 3 季 +34.9%、上半年 +15.6%（" + S_Q3 + "）；資料商共識全年 12.21 億元隱含第 4 季年增約 5%（三季報前，" + S_CONS + "），取為低案", "", "FY2026 營收＝1–9 月實績＋2025Q4 ×（1＋qtr4_g）；2025Q4＝2025 全年 − 1–9 月 ÷（1＋g_9m）"),
    ("sh_gm", "FY2026 減速電機 占營收", "%", None, "=Hist!E8/Hist!E4", None, "Derived", "＝2025 年占比（" + S_AR + "）", "", "2026 年分產品營收未取得；沿用 2025 年結構"),
    ("sh_pr", "FY2026 精密減速器 占營收", "%", None, "=Hist!E9/Hist!E4", None, "Derived", "＝2025 年占比", "", ""),
    ("sh_act", "FY2026 智能執行單元 占營收", "%", None, "=Hist!E10/Hist!E4", None, "Derived", "＝2025 年占比", "", ""),
    ("sh_acc", "FY2026 配件 占營收", "%", None, "=Hist!E11/Hist!E4", None, "Derived", "＝2025 年占比", "", "其他業務＝餘數"),
    ("gm_fy26", "FY2026 毛利率", "%", None, 0.245, None, "Derived", "2026 年上半年 23.28%（" + S_SINA + "）；第 3 季 25.53%（" + S_Q3 + "）；1–9 月約 24.1%（推算）；第 4 季假設約同第 3 季", "", "三季報營業成本未直接取得"),
    ("opex_fy26", "FY2026 銷售＋管理＋研發費用率", "%", 0.165, 0.175, 0.185, "Derived", "＝2026 年上半年三項費用 103.97 百萬元 ÷ 營收 596.55 百萬元 17.4%（" + S_SINA + "）；2025 年 18.5%", "", "三季報費用明細未取得"),
    ("sec", "3. 命題模組：機器人行星減速器（線 6 市場 × 本公司金額份額）"),
    ("rob_rev26", "FY2026 機器人行星減速器營收（人形、協作、AMR 用）", "百萬元", 10.0, 30.0, 60.0, "Assumed", "公司未揭露機器人用減速器營收（未找到）；券商稱具身智能一代行星減速器已量產銷售、關節模組送樣（" + S_Q3 + "）。基準 30 約為 2025 年精密減速器營收的 12%", IP_BRK, "2026 年隱含份額＝本值 ÷ 線 6 基準市場（人民幣），見 Thesis"),
    ("hu_k", "機器人行星減速機市場相對線 6 的倍數（全部情境）", "x", None, 1.0, 2.0, "Assumed", f"基準＝線 6 原值（2030 年基準市場 {LD['hum_sh'][0]:.0%} 來自人形，{LD['hum_sh'][1]}）；高案 2 倍", "", "反解變數；等同放大人形出貨、每台行星用量或單價"),
    ("g_ao", "其他業務 年增（FY2027 起）", "%", 0.0, 0.05, 0.10, "Assumed", "其他業務 2025 年 +28.9%（" + S_AR + "）；金額小", "", ""),
    ("sec", "4. 命題模組：情境專屬驅動（A 樂觀／B 基準／C 保守；只列基準欄，不設敏感度區間）"),
    ("fshare_A", "情境 A：2030 年占線 6 機器人行星減速機市場份額（金額）", "%", None, 0.12, None, "Assumed", "2026 年隱含份額見 Thesis（基準約 6%）；本公司份額線模型未取得；中國人形旋轉關節多用行星減速（線 4 README）", "", "2026 隱含份額線性走到 2030，其後持平"),
    ("fshare_B", "情境 B：2030 年占線 6 機器人行星減速機市場份額（金額）", "%", None, 0.06, None, "Assumed", "同上；基準取 2026 年隱含份額約持平", "", ""),
    ("fshare_C", "情境 C：2030 年占線 6 機器人行星減速機市場份額（金額）", "%", None, 0.02, None, "Assumed", "同上；整機廠自製關節或集中向雙環、兆威等採購", "", ""),
    ("gcore_A", "情境 A：既有業務（減速電機、智能執行單元、工業用精密減速器、配件）營收年增（FY2027 起）", "%", None, 0.14, None, "Assumed", "全公司 2023–2025 年營收年增 −10.1%、+6.6%；2026 年 1–9 月 +21.9%；資料商共識 2027、2028 年 +18.8%、+16.3%（" + S_CONS + "）", "", "自動化、物流輸送與工業機器人需求"),
    ("gcore_B", "情境 B：既有業務營收年增（FY2027 起）", "%", None, 0.08, None, "Assumed", "同上", "", ""),
    ("gcore_C", "情境 C：既有業務營收年增（FY2027 起）", "%", None, 0.02, None, "Assumed", "同上；回到 2023–2025 年平均", "", ""),
    ("gcore27_A", "情境 A：FY2027 既有業務營收年增", "%", None, 0.22, None, "Assumed", "見輸入表", "", "只用於 FY2027；FY2028 起改用長期年增"),
    ("gcore27_B", "情境 B：FY2027 既有業務營收年增", "%", None, 0.15, None, "Assumed", "見輸入表", "", "只用於 FY2027；FY2028 起改用長期年增"),
    ("gcore27_C", "情境 C：FY2027 既有業務營收年增", "%", None, 0.04, None, "Assumed", "見輸入表", "", "只用於 FY2027；FY2028 起改用長期年增"),
    ("gmend_A", "情境 A：FY2030 毛利率", "%", None, 0.28, None, "Assumed", "2023 年 22.9%、2024 年 25.9%、2025 年 26.1%、2026 年 1–9 月約 24.1%、第 3 季 25.5%", "", "FY2026 起線性走到 FY2030，其後持平"),
    ("gmend_B", "情境 B：FY2030 毛利率", "%", None, 0.26, None, "Assumed", "同上；RV 募投產能利用率 34.5% 仍虧損（" + S_Q3 + "），稼動提升後回到 2025 年水準", "", ""),
    ("gmend_C", "情境 C：FY2030 毛利率", "%", None, 0.22, None, "Assumed", "同上；新產能折舊與降價壓力，回到 2023 年水準以下", "", ""),
    ("tp_wA", "情境權重 A", "", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", ""),
    ("tp_wB", "情境權重 B", "", None, 0.50, None, "Assumed", "同上", "", ""),
    ("tp_wC", "情境權重 C", "", None, 0.25, None, "Assumed", "同上", "", ""),
    ("sec", "5. 損益與現金流"),
    ("ts_r", "稅金及附加 ÷ 營收", "%", 0.008, 0.010, 0.012, "Derived", "2023–2025 年 0.84%、1.19%、0.99%；2026 年上半年 0.94%（" + S_SINA + "）", "", ""),
    ("opex_end", "FY2030 銷售＋管理＋研發費用率", "%", 0.15, 0.165, 0.18, "Assumed", "2023–2025 年 16.2%、17.4%、18.5%；營收放大後規模效益", "", "FY2026→FY2030 線性，其後持平"),
    ("oi_r", "其他營業損益淨額（其他收益 − 減值等）÷ 營收", "%", 0.005, 0.010, 0.015, "Derived", "Hist 殘差：2023–2025 年 1.46%、1.21%、0.73%（其他收益、減值明細未取得）", "", "計入核心營業利益"),
    ("inv_y", "現金收益率", "%", 0.0, 0.005, 0.01, "Assumed", "活期與定存利率；現金僅約 78 百萬元", "", "業外；DCF 另以淨負債計入，不重複"),
    ("nonop_one", "FY2026 業外其他（聯營投資損失、營業外收支）", "百萬元", -4.0, -2.0, 0.0, "Derived", "2026 年上半年投資收益 −0.29、營業外淨額 −1.25（" + S_SINA + "）", "", "只影響 FY2026；不進 FCFF"),
    ("tax_r", "有效稅率", "%", 0.03, 0.06, 0.12, "Derived", "2023–2025 年 3.0%、5.8%、8.3%；2026 年上半年 −0.7%（" + S_SINA + "）；高新技術企業 15% 稅率加研發加計扣除", "", "NOPAT 也用此稅率"),
    ("nci_r", "少數股東損益 ÷ 稅後淨利", "%", None, 0.0, None, "Derived", "2023–2025 年 0.6%、−0.2%、−0.4%；2026 年上半年 −0.1%（" + S_SINA + "）", "", "金額極小，基準 0"),
    ("payout", "配息率", "%", None, "=23.5827/62.706", None, "Verified", S_AR + "：2025 年度每 10 股派 1.20 元，合計 23.58 百萬元，÷ 歸母淨利 62.71 百萬元", "", "用於收支關卡與目標時點前股利"),
    ("da_base", "FY2026 折舊攤銷 ÷ 營收", "%", None, "=Hist!E34/Hist!E4", None, "Derived", "＝2025 年折舊攤銷 98.9 百萬元 ÷ 營收（" + S_SINA + "）", "", "之後線性收斂到資本支出比例 × da_ss（FY2032）"),
    ("da_ss", "穩態折舊 ÷ 資本支出", "x", None, 0.8, None, "Assumed", "穩態資本支出高於折舊（成長）", "", ""),
    ("cx_fy26", "FY2026 資本支出", "百萬元", 120, 160, 220, "Assumed", "2024、2025 年購建長期資產現金 154.3、150.4 百萬元（" + S_AR + "）；2026-09-30 固定資產 890、在建工程 169 百萬元（2025 年底在建工程 207）；泰國廠房基本完工（" + S_Q3 + "）", "", "2026 年 1–9 月資本支出未取得"),
    ("cx_r", "資本支出 ÷ 營收（FY2027 起）", "%", 0.07, 0.10, 0.14, "Assumed", "2024 年 15.8%、2025 年 14.4%；定增擬投 4.3 億元於關節模組、分布式執行單元與研發中心（" + S_DZ + "），基準未計入定增專案", "", ""),
    ("nwc_r", "營運資金增加 ÷ 營收增量", "%", 0.15, 0.30, 0.45, "Assumed", "2026-09-30 應收帳款 213、應收票據與應收款項融資 122、存貨 378、應付帳款 260 百萬元，淨額約占年營收三成五；2026 年 1–9 月經營現金流 −65 百萬元", "", ""),
    ("h_iss", "定增占擴大後股本（尾端事件，基準 0）", "%", None, 0.0, 0.065, "Assumed", S_DZ + "；高案＝5.3 億元 ÷（現價 × 80%）約 13.7 百萬股，占擴大後股本約 6.5%", "", "原則第 10 節第 19 條：尚未註冊的事件進 Sens、不進基準；募資專案資本支出亦未進基準"),
    ("h_disc", "定增價格相對現價折價", "%", None, 0.20, None, "Assumed", "A 股定增發行價下限＝定價基準日前 20 個交易日均價 80%（規則下限；實際定價未知）", "", "只在 h_iss＞0 時有作用"),
    ("sec", "6. 折現率（DCF 標準規格第 2 節）"),
    ("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", S_RF, "", "日期 2026-11-05，較股價基準日早 11 個交易日（逾期；跨模型一致，下次全面改版更新）"),
    ("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", S_CRP, "", ""),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", ""),
    ("b_own", "本公司 5 年 β（原始）", "x", None, 0.25, None, "Interested-party", S_SAP, IP_SA, "A 股中小型股 β 偏低；題材股價波動大但與大盤相關性低"),
    ("b_peer", "同業 5 年 β 中位數（原始）", "x", None, "=MEDIAN(Comp!H5:H11)", None, "Derived", "＝Comp 頁核心同業 β 中位數", "", ""),
    ("beta", "β（兩來源 Blume 調整後中位數）", "x", "=beta-0.3", "=MEDIAN(0.67*b_own+0.33,0.67*b_peer+0.33)", "=beta+0.3", "Derived", "Blume 0.67β＋0.33；兩來源＝本公司、同業中位數（DCF 標準規格第 2 節）", "", "敏感度 ∓0.3（跨模型慣例）"),
    ("kd", "稅前債務成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt；2025 年財務費用 6.8 百萬元 ÷ 平均短期借款約 2%（含匯兌）", "", ""),
    ("wacc_adj", "WACC 調整（敏感度用）", "pt", -0.01, 0, 0.01, "Assumed", "基準 0；敏感度 ±1pt；另有「WACC 改為 9%」案例", "", ""),
    ("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過計價幣別 10 年期公債殖利率", "", ""),
    ("g_tv", "永續成長率", "%", 0.01, "=MIN(g_cap,rf)", 0.03, "Derived", "＝MIN(g_cap, rf)", "", "敏感度 1%／3%（3% 超過 rf，只作敏感度）"),
    ("ronic_sp", "RONIC − WACC", "pt", None, 0, 0.05, "Assumed", "RONIC 預設＝WACC（新投資價值中性）", "", ""),
    ("tv_alt", "終值改用 FCFF ×（1＋g）（0＝否，1＝是）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節敏感度", "", ""),
    ("sec", "7. 同業倍數與權重"),
    ("pe_peer", "同業前瞻 P/E 中位數", "x", "=MIN(Comp!Q5:Q13)", "=MEDIAN(Comp!Q5:Q13)", "=MAX(Comp!Q5:Q13)", "Derived", "＝Comp 頁核心同業前瞻 P/E 中位數；分母取各家既有個股模型所列同口徑數字（" + S_PEER + "）；逾 100 倍者不進中位數", "", "敏感度＝同業最低／最高；Comparable 取用年度 FY2028（預設）"),
    ("rel_k", "相對倍數係數（本公司 ÷ 同業）", "x", None, 1.0, 1.5, "Assumed", "1.00（本專案統一口徑：缺本公司與同業同期的歷史倍數）", "", "高案 1.5 倍（未查核，不作依據）；現行相對倍數見 Val"),
    ("w_dcf", "DCF 權重（Comparable＝1 − 本值）", "%", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設 DCF 50%＋同業倍數 50%", "", ""),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
IN = _tdb.own(IN, __file__)
SCN_DRIVERS = [("fshare", "2030 年機器人行星減速機市場份額（金額）"), ("gcore27", "FY2027 既有業務營收年增"), ("gcore", "既有業務營收年增（FY2028 起）"), ("gmend", "FY2030 毛利率")]

YRS = list(range(2023, 2033))
COL = {y: openpyxl.utils.get_column_letter(3 + i) for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
TC = {y: openpyxl.utils.get_column_letter(4 + (y - 2025)) for y in range(2025, 2033)}  # Thesis：D＝2025 … K＝2032
SC = "ABC"
LINE_SC = {"A": "線模型高情境", "B": "線模型基準", "C": "線模型低情境"}
SEG = [("gmot", "減速電機", 8, "sh_gm"), ("act", "智能執行單元", 10, "sh_act"), ("acc", "配件", 11, "sh_acc")]
WACC9 = "WACC 改為 9%（平移基準 WACC；其他輸入不變）"


def short(s):
    """Recon 說明欄（HTML 會顯示）：去掉網址與 repo 路徑，改用簡稱。"""
    s = str(s)
    for p_, n_ in ((L4N, "線 4 成品"), (L6N, "線 6 成品")):
        s = s.replace(p_, n_)
    s = re.sub(r"[；;]?\s*https?://[^\s）)；]+", "", s)
    s = re.sub(r"（[A-Z][A-Z0-9]*_[A-Z0-9_]+）", "", s)
    return s


def hdr(ws, r, labels, c0=1):
    for j, h in enumerate(labels):
        c = ws.cell(r, c0 + j, h); c.font = BOLD; c.fill = HDRF


def dn(wb, name, ref):
    assert not re.match(r"^[A-Za-z]{1,3}[0-9]+$", name) and not re.match(r"^[RrCc][0-9]", name), name
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def T(x, f="#,##0"):
    return f'TEXT({x},"{f}")'


def make(over=None, sens=None):
    """over：{鍵: 數值} 覆寫 In 基準欄；sens：最終建置時寫入 Sens 頁的結果 dict。"""
    over = over or {}
    wb = openpyxl.Workbook()
    RD = wb.active; RD.title = "README"
    IW = wb.create_sheet("In"); HI = wb.create_sheet("Hist"); Q = wb.create_sheet("Q"); LN = wb.create_sheet("線取數"); TH = wb.create_sheet("Thesis")
    PL = wb.create_sheet("PL"); DC = wb.create_sheet("DCF"); V = wb.create_sheet("Val"); CP = wb.create_sheet("Comp")
    SE = wb.create_sheet("Sens"); RC = wb.create_sheet("Recon"); DZ = wb.create_sheet("對帳"); RK = wb.create_sheet("Risk"); SO = wb.create_sheet("Sources")

    # ================= In =================
    IW["A1"] = ("In 頁：藍字為輸入。基準欄 E 進主模型；敏感度低（D）／敏感度高（F）只用於 Sens 頁（一次動一個參數、整本重算），不進目標價。"
                "情境 A／B／C 的差異只寫在情境專屬列（第 4 節）與線模型情境路徑（線取數頁：A＝線模型高、B＝基準、C＝低），最後一節「情境驅動對照」純展示。")
    IW["A2"] = "單位：百萬元人民幣，除另註；會計年度＝日曆年（FY2026＝2026 年）。中國會計準則（法定財報口徑）。"
    hdr(IW, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因", "說明"])
    r = 4; KR = {}
    for row in IN:
        if row[0] == "sec":
            IW.cell(r, 1, row[1]).font = BOLD; IW.cell(r, 1).fill = SECF; r += 1; continue
        k, lab, unit, lo, base, hi, tag, src, inc, note = row
        assert not ("http" in src and "未取得" in src), k   # HTML「未取得」清單會顯示整格文字，不得帶網址
        if k in over: base = over[k]
        IW.cell(r, 1, k); IW.cell(r, 2, lab); IW.cell(r, 3, unit)
        for c, v in ((4, lo), (5, base), (6, hi)):
            if v is not None:
                cc = IW.cell(r, c, v); cc.font = BLUE
                if unit in ("%", "%／年"): cc.number_format = "0.0%"
                if unit == "日期": cc.number_format = "yyyy-mm-dd"
        IW.cell(r, 7, tag); IW.cell(r, 8, src); IW.cell(r, 9, inc); IW.cell(r, 10, note)
        dn(wb, k, f"In!$E${r}"); KR[k] = r; r += 1
    LAST_IN = r - 1
    r += 1
    IW.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字，本節不被任何公式引用）").font = BOLD; r += 1
    hdr(IW, r, ["驅動", "項目", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "引用與說明"]); r += 1
    for d, lab in SCN_DRIVERS:
        IW.cell(r, 1, d); IW.cell(r, 2, lab)
        for j, s in enumerate(SC):
            IW.cell(r, 4 + j, f"=E{KR[d + '_' + s]}")
        IW.cell(r, 8, f"引用 In 頁 {d}_A／{d}_B／{d}_C；情境專屬輸入"); r += 1
    IW.cell(r, 1, "scn_w"); IW.cell(r, 2, "情境權重")
    for j, s in enumerate(SC):
        IW.cell(r, 4 + j, f"=E{KR['tp_w' + s]}")
    IW.cell(r, 8, "引用 In 頁 tp_wA／tp_wB／tp_wC；合計＝1；線模型市場路徑（線取數頁）A＝高、B＝基準、C＝低，非本頁輸入")
    for col, w in zip("ABCDEFGHIJ", (12, 46, 10, 11, 12, 11, 15, 70, 30, 50)):
        IW.column_dimensions[col].width = w

    # ================= Hist（年度；百萬元；中國會計準則）=================
    HI["A1"] = "Hist：歷史財務（百萬元人民幣；中國會計準則）。分產品與 2025 年營收取自公司 2025 年報原文；其餘為資料商轉錄法定財報；「未取得」＝本輪未取得。公式只引用本頁（定義名稱 h_*）。"
    hdr(HI, 3, ["項目", "", "FY2023", "FY2024", "FY2025", "標記", "來源", "來源誘因"])
    NA = "未取得"
    HROWS = [  # (列, 鍵, 項目, [2023, 2024, 2025], 標記, 來源)
        (4, "h_rev", "營業收入", [1085.9846, 976.3430, 1040.8923], "Verified", S_SINA + "；2024、2025 年與 " + S_AR + " 一致（976,342,989.09 元、1,040,892,337.85 元）"),
        (5, "h_cogs", "營業成本", [837.5562, 723.4407, 769.1920], "Verified", S_SINA),
        (6, "h_gp", "毛利（＝營收 − 營業成本）", ["=C4-C5", "=D4-D5", "=E4-E5"], "Derived", "＝營業收入 − 營業成本；年報 2025 年綜合毛利率 26.10%"),
        (7, "h_gm", "毛利率", ["=C6/C4", "=D6/D4", "=E6/E4"], "Derived", "＝毛利 ÷ 營收"),
        (8, "h_seg_m", "減速電機 營收", [NA, 345.3653, 373.4873], "Verified", S_AR + "（2025：373,487,349.13 元，+8.14%，毛利率 31.22%；2024：345,365,270.39 元）"),
        (9, "h_seg_p", "精密減速器 營收（行星、RV、諧波）", [NA, 242.5519, 252.3604], "Verified", S_AR + "（2025：252,360,374.42 元，+4.04%，毛利率 21.44%；2024：242,551,909.71 元）；機器人用營收未揭露"),
        (10, "h_seg_a", "智能執行單元 營收", [NA, 370.2176, 391.6746], "Verified", S_AR + "（2025：391,674,571.11 元，+5.80%，毛利率 25.08%；2024：370,217,648.31 元）"),
        (11, "h_seg_x", "配件 營收", [NA, 5.9398, 7.5568], "Verified", S_AR + "（2025：7,556,759.51 元；2024：5,939,817.39 元）"),
        (12, "h_seg_o", "其他業務 營收", [NA, 12.2683, 15.8133], "Verified", S_AR + "（2025：15,813,283.68 元；2024：12,268,343.29 元）"),
        (13, "h_ts", "稅金及附加", [9.0871, 11.6524, 10.3229], "Verified", S_SINA),
        (14, "h_sell", "銷售費用", [44.1077, 40.4136, 48.2585], "Verified", S_SINA),
        (15, "h_admin", "管理費用", [62.0012, 66.0423, 81.0532], "Verified", S_SINA),
        (16, "h_rnd", "研發費用", [70.0020, 63.8495, 62.9565], "Verified", S_SINA),
        (17, "h_opex", "營業費用（銷售＋管理＋研發）", ["=SUM(C14:C16)", "=SUM(D14:D16)", "=SUM(E14:E16)"], "Derived", "＝三項合計"),
        (18, "h_fin", "財務費用", [2.9113, 4.2969, 6.8477], "Verified", S_SINA + "；歸在業外"),
        (19, "h_inv", "投資收益（聯營企業）", [0.0219, -1.1715, -1.0075], "Verified", S_SINA + "；歸在業外；公允價值變動收益資料商頁無數值"),
        (20, "h_oprep", "營業利潤（財報口徑）", [76.2087, 77.2668, 68.7954], "Verified", S_SINA),
        (21, "h_othop", "其他營業損益（其他收益 − 減值等；殘差）", ["=C20-(C6-C13-C17-C18+C19)", "=D20-(D6-D13-D17-D18+D19)", "=E20-(E6-E13-E17-E18+E19)"], "Derived", "＝財報營業利潤 −（毛利 − 稅金及附加 − 三項費用 − 財務費用＋投資收益）；其他收益、信用與資產減值、資產處置收益的明細未取得"),
        (22, "h_op", "營業利益（核心：毛利 − 稅金及附加 − 三項費用＋其他營業損益）", ["=C6-C13-C17+C21", "=D6-D13-D17+D21", "=E6-E13-E17+E21"], "Derived", "不含財務費用與投資收益"),
        (23, "h_opm", "營業利益率（核心）", ["=C22/C4", "=D22/D4", "=E22/E4"], "Derived", ""),
        (24, "h_nonop", "其他收入淨額（業外＝稅前利益 − 核心營業利益）", ["=C25-C22", "=D25-D22", "=E25-E22"], "Derived", "含財務費用、投資收益、營業外收支"),
        (25, "h_pbt", "稅前利益（利潤總額）", [75.8267, 76.8352, 68.1319], "Verified", S_SINA),
        (26, "h_tax", "所得稅", [2.2538, 4.4618, 5.6715], "Verified", S_SINA),
        (27, "h_nit", "稅後淨利（含少數股東）", [73.5729, 72.3734, 62.4604], "Verified", S_SINA),
        (28, "h_nci", "少數股東損益", [0.4249, -0.1770, -0.2456], "Verified", S_SINA),
        (29, "h_ni", "歸屬母公司淨利", [73.1480, 72.5504, 62.7060], "Verified", S_SINA + "；2025 年與年報 62,705,997.34 元一致"),
        (30, "h_eps", "EPS（基本，元；各年報原列，2023–2024 未依轉增追溯）", [0.48, 0.48, 0.32], "Verified", S_SINA),
        (31, "h_dps", "每股股利（元）", [NA, NA, 0.12], "Verified", S_AR + "：每 10 股派 1.20 元（含稅）"),
        (32, "h_sh", "股數（＝淨利 ÷ EPS，百萬股）", ["=C29/C30", "=D29/D30", "=E29/E30"], "Derived", "2024 年度每 10 股轉增 3 股：151.17 → 196.52 百萬股"),
        (33, "h_nrec", "扣除非經常性損益後歸母淨利", [NA, "=72.5504-14.2586", 46.4756], "Verified", S_AR + "（2025：46,475,644.97 元，−20.27%；2024＝歸母淨利 − 非經常性損益 14.26，Derived）"),
        (34, "h_da", "折舊攤銷（固定資產折舊＋無形資產攤銷＋長期待攤）", [NA, NA, "=95.0596+3.4555+0.4231"], "Verified", S_SINA + "（2025 年現金流量表補充資料；使用權資產折舊未取得）"),
        (35, "h_cx", "資本支出（購建長期資產支付的現金）", [NA, 154.3454, 150.3612], "Verified", S_AR),
        (36, "h_ocf", "營業現金流", [NA, NA, 30.7229], "Verified", S_SINA),
    ]
    for (rr, k, lab, vals, tag, src) in HROWS:
        HI.cell(rr, 1, lab)
        for j, v in enumerate(vals):
            if v is not None:
                c = HI.cell(rr, 3 + j, v)
                if not (isinstance(v, str) and (v.startswith("=") or v == NA)): c.font = BLUE
                if k in ("h_gm", "h_opm"): c.number_format = "0.0%"
        HI.cell(rr, 6, tag); HI.cell(rr, 7, src)
        dn(wb, k, f"Hist!$C${rr}:$E${rr}")
    HI.cell(40, 1, "檢查：分部合計 − 營業收入（FY2025，應為 0；來源四捨五入差 < 0.01）")
    HI["E40"] = "=E8+E9+E10+E11+E12-E4"
    HI.column_dimensions["A"].width = 62; HI.column_dimensions["G"].width = 90
    H = lambda rr: (lambda y: f"=Hist!{'CDE'[y - 2023]}{rr}")

    # ================= Q（季度；一列一個數字，單一標記）=================
    Q["A1"] = "Q：2026 年第 1 季、上半年與前三季資料（百萬元）。一列一個項目、單一主要標記；資料商與券商轉錄公司定期報告（三季報原文未直接讀取）；空白＝未取得。"
    hdr(Q, 3, ["項目", "2026Q1", "2026Q2", "2026H1", "2026Q3", "2026 年 1–9 月", "標記", "來源", "來源誘因", "說明"])
    QROWS = [
        (4, "營業收入", [242.3013, "=D4-B4", 596.5529, "=F4-D4", 932.1], "Verified", S_SINA + "；" + S_Q3, "", "1–9 月為億元兩位小數"),
        (5, "營業收入年增", [0.0512, None, 0.1561, 0.3490, 0.2188], "Verified", S_SINA + "（第 1 季、上半年以同期數推算）；" + S_Q3, "", ""),
        (6, "毛利率", [0.2441, None, 0.2328, 0.2553, None], "Verified", S_SINA + "（第 1 季、上半年以營業成本推算）；" + S_Q3, "", "1–9 月約 24.1%（推算）"),
        (7, "銷售＋管理＋研發費用", ["=12.4537+19.5615+16.3107", "=D7-B7", "=26.9229+40.2132+36.8303", None, None], "Verified", S_SINA, "", "三季報費用未取得"),
        (8, "利潤總額", [11.1164, "=D8-B8", 27.5633, None, None], "Verified", S_SINA, "", ""),
        (9, "歸屬母公司淨利", [11.0620, "=D9-B9", 27.7814, "=F9-D9", 51.91], "Verified", S_SINA + "；" + S_Q3, "", "1–9 月 5,191 萬元（−9.3%）"),
        (10, "歸屬母公司淨利年增", [None, None, None, 1.2262, -0.0927], "Verified", S_Q3, "", ""),
        (11, "扣除非經常性損益後歸母淨利", [None, None, None, 19.0, 38.0], "Verified", S_Q3, "", "億元兩位小數"),
        (12, "營業現金流", [None, None, None, None, -65.0], "Verified", S_Q3, "", "去年同期 +35"),
    ]
    for (rr, lab, vals, tag, src, inc, note) in QROWS:
        Q.cell(rr, 1, lab)
        for j, v in enumerate(vals):
            if v is not None:
                c = Q.cell(rr, 2 + j, v)
                if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
                if isinstance(v, float) and abs(v) < 1.5 and rr in (5, 6, 10): c.number_format = "0.00%"
        Q.cell(rr, 7, tag); Q.cell(rr, 8, src); Q.cell(rr, 9, inc); Q.cell(rr, 10, note)
    Q.column_dimensions["A"].width = 44; Q.column_dimensions["H"].width = 90

    # ================= 線取數 =================
    LN["A1"] = ("線取數：本模型讀入的線層級變數年度路徑。線 6「下游取數」頁未列行星減速機，建置時改由線 6 成品「計算」頁讀值：以「下游取數」RV 減速機 2026 市場的低／基準／高值定位各情境區塊，"
                "核對需求量 × 單價＝市場規模，且 2030 年基準市場＝五線歸因列合計。情境對應：A＝線模型高情境、B＝基準、C＝低情境。")
    hdr(LN, 3, ["項目", "情境", ""] + [f"FY{y}" for y in range(2025, 2033)] + ["單位", "來源（檔案與儲存格）"])
    LR = {}
    r = 4
    for key, lab, unit, dd, fmt in (("m", "全球機器人行星減速機市場（線 6，五線歸因）", "百萬美元", LD["m"], "#,##0.0"), ("u", "全球機器人行星減速機需求量（線 6，五線歸因；對照用）", "萬顆", LD["u"], "#,##0.00")):
        for s in SC:
            LN.cell(r, 1, lab); LN.cell(r, 2, f"{s}（{LINE_SC[s]}）")
            srcs = []
            for y in range(2026, 2033):
                v, src = dd[(y, s)]
                c = LN.cell(r, 4 + (y - 2025), v); c.font = BLUE; c.number_format = fmt
                srcs.append(src)
            LN.cell(r, 12, unit); LN.cell(r, 13, f"{srcs[0]} … {srcs[-1]}")
            LR[(key, s)] = r; r += 1
    LN.column_dimensions["A"].width = 52; LN.column_dimensions["M"].width = 110

    # ================= Thesis（命題模組）=================
    TH["A1"] = ("命題模組：精密減速器營收＝機器人行星減速器（FY2026 錨＝In 頁假設值；其後＝線 6 機器人行星減速機市場（五線歸因，人民幣）× 本公司金額份額）＋工業用精密減速器（年增 gcore）；"
                "減速電機、智能執行單元、配件以 gcore 成長，其他業務另計。FY2026＝1–9 月實績＋第 4 季假設。百萬元。")
    TH["A2"] = "欄：D＝FY2025 … K＝FY2032。2026 年隱含份額以線 6 基準市場校準（三情境同一實績年）；線 6 市場含工業機器人與 AMR 用行星，可能與既有業務部分重疊，故機器人子列為上界。"
    hdr(TH, 3, ["項目", "說明", ""] + [f"FY{y}" for y in range(2025, 2033)])
    THR = {}
    r = 4
    for s in SC:
        TH.cell(r, 1, f"情境 {s}").font = BOLD; TH.cell(r, 1).fill = SECF; r += 1
        R = {}
        R["rev26"] = r; TH.cell(r, 1, "FY2026 合併營收（錨）"); TH.cell(r, 2, "＝1–9 月＋2025Q4 ×（1＋qtr4_g）")
        TH[f"{TC[2026]}{r}"] = "=rev_9m+(Hist!E4-rev_9m/(1+g_9m))*(1+qtr4_g)"; r += 1
        R["lm"] = r; TH.cell(r, 1, "機器人行星減速機市場（線 6 × 倍數 × 匯率，百萬元）")
        for y in range(2026, 2033): TH[f"{TC[y]}{r}"] = f"=線取數!{TC[y]}{LR[('m', s)]}*fx*hu_k"
        r += 1
        R["ush"] = r; TH.cell(r, 1, "本公司金額份額"); TH.cell(r, 2, "FY2026＝隱含（以線 6 基準校準）；線性走到 fshare，其後持平")
        TH[f"{TC[2026]}{r}"] = f"=rob_rev26/(線取數!{TC[2026]}{LR[('m', 'B')]}*fx*hu_k)"
        for y in range(2027, 2033):
            TH[f"{TC[y]}{r}"] = f"=${TC[2026]}${r}+(fshare_{s}-${TC[2026]}${r})*MIN(1,({y}-2026)/4)"
        for y in range(2026, 2033): TH[f"{TC[y]}{r}"].number_format = "0.0%"
        r += 1
        R["hum"] = r; TH.cell(r, 1, "精密減速器：機器人行星減速器 營收"); TH.cell(r, 2, "FY2026＝In 頁假設值；其後＝市場 × 份額")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = "=rob_rev26" if y == 2026 else f"={c}{R['lm']}*{c}{R['ush']}"
        r += 1
        R["drv26"] = r; TH.cell(r, 1, "FY2026 精密減速器（錨）"); TH[f"{TC[2026]}{r}"] = f"={TC[2026]}{R['rev26']}*sh_pr"; r += 1
        R["ind"] = r; TH.cell(r, 1, "精密減速器：工業用（RV、行星、諧波）營收"); TH.cell(r, 2, "FY2026＝分部 − 機器人子列；其後年增 gcore")
        for y in range(2026, 2033):
            c = TC[y]
            TH[f"{c}{r}"] = f"={c}{R['drv26']}-{c}{R['hum']}" if y == 2026 else f"={TC[y - 1]}{r}*(1+{'gcore27' if y == 2027 else 'gcore'}_{s})"
        r += 1
        R["harm"] = r; TH.cell(r, 1, "精密減速器 合計")
        for y in range(2026, 2033): c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['ind']}+{c}{R['hum']}"
        r += 1
        for k, nm, hr_, shk in SEG:
            R[k] = r; TH.cell(r, 1, nm); TH.cell(r, 2, "FY2026＝營收 × 2025 年占比；其後年增 gcore")
            for y in range(2026, 2033):
                c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['rev26']}*{shk}" if y == 2026 else f"={TC[y - 1]}{r}*(1+{'gcore27' if y == 2027 else 'gcore'}_{s})"
            r += 1
        R["ao"] = r; TH.cell(r, 1, "其他業務"); TH.cell(r, 2, "FY2026＝餘數；其後年增 g_ao")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['rev26']}*(1-sh_gm-sh_pr-sh_act-sh_acc)" if y == 2026 else f"={TC[y - 1]}{r}*(1+g_ao)"
        r += 1
        R["humsh"] = r; TH.cell(r, 1, "機器人行星減速器占合併營收")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['hum']}/({c}{R['harm']}+{c}{R['gmot']}+{c}{R['act']}+{c}{R['acc']}+{c}{R['ao']})"; TH[f"{c}{r}"].number_format = "0.0%"
        r += 1
        R["prsh"] = r; TH.cell(r, 1, "精密減速器占合併營收")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['harm']}/({c}{R['harm']}+{c}{R['gmot']}+{c}{R['act']}+{c}{R['acc']}+{c}{R['ao']})"; TH[f"{c}{r}"].number_format = "0.0%"
        r += 1
        R["gm"] = r; TH.cell(r, 1, "毛利率路徑"); TH.cell(r, 2, "FY2026＝gm_fy26；線性到 FY2030 gmend，其後持平")
        for y in range(2026, 2033):
            TH[f"{TC[y]}{r}"] = "=gm_fy26" if y == 2026 else f"=gm_fy26+(gmend_{s}-gm_fy26)*MIN(1,({y}-2026)/4)"; TH[f"{TC[y]}{r}"].number_format = "0.0%"
        r += 1
        R["opex"] = r; TH.cell(r, 1, "營業費用率路徑"); TH.cell(r, 2, "FY2026＝opex_fy26；線性到 FY2030 opex_end，其後持平")
        for y in range(2026, 2033):
            TH[f"{TC[y]}{r}"] = "=opex_fy26" if y == 2026 else f"=opex_fy26+(opex_end-opex_fy26)*MIN(1,({y}-2026)/4)"; TH[f"{TC[y]}{r}"].number_format = "0.0%"
        r += 2
        THR[s] = R
    for row in TH.iter_rows(min_row=4, max_row=r, min_col=4, max_col=11):
        for c in row:
            if c.number_format == "General": c.number_format = "#,##0.0"
    TH.column_dimensions["A"].width = 44; TH.column_dimensions["B"].width = 56

    # ================= PL（標準損益表，三情境）=================
    PL["A1"] = ("PL：官方產品分部（減速電機／精密減速器／智能執行單元／配件／其他業務）→ 合併營收 → 標準損益表 → FCFF。"
                "C＝FY2023 … E＝FY2025 為實績（未取得之項目標「未取得」）；F＝FY2026（1–9 月實績＋第 4 季假設）… L＝FY2032。百萬元；中國會計準則（法定財報口徑，GAAP）。")
    PR = {}
    r = 3
    for s in ["B", "A", "C"]:
        R = {}; th = THR[s]
        pre = "" if s == "B" else f"（情境 {s}）"
        PL.cell(r, 1, f"情境 {s}" + ("（基準）" if s == "B" else ("（樂觀）" if s == "A" else "（保守）"))).font = BOLD; PL.cell(r, 1).fill = SECF; r += 1
        R["hdr"] = r; hdr(PL, r, ["項目", "單位"] + [f"FY{y}" for y in YRS]); r += 1

        def row(key, lab, unit, hist=None, fc=None, fmt=None):
            nonlocal r
            R[key] = r; PL.cell(r, 1, lab + pre); PL.cell(r, 2, unit)
            for y in YRS:
                f = (hist(y) if hist else None) if y <= 2025 else (fc(y) if fc else None)
                if f is not None:
                    PL[f"{COL[y]}{r}"] = f
                    if fmt: PL[f"{COL[y]}{r}"].number_format = fmt
            r += 1
        C = lambda y: COL[y]
        row("ind", "精密減速器：工業用（子列）", "百萬元", None, lambda y: f"=Thesis!{TC[y]}{th['ind']}")
        row("hum", "精密減速器：機器人行星減速器（子列）", "百萬元", None, lambda y: f"=Thesis!{TC[y]}{th['hum']}")
        row("harm", "精密減速器 營收", "百萬元", H(9), lambda y: f"=SUM({C(y)}{R['ind']}:{C(y)}{R['hum']})")
        for k, nm, hr_, shk in SEG:
            row(k, nm + " 營收", "百萬元", H(hr_), lambda y, k=k: f"=Thesis!{TC[y]}{th[k]}")
        row("ao", "其他業務 營收", "百萬元", H(12), lambda y: f"=Thesis!{TC[y]}{th['ao']}")
        row("rev", "營收（合併）", "百萬元", H(4), lambda y: f"=SUM({C(y)}{R['harm']}:{C(y)}{R['ao']})")
        chkf = lambda y: f"=SUM({C(y)}{R['harm']}:{C(y)}{R['ao']})-{C(y)}{R['rev']}"
        row("chk", "檢查：分部合計 − 合併營收（應為 0）", "百萬元", lambda y: chkf(y) if y == 2025 else None, chkf)
        PL.cell(R["chk"], 1, "檢查：分部合計 − 合併營收（應為 0；FY2025 來源四捨五入差 < 0.01）" if s == "B" else f"檢查（情境 {s}）：分部合計 − 合併營收（應為 0；FY2025 來源四捨五入差 < 0.01）")
        row("chk2", "檢查：精密減速器子列合計 − 分部（應為 0）", "百萬元", None, lambda y: f"={C(y)}{R['ind']}+{C(y)}{R['hum']}-Thesis!{TC[y]}{th['harm']}")
        row("yoy", "營收年增率", "%", lambda y: None if y == 2023 else f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1",
            lambda y: f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1", "0.0%")
        row("cogs", "營業成本", "百萬元", H(5), lambda y: f"={C(y)}{R['rev']}*(1-Thesis!{TC[y]}{th['gm']})")
        row("gp", "毛利", "百萬元", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}")
        row("gm", "毛利率", "%", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", "0.0%")
        row("ts", "稅金及附加", "百萬元", H(13), lambda y: f"={C(y)}{R['rev']}*ts_r")
        row("opex", "營業費用（銷售＋管理＋研發）", "百萬元", H(17), lambda y: f"={C(y)}{R['rev']}*Thesis!{TC[y]}{th['opex']}")
        row("othop", "其他營業損益（其他收益 − 減值等）", "百萬元", H(21), lambda y: f"={C(y)}{R['rev']}*oi_r")
        row("op", "營業利益（核心，不含財務費用與投資收益）", "百萬元", H(22), lambda y: f"={C(y)}{R['gp']}-{C(y)}{R['ts']}-{C(y)}{R['opex']}+{C(y)}{R['othop']}")
        row("opm", "營業利益率", "%", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", "0.0%")
        row("nonop", "其他收入淨額（業外：財務費用、投資收益、營業外）", "百萬元", H(24), lambda y: "=cash_v*inv_y-debt_v*kd" + ("+nonop_one" if y == 2026 else ""))
        row("pbt", "稅前利益", "百萬元", H(25), lambda y: f"={C(y)}{R['op']}+{C(y)}{R['nonop']}")
        row("tax", "所得稅", "百萬元", H(26), lambda y: f"={C(y)}{R['pbt']}*tax_r")
        row("nit", "稅後淨利（含少數股東）", "百萬元", H(27), lambda y: f"={C(y)}{R['pbt']}-{C(y)}{R['tax']}")
        row("nci", "少數股東損益", "百萬元", H(28), lambda y: f"={C(y)}{R['nit']}*nci_r")
        row("ni", "歸屬母公司淨利", "百萬元", H(29), lambda y: f"={C(y)}{R['nit']}-{C(y)}{R['nci']}")
        row("nim", "淨利率", "%", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", "0.0%")
        row("niy", "淨利年增率", "%", lambda y: None if y == 2023 else f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1",
            lambda y: f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1", "0.0%")
        row("sh", "股數（百萬股）", "百萬股", H(32), lambda y: "=sh_v/(1-h_iss)")
        row("eps", "EPS（元）", "元", H(30), lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['sh']}", "0.00")
        row("da", "折舊攤銷", "百萬元", H(34), lambda y: f"={C(y)}{R['rev']}*(da_base+(cx_r*da_ss-da_base)*{y - 2026}/6)")
        row("cx", "資本支出", "百萬元", H(35), lambda y: "=cx_fy26" if y == 2026 else f"={C(y)}{R['rev']}*cx_r")
        row("dnwc", "營運資金增加", "百萬元", None, lambda y: f"=nwc_r*({C(y)}{R['rev']}-{COL[y - 1]}{R['rev']})")
        row("nopat", "NOPAT（＝營業利益 ×（1 − 稅率））", "百萬元", None, lambda y: f"={C(y)}{R['op']}*(1-tax_r)")
        row("fcff", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "百萬元", None, lambda y: f"={C(y)}{R['nopat']}+{C(y)}{R['da']}-{C(y)}{R['cx']}-{C(y)}{R['dnwc']}")
        row("div", "股利（歸母淨利 × 配息率）", "百萬元", None, lambda y: f"=MAX(0,{C(y)}{R['ni']})*payout")
        row("gate", "FCFF 扣股利（收支）", "百萬元", None, lambda y: f"={C(y)}{R['fcff']}-{C(y)}{R['div']}")
        r += 1
        PR[s] = R
    for row_ in PL.iter_rows(min_row=3, max_row=r, min_col=3, max_col=12):
        for c in row_:
            if c.number_format == "General": c.number_format = "#,##0.0"
    PL.column_dimensions["A"].width = 58

    # ================= DCF =================
    DC["A1"] = "DCF：FCFF 折現（期中慣例；評價日 2026-12-31，明確期 FY2027–FY2032）。終值＝NOPAT(FY2032) ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）；tv_alt＝1 時改用 FCFF ×（1＋g）÷（WACC − g）。少數股東權益以帳面值扣除（本專案口徑）。"
    hdr(DC, 3, ["項目"] + [f"FY{y}" for y in range(2027, 2033)])
    DCOL = {y: openpyxl.utils.get_column_letter(2 + y - 2027) for y in range(2027, 2033)}
    DC.cell(4, 1, "折現年數（評價日起，期中）"); DC.cell(5, 1, "折現因子")
    for y in range(2027, 2033):
        c = DCOL[y]; DC[f"{c}4"] = y - 2027 + 0.5; DC[f"{c}5"] = f"=1/(1+wacc)^{c}4"
    DR = {}
    r = 7
    for s in SC:
        R = {}
        DC.cell(r, 1, f"情境 {s}").font = BOLD; r += 1
        R["f"] = r; DC.cell(r, 1, "FCFF")
        for y in range(2027, 2033): DC[f"{DCOL[y]}{r}"] = f"=PL!{COL[y]}{PR[s]['fcff']}"
        r += 1
        R["pv"] = r; DC.cell(r, 1, "現值")
        for y in range(2027, 2033): c = DCOL[y]; DC[f"{c}{r}"] = f"={c}{R['f']}*{c}5"
        r += 1
        R["sum"] = r; DC.cell(r, 1, "明確期現值合計"); DC[f"B{r}"] = f"=SUM(B{R['pv']}:G{R['pv']})"; r += 1
        R["tv"] = r; DC.cell(r, 1, "終值（FY2032 年底）")
        DC[f"B{r}"] = f"=IF(tv_alt=1,PL!L{PR[s]['fcff']}*(1+g_tv)/(wacc-g_tv),PL!L{PR[s]['nopat']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv))"; r += 1
        R["tvpv"] = r; DC.cell(r, 1, "終值現值"); DC[f"B{r}"] = f"=B{R['tv']}/(1+wacc)^6"; r += 1
        R["ev"] = r; DC.cell(r, 1, "企業價值 EV"); DC[f"B{r}"] = f"=B{R['sum']}+B{R['tvpv']}"; r += 1
        R["tvs"] = r; DC.cell(r, 1, "終值占 EV"); DC[f"B{r}"] = f"=IF(B{R['ev']}>0,B{R['tvpv']}/B{R['ev']},\"N/M\")"; DC[f"B{r}"].number_format = "0.0%"; r += 1
        R["tvw"] = r; DC.cell(r, 1, "檢查：終值占 EV 是否超過 80%"); DC[f"B{r}"] = f"=IF(AND(B{R['ev']}>0,B{R['tvs']}<=0.8),\"未超過\",\"超過或 N/M（報告標示）\")"; r += 1
        R["nciv"] = r; DC.cell(r, 1, "−少數股東權益（帳面值，2026-09-30）"); DC[f"B{r}"] = "=nci_bk"; r += 1
        R["stub"] = r; DC.cell(r, 1, "＋Stub 期 FCFF（FY2026 FCFF × stub_frac）"); DC[f"B{r}"] = f"=PL!F{PR[s]['fcff']}*stub_frac"; r += 1
        R["hcash"] = r; DC.cell(r, 1, "＋定增現金（尾端事件；基準為零）"); DC[f"B{r}"] = "=sh_v*h_iss/(1-h_iss)*px*(1-h_disc)"; r += 1
        R["nc"] = r; DC.cell(r, 1, "淨現金與投資滾到評價日（現金＋長期投資 − 有息負債＋Stub FCFF＋定增）")
        DC[f"B{r}"] = f"=cash_v+ltinv_v*inv_k-debt_v+B{R['stub']}+B{R['hcash']}"; r += 1
        R["eq"] = r; DC.cell(r, 1, "股權價值（歸屬母公司）"); DC[f"B{r}"] = f"=B{R['ev']}-B{R['nciv']}+B{R['nc']}"; r += 1
        R["ps"] = r; DC.cell(r, 1, "每股價值（評價日，元）"); DC[f"B{r}"] = f"=MAX(0,B{R['eq']}/(sh_v/(1-h_iss)))"; r += 1
        R["dps"] = r; DC.cell(r, 1, "評價日→目標時點間股利（FY2026 盈餘配息，約 2027-06 支付）"); DC[f"B{r}"] = f"=MAX(0,PL!F{PR[s]['eps']})*payout"; r += 1
        R["v12"] = r; DC.cell(r, 1, "推到目標時點（×（1＋ke）^t − 期間股利）"); DC[f"B{r}"] = f"=MAX(0,B{R['ps']}*(1+ke)^((tp_date-val_date)/365)-B{R['dps']})"; r += 2
        DR[s] = R
    for row_ in DC.iter_rows(min_row=4, max_row=r, min_col=2, max_col=7):
        for c in row_:
            if c.number_format == "General": c.number_format = "#,##0.00"
    DC.column_dimensions["A"].width = 76

    # ================= Comp =================
    CP["A1"] = ("Comp：同業前瞻 P/E。股價＝" + S_CLOSE + "（Verified）；前瞻 P/E 分母取各家在本專案既有個股模型所列的同口徑數字（工作單第四批補充第 4 點），"
                "＝原值 × 2026-11-20 收盤 ÷ 原報價（Derived，EPS 不變）。核心同業進中位數（減速器與傳動、工業自動化、液壓與人形致動器），少於 8 家不做迴歸；"
                "前瞻 P/E 逾 100 倍者（獲利基期過低）與無前瞻值者不進中位數。Comparable 取用年度 FY2028。")
    hdr(CP, 4, ["公司", "代號", "股價（2026-11-20）", "報價日", "前瞻 P/E 分母", "前瞻 P/E", "近 12 月 P/E（原報價日）", "5 年 β", "會計口徑", "進中位數", "說明", "原報價", "原報價日", "原前瞻 P/E", "標記與換算"])
    PEERS = [  # (公司, 代號, 11-20 收盤, 原報價, 原報價日, 原前瞻 P/E, 近 12 月 P/E, β, 口徑, 進中位數, 說明, 分母)
        ("雙環傳動", "002472.SZ", 35.45, 41.21, "2026-10-30", 22.32, 27.11, 0.52, "中國會計準則", "是", "精密減速器（RV）、人形關節；取 physical_ai/keli 模型 Comp 頁轉引之 shuanghuan 同口徑值", "資料商 NTM 共識 EPS"),
        ("匯川技術", "300124.SZ", 52.66, 53.61, "2026-11-24", 22.84, None, 0.52, "中國會計準則", "是", "伺服、工業自動化；取 physical_ai/inovance 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS"),
        ("兆威機電", "003021.SZ", 76.83, 70.25, "2026-09-30", 59.70, 87.15, 0.44, "中國會計準則", "是", "微型傳動、靈巧手；取 physical_ai/zhaowei 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS（三季報前）"),
        ("拓普集團", "601689.SS", 48.11, 54.31, "2026-11-24", 29.56, None, 0.89, "中國會計準則", "是", "人形致動器；取 physical_ai/tuopu 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS"),
        ("Nabtesco", "6268.T", 3105, 3105, "2026-11-20", 13.7700650759219, None, 0.93, "IFRS（未查核）", "是", "RV 減速機龍頭；取 physical_ai/nabtesco 模型 In 頁 pe_self（已換算至 2026-11-20）", "資料商 NTM 共識 EPS（11-13 頁面值換算）"),
        ("哈默納科", "6324.T", 3722, 3722, "2026-11-20", 48.9426018375, None, 0.96, "日本基準（未查核）", "是", "諧波減速機；EPS 取 physical_ai/harmonic_drive 模型", "本專案模型未來 12 個月 EPS（公司 FY2026 指引 76.05 × 1/4 ＋ 模型 FY2027 115.4 × 3/4）"),
        ("恒立液壓", "601100.SS", 88.82, 88.82, "2026-11-20", 30.6051042553191, None, 0.88, "中國會計準則", "是", "液壓件、人形滾柱絲杠；取 physical_ai/hengli 模型 Comp 頁本公司列", "資料商 NTM 共識 EPS（三季報後）"),
        ("綠的諧波", "688017.SS", 230.80, 263.76, "2026-10-09", 225.96, 342.80, 0.79, "中國會計準則", "否", "諧波減速器；前瞻 P/E 逾 100 倍，不進中位數；取 physical_ai/leaderdrive 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS（三季報前）"),
        ("鳴志電器", "603728.SS", 44.52, 51.50, "2026-09-30", 124.10, 302.24, 0.62, "中國會計準則", "否", "步進與空心杯馬達；前瞻 P/E 逾 100 倍，不進中位數；取 physical_ai/moons 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS（三季報前）"),
        ("五洲新春", "603667.SS", 41.60, 41.60, "2026-11-20", None, None, 0.93, "中國會計準則", "否", "軸承、滾柱絲杠；資料商無前瞻 P/E（未取得；physical_ai/wuzhou 模型 Comp 頁）", "—"),
        ("中大力德（本公司，對照）", "002896.SZ", 48.36, 48.36, "2026-11-20", None, 259.22, 0.25, "中國會計準則", "否", "本公司；只作對照；前瞻 P/E＝現價 ÷ 資料商共識 FY2027 EPS（資料商 NTM 前瞻 P/E 無）", "資料商共識 FY2027 EPS（3 家均值）"),
    ]
    OWN = 5 + len(PEERS) - 1
    for i, (nm, tk, px1, px0, d0, pe0, ttm, bt, acc, med, note, den) in enumerate(PEERS):
        rr = 5 + i
        CP.cell(rr, 1, nm); CP.cell(rr, 2, tk)
        CP.cell(rr, 3, px1).font = BLUE; CP.cell(rr, 4, "2026-11-20"); CP.cell(rr, 5, den)
        if rr == OWN: CP.cell(rr, 6, f"=C{rr}/cons_eps")
        elif pe0 is not None:
            if px0 == px1 and d0 == "2026-11-20":   # 原報價日＝錨點日：每週換價會連「原報價」一起改寫，改用固定的隱含 EPS，倍數才會隨股價變動
                CP.cell(4, 16, "原隱含 EPS（11 月 20 日收盤 ÷ 當日前瞻 P/E）").font = BOLD
                CP.cell(rr, 16, "=76.05*0.25+115.4*0.75" if tk == "6324.T" else f"={px0}/{pe0}").number_format = "#,##0.00"; CP.cell(rr, 6, f"=C{rr}/P{rr}")
            else: CP.cell(rr, 6, f"=N{rr}*C{rr}/L{rr}")
        else: CP.cell(rr, 6, "未取得")
        if ttm is not None: CP.cell(rr, 7, ttm).font = BLUE
        CP.cell(rr, 8, bt).font = BLUE; CP.cell(rr, 9, acc); CP.cell(rr, 10, med); CP.cell(rr, 11, note)
        CP.cell(rr, 12, px0).font = BLUE; CP.cell(rr, 13, d0)
        if pe0 is not None: CP.cell(rr, 14, pe0).font = BLUE
        CP.cell(rr, 15, "股價 Verified（" + S_CLOSE + "）；前瞻 P/E Derived：＝原值 × 2026-11-20 收盤 ÷ 原報價（分母 EPS 不變）；原值 " + (S_CONS + "；近 12 月 P/E 與 β 取 " + S_SAP if rr == OWN else S_PEER))
    # 逾 100 倍不進中位數：用公式判斷，換價後自動更新（不靠文字標示）
    CP.cell(4, 17, "進中位數的倍數（逾 100 倍留空）").font = BOLD
    for rr in range(5, 14):
        CP.cell(rr, 17, f'=IF(F{rr}<=100,F{rr},"")').number_format = "0.0"
        CP.cell(rr, 10, f'=IF(F{rr}<=100,"是","否（逾 100 倍）")')
    CP.cell(17, 1, "核心同業前瞻 P/E 中位數"); CP["F17"] = "=MEDIAN(Q5:Q13)"
    CP.cell(18, 1, "本公司現價 ÷ 資料商共識 FY2027 EPS（分母：3 家均值，截至 2026-11-09）"); CP["F18"] = f"=F{OWN}"
    CP.cell(19, 1, "本公司現價 ÷ 模型 FY2027 EPS（分母：情境 B，FY2027）"); CP["F19"] = f"=px/PL!G{PR['B']['eps']}"
    CP.cell(20, 1, "本公司現行倍數 ÷ 同業中位數（本公司以資料商共識 FY2027 EPS）"); CP["F20"] = "=F18/F17"
    for rr in range(5, 21):
        if CP.cell(rr, 6).value is not None: CP.cell(rr, 6).number_format = "0.00"
    CP.column_dimensions["A"].width = 60; CP.column_dimensions["K"].width = 60; CP.column_dimensions["O"].width = 80

    # ================= Val =================
    V["A1"] = ("Val：DCF（FCFF，WACC）50% ＋ 同業 P/E（Comparable；同業前瞻 P/E × 模型 FY2028 EPS）50%，三情境 25／50／25 加權；約 12 個月目標價（元）。"
               "少數股東權益以帳面值扣除；WACC 的負債只計有息借款與租賃負債；相對倍數係數 1.00（本專案統一口徑）。")
    VR = {}
    r = 3
    V.cell(r, 1, "0. 折現率").font = BOLD; r += 1
    for key, lab, f, fmt in (("ke", "股權成本 ke＝rf＋β ×（ERP＋CRP）", "=rf+beta*(erp+crp)", "0.00%"),
                             ("kd_at", "稅後債務成本", "=kd*(1-tax_r)", "0.00%"),
                             ("e_mv", "股權市值（百萬元）", "=px*sh_v", "#,##0"),
                             ("d_bv", "有息負債（百萬元）", "=debt_v", "#,##0.00"),
                             ("wacc", "WACC", "=(e_mv*ke+d_bv*kd_at)/(e_mv+d_bv)+wacc_adj", "0.00%"),
                             ("g_show", "永續成長率 g", "=g_tv", "0.00%"),
                             ("ronic", "RONIC", "=wacc+ronic_sp", "0.00%")):
        V.cell(r, 1, lab); V[f"B{r}"] = f; V[f"B{r}"].number_format = fmt
        if key != "g_show": dn(wb, key, f"Val!$B${r}")
        VR[key] = r; r += 1
    V.cell(r, 1, "檢查：WACC 由 In 頁輸入重算 − Val 的 WACC（應為 0）")
    V[f"B{r}"] = "=((px*sh_v)*(rf+beta*(erp+crp))+debt_v*kd*(1-tax_r))/((px*sh_v)+debt_v)+wacc_adj-wacc"; r += 2
    V.cell(r, 1, "1. 各情境價值（元／股，目標時點）").font = BOLD; r += 1
    hdr(V, r, ["項目", "情境 A", "情境 B", "情境 C", "說明"]); r += 1

    def row3(key, lab, fs, fmt="#,##0.0", note=""):
        nonlocal r
        V.cell(r, 1, lab)
        for j, f in enumerate(fs): V.cell(r, 2 + j, f).number_format = fmt
        V.cell(r, 5, note); VR[key] = r; r += 1
    row3("ev", "企業價值 EV（百萬元）", [f"=DCF!B{DR[s]['ev']}" for s in SC], "#,##0")
    row3("tvs", "終值占 EV", [f"=DCF!B{DR[s]['tvs']}" for s in SC], "0.0%")
    row3("dcf", "DCF 情境價值推到 12 個月後", [f"=DCF!B{DR[s]['v12']}" for s in SC])
    row3("eps27", "FY2027 EPS（模型）", [f"=PL!G{PR[s]['eps']}" for s in SC], "0.00", "分母：模型各情境 FY2027 EPS（歸屬母公司）")
    row3("eps28", "FY2028 EPS（模型；目標時點的未來 12 個月）", [f"=PL!H{PR[s]['eps']}" for s in SC], "0.00", "Comparable 取用年度：目標時點 2027 年 12 月起算的未來 12 個月≈FY2028，與 DCF 同一時點")
    row3("cmpu", "Comparable 未調整（同業 P/E × FY2028 EPS）", [f"=MAX(0,{c}{r - 1}*pe_peer)" for c in "BCD"], "#,##0.0", "同業 P/E＝In 頁 pe_peer（核心同業前瞻 P/E 中位數）")
    row3("cmp", "Comparable（× 相對倍數係數）", [f"={c}{VR['cmpu']}*rel_k" for c in "BCD"], "#,##0.0", "rel_k＝1.00（本專案統一口徑：缺本公司與同業同期歷史倍數）")
    row3("wt", "情境目標價：DCF × w ＋ Comparable ×（1 − w）", [f"=w_dcf*{c}{VR['dcf']}+(1-w_dcf)*{c}{VR['cmp']}" for c in "BCD"])
    row3("w", "情境權重", ["=tp_wA", "=tp_wB", "=tp_wC"], "0%")
    r += 1
    V.cell(r, 1, "2. 目標價與評等").font = BOLD; r += 1

    def row1(key, lab, f, fmt="#,##0.0", note=""):
        nonlocal r
        V.cell(r, 1, lab); V[f"B{r}"] = f; V[f"B{r}"].number_format = fmt; V.cell(r, 5, note); VR[key] = r; r += 1
    row1("dcf_tp", "DCF 目標價（情境加權）", f"=SUMPRODUCT(B{VR['dcf']}:D{VR['dcf']},B{VR['w']}:D{VR['w']})")
    row1("cmp_tp", "Comparable 目標價（情境加權；同業 P/E × 相對倍數係數）", f"=SUMPRODUCT(B{VR['cmp']}:D{VR['cmp']},B{VR['w']}:D{VR['w']})")
    row1("cmpu_tp", "Comparable 未調整（情境加權）", f"=SUMPRODUCT(B{VR['cmpu']}:D{VR['cmpu']},B{VR['w']}:D{VR['w']})")
    row1("tp", "加權目標價（DCF 與 Comparable 加權）", f"=w_dcf*B{VR['dcf_tp']}+(1-w_dcf)*B{VR['cmp_tp']}")
    row1("px_show", "現價（股價基準日）", "=px", "#,##0.00")
    row1("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", "0.0%")
    row1("rating", "估值評等（只看上檔空間）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))', "@",
         "級距：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空（原則第 10 節第 24 條）")
    V.cell(r, 1, "收支關卡：FY2026–FY2030 FCFF 扣股利合計（情境 A／B／C，百萬元）")
    for j, s in enumerate(SC):
        V.cell(r, 2 + j, f"=SUM(PL!F{PR[s]['gate']}:J{PR[s]['gate']})").number_format = "#,##0.0"
    V.cell(r, 5, "口徑：FCFF − 股利；PL 頁 FY2026–FY2030 五格相加；基準情境 B < 0＝入不敷出"); VR["gate"] = r; r += 1
    row1("gate_b", "入不敷出判定用（情境 B 合計）", f"=C{VR['gate']}", "#,##0.0")
    row1("gate_t", "入不敷出判定", f'=IF(B{VR["gate_b"]}<0,"不通過（入不敷出）","通過")', "@")
    row1("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["rating"]}="買進",B{VR["rating"]}="強力買進")),"收支不足",B{VR["rating"]})', "@",
         "原則第 10 節第 63 條：收支不通過且估值評等為買進以上時＝收支不足")
    row1("gate_cover", "收支合計 ÷ 淨負債（情境 B；收支為負時表示缺口相對既有淨負債的倍數）", f"=B{VR['gate_b']}/(debt_v-cash_v-ltinv_v*inv_k)", "0.0%", "缺口須以借款或定增支應")
    row1("dist", "距最近級距邊界（百分點）", f"=MIN(ABS(B{VR['up']}-0.5),ABS(B{VR['up']}-0.25),ABS(B{VR['up']}+0.25),ABS(B{VR['up']}+0.5))", "0.0%")
    row1("up_b", "升一級所需目標價（上一級邊界）", f'=IF(B{VR["up"]}>0.5,"—（已是最高級）",px*(1+IF(B{VR["up"]}<-0.5,-0.5,IF(B{VR["up"]}<-0.25,-0.25,IF(B{VR["up"]}<=0.25,0.25000001,0.50000001)))))')
    row1("dn_b", "降一級門檻目標價（下一級邊界）", f'=IF(B{VR["up"]}<-0.5,"—（已是最低級）",px*(1+IF(B{VR["up"]}>0.5,0.5,IF(B{VR["up"]}>0.25,0.25,IF(B{VR["up"]}>=-0.25,-0.25000001,-0.50000001)))))')
    w9 = None
    if sens:
        w9 = 8 + [i for i, c in enumerate(sens["cases"]) if c["drv"] == WACC9][0]
    row1("w9_tp", "WACC 改為 9% 時的加權目標價（Sens 頁整本重算案例）", f"=Sens!E{w9}" if w9 else '="建置時計算"', "#,##0.0")
    row1("w9_up", "WACC 改為 9% 時的上檔空間", f"=Sens!E{w9}/px-1" if w9 else '="建置時計算"', "0.0%")
    row1("w9_rt", "WACC 改為 9% 時的估值評等", f"=Sens!I{w9}" if w9 else '="建置時計算"', "@")
    r += 1
    V.cell(r, 1, "3. 上檔空間三段歸因與相對倍數（原則第 10 節第 47 條）").font = BOLD; r += 1
    row1("att_d", "DCF 貢獻＝w ×（DCF − 現價）÷ 現價", f"=w_dcf*(B{VR['dcf_tp']}-px)/px", "0.0%")
    row1("att_c", "未調整 Comparable 貢獻＝(1 − w) ×（未調整 − 現價）÷ 現價", f"=(1-w_dcf)*(B{VR['cmpu_tp']}-px)/px", "0.0%")
    row1("att_r", "相對倍數調整貢獻", f"=(1-w_dcf)*(B{VR['cmp_tp']}-B{VR['cmpu_tp']})/px", "0.0%")
    row1("att_chk", "檢查：三段合計 − 上檔空間（應為 0）", f"=B{VR['att_d']}+B{VR['att_c']}+B{VR['att_r']}-B{VR['up']}", "0.0000")
    row1("relnow", "本公司現行前瞻倍數 ÷ 同業中位數（本公司以資料商共識 FY2027 EPS）", "=Comp!F20", "0.00")
    row1("relreq", "支持現價所需的相對倍數係數（DCF 不變）", f"=(px-w_dcf*B{VR['dcf_tp']})/((1-w_dcf)*B{VR['cmpu_tp']})", "0.00",
         "反解：目標價＝現價；DCF 以 RONIC＝WACC（無超額報酬）而高相對倍數隱含持續超額報酬，兩法對競爭優勢的假設相反")
    row1("relflip", "評等升一級所需的相對倍數係數", f'=IF(ISNUMBER(B{VR["up_b"]}),(B{VR["up_b"]}-w_dcf*B{VR["dcf_tp"]})/((1-w_dcf)*B{VR["cmpu_tp"]}),"—")', "0.00")
    row1("tp_fy27", "對照：年度口徑改用 FY2027 EPS 的加權目標價（舊口徑，不進評等）", f"=w_dcf*B{VR['dcf_tp']}+(1-w_dcf)*(B{VR['cmp_tp']}+pe_peer*rel_k*(SUMPRODUCT(B{VR['eps27']}:D{VR['eps27']},B{VR['w']}:D{VR['w']})-SUMPRODUCT(B{VR['eps28']}:D{VR['eps28']},B{VR['w']}:D{VR['w']})))", "#,##0.0")
    row1("pe_impl", "隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2028 EPS", f"=B{VR['tp']}/C{VR['eps28']}", "0.0")
    row1("pe_now", "現價 ÷ 情境 B FY2027 EPS（模型）", f"=px/C{VR['eps27']}", "0.0")
    r += 1
    V.cell(r, 1, "4. 期間").font = BOLD; r += 1
    row1("t_model", "模型折現期間（評價日→目標時點，年）", "=(tp_date-val_date)/365", "0.00")
    row1("t_hold", "持有期間（股價基準日→目標時點，年；上檔空間不是年化報酬）", "=(tp_date-px_date)/365", "0.00")
    row1("tp_date_show", "目標時點", "=tp_date", "yyyy-mm-dd")
    V.column_dimensions["A"].width = 66; V.column_dimensions["E"].width = 70

    # ================= Sens =================
    SE["A1"] = "Sens：一次動一個參數（In 頁敏感度低／高或指定值），整本重建並以 LibreOffice 重算後讀加權目標價（不是閉式近似）；建置腳本產生。"
    SE["A2"] = "build_id"; SE["A3"] = "模型狀態"; SE["A4"] = "In 頁輸入指紋（Sens 計算時）"; SE["A5"] = "In 頁輸入指紋（本檔即時）"
    SE["D5"] = f"=SUMPRODUCT(In!E4:E{LAST_IN},ROW(In!E4:E{LAST_IN}))"
    hdr(SE, 7, ["驅動", "設定", "鍵", "輸入值", "加權目標價", "加權目標價相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    if sens:
        SE["D2"] = sens["build_id"]; SE["D4"] = sens["fp"]
        SE["D3"] = f'=IF(AND(ABS(D5-D4)<1E-6,ABS(Val!B{VR["tp"]}-{sens["base_tp"]})<0.01),"CURRENT","STALE")'
        r = 8
        for c in sens["cases"]:
            SE.cell(r, 1, c["drv"]); SE.cell(r, 2, c["set"]); SE.cell(r, 3, c["key"])
            if c.get("val") is not None: SE.cell(r, 4, c["val"])
            SE.cell(r, 5, c["tp"]).number_format = "#,##0.0"; SE.cell(r, 6, c["tp"] / sens["base_tp"] - 1).number_format = "+0.0%;-0.0%"
            SE.cell(r, 7, c["dcf"]).number_format = "#,##0.0"; SE.cell(r, 8, c["dcf"] / sens["base_dcf"] - 1 if sens["base_dcf"] else None).number_format = "+0.0%;-0.0%"
            SE.cell(r, 9, c["rating"]); r += 1
        r += 1
        SE.cell(r, 1, "讀法：相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1；同一案例 DCF 單法與加權目標價並列（原則第 10 節第 32 條）。情境專屬驅動以「情境 B 改為情境 A／C 值」呈現。")
        SE.cell(r + 1, 1, "說明：折舊、資本支出（FY2027 起）、營運資金隨營收等比例變動（第 44 條）；WACC 改為 9% 案例平移基準 WACC（In 頁 WACC 調整列）。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 44

    # ================= Recon =================
    RC["A1"] = "Recon：模型對實績、資料商共識與券商預測的同口徑對照；反解支持現價所需的主導變數。"
    hdr(RC, 3, ["項目", "模型", "對照", "差距（模型 − 對照）", "說明"])
    rr = 4

    def rrow(lab, a, b, note, fmt="#,##0.0", diff=True):
        nonlocal rr
        RC.cell(rr, 1, lab); RC.cell(rr, 2, a).number_format = fmt
        if b is not None: RC.cell(rr, 3, b).number_format = fmt
        if diff and b is not None: RC.cell(rr, 4, f"=B{rr}-C{rr}").number_format = fmt
        RC.cell(rr, 5, short(note)); rr += 1
    B_ = PR["B"]; tb = THR["B"]
    rrow("FY2026 營收（三情境同）vs 資料商共識 1,221", f"=PL!F{B_['rev']}", 1221, "3 家均值（截至 2026-11-09，多為三季報前）；共識隱含第 4 季年增約 5%，本模型基準 20%（第 3 季 +34.9%）")
    rrow("FY2027 營收（情境 B）vs 資料商共識 1,450", f"=PL!G{B_['rev']}", 1450, "共識 +18.8%")
    rrow("FY2027 營收（情境 B）÷ 2026Q3 年化 vs 去年同一比率", f"=PL!G{B_['rev']}/(4*Q!E4)", f"=PL!F{B_['rev']}/(4*Q!E4/(1+Q!E5))", "去年比率＝FY2026 營收 ÷ 2025Q3 年化", "0.00")
    rrow("FY2028 營收（情境 B）vs 資料商共識 1,687", f"=PL!H{B_['rev']}", 1687, "")
    rrow("FY2026 歸屬母公司淨利 vs 資料商共識 81", f"=PL!F{B_['ni']}", 81, "1–9 月已實現 51.9；共識隱含第 4 季約 29")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 資料商共識 101", f"=PL!G{B_['ni']}", 101, "券商預測為 Interested-party；最高光大 134、最低群益 82")
    rrow("FY2028 歸屬母公司淨利（情境 B）vs 資料商共識 122", f"=PL!H{B_['ni']}", 122, "")
    rrow("FY2027 EPS（情境 B）vs 資料商共識 EPS", f"=PL!G{B_['eps']}", "=cons_eps", "", "0.00")
    rrow("FY2026 毛利率 vs 2026 年第 3 季實績", f"=PL!F{B_['gm']}", "=Q!E6", "FY2026 以 1–9 月（約 24.1%）與第 4 季（約同第 3 季）推估", "0.0%")
    rrow("FY2026 第 4 季隱含營收 vs 2026Q3 實績", f"=PL!F{B_['rev']}-rev_9m", "=Q!E4", "第 4 季若維持第 3 季水準即為對照值")
    rrow("FY2026 隱含第 4 季歸屬母公司淨利 vs 2026Q3 實績", f"=PL!F{B_['ni']}-Q!F9", "=Q!E9", "模型 FY2026 淨利 − 1–9 月 51.9")
    rrow("FY2026 核心營業利益率 vs FY2025 實績", f"=PL!F{B_['opm']}", f"=PL!E{B_['opm']}", "核心口徑：不含財務費用與投資收益", "0.0%")
    rrow("FY2026 機器人行星減速器營收（百萬元）", f"=Thesis!E{tb['hum']}", None, "公司未揭露機器人營收（未找到）；本值為假設", "#,##0.0", False)
    rrow("FY2026 機器人行星減速器占合併營收", f"=Thesis!E{tb['humsh']}", None, "實體 AI 子列占營收比重（FY2026，模型值）", "0.0%", False)
    rrow("FY2030 機器人行星減速器占合併營收（情境 B）", f"=Thesis!I{tb['humsh']}", None, "", "0.0%", False)
    rrow("FY2026 精密減速器占合併營收", f"=Thesis!E{tb['prsh']}", None, "實體 AI 相關分部（精密減速器，含工業機器人用 RV）占營收比重", "0.0%", False)
    rrow("FY2026 隱含金額份額（以線 6 基準校準）vs 情境 B 的 2030 年份額", f"=Thesis!E{tb['ush']}", "=fshare_B", "＝FY2026 機器人營收 ÷ 線 6 機器人行星減速機市場（人民幣）", "0.0%")
    rrow("FY2030 機器人行星減速器營收（情境 B）vs 線 6 基準市場（人民幣）", f"=Thesis!I{tb['hum']}", f"=Thesis!I{tb['lm']}", f"線 6 基準 2030 年行星市場 {LD['m'][(2030, 'B')][0]:,.1f} 百萬美元，{LD['hum_sh'][0]:.0%} 來自人形")
    rrow("線 6 行星減速機 2026 單價（美元／顆）", LD["p6"][1][0], None, f"線 6：{LD['p6'][1][1]}（低 {LD['p6'][0][0]:g}、高 {LD['p6'][2][0]:g}；年降 {LD['pd6'][1][0]:.0%}）；本公司單價未找到", "#,##0", False)
    rr += 1
    RC.cell(rr, 1, "反解（整本重算二分搜尋；建置時計算，數值為快照）").font = BOLD; rr += 1
    hdr(RC, rr, ["反解目標", "解", "基準值", "", "說明"]); rr += 1
    if sens:
        for lab, v, b0, note in sens["solve"]:
            RC.cell(rr, 1, lab); RC.cell(rr, 2, v).number_format = "#,##0.00"; RC.cell(rr, 3, b0).number_format = "#,##0.00"; RC.cell(rr, 5, note); rr += 1
    RC.column_dimensions["A"].width = 70; RC.column_dimensions["E"].width = 90

    # ================= 對帳 =================
    DZ["A1"] = "對帳：本模型使用的「線層級」變數（與 physical_ai/lines/ 各線模型對帳；本模型讀線 v0.1 成品，不靜默改口徑）。減速電機、智能執行單元、工業用精密減速器等既有業務不讀線變數，為本模型自設，見 In 頁 gcore。"
    hdr(DZ, 3, ["變數名", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型是否一致"])
    m26 = LD["m"][(2026, "B")]; m32 = LD["m"][(2032, "B")]
    ZR = [
        ("全球機器人行星減速機市場 FY2026–FY2032（A／B／C＝線高／基準／低）", "6 共用零組件", f"基準 {m26[0]:,.1f} → {m32[0]:,.1f}（× hu_k）", "百萬美元", "五線歸因（工業含協作、人形、AMR 等）；線 6 下游取數頁未列，改讀計算頁", f"{m26[1]} … {m32[1]}；A、C 見線取數頁", "Assumed", "Thesis 機器人行星減速機市場、機器人行星減速器營收", "一致（hu_k＝1）；建置時核對需求量 × 單價＝市場、2030 基準＝歸因列合計；高案 hu_k＝2 與 5 倍只列 Sens"),
        ("行星減速機 2026 單價與年降", "6 共用零組件", f"{LD['p6'][1][0]:g} 美元（{LD['p6'][0][0]:g}–{LD['p6'][2][0]:g}）；年降 {LD['pd6'][1][0]:.0%}", "美元／顆", "線 6 輸入頁（Analogy：線 2b 行星約為諧波 1/5）", f"{LD['p6'][1][1]}；{LD['pd6'][1][1]}", "Analogy", "已含在線 6 市場內，本模型不另乘", "一致"),
        ("RV 減速機市場規模 2026／2030／2032", "6 共用零組件", f"基準 {LD['rv'][(2026, 'B')][0]:,.0f}／{LD['rv'][(2030, 'B')][0]:,.0f}／{LD['rv'][(2032, 'B')][0]:,.0f}", "百萬美元", "五線歸因（只來自傳統工業機器人）", f"{LD['rv'][(2026, 'B')][1]}；{LD['rv'][(2030, 'B')][1]}", "Assumed", "未直接使用（本公司 RV 營收未揭露）", "不一致：工業用精密減速器年增用 gcore（情境 B 8%），高於線 6 RV 市場 2026→2030 年均約 0.7%；理由：本公司 RV 份額低、仍在爬坡（產能利用率 34.5%），且工業用精密減速器含行星與諧波，不全是 RV"),
        ("全球人形出貨 2026／2030", "4 人形", f"{LD['ship'][2026][0]:,.0f}／{LD['ship'][2030][0]:,.0f}", "台", "全球、含小型機", f"{LD['ship'][2026][1]}；{LD['ship'][2030][1]}", "Assumed", "未直接使用（經線 6 行星市場間接進入）", f"一致；線 6 的 2030 年行星市場 {LD['hum_sh'][0]:.0%} 來自人形（{LD['hum_sh'][1]}）"),
        ("中大力德行星減速機份額", "6 共用零組件", "未取得", "%", "線 6 份額頁無行星減速機份額；RV 份額本公司「本專案未建立」", f"{L6N} 份額頁", "Assumed", "fshare_*（Assumed，非讀值）", "線模型無本公司份額；本模型份額為自設，Recon 列出 2026 隱含值"),
        ("既有業務年增（減速電機、智能執行單元、工業用精密減速器、配件）", "（無）", "A／B／C＝14%／8%／2%", "%／年", "本模型自設", "In 頁 gcore_A／B／C（Assumed）", "Assumed", "Thesis 各既有分部", "線模型沒有對應變數"),
    ]
    for i, z in enumerate(ZR):
        for j, v in enumerate(z): DZ.cell(4 + i, 1 + j, v)
    zr = 4 + len(ZR) + 1
    DZ.cell(zr, 1, "多角化揭露（第四批補充第 5 點）：實體 AI 相關分部＝精密減速器（工業機器人用 RV、行星、諧波）；其中命題子列＝機器人行星減速器").font = BOLD; zr += 1
    DZ.cell(zr, 1, "精密減速器占合併營收（FY2025 實績／FY2026 情境 B）"); DZ.cell(zr, 3, f'=TEXT(Hist!E9/Hist!E4,"0.0%")&"／"&TEXT(Thesis!E{tb["prsh"]},"0.0%")'); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "不到一半：照建整家模型（第四批補充第 5 點）"); zr += 1
    DZ.cell(zr, 1, "機器人行星減速器占合併營收（FY2026，情境 B）"); DZ.cell(zr, 3, f'=TEXT(Thesis!E{tb["humsh"]},"0.0%")'); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "金額為假設；公司未揭露機器人營收"); zr += 1
    DZ.cell(zr, 1, "機器人行星減速器占合併營收（FY2030，情境 A／B／C）")
    DZ.cell(zr, 3, f'=TEXT(Thesis!I{THR["A"]["humsh"]},"0.0%")&"／"&TEXT(Thesis!I{tb["humsh"]},"0.0%")&"／"&TEXT(Thesis!I{THR["C"]["humsh"]},"0.0%")'); DZ.cell(zr, 7, "Derived"); zr += 1
    DZ.cell(zr, 1, "機器人行星減速器占加權目標價（＝1 − 機器人營收設為零時的加權目標價 ÷ 基準；建置快照）")
    DZ.cell(zr, 3, f"{sens['rob_val']:.1%}" if sens else "（建置時計算）"); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "見 Sens「機器人行星減速器營收為零」案例"); zr += 1
    DZ.cell(zr, 1, "評等主要由哪個分部決定"); DZ.cell(zr, 3, "既有業務（減速電機、智能執行單元、工業用精密減速器）的獲利、資本支出與同業倍數"); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "機器人子列在合理區間內不改變評等，見 Sens 與 Recon 反解")
    DZ.column_dimensions["A"].width = 56; DZ.column_dimensions["C"].width = 40; DZ.column_dimensions["F"].width = 80; DZ.column_dimensions["I"].width = 70

    # ================= Risk =================
    RK["A1"] = "Risk：風險登錄（原則第 10 節第 10、19 條）。"
    hdr(RK, 3, ["風險", "是否建模", "理由", "觀察指標"])
    RISKS = [
        ("人形關節行星減速器份額落後（雙環、兆威、整機廠自製）", "是（fshare_A／B／C、rob_rev26）", "公司未揭露機器人營收；關節模組仍在送樣", "年報分產品；客戶具名；定增專案進度"),
        ("人形量產延後或不及線模型基準", "是（情境 C＝線 6 低、hu_k）", f"線 6 的 2030 年行星市場 {LD['hum_sh'][0]:.0%} 來自人形", "機構季度人形出貨"),
        ("RV 募投產能爬坡慢、毛利率受折舊壓抑", "是（gmend_A／B／C）", "RV 募投產能利用率 34.5%、累計虧損", "季毛利率；年報募投項目效益"),
        ("既有自動化與物流設備需求走弱", "是（gcore_C、qtr4_g）", "2024 年營收年減 10%", "季營收；年報分產品"),
        ("資本支出高、經營現金流轉負，借款上升", "是（cx_fy26、cx_r、nwc_r；收支關卡）", "2026 年 1–9 月經營現金流 −65 百萬元、短期借款較年初增 95%", "季報現金流與借款"),
        ("定增稀釋與募資專案資本支出", "部分（h_iss 尾端 Sens，基準為零）", "預案 5.3 億元，尚待審核註冊", "交易所審核與註冊公告"),
        ("題材股價波動（漲停、跌停）", "否", "股價對人形消息高度敏感；β 低不代表波動低", "成交量與換手率"),
        ("客戶集中度", "否", "前五名客戶合計 19.4%，分散", "年報前五名客戶"),
        ("實際控制人兼任董事長、總經理，股權集中於兩家控股公司", "否", "治理集中；無法量化", "公司公告"),
    ]
    for i, k in enumerate(RISKS):
        for j, v in enumerate(k): RK.cell(4 + i, 1 + j, v)
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["D"].width = 60

    # ================= Sources =================
    SO["A1"] = "Sources：本模型引用的原始來源與資料商（含網址；HTML 展示層不放網址）。"
    for i, s_ in enumerate([S_PX, S_AR, S_SINA, S_Q3, S_CONS, S_DZ, S_SAP, S_PEER, S_RF, S_CRP,
                            f"線 4：{L4N}", f"線 6：{L6N}",
                            "physical_ai/map/profiles/002896.md（背景，數字已另行查證）"], 3):
        SO.cell(i, 1, s_)
    SO.column_dimensions["A"].width = 160

    # ================= README（xlsx 內）=================
    S = T
    v = lambda k: f"Val!B{VR[k]}"
    lines = [
        ('="中大力德（002896.SZ）個股模型 ' + VER + '｜build_id "&Sens!D2&"｜資料截止日 2026-11-30｜成品日 2026-12-24｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")'),
        "命題：中大力德的獲利來自減速電機、智能執行單元與工業用精密減速器（自動化、物流與工業機器人）；股價另含人形機器人行星減速器與關節模組的選擇權。營收＝既有分部（年增自設）＋機器人行星減速器（共用零組件線模型的機器人行星減速機市場 × 本公司金額份額）。",
        (f'="結論（條件式）：在 FY2026 以 1–9 月實績為錨、既有業務 FY2027 年增 "&{S("gcore27_B","0%")}&"、其後 "&{S("gcore_B","0%")}&"、線 6 基準機器人行星減速機市場（× "&{S("hu_k","0.0")}&"）、FY2026 機器人行星減速器營收 "&{S("rob_rev26","#,##0")}&" 百萬元、情境 B 的 2030 年金額份額 "&{S("fshare_B","0.0%")}&"、同業 P/E 未加溢價（相對倍數係數 "&{S("rel_k","0.00")}&"）的假設下，加權目標價約 "&{S(v("tp"),"#,##0.0")}&" 元，相對現價 "&{S("px","#,##0.00")}&" 元 "&{S(v("up"),"+0.0%;-0.0%")}&"，估值評等 "&{v("rating")}&"，投資建議 "&{v("rec")}&"。"'),
        (f'="DCF 目標價 "&{S(v("dcf_tp"),"#,##0.0")}&"、Comparable 目標價 "&{S(v("cmp_tp"),"#,##0.0")}&"（各半；同業前瞻 P/E 中位數 "&{S("pe_peer","0.0")}&" 倍 × FY2028 EPS）；WACC "&{S("wacc","0.00%")}&"、ke "&{S("ke","0.00%")}&"、g "&{S("g_tv","0.00%")}&"；情境 B 終值占 EV "&{S(f"Val!C{VR['tvs']}","0%")}&"；WACC 改為 9% 時加權目標價 "&{S(v("w9_tp"),"#,##0.0")}&" 元、評等 "&{v("w9_rt")}&"。"'),
        (f'="上檔空間歸因：DCF 貢獻 "&{S(v("att_d"),"+0.0%;-0.0%")}&"、未調整 Comparable 貢獻 "&{S(v("att_c"),"+0.0%;-0.0%")}&"、相對倍數調整貢獻 "&{S(v("att_r"),"+0.0%;-0.0%")}&"。本公司現價對資料商共識 FY2027 EPS 的倍數是同業中位數的 "&{S(v("relnow"),"0.00")}&" 倍；支持現價需要相對倍數係數 "&{S(v("relreq"),"0.00")}&"。"'),
        (f'="收支關卡：情境 B FY2026–FY2030 FCFF 扣股利合計 "&{S(v("gate_b"),"#,##0.0")}&" 百萬元，"&{v("gate_t")}&"；距最近級距邊界 "&{S(v("dist"),"0.0%")}&"。"'),
        "主要失效條件（可觀察）：一、年報開始單獨揭露機器人或人形關節營收且達億元以上、客戶具名；二、定增完成且關節模組量產；三、扣非淨利連續兩季年增逾五成且毛利率回到 26% 以上；四、同業前瞻本益比重新定價（見敏感度的同業前瞻本益比案例）。",
        "方法：DCF（FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，WACC 折現，明確期到 FY2032，RONIC＝WACC；少數股東權益以帳面值扣除、有息負債以淨額扣除）50%＋同業前瞻 P/E × 模型 FY2028 EPS 50%；三情境 25／50／25。",
        "限制：機器人行星減速器與關節模組的營收、單價與份額公司皆未揭露，以 Assumed 區間處理；三季報原文未直接讀取（費用、稅以上半年比例推算）；同業 P/E 由原報價日按 2026-11-20 收盤等比例換算（EPS 未更新）；實體 AI 相關分部占營收不到三成，評等由既有業務決定；不讀 Siliconomics／Tokenomics／Wattonomics。詳見 repo README.md。",
    ]
    for i, t in enumerate(lines):
        RD.cell(1 + i, 1, t).alignment = WRAP
    RD.column_dimensions["A"].width = 160
    return wb, dict(VR=VR, KR=KR, PR=PR, LAST_IN=LAST_IN, THR=THR, DR=DR)


# ---------------- 建置、重算、讀值 ----------------
def recalc(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    for attempt in range(2):
        try:
            subprocess.run(LO + ["--outdir", outdir] + paths, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
            return
        except subprocess.TimeoutExpired:
            subprocess.run(["pkill", "-f", "lo_zhongda"], check=False)
            if attempt == 1: raise


def read_val(path, meta):
    wb = openpyxl.load_workbook(path, data_only=True)
    V = wb["Val"]; VR = meta["VR"]
    g = lambda k, c="B": V[f"{c}{VR[k]}"].value
    return dict(tp=g("tp"), dcf=g("dcf_tp"), cmp=g("cmp_tp"), rating=g("rating"), up=g("up"), wacc=g("wacc"))


def run_cases(cases, meta, sub):
    d = os.path.join(TMP, sub); shutil.rmtree(d, ignore_errors=True); raw = os.path.join(d, "raw"); rc = os.path.join(d, "rc"); os.makedirs(raw)
    paths = []
    for i, ov in enumerate(cases):
        wb, _ = make(ov); p = os.path.join(raw, f"c{i:03d}.xlsx"); wb.save(p); paths.append(p)
    for i in range(0, len(paths), 12):
        recalc(paths[i:i + 12], rc)
    return [read_val(os.path.join(rc, f"c{i:03d}.xlsx"), meta) for i in range(len(cases))]


def in_values(path, last):
    wb = openpyxl.load_workbook(path, data_only=True); ws = wb["In"]
    out = {}
    for r in range(4, last + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and ws.cell(r, 5).value is not None:
            out[k] = (ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 6).value, ws.cell(r, 2).value)
    return out


def scan_names(path):
    """具名儲存格掃描（第四批補充第 3 點）：不得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def main():
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    shutil.rmtree(TMP, ignore_errors=True); os.makedirs(TMP)
    wb, meta = make(); base_raw = os.path.join(TMP, "base.xlsx"); wb.save(base_raw)
    recalc([base_raw], os.path.join(TMP, "base_rc"))
    base_rc = os.path.join(TMP, "base_rc", "base.xlsx")
    base = read_val(base_rc, meta)
    iv = in_values(base_rc, meta["LAST_IN"])
    fp = openpyxl.load_workbook(base_rc, data_only=True)["Sens"]["D5"].value
    print("基準：", base)
    if "--quick" in sys.argv:
        return

    specs = []
    for k, (lo, e, hi, lab) in iv.items():
        for side, val in (("敏感度低", lo), ("敏感度高", hi)):
            if isinstance(val, (int, float)) and isinstance(e, (int, float)) and abs(val - e) > 1e-12:
                specs.append(dict(drv=f"{lab}（{side}）", set=f"{k}＝{val:.4g}（基準 {e:.4g}）", key=k, val=val, ov={k: val}))
    ivE = {k: v[1] for k, v in iv.items()}
    extra = [
        ("情境 B 的 2030 年金額份額改為情境 A 值", "fshare_B", ivE["fshare_A"]),
        ("情境 B 的 2030 年金額份額改為情境 C 值", "fshare_B", ivE["fshare_C"]),
        ("情境 B 的 FY2027 既有業務年增改為情境 A 值", "gcore27_B", ivE["gcore27_A"]),
        ("情境 B 的 FY2027 既有業務年增改為情境 C 值", "gcore27_B", ivE["gcore27_C"]),
        ("情境 B 既有業務年增（FY2028 起）改為情境 A 值", "gcore_B", ivE["gcore_A"]),
        ("情境 B 既有業務年增（FY2028 起）改為情境 C 值", "gcore_B", ivE["gcore_C"]),
        ("情境 B 的 FY2030 毛利率改為情境 A 值", "gmend_B", ivE["gmend_A"]),
        ("情境 B 的 FY2030 毛利率改為情境 C 值", "gmend_B", ivE["gmend_C"]),
        ("機器人行星減速機市場為線 6 的 5 倍（全部情境）", "hu_k", 5.0),
        (WACC9, "wacc_adj", 0.09 - base["wacc"]),
    ]
    for drv, k, val in extra:
        specs.append(dict(drv=drv, set=f"{k}＝{val:.4g}", key=k, val=val, ov={k: val}))
    specs.append(dict(drv="機器人行星減速器營收為零（三情境；實體 AI 子列占估值比重用）", set="rob_rev26＝0、fshare_A＝fshare_B＝fshare_C＝0", key="rob_rev26 fshare_A fshare_B fshare_C", val=None,
                      ov={"rob_rev26": 0, "fshare_A": 0, "fshare_B": 0, "fshare_C": 0}))
    specs.append(dict(drv="情境權重全給 A", set="tp_wA＝1、tp_wB＝0、tp_wC＝0", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 1, "tp_wB": 0, "tp_wC": 0}))
    specs.append(dict(drv="情境權重全給 C", set="tp_wA＝0、tp_wB＝0、tp_wC＝1", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 0, "tp_wB": 0, "tp_wC": 1}))
    res = run_cases([s["ov"] for s in specs], meta, "sens")
    cases = []
    for s, r in zip(specs, res):
        cases.append(dict(drv=s["drv"], set=s["set"], key=s["key"], val=s["val"], tp=r["tp"], dcf=r["dcf"], rating=r["rating"]))
        print(f"  {s['drv'][:44]:44s} {r['tp']:9.1f} {r['tp'] / base['tp'] - 1:+.1%} {r['rating']}")
    rob0 = [c for c in cases if c["drv"].startswith("機器人行星減速器營收為零")][0]
    rob_val = 1 - rob0["tp"] / base["tp"]

    # 反解（整本重算，對數二分）
    px = ivE["px"]

    def solve(key, target_tp, lo, hi, n=10, over=None):
        over = over or {}
        a, b = math.log(lo), math.log(hi)
        if run_cases([{**over, key: hi}], meta, "solve")[0]["tp"] < target_tp: return None
        if run_cases([{**over, key: lo}], meta, "solve")[0]["tp"] >= target_tp: return lo
        for _ in range(n):
            m = (a + b) / 2
            if run_cases([{**over, key: math.exp(m)}], meta, "solve")[0]["tp"] < target_tp: a = m
            else: b = m
        return math.exp((a + b) / 2)
    up = base["up"]
    flip = -0.5 if up < -0.5 else -0.25 if up < -0.25 else 0.25 if up <= 0.25 else 0.5
    flip_tp = px * (1 + flip + 1e-6)
    m30 = LD["m"][(2030, "B")][0]
    s1 = solve("hu_k", px, 1.0, 500.0)
    s2 = solve("hu_k", flip_tp, 1.0, 500.0)
    s3 = solve("fshare_B", px, max(ivE["fshare_B"], 0.01), 1.0)
    s4 = solve("gcore_B", px, max(ivE["gcore_B"], 0.01), 0.60)
    s5 = solve("pe_peer", px, max(ivE["pe_peer"], 1.0), 2000.0)
    nf = lambda x: x if x else -1
    solve_rows = [
        ("支持現價（目標價＝現價）所需的機器人行星減速機市場倍數（相對線 6，全部情境）", nf(s1), 1.0, "其他輸入不變；−1＝500 倍內無解" if not s1 else f"其他輸入不變；情境 B 的 2030 年全球機器人行星減速機市場相當於 {m30 * s1:,.0f} 百萬美元"),
        (f"評等升一級（上檔 {flip:+.0%}）所需的機器人行星減速機市場倍數", nf(s2), 1.0, "其他輸入不變；−1＝500 倍內無解" if not s2 else f"情境 B 的 2030 年全球機器人行星減速機市場相當於 {m30 * s2:,.0f} 百萬美元"),
        ("支持現價所需的情境 B 2030 年金額份額", nf(s3), ivE["fshare_B"], "其他輸入不變；−1＝份額 100% 仍無解"),
        ("支持現價所需的情境 B 既有業務年增", nf(s4), ivE["gcore_B"], "其他輸入不變；FY2028–FY2032 每年；−1＝年增 60% 仍無解"),
        ("支持現價所需的同業前瞻 P/E 中位數", nf(s5), ivE["pe_peer"], "其他輸入不變；只影響 Comparable 腿；−1＝2,000 倍內無解"),
    ]
    print("反解：", solve_rows)

    h = hashlib.sha1(json.dumps([list(map(str, x)) for x in IN], ensure_ascii=False).encode() + open(__file__, "rb").read()).hexdigest()[:8]
    build_id = f"{VER}+{h}"
    sens = dict(build_id=build_id, fp=fp, base_tp=base["tp"], base_dcf=base["dcf"], cases=cases, solve=solve_rows, rob_val=rob_val)
    wb, meta2 = make(sens=sens)
    raw = os.path.join(TMP, "final", NAME); os.makedirs(os.path.dirname(raw), exist_ok=True); wb.save(raw)
    recalc([raw], os.path.join(TMP, "final_rc"))
    for f in glob.glob(os.path.join(HERE, "dist", "*.xlsx")):
        if f != OUT: print("注意：dist 另有檔案", f)
    shutil.copy(os.path.join(TMP, "final_rc", NAME), OUT)
    fin = read_val(OUT, meta2)
    print("成品：", OUT, fin, "build_id", build_id)
    json.dump(dict(build_id=build_id, base=fin, cases=cases, solve=solve_rows, rob_val=rob_val), open(os.path.join(HERE, "sens.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    # segments.json
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    Hs = wbv["Hist"]
    segs = [("精密減速器", "精密減速器 營收", Hs["E9"].value), ("減速電機", "減速電機 營收", Hs["E8"].value),
            ("智能執行單元", "智能執行單元 營收", Hs["E10"].value), ("配件", "配件 營收", Hs["E11"].value), ("其他業務", "其他業務 營收", Hs["E12"].value)]
    json.dump(dict(company="zhongda", ticker="002896.SZ", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=round(v, 2), unit="百萬元", source=S_AR) for n, l, v in segs],
                   sublines=[dict(parent="精密減速器", labels=["精密減速器：工業用（子列）", "精密減速器：機器人行星減速器（子列）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0；FY2025 來源四捨五入差 < 0.01）", "檢查：精密減速器子列合計 − 分部（應為 0）"],
                   note="官方分部＝2025 年報「營業收入構成．分產品」：減速電機、精密減速器、智能執行單元、配件，另加其他業務收入。機器人行星減速器為精密減速器內的命題子列（Assumed），合計＝精密減速器分部。"),
              open(os.path.join(HERE, "segments.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個，不合規 {len(bad)} 個 {bad}")
    write_readme(OUT, meta2, sens, len(names), bad)

    ERR = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
    errs = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value in ERR or c.value.startswith("Err:"))]
    print("錯誤值：", len(errs), errs[:10])
    rc = 0
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        p = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT)
        print("  →", cmd[0], "結束碼", p.returncode)
        rc |= p.returncode
    if errs or bad: rc |= 1
    sys.exit(rc)


def write_readme(path, meta, sens, n_names, bad):
    """repo README.md 由成品重算值產生（原則第 10 節第 51 條：不手寫數字）。"""
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; VR = meta["VR"]
    g = lambda k, c="B": V[f"{c}{VR[k]}"].value
    ws = wb["In"]; I = {}
    for r in range(4, meta["LAST_IN"] + 1):
        if ws.cell(r, 1).value: I[ws.cell(r, 1).value] = ws.cell(r, 5).value
    PL = wb["PL"]; PR = meta["PR"]["B"]
    ser = lambda k, f: " → ".join(f.format(PL[f"{c}{PR[k]}"].value) for c in "FGHIJKL")
    top = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base_tp"] - 1))[:10]
    TH = wb["Thesis"]; THR = meta["THR"]; THB = THR["B"]
    fn = lambda x, f="{:,.1f}": f.format(x) if isinstance(x, (int, float)) else str(x)
    sol = sens["solve"]
    up_b = g("up_b")
    Hs = wb["Hist"]
    ratings = sorted(set(c["rating"] for c in sens["cases"]))
    single = [c for c in sens["cases"] if c["drv"].endswith("（敏感度低）") or c["drv"].endswith("（敏感度高）")]
    flips = [c for c in single if c["rating"] != g("rating")]
    bnds = [(0.5, "強力買進", "買進"), (0.25, "買進", "中立"), (-0.25, "中立", "放空"), (-0.5, "放空", "強力放空")]
    nb = min(bnds, key=lambda x: abs(g("up") - x[0]))
    ups = sorted(c["tp"] / sens["base_tp"] * (1 + g("up")) - 1 for c in single)
    q = lambda p_: ups[min(len(ups) - 1, max(0, round(p_ * (len(ups) - 1))))]
    far = [c for c in single if c["rating"] not in (nb[1], nb[2])]
    far_txt = "、".join(f"{c['drv']}（{c['rating']}）" for c in far) if far else "無"
    sh30 = "／".join(f"{TH[f'I{THR[s]['humsh']}'].value:.1%}" for s in "ABC")
    w9 = [c for c in sens["cases"] if c["drv"] == WACC9][0]
    gate = [g("gate", c) for c in "BCD"]
    pe = wb["In"].cell(meta["KR"]["pe_peer"], 4).value, wb["In"].cell(meta["KR"]["pe_peer"], 6).value
    robust = "穩健" if not flips else "不穩健"
    t = f"""# physical_ai/zhongda/ — 中大力德（002896.SZ）個股模型 {VER}

<!-- 本檔由 build_zhongda.py 依成品重算值產生；數字不手寫（原則第 10 節第 51 條）。 -->

**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：機器人行星減速器與人形關節模組的營收、單價與份額公司皆未揭露，人形需求尚未發生，相關輸入一律給區間並標 Assumed／Analogy／未取得；結論只在證據邊界內成立。

**多角化揭露（先看這裡）：** 實體 AI 相關分部＝精密減速器（工業機器人用 RV、行星、諧波），FY2025 占合併營收 {Hs['E9'].value / Hs['E4'].value:.1%}，不到一半，故照建整家模型。其中命題子列「機器人行星減速器」占合併營收 FY2026 約 {TH[f'E{THB["humsh"]}'].value:.1%}（模型值，金額為假設），FY2030 情境 A／B／C 為 {sh30}；占加權目標價約 {sens['rob_val']:.1%}（把機器人營收設為零時目標價的降幅）。**評等由既有業務（減速電機、智能執行單元、工業用精密減速器）的獲利、資本支出與同業倍數決定**，不是由人形題材決定。

**未完成項目：** (1) 2026 年三季報原文未直接讀取，前三季營收與淨利取自券商點評，費用、所得稅明細未取得（以上半年比例推算）；(2) 機器人行星減速器與關節模組的營收、單價、客戶未找到；(3) 2023 年分產品營收、2026 年分產品營收未取得；(4) 2026 年 1–9 月資本支出未取得；(5) 賣方目標價未找到（資料商頁未列）；(6) 2025 年報只讀取前半部（附註未讀）；(7) 獨立核對尚待主流程安排。

- 成品：`dist/{NAME}`（build_id `{sens['build_id']}`；LibreOffice 重算，0 錯誤值）；HTML 展示層 `dist/{NAME[:-5]}.html`（`gen_html_json.py` 產生 `html.json`，再以 `tools/company_html/build_company_html.py` 產生）
- 建置：`python3 physical_ai/zhongda/build_zhongda.py`（需要 soffice；整本重算敏感度與反解；結尾自動跑 in_layout、sens_coverage --require-keycol、model_governance、rating_gate --strict、zero_rows、cached_values、segment_check）；HTML：`python3 physical_ai/zhongda/gen_html_json.py && python3 tools/company_html/build_company_html.py physical_ai/zhongda`，再跑 `tools/company_html/check_company_html.py physical_ai/zhongda` 與 `tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`
- 日期：資料截止日 2026-11-30｜成品日 2026-12-24｜股價基準日 {str(I['px_date'])[:10]}（收盤 {I['px']:,.2f} 元，A 股）｜評價日 2026-12-31｜目標時點 {str(I['tp_date'])[:10]}
- 會計年度＝日曆年；單位百萬元人民幣；中國會計準則（法定財報口徑，GAAP）。深圳證券交易所主板。
- 具名儲存格掃描（`^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 {len(bad)} 個{('（' + '、'.join(bad) + '）') if bad else ''}。跨頁範圍公式一律寫成 `SUM(PL!F86:J86)` 形式（第四批補充第 7 點）。

## 結論（條件式）

在「FY2026 以 1–9 月實績為錨（第 4 季年增 {I['qtr4_g']:.0%}）、既有業務 FY2027 年增 {I['gcore27_B']:.0%}、其後每年 {I['gcore_B']:.0%}、線 6 基準機器人行星減速機市場、FY2026 機器人行星減速器營收 {I['rob_rev26']:,.0f} 百萬元、情境 B 的 2030 年金額份額 {I['fshare_B']:.0%}、FY2030 毛利率 {I['gmend_B']:.0%}、資本支出占營收 {I['cx_r']:.0%}、同業 P/E 不加溢價（相對倍數係數 {I['rel_k']:.2f}）」的假設下：

| 項目 | 值 |
|---|---|
| 加權目標價（DCF 50%＋Comparable 50%，情境 25／50／25） | **{g('tp'):,.1f} 元** |
| DCF 目標價／Comparable 目標價 | {g('dcf_tp'):,.1f}／{g('cmp_tp'):,.1f} |
| 相對現價 {I['px']:,.2f} | **{g('up'):+.1%}** |
| 估值評等／投資建議 | **{g('rating')}／{g('rec')}** |
| 收支關卡（情境 B FY2026–FY2030 FCFF 扣股利合計） | {g('gate_b'):,.1f} 百萬元（{g('gate_t')}）；A／B／C＝{gate[0]:,.1f}／{gate[1]:,.1f}／{gate[2]:,.1f} |
| 情境價值（DCF A／B／C） | {g('dcf','B'):,.1f}／{g('dcf','C'):,.1f}／{g('dcf','D'):,.1f} |
| 情境價值（Comparable A／B／C） | {g('cmp','B'):,.1f}／{g('cmp','C'):,.1f}／{g('cmp','D'):,.1f} |
| 情境目標價（A／B／C） | {g('wt','B'):,.1f}／{g('wt','C'):,.1f}／{g('wt','D'):,.1f} |
| WACC／ke／g／β | {g('wacc'):.2%}／{g('ke'):.2%}／{I['g_tv']:.2%}／{I['beta']:.2f} |
| **WACC 改為 9% 時的目標價與評等**（Sens 整本重算案例） | **{w9['tp']:,.1f} 元（{w9['tp'] / I['px'] - 1:+.1%}），{w9['rating']}** |
| 終值占 EV（情境 B） | {g('tvs','C'):.0%} |
| 同業前瞻 P/E 中位數（逾 100 倍者不進；Comparable 取用年度 FY2028） | {I['pe_peer']:.1f} 倍 |
| 資料商共識 2027 年 EPS（只作對照） | {I['cons_eps']:.2f} 元（3 家；賣方目標價未找到） |

上檔空間歸因：DCF 貢獻 {g('att_d'):+.1%}、未調整 Comparable 貢獻 {g('att_c'):+.1%}、相對倍數調整 {g('att_r'):+.1%}。本公司現價對資料商共識 FY2027 EPS 的倍數是核心同業中位數的 {g('relnow'):.2f} 倍；現價是模型情境 B FY2027 EPS 的 {g('pe_now'):.1f} 倍；要讓目標價＝現價，Comparable 的相對倍數係數須達 {g('relreq'):.2f}（升一級需 {fn(g('relflip'), '{:.2f}')}）。DCF 以 RONIC＝WACC（新投資無超額報酬），而高相對倍數隱含持續超額報酬，兩法對競爭優勢的隱含假設相反。

**讀法：** 既有業務 2026 年 1–9 月營收 +21.9%，但歸母淨利 −9.3%、經營現金流轉負，資本支出（泰國廠、RV 募投）與營運資金壓低自由現金流：情境 B 的 FY2026 FCFF 扣股利為 {PL[f'F{PR["gate"]}'].value:,.1f} 百萬元，FY2026–FY2030 合計 {g('gate_b'):,.1f} 百萬元（{g('gate_t')}，但緩衝薄；情境 A 因成長吃掉現金而為 {gate[0]:,.1f}）。情境 B 機器人行星減速器營收 {ser('hum', '{:,.0f}') if False else ' → '.join(f"{TH[f'{c}{THB['hum']}'].value:,.0f}" for c in 'EFGHIJK')}（FY2026→FY2032，百萬元），占合併營收由 {TH[f'E{THB["humsh"]}'].value:.1%} 升到 {TH[f'K{THB["humsh"]}'].value:.1%}。整本重算反解：其他輸入不變時，{('**機器人行星減速機市場放大到線 6 的 500 倍仍不足以支持現價**' if sol[0][1] == -1 else f'**支持現價需要機器人行星減速機市場達線 6 的 {sol[0][1]:,.1f} 倍**（{sol[0][3]}）')}；只放大份額時，{('情境 B 2030 年份額達 100% 仍不足以支持現價' if sol[2][1] == -1 else f'需要情境 B 2030 年金額份額 {sol[2][1]:.0%}')}；只靠既有業務時，{('年增 60% 仍無解' if sol[3][1] == -1 else f'需要情境 B 既有業務每年成長 {sol[3][1]:.1%}')}；只靠同業倍數時，{('2,000 倍內無解' if sol[4][1] == -1 else f'需要同業前瞻 P/E 中位數 {sol[4][1]:,.0f} 倍')}。結論主要建立在 Derived（同業倍數、費用與稅率的歷史比例）與 Assumed（既有業務年增、毛利率終點、資本支出、機器人份額）輸入上；歷史財務為 Verified。

**評等穩健性（高不確定性原則第三節第 3 項）：** 上檔空間 {g('up'):+.1%} 距「{nb[1]}／{nb[2]}」邊界（{nb[0]:+.0%}）{g('dist'):.1%}；單一輸入取區間兩端的 {len(single)} 個案例中有 {len(flips)} 個改變評等（出現的評等：{'、'.join(sorted(set(c['rating'] for c in single)))}），判定為{robust}。單一輸入案例的上檔空間四分位距約 {q(0.25):+.0%}～{q(0.75):+.0%}；落在「{nb[1]}」「{nb[2]}」兩級以外的單一輸入案例：{far_txt}。

## 命題

1. **營收結構：** 官方分產品為減速電機（2025 年 {Hs['E8'].value:,.0f} 百萬元，占 {Hs['E8'].value / Hs['E4'].value:.0%}）、精密減速器（{Hs['E9'].value:,.0f}，{Hs['E9'].value / Hs['E4'].value:.0%}）、智能執行單元（{Hs['E10'].value:,.0f}，{Hs['E10'].value / Hs['E4'].value:.0%}）、配件（{Hs['E11'].value:,.0f}）與其他業務（{Hs['E12'].value:,.0f}）；機器人用行星減速器屬精密減速器分部，公司未揭露金額。
2. **量與份額：** 機器人行星減速器營收＝線 6 全球機器人行星減速機市場（五線歸因，換成人民幣）× 本公司金額份額；2026 年隱含份額 {TH[f'E{THB["ush"]}'].value:.1%}（以線 6 基準校準），情境 A／B／C 到 2030 年 {I['fshare_A']:.0%}／{I['fshare_B']:.0%}／{I['fshare_C']:.0%}。
3. **既有業務與獲利：** 既有業務 FY2027 年增 A／B／C＝{I['gcore27_A']:.0%}／{I['gcore27_B']:.0%}／{I['gcore27_C']:.0%}，FY2028 起＝{I['gcore_A']:.0%}／{I['gcore_B']:.0%}／{I['gcore_C']:.0%}；FY2030 毛利率 {I['gmend_A']:.0%}／{I['gmend_B']:.0%}／{I['gmend_C']:.0%}；資本支出 FY2026 {I['cx_fy26']:,.0f} 百萬元、FY2027 起占營收 {I['cx_r']:.0%}。

情境 B：營收 {ser('rev', '{:,.0f}')}；毛利率 {ser('gm', '{:.1%}')}；EPS {ser('eps', '{:.2f}')} 元（FY2026→FY2032）。

## 主要假設與可證偽指標（原則第 10 節第 20 條）

| 承重假設 | 基準（A／B／C 或區間） | 標記 | 可觀察指標 |
|---|---|---|---|
| 同業前瞻 P/E | 中位數 {I['pe_peer']:.1f} 倍（最低 {pe[0]:.1f}、最高 {pe[1]:.1f}） | Derived | 同一估值日重抓 |
| 既有業務 FY2027 年增 | {I['gcore27_A']:.0%}／{I['gcore27_B']:.0%}／{I['gcore27_C']:.0%} | Assumed | 季營收（2026 年第 3 季 +34.9%） |
| 既有業務年增（FY2028 起） | {I['gcore_A']:.0%}／{I['gcore_B']:.0%}／{I['gcore_C']:.0%} | Assumed | 季營收（2026 年 1–9 月 +21.9%） |
| FY2030 毛利率 | {I['gmend_A']:.0%}／{I['gmend_B']:.0%}／{I['gmend_C']:.0%} | Assumed | 季毛利率（2026 年第 3 季 25.5%） |
| 資本支出占營收（FY2027 起） | {I['cx_r']:.0%}（7–14%） | Assumed | 年報購建長期資產現金（2025 年 14.4%） |
| 營運資金增加 ÷ 營收增量 | {I['nwc_r']:.0%}（15–45%） | Assumed | 季報應收、存貨 |
| 2030 年機器人行星減速機金額份額 | {I['fshare_A']:.0%}／{I['fshare_B']:.0%}／{I['fshare_C']:.0%} | Assumed | 年報分產品；關節模組客戶 |
| FY2026 機器人行星減速器營收 | {I['rob_rev26']:,.0f} 百萬元（10–60） | Assumed | 是否揭露機器人營收 |
| 機器人行星減速機市場（線 6） | 線 6 高／基準／低；× hu_k {I['hu_k']:.0f}（高案 2） | Assumed（線 6） | 機構季度人形出貨 |

## 敏感度（整本重算，前 10 大）

| 案例 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | `{c['key']}` | {c['tp']:,.1f} | {c['tp'] / sens['base_tp'] - 1:+.1%} | {c['dcf']:,.1f} | {c['rating']} |" for c in top) + f"""

完整案例見 xlsx Sens 頁（每個 In 頁有低／高區間的鍵都有案例；另有情境 B 改 A／C 值、行星市場 5 倍、機器人營收為零、WACC 改為 9%、情境權重案例）。全部案例出現的評等：{'、'.join(ratings)}。**翻轉評等所需的變動**：升一級需加權目標價達 {fn(up_b)} 元（現價 {I['px']:,.2f}）；見 Recon 反解與相對倍數係數。**WACC 改為 9%**：加權目標價 {w9['tp']:,.1f} 元（DCF {w9['dcf']:,.1f}），評等{w9['rating']}。

## 反解（Recon 頁）

""" + "\n".join(f"- {a}：{fn(b, '{:,.2f}')}（基準 {fn(c0, '{:,.2f}')}）；{d}" for a, b, c0, d in sol) + f"""

## 限制與「分不出來／沒找到」

- **分不出來（資料性質）：** 機器人行星減速器、關節模組的營收與份額公司未揭露；線 6 行星減速機市場含工業機器人與 AMR 用量，與本公司既有精密減速器可能部分重疊（機器人子列因此為上界）；人形量級屬未發生事件，線 6 三情境 2030 年行星市場差距約 27 倍。
- **沒找到（工作未完）：** 見開頭未完成項目；另有關節模組單價、RV 營收占精密減速器比重、定增定價。
- **線模型不一致：** 線 6 下游取數頁未列行星減速機，本模型改讀線 6 計算頁（已核對需求量 × 單價＝市場、2030 基準＝歸因列合計）；工業用精密減速器年增 {I['gcore_B']:.0%} 高於線 6 RV 市場年增，理由見 xlsx「對帳」頁。
- **少數股東：** 以 2026-09-30 帳面值 {I['nci_bk']:,.2f} 百萬元扣除（本專案口徑）。
- **WACC：** 負債只計有息借款與租賃負債 {I['debt_v']:,.1f} 百萬元；β＝本公司（0.25，資料商）與同業中位數兩來源 Blume 調整後中位數；WACC {g('wacc'):.2%} 低，主因中國 rf 1.61% 與 β 低，WACC 改為 9% 的結果見上。
- **同業倍數：** 7 家進中位數（雙環、匯川、兆威、拓普、Nabtesco、哈默納科、恒立），分母取各家既有個股模型所列同口徑數字，原報價日 2026-09-30～11-24，依 2026-11-20 收盤等比例換算（EPS 未更新）；哈默納科分母為本專案模型未來 12 個月 EPS；綠的諧波、鳴志電器前瞻 P/E 逾 100 倍不進中位數；五洲新春資料商無前瞻 P/E；少於 8 家不做迴歸。Comparable 取用年度 FY2028（預設）。本公司倍數以資料商共識 FY2027 EPS 計（資料商 NTM 前瞻 P/E 無），與同業 NTM 口徑不同。
- **定增：** 5.3 億元預案尚待審核註冊，基準不計股數與現金、也不計募投資本支出；尾端案例 `h_iss` 見 Sens。
- **rf 逾期：** 中國 10 年期國債 1.61% 為 2026-11-05 值（跨模型一致）。
- **協調檔：** 實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics；相關條文不適用。
- **獨立核對：** 依專案規則，交付判讀的數字應由未參與製作的代理獨立核對；本輪未安排。

## 資料來源

見 xlsx Sources 頁（公司 2025 年報、資料商財務報表頁、券商三季報點評、資料商盈利預測、線 4／6 成品、本專案既有個股模型）。

## 版本紀錄

- {VER}（2026-12-24）：FY2027 既有業務年增由 14%／8%／2% 改為 {I['gcore27_A']:.0%}／{I['gcore27_B']:.0%}／{I['gcore27_C']:.0%}（依公司 2026 年 1–9 月 +21.9%、第 3 季 +34.9%），FY2028 起不變。同一收盤（2026-12-23，60.10 元）下，加權目標價 15.2 → {g('tp'):,.1f} 元，上檔 −74.7% → {g('up'):+.1%}，評等 強力放空 → {g('rating')}。同業再改：同業法的盈餘年度由 FY2027 改為 FY2028：目標價是 2027 年 12 月的價格，屆時的未來 12 個月約等於 FY2028，與 DCF 推到同一時點；用 FY2027 時加權目標價是 {g('tp_fy27'):,.1f} 元。哈默納科、Nabtesco、恒立液壓的倍數前版每週換價時停在 11 月 20 日，改用固定 EPS；逾 100 倍不進中位數改由公式判斷。
- v0.1（2026-11-29）：首版。2026-11-20 收盤 48.36 元。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(t)


if __name__ == "__main__":
    main()
