# 漢威科技（300007.SZ，深圳證券交易所創業板）個股模型 v0.1 建置腳本
# 產出：physical_ai/hanwei/dist/20261224_漢威科技個股模型_v0.2.xlsx（LibreOffice 重算後的成品，含公式與快取值）
# 結構：命題模組（Thesis：傳感器分部內的「機器人柔性觸覺」子列＝線 6 觸覺感測（指尖陣列）市場（五線歸因，全部來自人形）× 本公司金額份額；
#       其餘為氣體等傳感器、智能儀表、智慧化綜合解決方案等既有業務）→ 官方產品分部（智能儀表／智慧化綜合解決方案／傳感器／其他／公用事業（2025 年出表））
#       → 標準損益表 → FCFF DCF＋同業 P/E。
# 敏感度：每個案例覆寫 In 頁基準欄後整本重建、LibreOffice 重算（整本重算，不用閉式近似）；反解同法以二分搜尋。
# 規格：docs/plan/個股模型原則_命題加營收分部.md、docs/plan/個股DCF標準規格.md、docs/plan/高不確定性預估工作原則.md；
#       physical_ai/docs/20261123_工作單_新建個股模型第二批起.md、20261129_工作單_第四批補充.md（具名儲存格命名、跨頁範圍公式寫法）。
#       實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics 協調檔。
# 範本：physical_ai/zhongda/（同為 A 股、市場 × 金額份額寫法）；收支關卡寫成 SUM(PL!F{r}:J{r})（補充 7）。
# 用法：python3 physical_ai/hanwei/build_hanwei.py   （需要 soffice；暫存於家目錄下 hanwei_build）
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
VER = "v0.3"
NAME = f"20261231_漢威科技個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
HOMEDIR = os.path.expanduser("~")
TMP = os.path.join(HOMEDIR, "hanwei_build")
LO = ["soffice", f"-env:UserInstallation=file://{HOMEDIR}/lo_hanwei", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML"]

L4 = os.path.join(ROOT, "physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx")
L6 = os.path.join(ROOT, "physical_ai/lines/components/dist/20261226_共用零組件單位經濟_v0.3.xlsx")
L4N, L6N = (os.path.relpath(p, ROOT) for p in (L4, L6))

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
HDRF = PatternFill("solid", fgColor="DDEBF7")
SECF = PatternFill("solid", fgColor="F2F2F2")
WRAP = Alignment(wrap_text=True, vertical="top")

# ---------------- 出處 ----------------
S_PX = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv：300007.SZ；未還原股利）"
S_SINA = "新浪財經 漢威科技財務報表頁（https://money.finance.sina.com.cn/corp/go.php/vFD_ProfitStatement/stockid/300007/ctrl/2025/displaytype/4.phtml 與同站 2023、2024、2026 年利潤表、2026 年資產負債表、2025 年現金流量表頁，2026-11-30 讀取；資料商轉錄法定財報，單位萬元）"
S_HK = "港股上市申請（2026-05-27 遞表，招股書經媒體轉錄：鳳凰網財經 https://finance.ifeng.com/c/8wHvh5jiPxp、每日經濟新聞 https://www.nbd.com.cn/articles/2026-05-28/4411201.html）：持續經營營收 2023–2025 年 19.84／19.28／21.4 億元；智能儀表 9.91／9.95／11.05、智慧化綜合解決方案 6.75／5.42／5.99、傳感器 2.66／3.41／3.91 億元；整體毛利率 35.1%／34.4%／33.5%；持續經營淨利 8,764.6 萬／386.6 萬／3,228.5 萬元、終止經營淨利 4,515.1 萬／4,992.1 萬／1.19 億元；政府補助 3,070.7 萬／2,292.9 萬／4,356.3 萬元（招股書原文未直接讀取）"
S_H1 = "東方財富財富號 2026 年半年報摘要（https://caifuhao.eastmoney.com/news/20260830002012025890800）：上半年營收 10.66 億元（−9.40%；剔除上年漢威智源出表影響 +6.93%）、歸母淨利 6,804.96 萬元、扣非 5,976.98 萬元、毛利率 37.55%；傳感器 2.36 億元（+25.65%，毛利率 27.24%）、智能儀表 6.15 億元（+28.78%，毛利率 41.82%）；柔性觸覺產品獲多家機器人本體廠商小批量訂單（金額未揭露）；與卓益得發表電容式全身電子皮膚（半年報原文未直接讀取）"
S_H125 = "新浪財經 2025-10-30 個股資料稿（https://finance.sina.cn/2025-10-30/detail-infvsutn4024380.d.html）：2025 年中報分業務：智能儀表 4.77、智慧化綜合解決方案 3.15、傳感器 1.88、公用事業 1.80 億元、其他 1,729.25 萬元；國海證券首次覆蓋 2025–2027 年歸母淨利 0.93／1.27／1.98 億元（資料商自動生成稿）"
S_EM = "東方財富 2026-07-22 報導（https://finance.eastmoney.com/a/202607223816557383.html）：管線相關感測訂單排至年底、上半年相關產品訂單增速多在 30% 以上；約六成業務與地下管網相關；瀋陽、海南新廠年底投產，預計產能增加一倍"
S_ZQ = "證券之星 2025 年一季報稿（https://cj.sina.com.cn/articles/view/1850649324/6e4eaaec02001vgj6）：公司稱已與近 30 家機器人整機廠及零部件廠建立聯繫及合作"
S_CONS = "同花順 F10 盈利預測頁（http://basic.10jqka.com.cn/300007/worth.html，截至 2026-09-04，6 個月內 1 家）：2026／2027 年 EPS 0.46／0.55 元、淨利 1.51／1.80 億元；機構名稱、目標價未列（未找到）"
S_SAP = "資料商 stockanalysis.com statistics 頁（https://stockanalysis.com/quote/she/300007/statistics/，頁面報價日 2026-09-11，收盤 28.64 元）：5 年 β 0.66、前瞻 P/E 無（n/a）、近 12 月 P/E 54.97、總股本 327.45 百萬股、每股股利 0.05 元、配息率 24.54%"
S_PEER = "同業前瞻 P/E 與 β：取自本專案既有個股模型的同口徑數字（physical_ai/novanta、keyence 模型 In 頁 pe_self；inovance、zhaowei、shuanghuan、tuopu、orbbec、leaderdrive、moons 由 physical_ai/keli 模型 Comp 頁轉引；柯力傳感取 keli 模型 Comp 頁本公司列）"
S_RF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與 zhaowei、sanhua、tuopu、keli、zhongda 等模型同一取值，跨模型一致）"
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
    """線 6「下游取數」頁未列觸覺感測，改讀「計算」頁鍵 TAC 的列：依序為單價路徑、低情境需求量與市場、基準需求量與市場、高情境需求量與市場、2030 歸因列。"""
    cl = openpyxl.utils.get_column_letter
    wb4, l4 = _ds_rows(L4)
    wb6, l6 = _ds_rows(L6)
    ws = wb6["計算"]; wi = wb6["輸入"]
    rows = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "TAC"]
    assert len(rows) == 8, ("線 6 計算頁 TAC 列數不是 8", rows)
    pr, ql, ml, qb, mb, qh, mh, att = rows
    sec = lambda r: max(rr for rr in range(1, r) if isinstance(ws.cell(rr, 1).value, str) and ws.cell(rr, 1).value[:1].isdigit())
    for r, tag in ((ql, "4.1"), (ml, "5.1"), (qb, "4.2"), (mb, "5.2"), (qh, "4.3"), (mh, "5.3"), (att, "6.")):
        assert ws.cell(sec(r), 1).value.startswith(tag), ("線 6 TAC 列所在節不符", r, tag, ws.cell(sec(r), 1).value)
    d = {"u": {}, "m": {}, "p": {}, "ship": {}}
    for s, qr, mr in (("C", ql, ml), ("B", qb, mb), ("A", qh, mh)):
        for y in range(2026, 2033):
            c_ = 3 + y - 2026
            u, p, m = ws.cell(qr, c_).value, ws.cell(pr, c_).value, ws.cell(mr, c_).value
            assert abs(u * p / 100 - m) < 1e-6, ("線 6 觸覺需求量 × 單價 ≠ 市場規模", s, y)
            d["u"][(y, s)] = (u, f"{L6N} 計算!{cl(c_)}{qr}")
            d["m"][(y, s)] = (m, f"{L6N} 計算!{cl(c_)}{mr}")
    for y in range(2026, 2033):
        d["p"][y] = (ws.cell(pr, 3 + y - 2026).value, f"{L6N} 計算!{cl(3 + y - 2026)}{pr}")
    assert abs(ws.cell(att, 12).value - d["m"][(2030, "B")][0]) < 1e-6, "線 6 觸覺 2030 歸因合計 ≠ 基準市場"
    d["hum_sh"] = (ws.cell(att, 13).value, f"{L6N} 計算!M{att}")
    d["att"] = (ws.cell(att, 12).value, f"{L6N} 計算!L{att}")
    ir = [r for r in range(1, wi.max_row + 1) if wi.cell(r, 1).value == "TAC"]
    prr = [r for r in ir if "美元" in str(wi.cell(r, 3).value)][0]
    qrr = [r for r in ir if wi.cell(r, 3).value == "片"]
    assert len(qrr) == 3, qrr
    d["p6"] = [(wi.cell(prr, c).value, f"{L6N} 輸入!{cl(c)}{prr}") for c in (4, 5, 6)]
    d["pd6"] = [(wi.cell(prr, c).value, f"{L6N} 輸入!{cl(c)}{prr}") for c in (7, 8, 9)]
    d["q6"] = [(wi.cell(r, 6).value, f"{L6N} 輸入!F{r}") for r in qrr]   # 低／基準／高情境每台人形指尖觸覺片數
    hr = [r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith("3.2 各線出貨量")][0]
    yr26 = [r for r in range(hr, hr + 4) if ws.cell(r, 1).value == 2026][0]
    d["l6ship26"] = (ws.cell(yr26, 5).value, f"{L6N} 計算!E{yr26}")
    for y in (2026, 2030):
        r, v = l4[f"SHIP_{y}"]; d["ship"][y] = (v[3], f"{L4N} 下游取數!D{r}（SHIP_{y}）")
    return d


LD = line_data()

# ---------------- In 頁輸入 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 來源誘因, 說明)
IN = [
    ("sec", "1. 市場資料與日期"),
    ("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", S_PX, "", "資料截止日 2026-11-30；股價 2026-11-20；成品日 2026-11-29"),
    ("px", "現價（2026-11-20 收盤，A 股）", "元", None, 30.08, None, "Verified", S_PX, "", "csv 值 30.08"),
    ("val_date", "評價日", "日期", None, "=DATE(2026,12,31)", None, "Assumed", "本專案慣例：評價日 2026-12-31（會計年度＝日曆年，FY2026 在評價日已結束）", "", "折現期間由評價日起算"),
    ("tp_date", "目標時點（px_date 後 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "＝EDATE(px_date,12)（原則第 10 節第 26 條）", "", ""),
    ("bs_date", "資產負債表日", "日期", None, "=DATE(2026,9,30)", None, "Verified", S_SINA, "", "2026 年三季報資產負債表（資料商轉錄）"),
    ("stub_frac", "Stub 期（資產負債表日→評價日）", "年", None, "=(val_date-bs_date)/365", None, "Derived", "＝(評價日 − 資產負債表日) ÷ 365", "", "Stub FCFF＝FY2026 FCFF × stub_frac"),
    ("sh_v", "評價日股數（總股本）", "百萬股", None, 327.4456, None, "Verified", S_SINA + "：2026-09-30 股本 32,744.56 萬元（面值 1 元）；" + S_SAP, "", "股權激勵與可轉債：未找到；H 股發行未完成，基準不計（見 h_iss）"),
    ("fx", "美元兌人民幣（2026-11-20）", "元／美元", None, 6.6665, None, "Verified", S_CLOSE + "：CNY=X", "", "把線 6 觸覺感測市場（美元）換成人民幣"),
    ("cash_v", "現金與理財（2026-09-30：貨幣資金＋交易性金融資產＋大額存單，扣受限資金）", "百萬元", None, "=349.2255+70.1545+73.974+60.680-20.170", None, "Verified", S_SINA + "：貨幣資金 34,922.55 萬元、交易性金融資產 7,015.45 萬元；公司第三季度報告與半年度報告附註：一年內到期的大額存單 73.97、其他非流動資產的大額存單 60.68、受限貨幣資金 20.17（百萬元）", "", ""),
    ("ltinv_v", "長期股權投資＋其他權益工具＋其他非流動金融資產（2026-09-30）", "百萬元", None, "=239.3909+90.501+5.422", None, "Verified", S_SINA + "：長期股權投資 23,939.09 萬元；公司第三季度報告：其他權益工具投資 90.50、其他非流動金融資產 5.42（百萬元）", "", "聯營企業（含漢威智源出表後保留部分，明細未取得），以帳面值計；投資性房地產 251.7 百萬元不計入（租金收入已在其他業務）"),
    ("inv_k", "長期投資計入淨現金的比例", "%", 0.5, 1.0, None, "Assumed", "基準以帳面值全額計入；低案打五折（聯營企業持續虧損、未上市股權流動性低）", "", ""),
    ("debt_v", "有息負債（2026-09-30：短期借款＋一年內到期的非流動負債＋長期借款＋租賃負債＋長期應付款）", "百萬元", None, "=408.8843+311.526+251.7989+11.2827+82.678", None, "Verified", S_SINA + "：短期借款 40,888.43 萬元、一年內到期的非流動負債 31,152.60 萬元、長期借款 25,179.89 萬元、租賃負債 1,128.27 萬元；公司第三季度報告：長期應付款 82.68 百萬元；無應付債券", "", "只計有息借款與融資租賃（本專案口徑）；長期應付款 82.7 百萬元明細未取得，依類債務計入；一年內到期的非流動負債明細未取得，視為借款與租賃"),
    ("nci_bk", "少數股東權益帳面值（2026-09-30）", "百萬元", None, 111.8855, None, "Verified", S_SINA + "：11,188.55 萬元", "", "本專案口徑：少數股東權益一律以帳面值從股權價值扣除"),
    ("cons_eps", "資料商共識 2027 年 EPS（對照用）", "元", None, 0.55, None, "Interested-party", S_CONS, IP_SA, "只用於 Recon 與 Comp 的對照列，不進目標價；僅 1 家、三季報前；賣方目標價未找到"),
    ("sec", "2. 實績錨（FY2026＝2026 年，會計年度＝日曆年）"),
    ("rev_9m", "2026 年 1–9 月營收", "百萬元", None, 1581.2528, None, "Verified", S_SINA + "：158,125.28 萬元", "", "三季報原文未直接讀取（資料商轉錄）"),
    ("rev_9m25", "2025 年 1–9 月營收（含漢威智源）", "百萬元", None, 1702.1959, None, "Verified", S_SINA + "：170,219.59 萬元", "", "2025Q4＝全年 − 本值；2025Q4 已幾乎不含漢威智源（見 qtr4_g 說明）"),
    ("qtr4_g", "2026 年第 4 季營收年增（相對 2025Q4）", "%", -0.05, 0.08, 0.20, "Assumed", "2026 年第 3 季報表營收 515.0 百萬元，年減 2.0%；漢威智源（公用事業）2025 年上半年營收約 180 百萬元（" + S_H125 + "），全年約 274（Hist 推算），故 2025Q3 約含 90、2025Q4 幾乎不含；剔除後第 3 季年增約 +18%、上半年 +6.9%（" + S_H1 + "）；管線感測訂單排至年底（" + S_EM + "）", "", "FY2026 營收＝1–9 月實績＋（2025 全年 − 2025 年 1–9 月）×（1＋qtr4_g）"),
    ("sh_met", "FY2026 智能儀表 占營收", "%", None, "=615/1066.2955", None, "Derived", "＝2026 年上半年智能儀表 6.15 億元 ÷ 營收 10.66 億元（" + S_H1 + "）", "", "2026 年上半年結構（漢威智源已出表）；全年分產品未取得"),
    ("sh_sen", "FY2026 傳感器 占營收", "%", None, "=236/1066.2955", None, "Derived", "＝2026 年上半年傳感器 2.36 億元 ÷ 營收", "", "含柔性觸覺（機器人）子列"),
    ("sh_sol", "FY2026 智慧化綜合解決方案 占營收", "%", None, "=(1066.2955-615-236)*599/(599+45)/1066.2955", None, "Derived", "上半年營收扣智能儀表與傳感器後的餘數，依 2025 年持續經營智慧化綜合解決方案 5.99 億與其他 0.45 億的比例拆分（" + S_HK + "）", "", "其他業務＝餘數"),
    ("gm_fy26", "FY2026 毛利率", "%", 0.345, 0.355, 0.36, "Derived", "2026 年 1–9 月 36.10%（營業成本 1,010.41 ÷ 營收 1,581.25，" + S_SINA + "）；上半年 37.55%、第 3 季約 33.1%；第 4 季假設約同第 3 季", "", "2025 年報表 31.3%（含公用事業）、持續經營 33.5%（" + S_HK + "）"),
    ("opex_fy26", "FY2026 銷售＋管理＋研發費用率", "%", 0.28, 0.29, 0.30, "Derived", "＝2026 年 1–9 月三項費用 460.55 百萬元 ÷ 營收 1,581.25 百萬元 29.1%（" + S_SINA + "）；2025 年報表 28.1%、持續經營 31.8%（" + S_HK + "）", "", ""),
    ("oi_fy26", "FY2026 其他營業損益淨額（其他收益 − 減值等）", "百萬元", 0.0, 20.0, 40.0, "Derived", "Hist 殘差：2026 年 1–9 月約 −2.1（2025 年同期 +59.9）；2025 年第 4 季 +31.0（政府補助多在年底認列）；基準＝1–9 月 −2＋第 4 季約 22", "", "其他收益、信用減值明細未取得"),
    ("sec", "3. 命題模組：機器人柔性觸覺（線 6 觸覺市場 × 本公司金額份額）"),
    ("rob_rev26", "FY2026 機器人柔性觸覺（電子皮膚）營收", "百萬元", 3.0, 10.0, 30.0, "Assumed", "公司未揭露機器人觸覺營收（未找到）；中報稱柔性觸覺產品獲多家機器人本體廠商小批量訂單（" + S_H1 + "）、與近 30 家機器人整機與零部件廠合作（" + S_ZQ + "）", IP_CO, "2026 年隱含份額＝本值 ÷ 線 6 基準觸覺市場（人民幣），見 Thesis"),
    ("hu_k", "觸覺感測市場相對線 6 的倍數（全部情境）", "x", None, 1.0, 2.0, "Assumed", f"基準＝線 6 原值（2030 年觸覺市場 {LD['hum_sh'][0]:.0%} 來自人形，{LD['hum_sh'][1]}）；高案 2 倍", "", "反解變數；等同放大人形出貨、每台指尖片數或單價；線 6 只計指尖陣列，不含全身電子皮膚"),
    ("g_sen_x", "傳感器（非機器人）年增相對 gcore 的加點", "pt", 0.0, 0.03, 0.06, "Assumed", "傳感器 2023–2025 年 +28%、+15%（" + S_HK + "）；2026 年上半年 +25.7%（" + S_H1 + "）", "", "氣體、壓力等傳感器"),
    ("g_sol_x", "智慧化綜合解決方案 年增相對 gcore 的加點", "pt", -0.08, -0.04, 0.0, "Assumed", "智慧化綜合解決方案 2023–2025 年 −20%、+11%（" + S_HK + "）；政府與公用事業專案，毛利率約 27%", "", ""),
    ("g_ao", "其他業務 年增（FY2027 起）", "%", 0.0, 0.03, 0.06, "Assumed", "其他（持續經營餘數）2023–2025 年約 52／50／45 百萬元（" + S_HK + "，Derived）；金額小", "", ""),
    ("sec", "4. 命題模組：情境專屬驅動（A 樂觀／B 基準／C 保守；只列基準欄，不設敏感度區間）"),
    ("fshare_A", "情境 A：2030 年占線 6 觸覺感測市場份額（金額）", "%", None, 0.15, None, "Assumed", "2026 年隱含份額見 Thesis（基準約 9%）；線 6 份額頁無觸覺份額（未取得）；中國同業另有帕西尼（未上市）、柯力參股新創", "", "2026 隱含份額線性走到 2030，其後持平"),
    ("fshare_B", "情境 B：2030 年占線 6 觸覺感測市場份額（金額）", "%", None, 0.08, None, "Assumed", "同上；基準取 2026 年隱含份額約持平", "", ""),
    ("fshare_C", "情境 C：2030 年占線 6 觸覺感測市場份額（金額）", "%", None, 0.03, None, "Assumed", "同上；線 6 低情境每台指尖觸覺 0 片，市場為零，份額不影響營收", "", ""),
    ("gcore_A", "情境 A：智能儀表等既有業務營收年增（FY2027 起）", "%", None, 0.12, None, "Assumed", "持續經營營收 2023–2025 年 −2.8%、+11.0%（" + S_HK + "）；2026 年上半年智能儀表 +28.8%；地下管網改造政策與新產能（" + S_EM + "）；資料商共識 2027 年淨利 +19%（" + S_CONS + "）", "", "智能儀表、氣體等傳感器（另加 g_sen_x）、智慧化綜合解決方案（另加 g_sol_x）"),
    ("gcore_B", "情境 B：既有業務營收年增（FY2027 起）", "%", None, 0.07, None, "Assumed", "同上", "", ""),
    ("gcore_C", "情境 C：既有業務營收年增（FY2027 起）", "%", None, 0.02, None, "Assumed", "同上；管網政策退潮、回到 2023–2025 年平均", "", ""),
    ("gmend_A", "情境 A：FY2030 毛利率", "%", None, 0.37, None, "Assumed", "持續經營 2023–2025 年 35.1%、34.4%、33.5%（" + S_HK + "）；2026 年 1–9 月 36.1%", "", "FY2026 起線性走到 FY2030，其後持平"),
    ("gmend_B", "情境 B：FY2030 毛利率", "%", None, 0.355, None, "Assumed", "同上；維持 FY2026 水準", "", ""),
    ("gmend_C", "情境 C：FY2030 毛利率", "%", None, 0.32, None, "Assumed", "同上；智慧化綜合解決方案與價格競爭拖累", "", ""),
    ("tp_wA", "情境權重 A", "x", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", ""),
    ("tp_wB", "情境權重 B", "x", None, 0.50, None, "Assumed", "同上", "", ""),
    ("tp_wC", "情境權重 C", "x", None, 0.25, None, "Assumed", "同上", "", ""),
    ("sec", "5. 損益與現金流"),
    ("ts_r", "稅金及附加 ÷ 營收", "%", 0.009, 0.011, 0.013, "Derived", "2023–2025 年 1.00%、1.03%、0.98%；2026 年 1–9 月 1.15%（" + S_SINA + "）", "", ""),
    ("opex_end", "FY2030 銷售＋管理＋研發費用率", "%", 0.25, 0.27, 0.29, "Assumed", "報表 2023–2025 年 25.9%、28.9%、28.1%；營收放大後小幅規模效益", "", "FY2026→FY2030 線性，其後持平"),
    ("oi_r", "其他營業損益淨額 ÷ 營收（FY2027 起）", "%", 0.005, 0.02, 0.035, "Derived", "Hist 殘差：2023–2025 年 4.4%、3.9%、3.8%（含政府補助約 1.4–2.0%）；2026 年 1–9 月約 −0.1%", "", "計入核心營業利益"),
    ("inv_y", "現金與理財收益率", "%", 0.005, 0.015, 0.025, "Assumed", "活期、定存與理財利率", "", "業外；DCF 另以淨負債計入，不重複"),
    ("nonop_one", "FY2026 業外其他（聯營投資損益、營業外收支、理財收益差）", "百萬元", -5.0, 5.0, 15.0, "Derived", "2026 年 1–9 月業外淨額約 −6.2（財務費用 −18.2、投資收益 +8.3、公允價值 +0.3、營業外 +3.3；" + S_SINA + "）；模型利息項全年約 −14.5，差額約 +5", "", "只影響 FY2026；不進 FCFF"),
    ("tax_r", "有效稅率", "%", 0.15, 0.20, 0.27, "Derived", "2023–2025 年 15.9%、27.4%、25.0%；2026 年 1–9 月 19.2%（" + S_SINA + "）；虧損子公司無法抵稅，有效稅率高於 15%", "", "NOPAT 也用此稅率"),
    ("nci_r", "FY2026 少數股東損益 ÷ 稅後淨利", "%", -0.30, -0.15, 0.0, "Derived", "2023–2025 年 1.5%、−42.6%、−4.7%；2026 年 1–9 月 −27.8%（少數股東損益 −18.8 百萬元；" + S_SINA + "）：子公司虧損由少數股東分擔", "", "只用於 FY2026；FY2027 起少數股東損益持平於 FY2026 金額（Assumed：虧損子公司不隨母公司獲利放大）；負值＝歸母淨利高於稅後淨利"),
    ("payout", "配息率", "%", 0.05, 0.10, 0.25, "Assumed", "資料商每股股利 0.05 元、配息率 24.54%（" + S_SAP + "；期別未標）；0.05 ÷ 2025 年 EPS 0.49 約 10%；2025 年度利潤分配預案原文未找到", IP_SA, "用於收支關卡；目標時點前股利改用 FY2025 每股 0.05 元"),
    ("da_base", "FY2026 折舊攤銷 ÷ 營收", "%", None, "=Hist!E34/Hist!E4", None, "Derived", "＝2025 年折舊攤銷 183.8 百萬元 ÷ 營收（" + S_SINA + "；含公用事業）", "", "之後線性收斂到資本支出比例 × da_ss（FY2032）"),
    ("da_ss", "穩態折舊 ÷ 資本支出", "x", None, 0.8, None, "Assumed", "穩態資本支出高於折舊（成長）", "", ""),
    ("cx_fy26", "FY2026 資本支出", "百萬元", 160, 220, 300, "Assumed", "2025 年購建長期資產現金 203.8 百萬元（" + S_SINA + "）；瀋陽、海南新廠年底投產（" + S_EM + "）；2026-09-30 在建工程 118.8 百萬元（含海口海外業務中心、馬來西亞廠房；" + S_H1 + "）", "", "2026 年 1–9 月資本支出未取得"),
    ("cx_r", "資本支出 ÷ 營收（FY2027 起）", "%", 0.05, 0.07, 0.10, "Assumed", "2025 年 8.4%（含公用事業）", "", ""),
    ("nwc_r", "營運資金增加 ÷ 營收增量", "%", 0.3, 0.5, 0.8, "Assumed", "2026-09-30 應收帳款 1,619、存貨 561、應付帳款與票據 651 百萬元，淨額約占年營收六成五；應收帳款占營收 2023–2025 年 72%、86%、78%（" + S_HK + "）", "", "政府與公用事業客戶收款慢"),
    ("h_iss", "H 股發行占擴大後股本（尾端事件，基準 0）", "%", None, 0.0, 0.10, "Assumed", "2026-05-27 向港交所遞表、2026-10 證監會接收備案（physical_ai/map/profiles/300007.md 近期事件；" + S_HK + "）；發行規模未找到；高案 10%", "", "原則第 10 節第 19 條：尚未完成的事件進 Sens、不進基準"),
    ("h_disc", "H 股發行價相對 A 股現價折價", "%", None, 0.30, None, "Assumed", "A＋H 兩地上市的 H 股多以折價發行（未查核，不作依據）", "", "只在 h_iss＞0 時有作用"),
    ("sec", "6. 折現率（DCF 標準規格第 2 節）"),
    ("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", S_RF, "", "日期 2026-11-05，較股價基準日早 11 個交易日（逾期；跨模型一致，下次全面改版更新）"),
    ("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", S_CRP, "", ""),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", ""),
    ("b_own", "本公司 5 年 β（原始）", "x", None, 0.66, None, "Interested-party", S_SAP, IP_SA, "題材股價波動大但與大盤相關性中等"),
    ("b_peer", "同業 5 年 β 中位數（原始）", "x", None, "=MEDIAN(Comp!H5:H11)", None, "Derived", "＝Comp 頁核心同業 β 中位數", "", ""),
    ("beta", "β（兩來源 Blume 調整後中位數）", "x", "=beta-0.3", "=MEDIAN(0.67*b_own+0.33,0.67*b_peer+0.33)", "=beta+0.3", "Derived", "Blume 0.67β＋0.33；兩來源＝本公司、同業中位數（DCF 標準規格第 2 節）", "", "敏感度 ∓0.3（跨模型慣例）"),
    ("kd", "稅前債務成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt；2025 年財務費用 23.2 百萬元 ÷ 有息負債約 1,000 百萬元約 2.3%", "", ""),
    ("wacc_adj", "WACC 調整（敏感度用）", "pt", -0.01, 0, 0.01, "Assumed", "基準 0；敏感度 ±1pt；另有「WACC 改為 9%」案例", "", ""),
    ("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過計價幣別 10 年期公債殖利率", "", ""),
    ("g_tv", "永續成長率", "%", 0.01, "=MIN(g_cap,rf)", 0.03, "Derived", "＝MIN(g_cap, rf)", "", "敏感度 1%／3%（3% 超過 rf，只作敏感度）"),
    ("ronic_sp", "RONIC − WACC", "pt", None, 0, 0.05, "Assumed", "RONIC 預設＝WACC（新投資價值中性）", "", ""),
    ("tv_alt", "終值改用 FCFF ×（1＋g）（0＝否，1＝是）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節敏感度", "", ""),
    ("sec", "7. 同業倍數與權重"),
    ("pe_peer", "同業前瞻 P/E 中位數", "x", "=MIN(Comp!Q5:Q14)", "=MEDIAN(Comp!Q5:Q14)", "=MAX(Comp!Q5:Q14)", "Derived", "＝Comp 頁核心同業前瞻 P/E 中位數；分母取各家既有個股模型所列同口徑數字（" + S_PEER + "）；逾 100 倍者不進中位數", "", "敏感度＝同業最低／最高；Comparable 取用年度 FY2028（預設）"),
    ("rel_k", "相對倍數係數（本公司 ÷ 同業）", "x", None, 1.0, 1.5, "Assumed", "1.00（本專案統一口徑：缺本公司與同業同期的歷史倍數）", "", "高案 1.5 倍（未查核，不作依據）；現行相對倍數見 Val"),
    ("w_dcf", "DCF 權重（Comparable＝1 − 本值）", "%", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設 DCF 50%＋同業倍數 50%", "", ""),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
IN = _tdb.own(IN, __file__)
SCN_DRIVERS = [("fshare", "2030 年觸覺感測市場份額（金額）"), ("gcore", "既有業務營收年增"), ("gmend", "FY2030 毛利率")]

YRS = list(range(2023, 2033))
COL = {y: openpyxl.utils.get_column_letter(3 + i) for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
TC = {y: openpyxl.utils.get_column_letter(4 + (y - 2025)) for y in range(2025, 2033)}  # Thesis：D＝2025 … K＝2032
SC = "ABC"
LINE_SC = {"A": "線模型高情境", "B": "線模型基準", "C": "線模型低情境"}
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
    HI["A1"] = ("Hist：歷史財務（百萬元人民幣；中國會計準則）。合併報表為資料商轉錄法定財報；分業務取自港股招股書（持續經營口徑，經媒體轉錄、億元兩位小數），"
                "公用事業（漢威智源，2025 年出表）＝A 股合併營收 − 招股書持續經營營收（Derived，含會計準則差異與四捨五入）；「未取得」＝本輪未取得。公式只引用本頁（定義名稱 h_*）。")
    hdr(HI, 3, ["項目", "", "FY2023", "FY2024", "FY2025", "標記", "來源", "來源誘因"])
    NA = "未取得"
    HROWS = [  # (列, 鍵, 項目, [2023, 2024, 2025], 標記, 來源)
        (4, "h_rev", "營業收入（A 股合併，含公用事業）", [2287.2346, 2227.6162, 2413.6724], "Verified", S_SINA),
        (5, "h_cogs", "營業成本", [1596.1329, 1562.5927, 1658.2417], "Verified", S_SINA),
        (6, "h_gp", "毛利（＝營收 − 營業成本）", ["=C4-C5", "=D4-D5", "=E4-E5"], "Derived", "＝營業收入 − 營業成本"),
        (7, "h_gm", "毛利率", ["=C6/C4", "=D6/D4", "=E6/E4"], "Derived", "＝毛利 ÷ 營收；持續經營口徑 35.1%、34.4%、33.5%（" + S_HK + "）"),
        (8, "h_seg_met", "智能儀表 營收", [991.0, 995.0, 1105.0], "Verified", S_HK + "（億元兩位小數；毛利率 40.2%、40.4%、38.1%）"),
        (9, "h_seg_sol", "智慧化綜合解決方案 營收", [675.0, 542.0, 599.0], "Verified", S_HK + "（毛利率 27.0%、22.9%、26.7%）"),
        (10, "h_seg_sen", "傳感器 營收（含柔性觸覺）", [266.0, 341.0, 391.0], "Verified", S_HK + "；機器人柔性觸覺營收未揭露"),
        (11, "h_seg_oth", "其他 營收（持續經營餘數）", ["=1984-C8-C9-C10", "=1928-D8-D9-D10", "=2140-E8-E9-E10"], "Derived", "＝招股書持續經營營收 19.84／19.28／21.4 億元 − 三大業務"),
        (12, "h_seg_utl", "公用事業 營收（漢威智源，2025 年出表）", ["=C4-1984", "=D4-1928", "=E4-2140"], "Derived", "＝A 股合併營收 − 招股書持續經營營收；2025 年上半年公用事業 1.80 億元（" + S_H125 + "）"),
        (13, "h_ts", "稅金及附加", [22.9460, 22.9855, 23.7311], "Verified", S_SINA),
        (14, "h_sell", "銷售費用", [210.4475, 219.2237, 224.0236], "Verified", S_SINA),
        (15, "h_admin", "管理費用", [191.1686, 213.3228, 218.8718], "Verified", S_SINA),
        (16, "h_rnd", "研發費用", [191.3237, 211.1383, 234.8685], "Verified", S_SINA),
        (17, "h_opex", "營業費用（銷售＋管理＋研發）", ["=SUM(C14:C16)", "=SUM(D14:D16)", "=SUM(E14:E16)"], "Derived", "＝三項合計"),
        (18, "h_fin", "財務費用", [11.4635, 21.3422, 23.1610], "Verified", S_SINA + "；歸在業外"),
        (19, "h_inv", "投資收益", [-9.4978, 3.2181, 83.6320], "Verified", S_SINA + "；歸在業外；2025 年第 4 季約 81 百萬元，推定為漢威智源出表處分收益（公告原文未直接讀取）"),
        (20, "h_fv", "公允價值變動收益", [0.1323, 0.0, 0.2551], "Verified", S_SINA + "；歸在業外（2024 年資料商頁無數值，以 0 計）"),
        (21, "h_oprep", "營業利潤（財報口徑）", [155.1310, 66.4427, 205.5986], "Verified", S_SINA),
        (22, "h_othop", "其他營業損益（其他收益 − 減值等；殘差）", ["=C21-(C6-C13-C17-C18+C19+C20)", "=D21-(D6-D13-D17-D18+D19+D20)", "=E21-(E6-E13-E17-E18+E19+E20)"], "Derived", "＝財報營業利潤 −（毛利 − 稅金及附加 − 三項費用 − 財務費用＋投資收益＋公允價值變動）；其他收益（政府補助）、信用與資產減值、資產處置收益的明細未取得"),
        (23, "h_op", "營業利益（核心：毛利 − 稅金及附加 − 三項費用＋其他營業損益）", ["=C6-C13-C17+C22", "=D6-D13-D17+D22", "=E6-E13-E17+E22"], "Derived", "不含財務費用、投資收益、公允價值變動"),
        (24, "h_opm", "營業利益率（核心）", ["=C23/C4", "=D23/D4", "=E23/E4"], "Derived", ""),
        (25, "h_nonop", "其他收入淨額（業外＝稅前利益 − 核心營業利益）", ["=C26-C23", "=D26-D23", "=E26-E23"], "Derived", "含財務費用、投資收益、公允價值變動、營業外收支"),
        (26, "h_pbt", "稅前利益（利潤總額）", [157.8313, 74.1350, 202.2868], "Verified", S_SINA),
        (27, "h_tax", "所得稅", [25.0340, 20.3476, 50.6699], "Verified", S_SINA),
        (28, "h_nit", "稅後淨利（含少數股東）", [132.7972, 53.7874, 151.6169], "Verified", S_SINA),
        (29, "h_nci", "少數股東損益", [1.9963, -22.8929, -7.1985], "Verified", S_SINA),
        (30, "h_ni", "歸屬母公司淨利", [130.8009, 76.6803, 158.8154], "Verified", S_SINA),
        (31, "h_eps", "EPS（基本，元）", [0.40, 0.23, 0.49], "Verified", S_SINA),
        (32, "h_dps", "每股股利（元）", [NA, NA, 0.05], "Verified", "公司 2025 年度權益分派實施公告：每 10 股派 0.50 元（含稅）"),
        (33, "h_sh", "股數（＝淨利 ÷ EPS，百萬股）", ["=C30/C31", "=D30/D31", "=E30/E31"], "Derived", "約 327–333 百萬股；2026-09-30 股本 327.45 百萬股"),
        (34, "h_da", "折舊攤銷（固定資產折舊＋無形資產攤銷＋長期待攤）", [NA, NA, "=135.0609+33.3903+15.3412"], "Verified", S_SINA + "（2025 年現金流量表補充資料；使用權資產折舊未取得）"),
        (35, "h_cx", "資本支出（購建長期資產支付的現金）", [NA, NA, 203.8347], "Verified", S_SINA),
        (36, "h_ocf", "營業現金流", [NA, NA, 150.6684], "Verified", S_SINA),
        (37, "h_ni_cont", "持續經營淨利（招股書，國際財務報告準則）", [87.646, 3.866, 32.285], "Verified", S_HK),
        (38, "h_ni_disc", "終止經營淨利（漢威智源等；含 2025 年處分收益）", [45.151, 49.921, 119.0], "Verified", S_HK),
    ]
    for (rr, k, lab, vals, tag, src) in HROWS:
        HI.cell(rr, 1, lab)
        for j, v in enumerate(vals):
            if v is not None:
                c = HI.cell(rr, 3 + j, v)
                if not (isinstance(v, str) and (v.startswith("=") or v == NA)): c.font = BLUE
                if k in ("h_gm", "h_opm"): c.number_format = "0.0%"
        HI.cell(rr, 6, tag); HI.cell(rr, 7, src)
        if tag == "Interested-party": HI.cell(rr, 8, IP_SA)
        dn(wb, k, f"Hist!$C${rr}:$E${rr}")
    HI.cell(40, 1, "檢查：分部合計 − 營業收入（FY2025，應為 0；公用事業為餘數，故恆為 0）")
    HI["E40"] = "=E8+E9+E10+E11+E12-E4"
    HI.cell(41, 1, "揭露（不是核對列）：持續經營淨利＋終止經營淨利 − 稅後淨利（百萬元）")
    for c_ in "CDE": HI[f"{c_}41"] = f"={c_}37+{c_}38-{c_}28"
    HI.column_dimensions["A"].width = 62; HI.column_dimensions["G"].width = 90
    H = lambda rr: (lambda y: f"=Hist!{'CDE'[y - 2023]}{rr}")

    # ================= Q（季度；一列一個數字，單一標記）=================
    Q["A1"] = "Q：2026 年第 1 季、上半年與前三季資料（百萬元）。一列一個項目、單一主要標記；資料商轉錄公司定期報告（季報原文未直接讀取）；空白＝未取得。2026 年起不含漢威智源（2025 年出表）。"
    hdr(Q, 3, ["項目", "2026Q1", "2026Q2", "2026H1", "2026Q3", "2026 年 1–9 月", "標記", "來源", "來源誘因", "說明"])
    QROWS = [
        (4, "營業收入", [508.5131, "=D4-B4", 1066.2955, "=F4-D4", 1581.2528], "Verified", S_SINA, "", ""),
        (5, "營業收入年增（報表口徑，2025 年同期含漢威智源）", ["=B4/602.567-1", "=C4/(1176.9274-602.567)-1", "=D4/1176.9274-1", "=E4/(1702.1959-1176.9274)-1", "=F4/1702.1959-1"], "Derived", S_SINA + "（2025 年同期 602.57／1,176.93／1,702.20）", "", "上半年剔除漢威智源 +6.93%（" + S_H1 + "）"),
        (6, "營業成本", [335.3061, "=D6-B6", 665.9210, "=F6-D6", 1010.4080], "Verified", S_SINA, "", ""),
        (7, "毛利率", ["=1-B6/B4", "=1-C6/C4", "=1-D6/D4", "=1-E6/E4", "=1-F6/F4"], "Derived", "＝1 − 營業成本 ÷ 營收", "", ""),
        (8, "銷售＋管理＋研發費用", ["=53.7162+47.5678+49.5818", "=D8-B8", "=102.1841+95.6470+105.1379", "=F8-D8", "=156.0953+145.7811+158.6690"], "Verified", S_SINA, "", ""),
        (9, "利潤總額", [24.0665, "=D9-B9", 67.4366, "=F9-D9", 83.7433], "Verified", S_SINA, "", ""),
        (10, "少數股東損益", [-7.2210, "=D10-B10", -11.9634, "=F10-D10", -18.7993], "Verified", S_SINA, "", ""),
        (11, "歸屬母公司淨利", [24.7405, "=D11-B11", 68.0496, "=F11-D11", 86.4477], "Verified", S_SINA, "", ""),
        (12, "扣除非經常性損益後歸母淨利", [None, 39.0346, 59.7698, None, None], "Verified", S_H1, "", "上半年 +136.8%"),
        (13, "傳感器 營收", [None, None, 236.0, None, None], "Verified", S_H1, "", "+25.65%；毛利率 27.24%"),
        (14, "智能儀表 營收", [None, None, 615.0, None, None], "Verified", S_H1, "", "+28.78%；毛利率 41.82%"),
    ]
    for (rr, lab, vals, tag, src, inc, note) in QROWS:
        Q.cell(rr, 1, lab)
        for j, v in enumerate(vals):
            if v is not None:
                c = Q.cell(rr, 2 + j, v)
                if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
                if rr in (5, 7): c.number_format = "0.00%"
        Q.cell(rr, 7, tag); Q.cell(rr, 8, src); Q.cell(rr, 9, inc); Q.cell(rr, 10, note)
    Q.column_dimensions["A"].width = 44; Q.column_dimensions["H"].width = 90

    # ================= 線取數 =================
    LN["A1"] = ("線取數：本模型讀入的線層級變數年度路徑。線 6「下游取數」頁未列觸覺感測，建置時改由線 6 成品「計算」頁鍵 TAC 的列讀值（依節標題 4.x／5.x 定位低、基準、高情境），"
                "核對需求量 × 單價＝市場規模，且 2030 年基準市場＝五線歸因列合計。情境對應：A＝線模型高情境、B＝基準、C＝低情境（線 6 低情境每台人形指尖觸覺 0 片，市場為零）。")
    hdr(LN, 3, ["項目", "情境", ""] + [f"FY{y}" for y in range(2025, 2033)] + ["單位", "來源（檔案與儲存格）"])
    LR = {}
    r = 4
    for key, lab, unit, dd, fmt in (("m", "全球觸覺感測（指尖陣列）市場（線 6，五線歸因）", "百萬美元", LD["m"], "#,##0.0"), ("u", "全球觸覺感測需求量（線 6；對照用）", "萬片", LD["u"], "#,##0.00")):
        for s in SC:
            LN.cell(r, 1, lab); LN.cell(r, 2, f"{s}（{LINE_SC[s]}）")
            srcs = []
            for y in range(2026, 2033):
                v, src = dd[(y, s)]
                c = LN.cell(r, 4 + (y - 2025), v); c.font = BLUE; c.number_format = fmt
                srcs.append(src)
            LN.cell(r, 12, unit); LN.cell(r, 13, f"{srcs[0]} … {srcs[-1]}")
            LR[(key, s)] = r; r += 1
    LN.cell(r, 1, "觸覺感測單價（線 6 基準；對照用）"); LN.cell(r, 2, "三情境同")
    for y in range(2026, 2033):
        c = LN.cell(r, 4 + (y - 2025), LD["p"][y][0]); c.font = BLUE; c.number_format = "#,##0.0"
    LN.cell(r, 12, "美元／片"); LN.cell(r, 13, f"{LD['p'][2026][1]} … {LD['p'][2032][1]}"); r += 1
    LN.column_dimensions["A"].width = 52; LN.column_dimensions["M"].width = 110

    # ================= Thesis（命題模組）=================
    TH["A1"] = ("命題模組：傳感器營收＝機器人柔性觸覺（FY2026 錨＝In 頁假設值；其後＝線 6 觸覺感測市場（五線歸因，人民幣）× 本公司金額份額）＋氣體等傳感器（年增＝既有業務年增＋傳感器加點）；"
                "智能儀表以既有業務年增、智慧化綜合解決方案以既有業務年增＋解決方案加點成長，其他業務另計；公用事業 2025 年已出表，FY2026 起為零。FY2026＝1–9 月實績＋第 4 季假設。百萬元。")
    TH["A2"] = "欄：D＝FY2025 … K＝FY2032。2026 年隱含份額以線 6 基準市場校準（三情境同一實績年）；線 6 觸覺只計人形指尖陣列，不含全身電子皮膚與非機器人用柔性感測。"
    hdr(TH, 3, ["項目", "說明", ""] + [f"FY{y}" for y in range(2025, 2033)])
    THR = {}
    r = 4
    for s in SC:
        TH.cell(r, 1, f"情境 {s}").font = BOLD; TH.cell(r, 1).fill = SECF; r += 1
        R = {}
        R["rev26"] = r; TH.cell(r, 1, "FY2026 合併營收（錨）"); TH.cell(r, 2, "＝1–9 月＋2025Q4 ×（1＋qtr4_g）")
        TH[f"{TC[2026]}{r}"] = "=rev_9m+(Hist!E4-rev_9m25)*(1+qtr4_g)"; r += 1
        R["lm"] = r; TH.cell(r, 1, "觸覺感測市場（線 6 × 倍數 × 匯率，百萬元）")
        for y in range(2026, 2033): TH[f"{TC[y]}{r}"] = f"=線取數!{TC[y]}{LR[('m', s)]}*fx*hu_k"
        r += 1
        R["ush"] = r; TH.cell(r, 1, "本公司金額份額"); TH.cell(r, 2, "FY2026＝隱含（以線 6 基準校準）；線性走到 fshare，其後持平")
        TH[f"{TC[2026]}{r}"] = f"=rob_rev26/(線取數!{TC[2026]}{LR[('m', 'B')]}*fx*hu_k)"
        for y in range(2027, 2033):
            TH[f"{TC[y]}{r}"] = f"=${TC[2026]}${r}+(fshare_{s}-${TC[2026]}${r})*MIN(1,({y}-2026)/4)"
        for y in range(2026, 2033): TH[f"{TC[y]}{r}"].number_format = "0.0%"
        r += 1
        R["hum"] = r; TH.cell(r, 1, "傳感器：機器人柔性觸覺 營收"); TH.cell(r, 2, "FY2026＝In 頁假設值；其後＝市場 × 份額")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = "=rob_rev26" if y == 2026 else f"={c}{R['lm']}*{c}{R['ush']}"
        r += 1
        R["drv26"] = r; TH.cell(r, 1, "FY2026 傳感器（錨）"); TH[f"{TC[2026]}{r}"] = f"={TC[2026]}{R['rev26']}*sh_sen"; r += 1
        R["ind"] = r; TH.cell(r, 1, "傳感器：氣體等（非機器人）營收"); TH.cell(r, 2, "FY2026＝分部 − 機器人子列；其後年增＝既有業務年增＋傳感器加點")
        for y in range(2026, 2033):
            c = TC[y]
            TH[f"{c}{r}"] = f"={c}{R['drv26']}-{c}{R['hum']}" if y == 2026 else f"={TC[y - 1]}{r}*(1+gcore_{s}+g_sen_x)"
        r += 1
        R["harm"] = r; TH.cell(r, 1, "傳感器 合計")
        for y in range(2026, 2033): c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['ind']}+{c}{R['hum']}"
        r += 1
        R["met"] = r; TH.cell(r, 1, "智能儀表"); TH.cell(r, 2, "FY2026＝營收 × 2026 上半年占比；其後年增＝既有業務年增")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['rev26']}*sh_met" if y == 2026 else f"={TC[y - 1]}{r}*(1+gcore_{s})"
        r += 1
        R["sol"] = r; TH.cell(r, 1, "智慧化綜合解決方案"); TH.cell(r, 2, "FY2026＝營收 × 占比；其後年增＝既有業務年增＋解決方案加點")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['rev26']}*sh_sol" if y == 2026 else f"={TC[y - 1]}{r}*(1+gcore_{s}+g_sol_x)"
        r += 1
        R["ao"] = r; TH.cell(r, 1, "其他業務"); TH.cell(r, 2, "FY2026＝餘數；其後年增 g_ao")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['rev26']}*(1-sh_met-sh_sen-sh_sol)" if y == 2026 else f"={TC[y - 1]}{r}*(1+g_ao)"
        r += 1
        R["humsh"] = r; TH.cell(r, 1, "機器人柔性觸覺占合併營收")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['hum']}/({c}{R['harm']}+{c}{R['met']}+{c}{R['sol']}+{c}{R['ao']})"; TH[f"{c}{r}"].number_format = "0.0%"
        r += 1
        R["prsh"] = r; TH.cell(r, 1, "傳感器占合併營收")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['harm']}/({c}{R['harm']}+{c}{R['met']}+{c}{R['sol']}+{c}{R['ao']})"; TH[f"{c}{r}"].number_format = "0.0%"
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
    PL["A1"] = ("PL：官方產品分部（傳感器／智能儀表／智慧化綜合解決方案／其他／公用事業（漢威智源，2025 年出表））→ 合併營收 → 標準損益表 → FCFF。"
                "C＝FY2023 … E＝FY2025 為實績（分部為招股書持續經營口徑，公用事業為餘數；未取得之項目標「未取得」）；F＝FY2026（1–9 月實績＋第 4 季假設）… L＝FY2032。百萬元；中國會計準則（法定財報口徑，GAAP）。")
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
        row("ind", "傳感器：氣體等（非機器人；子列）", "百萬元", None, lambda y: f"=Thesis!{TC[y]}{th['ind']}")
        row("hum", "傳感器：機器人柔性觸覺（子列）", "百萬元", None, lambda y: f"=Thesis!{TC[y]}{th['hum']}")
        row("harm", "傳感器 營收", "百萬元", H(10), lambda y: f"=SUM({C(y)}{R['ind']}:{C(y)}{R['hum']})")
        row("met", "智能儀表 營收", "百萬元", H(8), lambda y: f"=Thesis!{TC[y]}{th['met']}")
        row("sol", "智慧化綜合解決方案 營收", "百萬元", H(9), lambda y: f"=Thesis!{TC[y]}{th['sol']}")
        row("ao", "其他 營收", "百萬元", H(11), lambda y: f"=Thesis!{TC[y]}{th['ao']}")
        row("utl", "公用事業 營收（漢威智源，2025 年出表）", "百萬元", H(12), lambda y: "=0")
        row("rev", "營收（合併）", "百萬元", H(4), lambda y: f"=SUM({C(y)}{R['harm']}:{C(y)}{R['utl']})")
        chkf = lambda y: f"=SUM({C(y)}{R['harm']}:{C(y)}{R['utl']})-{C(y)}{R['rev']}"
        row("chk", "檢查：分部合計 − 合併營收（應為 0）", "百萬元", lambda y: chkf(y) if y == 2025 else None, chkf)
        PL.cell(R["chk"], 1, "檢查：分部合計 − 合併營收（應為 0）" if s == "B" else f"檢查（情境 {s}）：分部合計 − 合併營收（應為 0）")
        row("chk2", "檢查：傳感器子列合計 − 分部（應為 0）", "百萬元", None, lambda y: f"={C(y)}{R['ind']}+{C(y)}{R['hum']}-Thesis!{TC[y]}{th['harm']}")
        row("yoy", "營收年增率", "%", lambda y: None if y == 2023 else f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1",
            lambda y: f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1", "0.0%")
        row("cogs", "營業成本", "百萬元", H(5), lambda y: f"={C(y)}{R['rev']}*(1-Thesis!{TC[y]}{th['gm']})")
        row("gp", "毛利", "百萬元", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}")
        row("gm", "毛利率", "%", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", "0.0%")
        row("ts", "稅金及附加", "百萬元", H(13), lambda y: f"={C(y)}{R['rev']}*ts_r")
        row("opex", "營業費用（銷售＋管理＋研發）", "百萬元", H(17), lambda y: f"={C(y)}{R['rev']}*Thesis!{TC[y]}{th['opex']}")
        row("othop", "其他營業損益（其他收益 − 減值等）", "百萬元", H(22), lambda y: "=oi_fy26" if y == 2026 else f"={C(y)}{R['rev']}*oi_r")
        row("op", "營業利益（核心，不含財務費用、投資收益與公允價值變動）", "百萬元", H(23), lambda y: f"={C(y)}{R['gp']}-{C(y)}{R['ts']}-{C(y)}{R['opex']}+{C(y)}{R['othop']}")
        row("opm", "營業利益率", "%", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", "0.0%")
        row("nonop", "其他收入淨額（業外：財務費用、投資收益、公允價值變動、營業外）", "百萬元", H(25), lambda y: "=cash_v*inv_y-debt_v*kd" + ("+nonop_one" if y == 2026 else ""))
        row("pbt", "稅前利益", "百萬元", H(26), lambda y: f"={C(y)}{R['op']}+{C(y)}{R['nonop']}")
        row("tax", "所得稅", "百萬元", H(27), lambda y: f"={C(y)}{R['pbt']}*tax_r")
        row("nit", "稅後淨利（含少數股東）", "百萬元", H(28), lambda y: f"={C(y)}{R['pbt']}-{C(y)}{R['tax']}")
        row("nci", "少數股東損益（FY2026＝稅後淨利 × 比例；其後持平於 FY2026 金額）", "百萬元", H(29), lambda y: f"={C(y)}{R['nit']}*nci_r" if y == 2026 else f"={COL[2026]}{R['nci']}")
        row("ni", "歸屬母公司淨利", "百萬元", H(30), lambda y: f"={C(y)}{R['nit']}-{C(y)}{R['nci']}")
        row("nim", "淨利率", "%", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", "0.0%")
        row("niy", "淨利年增率", "%", lambda y: None if y == 2023 else f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1",
            lambda y: f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1", "0.0%")
        row("sh", "股數（百萬股）", "百萬股", H(33), lambda y: "=sh_v/(1-h_iss)")
        row("eps", "EPS（元）", "元", H(31), lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['sh']}", "0.00")
        row("da", "折舊攤銷", "百萬元", H(34), lambda y: f"={C(y)}{R['rev']}*(da_base+(cx_r*da_ss-da_base)*{y - 2026}/6)")
        row("cx", "資本支出", "百萬元", H(35), lambda y: "=cx_fy26" if y == 2026 else f"={C(y)}{R['rev']}*cx_r")
        row("dnwc", "營運資金增加（FY2026 以 2025 年持續經營營收為基期）", "百萬元", None, lambda y: f"=nwc_r*({C(y)}{R['rev']}-(Hist!E4-Hist!E12))" if y == 2026 else f"=nwc_r*({C(y)}{R['rev']}-{COL[y - 1]}{R['rev']})")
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
        R["hcash"] = r; DC.cell(r, 1, "＋H 股發行現金（尾端事件；基準為零）"); DC[f"B{r}"] = "=sh_v*h_iss/(1-h_iss)*px*(1-h_disc)"; r += 1
        R["nc"] = r; DC.cell(r, 1, "淨現金與投資滾到評價日（現金與理財＋長期投資 − 有息負債＋Stub FCFF＋H 股發行）")
        DC[f"B{r}"] = f"=cash_v+ltinv_v*inv_k-debt_v+B{R['stub']}+B{R['hcash']}"; r += 1
        R["eq"] = r; DC.cell(r, 1, "股權價值（歸屬母公司）"); DC[f"B{r}"] = f"=B{R['ev']}-B{R['nciv']}+B{R['nc']}"; r += 1
        R["ps"] = r; DC.cell(r, 1, "每股價值（評價日，元）"); DC[f"B{r}"] = f"=MAX(0,B{R['eq']}/(sh_v/(1-h_iss)))"; r += 1
        R["dps"] = r; DC.cell(r, 1, "評價日→目標時點間股利（最近一次年度股利，FY2025）"); DC[f"B{r}"] = "=Hist!E32"; r += 1
        R["v12"] = r; DC.cell(r, 1, "推到目標時點（×（1＋ke）^t − 期間股利）"); DC[f"B{r}"] = f"=MAX(0,B{R['ps']}*(1+ke)^((tp_date-val_date)/365)-B{R['dps']})"; r += 2
        DR[s] = R
    for row_ in DC.iter_rows(min_row=4, max_row=r, min_col=2, max_col=7):
        for c in row_:
            if c.number_format == "General": c.number_format = "#,##0.00"
    DC.column_dimensions["A"].width = 76

    # ================= Comp =================
    CP["A1"] = ("Comp：同業前瞻 P/E。股價＝" + S_CLOSE + "（Verified）；前瞻 P/E 分母取各家在本專案既有個股模型所列的同口徑數字（工作單第四批補充第 4 點），"
                "＝原值 × 2026-11-20 收盤 ÷ 原報價（Derived，EPS 不變）。核心同業進中位數（力與觸覺感測、精密感測、工業自動化、人形零組件），少於 8 家不做迴歸；燃氣儀表與氣體感測同業在本專案無模型（未取得）；"
                "前瞻 P/E 逾 100 倍者（獲利基期過低）與無前瞻值者不進中位數。Comparable 取用年度 FY2028。")
    hdr(CP, 4, ["公司", "代號", "股價（2026-11-20）", "報價日", "前瞻 P/E 分母", "前瞻 P/E", "近 12 月 P/E（原報價日）", "5 年 β", "會計口徑", "進中位數", "說明", "原報價", "原報價日", "原前瞻 P/E", "標記與換算"])
    PEERS = [  # (公司, 代號, 11-20 收盤, 原報價, 原報價日, 原前瞻 P/E, 近 12 月 P/E, β, 口徑, 進中位數, 說明, 分母)
        ("柯力傳感", "603662.SS", 43.81, 49.05, "2026-09-18", 42.41, 45.83, 0.37, "中國會計準則", "是", "力與觸覺感測、工業物聯網；取 physical_ai/keli 模型 Comp 頁本公司列（stockanalysis 前瞻 P/E）", "資料商 NTM 共識 EPS（三季報前）"),
        ("Novanta", "NOVT", 101.99, 101.99, "2026-11-20", 25.4546038021534, None, 1.70, "美國公認會計準則（未查核）", "是", "精密感測與運動控制；取 physical_ai/novanta 模型 In 頁 pe_self（經 keli 模型，已換算至 2026-11-20）", "資料商 NTM 共識 EPS（11-13 頁面值換算）"),
        ("Keyence", "6861.T", 14025, 14025, "2026-11-20", 28.5525244299674, None, 1.02, "日本基準（未查核）", "是", "工廠自動化感測；取 physical_ai/keyence 模型 In 頁 pe_self（經 keli 模型）", "共識 FY2026 EPS（2027 年 3 月期）"),
        ("匯川技術", "300124.SZ", 52.66, 53.61, "2026-11-24", 22.84, None, 0.52, "中國會計準則", "是", "工業自動化；取 physical_ai/inovance 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS"),
        ("兆威機電", "003021.SZ", 76.83, 70.25, "2026-09-30", 59.70, 87.15, 0.44, "中國會計準則", "是", "靈巧手；取 physical_ai/zhaowei 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS（三季報前）"),
        ("雙環傳動", "002472.SZ", 35.45, 41.21, "2026-10-30", 22.32, 27.11, 0.52, "中國會計準則", "是", "精密減速器、人形關節；取 physical_ai/keli 模型 Comp 頁轉引之 shuanghuan 同口徑值", "資料商 NTM 共識 EPS"),
        ("拓普集團", "601689.SS", 48.11, 54.31, "2026-11-24", 29.56, None, 0.89, "中國會計準則", "是", "人形致動器；取 physical_ai/tuopu 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS"),
        ("奧比中光", "688322.SS", 85.09, 101.95, "2026-11-23", 125.09, 443.05, 0.80, "中國會計準則", "否", "機器人視覺感測；前瞻 P/E 逾 100 倍，不進中位數；取 physical_ai/orbbec 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS"),
        ("綠的諧波", "688017.SS", 230.80, 263.76, "2026-10-09", 225.96, 342.80, 0.79, "中國會計準則", "否", "諧波減速器；前瞻 P/E 逾 100 倍，不進中位數；取 physical_ai/leaderdrive 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS（三季報前）"),
        ("鳴志電器", "603728.SS", 44.52, 51.50, "2026-09-30", 124.10, 302.24, 0.62, "中國會計準則", "否", "空心杯馬達；前瞻 P/E 逾 100 倍，不進中位數；取 physical_ai/moons 模型 Comp 頁本公司列（經 keli 模型）", "資料商 NTM 共識 EPS（三季報前）"),
        ("漢威科技（本公司，對照）", "300007.SZ", 30.08, 30.08, "2026-11-20", None, 54.97, 0.66, "中國會計準則", "否", "本公司；只作對照；前瞻 P/E＝現價 ÷ 資料商共識 FY2027 EPS（資料商 NTM 前瞻 P/E 無；共識僅 1 家）", "資料商共識 FY2027 EPS（1 家）"),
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
                CP.cell(rr, 16, f"={px0}/{pe0}").number_format = "#,##0.00"; CP.cell(rr, 6, f"=C{rr}/P{rr}")
            else: CP.cell(rr, 6, f"=N{rr}*C{rr}/L{rr}")
        else: CP.cell(rr, 6, "未取得")
        if ttm is not None: CP.cell(rr, 7, ttm).font = BLUE
        CP.cell(rr, 8, bt).font = BLUE; CP.cell(rr, 9, acc); CP.cell(rr, 10, med); CP.cell(rr, 11, note)
        CP.cell(rr, 12, px0).font = BLUE; CP.cell(rr, 13, d0)
        if pe0 is not None: CP.cell(rr, 14, pe0).font = BLUE
        CP.cell(rr, 15, "股價 Verified（" + S_CLOSE + "）；前瞻 P/E Derived：＝原值 × 2026-11-20 收盤 ÷ 原報價（分母 EPS 不變）；原值 " + (S_CONS + "；近 12 月 P/E 與 β 取 " + S_SAP if rr == OWN else S_PEER))
    # 逾 100 倍不進中位數：用公式判斷，換價後自動更新（不靠文字標示）
    CP.cell(4, 17, "進中位數的倍數（逾 100 倍留空）").font = BOLD
    for rr in range(5, 15):
        CP.cell(rr, 17, f'=IF(F{rr}<=100,F{rr},"")').number_format = "0.0"
        CP.cell(rr, 10, f'=IF(F{rr}<=100,"是","否（逾 100 倍）")')
    CP.cell(17, 1, "核心同業前瞻 P/E 中位數"); CP["F17"] = "=MEDIAN(Q5:Q14)"
    CP.cell(18, 1, "本公司現價 ÷ 資料商共識 FY2027 EPS（分母：1 家，截至 2026-09-04）"); CP["F18"] = f"=F{OWN}"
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
    row1("gate_cover", "收支合計 ÷ 淨負債（情境 B；收支為負時表示缺口相對既有淨負債的倍數）", f"=B{VR['gate_b']}/(debt_v-cash_v-ltinv_v*inv_k)", "0.0%", "缺口須以借款或 H 股發行支應")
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
    rrow("FY2026 營收（三情境同）vs 2025 年持續經營營收 2,140", f"=PL!F{B_['rev']}", 2140, "招股書持續經營口徑（不含漢威智源）；同口徑年增約一成")
    rrow("FY2026 歸屬母公司淨利 vs 資料商共識 151", f"=PL!F{B_['ni']}", 151, "1 家（截至 2026-09-04，三季報前）；1–9 月已實現 86.4，共識隱含第 4 季約 65")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 資料商共識 180", f"=PL!G{B_['ni']}", 180, "券商預測為 Interested-party；國海 2025-10 首次覆蓋 2027 年 198")
    rrow("FY2027 EPS（情境 B）vs 資料商共識 EPS", f"=PL!G{B_['eps']}", "=cons_eps", "", "0.00")
    rrow("FY2026 毛利率 vs 2026 年 1–9 月實績", f"=PL!F{B_['gm']}", "=Q!F7", "FY2026 以 1–9 月與第 4 季（約同第 3 季 33.1%）推估", "0.0%")
    rrow("FY2026 第 4 季隱含營收 vs 2026Q3 實績", f"=PL!F{B_['rev']}-rev_9m", "=Q!E4", "第 4 季季節性高（2025Q4 711.5）")
    rrow("FY2026 隱含第 4 季歸屬母公司淨利 vs 2026Q3 實績", f"=PL!F{B_['ni']}-Q!F11", "=Q!E11", "模型 FY2026 淨利 − 1–9 月 86.4；2025 年第 4 季歸母淨利 74.0（含處分收益）")
    rrow("FY2026 核心營業利益率 vs FY2025 實績", f"=PL!F{B_['opm']}", f"=PL!E{B_['opm']}", "核心口徑：不含財務費用、投資收益與公允價值變動；FY2025 含公用事業與年底政府補助", "0.0%")
    rrow("FY2026 稅後淨利 vs 2025 年持續經營淨利 32.3", f"=PL!F{B_['nit']}", "=Hist!E37", "持續經營淨利為招股書口徑（國際財務報告準則）")
    rrow("FY2026 機器人柔性觸覺營收（百萬元）", f"=Thesis!E{tb['hum']}", None, "公司未揭露機器人觸覺營收（未找到）；本值為假設", "#,##0.0", False)
    rrow("FY2026 機器人柔性觸覺占合併營收", f"=Thesis!E{tb['humsh']}", None, "實體 AI 子列占營收比重（FY2026，模型值）", "0.0%", False)
    rrow("FY2030 機器人柔性觸覺占合併營收（情境 B）", f"=Thesis!I{tb['humsh']}", None, "", "0.0%", False)
    rrow("FY2026 傳感器占合併營收", f"=Thesis!E{tb['prsh']}", None, "傳感器分部（含氣體、壓力與柔性觸覺）占營收比重", "0.0%", False)
    rrow("FY2026 隱含金額份額（以線 6 基準校準）vs 情境 B 的 2030 年份額", f"=Thesis!E{tb['ush']}", "=fshare_B", "＝FY2026 機器人觸覺營收 ÷ 線 6 觸覺感測市場（人民幣）", "0.0%")
    rrow("FY2030 機器人柔性觸覺營收（情境 B）vs 線 6 基準觸覺市場（人民幣）", f"=Thesis!I{tb['hum']}", f"=Thesis!I{tb['lm']}", f"線 6 基準 2030 年觸覺市場 {LD['m'][(2030, 'B')][0]:,.1f} 百萬美元，{LD['hum_sh'][0]:.0%} 來自人形")
    rrow("線 6 觸覺感測 2026 單價（美元／片）", LD["p6"][1][0], None, f"線 6：{LD['p6'][1][1]}（低 {LD['p6'][0][0]:g}、高 {LD['p6'][2][0]:g}；年降 {LD['pd6'][1][0]:.0%}；Assumed，未取得實價）；本公司單價未找到", "#,##0", False)
    rr += 1
    RC.cell(rr, 1, "反解（整本重算二分搜尋；建置時計算，數值為快照）").font = BOLD; rr += 1
    hdr(RC, rr, ["反解目標", "解", "基準值", "", "說明"]); rr += 1
    if sens:
        for lab, v, b0, note in sens["solve"]:
            RC.cell(rr, 1, lab); RC.cell(rr, 2, v).number_format = "#,##0.00"; RC.cell(rr, 3, b0).number_format = "#,##0.00"; RC.cell(rr, 5, note); rr += 1
    RC.column_dimensions["A"].width = 70; RC.column_dimensions["E"].width = 90

    # ================= 對帳 =================
    DZ["A1"] = "對帳：本模型使用的「線層級」變數（與 physical_ai/lines/ 各線模型對帳；本模型讀線 v0.1 成品，不靜默改口徑）。智能儀表、氣體等傳感器、智慧化綜合解決方案等既有業務不讀線變數，為本模型自設，見 In 頁 gcore。"
    hdr(DZ, 3, ["變數名", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型是否一致"])
    m26 = LD["m"][(2026, "B")]; m30 = LD["m"][(2030, "B")]; m32 = LD["m"][(2032, "B")]
    ZR = [
        ("全球觸覺感測（指尖陣列）市場 FY2026–FY2032（A／B／C＝線高／基準／低）", "6 共用零組件", f"基準 {m26[0]:,.1f} → {m30[0]:,.1f}（2030）→ {m32[0]:,.1f}（× hu_k）；高 {LD['m'][(2030, 'A')][0]:,.1f}（2030）；低 0", "百萬美元", "五線歸因（全部來自人形）；線 6 下游取數頁未列，改讀計算頁鍵 TAC", f"{m26[1]} … {m32[1]}；A、C 見線取數頁", "Assumed", "Thesis 觸覺感測市場、機器人柔性觸覺營收", "一致（hu_k＝1）；建置時核對需求量 × 單價＝市場、2030 基準＝歸因列合計；高案 hu_k＝2 與 5 倍只列 Sens"),
        ("每台人形指尖觸覺片數（低／基準／高）", "6 共用零組件", "／".join(f"{v:g}" for v, _ in LD["q6"]), "片／台", "線 6 輸入頁（Assumed；目前多數機型未搭）", "；".join(src for _, src in LD["q6"]), "Assumed", "已含在線 6 市場內，本模型不另乘", "一致；線 6 低情境為 0 片，故情境 C 機器人觸覺營收 FY2027 起為零"),
        ("觸覺感測 2026 單價與年降", "6 共用零組件", f"{LD['p6'][1][0]:g} 美元（{LD['p6'][0][0]:g}–{LD['p6'][2][0]:g}）；年降 {LD['pd6'][1][0]:.0%}", "美元／片", "線 6 輸入頁（Assumed，未取得實價）", f"{LD['p6'][1][1]}；{LD['pd6'][1][1]}", "Assumed", "已含在線 6 市場內，本模型不另乘", "一致"),
        ("全球人形出貨 2026／2030", "4 人形", f"{LD['ship'][2026][0]:,.0f}／{LD['ship'][2030][0]:,.0f}", "台", "全球、含小型機", f"{LD['ship'][2026][1]}；{LD['ship'][2030][1]}", "Assumed", "未直接使用（經線 6 觸覺市場間接進入）", f"2030 年一致；2026 年線 6 用 {LD['l6ship26'][0]:g} 萬台（{LD['l6ship26'][1]}），與線 4 的 {LD['ship'][2026][0]:,.0f} 台不同，屬線模型待處理事項，不在本輪修改；線 6 的 2030 年觸覺市場 {LD['hum_sh'][0]:.0%} 來自人形（{LD['hum_sh'][1]}）"),
        ("漢威科技觸覺份額", "6 共用零組件", "未取得", "%", "線 6 份額頁無觸覺份額", f"{L6N} 份額頁", "Assumed", "fshare_*（Assumed，非讀值）", "線模型無本公司份額；本模型份額為自設，Recon 列出 2026 隱含值"),
        ("全身電子皮膚（非指尖）需求", "（無）", "未建模", "—", "線 6 只計指尖陣列；公司與卓益得發表全身電子皮膚", "—", "Assumed", "未進營收；上檔以 hu_k 高案與 5 倍案例代表", "線模型沒有對應變數（缺口）"),
        ("既有業務年增（智能儀表、氣體等傳感器、智慧化綜合解決方案）", "（無）", "A／B／C＝12%／7%／2%，傳感器另加 g_sen_x、解決方案另加 g_sol_x", "%／年", "本模型自設", "In 頁 gcore_A／B／C、g_sen_x、g_sol_x（Assumed）", "Assumed", "Thesis 各既有分部", "線模型沒有對應變數"),
    ]
    for i, z in enumerate(ZR):
        for j, v in enumerate(z): DZ.cell(4 + i, 1 + j, v)
    zr = 4 + len(ZR) + 1
    DZ.cell(zr, 1, "多角化揭露（第四批補充第 5 點）：實體 AI 相關分部＝傳感器分部內的「機器人柔性觸覺」子列（傳感器分部本身以氣體感測為主）").font = BOLD; zr += 1
    DZ.cell(zr, 1, "傳感器分部占合併營收（FY2025 持續經營／FY2026 情境 B）"); DZ.cell(zr, 3, f'=TEXT(Hist!E10/2140,"0.0%")&"／"&TEXT(Thesis!E{tb["prsh"]},"0.0%")'); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "實體 AI 分部遠不到一半：照建整家模型（第四批補充第 5 點）"); zr += 1
    DZ.cell(zr, 1, "實體 AI 分部（機器人柔性觸覺）占合併營收（FY2026，情境 B）"); DZ.cell(zr, 3, f'=TEXT(Thesis!E{tb["humsh"]},"0.0%")'); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "金額為假設；公司未揭露機器人觸覺營收"); zr += 1
    DZ.cell(zr, 1, "實體 AI 分部占合併營收（FY2030，情境 A／B／C）")
    DZ.cell(zr, 3, f'=TEXT(Thesis!I{THR["A"]["humsh"]},"0.0%")&"／"&TEXT(Thesis!I{tb["humsh"]},"0.0%")&"／"&TEXT(Thesis!I{THR["C"]["humsh"]},"0.0%")'); DZ.cell(zr, 7, "Derived"); zr += 1
    DZ.cell(zr, 1, "實體 AI 分部占加權目標價（＝1 − 機器人觸覺營收設為零時的加權目標價 ÷ 基準；建置快照）")
    DZ.cell(zr, 3, f"{sens['rob_val']:.1%}" if sens else "（建置時計算）"); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "見 Sens「機器人柔性觸覺營收為零」案例"); zr += 1
    DZ.cell(zr, 1, "評等主要由哪個分部決定"); DZ.cell(zr, 3, "既有業務（智能儀表為主，其次氣體等傳感器與智慧化綜合解決方案）的獲利與同業倍數"); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "機器人觸覺在合理區間內不改變評等，見 Sens 與 Recon 反解")
    DZ.column_dimensions["A"].width = 56; DZ.column_dimensions["C"].width = 40; DZ.column_dimensions["F"].width = 80; DZ.column_dimensions["I"].width = 70

    # ================= Risk =================
    RK["A1"] = "Risk：風險登錄（原則第 10 節第 10、19 條）。"
    hdr(RK, 3, ["風險", "是否建模", "理由", "觀察指標"])
    RISKS = [
        ("人形指尖觸覺搭載不普及或延後（多數機型未搭）", "是（情境 C＝線 6 低：0 片；hu_k）", f"線 6 的 2030 年觸覺市場 {LD['hum_sh'][0]:.0%} 來自人形，基準只有 {m30[0]:,.0f} 百萬美元", "各家靈巧手新機是否搭指尖觸覺"),
        ("觸覺份額落後（帕西尼等專業廠、整機廠自研）", "是（fshare_A／B／C、rob_rev26）", "公司未揭露機器人觸覺營收；僅稱小批量訂單", "年報分產品；客戶具名"),
        ("地下管網改造政策退潮、燃氣儀表需求放緩", "是（gcore_C、qtr4_g）", "約六成業務與地下管網相關", "季營收；智能儀表訂單"),
        ("應收帳款高、政府與公用事業客戶付款慢", "是（nwc_r；收支關卡）", "應收帳款占營收七至九成", "季報應收帳款與信用減值"),
        ("子公司虧損持續（少數股東損益為負）", "是（nci_r）", "2024 年、2026 年 1–9 月少數股東分擔虧損約 19–23 百萬元", "季報少數股東損益"),
        ("政府補助減少（其他收益）", "是（oi_r、oi_fy26）", "政府補助占淨利 23%–43%（招股書）；2026 年 1–9 月其他營業損益轉負", "年報其他收益明細"),
        ("H 股發行稀釋", "部分（h_iss 尾端 Sens，基準為零）", "已遞表、證監會接收備案；規模與價格未知", "港交所聆訊與招股價"),
        ("題材股價波動（電子皮膚、機器人概念）", "否", "2026-10 發布股票交易異常波動公告；2026-11-10～11-20 股價由 43.23 跌至 30.08", "成交量與換手率"),
        ("新產能（瀋陽、海南、馬來西亞）爬坡與折舊", "部分（cx_fy26、da 路徑、gmend_C）", "預計產能增加一倍", "季毛利率；在建工程轉固"),
    ]
    for i, k in enumerate(RISKS):
        for j, v in enumerate(k): RK.cell(4 + i, 1 + j, v)
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["D"].width = 60

    # ================= Sources =================
    SO["A1"] = "Sources：本模型引用的原始來源與資料商（含網址；HTML 展示層不放網址）。"
    for i, s_ in enumerate([S_PX, S_SINA, S_HK, S_H1, S_H125, S_EM, S_ZQ, S_CONS, S_SAP, S_PEER, S_RF, S_CRP,
                            f"線 4：{L4N}", f"線 6：{L6N}",
                            "physical_ai/map/profiles/300007.md（背景，數字已另行查證）"], 3):
        SO.cell(i, 1, s_)
    SO.column_dimensions["A"].width = 160

    # ================= README（xlsx 內）=================
    S = T
    v = lambda k: f"Val!B{VR[k]}"
    lines = [
        ('="漢威科技（300007.SZ）個股模型 ' + VER + '｜build_id "&Sens!D2&"｜資料截止日 2026-12-24｜成品日 2026-12-24｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")'),
        "命題：漢威科技的獲利來自智能儀表（燃氣表與管網監測）、氣體等傳感器與智慧化綜合解決方案；股價另含機器人柔性觸覺（電子皮膚）的選擇權。營收＝既有分部（年增自設）＋機器人柔性觸覺（共用零組件線模型的觸覺感測市場 × 本公司金額份額）；公用事業（漢威智源）2025 年已出表。",
        (f'="結論（條件式）：在 FY2026 以 1–9 月實績為錨、既有業務年增 "&{S("gcore_B","0%")}&"、線 6 基準觸覺感測市場（× "&{S("hu_k","0.0")}&"）、FY2026 機器人柔性觸覺營收 "&{S("rob_rev26","#,##0")}&" 百萬元、情境 B 的 2030 年金額份額 "&{S("fshare_B","0.0%")}&"、同業 P/E 未加溢價（相對倍數係數 "&{S("rel_k","0.00")}&"）的假設下，加權目標價約 "&{S(v("tp"),"#,##0.0")}&" 元，相對現價 "&{S("px","#,##0.00")}&" 元 "&{S(v("up"),"+0.0%;-0.0%")}&"，估值評等 "&{v("rating")}&"，投資建議 "&{v("rec")}&"。"'),
        (f'="DCF 目標價 "&{S(v("dcf_tp"),"#,##0.0")}&"、Comparable 目標價 "&{S(v("cmp_tp"),"#,##0.0")}&"（各半；同業前瞻 P/E 中位數 "&{S("pe_peer","0.0")}&" 倍 × FY2028 EPS）；WACC "&{S("wacc","0.00%")}&"、ke "&{S("ke","0.00%")}&"、g "&{S("g_tv","0.00%")}&"；情境 B 終值占 EV "&{S(f"Val!C{VR['tvs']}","0%")}&"；WACC 改為 9% 時加權目標價 "&{S(v("w9_tp"),"#,##0.0")}&" 元、評等 "&{v("w9_rt")}&"。"'),
        (f'="上檔空間歸因：DCF 貢獻 "&{S(v("att_d"),"+0.0%;-0.0%")}&"、未調整 Comparable 貢獻 "&{S(v("att_c"),"+0.0%;-0.0%")}&"、相對倍數調整貢獻 "&{S(v("att_r"),"+0.0%;-0.0%")}&"。本公司現價對資料商共識 FY2027 EPS 的倍數是同業中位數的 "&{S(v("relnow"),"0.00")}&" 倍；支持現價需要相對倍數係數 "&{S(v("relreq"),"0.00")}&"。"'),
        (f'="收支關卡：情境 B FY2026–FY2030 FCFF 扣股利合計 "&{S(v("gate_b"),"#,##0.0")}&" 百萬元，"&{v("gate_t")}&"；距最近級距邊界 "&{S(v("dist"),"0.0%")}&"。"'),
        "主要失效條件（可觀察）：一、年報或 H 股招股書單獨揭露機器人觸覺營收且達億元以上、客戶具名；二、主流人形機型量產版搭載指尖或全身觸覺；三、扣非淨利連續兩季年增逾五成且其他收益不靠補助；四、同業前瞻本益比重新定價（見敏感度的同業前瞻本益比案例）。",
        "方法：DCF（FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，WACC 折現，明確期到 FY2032，RONIC＝WACC；少數股東權益以帳面值扣除、有息負債以淨額扣除）50%＋同業前瞻 P/E × 模型 FY2028 EPS 50%；三情境 25／50／25。",
        "限制：機器人柔性觸覺的營收、單價與份額公司皆未揭露，以 Assumed 區間處理；年報與季報原文未直接讀取（分業務取自港股招股書的媒體轉錄，公用事業為餘數）；同業 P/E 由原報價日按 2026-11-20 收盤等比例換算（EPS 未更新）；實體 AI 分部占營收不到百分之一，評等由既有業務決定；不讀 Siliconomics／Tokenomics／Wattonomics。詳見 repo README.md。",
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
            subprocess.run(["pkill", "-f", "lo_hanwei"], check=False)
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
        ("情境 B 既有業務年增改為情境 A 值", "gcore_B", ivE["gcore_A"]),
        ("情境 B 既有業務年增改為情境 C 值", "gcore_B", ivE["gcore_C"]),
        ("情境 B 的 FY2030 毛利率改為情境 A 值", "gmend_B", ivE["gmend_A"]),
        ("情境 B 的 FY2030 毛利率改為情境 C 值", "gmend_B", ivE["gmend_C"]),
        ("觸覺感測市場為線 6 的 5 倍（全部情境）", "hu_k", 5.0),
        (WACC9, "wacc_adj", 0.09 - base["wacc"]),
    ]
    for drv, k, val in extra:
        specs.append(dict(drv=drv, set=f"{k}＝{val:.4g}", key=k, val=val, ov={k: val}))
    specs.append(dict(drv="機器人柔性觸覺營收為零（三情境；實體 AI 分部占估值比重用）", set="rob_rev26＝0、fshare_A＝fshare_B＝fshare_C＝0", key="rob_rev26 fshare_A fshare_B fshare_C", val=None,
                      ov={"rob_rev26": 0, "fshare_A": 0, "fshare_B": 0, "fshare_C": 0}))
    specs.append(dict(drv="情境權重全給 A", set="tp_wA＝1、tp_wB＝0、tp_wC＝0", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 1, "tp_wB": 0, "tp_wC": 0}))
    specs.append(dict(drv="情境權重全給 C", set="tp_wA＝0、tp_wB＝0、tp_wC＝1", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 0, "tp_wB": 0, "tp_wC": 1}))
    res = run_cases([s["ov"] for s in specs], meta, "sens")
    cases = []
    for s, r in zip(specs, res):
        cases.append(dict(drv=s["drv"], set=s["set"], key=s["key"], val=s["val"], tp=r["tp"], dcf=r["dcf"], rating=r["rating"]))
        print(f"  {s['drv'][:44]:44s} {r['tp']:9.1f} {r['tp'] / base['tp'] - 1:+.1%} {r['rating']}")
    rob0 = [c for c in cases if c["drv"].startswith("機器人柔性觸覺營收為零")][0]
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
        ("支持現價（目標價＝現價）所需的觸覺感測市場倍數（相對線 6，全部情境；情境 C 市場為零不受影響）", nf(s1), 1.0, "其他輸入不變；−1＝500 倍內無解" if not s1 else f"其他輸入不變；情境 B 的 2030 年全球觸覺感測市場相當於 {m30 * s1:,.0f} 百萬美元"),
        (f"評等升一級（上檔 {flip:+.0%}）所需的觸覺感測市場倍數", nf(s2), 1.0, "其他輸入不變；−1＝500 倍內無解" if not s2 else f"情境 B 的 2030 年全球觸覺感測市場相當於 {m30 * s2:,.0f} 百萬美元"),
        ("支持現價所需的情境 B 2030 年金額份額", nf(s3), ivE["fshare_B"], "其他輸入不變；−1＝份額 100% 仍無解"),
        ("支持現價所需的情境 B 既有業務年增", nf(s4), ivE["gcore_B"], "其他輸入不變；FY2027–FY2032 每年；−1＝年增 60% 仍無解"),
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
    segs = [("傳感器", "傳感器 營收", Hs["E10"].value, S_HK), ("智能儀表", "智能儀表 營收", Hs["E8"].value, S_HK),
            ("智慧化綜合解決方案", "智慧化綜合解決方案 營收", Hs["E9"].value, S_HK), ("其他", "其他 營收", Hs["E11"].value, "Derived：招股書持續經營營收 − 三大業務（" + S_HK + "）"),
            ("公用事業（漢威智源，2025 年出表）", "公用事業 營收（漢威智源，2025 年出表）", Hs["E12"].value, "Derived：A 股合併營收 − 招股書持續經營營收（" + S_SINA + "；" + S_HK + "）")]
    json.dump(dict(company="hanwei", ticker="300007.SZ", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=round(v, 2), unit="百萬元", source=src) for n, l, v, src in segs],
                   sublines=[dict(parent="傳感器", labels=["傳感器：氣體等（非機器人；子列）", "傳感器：機器人柔性觸覺（子列）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：傳感器子列合計 − 分部（應為 0）"],
                   note="官方分部＝港股招股書（持續經營口徑，經媒體轉錄）：智能儀表、智慧化綜合解決方案、傳感器；其他＝持續經營餘數；公用事業（漢威智源）＝A 股合併營收 − 持續經營營收（2025 年出表，FY2026 起為零）。A 股年報分產品原文未直接讀取。機器人柔性觸覺為傳感器分部內的命題子列（Assumed），合計＝傳感器分部。"),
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
    hum_val = [c for c in sens["cases"] if c["drv"] == "觸覺感測市場為線 6 的 5 倍（全部情境）"][0]
    q4 = PL[f'F{PR["rev"]}'].value - I['rev_9m']
    t = f"""# physical_ai/hanwei/ — 漢威科技（300007.SZ）個股模型 {VER}

<!-- 本檔由 build_hanwei.py 依成品重算值產生；數字不手寫（原則第 10 節第 51 條）。 -->

**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：機器人柔性觸覺（電子皮膚）的營收、單價與份額公司皆未揭露，人形搭載指尖觸覺尚未發生，相關輸入一律給區間並標 Assumed／未取得；結論只在證據邊界內成立。

**多角化揭露（先看這裡）：** 漢威以智能儀表（燃氣表、管網監測）為主業，傳感器分部（以氣體感測為主）FY2025 占持續經營營收 {Hs['E10'].value / 2140:.1%}。實體 AI 分部＝傳感器分部內的「機器人柔性觸覺」子列，占合併營收 FY2026 約 {TH[f'E{THB["humsh"]}'].value:.1%}（模型值，金額為假設），FY2030 情境 A／B／C 為 {sh30}，遠不到一半，故照建整家模型；占加權目標價約 {sens['rob_val']:.1%}（把機器人觸覺營收設為零時目標價的降幅）。**評等由既有業務（智能儀表為主，其次氣體等傳感器與智慧化綜合解決方案）的獲利與同業倍數決定**，不是由電子皮膚題材決定。

**未完成項目：** (1) A 股 2025 年報與 2026 年季報原文未直接讀取（合併報表取自資料商轉錄；分業務取自港股招股書的媒體轉錄，億元兩位小數）；(2) A 股年報分產品口徑未取得，公用事業（漢威智源）營收以「A 股合併 − 持續經營」推得，含會計準則差異；(3) 機器人柔性觸覺的營收、單價、客戶未找到；(4) 2025 年度利潤分配預案原文未找到（配息率以資料商每股股利推估）；(5) 2026 年 1–9 月資本支出、其他收益與減值明細未取得；(6) 賣方目標價未找到，資料商共識只有 1 家；(7) 獨立核對尚待主流程安排。

- 成品：`dist/{NAME}`（build_id `{sens['build_id']}`；LibreOffice 重算，0 錯誤值）；HTML 展示層 `dist/{NAME[:-5]}.html`（`gen_html_json.py` 產生 `html.json`，再以 `tools/company_html/build_company_html.py` 產生）
- 建置：`python3 physical_ai/hanwei/build_hanwei.py`（需要 soffice；整本重算敏感度與反解；結尾自動跑 in_layout、sens_coverage --require-keycol、model_governance、rating_gate --strict、zero_rows、cached_values、segment_check）；HTML：`python3 physical_ai/hanwei/gen_html_json.py && python3 tools/company_html/build_company_html.py physical_ai/hanwei`，再跑 `tools/company_html/check_company_html.py physical_ai/hanwei` 與 `tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`
- 日期：資料截止日 2026-12-24｜成品日 2026-12-24｜股價基準日 {I["px_date"].strftime("%Y-%m-%d") if hasattr(I["px_date"], "strftime") else I["px_date"]}（收盤 {I['px']:,.2f} 元，A 股）｜評價日 2026-12-31｜目標時點 {str(I['tp_date'])[:10]}
- 會計年度＝日曆年；單位百萬元人民幣；中國會計準則（法定財報口徑，GAAP）。深圳證券交易所創業板；H 股上市申請進行中。
- 具名儲存格掃描（`^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 {len(bad)} 個{('（' + '、'.join(bad) + '）') if bad else ''}。跨頁範圍公式一律寫成 `SUM(PL!F86:J86)` 形式（第四批補充第 7 點）。

## 結論（條件式）

在「FY2026 以 1–9 月實績為錨（第 4 季年增 {I['qtr4_g']:.0%}）、既有業務年增 {I['gcore_B']:.0%}、線 6 基準觸覺感測市場、FY2026 機器人柔性觸覺營收 {I['rob_rev26']:,.0f} 百萬元、情境 B 的 2030 年金額份額 {I['fshare_B']:.0%}、FY2030 毛利率 {I['gmend_B']:.1%}、同業 P/E 不加溢價（相對倍數係數 {I['rel_k']:.2f}）」的假設下：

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
| 終值占 EV（情境 B） | {g('tvs','C'):.0%}（超過 80%，標示） |
| 同業前瞻 P/E 中位數（逾 100 倍者不進；Comparable 取用年度 FY2028） | {I['pe_peer']:.1f} 倍 |
| 資料商共識 2027 年 EPS（只作對照） | {I['cons_eps']:.2f} 元（1 家，三季報前；賣方目標價未找到） |

上檔空間歸因：DCF 貢獻 {g('att_d'):+.1%}、未調整 Comparable 貢獻 {g('att_c'):+.1%}、相對倍數調整 {g('att_r'):+.1%}。本公司現價對資料商共識 FY2027 EPS 的倍數是核心同業中位數的 {g('relnow'):.2f} 倍；現價是模型情境 B FY2027 EPS 的 {g('pe_now'):.1f} 倍；要讓目標價＝現價，Comparable 的相對倍數係數須達 {g('relreq'):.2f}（升一級需 {fn(g('relflip'), '{:.2f}')}）。DCF 以 RONIC＝WACC（新投資無超額報酬），而高相對倍數隱含持續超額報酬，兩法對競爭優勢的隱含假設相反。

**讀法：** 2025 年漢威智源（公用事業）出表，報表營收 2026 年 1–9 月年減 7.1%，但剔除後上半年 +6.9%、第 3 季約 +18%；智能儀表受地下管網改造帶動（上半年 +28.8%）。獲利基期低：2025 年持續經營淨利只有 {Hs['E37'].value:,.1f} 百萬元，歸母淨利 {Hs['E30'].value:,.1f} 含處分收益；模型 FY2026 歸母淨利 {PL[f'F{PR["ni"]}'].value:,.1f}（隱含第 4 季營收 {q4:,.0f}）。情境 B 機器人柔性觸覺營收 {' → '.join(f"{TH[f'{c}{THB['hum']}'].value:,.0f}" for c in 'EFGHIJK')}（FY2026→FY2032，百萬元），占合併營收由 {TH[f'E{THB["humsh"]}'].value:.1%} 升到 {TH[f'K{THB["humsh"]}'].value:.1%}：線 6 基準 2030 年全球指尖觸覺市場只有 {LD['m'][(2030, 'B')][0]:,.1f} 百萬美元，即使觸覺市場放大 5 倍，加權目標價也只到 {hum_val['tp']:,.1f} 元。整本重算反解：其他輸入不變時，{('**觸覺市場放大到線 6 的 500 倍仍不足以支持現價**' if sol[0][1] == -1 else f'**支持現價需要觸覺市場達線 6 的 {sol[0][1]:,.1f} 倍**（{sol[0][3]}）')}；只放大份額時，{('情境 B 2030 年份額達 100% 仍不足以支持現價' if sol[2][1] == -1 else f'需要情境 B 2030 年金額份額 {sol[2][1]:.0%}')}；只靠既有業務時，{('年增 60% 仍無解' if sol[3][1] == -1 else f'需要情境 B 既有業務每年成長 {sol[3][1]:.1%}')}；只靠同業倍數時，{('2,000 倍內無解' if sol[4][1] == -1 else f'需要同業前瞻 P/E 中位數 {sol[4][1]:,.0f} 倍')}。結論主要建立在 Derived（同業倍數、費用與稅率的歷史比例）與 Assumed（既有業務年增、毛利率終點、機器人份額）輸入上；歷史財務為 Verified。

**評等穩健性（高不確定性原則第三節第 3 項）：** 上檔空間 {g('up'):+.1%} 距「{nb[1]}／{nb[2]}」邊界（{nb[0]:+.0%}）{g('dist'):.1%}；單一輸入取區間兩端的 {len(single)} 個案例中有 {len(flips)} 個改變評等（出現的評等：{'、'.join(sorted(set(c['rating'] for c in single)))}），判定為{robust}。單一輸入案例的上檔空間四分位距約 {q(0.25):+.0%}～{q(0.75):+.0%}；落在「{nb[1]}」「{nb[2]}」兩級以外的單一輸入案例：{far_txt}。方向（目標價低於現價）在全部單一輸入案例下不變；「強力放空」與「放空」在輸入區間內分不出來。

## 命題

1. **營收結構：** 招股書持續經營口徑 2025 年智能儀表 {Hs['E8'].value:,.0f} 百萬元（占持續經營 {Hs['E8'].value / 2140:.0%}）、智慧化綜合解決方案 {Hs['E9'].value:,.0f}、傳感器 {Hs['E10'].value:,.0f}、其他 {Hs['E11'].value:,.0f}；公用事業（漢威智源）{Hs['E12'].value:,.0f} 於 2025 年出表，FY2026 起為零。機器人柔性觸覺屬傳感器分部，公司只稱獲小批量訂單，未揭露金額。
2. **量與份額：** 機器人柔性觸覺營收＝線 6 全球觸覺感測（人形指尖陣列）市場（換成人民幣）× 本公司金額份額；2026 年隱含份額 {TH[f'E{THB["ush"]}'].value:.1%}（以線 6 基準校準），情境 A／B／C 到 2030 年 {I['fshare_A']:.0%}／{I['fshare_B']:.0%}／{I['fshare_C']:.0%}；線 6 低情境每台 0 片，情境 C 自 FY2027 起為零。
3. **既有業務與獲利：** 既有業務年增 A／B／C＝{I['gcore_A']:.0%}／{I['gcore_B']:.0%}／{I['gcore_C']:.0%}（傳感器另加 {I['g_sen_x']:.0%}、解決方案 {I['g_sol_x']:+.0%}）；FY2030 毛利率 {I['gmend_A']:.1%}／{I['gmend_B']:.1%}／{I['gmend_C']:.1%}；少數股東持續分擔子公司虧損（FY2026 {I['nci_r']:.0%}，其後持平金額）。

情境 B：營收 {ser('rev', '{:,.0f}')}；毛利率 {ser('gm', '{:.1%}')}；EPS {ser('eps', '{:.2f}')} 元（FY2026→FY2032）。

## 主要假設與可證偽指標（原則第 10 節第 20 條）

| 承重假設 | 基準（A／B／C 或區間） | 標記 | 可觀察指標 |
|---|---|---|---|
| 同業前瞻 P/E | 中位數 {I['pe_peer']:.1f} 倍（最低 {pe[0]:.1f}、最高 {pe[1]:.1f}） | Derived | 同一估值日重抓 |
| 既有業務年增 | {I['gcore_A']:.0%}／{I['gcore_B']:.0%}／{I['gcore_C']:.0%} | Assumed | 季營收（剔除漢威智源）；智能儀表訂單 |
| FY2030 毛利率 | {I['gmend_A']:.1%}／{I['gmend_B']:.1%}／{I['gmend_C']:.1%} | Derived（分部毛利率 × 組合） | 季毛利率（2026 年 1–9 月 36.1%） |
| 其他營業損益（政府補助等）÷ 營收 | {I['oi_r']:.1%}（0.5–3.8%） | Derived | 年報其他收益與信用減值 |
| FY2030 銷售＋管理＋研發費用率 | {I['opex_end']:.0%}（24.5–30%） | Assumed（依公司單季費用推估） | 單季三項費用是否停在 1.5–1.6 億元 |
| 營運資金增加 ÷ 營收增量 | {I['nwc_r']:.0%}（30–80%） | Assumed | 季報應收帳款 |
| 2030 年觸覺金額份額 | {I['fshare_A']:.0%}／{I['fshare_B']:.0%}／{I['fshare_C']:.0%} | Assumed | 年報或 H 股招股書分產品；客戶具名 |
| FY2026 機器人柔性觸覺營收 | {I['rob_rev26']:,.0f} 百萬元（3–30） | Assumed | 是否揭露機器人營收 |
| 觸覺感測市場（線 6） | 線 6 高／基準／低；× hu_k {I['hu_k']:.0f}（高案 2） | Assumed（線 6） | 人形量產機型是否搭指尖觸覺 |

## 敏感度（整本重算，前 10 大）

| 案例 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | `{c['key']}` | {c['tp']:,.1f} | {c['tp'] / sens['base_tp'] - 1:+.1%} | {c['dcf']:,.1f} | {c['rating']} |" for c in top) + f"""

完整案例見 xlsx Sens 頁（每個 In 頁有低／高區間的鍵都有案例；另有情境 B 改 A／C 值、觸覺市場 5 倍、機器人營收為零、WACC 改為 9%、情境權重案例）。全部案例出現的評等：{'、'.join(ratings)}。**翻轉評等所需的變動**：升一級需加權目標價達 {fn(up_b)} 元（現價 {I['px']:,.2f}）；見 Recon 反解與相對倍數係數。**WACC 改為 9%**：加權目標價 {w9['tp']:,.1f} 元（DCF {w9['dcf']:,.1f}），評等{w9['rating']}。

## 反解（Recon 頁）

""" + "\n".join(f"- {a}：{fn(b, '{:,.2f}')}（基準 {fn(c0, '{:,.2f}')}）；{d}" for a, b, c0, d in sol) + f"""

## 限制與「分不出來／沒找到」

- **分不出來（資料性質）：** 機器人柔性觸覺的營收與份額公司未揭露；線 6 只計人形指尖陣列，公司另有全身電子皮膚與非機器人用柔性感測，口徑無法對齊；人形是否搭載指尖觸覺屬未發生事件，線 6 低情境為 0 片。
- **沒找到（工作未完）：** 見開頭未完成項目；另有觸覺產品單價、產能、具名機器人客戶、H 股發行規模。
- **線模型不一致：** 線 6 下游取數頁未列觸覺感測，本模型改讀線 6 計算頁（已核對需求量 × 單價＝市場、2030 基準＝歸因列合計）；線 6 的 2026 年人形出貨（5 萬台）與線 4（{LD['ship'][2026][0]:,.0f} 台）不同，屬線模型待處理事項；見 xlsx「對帳」頁。
- **公用事業出表：** 漢威智源 2025 年出表，2025 年第 4 季投資收益約 81 百萬元推定為處分收益（公告原文未直接讀取）；FY2026 營運資金增加以 2025 年持續經營營收為基期，避免把出表當成營運資金回收。
- **少數股東：** 以 2026-09-30 帳面值 {I['nci_bk']:,.2f} 百萬元扣除（本專案口徑）；損益表上少數股東分擔虧損，FY2027 起持平於 FY2026 金額。
- **WACC：** 負債只計有息借款與租賃負債 {I['debt_v']:,.1f} 百萬元（長期應付款不計）；β＝本公司（0.66，資料商）與同業中位數兩來源 Blume 調整後中位數；WACC {g('wacc'):.2%} 低，主因中國 rf 1.61%，WACC 改為 9% 的結果見上。
- **同業倍數：** 7 家進中位數（柯力傳感、Novanta、Keyence、匯川、兆威、雙環、拓普），分母取各家既有個股模型所列同口徑數字（多數經 physical_ai/keli 模型轉引），原報價日 2026-09-18～11-24，依 2026-11-20 收盤等比例換算（EPS 未更新）；奧比中光、綠的諧波、鳴志電器前瞻 P/E 逾 100 倍不進中位數；燃氣儀表與氣體感測同業本專案無模型（未取得）；少於 8 家不做迴歸。Comparable 取用年度 FY2028（預設）。本公司倍數以資料商共識 FY2027 EPS 計（1 家），與同業 NTM 口徑不同。
- **H 股：** 發行規模與價格未知，基準不計股數與現金；尾端案例 `h_iss` 見 Sens。
- **rf 逾期：** 中國 10 年期國債 1.61% 為 2026-11-05 值（跨模型一致）。
- **協調檔：** 實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics；相關條文不適用。
- **獨立核對：** 依專案規則，交付判讀的數字應由未參與製作的代理獨立核對；本輪未安排。

## 資料來源

見 xlsx Sources 頁（資料商財務報表頁、港股招股書媒體轉錄、半年報摘要、資料商盈利預測、線 4／6 成品、本專案既有個股模型）。

## 版本紀錄

- v0.3（2026-12-31）：依外部稽核修正，營運假設未改。淨現金補計大額存單 134.7 百萬元、其他權益投資 95.9，扣受限資金 20.2 與長期應付款 82.7；目標時點前股利改用公司公告的每股 0.05 元；美元兌人民幣接上每週換價；共用零組件線改讀 v0.3，2032 年觸覺感測市場基準由 181.0 降到 123.6 百萬美元。前版加權目標價 14.7；本版 {g('tp'):,.1f}，上檔空間 {g('up'):+.1%}，{g('rating')}。
- v0.2（2026-12-24）：長期費用率與毛利率改以公司自己的數字為依據。(1) FY2026 毛利率 35.5% → 35.1%：第 4 季改等於第 3 季實績 33.1%（前版說明寫「約同第 3 季」，數值卻隱含 34.3%；2025 年第 4 季為 31.8%）。(2) FY2030 毛利率三情境維持 37／35.5／32%，依據改為分部毛利率 × 情境 B 的 2030 年營收組合：用 2025 年分部毛利率是 34.6%，用 2026 年上半年是 37.2%；保守值接近 2025 年第 4 季實績。(3) FY2030 費用率維持 27%，依據改為單季費用：2026 年三季分別 150.9、152.1、157.6 百萬元，營收增加而費用幾乎不動，但 2023–2025 年報表費用增 14%、營收只增 5.5%；基準取費用成長約為營收成長的四分之三；區間由 25–29% 放寬為 24.5–30%。(4) 其他營業損益高案由 3.5% 改為 3.8%（2025 年實績）。(5) Novanta 與 Keyence 的同業倍數改用固定的隱含 EPS 計算：前版每週換價時連原報價一起改寫，倍數停在 11 月 20 日，股價上漲沒有反映；同業中位數 28.0 → 31.8 倍。加權目標價 14.7，上檔空間 -60.1%，強力放空。(6) 同業法的盈餘年度由 FY2027 改為 FY2028：目標價是 2027 年 12 月的價格，屆時的未來 12 個月約等於 FY2028，與 DCF 推到同一時點；用 FY2027 時加權目標價是 13.6 元。逾 100 倍不進中位數改由公式判斷。
- v0.1（2026-11-29）：首版。現價 30.08（2026-11-20 收盤；其後每週換價，改版前為 2026-12-23 的 37.75）；改版前加權目標價 13.0；強力放空。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(t)


if __name__ == "__main__":
    main()

