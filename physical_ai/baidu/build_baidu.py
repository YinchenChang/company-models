# 百度 Baidu（BIDU，Nasdaq ADS；港股 9888.HK）個股模型 v0.4 — AI實體應用 Project（線 1 Robotaxi；大型集團分部估值）
# 用法：python3 physical_ai/baidu/build_baidu.py            → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、segments.json、sens.json，並跑核對
#       python3 physical_ai/baidu/build_baidu.py --raw OUT  → 只寫一本（讀環境變數 BAIDU_OVERRIDE 的 JSON 覆寫 In 頁基準值）
# 會計年度＝曆年（12 月決算，US GAAP，報表幣別人民幣）。金額：百萬人民幣（RMB m）；股數：百萬股（普通股；1 ADS＝8 股）；目標價：美元／ADS。
# 結構：README、In、Hist、Q、PL（三情境：Apollo Go 命題模組 → 百度通用業務三條子列 → 兩個官方分部 → 標準損益 → 現金流）、DCF（Apollo Go 分部 DCF）、
#       Val（分部加總：本業倍數＋愛奇藝倍數＋Apollo Go DCF＋長期投資＋淨現金 − 少數股東權益 − 控股折價）、Recon、Sens、對帳、Risk、Sources。
# 線層級變數一律讀線 1a 最新版 physical_ai/lines/robotaxi/dist/20261226_Robotaxi單位經濟_v0.3.xlsx（「下游取數」頁；車價、壽命里程、付費占比讀「成本輸入」頁，對帳頁註明）。
import sys, os, json, subprocess, shutil, hashlib, tempfile
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.4"
DATE = "20261230"
NAME = f"{DATE}_百度個股模型_{VER}.xlsx"
LINE_REL = "physical_ai/lines/robotaxi/dist/20261226_Robotaxi單位經濟_v0.3.xlsx"
LINE = os.path.join(ROOT, LINE_REL)
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2036)); COL = {y: "CDEFGHIJKLMNO"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … O＝FY2035
FC = [y for y in YRS if y >= 2027]                                                       # Apollo Go DCF 明確期 FY2027–FY2035

# ---------------- 出處 ----------------
Q326 = "公司 6-K 附件 99.1：2026 年第三季未經審計財務報告（2026-11-16）https://www.sec.gov/Archives/edgar/data/1329099/000119312526462286/d767848dex991.htm"
Q226 = "公司新聞稿：2026 年第二季財務報告（2026-08-18）https://baidu.gcs-web.com/news-releases/news-release-details/baidu-announces-second-quarter-2026-results"
Q425 = "公司新聞稿：2025 年第四季及全年財務報告（2026-02）https://baidu.gcs-web.com/news-releases/news-release-details/baidu-announces-fourth-quarter-and-fiscal-year-2025-results"
Q424 = "公司新聞稿：2024 年第四季及全年財務報告（2025-02；FY2023 比較欄）https://baidu.gcs-web.com/news-releases/news-release-details/baidu-announces-fourth-quarter-and-fiscal-year-2024-results"
SRC36 = "36Kr Japan 2026-11（引第三季財報：Q3 自駕行駛約 3,400 萬公里、2026-10 底累計逾 3.9 億公里、30 城）https://36kr.jp/504780/"
SA = "stockanalysis.com BIDU 統計頁（資料商；頁面 2026-12-06，報價日 2026-12-04）https://stockanalysis.com/stocks/bidu/statistics/"
SW = "Simply Wall St BIDU 頁（資料商；資料日 2026-12-02）https://simplywall.st/stocks/us/media/nasdaq-bidu/baidu.md"
SWIQ = "Simply Wall St 愛奇藝持股頁（資料商；資料日 2026-12-04）https://simplywall.st/stocks/us/media/nasdaq-iq/iqiyi/ownership"
CITI = "老虎證券轉載花旗報告（2026-06-29；中國網路股一年前瞻 P/E 與扣現金 P/E）https://www.itiger.com/news/1106754947"
YCL = "Yahoo Finance 日線（physical_ai/data/closes2_20261109_20261120.csv）"
UST = "美國 10 年期公債殖利率 5.00%（2026-10-23；與 physical_ai/tesla、pony 同一取值，跨模型一致）"
KLX = "昆崙芯估值：路透 2025-12-05（最近一輪私募 210 億元；經昆崙芯 IPO 摘要 2026-11-23 轉述 https://quantlogix.ai/quantlogix-ipo-brief-kunlunxin-2026-11-23）；南華早報 2026-05-08（目標至少 1,000 億元）https://www.scmp.com/tech/tech-trends/article/3352891/baidu-chip-unit-kunlunxin-eyes-us146b-valuation-hong-kong-ipo-sources"
Q326P = "公司新聞稿：2026 年第三季財務報告（2026-11-16）https://ir.baidu.com/node/14996/pdf"
PEERX = "本庫 software_ai/tencent、alibaba、kuaishou、pdd 模型（2026-12-23 收盤）：EV＝市值＋有息負債＋少數股東（含贖回負債）− 類現金 − 投資（依各模型計入比例），÷ 情境 B 2027 曆年營業利益"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或演算法）"
MD = "媒體轉述公司說法（立場：轉述發行公司）"
LN = f"線 1a 成品 {LINE_REL}"

# ---------------- 讀線模型 ----------------
LW = openpyxl.load_workbook(LINE, data_only=True)
_DS = LW["下游取數"]
DSR = {_DS.cell(r, 1).value: r for r in range(2, _DS.max_row + 1) if _DS.cell(r, 1).value}
def lv(i, col="D"):
    r = DSR[i]; v = _DS[f"{col}{r}"].value
    return v, f"下游取數!{col}{r}"
_CI = LW["成本輸入"]
CIR = {_CI.cell(r, 1).value: r for r in range(1, _CI.max_row + 1) if _CI.cell(r, 1).value}
CIY = {2026: "F", 2028: "I", 2030: "L", 2032: "O"}     # 基準欄
def cv(i, y, cols=CIY):
    r = CIR[i]; return _CI[f"{cols[y]}{r}"].value, f"成本輸入!{cols[y]}{r}"
ANC = (2026, 2028, 2030, 2032)
def ratio_avg(i, a, b):
    return sum(lv(f"{i}_{y}", a)[0] / lv(f"{i}_{y}", b)[0] for y in ANC) / len(ANC)

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 錨點（前三季實績＋第四季假設）")
inp("oms_q4", "FY2026 第四季線上行銷營收", "RMB m", None, 11500, None, "Assumed", "Q3'26 11.9、Q2'26 13.1、Q1'26 12.6（十億元；" + Q326 + "）；第四季延續下滑", "第四季整體誤差見 g_anc")
inp("oth_q4", "FY2026 第四季其他營收（AI 雲、AI 應用、Apollo Go 等）", "RMB m", None, 13500, None, "Assumed", "Q3'26 13.1、Q2'26 12.1、Q1'26 13.4（十億元；" + Q326 + "）", "AI 雲基礎設施 Q3'26 8.2（年增 94%）")
inp("iq_q4", "FY2026 第四季愛奇藝營收", "RMB m", None, 6000, None, "Assumed", "Q3'26 6,007、Q2'26 6,287（" + Q326 + "）", "")
inp("g_anc", "FY2026 第四季營收相對錨點（各分部同比例）", "%", -0.05, 0.0, 0.05, "Assumed", "基準＝上列第四季假設", "±5%：第四季為唯一未實現的一季（約占全年 26%）")
inp("gm_fy26", "FY2026 毛利率（前三季實績）", "%", None, "=1-58579/94207", None, "Derived", "前三季營業成本 58,579 ÷ 營收 94,207（三季新聞稿相加）", "FY2025 43.9%；預測期持平（只影響成本拆分，不影響營業利益）")
inp("gbm_fy26", "FY2026 百度通用業務營業利益率（前三季實績）", "%", None, "=7217/76157", None, "Derived", "通用業務營業利益 3,416＋3,131＋670 ÷ 營收 26,001＋25,183＋24,973（" + Q226 + "；" + Q326 + "）", "Q3'26 單季 2.7%")
inp("iqm_fy26", "FY2026 愛奇藝營業利益率（前三季實績）", "%", None, "=-375/18520", None, "Derived", "愛奇藝營業利益 −228−105−42 ÷ 營收 6,226＋6,287＋6,007", "")
inp("tx_fy26", "FY2026 有效稅率（前三季實績）", "%", None, "=1955/8822", None, "Derived", "所得稅 528＋1,000＋427 ÷ 稅前 3,819＋3,208＋1,795", "")
inp("non_q4", "FY2026 第四季業外收支", "RMB m", None, 600, None, "Assumed", "前三季 626、184、1,169（含匯兌損失 −989、−1,160、−1,071）", "匯兌不可預測，取前三季平均附近")
inp("cx_q4", "FY2026 第四季資本支出", "RMB m", 5000, 8000, 11000, "Assumed", "Q1'26 5,916、Q2'26 11,390、Q3'26 7,349（新聞稿）", "AI 雲 GPU 投資；晶片供應受限")
inp("sh_fy26", "FY2026 稀釋加權股數", "百萬股", None, "=(2764+2755+2743)/3", None, "Derived", "Q1'26 2,764、Q2'26 2,755、Q3'26 2,743 平均（" + Q226 + "；" + Q326 + "）", "")

sec("B. 命題模組：Apollo Go（等效車隊 × 每英里經濟；讀線 1a 中國營運商＝百度／小馬平均）")
inp("ak_fy26", "FY2026 Apollo Go 自駕行駛里程", "百萬公里", 110, 130, 145, "Derived", "累計 3 億公里（2026-02，" + Q425 + "）→ 3.5 億（2026-08，" + Q226 + "）→ 3.9 億（2026-10 底，" + SRC36 + "）：約每月 1,100 萬公里 × 12", "公司未揭露 Apollo Go 營收、車隊與每趟價格（未找到）")
inp("ak_q3", "Q3'26 自駕行駛里程", "百萬公里", None, 34, None, "Interested-party", SRC36, "公司在財報說明的營運數字", MD)
v_paid, r_paid = cv("CN_PAID", 2026)
inp("paid_fy26", "付費英里占總行駛英里（線 2026 基準）", "%", None, v_paid, None, "Assumed", f"{LN} {r_paid}（不在下游取數頁）", "自駕行駛里程含空駛；以線的付費占比換算付費英里")
for y in ANC:
    v, ref = lv(f"RT_PMD_CN_{y}"); lo, rlo = lv(f"RT_PMD_CN_{y}", "C"); hi, rhi = lv(f"RT_PMD_CN_{y}", "E")
    inp(f"pmd_fy{y % 100}", f"每車每日付費英里 {y}（線基準）", "英里/日", None, v, None, "Assumed", f"{LN} {ref}（線標 Assumed，承重）", f"線低成本／高成本欄 {lo}／{hi}；奇數年取相鄰錨點平均，FY2033 起持平")
for y in ANC:
    v, ref = lv(f"RT_OPPRICE_CN_{y}"); lo, rlo = lv(f"RT_OPPRICE_CN_{y}", "C"); hi, rhi = lv(f"RT_OPPRICE_CN_{y}", "E")
    inp(f"prc_fy{y % 100}", f"每付費英里價格 {y}（線基準）", "US$/英里", None, v, None, "Assumed", f"{LN} {ref}（線標 Assumed）", f"線低價／高價欄 {lo}／{hi}；奇數年平均，FY2033 起持平")
for y in range(2026, 2033):
    v, ref = lv(f"RT_OPEX_CN_{y}"); lo, _ = lv(f"RT_OPEX_CN_{y}", "C"); hi, _ = lv(f"RT_OPEX_CN_{y}", "E")
    inp(f"opx_fy{y % 100}", f"每付費英里單位營運成本 {y}（線基準，不含研發、平台）", "US$/英里", None, v, None, "Derived", f"{LN} {ref}（線成本堆疊第 1–8 項）", f"線低／高成本 {lo:.3f}／{hi:.3f}；FY2033 起持平")
for y in ANC:
    v, ref = cv("CN_VEH", y)
    inp(f"vehc_fy{y % 100}", f"單車取得成本 {y}（線基準，含自駕套件）", "US$/台", None, v, None, "Interested-party", f"線 1a 成本輸入頁 {ref}（不在下游取數頁）", "RT6 單車 204,600 元（2024-07，經線 1a）", "營運商與媒體（立場：降本敘事）")
inp("fx_ln", "線 1a 人民幣換美元匯率（把線的美元價格與車價換回人民幣）", "RMB/US$", None, 7.2, None, "Derived", f"{LN} 每英里價格頁 A14：「匯率 7.2」", "與現價日匯率（fx）不同；只用於還原線的人民幣口徑")
v_life, r_life = cv("CN_LIFE", 2026)
inp("veh_life", "車輛經濟壽命（年）", "年", 4, f"={v_life}/(pmd_fy26/paid_fy26*365)", 7, "Derived", f"＝線壽命里程 {v_life:,}（{r_life}）÷（每車日付費英里 ÷ 付費占比 × 365）", "低 4、高 7（Assumed）；只用於汰換車輛的資本支出")
inp("fl_fy26", "FY2026 期末等效車隊（Q3'26 行駛里程年化換算）", "台", None, "=ak_q3*4/1.609344*paid_fy26*1000000/(pmd_fy26*365)", None, "Derived",
    "＝Q3'26 行駛里程 × 4 ÷ 1.609344 × 付費占比 ÷（每車日付費英里 × 365）", "等效車隊＝以線稼動率換算的車數，不是公司揭露的車隊（未找到）")
for s, v, lo, hi, note in (("A", 1.0, None, None, "樂觀：中國 30 城擴張＋杜拜、阿布達比、香港、歐洲（Uber、Lyft）落地"),
                           ("B", 0.6, 0.3, 1.0, "基準：Q3'26 深圳全無人單量季增約 170%，但全市行駛里程月增約 1,100 萬公里、成長平緩"),
                           ("C", 0.3, None, None, "保守：法規、事故停運、價格戰")):
    inp(f"fgn_{s}", f"情境 {s}：等效車隊年增 FY2027", "%", lo, v, hi, "Assumed", note, "公司未給車隊目標（未找到）")
for s, v, lo, hi in (("A", 0.6, None, None), ("B", 0.4, 0.15, 0.6), ("C", 0.15, None, None)):
    inp(f"fg_{s}", f"情境 {s}：等效車隊年增 FY2028–FY2030", "%/年", lo, v, hi, "Assumed", "可證偽：公司季度行駛里程、城市數、海外台數", "")
for s, v, lo, hi in (("A", 0.3, None, None), ("B", 0.2, 0.08, 0.3), ("C", 0.08, None, None)):
    inp(f"fglt_{s}", f"情境 {s}：等效車隊年增 FY2031–FY2035", "%/年", lo, v, hi, "Assumed", "長期擴張", "")
um_a = ratio_avg("RT_PMD_CN", "C", "D"); um_c = ratio_avg("RT_PMD_CN", "E", "D")
for s, v, lo, hi, tag, note in (("A", round(um_a, 4), None, None, "Derived", "線低成本欄（高稼動）÷ 基準欄，四個錨點平均"),
                                ("B", 1.0, round(um_c, 4), round(um_a, 4), "Assumed", "基準＝線基準；低／高＝線高成本欄／低成本欄 ÷ 基準"),
                                ("C", round(um_c, 4), None, None, "Derived", "線高成本欄（低稼動）÷ 基準欄，四個錨點平均")):
    inp(f"um_{s}", f"情境 {s}：稼動率乘數（× 線每車每日付費英里）", "x", lo, v, hi, tag, note, "FY2027 起；FY2026 等效車隊由里程換算，不受乘數影響")
pm_lo = ratio_avg("RT_OPPRICE_CN", "C", "D"); pm_hi = ratio_avg("RT_OPPRICE_CN", "E", "D")
for s, v, lo, hi, tag, note in (("A", 1.0, None, None, "Assumed", "樂觀：價格照線基準"),
                                ("B", 1.0, round(pm_lo, 4), round(pm_hi, 4), "Assumed", "基準＝線基準；低／高＝線低價欄／高價欄 ÷ 基準"),
                                ("C", 0.85, None, None, "Assumed", "保守：價格戰（線低價欄約 0.71 倍與基準的中間）")):
    inp(f"pm_{s}", f"情境 {s}：價格乘數（× 線每英里價格）", "x", lo, v, hi, tag, note, "武漢約 5 公里 7.5 元（線 1a 每英里價格頁 A14）")
for s, v, lo, hi, note in (("A", 0.75, None, None, "樂觀：遠端監看比與保險降幅快於線基準"),
                           ("B", 1.0, 0.75, 1.4, "基準＝線基準；低 0.75、高 1.4（Assumed）"),
                           ("C", 1.4, None, None, "保守：成本下降慢於線基準")):
    inp(f"om_{s}", f"情境 {s}：營運成本乘數（× 線每英里單位營運成本）", "x", lo, v, hi, "Assumed", note, "可證偽：遠端監看比、保險費率揭露")
inp("ap_rd", "Apollo Go 研發與營運支援分攤（FY2026）", "RMB m/年", 1500, 2500, 3600, "Assumed",
    "未揭露（未找到）；線 1a 全成本假設研發分攤 5 億美元／年（百度／小馬平均，約 36 億元）作高案", "分攤只影響 Apollo Go 與本業之間的分配：本業以不含 Apollo Go 的營業利益估值，兩者同時重算")
inp("ap_rdg", "Apollo Go 研發分攤年增", "%/年", 0.0, 0.03, 0.06, "Assumed", "", "")
inp("own_r", "自有車隊比例（新增與汰換車輛中由百度出資者）", "%", 0.5, 0.8, 1.0, "Assumed", "未揭露（未找到）；中國以自營為主，海外與 Uber、Lyft、當地交通業者合作", "")

sec("C. 百度通用業務與愛奇藝（成長路徑與分部利益率）")
for s, v, lo, hi in (("A", -0.05, None, None), ("B", -0.12, -0.20, -0.05), ("C", -0.20, None, None)):
    inp(f"goms_{s}", f"情境 {s}：線上行銷營收年增 FY2027", "%", lo, v, hi, "Assumed", "前三季 2026 年減約 21%（Q3'26 11.9 對 Q3'25 15.3；Derived）", "AI 搜尋改版、廣告轉向 AI 原生行銷")
for s, v, lo, hi in (("A", 0.0, None, None), ("B", -0.05, -0.10, 0.0), ("C", -0.10, None, None)):
    inp(f"gomsm_{s}", f"情境 {s}：線上行銷營收年增 FY2028–FY2030", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.01, None, None), ("B", -0.02, -0.05, 0.01), ("C", -0.05, None, None)):
    inp(f"gomsl_{s}", f"情境 {s}：線上行銷營收年增 FY2031–FY2035", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.30, None, None), ("B", 0.20, 0.08, 0.30), ("C", 0.08, None, None)):
    inp(f"goth_{s}", f"情境 {s}：其他營收（不含 Apollo Go）年增 FY2027", "%", lo, v, hi, "Assumed", "前三季 2026 其他營收 38.6 對前三季 2025 約 28.8（Derived；年增約 34%）", "AI 雲基礎設施 Q3'26 年增 94%（" + Q326 + "）；晶片取得受限")
for s, v, lo, hi in (("A", 0.18, None, None), ("B", 0.12, 0.05, 0.18), ("C", 0.05, None, None)):
    inp(f"gothm_{s}", f"情境 {s}：其他營收（不含 Apollo Go）年增 FY2028–FY2030", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.08, None, None), ("B", 0.06, 0.03, 0.08), ("C", 0.03, None, None)):
    inp(f"gothl_{s}", f"情境 {s}：其他營收（不含 Apollo Go）年增 FY2031–FY2035", "%/年", lo, v, hi, "Assumed", "", "")
for s, v, lo, hi in (("A", 0.02, None, None), ("B", -0.02, -0.06, 0.02), ("C", -0.06, None, None)):
    inp(f"giq_{s}", f"情境 {s}：愛奇藝營收年增 FY2027 起", "%/年", lo, v, hi, "Assumed", "FY2024 −8.3%、FY2025 −6.6%、前三季 2026 −5.6%（Derived）", "")
inp("el_r", "分部間沖銷 ÷ 愛奇藝營收", "%", None, "=-470/18520", None, "Derived", "前三季 2026 沖銷 −152−145−173 ÷ 愛奇藝營收（新聞稿）", "FY2025 −2.55%")
for s, v, lo, hi in (("A", 0.03, None, None), ("B", 0.0, -0.04, 0.03), ("C", -0.04, None, None)):
    inp(f"mdl_{s}", f"情境 {s}：通用業務（不含 Apollo Go）營業利益率變動（FY2029 前線性到位）", "pt", lo, v, hi, "Assumed",
        "基準：最近實績持平（個股模型原則第 10 節第 35 條）；FY2026 起點＝前三季實績推得", "FY2024 18.6%、FY2025 扣減損 9.9%、前三季 2026 9.5%（含 Apollo Go 虧損；Derived）")
for s, v, lo, hi in (("A", 0.03, None, None), ("B", 0.0, -0.03, 0.03), ("C", -0.03, None, None)):
    inp(f"iqm_{s}", f"情境 {s}：愛奇藝營業利益率 FY2027 起", "%", lo, v, hi, "Assumed", "FY2024 6.2%、FY2025 0.8%、前三季 2026 −2.0%（Derived）", "")
inp("iq_own", "百度持有愛奇藝經濟權益比例", "%", None, 0.4514, None, "Interested-party", SWIQ + "：45.14%", "只用於推算少數股東損益；20-F 原文未核對", DV)

sec("D. 現金流、業外與股東回饋")
for s, v, lo, hi in (("A", 0.20, None, None), ("B", 0.17, 0.13, 0.22), ("C", 0.14, None, None)):
    inp(f"cxn_{s}", f"情境 {s}：資本支出 ÷ 營收 FY2027（不含 Apollo Go 車輛）", "%", lo, v, hi, "Assumed", "前三季 2026 資本支出 24,655 ÷ 營收 94,207＝26%；FY2025 9.4%、FY2024 6.1%（Derived）", "樂觀情境 AI 雲成長較快，投資也較多")
inp("cx_lt", "資本支出 ÷ 營收 FY2029 起（FY2028 取與 FY2027 的平均）", "%", 0.10, 0.13, 0.16, "Assumed", "AI 雲維持投資；FY2023 8.3%", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.0, 0.10, 0.20, "Assumed", "資產負債表營運資金明細未取得", "營收下滑年為負（釋出）")
inp("tax_w", "有效稅率（FY2027 起；稅前為正時）", "%", 0.15, 0.20, 0.25, "Assumed", "FY2024 15.5%、FY2025 18.7%、前三季 2026 22.2%（Derived）", "")
inp("yld", "淨現金收益率（利息淨收入 ÷ 期初淨現金）", "%", 0.02, 0.03, 0.04, "Derived", "前三季 2026 利息淨收入 3,443 × 4/3 ÷ 淨現金約 128,751 ≈ 3.6%（新聞稿）", "基準取 3%（利率下行）")
inp("eqo", "其他業外（權益法、匯兌、其他；FY2027 起）", "RMB m/年", 0, 500, 1500, "Assumed", "FY2025 權益法 3,196、前三季 2026 995；匯兌損益不可預測", "")
inp("div_r", "配息率（FY2027 起，歸屬淨利為正時）", "%", 0.0, 0.2, 0.4, "Assumed", "首次股利約 1.5 億美元（公司 6-K，2026-12-10 公告），FY2027 初支付；之後的配息政策未揭露", "買回（US$50 億，至 2028 年底）不計入收支關卡，也未建模")
inp("div_fy26", "FY2026 已付股利", "RMB m", None, 0, 3000, "Assumed", "首次股利合計約 1.5 億美元、每 ADS 0.440 美元；登記日 2026-12-31，普通股 2027-01-29、ADS 2027-02-03 支付（公司 6-K，2026-12-10 公告）。現金在 FY2027 才流出，FY2026 為 0", "高案為若提前支付")
inp("dil_g", "股數年變動（買回與股權報酬淨額）", "%/年", -0.02, 0.0, 0.01, "Assumed", "Q1'26 2,764 → Q3'26 2,743（季減約 0.4%，Derived）", "買回現金流未建模，股數基準持平")

sec("E. 估值輸入（評價日 2026-12-31；資產負債表 2026-09-30；人民幣）")
inp("px", "股價（2026-11-20 收盤，BIDU ADS）", "US$", None, 61.900002, None, "Verified", YCL + "：BIDU 2026-11-20 收盤 61.90", "同檔 9888.HK 收盤 64.05 港元 × 8 ÷ 7.8426 ＝ 65.34 美元（ADS 換算）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("px_hk", "對照：港股 9888.HK 收盤（只作對照，不進模型）", "HK$", None, 64.050003, None, "Verified", YCL + "：9888.HK 2026-11-20", "HKD=X 7.8426（同檔）")
inp("fx", "人民幣兌美元（2026-11-20）", "RMB/US$", None, 6.6665, None, "Verified", YCL + "：CNY=X 2026-11-20 收盤 6.6665", "公司 Q3'26 換算匯率 6.7045（2026-09-30）")
inp("ads_r", "每 ADS 代表普通股數", "股", None, 8, None, "Verified", "公司 ADS 比例 1 ADS＝8 股 A 類普通股（第五批補充第 2 節）", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_v", "評價日股數（Q3'26 稀釋加權普通股）", "百萬股", None, 2743, None, "Verified", Q326 + "：稀釋加權 2,743 百萬股（含選擇權與 RSU 稀釋）", "")
inp("ltd_v", "長期定存與持有至到期投資（2026-09-30）", "RMB m", None, 47357, None, "Verified", Q326 + "：長期定存與持有至到期 47,357", "公司新聞稿的現金與投資合計（2,766 億元）含此項；DCF 標準規格 3a 計入原始到期日超過 90 天的定存")
inp("ltd_k", "長期定存與持有至到期計入淨現金的比例", "x", 0.0, 1.0, None, "Assumed", "基準全數計入（定存與持有至到期債券，到期可收回本金）", "低案 0＝不計（資料商淨現金口徑不含此項）")
inp("cash_v", "現金、短期投資、長期定存與持有至到期（2026-09-30；不含受限現金）", "RMB m", None, "=31013+155331+ltd_k*ltd_v", None, "Derived", Q326 + "：現金 31,013、短期投資 155,331、長期定存與持有至到期 47,357（受限現金 199 不計，DCF 標準規格 3a）", "公司稱現金與投資合計 2,766 億元（含長期投資）")
inp("debt_v", "有息負債（短期借款、長期借款、應付票據、可轉債；2026-09-30）", "RMB m", None, "=23222+2164+25560+6031+41586+1+6585", None, "Derived", Q326 + "：短期借款 23,222、長期借款 2,164＋25,560、應付票據 6,031＋41,586、可轉債 1＋6,585", "")
inp("lease_v", "租賃負債（流動 3,875＋非流動 5,579；2026-09-30）", "RMB m", None, "=3875+5579", None, "Verified", Q326 + "：租賃負債流動 3,875、非流動 5,579", "WACC 負債只算有息借款與租賃")
inp("lti_v", "長期投資（帳面值，2026-09-30）", "RMB m", None, 43127, None, "Verified", Q326 + "：長期投資淨額 43,127（2025-12-31 44,918）", "持股以帳面值計（上市持股市值本輪未逐檔取得）")
inp("lti_k", "長期投資計入比例", "x", 0.5, 0.7, 1.0, "Assumed", "股權投資流動性與帳面價值不確定；Q2'26 長期投資減損 464", "")
inp("mi_v", "少數股東權益（帳面值，含可贖回少數股東權益；2026-09-30）", "RMB m", None, "=9223+12699", None, "Verified", Q326 + "：非控制權益 9,223、可贖回非控制權益（夾層權益）12,699", "主要為愛奇藝外部股東（統一口徑：以帳面值扣除）")
inp("hd", "控股折價（套用於分部價值與長期投資，不含淨現金）", "%", 0.0, 0.10, 0.20, "Assumed", "大型集團分部加總慣用 10–20%；百度雙重股權、愛奇藝與長期投資流動性", "基準 10%")
for s, v, lo, hi in (("A", 10.2, None, None), ("B", 4.7, 1.2, 10.2), ("C", 1.2, None, None)):
    inp(f"mult_{s}", f"情境 {s}：本業 EV／EBIT 倍數（× FY2028 通用業務不含 Apollo Go 營業利益）", "x", lo, v, hi, "Derived",
        PEERX + "：騰訊 10.2、阿里巴巴 5.8、拼多多 3.5、快手 1.2 倍；中位數 4.7", "情境 A／B／C＝四家的最高／中位數／最低；分母是本庫模型的預估，不是共識。四家都扣掉投資與非流動金融資產（先前快手漏扣，5.8 倍 → 1.2 倍）。這是「現在的股價 ÷ 明年獲利」，目標價在 12 個月後，所以乘 FY2028。前版 7.0 倍（5–9）是自設")
for s, v, lo, hi in (("A", 0.5, None, None), ("B", 0.35, 0.2, 0.5), ("C", 0.2, None, None)):
    inp(f"evsq_{s}", f"情境 {s}：愛奇藝 EV／營收倍數（× FY2027 愛奇藝營收）", "x", lo, v, hi, "Assumed",
        "愛奇藝報價日未取得；參考市值 4.14 億美元（2026-12-04，" + SWIQ + "）加淨負債後約 0.3–0.5 倍營收", "愛奇藝的現金與負債已在合併淨現金內，故以 EV 口徑估值")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺同期歷史倍數）", "第五批補充第 4 節統一口徑")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac")
inp("rf", "無風險利率（美國 10 年期公債）", "%", None, 0.05, None, "Verified", UST, "2026-10-23 值，距股價日逾 2 個交易日：逾期（跨模型共用，下次全面改版更新）")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "中國國家風險溢酬", "%", 0.006, 0.009, 0.012, "Assumed", "Damodaran 中國 CRP 約 0.8–1.0%（本輪未回原文核對）", "與小馬模型同值")
inp("beta", "β（兩來源 Blume 調整後中位數）", "x", 0.4364, "=MEDIAN(0.67*0.63+0.33,0.67*0.58+0.33)", 1.0364, "Derived",
    SA + "：5 年 β 0.63；" + SW + "：β 0.58", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）")
inp("kd_sp", "稅前債務成本 − rf", "pt", None, 0.005, None, "Assumed", "美元公司債與人民幣借款混合；與川崎重工模型同口徑（rf＋0.5pt）", "")
inp("ap_prem", "Apollo Go 分部折現率溢酬（加在集團 WACC 上）", "pt", 0.02, 0.04, 0.06, "Assumed", "小馬模型 WACC 13.4%；Apollo Go 為未獲利新事業", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − 折現率", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝折現率（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens）", "pt", -0.01, 0.0, 0.01, "Assumed", "只影響 Apollo Go DCF（其餘分部用倍數）", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("F. 參考資料（只作對照，不進模型；同業報價日未取得者不進任何中位數）")
PEERS = [("pe_tcehy", "騰訊 0700.HK 扣現金前瞻 P/E", 11.8), ("pe_baba", "阿里巴巴 扣現金前瞻 P/E", 10.4), ("pe_ntes", "網易 扣現金前瞻 P/E", 8.0),
         ("pe_jd", "京東 扣現金前瞻 P/E", 5.3), ("pe_kuai", "快手 扣現金前瞻倍數", 4.0), ("pe_bidu", "百度 扣現金前瞻 P/E（同一報告）", 2.8)]
for k, lab, v in PEERS:
    inp(k, f"報價日未取得：{lab}", "x", None, v, None, "Interested-party", CITI, "報價日 2026-06-29，不是 2026-11-20；收盤檔沒有這家公司，只作對照，不進模型", "賣方（花旗；立場：券商研究）")
inp("pe_med", "對照：上列五家同業扣現金倍數中位數（只作對照，不進模型）", "x", None, "=MEDIAN(pe_tcehy,pe_baba,pe_ntes,pe_jd,pe_kuai)", None, "Derived", "不含百度本身", "報價日未取得，只作設定倍數區間的參考")
inp("iq_mcap", "對照：愛奇藝市值（只作對照，不進模型）", "US$m", None, 414.0, None, "Interested-party", SWIQ, "報價日 2026-12-04", DV)
inp("cons_tp", "對照：賣方平均目標價（只作對照，不進模型）", "US$", None, 117.39, None, "Interested-party", SA + "：30 位分析師平均 117.39", "頁面 2026-12-06（股價日之後）", DV)
inp("cons_rev26", "對照：共識 FY2026 營收（只作對照，不進模型）", "RMB m", None, 126800, None, "Interested-party", SW, "口徑：資料商估計", DV)
inp("cons_rev27", "對照：共識 FY2027 營收（只作對照，不進模型）", "RMB m", None, 133900, None, "Interested-party", SW, "", DV)
inp("cons_ni27", "對照：共識 FY2027 盈餘（只作對照，不進模型）", "RMB m", None, 10800, None, "Interested-party", SW, "資料商未載明 GAAP 或 non-GAAP", DV)

sec("G. 2026-12-24 補入：最近一季的利益率與昆崙芯持股")
inp("gbm_q4", "FY2026 第四季百度通用業務營業利益率", "%", 0.0, 0.0268, 0.068, "Derived", "取第三季實績：營業利益 670 ÷ 營收 24,973＝2.7%（" + Q326P + "）", "高＝第三季 non-GAAP 6.8%（1,689 ÷ 24,973）；低 0% 為 Assumed。前版用前三季平均 9.5%")
inp("gbm_run", "FY2027 起百度通用業務營業利益率起點（含 Apollo Go 虧損）", "%", 0.0268, 0.06, 0.0948, "Assumed", "最近兩季實績平均 7.6%（(3,131＋670) ÷ (25,183＋24,973)），第三季單季 2.7%、non-GAAP 6.8%；第三季 non-GAAP 利益率比去年同期（9.0%）低 2 個百分點，且高毛利的廣告仍在減少，所以基準取 6%（" + Q326P + "）", "低＝第三季單季；高＝前三季平均 9.5%（前版基準）；公司沒有給 2027 年利益率指引")
inp("kl_own", "百度持有昆崙芯比例", "%", None, 0.5767, None, "Interested-party", "界面新聞稱 57.67%，經昆崙芯 IPO 摘要（2026-11-23）轉述 https://quantlogix.ai/quantlogix-ipo-brief-kunlunxin-2026-11-23", "另有報導約 59%；公開說明書未公布，未對照公司文件", "媒體轉述")
for s, v, lo, hi, tg, nt in (("A", 100000, None, None, "Interested-party", "樂觀＝報導的上市目標下限；2026 年 6 月另有 500 億美元的報導，路透無法證實，不採用"),
                             ("B", 39600, 21000, 100000, "Assumed", "基準＝最近一輪私募的營收倍數（210 億 ÷ 2025 年約 35 億元＝6.0 倍）× 2026 年營收約 66 億元（野村預測，鈦媒體轉述 https://www.tmtpost.com/8045729.html）＝396 億：只讓估值跟著營收長，不假設倍數上升。不用 210 億與 1,000 億的幾何平均，兩端差五倍，平均數本身沒有依據"),
                             ("C", 21000, None, None, "Interested-party", "保守＝最近一輪私募估值")):
    inp(f"kl_v_{s}", f"情境 {s}：昆崙芯 100% 股權價值", "RMB m", lo, v, hi, tg, KLX, nt + "。上市尚待證監會備案與港交所核准", "媒體轉述知情人士；擬上市公司與承銷商有動機報高估值")
inp("wx", "整體 DCF 核對用折現率（只作核對，不進目標價）", "%", None, 0.09, None, "Assumed", "本庫統一口徑的 9% 案例；集團 WACC 只有約 7%，用來折現整家公司會偏樂觀", "")

def build(path, ov=None, sens=None, rev=None, bid="（基準檔）"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額百萬人民幣、股數百萬股、目標價美元／ADS"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy／Assumed（給區間）／Derived（寫明換算）；查不到寫「未找到」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    last_in = r
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    FAM = [("fgn", "等效車隊年增 FY2027"), ("fg", "等效車隊年增 FY2028–FY2030"), ("fglt", "等效車隊年增 FY2031–FY2035"), ("um", "稼動率乘數"), ("pm", "價格乘數"),
           ("om", "營運成本乘數"), ("goms", "線上行銷年增 FY2027"), ("gomsm", "線上行銷年增 FY2028–30"), ("gomsl", "線上行銷年增 FY2031–35"),
           ("goth", "其他營收年增 FY2027"), ("gothm", "其他營收年增 FY2028–30"), ("gothl", "其他營收年增 FY2031–35"), ("giq", "愛奇藝營收年增"),
           ("mdl", "通用業務利益率變動"), ("iqm", "愛奇藝營業利益率"), ("cxn", "資本支出 ÷ 營收 FY2027"), ("mult", "本業 EV／EBIT 倍數"), ("evsq", "愛奇藝 EV／營收倍數"), ("kl_v", "昆崙芯 100% 股權價值")]
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 70

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度，US GAAP，百萬人民幣）。公式只引用本頁儲存格（定義名稱 h_*）；前三季 2026 為三季新聞稿相加（Derived）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "9M'26", "標記", "來源"])
    NA = "未取得"
    SRC = "FY2023：" + Q424 + "；FY2024 與 FY2025：" + Q425 + "；2026 各季：" + Q226 + "、" + Q326
    HR = [("h_rev", "營收", 134598, 133125, 129079, 94207), ("h_gb", "百度通用業務營收（2025 年前稱百度核心）", 103465, 104712, 102485, 76157),
          ("h_iq", "愛奇藝營收", 31873, 29225, 27290, 18520), ("h_el", "分部間沖銷", -740, -812, -696, -470),
          ("h_oms", "線上行銷營收（通用業務子列）", NA, 73000, NA, 37600), ("h_othr", "其他營收（通用業務子列；含 AI 雲與 Apollo Go）", NA, 31712, NA, 38557),
          ("h_cogs", "營業成本", 65031, 66102, 72436, 58579), ("h_sga", "銷售及管理費用", 23519, 23620, 25843, 14968), ("h_rd", "研發費用", 24192, 22133, 20433, 13817),
          ("h_imp", "長期資產減損", 0, 0, 16190, 0), ("h_op", "營業利益", 21856, 21270, -5823, 6843),
          ("h_gbop", "百度通用業務營業利益", 18825, 19478, -6044, 7217), ("h_iqop", "愛奇藝營業利益", 2989, 1811, 229, -375), ("h_elop", "沖銷（營業利益）", 42, -19, -8, 2),
          ("h_non", "業外收支合計", 3342, 7352, 12539, 1979), ("h_pbt", "稅前利益", 25198, 28622, 6716, 8822), ("h_tax", "所得稅", 3649, 4447, 1259, 1955),
          ("h_nit", "淨利（含少數股東）", 21549, 24175, 5457, 6867), ("h_nci", "少數股東損益", 1234, 415, -132, -292), ("h_ni", "歸屬百度淨利", 20315, 23760, 5589, 7159),
          ("h_sh", "稀釋加權股數（百萬股）", 2837, 2798, 2744, 2754), ("h_cx", "資本支出", 11190, 8134, 12073, 24655), ("h_ocf", "營業現金流", 36615, 21234, -3013, 8884),
          ("h_da", "折舊與非併購無形資產攤銷", NA, 6844, 7907, NA)]
    for i, (k, lab, a, b, c, d) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c, d)):
            x = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): x.font = BLUE
        tag = "Derived" if k in ("h_oms", "h_othr") else "Verified"
        H.cell(i, 6, tag)
        src = SRC
        if k == "h_oms": src = "FY2024：新聞稿文字「RMB73.0 billion」；9M'26：Q1 12.6＋Q2 13.1＋Q3 11.9（十億元，新聞稿）；FY2023、FY2025 全年拆分未取得"
        if k == "h_othr": src = "FY2024 與 9M'26：通用業務營收 − 線上行銷（Derived；FY2024 新聞稿非線上行銷 31.7 十億元）"
        if k == "h_sh" : src = SRC + "；9M'26 為三季平均"
        H.cell(i, 7, src)
        for y, L in (("23", "B"), ("24", "C"), ("25", "D"), ("9m", "E")): dn(f"{k}_{y}", f"Hist!${L}${i}")
    i = 3 + len(HR)
    H.cell(i, 1, "檢查：分部合計 − 營收（FY2023–9M'26）")
    for L in "BCDE": H.cell(i, "BCDE".index(L) + 2, f"=ROUND({L}4+{L}5+{L}6-{L}3,6)")
    H.cell(i + 1, 1, "檢查：分部營業利益合計 − 營業利益（四捨五入誤差 ±1）")
    for L in "BCDE": H.cell(i + 1, "BCDE".index(L) + 2, f"={L}14+{L}15+{L}16-{L}13")
    H.column_dimensions["A"].width = 44; H.column_dimensions["G"].width = 90

    # ---------------- Q ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度分部營收（百萬人民幣；線上行銷與其他為新聞稿十億元四捨五入值）。Apollo Go 單季營收未揭露（未找到）"
    hdr(Q, 2, ["單季", "Q2'25", "Q3'25", "Q1'26", "Q2'26", "Q3'26", "標記", "來源", "來源誘因"])
    qd = [("線上行銷", 16200, 15300, 12600, 13100, 11900), ("其他（AI 雲、AI 應用、Apollo Go 等）", 10000, 9400, 13400, 12100, 13100),
          ("百度通用業務", 26251, 24659, 26001, 25183, 24973), ("愛奇藝", 6628, 6682, 6226, 6287, 6007), ("分部間沖銷", -166, -167, -152, -145, -173),
          ("營收", 32713, 31174, 32075, 31325, 30807), ("營業利益", 3277, -15091, 3193, 3024, 626), ("資本支出", 3800, 3401, 5916, 11390, 7349)]
    for i, row in enumerate(qd, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:]): Q.cell(i, 2 + j, v).font = BLUE
        Q.cell(i, 7, "Verified"); Q.cell(i, 8, Q226 + "；" + Q326)
    Q.cell(11, 1, "檢查：通用業務＋愛奇藝＋沖銷 − 營收（應為 0）")
    for j, L in enumerate("BCDEF"): Q.cell(11, 2 + j, f"=ROUND({L}5+{L}6+{L}7-{L}8,6)")
    Q.cell(12, 1, "檢查：線上行銷＋其他 − 通用業務（十億元四捨五入誤差）")
    for j, L in enumerate("BCDEF"): Q.cell(12, 2 + j, f"={L}3+{L}4-{L}5")
    Q.cell(13, 1, "線上行銷年增（Q3'26 對 Q3'25）"); Q.cell(13, 6, "=F3/C3-1")
    Q.cell(14, 1, "Q3'26 自駕行駛里程（百萬公里；Interested-party）"); Q.cell(14, 6, "=ak_q3")
    Q.column_dimensions["A"].width = 52

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境（百萬人民幣）：Apollo Go 等效車隊 × 每車日付費英里 × 每英里價格（讀線 1a）→ 通用業務三條子列 → 兩個官方分部 → 標準損益表（US GAAP）→ 現金流。FY2023–FY2025 實績、FY2026 為前三季實績＋第四季假設、FY2027 起模型"
    PR = {}; rr = 3
    KEYS = [("oms", "線上行銷營收"), ("oth", "其他：AI 雲與其他（不含 Apollo Go）"), ("apo", "其他：Apollo Go（命題模組）"),
            ("gb", "百度通用業務營收"), ("iq", "愛奇藝營收"), ("elim", "分部間沖銷"), ("rev", "營收"),
            ("chk1", "檢查：通用業務子列合計 − 通用業務（應為 0）"), ("chk2", "檢查：分部合計 − 合併營收（應為 0）"), ("gr", "營收年增率"), ("apsh", "Apollo Go 占營收"),
            ("fl", "Apollo Go 期末等效車隊（台）"), ("fla", "Apollo Go 平均等效車隊（台）"), ("pmd", "每車每日付費英里（英里）"), ("mi", "年付費英里（百萬英里）"),
            ("prc", "每付費英里價格（US$）"), ("opx", "每付費英里單位營運成本（US$）"),
            ("apcost", "Apollo Go 營運成本（付費英里 × 單位營運成本 × 線匯率）"), ("aprd", "Apollo Go 研發分攤"), ("apop", "Apollo Go 營業利益（模型推算；未揭露）"),
            ("cogs", "營業成本"), ("gp", "毛利"), ("gm", "毛利率"), ("sga", "銷售及管理費用（歷史）"), ("rd", "研發費用（歷史）"), ("imp", "長期資產減損（歷史）"),
            ("opex", "營業費用合計"), ("gbxop", "通用業務（不含 Apollo Go）營業利益"), ("gbxm", "通用業務（不含 Apollo Go）營業利益率"),
            ("gbop", "百度通用業務營業利益"), ("iqop", "愛奇藝營業利益"), ("elop", "沖銷（營業利益）"), ("op", "營業利益"), ("opm", "營業利益率"),
            ("nonop", "業外收支（利息、匯兌、權益法、其他）"), ("pbt", "稅前利益"), ("tax", "所得稅"), ("nit", "淨利（含少數股東）"), ("nci", "少數股東損益"),
            ("ni", "歸屬百度淨利"), ("nim", "淨利率"), ("nig", "淨利年增率"), ("sh", "稀釋加權股數（百萬股）"), ("eps", "EPS（人民幣／ADS）"), ("epsu", "EPS（美元／ADS；現價日匯率）"),
            ("nopat", "NOPAT（營業利益為正時 ×(1 − 稅率)）"), ("da", "折舊攤銷（資本支出五年平均攤提；推算）"), ("cx", "資本支出"), ("apcx", "其中：Apollo Go 車輛資本支出"),
            ("dwc", "營運資金增加"), ("fcff", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）"), ("div", "股利"), ("fcfad", "自由現金流扣股利（收支關卡用）"),
            ("nc", "期末淨現金（現金與定存 − 有息負債 − 租賃；未計買回）"), ("apf", "Apollo Go 分部 FCFF（稅後營業利益 − 車輛資本支出）")]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, (k, _) in enumerate(KEYS)}
        for k, l in KEYS: P.cell(R[k], 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1)
            cell = lambda k, c=c: f"{c}{R[k]}"; prev = lambda k, p=p: f"{p}{R[k]}"
            def w(k, f, c=c): P[f"{c}{R[k]}"] = f
            if y <= 2025:
                hk = {2023: "23", 2024: "24", 2025: "25"}[y]
                for k, h in (("gb", "gb"), ("iq", "iq"), ("elim", "el"), ("rev", "rev"), ("cogs", "cogs"), ("sga", "sga"), ("rd", "rd"), ("imp", "imp"), ("op", "op"),
                             ("gbop", "gbop"), ("iqop", "iqop"), ("elop", "elop"), ("nonop", "non"), ("pbt", "pbt"), ("tax", "tax"), ("nit", "nit"), ("nci", "nci"),
                             ("ni", "ni"), ("sh", "sh"), ("cx", "cx")):
                    w(k, f"=h_{h}_{hk}")
                if y == 2024:
                    w("oms", "=h_oms_24"); w("oth", "=h_othr_24"); w("chk1", f"=ROUND({cell('oms')}+{cell('oth')}-{cell('gb')},6)")
                w("chk2", f"=ROUND({cell('gb')}+{cell('iq')}+{cell('elim')}-{cell('rev')},6)")
                if y >= 2024: w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"={cell('nit')}/{prev('nit')}-1")
                w("gp", f"={cell('rev')}-{cell('cogs')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
                w("opex", f"={cell('sga')}+{cell('rd')}+{cell('imp')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('nit')}/{cell('rev')}")
                w("eps", f"={cell('ni')}/{cell('sh')}*ads_r"); w("epsu", f"={cell('eps')}/fx")
                continue
            # ---- 預測（FY2026 起；FY2026 三情境相同）----
            n = y - 2026
            def interp(pref, yv=y):
                if yv in ANC: return f"{pref}_fy{yv % 100}"
                if yv > 2032: return f"{pref}_fy32"
                return f"({pref}_fy{(yv - 1) % 100}+{pref}_fy{(yv + 1) % 100})/2"
            oxk = f"opx_fy{min(y, 2032) % 100}"
            vk = f"vehc_fy{min(y, 2032) % 100}" if (y in ANC or y > 2032) else f"(vehc_fy{(y - 1) % 100}+vehc_fy{(y + 1) % 100})/2"
            if y == 2026:
                w("fl", "=fl_fy26"); w("pmd", "=pmd_fy26"); w("prc", "=prc_fy26"); w("opx", "=opx_fy26")
                w("mi", "=ak_fy26/1.609344*paid_fy26"); w("fla", f"={cell('mi')}*1000000/({cell('pmd')}*365)")
                w("apo", f"={cell('mi')}*{cell('prc')}*fx_ln")
                w("oms", "=h_oms_9m+oms_q4*(1+g_anc)"); w("oth", f"=h_othr_9m+oth_q4*(1+g_anc)-{cell('apo')}")
                w("iq", "=h_iq_9m+iq_q4*(1+g_anc)"); w("elim", "=h_el_9m+el_r*iq_q4*(1+g_anc)")
                w("aprd", "=ap_rd")
                w("gbop", f"=h_gbop_9m+gbm_q4*({cell('gb')}-h_gb_9m)"); w("gbxop", f"={cell('gbop')}-{cell('apop')}")
                w("iqop", f"=iqm_fy26*{cell('iq')}"); w("elop", "=h_elop_9m")
                w("cogs", f"={cell('rev')}*(1-gm_fy26)")
                w("nonop", "=h_non_9m+non_q4"); w("tax", f"={cell('pbt')}*tx_fy26")
                w("nci", "=h_nci_9m+(1-iq_own)*iqm_fy26*iq_q4*(1+g_anc)"); w("sh", "=sh_fy26")
                w("cx", "=h_cx_9m+cx_q4"); w("apcx", f"=own_r*{cell('fl')}/veh_life*{vk}*fx_ln/1000000")
                w("nopat", f"=IF({cell('op')}>0,{cell('op')}*(1-tx_fy26),{cell('op')})")
                w("div", "=div_fy26")
                w("nc", f"=cash_v-debt_v-lease_v+{cell('fcff')}*stub_frac+non_q4*(1-tx_fy26)-{cell('div')}")
            else:
                if y == 2027: g = f"fgn_{s}"
                elif y <= 2030: g = f"fg_{s}"
                else: g = f"fglt_{s}"
                w("fl", f"={prev('fl')}*(1+{g})"); w("fla", f"=({prev('fl')}+{cell('fl')})/2")
                w("pmd", f"={interp('pmd')}*um_{s}"); w("mi", f"={cell('fla')}*{cell('pmd')}*365/1000000")
                w("prc", f"={interp('prc')}*pm_{s}"); w("opx", f"={oxk}*om_{s}")
                w("apo", f"={cell('mi')}*{cell('prc')}*fx_ln")
                go = f"goms_{s}" if y == 2027 else (f"gomsm_{s}" if y <= 2030 else f"gomsl_{s}")
                gt = f"goth_{s}" if y == 2027 else (f"gothm_{s}" if y <= 2030 else f"gothl_{s}")
                w("oms", f"={prev('oms')}*(1+{go})"); w("oth", f"={prev('oth')}*(1+{gt})")
                w("iq", f"={prev('iq')}*(1+giq_{s})"); w("elim", f"=el_r*{cell('iq')}")
                w("aprd", f"=ap_rd*(1+ap_rdg)^{n}")
                w("gbxm", f"=(gbm_run*$F{R['gb']}-$F{R['apop']})/($F{R['oms']}+$F{R['oth']})+mdl_{s}*MIN(1,{n}/3)")
                w("gbxop", f"=({cell('oms')}+{cell('oth')})*{cell('gbxm')}"); w("gbop", f"={cell('gbxop')}+{cell('apop')}")
                w("iqop", f"={cell('iq')}*iqm_{s}"); w("elop", "=0")
                w("cogs", f"={cell('rev')}*(1-gm_fy26)")
                w("nonop", f"=yld*{prev('nc')}+eqo"); w("tax", f"=MAX(0,{cell('pbt')})*tax_w")
                w("nci", f"=(1-iq_own)*{cell('iqop')}"); w("sh", f"=sh_v*(1+dil_g)^{n}")
                cxr = f"cxn_{s}" if y == 2027 else (f"(cxn_{s}+cx_lt)/2" if y == 2028 else "cx_lt")
                w("apcx", f"=own_r*(MAX(0,{cell('fl')}-{prev('fl')})+{prev('fl')}/veh_life)*{vk}*fx_ln/1000000")
                w("cx", f"=({cell('rev')}-{cell('apo')})*{cxr}+{cell('apcx')}")
                w("nopat", f"=IF({cell('op')}>0,{cell('op')}*(1-tax_w),{cell('op')})")
                w("div", f"=div_r*MAX(0,{cell('ni')})")
                w("nc", f"={prev('nc')}+{cell('fcff')}+{cell('nonop')}*(1-tax_w)-{cell('div')}")
            if y == 2026: w("gbxm", f"={cell('gbxop')}/({cell('oms')}+{cell('oth')})")
            w("gb", f"={cell('oms')}+{cell('oth')}+{cell('apo')}")
            w("rev", f"={cell('gb')}+{cell('iq')}+{cell('elim')}")
            w("chk1", f"=ROUND({cell('oms')}+{cell('oth')}+{cell('apo')}-{cell('gb')},6)")
            w("chk2", f"=ROUND({cell('gb')}+{cell('iq')}+{cell('elim')}-{cell('rev')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("apsh", f"={cell('apo')}/{cell('rev')}")
            w("apcost", f"={cell('mi')}*{cell('opx')}*fx_ln"); w("apop", f"={cell('apo')}-{cell('apcost')}-{cell('aprd')}")
            w("gp", f"={cell('rev')}-{cell('cogs')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("op", f"={cell('gbop')}+{cell('iqop')}+{cell('elop')}"); w("opex", f"={cell('gp')}-{cell('op')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('nonop')}"); w("nit", f"={cell('pbt')}-{cell('tax')}")
            w("ni", f"={cell('nit')}-{cell('nci')}"); w("nim", f"={cell('nit')}/{cell('rev')}")
            w("nig", f"=IF({prev('nit')}<0,IF({cell('nit')}<0,\"虧損\",\"轉盈\"),{cell('nit')}/{prev('nit')}-1)")
            w("eps", f"={cell('ni')}/{cell('sh')}*ads_r"); w("epsu", f"={cell('eps')}/fx")
            cols5 = [COL[x] for x in range(max(2023, y - 4), y + 1)]
            w("da", "=SUM(" + ",".join(f"{L}{R['cx']}" for L in cols5) + ")/5")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('nopat')}+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            tw = "tx_fy26" if y == 2026 else "tax_w"
            w("apf", f"=IF({cell('apop')}>0,{cell('apop')}*(1-{tw}),{cell('apop')})-{cell('apcx')}")
        P.cell(R["fl"], 2, "FY2026＝Q3 里程年化換算；FY2027 ×(1＋fgn)；FY2028–30 ×(1＋fg)；FY2031–35 ×(1＋fglt)")
        P.cell(R["pmd"], 2, "線 1a 中國基準 × 稼動率乘數")
        P.cell(R["prc"], 2, "線 1a 中國基準 × 價格乘數")
        P.cell(R["mi"], 2, "FY2026＝全年自駕里程 ÷ 1.609344 × 付費占比")
        P.cell(R["oth"], 2, "FY2024＝非線上行銷（含 Apollo Go，未拆）；FY2026＝其他營收 − Apollo Go 推算；之後 ×(1＋成長)")
        P.cell(R["gbxm"], 2, "FY2026＝前三季實績＋第四季假設；FY2027 起點由 In 頁 gbm_run 扣除 Apollo Go 虧損推得；FY2029 前線性加上情境變動")
        P.cell(R["opex"], 2, "歷史＝管銷＋研發＋減損；預測＝毛利 − 營業利益（由分部利益率推得）")
        P.cell(R["cogs"], 2, "營收 ×(1 − FY2026 前三季毛利率)")
        P.cell(R["fcff"], 2, "股權報酬不加回；虧損年不計稅盾")
        P.cell(R["nc"], 2, "FY2026＝9 月底 ＋ Q4 FCFF（stub）；其後＋FCFF＋稅後業外 − 股利")
        for k in ("gr", "gm", "opm", "nim", "nig", "apsh", "gbxm"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%" if k != "apsh" else "0.00%"
        PR[s] = R; rr = b + len(KEYS) + 2
    P.column_dimensions["A"].width = 52; P.column_dimensions["B"].width = 36
    Q.cell(15, 1, "Apollo Go 營收推算 FY2026（RMB m；模型）÷ 其他營收 FY2026"); Q.cell(15, 6, f"=PL!F{PR['B']['apo']}/(PL!F{PR['B']['oth']}+PL!F{PR['B']['apo']})")

    # ---------------- DCF（Apollo Go 分部） ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — Apollo Go 分部 FCFF（稅後營業利益 − 車輛資本支出；研發分攤已在營業利益內），以集團 WACC＋分部溢酬折現，評價日 2026-12-31，明確期 FY2027–FY2035，期中慣例；終值＝MAX(0, NOPAT(FY2036) ×(1 − g ÷ RONIC) ÷ (r − g))（虧損事業可停止投入，終值下限 0）"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（RMB m）"; D["B4"] = "=px*sh_v/ads_r*fx"
    D["A5"] = "負債 D（有息負債＋租賃）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=(rf+kd_sp)*(1-tax_w)"
    D["A7"] = "集團 WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "Apollo Go 折現率（集團 WACC＋分部溢酬）"; D["B8"] = "=wacc+ap_prem"; dn("ra", "DCF!$B$8")
    D["A9"] = "永續成長率 g＝MIN(g_cap, rf)"; D["B9"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$9")
    D["A10"] = "RONIC"; D["B10"] = "=ra+ronic_sp"; dn("ronic", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v/ads_r*fx)*(rf+beta*(erp+crp))+(debt_v+lease_v)*(rf+kd_sp)*(1-tax_w))/((px*sh_v/ads_r*fx)+debt_v+lease_v)+wacc_adj-wacc,9)"
    for r_ in range(3, 11): D[f"B{r_}"].number_format = "0.00%" if r_ in (3, 6, 7, 8, 9, 10) else "#,##0"
    DR = {}; rr = 13; NC = len(FC); DCOL = "BCDEFGHIJ"
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in FC]); b = rr + 2
        rows = ["Apollo Go 營業利益", "稅後營業利益（虧損年不計稅盾）", "− 車輛資本支出", "Apollo Go FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(FC):
            c = DCOL[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['apop']}"; D[f"{c}{b+1}"] = f"=IF({c}{b}>0,{c}{b}*(1-tax_w),{c}{b})"
            D[f"{c}{b+2}"] = f"=-PL!{pc}{R['apcx']}"; D[f"{c}{b+3}"] = f"=PL!{pc}{R['apf']}"; D[f"{c}{b+4}"] = f"=ROUND({c}{b+1}+{c}{b+2}-{c}{b+3},6)"
            D[f"{c}{b+5}"] = j + 0.5; D[f"{c}{b+6}"] = f"=1/(1+ra)^{c}{b+5}"; D[f"{c}{b+7}"] = f"={c}{b+3}*{c}{b+6}"
        t = b + 9; L = DCOL[NC - 1]
        items = [("明確期現值合計", f"=SUM(B{b+7}:{L}{b+7})"),
                 ("NOPAT FY2036＝稅後營業利益 FY2035 ×(1＋g)", f"={L}{b+1}*(1+g_tv)"),
                 ("終值（FY2035 年底；下限 0）", f"=MAX(0,B{t+1}*(1-g_tv/ronic)/(ra-g_tv))"),
                 ("終值現值", f"=B{t+2}/(1+ra)^{NC}"),
                 ("Apollo Go 分部價值（評價日，RMB m）", f"=B{t}+B{t+3}"),
                 ("Apollo Go 分部價值推到目標時點（×(1＋r)^t − FY2027 FCFF，RMB m）", f"=B{t+4}*(1+ra)^t_tgt-B{b+3}"),
                 ("每 ADS（美元；目標時點）", f"=B{t+5}/(sh_v/ads_r)/fx"),
                 ("終值占分部價值", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("終值替代法：FCFF(FY2035)×(1＋g)÷(r − g)（下限 0）的分部價值（目標時點，RMB m）", f"=(B{t}+MAX(0,{L}{b+3}*(1+g_tv)/(ra-g_tv))/(1+ra)^{NC})*(1+ra)^t_tgt-B{b+3}"),
                 ("終值自洽檢查（DCF 標準規格第 4 節：FY2035 營業利益須為正）", f'=IF({L}{b}<=0,"終值假設不自洽：FY2035 營業利益為負、終值靠下限 0，該情境 DCF 不作估值依據（分部價值只反映明確期虧損）","自洽")')]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v0=t + 4, v12=t + 5, ps=t + 6, tvs=t + 7, alt=t + 8, pvx=t, tv=t + 2)
        dn(f"dcf_{s}", f"DCF!$B${t+5}"); dn(f"dcfalt_{s}", f"DCF!$B${t+8}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 70

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 分部加總（大型集團；第五批補充第 2 節）：本業（通用業務不含 Apollo Go）EV／EBIT × FY2028 營業利益＋愛奇藝 EV／營收 × FY2027 營收＋Apollo Go 分部 DCF＋長期投資（帳面值 × 計入比例）− 控股折價＋目標時點淨現金 − 少數股東權益（帳面值）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}"); V.cell(vr, 6, note); vr += 1; return vr - 1
    def cf(s, k, y): return f"PL!{COL[y]}{PR[s][k]}"
    r_core = vrow("本業：通用業務（不含 Apollo Go）EV（倍數 × FY2028 營業利益，RMB m）", [f"=mult_{s}*rel_k*{cf(s,'gbxop',2028)}" for s in SC], "目標時點 2027-12 起的未來 12 個月＝FY2028；情境 A／B／C＝四家同業的最高／中位數／最低")
    r_iq = vrow("愛奇藝 EV（EV／營收 × FY2027 營收，RMB m）", [f"=evsq_{s}*{cf(s,'iq',2027)}" for s in SC], "Assumed；口徑：愛奇藝 100% EV，其現金與負債已在合併淨現金內，再扣帳面少數股東權益（含可贖回）；45.14% 持股比例不用於估值，只用於推算少數股東損益")
    r_apo = vrow("實體 AI：Apollo Go 分部 DCF（目標時點，RMB m）", [f"=dcf_{s}" for s in SC], "DCF 頁；Derived（讀線 1a）")
    r_lti = vrow("長期投資（帳面值 × 計入比例，RMB m）", ["=lti_k*lti_v"] * 3, "帳面值；Verified × Assumed")
    r_kl = vrow("昆崙芯持股（100% 股權價值 × 持股比例，RMB m）", [f"=kl_v_{s}*kl_own" for s in SC], "未上市；2025 年約損益兩平，所以本業倍數沒有算到它的價值")
    r_gross = vrow("分部與投資合計（RMB m）", [f"={L}{r_core}+{L}{r_iq}+{L}{r_apo}+{L}{r_lti}+{L}{r_kl}" for L in "BCD"])
    r_hd = vrow("− 控股折價（RMB m）", [f"=-hd*({L}{r_core}+{L}{r_iq}+MAX(0,{L}{r_apo})+{L}{r_lti}+{L}{r_kl})" for L in "BCD"], "Assumed；Apollo Go 為負值時不折價")
    r_nct = vrow("＋目標時點淨現金（FY2027 年底，RMB m）", [f"={cf(s,'nc',2027)}" for s in SC], "PL 頁；含 FY2026 第四季與 FY2027 的 FCFF、稅後業外與股利")
    r_nci = vrow("− 少數股東權益（帳面值，RMB m）", ["=-mi_v"] * 3, "Verified")
    r_eq = vrow("股權價值（RMB m）", [f"={L}{r_gross}+{L}{r_hd}+{L}{r_nct}+{L}{r_nci}" for L in "BCD"])
    r_ads = vrow("ADS 數（百萬；評價日股數 ÷ 8）", ["=sh_v/ads_r"] * 3)
    r_tps = vrow("各情境目標價（分部加總每 ADS，美元）", [f"={L}{r_eq}/{L}{r_ads}/fx" for L in "BCD"], "現價日匯率換算")
    r_apps = vrow("其中：實體 AI 分部（Apollo Go）每 ADS（美元）", [f"={L}{r_apo}*(1-IF({L}{r_apo}>0,hd,0))/{L}{r_ads}/fx" for L in "BCD"], "扣控股折價後")
    r_cmps = vrow("其中：其他（本業、愛奇藝、昆崙芯、投資、淨現金、少數股東）每 ADS（美元）", [f"={L}{r_tps}-{L}{r_apps}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（美元／ADS；分部加總）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("實體 AI 分部 DCF 每 ADS（情境加權）", f"=E{r_apps}")
    r_cmpt = one("倍數與資產負債項目每 ADS（情境加權；本業與愛奇藝倍數、昆崙芯、長期投資、淨現金、少數股東）", f"=E{r_cmps}")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 FCFF 扣股利合計（RMB m；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")
    vr += 1
    r_gchk = vr; V.cell(vr, 1, "檢查：收支關卡 − PL 頁 FY2026–FY2030 五格相加（應為 0）")
    for j, s in enumerate(SC):
        R = PR[s]['fcfad']; V.cell(vr, 2 + j, f"=ROUND({'BCD'[j]}{r_gate}-(PL!F{R}+PL!G{R}+PL!H{R}+PL!I{R}+PL!J{R}),6)")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    _b = PR["B"]["nc"]
    r_gint = one("參考（不進判定）：情境 B 五年合計加計 FY2027–FY2030 稅後利息收入（RMB m）", f"=C{r_gate}+yld*(PL!F{_b}+PL!G{_b}+PL!H{_b}+PL!I{_b})*(1-tax_w)", "FCFF 不含淨現金的利息收入；加回後為正，表示「收支不足」來自口徑，不是現金不夠")
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"無（已是最高級）",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"0.00"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"0.00")', "升一級：上檔超過該級上緣；降一級：低於該級下緣（美元）")
    vr += 1
    # 分部表（情境 B）
    r_sh = vr; V.cell(vr, 1, "分部表（情境 B；占總價值＝÷ 股權價值）").font = BOLD; vr += 1
    hdr(V, vr, ["分部或項目", "價值（RMB m）", "每 ADS（美元）", "占總價值", "方法", "來源標記"]); vr += 1
    seg_rows = [("本業：通用業務（不含 Apollo Go）", f"=C{r_core}", "EV／EBIT 倍數 × FY2028 營業利益（四家中國網路同業中位數，本庫模型）", "Derived"),
                ("愛奇藝", f"=C{r_iq}", "EV／營收倍數 × FY2027 營收（報價日未取得）", "Assumed"),
                ("實體 AI：Apollo Go", f"=C{r_apo}", "分部 DCF（營收與單位成本讀線 1a）", "Derived"),
                ("昆崙芯持股", f"=C{r_kl}", "100% 股權價值 × 持股比例（最近一輪私募的營收倍數 × 2026 年營收）", "Assumed"),
                ("長期投資", f"=C{r_lti}", "帳面值 × 計入比例", "Verified／Assumed"),
                ("控股折價", f"=C{r_hd}", "分部與投資 × 折價率", "Assumed"),
                ("淨現金（目標時點）", f"=C{r_nct}", "2026-09-30 資產負債表＋FY2026 第四季與 FY2027 現金流", "Verified／Derived"),
                ("少數股東權益", f"=C{r_nci}", "帳面值", "Verified"),
                ("股權價值合計", f"=C{r_eq}", "", "")]
    r_seg0 = vr
    for lab, f, m, tg in seg_rows:
        V.cell(vr, 1, "分部表：" + lab); V.cell(vr, 2, f); V.cell(vr, 3, f"=B{vr}/C{r_ads}/fx"); V.cell(vr, 4, f"=B{vr}/C{r_eq}"); V.cell(vr, 5, m); V.cell(vr, 6, tg)
        V[f"D{vr}"].number_format = "0.0%"; vr += 1
    r_seg1 = vr - 1
    vr += 1
    r_apsw = one("實體 AI 分部價值從情境 C 到情境 A 的每 ADS 變動（美元）", f"=B{r_apps}-D{r_apps}", "其他分部不動時的差額（只換 Apollo Go 情境）")
    r_aprev = one("實體 AI 分部占營收 FY2026（模型推算）", f"=PL!F{PR['B']['apsh']}")
    r_aprev30 = one("實體 AI 分部占營收 FY2030（情境 B）", f"=PL!J{PR['B']['apsh']}")
    r_apval = one("實體 AI 分部占股權價值（情境 B）", f"=C{r_apo}/C{r_eq}")
    r_coreval = one("本業占股權價值（情境 B）", f"=C{r_core}/C{r_eq}")
    r_ncval = one("淨現金占股權價值（情境 B）", f"=C{r_nct}/C{r_eq}")
    r_apop30 = one("Apollo Go 營業利益 FY2030（RMB m；情境 A／B／C）", f"=PL!J{PR['B']['apop']}")
    V.cell(r_apop30, 2, f"=PL!J{PR['A']['apop']}"); V.cell(r_apop30, 3, f"=PL!J{PR['B']['apop']}"); V.cell(r_apop30, 4, f"=PL!J{PR['C']['apop']}")
    r_fl30 = vr; V.cell(vr, 1, "Apollo Go 期末等效車隊 FY2030（台；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=PL!J{PR[s]['fl']}")
    vr += 1
    r_gpm30 = vr; V.cell(vr, 1, "Apollo Go 每付費英里毛利 FY2030（US$；價格 − 單位營運成本；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=PL!J{PR[s]['prc']}-PL!J{PR[s]['opx']}")
    vr += 2
    r_a1 = one("上檔歸因：實體 AI 分部（Apollo Go）貢獻", f"=B{r_dcft}/px")
    r_a3 = vr + 1
    r_a2 = one("上檔歸因：本業與其他（未調整倍數）貢獻", f"=B{r_cmpt}/px-1-B{r_a3}")
    r_a3 = one("上檔歸因：相對倍數調整貢獻", f"=(rel_k-1)/rel_k*(1-hd)*(w_A*B{r_core}+w_B*C{r_core}+w_C*D{r_core})/C{r_ads}/fx/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_cash = one("現價隱含：每 ADS 淨現金（2026-09-30 淨現金 ÷ ADS ÷ 匯率，美元）", f"=(cash_v-debt_v-lease_v)/C{r_ads}/fx", "現價與每 ADS 淨現金的差＝市場給各營運分部與投資的價值")
    r_mkt = one("現價隱含：營運分部與投資的價值（市值 − 淨現金 ＋ 少數股東，RMB m）", f"=px*C{r_ads}*fx-(cash_v-debt_v-lease_v)+mi_v")
    r_impm = one("現價隱含：本業 EV／EBIT（假設愛奇藝、Apollo Go、昆崙芯、長期投資照情境 B）", f"=(B{r_mkt}-C{r_iq}-C{r_apo}-C{r_lti}-C{r_kl})/{cf('B','gbxop',2027)}", "分母：情境 B FY2027 通用業務（不含 Apollo Go）營業利益")
    one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("集團 WACC／ke／Apollo Go 折現率／g", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(ra,"0.00%")&"／"&TEXT(g_tv,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS（美元）", f"=B{r_tp}/{cf('B','epsu',2027)}", "分母：模型情境 B FY2027")
    r_pe0 = one("現行前瞻 P/E：現價 ÷ 情境 B FY2027 EPS（美元）", f"=px/{cf('B','epsu',2027)}", "分母：模型情境 B FY2027（不是共識）")
    vr += 1
    r_dx = vr; V.cell(vr, 1, "對照（不進目標價）：整體 DCF 每 ADS（美元；情境 A／B／C）")
    for j, s in enumerate(SC):
        L = "BCD"[j]; fy = lambda y, k: cf(s, k, y)
        pv = "+".join(f"{fy(y,'fcff')}/(1+wx)^{y-2027+0.5}" for y in FC)
        tv = f"{fy(2035,'nopat')}*(1+g_tv)*(1-g_tv/wx)/(wx-g_tv)/(1+wx)^{len(FC)}"
        V.cell(vr, 2 + j, f"=(({pv}+{tv})*(1+wx)-{fy(2027,'fcff')}+{L}{r_lti}+{L}{r_kl}+{L}{r_nct}+{L}{r_nci})/{L}{r_ads}/fx")
    V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}"); V.cell(vr, 6, "整家公司 FCFF（含愛奇藝與 Apollo Go）以 wx 折現，加淨現金、投資與昆崙芯，減少數股東；不扣控股折價"); vr += 1
    r_dxs = one("對照：整體 DCF 對現價", f"=E{r_dx}/px-1"); r_dxd = one("對照：分部加總目標價 ÷ 整體 DCF − 1", f"=B{r_tp}/E{r_dx}-1")
    for r_ in (r_dxs, r_dxd): V[f"B{r_}"].number_format = "0.0%"
    for r_ in (r_up, r_a1, r_a2, r_a3, r_aprev, r_aprev30, r_apval, r_coreval, r_ncval): V[f"B{r_}"].number_format = "0.0%"
    for r_ in (r_tps, r_apps, r_cmps):
        for L in "BCDE": V[f"{L}{r_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 80; V.column_dimensions["F"].width = 60
    VR = dict(gint=r_gint, tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, core=r_core, iq=r_iq, apo=r_apo, lti=r_lti, gross=r_gross, hd=r_hd, nct=r_nct, nci=r_nci, eq=r_eq, ads=r_ads, apps=r_apps, cmps=r_cmps,
              pd2=r_pd2, gj=r_gj, vg=r_vg, sh=r_sh, seg0=r_seg0, seg1=r_seg1, apsw=r_apsw, aprev=r_aprev, aprev30=r_aprev30, apval=r_apval, coreval=r_coreval,
              ncval=r_ncval, apop30=r_apop30, fl30=r_fl30, gpm30=r_gpm30, cash=r_cash, mkt=r_mkt, impm=r_impm, wk=r_wk, kl=r_kl, dx=r_dx, dxs=r_dxs, dxd=r_dxd, pe=r_pe, pe0=r_pe0, gchk=r_gchk)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與資料商共識、賣方目標價、線 1a 對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "共識或線", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收 vs 共識（RMB m）", f"=PL!F{B_['rev']}", "=cons_rev26", "資料商估計（Simply Wall St，2026-12-02）"),
          ("FY2027 營收 vs 共識（RMB m）", f"=PL!G{B_['rev']}", "=cons_rev27", "同上"),
          ("FY2027 歸屬淨利 vs 共識盈餘（RMB m）", f"=PL!G{B_['ni']}", "=cons_ni27", "共識口徑未載明（GAAP 或 non-GAAP），只看方向"),
          ("Apollo Go 每付費英里單位營運成本 FY2026：模型 vs 線基準（US$）", f"=PL!F{B_['opx']}", "=opx_fy26", "線為百度／小馬平均；本模型直接採用"),
          ("Apollo Go FY2026 營收推算 vs 其他營收（RMB m）", f"=PL!F{B_['apo']}", f"=PL!F{B_['apo']}+PL!F{B_['oth']}", "Apollo Go 營收未揭露；推算值占其他營收的比例見 Q 頁"),
          ("加權目標價 vs 賣方平均目標價（US$）", "=tp", "=cons_tp", "賣方 30 位平均（2026-12-06 頁面；Interested-party）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，build_baidu.py 格點＋線性內插後驗證；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 64; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（build_baidu.py 以 LibreOffice 重算每一案例）；結果為常數快照。估值評等欄只看上檔空間"
    SE["A2"] = "說明：rel_k 基準即 1.00；WACC 9% 案例把集團 WACC 調到 9%（只影響 Apollo Go DCF）。參考資料列（F 節）只作對照，不進模型"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "In 頁輸入指紋（敏感度重算時）"; SE["D4"] = sens["fpsum"] if sens else 0
    SE["A5"] = "In 頁輸入指紋（本檔即時）"; SE["D5"] = f"=SUM(In!E4:E{last_in - 1})"
    SE["A6"] = "基準目標價（敏感度重算時）"; SE["D6"] = sens["base"]["tp"] if sens else 0
    SE["A7"] = "模型狀態"; SE["D7"] = f'=IF(AND(ABS(D5-D4)<=1E-6*MAX(1,ABS(D4)),ABS(tp-D6)<1E-6),"CURRENT","STALE")'
    hdr(SE, 9, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "實體 AI 分部每 ADS", "收支關卡（情境 B）", "估值評等", "讀法"])
    sr = 10
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]).number_format = "0.00"; SE.cell(sr, 5, f"=D{sr}/tp-1").number_format = "+0.0%;-0.0%"
            SE.cell(sr, 6, cs["dcf"]).number_format = "0.00"; SE.cell(sr, 7, cs["gate"]).number_format = "#,##0"
            SE.cell(sr, 8, f'=IF(D{sr}/px-1>0.5,"強力買進",IF(D{sr}/px-1>0.25,"買進",IF(D{sr}/px-1>=-0.25,"中立",IF(D{sr}/px-1>=-0.5,"放空","強力放空"))))')
            SE.cell(sr, 9, cs.get("note", "")); sr += 1
    SE.cell(sr + 1, 1, "註：相對基準欄以本檔 Val 頁加權目標價（即時）為分母；模型狀態 STALE 表示 In 頁改過、須重跑 build_baidu.py")
    for col, wd in zip("ABCDEFGHI", [50, 40, 24, 12, 10, 14, 14, 10, 50]): SE.column_dimensions[col].width = wd

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = f"對帳 — 本模型使用的線 1a 變數（{LINE_REL}；建置時讀值，不手打）與不一致處；實體 AI 占比摘要在最下方"
    hdr(RE, 2, ["變數", "線 ID 或儲存格", "線基準值", "線低／高", "本模型用法", "一致性", "標記", "影響本模型哪些儲存格"])
    rec = []
    for y in ANC:
        v, ref = lv(f"RT_PMD_CN_{y}"); lo, _ = lv(f"RT_PMD_CN_{y}", "C"); hi, _ = lv(f"RT_PMD_CN_{y}", "E")
        rec.append((f"中國每車每日付費英里 {y}", f"RT_PMD_CN_{y}（{ref}）", v, f"{lo}／{hi}", "基準 × 情境稼動率乘數；FY2026 用來把行駛里程換成等效車隊", "一致（基準直接讀線）", "Assumed", f"In pmd_fy{y % 100} → PL 每車每日付費英里"))
    for y in ANC:
        v, ref = lv(f"RT_OPPRICE_CN_{y}"); lo, _ = lv(f"RT_OPPRICE_CN_{y}", "C"); hi, _ = lv(f"RT_OPPRICE_CN_{y}", "E")
        rec.append((f"中國每付費英里價格 {y}", f"RT_OPPRICE_CN_{y}（{ref}）", v, f"{lo}／{hi}", "基準 × 價格乘數 × 線匯率 7.2", "一致（無校準：Apollo Go 營收未揭露，無法校準）", "Assumed", f"In prc_fy{y % 100} → PL Apollo Go 營收"))
    for y in range(2026, 2033):
        v, ref = lv(f"RT_OPEX_CN_{y}"); lo, _ = lv(f"RT_OPEX_CN_{y}", "C"); hi, _ = lv(f"RT_OPEX_CN_{y}", "E")
        rec.append((f"中國每付費英里單位營運成本 {y}", f"RT_OPEX_CN_{y}（{ref}）", round(v, 4), f"{lo:.3f}／{hi:.3f}", "線基準 × 情境成本乘數", "一致（無校準：分部成本未揭露）", "Derived", f"In opx_fy{y % 100} → PL Apollo Go 營運成本"))
    for y in ANC:
        v, ref = cv("CN_VEH", y)
        rec.append((f"中國單車取得成本 {y}", f"CN_VEH（{ref}）", v, "—", "自有車隊資本支出", "一致；不在下游取數頁（成本輸入頁）", "Interested-party", f"In vehc_fy{y % 100} → PL Apollo Go 車輛資本支出"))
    rec.append(("付費英里占總行駛英里 2026", f"CN_PAID（{r_paid}）", v_paid, "—", "把公司揭露的自駕行駛里程換成付費英里", "一致；不在下游取數頁", "Assumed", "In paid_fy26"))
    rec.append(("單車壽命里程 2026", f"CN_LIFE（{r_life}）", v_life, "—", "車輛經濟壽命換算", "一致；不在下游取數頁", "Assumed", "In veh_life"))
    for i_, lab in (("RT_CPM_CN_2026", "中國每付費英里全成本 2026（含研發攤提、平台）"), ("RT_CPM_CN_2030", "中國每付費英里全成本 2030")):
        v, ref = lv(i_); lo, _ = lv(i_, "C"); hi, _ = lv(i_, "E")
        rec.append((lab, f"{i_}（{ref}）", round(v, 4), f"{lo:.3f}／{hi:.3f}", "未用：本模型研發另以 ap_rd 分攤（Assumed 25 億元／年，線的 5 億美元／年作高案）", "口徑不同：線的研發分攤以車隊 5,000 台攤提", "Derived", "只作對照"))
    v, ref = lv("RT_YEAR_1USD_CN"); rec.append(("中國全成本跨 1 美元年份", f"RT_YEAR_1USD_CN（{ref}）", v, "—", "未用；對應指標＝Apollo Go 營業利益（Val 頁 FY2030）", "口徑不同", "Derived", "只作對照"))
    rec.append(("線 1a 中國營運商口徑", "成本輸入頁「中國（百度／小馬平均）」", "—", "—", "百度直接沿用平均值", "不一致風險：線把百度與小馬平均，百度規模較大，單位成本可能較低（未校準）", "Assumed", "PL Apollo Go 全部列"))
    for i_, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i_, 1 + j, v)
    i_ = 3 + len(rec) + 1
    RE.cell(i_, 1, "實體 AI 占比摘要（第五批補充第 2 節第 3 點）").font = BOLD; i_ += 1
    summ = [("Apollo Go 占營收 FY2026（模型推算）", f"=Val!B{r_aprev}"), ("Apollo Go 占營收 FY2030（情境 B）", f"=Val!B{r_aprev30}"),
            ("Apollo Go 占股權價值（情境 B）", f"=Val!B{r_apval}"), ("本業占股權價值（情境 B）", f"=Val!B{r_coreval}"),
            ("淨現金占股權價值（情境 B）", f"=Val!B{r_ncval}"), ("Apollo Go 從情境 C 到 A 的每 ADS 變動（美元）", f"=Val!B{r_apsw}")]
    for lab, f in summ:
        RE.cell(i_, 1, lab); RE.cell(i_, 3, f); i_ += 1
    RE.cell(i_, 1, "評等主要由本業（通用業務不含 Apollo Go）的倍數與利益率、以及淨現金決定；Apollo Go 在三個情境下都是小數字，評等不反映 Robotaxi 前景。")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["B"].width = 36; RE.column_dimensions["E"].width = 50; RE.column_dimensions["F"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("線上行銷持續下滑（AI 搜尋改版、廣告預算轉移）", "是（goms 三情境與 Sens）", "本業價值主驅動", "季度線上行銷營收"),
             ("AI 晶片取得受限（美國出口管制）影響 AI 雲成長與資本支出", "部分（goth、cxn 情境）", "情境 C 與 Sens", "AI 雲基礎設施營收年增、資本支出"),
             ("Robotaxi 事故與法規（單一事故導致城市停運；2026-03 武漢系統故障停運）", "否", "事件型、不可量化；Apollo Go 價值占比小", "城市許可、事故通報"),
             ("美中監管（ADR 退市、對中國自駕技術限制）", "否", "事件型", "美國商務部規則、HFCAA 名單"),
             ("長期資產減損再發生（FY2025 減損 16,190）", "否", "事件型；不影響現金流", "季報減損科目"),
             ("長期投資與上市持股市值波動", "部分（lti_k）", "帳面值計入比例", "季報長期投資、權益法損益"),
             ("雙重股權結構與控股折價", "是（hd）", "Assumed 10%（0–20%）", "股東回饋政策（股利、買回）")]
    for i_, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i_, 1 + j, v)
    i_ = 3 + len(risks) + 1
    RK.cell(i_, 1, "未找到／未取得清單（「未找到」＝查過沒有公開資料；「未取得」＝有資料但本輪未取得原文）").font = BOLD; i_ += 1
    hdr(RK, i_, ["項目", "狀態", "替代做法", "下次怎麼補"]); i_ += 1
    miss = [("Apollo Go 營收、車隊、每趟價格、分部損益", "未找到（公司未揭露）", "以自駕行駛里程 × 線的付費占比與每英里價格推算", "財報新聞稿、投資人日"),
            ("網易、京東、Alphabet 倍數", "未納入（本庫沒有網易、京東模型；Alphabet 市場與規模不同）", "用本庫騰訊、阿里巴巴、快手、拼多多四家", "新增模型後併入"),
            ("昆崙芯財務與持股原文", "未取得（公開說明書未公布）", "以私募與報導的上市目標設區間", "港交所公開說明書"),
            ("愛奇藝 2026-11-20 報價", "未取得（收盤檔沒有）", "EV／營收區間 Assumed", "加入 IQ 收盤"),
            ("FY2023、FY2025 線上行銷全年拆分", "未取得", "PL 子列只列 FY2024 與預測期", "20-F 營收拆分附註"),
            ("首次股利", "已取得（2027-01-29／02-03 支付，2026-12-10 公告）", "FY2026 為 0；FY2027 起配息率 20%（0–40%）已涵蓋", "公司 6-K"),
            ("上市持股逐檔市值", "未取得", "長期投資以帳面值 × 70% 計", "20-F 投資附註"),
            ("中國國家風險溢酬原文", "未取得", "Assumed 0.9%（0.6–1.2%）", "Damodaran 國家風險表"),
            ("愛奇藝持股比例原文", "未取得（資料商 45.14%）", "Interested-party", "20-F 主要股東與子公司附註")]
    for row in miss:
        for j, v in enumerate(row): RK.cell(i_, 1 + j, v)
        i_ += 1
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i_, s_ in enumerate([Q326, Q226, Q425, Q424, SRC36, SA, SW, SWIQ, CITI, YCL, UST, LN + "（下游取數、成本輸入、每英里價格頁）"], 1):
        SO.cell(i_, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"百度 Baidu（BIDU；港股 9888.HK）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-24（Q3 財報 2026-11-16、首次股利公告 2026-12-10）；成品日 2026-12-30；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 美元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：百度的股權價值（情境 B）約三分之二來自淨現金，未上市的昆崙芯與長期投資合計約三成，本業約四分之一，另有控股折價等減項。本業的線上行銷仍在下滑、第三季利益率只有 2.7%，AI 雲還補不上。所以買進的理由是「股價接近淨現金，市場幾乎沒有給本業價值」，不是本業成長；少了昆崙芯，或利益率停在第三季，就是中立。Apollo Go（Robotaxi）營收占比不到 1%，三個情境到 FY2035 都還沒有轉正，對每股價值影響小"
    RD["A4"] = (f'="在本業 EV／EBIT "&TEXT(mult_B,"0.0")&" 倍（情境 B）、通用業務利益率 "&TEXT(gbm_run,"0.0%")&"、昆崙芯 100% 價值 "&TEXT(kl_v_B/1000,"0")&" 十億元、Apollo Go 照線 1a 中國基準的假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 美元（實體 AI 分部 "&TEXT(Val!B{r_dcft},"0.00")&"、其餘 "&TEXT(Val!B{r_cmpt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 FCFF 扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級，美元）"&Val!B{r_bnd}&"。上檔歸因：實體 AI 分部 "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、本業與其他 "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = (f'="實體 AI 占比：Apollo Go 占營收 FY2026 "&TEXT(Val!B{r_aprev},"0.00%")&"、FY2030 "&TEXT(Val!B{r_aprev30},"0.00%")&"；占股權價值（情境 B）"&TEXT(Val!B{r_apval},"0.0%")&"；本業占 "&TEXT(Val!B{r_coreval},"0.0%")&"、淨現金占 "&TEXT(Val!B{r_ncval},"0.0%")&"；Apollo Go 從情境 C 到 A 使每 ADS 變動 "&TEXT(Val!B{r_apsw},"0.00")&" 美元"')
    RD["A7"] = "失效條件（可觀察）：線上行銷單季年減幅擴大到 25% 以上；AI 雲基礎設施單季年增跌破 30%；通用業務營業利益率（不含減損）連兩季低於 7%（第三季已是 2.7%，第四季再低於 7% 就成立）；資本支出 ÷ 營收連兩季高於 25% 且營業現金流未同步增加；昆崙芯以低於 210 億元的估值募資或撤回上市"
    RD["A8"] = "範圍：整家公司損益照常做；估值用分部加總。評等主要由本業決定，不反映 Robotaxi 前景。Apollo Go 營收、車隊、分部損益公司都未揭露，以自駕行駛里程 × 線 1a 每英里經濟推算；不讀 Siliconomics／Tokenomics／Wattonomics"
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
LO = "file://" + os.path.join(tempfile.gettempdir(), "lo_baidu")   # LibreOffice 隔離設定檔
def recalc_many(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(paths), 20):
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={LO}", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir] + paths[i:i + 20],
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=170)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_baidu"], stderr=subprocess.DEVNULL)
                if attempt == 1: raise
    return [os.path.join(outdir, os.path.basename(p)) for p in paths]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value, wacc=wb["DCF"]["B7"].value)
    if DR:
        I = wb["In"]; w = {}; hd = None; ads = V[f"C{VR['ads']}"].value; fx = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "hd": hd = row[4]
            if row[0] == "fx": fx = row[4]
        alt = 0.0
        for i, s in enumerate(SC):
            a_alt = wb["DCF"][f"B{DR[s]['alt']}"].value; a0 = V[f"{'BCD'[i]}{VR['apo']}"].value
            dv = (a_alt * (1 - (hd if a_alt > 0 else 0)) - a0 * (1 - (hd if a0 > 0 else 0))) / ads / fx
            alt += w[s] * (V[f"{'BCD'[i]}{VR['tps']}"].value + dv)
        d["alt_tp"] = alt
    return d

def run_cases(ovs):
    d = tempfile.mkdtemp(prefix="baidu_"); paths = []; meta = {}
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p); meta[p] = (tag, VR, DR)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {}
    for p, o in zip(paths, outs):
        tag, VR, DR = meta[p]; res[tag] = read_vals(o, VR, DR if tag == "base" else None)
    shutil.rmtree(d, ignore_errors=True)
    return res

def in_val(k, col):
    for row in ROWS:
        if row[0] == k: return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

CASES = [("g_anc", "FY2026 第四季營收錨點"), ("cx_q4", "FY2026 第四季資本支出"), ("ak_fy26", "FY2026 自駕行駛里程"),
         ("fgn_B", "等效車隊年增 FY2027（情境 B）"), ("fg_B", "等效車隊年增 FY2028–30（情境 B）"), ("fglt_B", "等效車隊年增 FY2031–35（情境 B）"),
         ("um_B", "稼動率乘數（情境 B）"), ("pm_B", "價格乘數（情境 B）"), ("om_B", "營運成本乘數（情境 B）"), ("veh_life", "車輛經濟壽命"),
         ("ap_rd", "Apollo Go 研發分攤（本業同時重算）"), ("ap_rdg", "Apollo Go 研發分攤年增"), ("own_r", "自有車隊比例"),
         ("goms_B", "線上行銷年增 FY2027（情境 B）"), ("gomsm_B", "線上行銷年增 FY2028–30（情境 B）"), ("gomsl_B", "線上行銷年增 FY2031–35（情境 B）"),
         ("goth_B", "其他營收年增 FY2027（情境 B）"), ("gothm_B", "其他營收年增 FY2028–30（情境 B）"), ("gothl_B", "其他營收年增 FY2031–35（情境 B）"),
         ("giq_B", "愛奇藝營收年增（情境 B）"), ("mdl_B", "通用業務利益率變動（情境 B）"), ("iqm_B", "愛奇藝營業利益率（情境 B）"),
         ("cxn_B", "資本支出 ÷ 營收 FY2027（情境 B）"), ("cx_lt", "資本支出 ÷ 營收 FY2029 起"), ("fc_wc", "營運資金 ÷ 營收增量"), ("tax_w", "有效稅率"),
         ("yld", "淨現金收益率"), ("eqo", "其他業外"), ("div_r", "配息率"), ("div_fy26", "FY2026 已付股利"), ("dil_g", "股數年變動"),
         ("ltd_k", "長期定存與持有至到期計入比例（低＝不計）"), ("lti_k", "長期投資計入比例"), ("hd", "控股折價"), ("mult_B", "本業 EV／EBIT 倍數（情境 B）"), ("evsq_B", "愛奇藝 EV／營收（情境 B）"),
         ("erp", "ERP"), ("crp", "中國國家風險溢酬"), ("beta", "β"), ("ap_prem", "Apollo Go 折現率溢酬"), ("g_cap", "永續成長率上限"),
         ("ronic_sp", "RONIC − 折現率"), ("wacc_adj", "WACC ±1pt"),
         ("gbm_q4", "通用業務利益率 FY2026 第四季"), ("gbm_run", "通用業務利益率起點 FY2027 起"), ("kl_v_B", "昆崙芯 100% 股權價值（情境 B）")]

def readme(path, VR, PR, DR, bid, sens, revs, checks, extra):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f2 = lambda x: f"{x:,.2f}"; f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, 400) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted([c for c in sens["cases"]], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    def rvf(r): return r["val"] if isinstance(r["val"], str) else f"{r['val']:.4g}"
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {rvf(r)} | {r['base']} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=YRS):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else ("—" if v is None else str(v)))
        return " | ".join(out)
    YS = list(range(2023, 2031))
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['core'])))} | {f0(g(chr(66+i)+str(VR['iq'])))} | {f0(g(chr(66+i)+str(VR['apo'])))} | {f0(g(chr(66+i)+str(VR['nct'])))} | {f2(g(chr(66+i)+str(VR['apps'])))} | {f2(g(chr(66+i)+str(VR['tps'])))} | {f0(g(chr(66+i)+str(VR['gate'])))} |" for i, s in enumerate(SC))
    segt = "\n".join(f"| {V.cell(r, 1).value.replace('分部表：', '')} | {f0(V.cell(r, 2).value)} | {f2(V.cell(r, 3).value)} | {V.cell(r, 4).value*100:.1f}% | {V.cell(r, 5).value or ''} | {V.cell(r, 6).value or ''} |" for r in range(VR['seg0'], VR['seg1'] + 1))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    unstable = [c for c in sens["cases"] if c["rt"] != g(f"B{VR['rt']}")]
    gneg = [c for c in sens["cases"] if c["gate"] is not None and (c["gate"] < 0) != (g(f"C{VR['gate']}") < 0)]
    chk = "\n".join(f"- `{c[0]}`：{c[1]}" for c in checks)
    w9 = extra["w9"]
    txt = f"""# physical_ai/baidu — 百度 Baidu（BIDU；港股 9888.HK）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

Nasdaq ADS（1 ADS＝8 股 A 類普通股，美元報價）；港交所 9888.HK。財報 US GAAP、人民幣；模型金額百萬人民幣，目標價以股價基準日匯率（CNY=X {inv('fx')}）換成美元／ADS。線 1 Robotaxi（線 1a 最新版 `{LINE_REL}`）。本 README 的數字由 `build_baidu.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 大型集團：實體 AI 占比與評等由誰決定（先讀）
- **{RD['A6'].value}**。
- **評等主要由本業決定，不反映 Robotaxi 前景。** 本業（通用業務不含 Apollo Go：線上行銷＋AI 雲與其他）占情境 B 股權價值 {g(f"B{VR['coreval']}")*100:.1f}%，淨現金占 {g(f"B{VR['ncval']}")*100:.1f}%；Apollo Go 占 {g(f"B{VR['apval']}")*100:.1f}%。
- Apollo Go 的營收、車隊與分部損益公司都未揭露（未找到）。本模型以公司揭露的自駕行駛里程（FY2026 約 {inv('ak_fy26'):.0f} 百萬公里）× 線 1a 付費占比與每英里價格推算 FY2026 營收約 {P['F'+str(PR['B']['apo'])].value:,.0f} 百萬元（占其他營收 {wb['Q']['F15'].value*100:.1f}%）。這是「推算」，不是揭露值。
- Apollo Go 分部價值為{'負' if g(f"C{VR['apo']}") < 0 else '正'}（情境 B {f0(g(f"C{VR['apo']}"))} 百萬元）：研發分攤（Assumed {inv('ap_rd'):,.0f} 百萬元／年）在線 1a 的每英里毛利下要很大車隊才能攤回。研發分攤同時從本業扣除再加到 Apollo Go，兩者一起重算，改分攤只在本業倍數與 Apollo Go 折現率之間移動價值（Sens `ap_rd`）。
- 統一口徑：相對倍數係數 1.00（未調整：缺同期歷史倍數）；少數股東權益以帳面值扣除；WACC 負債只算有息借款與租賃；β 兩來源（stockanalysis 0.63、Simply Wall St 0.58，Blume 調整後中位數 {inv('beta'):.3f}）；收支關卡＝FY2026–FY2030 情境 B FCFF 扣股利。
- **WACC 9% 時的評等：** 集團 WACC 由 {extra['wacc0']*100:.2f}% 調到 9%（只影響 Apollo Go DCF）→ 加權目標價 {f2(w9['tp'])} 美元、上檔 {pc(w9['tp']/inv('px')-1)}、估值評等 {rating(w9['tp']/inv('px')-1)}。

## 未找到與限制（先讀）
- **本業倍數（v0.2 改）：** 情境 C／B／A＝{inv('mult_C'):.1f}／{inv('mult_B'):.1f}／{inv('mult_A'):.1f} 倍，取本庫騰訊、阿里巴巴、拼多多、快手四個模型 2026-12-23 收盤的 EV ÷ 2027 年營業利益（10.2、5.8、3.5、1.2）的最高、中位數、最低；分母是本庫預估。這是「現在股價 ÷ 明年獲利」，目標價在 12 個月後，所以乘 FY2028 營業利益（乘 FY2027 是少算一年）。倍數一倍約等於每 ADS {extra['mult_step']:.2f} 美元。前版自設 5／7／9 倍、乘 FY2027。
- **本業利益率（v0.2 改）：** 第三季通用業務營業利益率只有 2.7%（non-GAAP 6.8%），前版用前三季平均 9.5% 外推。改為第四季沿用第三季實績、FY2027 起點 {inv('gbm_run'):.1%}（2.7%–9.5%，Assumed）。
- **昆崙芯（v0.2 新增）：** 持股 {inv('kl_own'):.2%}，100% 價值 210／396／1,000 億元，扣 10% 控股折價。基準＝最近一輪私募的營收倍數 6.0 倍 × 2026 年營收約 66 億元（野村預測，媒體轉述）；保守＝私募價本身；樂觀＝報導的上市目標下限（賣方開價，不是成交價）。2026 年 6 月另有 500 億美元的報導，路透無法證實，不採用。上市 2026 年 11 月仍待證監會備案，百度否認延到 2027 年的報導。三個數字差近五倍，這一項本身就足以決定買進或中立。少數股東權益仍以帳面值全額扣除（可能含昆崙芯外部股東，偏保守）。
- **「收支不足」怎麼讀：** 情境 B FY2026–FY2030 自由現金流扣股利合計 {f0(g(f"C{VR['gate']}"))} 百萬元，幾乎是零，依固定規則列為收支不足。這個口徑不含約 1,190 億元淨現金的利息收入；加回 FY2027–FY2030 稅後利息後是 {f0(g(f"B{VR['gint']}"))} 百萬元，會通過。所以它不表示資金不夠，只表示本業現金流幾乎剛好被 AI 雲資本支出用完。判定規則沒有改，是否改口徑由使用者決定。
- **整體 DCF 核對（不進目標價）：** 以 {inv('wx'):.0%} 折現整家公司，情境加權每 ADS {g(f"E{VR['dx']}"):.2f} 美元，方向與分部加總相同；多出的價值來自 AI 雲 2030 年後的成長。
- **愛奇藝**以 EV／營收 Assumed 區間估值（參考 2026-12-04 市值 4.14 億美元，報價日未取得）；愛奇藝現金與負債已在合併淨現金內。
- **長期投資**以帳面值 43,127 百萬元 × 計入比例 {inv('lti_k'):.0%}（上市持股市值未逐檔取得）。租賃負債 9,454 百萬元（流動 3,875＋非流動 5,579，Q3'26 6-K，Verified）計入淨負債與 WACC。
- **淨現金口徑：** 現金 31,013＋短期投資 155,331＋長期定存與持有至到期 47,357 − 有息負債 − 租賃；受限現金 199 不計（DCF 標準規格 3a）。長期定存與持有至到期維持計入：公司 Q3 新聞稿「現金與投資合計 2,766 億元」口徑含此項，規格 3a 也計入原始到期日超過 90 天的定存；資料商（stockanalysis）淨現金不含此項，故另列 Sens 案「不計長期定存」（`ltd_k`＝0）：加權目標價 {extra['ltd0']['tp']:.2f} 美元、估值評等 {rating(extra['ltd0']['tp']/inv('px')-1)}。
- **少數股東權益**以帳面值扣除，含可贖回少數股東權益（夾層權益）12,699：合計 {inv('mi_v'):,.0f} 百萬元。
- **愛奇藝估值口徑：** 以愛奇藝 100% 的 EV（EV／營收 × FY2027 營收）計入，愛奇藝自己的現金與負債已在合併淨現金內，再扣帳面少數股東權益；資料商的 45.14% 持股比例不用於估值，只用於推算少數股東損益。
- **Apollo Go 終值不自洽：** 三個情境 FY2035 的 Apollo Go 營業利益都為負，終值靠下限 0（DCF 頁已逐情境標示「終值假設不自洽，該情境 DCF 不作估值依據」）；分部價值只反映明確期虧損的現值，是下緣讀法。
- **首次股利：** 2026-12-10 公告首次股利每 ADS 0.44 美元（合計約 1.5 億美元、約 10 億元人民幣），2027-01-29（普通股）與 2027-02-03（ADS）支付；FY2026 已付股利取 0，由 FY2027 起配息率 20% 涵蓋，高案 3,000 百萬元。
- 買回 US$50 億（至 2028 年底）未建模（股數持平、現金不扣）。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{extra['names_n']} 個名稱，不合規 {extra['names_bad']} 個。
- 收支關卡公式檢查（第四批補充第 7 點）：{extra['gate_txt']}；Val 頁另有逐格相加的核對列（應為 0）。
- 未做：未參與製作的代理獨立核對（Project 規則第 10 條，待主代理安排）；display_check.json 未建。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

**區間穩健性：{'不穩健' if unstable else '穩健'}。** 單一輸入取敏感度低／高值或只看單一情境時，{len(unstable)} 案的估值評等不同於基準（{g(f"B{VR['rt']}")}）：{'；'.join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f2(c['tp'])}）" for c in unstable[:12])}{'……' if len(unstable) > 12 else ''}。評等只在點值成立的部分應視為判斷題。收支關卡（情境 B）在 {len(gneg)} 個案例改變正負號。

## 估值（評價日 2026-12-31；目標時點 2027-12-24；RMB m，每 ADS 為美元）
| 情境 | 本業 EV | 愛奇藝 EV | Apollo Go DCF | 目標時點淨現金 | 實體 AI 每 ADS | 情境目標價 | 收支關卡 FY26–30 |
|---|---|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 美元／ADS**（實體 AI 分部 {f2(dcf)}、本業與其他 {f2(cmp_)}），現價 {f2(inv('px'))}（{inv('px_date'):%Y-%m-%d} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {f0(g(f"C{VR['gate']}"))} 百萬元）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 折現：{g(f"B{VR['wk']}")}（集團 WACC／ke／Apollo Go 折現率／g）。隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍；現行 {g(f"B{VR['pe0']}"):.1f} 倍（分母為模型情境 B，不是共識）。
- 現價隱含：每 ADS 淨現金 {f2(g(f"B{VR['cash']}"))} 美元（2026-09-30）；營運分部與投資合計 {f0(g(f"B{VR['mkt']}"))} 百萬元；若愛奇藝、Apollo Go、長期投資照情境 B，現價隱含本業 EV／EBIT {g(f"B{VR['impm']}"):.1f} 倍。
- 現價檢核：csv 2026-11-20 BIDU 收盤 61.90 美元；同檔 9888.HK 64.05 港元 × 8 ÷ 7.8426 ＝ 65.34 美元（差約 5%，港股與 ADS 收盤時差）；stockanalysis 2026-12-04 收盤 62.47。量級一致，照 csv 建模。

### 分部表（情境 B）
| 分部或項目 | 價值（RMB m） | 每 ADS（美元） | 占總價值 | 方法 | 來源標記 |
|---|---|---|---|---|---|
{segt}

## 營收分部與標準損益（情境 B；RMB m）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 線上行銷 | {yr('B','oms','{:,.0f}',YS)} |
| 其他：AI 雲與其他（不含 Apollo Go） | {yr('B','oth','{:,.0f}',YS)} |
| 其他：Apollo Go（命題模組） | {yr('B','apo','{:,.0f}',YS)} |
| 百度通用業務 | {yr('B','gb','{:,.0f}',YS)} |
| 愛奇藝 | {yr('B','iq','{:,.0f}',YS)} |
| 營收 | {yr('B','rev','{:,.0f}',YS)} |
| 營業利益 | {yr('B','op','{:,.0f}',YS)} |
| 營業利益率 | {yr('B','opm','{:.1%}',YS)} |
| 歸屬百度淨利 | {yr('B','ni','{:,.0f}',YS)} |
| EPS（美元／ADS） | {yr('B','epsu','{:.2f}',YS)} |
| Apollo Go 等效車隊（台） | {yr('B','fl','{:,.0f}',YS)} |
| Apollo Go 營業利益 | {yr('B','apop','{:,.0f}',YS)} |
| 資本支出 | {yr('B','cx','{:,.0f}',YS)} |
| FCFF | {yr('B','fcff','{:,.0f}',YS)} |
| FCFF 扣股利 | {yr('B','fcfad','{:,.0f}',YS)} |

- FY2023–FY2025 實績（FY2025 營業虧損來自長期資產減損 16,190）；FY2026＝前三季實績＋第四季假設；FY2027 起為模型。FY2023、FY2025 線上行銷全年拆分未取得，子列只列 FY2024 與預測期。
- 命題模組：Apollo Go 營收＝平均等效車隊 × 每車日付費英里（線 1a 中國基準 × 稼動率乘數）× 365 × 每英里價格（線基準 × 價格乘數）× 7.2（線的匯率）；營業利益＝營收 − 付費英里 × 單位營運成本 × 7.2 − 研發分攤。
- 通用業務（不含 Apollo Go）營業利益率以 In 頁 gbm_run 扣除 Apollo Go 虧損推得的起點，FY2029 前線性加上情境變動（A／B／C：{inv('mdl_A'):+.0%}／{inv('mdl_B'):+.0%}／{inv('mdl_C'):+.0%}）。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 線上行銷年增（A／B／C）：FY2027 {inv('goms_A'):.0%}／{inv('goms_B'):.0%}／{inv('goms_C'):.0%}；FY2028–30 {inv('gomsm_A'):.0%}／{inv('gomsm_B'):.0%}／{inv('gomsm_C'):.0%}；FY2031–35 {inv('gomsl_A'):.0%}／{inv('gomsl_B'):.0%}／{inv('gomsl_C'):.0%}。
- 其他營收（不含 Apollo Go）年增：FY2027 {inv('goth_A'):.0%}／{inv('goth_B'):.0%}／{inv('goth_C'):.0%}；FY2028–30 {inv('gothm_A'):.0%}／{inv('gothm_B'):.0%}／{inv('gothm_C'):.0%}；FY2031–35 {inv('gothl_A'):.0%}／{inv('gothl_B'):.0%}／{inv('gothl_C'):.0%}。愛奇藝 {inv('giq_A'):.0%}／{inv('giq_B'):.0%}／{inv('giq_C'):.0%}。
- Apollo Go 等效車隊年增：FY2027 {inv('fgn_A'):.0%}／{inv('fgn_B'):.0%}／{inv('fgn_C'):.0%}；FY2028–30 {inv('fg_A'):.0%}／{inv('fg_B'):.0%}／{inv('fg_C'):.0%}；FY2031–35 {inv('fglt_A'):.0%}／{inv('fglt_B'):.0%}／{inv('fglt_C'):.0%}；稼動率乘數 {inv('um_A'):.2f}／1.00／{inv('um_C'):.2f}；價格乘數 1.00／1.00／0.85；成本乘數 0.75／1.00／1.40。
- 資本支出 ÷ 營收：FY2027 {inv('cxn_A'):.0%}／{inv('cxn_B'):.0%}／{inv('cxn_C'):.0%}，FY2029 起 {inv('cx_lt'):.0%}；營運資金 10% × 營收增量；稅率 20%；配息率 20%（FY2027 起）。
- 折現：rf 5.00%（逾期，跨模型一致）、β {inv('beta'):.3f}、ERP 5%、中國 CRP 0.9%、kd＝rf＋0.5pt；Apollo Go 折現率＝集團 WACC＋{inv('ap_prem'):.0%}；g＝3%、RONIC＝折現率；Apollo Go 終值下限 0。
- 評價日股數：Q3'26 稀釋加權 2,743 百萬股（{2743/8:,.1f} 百萬 ADS）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 本業 EV／EBIT 倍數（mult） | 中國網路同業前瞻倍數、百度買回與股利 |
| 線上行銷年增（goms、gomsm） | 季度線上行銷營收（Q3'26 年減 {abs(wb['Q']['F13'].value)*100:.0f}%） |
| 昆崙芯估值（kl_v） | 港交所公開說明書、定價或新一輪募資 |
| 通用業務利益率（gbm_run、gbm_q4、mdl） | 季度通用業務營業利益（不含減損）、non-GAAP 營業利益 |
| 其他營收年增（goth、gothm） | AI 雲基礎設施營收（Q3'26 8.2 十億元，年增 94%） |
| 資本支出（cxn、cx_lt） | 季度資本支出（Q2'26 11,390、Q3'26 7,349） |
| Apollo Go 車隊與每英里經濟（fgn、fg、pm、om、ap_rd） | 季度自駕行駛里程、全無人單量、城市數；公司首次揭露 Apollo Go 營收或單位經濟 |

失效條件：{RD['A7'].value[len('失效條件（可觀察）：'):]}。重判觸發：收盤檔加入中國網路同業後，以同日報價重算本業倍數；公司首次揭露 Apollo Go 營收或車隊。

**結論主要建立在 Assumed 輸入上：** 各業務成長與利益率、昆崙芯估值、資本支出比率、控股折價皆為 Assumed；Apollo Go 讀線 1a（線本身標 Assumed／Derived）。Verified 的只有歷史財報、資產負債表、股數、股價與匯率。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 實體 AI 每 ADS | 收支關卡（B） | 估值評等 |
|---|---|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {f2(c['dcf'])} | {f0(c['gate'])} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁（含各案例的情境 B 收支關卡）；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算，格點內插後驗證；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線 1a；xlsx「對帳」頁）
讀入：`RT_PMD_CN_*`（每車每日付費英里）、`RT_OPPRICE_CN_*`（每英里價格）、`RT_OPEX_CN_2026–2032`（單位營運成本）；成本輸入頁 `CN_VEH`（車價）、`CN_PAID`（付費占比）、`CN_LIFE`（壽命里程）——後三者不在下游取數頁；每英里價格頁 A14 的匯率 7.2。對照未用：`RT_CPM_CN_*`（全成本含線的研發分攤）、`RT_YEAR_1USD_CN`。
不一致處：(1) 線 1a 的中國口徑是百度／小馬平均，本模型直接用於百度，未校準（Apollo Go 營收與成本未揭露，無法校準）；(2) 線全成本的研發分攤（5 億美元／年、車隊 5,000 台）不用，改用 Apollo Go 研發分攤 Assumed {inv('ap_rd'):,.0f} 百萬元／年（線值作高案）；(3) FY2026 等效車隊由公司揭露的行駛里程與線稼動率換算，不是公司揭露的車隊數（未找到）。以上不在本模型靜默修改線值。

## 核對（建置時執行）
{chk}

## 檔案
- `build_baidu.py`：建置＋整本重算 Sens／反解＋產生本 README、`segments.json`、`sens.json`，並跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.4（2026-12-30）：依外部稽核改兩處，營運假設未改。(1) 人民幣匯率接上每週換價（前版股價已換到 12-24，匯率停在 11-20 的 6.6665）；(2) 首次股利的金額與支付日改為公司公告。現價 {f2(inv('px'))}、匯率 {inv('fx')}：加權目標價 84.00 → {f2(tp)} 美元、上檔 +32.5% → {pc(up)}（同一收盤），估值評等 {g(f"B{VR['rt']}")}、投資建議 {g(f"B{VR['rec']}")}。
- v0.3（2026-12-26）：線 1a 改讀 v0.3（中國遠端人車比與每英里價格依小馬資料推估，二手轉述）。加權目標價 84.30 → 84.00 美元、上檔 +32.9% → +32.5%（同為 2026-12-24 收盤），評等買進不變。
- v0.2（2026-12-24）：第四季與 FY2027 起的通用業務利益率改用最近一季與最近兩季實績（9.5% → 6.0%）；本業倍數改用本庫四家同業中位數（7.0 → 4.7 倍），乘的年度由 FY2027 改為 FY2028；補入昆崙芯持股；加整體 DCF 核對。現價 {f2(inv('px'))}（{inv('px_date'):%Y-%m-%d} 收盤）、加權目標價 84.30、上檔 +32.9%、估值評等買進；前版（v0.1）同一收盤是 86.99 美元、+38.4%、買進。
- v0.1（2026-12-07）：初版；以 2026-11-20 收盤 61.90 美元建模。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


def name_scan(X):
    import re
    wb = openpyxl.load_workbook(X)
    names = list(wb.defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return len(names), bad


def main():
    if "--raw" in sys.argv:
        ov = json.loads(os.environ.get("BAIDU_OVERRIDE", "{}"))
        build(sys.argv[sys.argv.index("--raw") + 1], ov); return
    px0 = in_val("px", "base")
    ovs = [("base", {})]
    beta_b = (0.67 * 0.63 + 0.33 + 0.67 * 0.58 + 0.33) / 2
    meta = {}
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if v is None: continue
            b_ = in_val(k, "base")
            if k == "beta": b_ = beta_b
            if isinstance(b_, (int, float)) and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; ovs.append((tag, {k: v}))
            meta[tag] = dict(drv=drv + ("（低）" if side == "lo" else "（高）"), set=f"{k}＝{v:.4g}", key=k)
    for s in SC:
        tag = f"only_{s}"; ovs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
        meta[tag] = dict(drv=f"只看情境 {s}", set=f"w_{s}＝1，其餘 0", key=f"w_{s}")
    res = run_cases(ovs); base = res["base"]; print("基準", base)
    # WACC 9% 案例
    w9a = 0.09 - base["wacc"]
    r9 = run_cases([("w9", {"wacc_adj": w9a})])["w9"]
    cases = []
    for tag, _ in ovs[1:]:
        r = res[tag]; m = meta[tag]
        note = "整本重算；本業倍數基礎同時重算" if m["key"] == "ap_rd" else ""
        cases.append(dict(m, tp=r["tp"], dcf=r["dcf"], cmp=r["cmp"], up=r["up"], gate=r["gate"], rt=rating(r["up"]), note=note))
    cases.append(dict(drv="集團 WACC＝9%（README 統一口徑）", set=f"wacc_adj＝{w9a:.4f}", key="wacc_adj", tp=r9["tp"], dcf=r9["dcf"], cmp=r9["cmp"], up=r9["up"], gate=r9["gate"], rt=rating(r9["up"]), note="只影響 Apollo Go DCF"))
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1
    cases.append(dict(drv="終值替代法（Apollo Go 終值＝FCFF(FY2035)×(1＋g)÷(r − g)，下限 0）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=None, cmp=None, up=up_, gate=base["gate"], rt=rating(up_), note="不改輸入；以 DCF 頁替代法列換算"))
    for c in cases:
        if c["dcf"] is None: c["dcf"] = base["dcf"]; c["cmp"] = base["cmp"]
    # 反解
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    targets = [("目標價＝現價（上檔 0%）", 0.0)]
    if upper is not None: targets.append((f"升一級邊界（上檔 {upper:+.0%}）", upper))
    if lower is not None: targets.append((f"降一級邊界（上檔 {lower:+.0%}）", lower))
    RV = [("mult_B", 4.7, [1.0 + i for i in range(15)], "情境 B 本業 EV／EBIT 倍數（其他不變，整本重算；情境 A／C 不動）"),
          ("mdl_B", 0.0, [-0.10 + 0.0125 * i for i in range(17)], "情境 B 通用業務（不含 Apollo Go）利益率變動（FY2029 前到位；情境 A／C 不動）"),
          ("goms_B", -0.12, [-0.40 + 0.04 * i for i in range(14)], "情境 B 線上行銷 FY2027 年增（情境 A／C 不動）"),
          ("gbm_run", 0.06, [0.0 + 0.01 * i for i in range(16)], "FY2027 起通用業務營業利益率起點（三情境同動）"),
          ("fg_B", 0.40, [-0.2 + 0.2 * i for i in range(11)], "情境 B Apollo Go 等效車隊年增 FY2028–FY2030（情境 A／C 不動）")]
    revs = []
    for key, b0, grid, note in RV:
        gr = run_cases([(f"g{i}", {key: x}) for i, x in enumerate(grid)])
        ups = [gr[f"g{i}"]["up"] for i in range(len(grid))]
        sol = {}
        for lab, tgt in targets:
            x = None
            for i in range(len(grid) - 1):
                a, b = ups[i] - tgt, ups[i + 1] - tgt
                if a == 0: x = grid[i]; break
                if a * b < 0: x = grid[i] + (grid[i + 1] - grid[i]) * a / (a - b); break
            sol[lab] = x
        okl = [(j, lab, x) for j, (lab, x) in enumerate(sol.items()) if x is not None]
        ver = run_cases([(f"v{j}", {key: x}) for j, lab, x in okl]) if okl else {}
        vmap = {lab: ver[f"v{j}"] for j, lab, x in okl}
        for lab, tgt in targets:
            x = sol[lab]
            if x is None:
                revs.append(dict(label=lab, key=key, val=f"區間 {grid[0]:.2f}～{grid[-1]:.2f} 內無解", base=b0, note=note))
            else:
                revs.append(dict(label=lab, key=key, val=x, base=b0, note=note + f"；驗證上檔 {vmap[lab]['up']:+.1%}"))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint(), fpsum=0)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    bid = f"baidu-{VER}-{fingerprint()}"
    tmp = tempfile.mkdtemp(prefix="baiduf_"); raw = os.path.join(tmp, NAME)
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o0"))[0]
    sens["fpsum"] = openpyxl.load_workbook(out, data_only=True)["Sens"]["D5"].value
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    X = os.path.join(dist, NAME)
    shutil.copy(out, X)
    wbv = openpyxl.load_workbook(X, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("模型狀態", wbv["Sens"]["D7"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    # 收支關卡公式檢查
    wbf = openpyxl.load_workbook(X)
    gt = []
    for j, s in enumerate(SC):
        f = wbf["Val"][f"{'BCD'[j]}{VR['gate']}"].value; v = wbv["Val"][f"{'BCD'[j]}{VR['gate']}"].value
        rr_ = PR[s]['fcfad']; s5 = sum(wbv["PL"][f"{L}{rr_}"].value for L in "FGHIJ")
        gt.append(f"情境 {s} `{f}`＝{v:,.0f}（PL 五格相加 {s5:,.0f}）")
    nn, bad = name_scan(X)
    # 單位：倍數一倍 ≈ 每 ADS 美元
    mstep = wbv["PL"][f"H{PR['B']['gbxop']}"].value * 0.5 * (1 - in_val("hd", "base")) / (2743 / 8) / in_val("fx", "base")
    extra = dict(ltd0=res["ltd_k_lo"], w9=r9, wacc0=base["wacc"], gate_txt="；".join(gt), names_n=nn, names_bad=len(bad), mult_step=mstep)
    json.dump(dict(build_id=bid, base=base, cases=cases, revs=revs, fp=sens["fp"], fpsum=sens["fpsum"], extra={k: v for k, v in extra.items()}), open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1, default=str)
    json.dump(dict(company="百度 Baidu", ticker="BIDU", model_sheet="PL",
                   official_segments=[dict(name="Baidu General Business（原 Baidu Core）", label="百度通用業務營收", period="FY2025", value=102485, unit="RMB m", source=Q425),
                                      dict(name="iQIYI", label="愛奇藝營收", period="FY2025", value=27290, unit="RMB m", source=Q425)],
                   sublines=[dict(parent="Baidu General Business（原 Baidu Core）", labels=["線上行銷營收", "其他：AI 雲與其他（不含 Apollo Go）", "其他：Apollo Go（命題模組）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：通用業務子列合計 − 通用業務（應為 0）"],
                   note="分部間沖銷另列（官方分部表亦有沖銷）。子列在 FY2024（只有線上行銷與非線上行銷兩列）與預測期（FY2026 起）；FY2023、FY2025 全年子列未取得。Apollo Go 為其他營收之下的命題子列（推算，未揭露）"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    CHECKS = [["tools/in_layout/check_in_layout.py", X], ["tools/sens_coverage/check_sens_coverage.py", X, "--require-keycol"],
              ["tools/model_governance/check_governance.py", X], ["tools/model_governance/check_rating_gate.py", X, "--strict"],
              ["tools/model_governance/check_zero_rows.py", X], ["tools/model_governance/check_cached_values.py", X],
              ["tools/segment_check/check_segments.py", HERE], ["tools/model_governance/excel_names.py", "--check", X]]
    results = []
    for cmd in CHECKS:
        rp = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        last = [l for l in (rp.stdout + rp.stderr).strip().splitlines() if l.strip()]
        msg = (("通過" if rp.returncode == 0 else "失敗") + "：" + (last[0] if last else "")).replace(ROOT + "/", "")
        results.append((os.path.basename(cmd[0]), msg[:300])); print(cmd[0], rp.returncode, "\n".join(last[:8]))
    HT = X[:-5] + ".html"
    for cmd in (["physical_ai/baidu/gen_html_json.py", X], ["tools/company_html/build_company_html.py", HERE],
                ["tools/company_html/check_company_html.py", HERE], ["tools/company_html/check_layout_v13.py", HT, "--xlsx", X],
                ["tools/model_governance/check_governance.py", X, "--html", HT]):
        rp = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        lines = [l for l in (rp.stdout + rp.stderr).strip().splitlines() if l.strip()]
        if cmd[0].endswith(("gen_html_json.py", "build_company_html.py")):
            print(cmd[0], rp.returncode, lines[-5:] if lines else "")
            if rp.returncode != 0:
                results.append((os.path.basename(cmd[0]), "失敗：" + (lines[-1] if lines else "")[:300])); break
            continue
        head = lines[-1] if cmd[0].endswith("check_company_html.py") else (lines[0] if lines else "")
        nm = os.path.basename(cmd[0]) + ("（--html）" if "--html" in cmd else "")
        results.append((nm, (("通過" if rp.returncode == 0 else "失敗") + "：" + head[:300]).replace(ROOT + "/", ""))); print(cmd[0], rp.returncode, "\n".join(lines[:10]))
    readme(X, VR, PR, DR, bid, sens, revs, results, extra)

if __name__ == "__main__":
    main()
