# 電裝 Denso（6902.T）個股模型 v0.3 — AI實體應用 Project（線 2 智慧車：ADAS Tier 1；另有熱管理、動力、電動化、先進元件與非車載）
# 用法：python3 physical_ai/denso/build_denso.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
# 會計年度：3 月決算，IFRS；FY2026＝2026-04-01～2027-03-31（公司稱 2026年度／2027年3月期）；FY2025＝2026年3月期（最新實績）。
# 金額：十億日圓（¥B）；股數：百萬股；EPS、股價：日圓。
# 結構：README、In、Hist、Q（官方地區分部與製品別實績）、PL（三情境：製品別營收（ADAS、FA 為命題子列）→ 標準損益表 → 現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 範本：physical_ai/khi/build_khi.py（日本 3 月決算、多角化、第四批補充的關卡與具名儲存格檢查）。
# 本模型適用 docs/plan/高不確定性預估工作原則.md；DCF 公式同 docs/plan/個股DCF標準規格.md（評價日 2026-09-30＝最近取得的資產負債表日）。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl, openpyxl.utils.datetime
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.3"
DATE = "20261226"
NAME = f"{DATE}_電裝個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
YUHO = "公司 有価証券報告書 第103期（2025-04-01～2026-03-31；2026-06-11 提出；EDINET S100Y9T1）https://disclosure2dl.edinet-fsa.go.jp/searchdocument/pdf/S100Y9T1.pdf"
HANKI = "公司 半期報告書 第104期中（2026-04-01～2026-09-30；2026-11-05 提出；EDINET S100ZB8L）https://disclosure2dl.edinet-fsa.go.jp/searchdocument/pdf/S100ZB8L.pdf"
HANKI25 = "公司 半期報告書 第103期中（2025-04-01～2025-09-30；2025-11-05 提出；EDINET S100WY4F）https://disclosure2dl.edinet-fsa.go.jp/searchdocument/pdf/S100WY4F.pdf"
EDB = "EDINET DB 決算速報頁（2027年3月期 第2四半期決算短信 2026-10-29 摘要）https://edinetdb.jp/company/E01892/earnings/FY2027-Q2"
BLOG = "株式部落格整理之決算短信與決算説明資料（2026-10-29；二手轉述）https://kabu.tagu-blog.com/?p=30243"
CORE = "MONOist 2026-04-01：デンソー新中計「CORE 2030」（2026-03-31 說明會）https://monoist.itmedia.co.jp/mn/articles/2604/01/news054.html 與第 2 頁 news054_2.html"
TS23 = "公司 2024年3月期 決算短信〔IFRS〕（連結）（2024-04-24）https://www2.jpx.co.jp/disc/69020/140120240424575209.pdf"
SAF = "stockanalysis.com Denso financials（資料商；FY2024（2024年3月期）毛利與稅前利益率）https://stockanalysis.com/quote/tyo/6902/financials/"
SAS = "stockanalysis.com Denso statistics（資料商；頁面報價日 2026-10-20，價 1,872）https://stockanalysis.com/quote/tyo/6902/statistics/"
INV = "investing.com Denso Corp.（資料商；頁面 2026-09-30）https://www.investing.com/equities/denso-corp."
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
JGB10 = "日本財務省 國債金利情報 10 年：2026-11-02 2.817%（與本專案 Nabtesco、Fanuc、川崎重工等日本個股模型同一取值，跨模型一致；逾期）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
OWN = "本專案其他個股模型（立場：內部估計，不是市場共識）"
MEDIA = "媒體轉述公司說明會（立場：轉述公司說法）"
L2 = "physical_ai/lines/smart_car/dist/20261226_智慧車單位經濟_v0.3.xlsx"


# ---------------- 線 2 智慧車：下游取數（以名稱與年份取數） ----------------
def line_vals():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L2), data_only=True); ws = wb["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        n, y = ws.cell(r, 1).value, ws.cell(r, 2).value
        if isinstance(n, str) and isinstance(y, int):
            out[(n, y)] = dict(lo=ws.cell(r, 3).value, base=ws.cell(r, 4).value, hi=ws.cell(r, 5).value, row=r, unit=ws.cell(r, 6).value, basis=ws.cell(r, 7).value)
    return out
LV = line_vals()
MKT = "中國智能內容市場"
LSC = {"A": ("hi", "E", "高"), "B": ("base", "D", "基準"), "C": ("lo", "C", "低")}

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

# 製品別（公司固定揭露的事業別營收；有報「製品別売上収益」）：(PL 鍵, 名稱, FY2024, FY2025, 成長族)
PROD = [("p_th", "サーマルシステム（熱管理）", 1728.469, 1780.351, "gth"),
        ("p_pt", "パワトレインシステム（動力系統）", 1438.591, 1479.737, "gpt"),
        ("p_me", "モビリティエレクトロニクス（車用電子；含 ADAS）", 2017.304, 2198.663, None),
        ("p_el", "エレクトリフィケーションシステム（電動化）", 1354.426, 1433.456, "gel"),
        ("p_ad", "先進デバイス（半導體與感測元件）", 388.803, 390.274, "gad"),
        ("p_oa", "その他（自動車分野）", 113.659, 108.587, "goa"),
        ("p_na", "非車載事業分野（含 FA、農業）", 120.525, 148.907, None)]
PRODN = {k: n for k, n, *_ in PROD}
# 官方報告分部（地區別；外部顧客營收、セグメント利益、セグメント間；FY2025）
REG = [("日本", 3087.881, 185.913, 1316.212), ("北米", 2012.358, 132.314, 12.763), ("欧州", 691.545, 27.801, 76.355),
       ("アジア", 1622.176, 178.843, 354.750), ("その他", 126.015, 24.865, 0.270)]

sec("A. FY2026（2027年3月期）錨點：公司通期見通し（2026-10-29 維持；Interested-party）")
inp("guid_rev", "公司見通し：FY2026 合併營收（売上収益）", "¥B", None, 7750.0, None, "Interested-party", EDB + "：通期 7.75 兆日圓（+2.8%）", "上期實績 3,843.6、進度 49.6%（" + HANKI + "）", CO)
inp("guid_op", "公司見通し：FY2026 營業利益", "¥B", None, 500.0, None, "Interested-party", BLOG + "：通期 5,000 億日圓（−9.5%；8 月預想不變）", "上期 170.1、進度 34.0%；下期需 3,299 億日圓（前年下期 3,411）", CO)
inp("guid_ni", "公司見通し：FY2026 歸屬母公司淨利", "¥B", None, 382.0, None, "Interested-party", EDB + "：通期 3,820 億日圓（−13.9%）", "上期 119.8、進度 31.4%", CO)
inp("guid_eps", "公司見通し：FY2026 每股盈餘（決算短信）", "¥", None, 149.74, None, "Interested-party", EDB + "：149.74 日圓", "只作對照，不進模型；以期中平均股數計（隱含約 2,551 百萬股），本模型 FY2026 EPS 以評價日股數計", CO)
inp("divd_fy26", "FY2026 每股股利（中間 37＋期末 37；公司預想）", "¥", None, 74.0, None, "Interested-party", BLOG + "：年間 74 日圓（前期 67）", "", CO)
inp("g_anc", "FY2026 實績相對公司見通し（營收、營業利益、淨利同比例）", "%", -0.05, 0.0, 0.05, "Assumed",
    "基準＝公司見通し；上期營業利益進度 34.0%（前年同期 38%），下期偏重；上期一次性費用 −380 億日圓、材料費 −970 億日圓（" + BLOG + "）", "年度於 2027-03-31 結束，實績預計 2027-04 公布；低／高 ±5%")
inp("nonop26", "FY2026 業外（金融收益淨額＋持分法投資損益）", "¥B", 45.0, 60.0, 75.0, "Assumed", "上期實績 31.3（金融收益 42.7 − 金融費用 18.0 ＋ 持分法 8.3；" + HANKI + "）；FY2025 全年 63.3", "公司未給稅前利益見通し")
inp("nci_fc", "非支配股東損益（FY2026 起每年）", "¥B", 25.0, 35.0, 45.0, "Assumed", "FY2023 42.8、FY2024 46.2、FY2025 43.8；FY2026 上期 11.7（非支配持分 223.2 → 181.5，子公司持股變動）（" + YUHO + "；" + HANKI + "）", "公司未給見通し")

sec("B. 命題模組：ADAS（モビリティエレクトロニクス之下的子列）＝前一年 ×（1＋傳導係數 × 線 2 中國智能內容市場年增）；FA（非車載之下的子列）")
for y in (2026, 2030, 2032):
    for s in SC:
        code, col, nm = LSC[s]
        d = LV[(MKT, y)]
        inp(f"mkt_fy{str(y)[2:]}_{s}", f"情境 {s}：中國智能內容市場 {y}（線 2；{nm}情境）", "十億 USD", None, d[code], None, "Derived",
            f"{L2} 下游取數!{col}{d['row']}（名稱「{MKT}」、年 {y}；口徑：{d['basis']}）", "日曆年；只取年增率（2026→2030、2030→2032 的年複合成長），以月數加權對 3 月期會計年度（第 10 節第 49 條）")
inp("adas_fy25", "FY2025 ADAS 營收（公司說明值；モビリティエレクトロニクス之下）", "¥B", 550.0, 590.0, 630.0, "Interested-party",
    CORE + "：前中計期末（2025年度）ADAS 売上 5,900 億日圓（2026-03-31 說明時為見込み）", "公司未在有報按產品揭露 ADAS；區間 ±40（實績未查核）", MEDIA)
inp("adas_g26", "FY2026 ADAS 營收年增", "%", 0.0, 0.08, 0.15, "Assumed", "公司未給 ADAS 見通し；FY2025 モビリティエレクトロニクス +9.0%（" + YUHO + "）", "")
for s, v, lo, hi, note in (("A", 0.70, None, None, "樂觀：日系車廠 L2＋普及加速、Denso 份額維持"),
                           ("B", 0.50, 0.30, 0.70, "基準：Denso 的 ADAS 以豐田集團與日系車為主，中國智能內容的成長只傳導一半"),
                           ("C", 0.30, None, None, "保守：晶片商與方案商（Mobileye、NVIDIA、地平線）直接對車廠，Tier 1 份額流失")):
    inp(f"adk_{s}", f"情境 {s}：ADAS 年增對線 2 中國智能內容市場年增的傳導係數", "x", lo, v, hi, "Assumed", note,
        "自設值：線 2 只建中國市場，海外（日美歐）非 Tesla ADAS 每車內容未建；本係數把中國市場年增當成全球 ADAS 內容成長的上緣（Analogy 方向，係數 Assumed）")
inp("adasx", "ADAS 營收水準乘數（FY2027 起，三情境同動；反解與敏感度用）", "x", 0.7, 1.0, 1.3, "Assumed", "基準 1.00；±30% 檢驗 ADAS 對目標價的影響", "不是預測，只用於顯示結論對 ADAS 的依賴程度")
inp("fa_fy25", "FY2025 FA（工場自動化，含 Denso Wave 機器人）營收（公司說明值；非車載之下）", "¥B", 70.0, 80.0, 90.0, "Interested-party",
    CORE + "：FA 2025年度 800 億日圓，2030年度目標 3,000 億日圓", "歸屬非車載事業分野為本模型判斷（Assumed）；FY2024 未找到", MEDIA)
inp("fa_g26", "FY2026 FA 營收年增", "%", 0.05, 0.15, 0.30, "Assumed", "公司目標 FY2025→FY2030 年複合約 30%（800 → 3,000 億日圓；Interested-party）", "")
for s, v, lo, hi in (("A", 0.25, None, None), ("B", 0.15, 0.08, 0.22), ("C", 0.05, None, None)):
    inp(f"gfa_{s}", f"情境 {s}：FA 營收年增 FY2027–FY2032", "%/年", lo, v, hi, "Assumed",
        "公司目標年複合約 30%（Interested-party）" if s == "B" else "A／C 以 B ± 10pt 設定", "線 2a 工業機器人裝機年增只作對照，未進公式（FA 含工廠 IoT 與自動化方案，不只機器人）")

sec("C. 其他製品別營收年增（FY2027–FY2032；三情境）")
GTXT = {
    "gth": ("サーマルシステム", (0.04, 0.025, 0.005), (0.01, 0.04), "FY2024 1,728.5 → FY2025 1,780.4（+3.0%）；EV 熱管理（熱泵）成長，內燃機空調持平"),
    "gpt": ("パワトレインシステム", (0.0, -0.02, -0.05), (-0.05, 0.01), "FY2024 1,438.6 → FY2025 1,479.7（+2.9%，含匯率）；內燃機零件長期縮小，混合動力延長壽命"),
    "gme": ("モビリティエレクトロニクス（ADAS 以外）", (0.05, 0.03, 0.005), (0.01, 0.05), "車用電子 FY2025 +9.0%（含 ADAS）；車身電子、ECU、座艙"),
    "gel": ("エレクトリフィケーションシステム", (0.10, 0.06, 0.02), (0.02, 0.10), "FY2025 +5.8%；公司稱電動化營收約 1.1 兆日圓、電動化與智能化 FY2030 目標 4 兆日圓（Interested-party；" + CORE + "）"),
    "gad": ("先進デバイス", (0.06, 0.03, 0.0), (0.0, 0.06), "FY2025 +0.4%；功率半導體與感測元件；對羅姆（Rohm）的收購提案已於 2026 年 4 月取下，改為協業"),
    "goa": ("その他（自動車分野）", (0.01, 0.0, -0.02), (-0.02, 0.01), "FY2025 −4.5%"),
    "gna": ("非車載（FA 以外：農業與其他）", (0.10, 0.05, 0.0), (0.0, 0.10), "非車載 FY2025 +23.5%；農業 2025年度 300 億日圓、2030年度目標 1,000 億日圓（Interested-party）"),
}
for f, (who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{who}營收年增 FY2027–FY2032", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 約 2–4pt 設定", "")
inp("toyo_shk", "尾端事件：豐田集團減產對 FY2027 起營收水準的影響（基準 0）", "%", -0.05, 0.0, None, "Assumed",
    "豐田汽車占營收 26.4%（1,991.6 ¥B），豐田集團約一半（" + YUHO + "；Verified）", "低案＝豐田集團產量 −10% × 約一半營收；第 10 節第 19 條：單一客戶占一成以上，進 Sens 不進基準")

sec("D. 損益結構（IFRS；營業利益率由 FY2026 公司見通し線性收斂到 FY2030 目標值，之後持平）")
for s, v, lo, hi, note in (("A", 0.095, None, None, "樂觀：接近公司 FY2030 目標 10% 以上（Interested-party）"),
                           ("B", 0.080, 0.070, 0.090, "基準：FY2024 7.2%、FY2025 7.3%；前中計目標 10% 未達成（FY2025 實績 7.3%），本模型取兩者之間"),
                           ("C", 0.060, None, None, "保守：材料費與人工成本上升、價格轉嫁不足（FY2023 5.3%）")):
    inp(f"opmt_{s}", f"情境 {s}：FY2030 營業利益率（FY2026 見通し起線性收斂，FY2031–32 持平）", "%", lo, v, hi, "Assumed",
        note + "；歷史 FY2023 5.3%、FY2024 7.2%、FY2025 7.3%（" + YUHO + "，Derived）", "公司 CORE 2030：FY2030 營收 8 兆日圓以上、營業利益率 10% 以上、ROE 11% 以上（" + CORE + "）")
inp("madj", "FY2027 起營業利益率額外調整（三情境同動；反解與敏感度用）", "pt", -0.01, 0.0, 0.01, "Assumed", "基準 0；±1pt", "")
inp("opex_r", "營業費用率（販管費＋其他費用 − 其他收益）÷ 營收（FY2026 起）", "%", 0.077, 0.082, 0.087, "Derived",
    "FY2024 8.3%（(604.7＋42.8−63.5) ÷ 7,161.8）、FY2025 8.2%（(598.6＋49.0−30.5) ÷ 7,540.0）（" + YUHO + "）", "只決定毛利與營業費用的拆分，不影響營業利益")
inp("nonop", "業外（金融收益淨額＋持分法投資損益；FY2027 起每年）", "¥B", 40.0, 55.0, 70.0, "Assumed",
    "FY2024 69.6（金融收益 86.4 − 金融費用 25.8 ＋ 持分法 9.0）、FY2025 63.3（82.7 − 31.7 ＋ 12.4）（" + YUHO + "）", "金融收益多為持有股權（豐田汽車等）的股利；公司持續縮減政策保有株，基準低於歷史")
inp("tax_w", "有效稅率（FY2027 起；NOPAT 亦用）", "%", 0.21, 0.26, 0.31, "Assumed", "實績 FY2024 19.5%、FY2025 21.0%；FY2026 上期 34.7%（" + YUHO + "；" + HANKI + "）",
    "日本法定實效約 30.6%；股利收入免稅使有效稅率偏低；NOPAT 以同一稅率計")

sec("E. 現金流與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2026 起）", "%", 0.046, 0.050, 0.054, "Derived", "FY2024 376.6 ÷ 7,161.8 ＝ 5.3%、FY2025 378.1 ÷ 7,540.0 ＝ 5.0%；FY2026 上期 190.0 ÷ 3,843.6 ＝ 4.9%（" + YUHO + "；" + HANKI + "）", "")
inp("fc_cx", "資本支出（有形＋無形）÷ 營收（FY2026 起）", "%", 0.052, 0.058, 0.065, "Derived", "FY2024 (380.1＋65.4) ÷ 7,161.8 ＝ 6.2%、FY2025 (370.2＋64.0) ÷ 7,540.0 ＝ 5.8%；FY2026 上期有形 169.0（" + YUHO + "；" + HANKI + "）",
    "公司 FY2026–FY2030 研發累計約 3.7 兆日圓（費用化為主，已在營業利益內）")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2026 起）", "%", 0.10, 0.15, 0.25, "Assumed", "公司營運資金明細未逐年取得（未找到）；FY2025 營業活動現金流 511.0 低於 FY2024 758.7（" + YUHO + "）", "汽車零件業應收與存貨約占營收兩成左右，取增量的 15%")
inp("pay_r", "配息率（FY2027 起；股利＝MAX(前一年股利, 配息率 × 歸屬母公司淨利)）", "%", 0.40, 0.45, 0.50, "Assumed", "FY2024 41.4%（60 ÷ 145.02）、FY2025 41.1%（67 ÷ 162.96）、FY2026 預想 49.4%（74 ÷ 149.74）", "只進收支關卡，不進 DCF；庫藏股買回不進收支關卡")
inp("stub_w", "Stub 期（2026-10 至 2027-03）FCFF ＝ FY2026 情境 FCFF × 本比例", "x", 0.35, 0.5, 0.65, "Assumed", "上期營業活動現金流 335.9 − 有形資本支出 169.0 ＝ 166.8（無形與租賃未扣；" + HANKI + "）", "基準＝半年")

sec("F. 估值輸入（評價日 2026-09-30＝最近取得的資產負債表日；目標時點＝股價日 ＋ 12 個月）")
inp("px", "股價（2026-11-20 收盤）", "¥", None, 1900.0, None, "Verified", YCL + "：6902.T 2026-11-20 收盤 1,900", "未還原股利；收盤檔 .splits.txt 無 6902.T 記錄；2026-11-16 至 11-20 全球半導體與 AI 股大跌（日經 225 當週約 −7.7%），本股當週 1,936.5 → 1,900")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_iss", "已發行股數（2026-09-30）", "百萬股", None, 2910.979691, None, "Verified", HANKI + "：2,910,979,691 股", "")
inp("sh_trs", "自己株式（2026-09-30，公司持有）", "百萬股", None, 399.9386, None, "Verified", HANKI + "：399,938,600 股（自己株式等合計 400,300,200 股）", "2026-10-30 起另有買回上限 2,000 億日圓、1 億股（至 2027-03-31），評價日之後，不扣股數也不扣現金（以市價買回對每股價值中性）")
inp("sh_v", "評價日股數（已發行 − 自己株式）", "百萬股", None, "=sh_iss-sh_trs", None, "Derived", "DCF 標準規格第 3 節；公司無潛在稀釋股（希薄化後 EPS 未記載：無稀釋效果）（" + HANKI + "）", "")
inp("bv_v", "歸屬母公司所有者權益（2026-09-30）", "¥B", None, 5144.887, None, "Verified", HANKI + "：5,144,887 百萬日圓", "只用於現價 ÷ 每股淨資產對照")
inp("cash_v", "現金及約當現金（2026-09-30）", "¥B", None, 1257.029, None, "Verified", HANKI + "：1,257,029 百萬日圓", "不含受限現金（未單列）")
inp("debt_v", "社債及借入金（流動 134.1＋非流動 1,065.9；2026-09-30）", "¥B", None, "=134.057+1065.925", None, "Verified", HANKI + "：134,057＋1,065,925 百萬日圓（2026-03-31 為 237.4＋573.9）", "上期發債與借款用於公開收購自己株式（3,136 億日圓）")
inp("lease_v", "租賃負債（2026-03-31；2026-09-30 未單列）", "¥B", None, 42.048, None, "Verified", YUHO + "：リース負債 42,048 百萬日圓（1 年以內 12,704）", "")
inp("inv_v", "其他金融資產（以股權為主；非流動 1,750.5 扣衍生性資產與組成不明約 50；2026-09-30）", "¥B", None, "=1750.453-50", None, "Derived",
    HANKI + "：その他の金融資産（非流動）1,750,453 百萬日圓；2026-03-31 結構：非流動 1,799.7 中 FVOCI 股權 1,769.5（上市 Level 1 1,515.2，其中豐田汽車 1,431.2；非上市約 254，如豐田不動產 167.2）、衍生性資產 45.0、攤銷後成本約 18.9（" + YUHO + "）",
    "DCF 標準規格 3a：衍生性資產與組成不明部分（約 50，依 2026-03-31 結構推估）不計；非上市股按帳面計入（帳面不等於可變現價值）；上市股帳面＝評價日市值，之後股價變動未追蹤")
inp("inv_k", "其他金融資產計入比例（扣出售時稅負與流動性折價）", "x", 0.5, 0.7, 1.0, "Assumed", "基準 0.7＝扣出售利益稅負約三成（取得成本未找到）；公司持續出售政策保有株", "低案 0.5；高案 1.0＝全額")
inp("eqi_v", "持分法投資（2026-09-30 帳面）", "¥B", None, 137.647, None, "Verified", HANKI + "：137,647 百萬日圓", "持分法損益在業外，不在營業利益與 NOPAT 內，故另加帳面")
inp("pens_v", "退職給付淨負債（負債 207.8 − 資產 88.8；2026-09-30）", "¥B", None, "=207.845-88.815", None, "Derived",
    HANKI + "：退職給付に係る負債 207,845、退職給付に係る資産 88,815 百萬日圓", "2026-03-31 為 208.6 − 86.4 ＝ 122.2（" + YUHO + "）")
inp("pens_k", "退職給付淨負債計入比例（稅後）", "x", 0.0, 0.7, 1.0, "Assumed", "基準 0.7＝扣稅盾約三成", "低案 0＝不計")
inp("mi_v", "非支配持分（2026-09-30，帳面值）", "¥B", None, 181.482, None, "Verified", HANKI + "：181,482 百萬日圓", "第五批補充第 4 節：以帳面值扣除")
inp("stub_frac", "Stub 期（2026-09-30 → FY2026 年底 2027-03-31）年數", "年", None, "=(DATE(2027,3,31)-DATE(2026,9,30))/365", None, "Derived", "由資產負債表日 2026-09-30 到 FY2026 年底 2027-03-31 的日數 ÷ 365", "只用於折現年數")
inp("rf", "無風險利率（日本 10 年期國債）", "%", None, 0.02817, None, "Verified", JGB10, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "日本國家風險溢酬", "%", None, 0.0091, None, "Verified", "Damodaran 國家風險溢酬（2026-01-05）：日本 0.91%（與本專案日本個股同值）", "")
BETA_RAW = (0.61, 0.62)
BETA_PEER = (1.36, 1.85, 1.66, 0.75, 0.89)   # 同業倍數原來的五家：現代摩比斯、耐世特、舍弗勒、伯特利、拓普（各家模型 In 頁所引資料商 5 年 β）
BETA_OWN = statistics.median([0.67 * b + 0.33 for b in BETA_RAW])
BETA_P = 0.67 * statistics.median(BETA_PEER) + 0.33
BETA_B = statistics.median([BETA_OWN, BETA_P])
BETA_9 = statistics.median([BETA_OWN, 0.67 * statistics.median(BETA_PEER + (0.85, 1.17, 1.36, 0.67)) + 0.33])   # 只供敏感度
inp("beta", "β（電裝自身與同業兩個來源，Blume 調整後中位數）", "x", round(BETA_B - 0.3, 4), "=MEDIAN(0.67*MEDIAN(0.61,0.62)+0.33,0.67*MEDIAN(1.36,1.85,1.66,0.75,0.89)+0.33)", round(BETA_B + 0.3, 4), "Derived",
    SAS + "：電裝 5 年 β 0.61；" + INV + "：0.62。同業 β 取同業倍數九家中原來的五家（現代摩比斯 1.36、耐世特 1.85、舍弗勒 1.66、伯特利 0.75、拓普 0.89；各家模型 In 頁所引資料商頁面，本輪未重讀）",
    "v0.2 改：v0.1 只用電裝自身 β（0.742，WACC 約 6.3%），和同業比較法用的同業不是同一種風險。兩來源＝自身 0.742、同業中位數 1.241；敏感度 ±0.3（Assumed）約等於只用自身或只用同業。同業倍數 12 月 25 日擴到九家後，β 仍用原五家；若 β 也用九家（HL 萬都 0.85、BorgWarner 1.17、Aptiv 1.36、捷太格特 0.67），中位數 1.17，本列會是 0.928，目標價較高，列為敏感度")
inp("kd", "稅前負債成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt；FY2025 金融費用 31.7 ÷ 平均借款約 755 ＝ 4.2%（含匯兌等，Derived，不作依據）", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt）", "pt", -0.01, 0.0, 0.02, "Assumed", "檢驗結論對折現率的依賴", "")
inp("wacc_ovr", "WACC 指定值（0＝不指定；高案 9%＝第五批補充第 4 節要求列出的評等）", "%", None, 0.0, 0.09, "Assumed", "第五批補充第 4 節：README 要列 WACC 9% 時的評等", "大於 0 時取代 CAPM 計算的 WACC（wacc_adj 仍加上）")
inp("dps_tgt", "12 個月內每股股利（最近一次已發放的年度股利：FY2025 中間 32＋期末 35）", "¥", None, 67.0, None, "Verified", YUHO + "：中間 32 日圓、期末 35 日圓（合計 67）", "DCF 標準規格 v1.1.3：取最近一次已發放的年度現金股利")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,9,30))/365", None, "Derived", "2026-09-30 → 目標價時點（股價日＋12 個月）", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺電裝對同業的同期歷史前瞻 P/E 比值）", "第五批補充第 4 節統一口徑；第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業前瞻 P/E（收盤 ÷ 往後約 12 個月 EPS：前五家用本專案模型情境 B FY2027，另四家用資料商共識；Comparable 乘電裝目標時點之後 12 個月的 EPS）")
HKD = 7.8426
PEERS = [("pe_mobis", "現代摩比斯 012330.KS（韓國 Tier 1）", "323000", "42629", 323000.0 / 42629.0, "physical_ai/hyundai_mobis/README.md（v0.2）情境 B EPS FY2027 42,629 韓元（12 月期；股份收購後股數）", "K-IFRS"),
         ("pe_nexteer", "耐世特 1316.HK（轉向 Tier 1）", "4.18", "(0.0571*7.8426)", 4.18 / (0.0571 * HKD), "physical_ai/nexteer/README.md（v0.3）EPS FY2027 0.0571 美元 × 收盤檔 HKD=X 7.8426（12 月期）", "IFRS"),
         ("pe_schaeffler", "舍弗勒 SHA0.DE（軸承與動力 Tier 1）", "4.83", "0.3826", 4.83 / 0.3826, "physical_ai/schaeffler/README.md（v0.2）情境 B EPS FY2027 0.383 歐元（12 月期；已扣每年 1.5 億歐元特殊項目，屬重組期低基期，倍數偏高）", "IFRS"),
         ("pe_bethel", "伯特利 603596.SS（線控制動與 ADAS）", "17.66", "1.3437", 17.66 / 1.3437, "physical_ai/bethel/README.md（v0.3）情境 B EPS FY2027 1.34 元（模型值 1.3437，轉增後股本；收盤檔 2026-11-10 轉增後價格）", "中國會計準則"),
         ("pe_tuopu", "拓普 601689.SS（底盤與熱管理）", "48.11", "1.71", 48.11 / 1.71, "physical_ai/tuopu 個股模型 v0.2 情境 B EPS FY2027 1.71 元", "中國會計準則"),
         ("pe_mbly", "Mobileye MBLY（視覺 ADAS）", "4.57", "0.45", 4.57 / 0.45, "physical_ai/mobileye/README.md（v0.2）調整後 EPS FY2027 0.45 美元（Non-GAAP，不扣股票報酬；該模型自己的同業比較已改為扣股票報酬）", "US GAAP 調整後")]
for k, lab, p, e, _v, src, acc in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, f"={p}/{e}", None, "Derived", f"2026-11-20 收盤 {p}（{YCL}）÷ 模型情境 B EPS（{src}）",
        f"分母口徑：本專案模型情境 B FY2027 EPS（不是賣方共識）；會計口徑：{acc}；同業 12 月期 FY2027＝現價之後 12 個月；電裝用目標時點之後 12 個月", OWN)
# 另四家（12 月 25 日納入中位數；12 月 26 日起接每週換價，代號列在 tools/physical_px/peer_prices.csv）。
# 口徑：12 月期取 FY2027；3 月期的捷太格特依目標價邏輯換成 2026-12-23 起往後 12 個月（FY2026 98 天、FY2027 267 天）。
MKS = "MarketScreener 估值頁（資料商共識，2026-12-24 讀取）"
JTK_E = "(98/365*162.9+267/365*194.5)"
def live4(sym, anchor):
    """敏感度低／高用的最新收盤（build_with_px.py 以 WEEKLY_PX_FILE 傳入；沒有就用 2026-11-20 錨點）。基準值由換價掛鉤更新。"""
    f = os.environ.get("WEEKLY_PX_FILE")
    if not f or not os.path.exists(f): return anchor
    import csv
    return next((float(r["close"]) for r in csv.DictReader(open(f, encoding="utf-8")) if r["symbol"] == sym), anchor)
PEERS4 = [("pe_mando", "HL 萬都 204320.KS（煞車、轉向、線控底盤）", "=31700/4500", live4("204320.KS", 31700) / 4500,
           "2026-11-20 收盤 31700 韓元 ÷ 2027 年 EPS 共識 4,500 韓元（stockanalysis.com 預估頁，2026-12-11）https://stockanalysis.com/quote/krx/204320/forecast/",
           "口徑：12 月期 FY2027；K-IFRS，頁面標為調整後。其他取法約 8.5 倍（同一收盤 ÷ 11 月 6 日頁面隱含的 5,371 韓元），都低於中位數"),
          ("pe_bwa", "BorgWarner BWA（傳動與底盤電動化）", "=8.84*46.95/49.94", 8.84 * live4("BWA", 46.95) / 49.94,
           MKS + "：FY2027 本益比 8.84 倍（淨利 11.1 億美元、市值 100.3 億美元；頁面沒有標股價日）https://ca.marketscreener.com/quote/stock/BORGWARNER-11950/valuation/ ；× 2026-11-20 收盤 46.95 ÷ 12 月 23 日收盤 49.94 美元（分母 EPS 不變）https://ng.investing.com/equities/borgwarner-historical-data",
           "口徑：12 月期 FY2027，報告淨利。若用調整後 EPS 5.90 美元（stockanalysis.com，2026-10-30 頁面）是 8.46 倍，都低於中位數"),
          ("pe_aptv", "Aptiv APTV（汽車電子、ADAS）", "=8.06*35.33/37.31", 8.06 * live4("APTV", 35.33) / 37.31,
           MKS + "：FY2027 本益比 8.06 倍（淨利 9.19 億美元、市值 75.5 億美元；頁面沒有標股價日，最近新聞 12 月 22 日）https://ca.marketscreener.com/quote/stock/APTIV-PLC-108225221/valuation/ ；× 2026-11-20 收盤 35.33 ÷ 12 月 23 日收盤 37.31 美元（分母 EPS 不變）https://www.tipranks.com/stocks/APTV/forecast",
           "口徑：12 月期 FY2027，報告淨利。原敏感度案例用的 7.25 倍是 10 月 27 日頁面、第三季財報前、調整後盈餘；同一盈餘配 12 月 23 日收盤是 6.2 倍，都低於中位數"),
          ("pe_jtk", "捷太格特 6473.T（轉向；日系）", "=1858.5/" + JTK_E, live4("6473.T", 1858.5) / (98 / 365 * 162.9 + 267 / 365 * 194.5),
           "2026-11-20 收盤 1858.5 日圓；EPS 共識 2027 年 3 月期 162.9、2028 年 3 月期 194.5 日圓（MarketScreener，2026-12-04 頁面）https://ca.marketscreener.com/quote/stock/JTEKT-CORPORATION-6491305/valuation/",
           "口徑：3 月期，換算為 2026-12-23 起往後 12 個月 EPS 186.0 日圓；IFRS。另一資料商隱含 178.7 日圓，是 12.7 倍，都高於中位數")]
for k, lab, f, _v, src, inc in PEERS4:
    inp(k, f"前瞻 P/E：{lab}（2026-11-20 收盤）", "x", None, f, None, "Interested-party", src, inc, SELL)
def _closes():
    """收盤檔（build_with_px.py 以 WEEKLY_PX_FILE 傳入）；沒有時用 2026-11-20 錨點。敏感度範圍與反解基準用同一份收盤。"""
    import csv
    f = os.environ.get("WEEKLY_PX_FILE")
    return {x["symbol"]: float(x["close"]) for x in csv.DictReader(open(f, encoding="utf-8"))} if f else {}
_PX = _closes()
_SYM = dict(pe_mobis="012330.KS", pe_nexteer="1316.HK", pe_schaeffler="SHA0.DE", pe_bethel="603596.SS", pe_tuopu="601689.SS", pe_mbly="MBLY")
PEERS = [(k, lab, p, e, v * _PX.get(_SYM[k], float(p)) / float(p), src, acc) for k, lab, p, e, v, src, acc in PEERS]
if "HKD=X" in _PX: PEERS = [(k, lab, p, e, v * HKD / _PX["HKD=X"] if k == "pe_nexteer" else v, src, acc) for k, lab, p, e, v, src, acc in PEERS]
PEV = [v for _k, _l, _p, _e, v, _s, _a in PEERS if _k != "pe_mbly"]   # Mobileye：Non-GAAP 口徑不同，不進中位數
PE_5 = statistics.median(PEV)            # v0.2 初次重建的口徑：只用本專案有模型的五家（中位數落在重組中的舍弗勒）；只供敏感度
PEV += [v for _k, _l, _f, v, _s, _i in PEERS4]
PE_MED = statistics.median(PEV)
inp("pe_med", "同業前瞻 P/E 中位數（9 家；進 Comparable；Mobileye 口徑不同不進）", "x", round(min(PEV), 2), "=MEDIAN(" + ",".join([k for k, *_ in PEERS if k != "pe_mbly"] + [k for k, *_ in PEERS4]) + ")", round(max(PEV), 2), "Derived",
    "9 家中位數：現代摩比斯、耐世特、舍弗勒、伯特利、拓普（本專案模型 FY2027 EPS、收盤檔最新收盤）＋ HL 萬都、BorgWarner、Aptiv、捷太格特（最新收盤 ÷ 資料商共識，共識日期見各列）。未取得同日報價與預估、未納入：愛信 7259、豐田自動織機 6201、小糸 7276、Continental／Aumovio、Magna、Valeo；Bosch 未上市。Nidec 6594 以馬達為主，不列",
    "12 月 25 日由五家改為九家：五家的中位數落在舍弗勒，它的 FY2027 盈餘被重組費用壓低、倍數偏高，不代表產業。五家口徑列為敏感度。低＝同業最低；高＝同業最高；不做迴歸；Mobileye 用 Non-GAAP 調整後 EPS（不扣股票報酬），與其他同業口徑不同，只列對照、不進中位數")
inp("pe_self", "電裝現行前瞻 P/E（現價 ÷ FY2026 公司見通し EPS）", "x", None, "=px/guid_eps", None, "Derived", "現價 ÷ 149.74；資料商 2026-10-20 頁面前瞻 P/E 11.58（價 1,872，賣方 NTM）", "只作對照，不進模型", DV)
inp("cons_tp", "賣方平均目標價（18 位；資料商 2026-10-20 頁面，第 2 季決算前）", "¥", None, 2092.78, None, "Interested-party", SAS + "：2,092.78、共識 Hold（18 位分析師）；" + INV + "（2026-09-30）：2,118.9（18 位）", "只作對照，不進模型；財報前，只作歷史對照", SELL)
inp("ntm_w", "目標時點之後 12 個月中屬於 FY2027 的比重（其餘為 FY2028）", "x", None, "=(DATE(2028,3,31)-tp_date)/365", 1.0, "Derived",
    "個股模型原則第 10 節第 26 條：目標價是 12 個月後的價格，同業倍數是現價除以未來 12 個月盈餘，故乘目標時點之後 12 個月的盈餘", "高案 1.0＝只用 FY2027 盈餘（v0.1 口徑）")


def nu(t):
    """含「未找到」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)、]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未找到" in t else t


FAM = ([(f"mkt_fy{y}", f"中國智能內容市場 20{y}（線 2；A＝高、B＝基準、C＝低）") for y in ("26", "30", "32")] +
       [("adk", "ADAS 年增傳導係數"), ("gfa", "FA 營收年增 FY2027–FY2032")] +
       [(f, f"{who}營收年增 FY2027–FY2032") for f, (who, _v, _r, _n) in GTXT.items()] +
       [("opmt", "FY2030 營業利益率")])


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
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未找到」"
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
    H["A1"] = "Hist — 歷史財務（年度；¥B；3 月期，IFRS）。FY2023＝2024年3月期、FY2024＝2025年3月期、FY2025＝2026年3月期。公式只引用本頁（定義名稱 h_*）；營業費用＝毛利 − 營業利益（販管費＋其他費用 − 其他收益）"
    hdr(H, 2, ["項目", "FY2023（2024年3月期）", "FY2024（2025年3月期）", "FY2025（2026年3月期）", "標記", "來源"])
    NA = "未找到"
    S2 = YUHO + "（FY2024、FY2025 連結損益計算書與五年摘要）"
    HR = [("h_rev", "營收（売上収益）", 7144.733, 7161.777, 7539.975, "Verified", S2 + "；FY2023 取五年摘要"),
          ("h_cogs", "營業成本（売上原価）", "=7144.733-1089.953", 6058.910, 6370.364, "Verified", S2 + "；FY2023＝營收 − 資料商毛利 1,089.953（" + SAF + "；該欄 Derived）"),
          ("h_gp", "毛利", "=B3-B4", "=C3-C4", "=D3-D4", "Derived", "營收 − 營業成本"),
          ("h_op", "營業利益", 380.599, 518.953, 552.538, "Verified", S2 + "（五年摘要）"),
          ("h_opex", "營業費用（販管費＋其他費用 − 其他收益）", "=B5-B6", "=C5-C6", "=D5-D6", "Derived", "毛利 − 營業利益；FY2024 販管費 604.7、其他收益 63.5、其他費用 42.8；FY2025 598.6、30.5、49.0"),
          ("h_pbt", "稅前利益", 436.237, 578.005, 617.291, "Verified", S2 + "；FY2023 取 " + TS23 + "（436,237 百萬日圓）"),
          ("h_nonop", "業外（金融收益淨額＋持分法投資損益；稅前利益 − 營業利益）", "=B8-B6", "=C8-C6", "=D8-D6", "Derived", "FY2024 金融收益 86.4、金融費用 25.8、持分法 9.0；FY2025 82.7、31.7、12.4"),
          ("h_tax", "所得稅", 80.664, 112.748, 129.779, "Verified", S2 + "；FY2023 取 " + TS23 + "（80,664 百萬日圓）"),
          ("h_nci", "非支配股東損益", "=355.573-312.791", 46.176, 43.757, "Verified", S2 + "；FY2023＝當期利益 355.573 − 親會社帰属 312.791（Derived）"),
          ("h_ni", "歸屬母公司淨利", 312.791, 419.081, 443.755, "Verified", S2),
          ("h_eps", "基本 EPS（日圓）", 104.97, 145.02, 162.96, "Verified", S2),
          ("h_da", "折舊攤銷", 374.269, 376.593, 378.074, "Verified", S2 + "（現金流量表）；FY2023 取 " + TS23),
          ("h_cx", "資本支出（有形固定資產＋無形資產取得支出；FY2023 只含有形）", 391.641, "=380.071+65.351", "=370.170+64.019", "Verified", S2 + "（現金流量表）；FY2023 取 " + TS23 + " 有形固定資產取得 391,641 百萬日圓，無形資產取得未找到"),
          ] + [(f"h_{k}", f"製品別營收：{n}", NA, a, b_, "Verified", YUHO + "（製品別売上収益；FY2023 未找到）") for k, n, a, b_, _f in PROD]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    hx = 3 + len(HR) + 1
    H.cell(hx, 1, "FY2022（2023年3月期）對照：營收／歸屬母公司淨利（只用於 FY2023 年增率）")
    H.cell(hx, 2, 6401.320).font = BLUE; H.cell(hx, 3, 314.633).font = BLUE; H.cell(hx, 5, "Verified"); H.cell(hx, 6, YUHO + "（五年摘要）")
    dn("h_rev_22", f"Hist!$B${hx}"); dn("h_ni_22", f"Hist!$C${hx}")
    H.column_dimensions["A"].width = 50

    # ---------------- Q（官方地區分部、製品別與子列、上期實績） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（地區別：依銷售主體所在地）FY2025 實績；製品別營收（公司固定揭露的事業別）FY2024–FY2025 與 ADAS、FA 子列；FY2026 上期實績（¥B）"
    hdr(Q, 2, ["項目", "FY2025 外部顧客營收", "FY2025 セグメント利益", "FY2025 セグメント間營收", "標記", "來源", "來源誘因"])
    for i, (n, ext, prof, inter) in enumerate(REG, 3):
        Q.cell(i, 1, f"{n} 外部顧客營收")
        for j, v in enumerate((ext, prof, inter)): Q.cell(i, 2 + j, v).font = BLUE
        Q.cell(i, 5, "Verified"); Q.cell(i, 6, YUHO + "（セグメント情報）")
    q = 3 + len(REG)
    Q.cell(q, 1, "消去又は全社"); Q.cell(q, 2, 0); Q.cell(q, 3, 2.802).font = BLUE; Q.cell(q, 4, -1760.350).font = BLUE; Q.cell(q, 5, "Verified"); Q.cell(q, 6, YUHO); q += 1
    Q.cell(q, 1, "連結（合併）"); Q.cell(q, 2, 7539.975).font = BLUE; Q.cell(q, 3, 552.538).font = BLUE; Q.cell(q, 5, "Verified"); Q.cell(q, 6, YUHO); rq_tot = q; q += 1
    Q.cell(q, 1, "檢查：分部合計 − 合併營收（應為 0）"); Q.cell(q, 2, f"=ROUND(SUM(B3:B{rq_tot - 1})-B{rq_tot},6)"); Q.cell(q, 3, f"=ROUND(SUM(C3:C{rq_tot - 1})-C{rq_tot},6)")
    Q.cell(q, 5, "Derived"); Q.cell(q, 6, "五個地區分部 ＋ 消去 − 連結（B 欄營收、C 欄利益）"); q += 2
    hdr(Q, q, ["製品別營收（事業別）", "FY2024", "FY2025", "FY2025 年增", "標記", "來源", "來源誘因"]); q += 1
    QP = {}
    for k, n, a, b_, _f in PROD:
        Q.cell(q, 1, f"製品別：{n}"); Q.cell(q, 2, a).font = BLUE; Q.cell(q, 3, b_).font = BLUE; Q.cell(q, 4, f"=C{q}/B{q}-1").number_format = "0.0%"
        Q.cell(q, 5, "Verified"); Q.cell(q, 6, YUHO + "（製品別売上収益）"); QP[k] = q; q += 1
    Q.cell(q, 1, "製品別合計 = 連結營收"); Q.cell(q, 2, "=h_rev_24"); Q.cell(q, 3, "=h_rev_25"); Q.cell(q, 5, "Verified"); Q.cell(q, 6, "Hist 頁"); qt = q; q += 1
    Q.cell(q, 1, "檢查：製品別合計 − 合併營收（應為 0）")
    for c in "BC": Q[f"{c}{q}"] = f"=ROUND(" + "+".join(f"{c}{QP[k]}" for k, *_ in PROD) + f"-{c}{qt},6)"
    Q.cell(q, 5, "Derived"); Q.cell(q, 6, "七個製品別 − 合併營收"); q += 1
    Q.cell(q, 1, "子列：ADAS（モビリティエレクトロニクス之下；公司說明值）"); Q.cell(q, 2, NA); Q.cell(q, 3, "=adas_fy25"); Q.cell(q, 5, "Interested-party"); Q.cell(q, 6, nu(CORE + "（FY2024 未找到）")); Q.cell(q, 7, MEDIA); qa = q; q += 1
    Q.cell(q, 1, "子列：その他モビリティエレクトロニクス"); Q.cell(q, 2, NA); Q.cell(q, 3, f"=C{QP['p_me']}-C{qa}"); Q.cell(q, 5, "Derived"); Q.cell(q, 6, "製品別 − ADAS"); qb = q; q += 1
    Q.cell(q, 1, "檢查：モビリティエレクトロニクス子列合計 − 製品別（應為 0）"); Q.cell(q, 3, f"=ROUND(C{qa}+C{qb}-C{QP['p_me']},6)"); Q.cell(q, 5, "Derived"); Q.cell(q, 6, "ADAS ＋ 其他 − 製品別"); q += 1
    Q.cell(q, 1, "子列：FA（工場自動化；非車載之下；公司說明值）"); Q.cell(q, 2, NA); Q.cell(q, 3, "=fa_fy25"); Q.cell(q, 5, "Interested-party"); Q.cell(q, 6, nu(CORE + "（歸屬非車載為本模型判斷；FY2024 未找到）")); Q.cell(q, 7, MEDIA); qf = q; q += 1
    Q.cell(q, 1, "子列：その他非車載（農業等）"); Q.cell(q, 2, NA); Q.cell(q, 3, f"=C{QP['p_na']}-C{qf}"); Q.cell(q, 5, "Derived"); Q.cell(q, 6, "非車載 − FA"); qg = q; q += 1
    Q.cell(q, 1, "檢查：非車載子列合計 − 製品別（應為 0）"); Q.cell(q, 3, f"=ROUND(C{qf}+C{qg}-C{QP['p_na']},6)"); Q.cell(q, 5, "Derived"); Q.cell(q, 6, "FA ＋ 其他 − 製品別"); q += 1
    Q.cell(q, 1, "實體 AI 相關（ADAS＋FA）占合併營收"); Q.cell(q, 3, f"=(C{qa}+C{qf})/C{qt}"); Q[f"C{q}"].number_format = "0.0%"; Q.cell(q, 5, "Derived"); Q.cell(q, 6, "公司說明值 ÷ 有報營收"); q += 2
    hdr(Q, q, ["上期（4–9 月）", "FY2025 上期", "FY2026 上期", "年增", "標記", "來源", "來源誘因"]); q += 1
    for lab, a, b_ in (("營收", 3590.467, 3843.550), ("營業利益", 211.417, 170.147), ("稅前利益", 244.442, 201.477), ("歸屬母公司淨利", 131.357, 119.794),
                       ("折舊攤銷", 185.497, 190.023), ("有形固定資產取得", 188.987, 169.009), ("營業活動現金流", 193.243, 335.857), ("自己株式取得", 220.943, 313.586), ("配當金支付", 90.157, 94.222)):
        Q.cell(q, 1, f"上期：{lab}"); Q.cell(q, 2, a).font = BLUE; Q.cell(q, 3, b_).font = BLUE; Q.cell(q, 4, f"=C{q}/B{q}-1").number_format = "0.0%"
        Q.cell(q, 5, "Verified"); Q.cell(q, 6, HANKI); q += 1
    Q.cell(q, 1, "註：上期營業利益減 19.5%：材料費 −970、人工 −270、開發 −160、一次性 −380、合理化等 +972、匯率 +280、量 +205 億日圓（公司決算説明資料的二手整理，見 Sources 頁）。豐田集團營收（剔除匯率）+4.0%、集團外 −0.8%。地區別上期營業利益：日本 490、北米 395、アジア 691、欧州 −14 億日圓。公司另提案投資羅姆（Rohm），交易未定。")
    Q.column_dimensions["A"].width = 56

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：製品別營收（ADAS＝モビリティエレクトロニクス之下的命題子列，由線 2 中國智能內容市場年增 × 傳導係數推導；FA＝非車載之下的子列）→ 標準損益表（IFRS；營業利益率由 FY2026 公司見通し線性收斂到 FY2030 目標值）→ 現金流（¥B；FY2023–FY2025 實績、FY2026 公司見通し ×(1＋實績偏離)、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["p_th", "p_pt", "s_adas", "s_meo", "p_me", "p_el", "p_ad", "p_oa", "s_fa", "s_nao", "p_na",
            "rev", "chk1", "chk2", "chk3", "gr", "cogs", "gp", "gm", "opex", "op", "opm",
            "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad", "lineg", "adassh", "paish"]
    LAB = [f"營收：{PRODN['p_th']}", f"營收：{PRODN['p_pt']}", "營收：ADAS（モビリティエレクトロニクス子列；命題模組）", "營收：その他モビリティエレクトロニクス（子列）",
           f"營收：{PRODN['p_me']}", f"營收：{PRODN['p_el']}", f"營收：{PRODN['p_ad']}", f"營收：{PRODN['p_oa']}",
           "營收：FA（工場自動化；非車載子列）", "營收：その他非車載（子列）", f"營收：{PRODN['p_na']}",
           "營收（合併）", "檢查：製品別合計 − 合併營收", "檢查：モビリティエレクトロニクス子列合計 − 製品別", "檢查：非車載子列合計 − 製品別",
           "營收年增率", "營業成本", "毛利", "毛利率", "營業費用（販管費＋其他費用 − 其他收益）", "營業利益", "營業利益率",
           "業外：金融收益淨額＋持分法投資損益（其他收入淨額）", "稅前利益", "所得稅", "稅後淨利（含非支配）", "非支配股東損益", "稅後淨利（歸屬母公司）", "淨利率",
           "股數（百萬股）", "EPS（基本，日圓）", "淨利年增率", "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利",
           "自由現金流扣股利（收支關卡用）", "參考：ADAS 年增驅動（線 2 中國智能內容市場年增，月數加權後）", "參考：ADAS 占合併營收", "參考：實體 AI 相關（ADAS＋FA）占合併營收"]
    assert len(KEYS) == len(LAB)
    PK = [k for k, *_ in PROD]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            psum = "+".join(cell(k) for k in PK)
            yy = str(y)[2:]
            if y <= 2025:
                for k in ("rev", "cogs", "gp", "opex", "op", "pbt", "tax", "nci", "ni", "eps", "da", "cx") + tuple(PK):
                    hk = "nonop" if k == "fin" else k
                    w(k, f"=h_{hk}_{yy}")
                w("fin", f"=h_nonop_{yy}")
                if y == 2025:
                    w("s_adas", "=adas_fy25"); w("s_meo", f"={cell('p_me')}-{cell('s_adas')}"); w("s_fa", "=fa_fy25"); w("s_nao", f"={cell('p_na')}-{cell('s_fa')}")
                else:
                    for k in ("s_adas", "s_meo", "s_fa", "s_nao"): w(k, "未找到")
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", f"={cell('ni')}/{cell('eps')}*1000")
                w("chk1", f'=IF(ISNUMBER({cell("p_th")}),ROUND({psum}-{cell("rev")},6),"未找到")')
                w("chk2", f'=IF(ISNUMBER({cell("s_adas")}),ROUND({cell("s_adas")}+{cell("s_meo")}-{cell("p_me")},6),"未找到")')
                w("chk3", f'=IF(ISNUMBER({cell("s_fa")}),ROUND({cell("s_fa")}+{cell("s_nao")}-{cell("p_na")},6),"未找到")')
                w("adassh", f'=IF(ISNUMBER({cell("s_adas")}),{cell("s_adas")}/{cell("rev")},"未找到")')
                w("paish", f'=IF(ISNUMBER({cell("s_adas")}),({cell("s_adas")}+{cell("s_fa")})/{cell("rev")},"未找到")')
                if y == 2023:
                    w("gr", f"={cell('rev')}/h_rev_22-1"); w("nig", f"={cell('ni')}/h_ni_22-1")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M\")")
                continue
            if y == 2026:
                gg = "(guid_rev*(1+g_anc)/h_rev_25)"
                for k in ("p_th", "p_pt", "p_me", "p_el", "p_ad", "p_oa", "p_na"): w(k, f"={prev(k)}*{gg}")
                w("s_adas", f"={prev('s_adas')}*(1+adas_g26)"); w("s_meo", f"={cell('p_me')}-{cell('s_adas')}")
                w("s_fa", f"={prev('s_fa')}*(1+fa_g26)"); w("s_nao", f"={cell('p_na')}-{cell('s_fa')}")
                w("op", "=guid_op*(1+g_anc)"); w("fin", "=nonop26"); w("nci", "=nci_fc")
                w("tax", f"={cell('pbt')}-(guid_ni*(1+g_anc)+nci_fc)")
                w("div", f"=divd_fy26*{cell('sh')}/1000")
            else:
                tk = "*(1+toyo_shk)" if y == 2027 else ""
                for k, _n, _a, _b, f in PROD:
                    if f: w(k, f"={prev(k)}*(1+{f}_{s}){tk}")
                # ADAS 年增：線 2 中國智能內容市場 2026→2030（g1）、2030→2032（g2）年複合，以月數加權到 3 月期會計年度
                g1 = f"((mkt_fy30_{s}/mkt_fy26_{s})^(1/4)-1)"; g2 = f"((mkt_fy32_{s}/mkt_fy30_{s})^(1/2)-1)"
                lg = g1 if y <= 2029 else (f"(0.75*{g1}+0.25*{g2})" if y == 2030 else g2)
                w("lineg", f"={lg}")
                rx = "*adasx" if y == 2027 else ""
                w("s_adas", f"={prev('s_adas')}*(1+adk_{s}*{cell('lineg')}){tk}{rx}")
                w("s_meo", f"={prev('s_meo')}*(1+gme_{s}){tk}")
                w("p_me", f"={cell('s_adas')}+{cell('s_meo')}")
                w("s_fa", f"={prev('s_fa')}*(1+gfa_{s})"); w("s_nao", f"={prev('s_nao')}*(1+gna_{s})")
                w("p_na", f"={cell('s_fa')}+{cell('s_nao')}")
                tgt = f"opmt_{s}"
                base = "($F{0}/$F{1})".format(R["op"], R["rev"])
                opm = f"({base}+({tgt}-{base})*{min(y - 2026, 4)}/4+madj)"
                w("op", f"={opm}*{cell('rev')}")
                w("fin", "=nonop"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", "=nci_fc")
                w("div", f"=MAX({prev('div')},pay_r*{cell('ni')})")
            w("rev", f"={psum}")
            w("chk1", f"=ROUND({psum}-{cell('rev')},6)")
            w("chk2", f"=ROUND({cell('s_adas')}+{cell('s_meo')}-{cell('p_me')},6)")
            w("chk3", f"=ROUND({cell('s_fa')}+{cell('s_nao')}-{cell('p_na')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("opm", f"={cell('op')}/{cell('rev')}")
            w("opex", f"=opex_r*{cell('rev')}"); w("gp", f"={cell('op')}+{cell('opex')}"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('fin')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")")
            w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}"); w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("adassh", f"={cell('s_adas')}/{cell('rev')}"); w("paish", f"=({cell('s_adas')}+{cell('s_fa')})/{cell('rev')}")
        for y in YRS[:4]: P[f"{COL[y]}{R['lineg']}"] = "不用" if y < 2026 else "公司見通し"
        P.cell(R["p_th"], 2, "FY2026＝FY2025 × 公司見通し營收成長；FY2027 起＝前一年 ×(1＋該製品成長率)")
        P.cell(R["s_adas"], 2, "命題模組：FY2025＝公司說明值；FY2027 起＝前一年 ×(1＋傳導係數 × 線 2 中國智能內容市場年增)")
        P.cell(R["s_meo"], 2, "FY2026＝製品別 − ADAS；FY2027 起＝前一年 ×(1＋成長率)")
        P.cell(R["s_fa"], 2, "FY2025＝公司說明值；其後＝前一年 ×(1＋FA 成長率)")
        P.cell(R["op"], 2, "FY2026＝公司見通し；FY2027 起＝營收 × 利益率（FY2026 起點線性收斂到 FY2030 目標）")
        P.cell(R["gp"], 2, "FY2026 起＝營業利益 ＋ 營業費用率 × 營收（拆分用）")
        P.cell(R["tax"], 2, "FY2026＝稅前 −（見通し淨利＋非支配）（Derived）；FY2027 起＝稅前 × 有效稅率")
        P.cell(R["sh"], 2, "FY2023–25＝淨利 ÷ EPS；FY2026 起＝評價日股數（2026-09-30）")
        P.cell(R["dwc"], 2, "FY2023–25 未填（不進估值）")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 有效稅率)；業外（股利收入、持分法）不在 FCFF 內")
        P.cell(R["div"], 2, "FY2026＝每股 74 × 股數；FY2027 起＝MAX(前一年, 配息率 × 淨利)")
        for k in ("gr", "gm", "opm", "nim", "nig", "lineg", "adassh", "paish"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 60; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
        dn(f"pl_adas_{s}", f"PL!$C${PR[s]['s_adas']}:$L${PR[s]['s_adas']}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-09-30，明確期 FY2027–FY2032（3 月期，期中慣例），Stub（2026-10 至 2027-03）＝FY2026 情境 FCFF × 下半年比例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（¥B）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（社債及借入金＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=IF(wacc_ovr>0,wacc_ovr,(B4*ke+B5*B6)/(B4+B5))+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資（2026-09-30）＝現金 − 社債及借入金 − 租賃 − 非支配 − 退職給付淨負債 × 計入比例 ＋ 其他金融資產 × 計入比例 ＋ 持分法投資"
    D["B10"] = "=cash_v-debt_v-lease_v-mi_v-pens_k*pens_v+inv_k*inv_v+eqi_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"
    D["B11"] = "=ROUND(IF(wacc_ovr>0,wacc_ovr,((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v+lease_v))+wacc_adj-wacc,9)"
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
                 ("終值（FY2032 年底，2033-03-31）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（2026-10 至 2027-03；FY2026 情境 FCFF × 下半年比例）", f"=PL!F{R['fcff']}*stub_w"),
                 ("− 尚待買回金額（不扣：以市價買回對每股價值中性）", 0),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v*1000"),
                 ("DCF 情境價值推到目標時點（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到目標時點）", f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^(stub_frac+6))+B{t+5}+B{t+6}+B{t+7})/sh_v*1000*(1+ke)^t_tgt-dps_tgt"),
                 ("終值假設自洽檢查（終端年 EBIT ＞ 0）", f"=IF(G{b}>0,\"自洽\",\"終值假設不自洽：該情境 DCF 不作估值依據\")"),
                 ("對照：現價隱含的 EV ÷ 次年稅後營業利益（情境 B FY2027）", f"=(px*sh_v/1000-dcf_nc)/(PL!G{PR['B']['op']}*(1-tax_w))"),
                 ("對照：模型終值 ÷ 次年稅後營業利益（FY2033）", f"=B{t+2}/B{t+1}"),
                 ("對照：終值改用現價隱含倍數的每股價值（推到目標時點）", f"=MAX(0,(B{t}+B{t+16}*B{t+1}/(1+wacc)^(stub_frac+6))+B{t+5}+B{t+6}+B{t+7})/sh_v*1000*(1+ke)^t_tgt-dps_tgt")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, mnow=t + 16, mtv=t + 17, altm=t + 18, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.cell(rr, 1, "檢查：三情境企業價值排序（A ≥ B ≥ C）"); D.cell(rr, 2, f'=IF(AND(B{DR["A"]["ev"]}>=B{DR["B"]["ev"]},B{DR["B"]["ev"]}>=B{DR["C"]["ev"]}),"自洽","終值假設不自洽")')
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（預設權重一半）＋ Comparable（同業前瞻 P/E 中位數 × 情境「目標時點之後 12 個月」EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到目標時點", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 情境「目標時點之後 12 個月」EPS", [f"=pe_med*(ntm_w*PL!G{PR[s]['eps']}+(1-ntm_w)*PL!H{PR[s]['eps']})" for s in SC],
                "EPS＝FY2027 × ntm_w ＋ FY2028 ×（1 − ntm_w）；同業分母＝各模型情境 B FY2027（12 月期）EPS，等於現價之後 12 個月，兩邊同樣是往後一年")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（日圓）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_cons = one("市場共識目標價（賣方 18 位平均；資料商 2026-10-20 頁面）", "=cons_tp", "只作對照（Interested-party；第 2 季決算前）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（¥B；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫工作表名
    V.cell(vr, 6, "PL 頁 FY2026–FY2030 五格相加（F 到 J 欄）；FCFF 扣股利，庫藏股買回不計")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gchk = one("檢查：收支關卡情境 B − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）",
                 f"=ROUND(C{r_gate}-(" + "+".join(f"PL!{c}{PR['B']['fcfad']}" for c in "FGHIJ") + "),9)", "補充工作單第 7 點的自我檢查")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"#,##0")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    one("期間：模型折現（評價日 2026-09-30 → 目標時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    B_ = PR["B"]
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{B_['eps']}", "分母：模型情境 B FY2027 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{B_['eps']}", "分母：模型情境 B FY2027")
    r_pe2 = one("現行前瞻 P/E（現價 ÷ FY2026 公司見通し EPS）÷ 同業中位數", "=pe_self/pe_med", "只作對照；分母口徑不同（公司見通し對同業模型 EPS）")
    r_pb = one("現價 ÷ 每股淨資產（2026-09-30 歸屬母公司權益 ÷ 股數）", "=px/(bv_v/sh_v*1000)", "只作對照")
    r_tvb = one("DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_ncps = one("淨現金與投資每股（日圓；含其他金融資產 × 計入比例）", "=dcf_nc/sh_v*1000", "DCF 腿內；Comparable 腿以 P/E 計，持股股利已在業外")
    r_invps = one("其他金融資產（以股權為主）× 計入比例 每股（日圓）", "=inv_k*inv_v/sh_v*1000", "豐田汽車股占 2026-03-31 FVOCI 股權約八成")
    r_ai1 = one("實體 AI 相關（ADAS＋FA）占 FY2025 合併營收", f"=PL!E{B_['paish']}", "ADAS、FA 為公司說明值（Interested-party）")
    r_ai2 = one("實體 AI 相關（ADAS＋FA）占情境 B FY2027 合併營收", f"=PL!G{B_['paish']}", "")
    r_ai3 = one("實體 AI 相關占估值比重（推估＝占情境 B FY2027 營收；假設利益率與全公司相同）", f"=PL!G{B_['paish']}",
                "公司不揭露 ADAS 與 FA 的利益；DCF 與 Comparable 都以全公司單一利益率、折現率與倍數計，故占估值≈占營收（Assumed；利益率為全公司 0.5–1.5 倍時約為本值的 0.5–1.5 倍）")
    r_sh = {}
    for k in ("p_th", "p_pt", "p_me", "p_el"):
        r_sh[k] = one(f"{PRODN[k]}占情境 B FY2027 合併營收", f"=PL!G{B_[k]}/PL!G{B_['rev']}", "")
    r_g1 = one("同業子群中位數（純展示）：傳統 Tier 1（現代摩比斯、耐世特、舍弗勒、HL 萬都、BorgWarner、Aptiv、捷太格特）", "=MEDIAN(pe_mobis,pe_nexteer,pe_schaeffler,pe_mando,pe_bwa,pe_aptv,pe_jtk)", "不進目標價")
    r_g2 = one("同業子群中位數（純展示）：中國底盤與線控（伯特利、拓普）", "=MEDIAN(pe_bethel,pe_tuopu)", "不進目標價")
    r_ntm = one("目標時點之後 12 個月 EPS（情境 B，日圓）", f"=ntm_w*PL!G{B_['eps']}+(1-ntm_w)*PL!H{B_['eps']}", "Comparable 腿的盈餘")
    r_cmpx = one("對照：Comparable 另加淨現金與持股（情境 B，日圓；不進目標價）", f"=pe_med*(B{r_ntm}-nonop*(1-tax_w)/sh_v*1000)+B{r_ncps}", "把業外（主要是持股股利）拿掉後乘同業 P/E，再加淨現金與投資；同業 P/E 已含同業自己的淨現金或負債，故只作對照")
    for rr_ in [r_up, r_a1, r_a2, r_a3, r_ai1, r_ai2, r_ai3, r_tvb] + list(r_sh.values()): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_ncps, r_invps): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk,
              ai1=r_ai1, ai2=r_ai2, ai3=r_ai3, g1=r_g1, g2=r_g2, pb=r_pb, tvb=r_tvb, gchk=r_gchk, ncps=r_ncps, invps=r_invps, ntm=r_ntm, cmpx=r_cmpx, **{"sh_" + k: v for k, v in r_sh.items()})

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司見通し、中期目標、市場共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    rc = [("FY2026 營收", f"=PL!F{B_['rev']}", "=guid_rev", "公司見通し（Interested-party）；製品別合計"),
          ("FY2026 營業利益", f"=PL!F{B_['op']}", "=guid_op", "公司見通し"),
          ("FY2026 歸屬母公司淨利", f"=PL!F{B_['ni']}", "=guid_ni", "公司見通し"),
          ("FY2026 EPS（模型 B）vs 公司見通し EPS", f"=PL!F{B_['eps']}", "=guid_eps", "股數口徑：模型用 2026-09-30 股數（2,511.0 百萬股），公司以期中平均股數計"),
          ("FY2030 營收（模型 B）vs 公司中期目標", f"=PL!J{B_['rev']}", 8000.0, "CORE 2030：FY2030 營收 8 兆日圓以上（Interested-party）"),
          ("FY2030 營業利益率（模型 B）vs 公司中期目標", f"=PL!J{B_['opm']}", 0.10, "CORE 2030：10% 以上（Interested-party）；模型 B 低於目標"),
          ("FY2027 EPS（模型 B）vs 賣方共識", f"=PL!G{B_['eps']}", "未找到", "賣方逐年共識 EPS 未找到（資料商前瞻 P/E 11.58，2026-10-20，價 1,872，未查核，不作依據）"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 18 位平均（資料商 2026-10-20，第 2 季決算前；只作歷史對照）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}" if b_ != "未找到" else "未找到"); RC.cell(i, 5, n)
        if "營業利益率" in l:
            for L in "BCD": RC[f"{L}{i}"].number_format = "0.0%"
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置程式批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置程式以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，日圓）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，日圓）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "收支關卡（情境 B，¥B）"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs.get("gate"))
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"; SE[f"I{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整）。營業費用率與配息率的案例對目標價為零：營業利益由利益率決定，營業費用率只是毛利的拆分；配息率只進收支關卡（見最右欄）。線 2 中國智能內容市場的情境 B 列不另設區間（線模型低／高已作情境 C／A）。WACC 指定值 9% 一案為第五批補充第 4 節要求的對照。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線 2 智慧車 v0.3 成品「下游取數」頁；與線模型不一致的自設值標明理由，不靜默改口徑）；末段為整家公司模型的實體 AI 比重說明"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = []
    for y in (2026, 2030, 2032):
        d = LV[(MKT, y)]
        rec.append((f"中國智能內容市場 {y}（低／基準／高）", "2（智慧車）", f"{d['lo']:.2f}／{d['base']:.2f}／{d['hi']:.2f}", d["unit"], d["basis"],
                    f"{L2} 下游取數!C{d['row']}、D{d['row']}、E{d['row']}", "Derived", f"In mkt_fy{str(y)[2:]}_C／_B／_A → PL ADAS 年增驅動（年複合成長率）",
                    "一致（照取）；只用年增率，以月數加權對 3 月期會計年度"))
    for nm, y in (("中國 L3 滲透率", 2030), ("每車智能內容（中國新車平均）", 2030), ("中國城市 NOA 滲透率", 2030)):
        d = LV[(nm, y)]
        rec.append((f"{nm} {y}（低／基準／高）", "2（智慧車）", f"{d['lo']:.4g}／{d['base']:.4g}／{d['hi']:.4g}", d["unit"], d["basis"],
                    f"{L2} 下游取數!C{d['row']}–E{d['row']}", "Derived", "未進公式（只作對照）", "一致（只作依據）"))
    rec += [("ADAS 年增傳導係數（adk_A／B／C）", "2（智慧車）", "0.70／0.50／0.30", "x", "自設", "線 2 只建中國市場；海外非 Tesla ADAS 每車內容未建（線模型 README 限制）", "Assumed", "PL ADAS 子列",
             "自設（線模型無對應）：電裝 ADAS 以日系車與全球市場為主，中國智能內容市場年增只作上緣"),
            ("FY2025 ADAS 營收 590（¥B）", "2（智慧車）", "550–630", "¥B", "公司說明值", "線模型無個別廠商營收", "Interested-party", "PL ADAS 子列起點", "線模型無對應"),
            ("FA 營收與年增（fa_fy25、gfa_A／B／C）", "2a（工業機器人）", "80；+25%／+15%／+5%", "¥B、%/年", "公司說明值與自設", "線 2a 裝機年增未讀（FA 含工廠 IoT 與自動化方案）", "Assumed", "PL FA 子列", "未讀線模型：口徑不同")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "多角化與實體 AI 比重說明（補充工作單第 5 點、第五批補充第 3 節）").font = BOLD; m += 1
    RE.cell(m, 1, "實體 AI 相關（ADAS＋FA）占 FY2025 營收"); RE.cell(m, 3, f"=Val!B{r_ai1}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司說明值 ADAS 5,900、FA 800 億日圓 ÷ 有報營收 75,400 億日圓"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 相關（ADAS＋FA）占情境 B FY2027 營收"); RE.cell(m, 3, f"=Val!B{r_ai2}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "模型輸出"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 相關占估值比重（推估）"); RE.cell(m, 3, f"=Val!B{r_ai3}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司不揭露 ADAS、FA 利益；假設利益率等於全公司；利益率為全公司 0.5–1.5 倍時約為本值的 0.5–1.5 倍"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "評等主要由哪部分決定")
    RE.cell(m, 3, '="' + "、".join(f'{PRODN[k].split("（")[0]} "&TEXT(Val!B{r_sh[k]},"0%")&"' for k in ("p_me", "p_th", "p_pt", "p_el")) + '（占情境 B FY2027 營收）；全公司營業利益率與折現率"')
    RE.cell(m, 9, "評等由全公司營業利益率收斂路徑、折現率、持有股權（豐田汽車股為主）的計入比例與同業倍數決定；ADAS 單一驅動的反解見 Recon 頁")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("豐田集團集中度（豐田汽車占營收 26.4%，集團約一半）", "是（toyo_shk 尾端 Sens，基準 0）", "第 10 節第 19 條：單一客戶占一成以上，進 Sens 不進基準", "豐田全球產量、豐田集團營收年增（上期 +4.0%）"),
             ("持有股權價值（豐田汽車股為主，含非上市約 254 帳面）與出售時點", "是（inv_k 0.5–1.0）", "評價日帳面＝市值；評價日之後股價變動未追蹤；出售稅負以三成計", "豐田汽車股價、公司政策保有株出售公告"),
             ("羅姆（Rohm）收購提案", "否", "已於 2026 年 4 月取下（EE Times Japan 2026-04-28 標題：未獲贊同，協業續行；https://eetimes.itmedia.co.jp/ee/spv/2604/28/news076.html），不再是未定交易", "公司與羅姆是否重啟資本合作"),
             ("材料費與人工成本上升、價格轉嫁", "是（opmt_C、madj）", "上期材料費 −970 億日圓；情境 C FY2030 利益率 6%", "季度營業利益增減分析"),
             ("ADAS 由晶片商與方案商直接供貨（Tier 1 份額流失）", "是（adk_C、adasx）", "情境 C 傳導係數 0.3", "日系車廠 ADAS 採購公告、Mobileye／NVIDIA 對日系車廠定點"),
             ("匯率（日圓升值）", "否", "上期匯率貢獻 +280 億日圓；未逐年建模", "USDJPY、EURJPY"),
             ("折現率與終值（終值占 EV 高）", "是（wacc_adj、wacc_ovr、beta、erp）", "Sens 列 WACC +2pt、WACC 9% 與終值替代法", "日本國債利率、公司債利率"),
             ("退職給付淨負債（2026-09-30 119.0）與受限現金", "部分（pens_k 0–1）", "退職給付以稅後七成扣除；受限現金未單列（未找到）", "有価証券報告書附註")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([YUHO, HANKI, HANKI25, TS23, EDB, BLOG, CORE, SAF, SAS, INV, YCL, JGB10,
                            L2 + "（下游取數）", "physical_ai/map/profiles/6902.md（公司檔案；背景，數字未作依據）",
                            "同業 EPS：physical_ai/hyundai_mobis、nexteer、schaeffler、bethel、tuopu、mobileye 各 README.md（情境 B FY2027 EPS）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"電裝 Denso（6902.T）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-07（半期報告書 2026-11-05、決算短信 2026-10-29、有価証券報告書 2026-06-11）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 日圓）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：電裝是豐田集團最大的汽車零件 Tier 1，營收由熱管理、動力、車用電子、電動化與先進元件組成；ADAS（實體 AI 的切入點）只占營收不到一成；股價由全公司營業利益率能否由 6% 多回到 8% 以上、持有的股權（豐田汽車股為主）的價值與自由現金流決定，ADAS 是成長較快的子列，不是主要價值來源"
    RD["A4"] = (f'="在全公司營業利益率由 FY2026 公司見通し線性收斂到 FY2030 "&TEXT(opmt_B,"0.0%")&"（情境 B）、其他金融資產（以股權為主）以帳面 "&TEXT(inv_k,"0%")&" 計入、同業前瞻 P/E 中位數 "&TEXT(pe_med,"0.0")&" 倍、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 日圓（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億日圓）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 日圓。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：2027-04 公布的 FY2026 實績營業利益低於公司見通し 5,000 億日圓，或 FY2027 公司見通し營業利益率未回到 7% 以上；豐田集團產量年減；公司停止出售或改以低價出售政策保有株；ADAS 主要日系車廠改由晶片商直接供貨"
    RD["A7"] = (f'="整家公司模型：實體 AI 相關（ADAS＋FA）占 FY2025 營收 "&TEXT(Val!B{r_ai1},"0.0%")&"、占情境 B FY2027 營收 "&TEXT(Val!B{r_ai2},"0.0%")&"、占估值約 "&TEXT(Val!B{r_ai3},"0.0%")&"（假設利益率等於全公司的推估）。評等主要由全公司營業利益率路徑、折現率、持有股權計入比例與同業倍數決定，不是由 ADAS 決定。範圍：全公司七個製品別（ADAS 與 FA 為子列）、官方地區分部只作實績對帳；Comparable 取目標時點之後 12 個月盈餘（約 FY2028）。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：全公司利益率回升與持股價值能否支持高於現價的目標價？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"#,##0")&" 日圓，現價為其 "&TEXT(px/PL!G{B_["eps"]},"0.0")&" 倍，同業中位數 "&TEXT(pe_med,"0.0")&" 倍；淨現金與投資每股 "&TEXT(Val!B{r_ncps},"#,##0")&" 日圓（DCF 腿內）；加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 日圓，其中 DCF 腿在 WACC "&TEXT(wacc,"0.0%")&" 下終值占企業價值 "&TEXT(Val!B{r_tvb},"0%")&"。問：ADAS 有多重要？答：ADAS＋FA 占情境 B FY2027 營收 "&TEXT(Val!B{r_ai2},"0.0%")&"、占估值約 "&TEXT(Val!B{r_ai3},"0.0%")&"（推估），結論不靠 ADAS（模型輸出，非獨立證據）。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_denso")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 16):
        chunk = srcs[i:i + 16]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_denso"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
        altm = sum(w[s] * wb["DCF"][f"B{DR[s]['altm']}"].value for s in SC)
        d["altm_dcf"] = altm; d["altm_tp"] = wd * altm + (1 - wd) * d["cmp"]
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="denso_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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

DRV = {"g_anc": "FY2026 實績相對公司見通し", "nonop26": "FY2026 業外", "nci_fc": "非支配股東損益",
       "adas_fy25": "FY2025 ADAS 營收起點", "adas_g26": "FY2026 ADAS 年增", "adk_B": "ADAS 年增傳導係數（情境 B）", "adasx": "ADAS 營收水準乘數",
       "fa_fy25": "FY2025 FA 營收起點", "fa_g26": "FY2026 FA 年增", "gfa_B": "FA 營收年增（情境 B）",
       "gth_B": "熱管理營收年增（情境 B）", "gpt_B": "動力系統營收年增（情境 B）", "gme_B": "車用電子（ADAS 以外）營收年增（情境 B）", "gel_B": "電動化營收年增（情境 B）",
       "gad_B": "先進元件營收年增（情境 B）", "goa_B": "其他汽車營收年增（情境 B）", "gna_B": "非車載（FA 以外）營收年增（情境 B）", "toyo_shk": "尾端：豐田集團減產",
       "opmt_B": "FY2030 營業利益率（情境 B）", "madj": "營業利益率額外調整", "opex_r": "營業費用率（拆分）", "nonop": "業外（FY2027 起）", "tax_w": "有效稅率",
       "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "fc_wc": "營運資金 ÷ 營收增量", "pay_r": "配息率", "stub_w": "Stub 期 FCFF 比例",
       "inv_k": "持有股權計入比例", "pens_k": "退職給付淨負債計入比例", "beta": "β", "erp": "股權風險溢酬", "g_cap": "永續成長率上限", "ronic_sp": "RONIC − WACC", "wacc_adj": "WACC 調整",
       "wacc_ovr": "WACC 指定值", "ntm_w": "目標時點之後 12 個月 EPS 的 FY2027 比重", "w_dcf": "DCF 權重", "pe_med": "同業前瞻 P/E 中位數"}
FXD = {"pe_med": PE_MED, "beta": BETA_B, "ntm_w": 0.27}
CASES = [(r[0], DRV[r[0]]) for r in ROWS if r[0] != "sec" and (r[3] is not None or r[5] is not None)]


def solve_batch(key, lo, hi, targets):
    """格點批次重算（13 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 5 點細格點精修一次。"""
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
        xs2 = list(np.linspace(a, b_, 5)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(5)]
        j = next((i for i in range(4) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0), 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    """補充工作單第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def gate_check(path, VR, PR):
    """補充工作單第 7 點：收支關卡公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加。"""
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    out = []
    for j, s in enumerate(SC):
        c = "BCD"[j] + str(VR["gate"])
        f = wf["Val"][c].value; v = wv["Val"][c].value
        five = sum(wv["PL"][f"{L}{PR[s]['fcfad']}"].value for L in "FGHIJ")
        ok = (not re.search(r":[A-Za-z]+![A-Z]+\d+\)?$", f)) and (not re.search(r":PL\d+", f)) and re.search(r":\$?J\$?\d+\)$", f) is not None and abs(v - five) < 1e-6
        out.append((s, f, v, five, ok))
    return out


def main():
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = FXD.get(k)
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    for tag, d_, st_, k_, ov_ in (("beta_peer", "只用同業（原五家）的 β", f"beta＝{BETA_P:.4g}", "beta", {"beta": BETA_P}),
                                  ("pe_5", "同業只用原來五家（現代摩比斯、耐世特、舍弗勒、伯特利、拓普）", f"pe_med＝{PE_5:.4g}", "pe_med", {"pe_med": PE_5}),
                                  ("beta_9", "β 的同業也改用九家", f"beta＝{BETA_9:.4g}", "beta", {"beta": BETA_9}),
                                  ("beta_own", "只用電裝自身的 β", f"beta＝{BETA_OWN:.4g}", "beta", {"beta": BETA_OWN}),
                                  ("opm_beta", "FY2030 營業利益率 7.5%（情境 B）且 β 1.12（組合案）", "opmt_B＝0.075、beta＝1.12", "opmt_B、beta", {"opmt_B": 0.075, "beta": 1.12})):
        jobs.append((tag, ov_)); meta.append((tag, d_, st_, k_))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base); px1 = base["tp"] / (1 + base["up"])   # 本次建置已換價後的現價
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] / px1 - 1
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"]))
    up_ = base["altm_tp"] / px1 - 1
    cases.append(dict(drv="終值倍數維持現價隱含的倍數（EV ÷ 次年稅後營業利益）", set="DCF 頁對照列", key="tv_mult_now", tp=base["altm_tp"], dcf=base["altm_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"]))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"], round(c["gate"], 1))
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("madj", 0.0, -0.06, 0.06, "FY2027 起營業利益率額外調整（三情境同動，其他不變，整本重算）"),
                                    ("adasx", 1.0, 0.05, 6.0, "ADAS 營收水準乘數（FY2027 起，三情境同動）"),
                                    ("wacc_adj", 0.0, -0.03, 0.08, "WACC 調整（三情境同動；只影響 DCF 腿）"),
                                    ("pe_med", PE_MED, 0.0, 40.0, "同業前瞻 P/E 中位數（Comparable；DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint())
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="densof_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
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
    gc = gate_check(OUT, VR, PR)
    for s, f, v, five, ok in gc: print("收支關卡檢查", s, f, round(v, 3), round(five, 3), "通過" if ok else "不符")
    assert all(g[4] for g in gc), gc
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names), gc)
    json.dump(dict(company="denso", ticker="6902.T", model_sheet="Q",
                   official_segments=[dict(name=n, label=f"{n} 外部顧客營收", period="FY2025（2026年3月期）實績", value=v, unit="¥B", source=YUHO)
                                      for n, v, _p, _i in REG],
                   sublines=[dict(parent="モビリティエレクトロニクス（製品別）", labels=["子列：ADAS（モビリティエレクトロニクス之下；公司說明值）", "子列：その他モビリティエレクトロニクス"]),
                             dict(parent="非車載事業分野（製品別）", labels=["子列：FA（工場自動化；非車載之下；公司說明值）", "子列：その他非車載（農業等）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：製品別合計 − 合併營收（應為 0）",
                                 "檢查：モビリティエレクトロニクス子列合計 − 製品別（應為 0）", "檢查：非車載子列合計 − 製品別（應為 0）"],
                   note="官方報告分部為地區別五個（日本、北米、欧州、アジア、その他；依銷售主體所在地）＋消去，只作 FY2025 實績對帳；預測以公司固定揭露的七個製品別（事業別）營收建模，ADAS（モビリティエレクトロニクス之下）與 FA（非車載之下）為命題子列，起點為公司說明值（Interested-party）。PL 頁三情境另有三條核對列。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    _d = lambda k: (inv(k) if hasattr(inv(k), "strftime") else openpyxl.utils.datetime.from_excel(inv(k))).strftime("%Y-%m-%d")
    PXD, TPD = _d("px_date"), _d("tp_date")
    cM = next(c for c in sens["cases"] if c["key"] == "tv_mult_now")
    c5 = next(c for c in sens["cases"] if c["drv"].startswith("同業只用原來五家"))
    cb9 = next(c for c in sens["cases"] if c["drv"].startswith("β 的同業也改用九家"))
    cw2 = next(c for c in sens["cases"] if c["key"] == "wacc_adj" and "高" in c["drv"])
    cm7 = next(c for c in sens["cases"] if c["key"] == "opmt_B" and "低" in c["drv"])
    cbp = next(c for c in sens["cases"] if c["drv"].startswith("只用同業（原五家）"))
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
    w9 = next(c for c in sens["cases"] if c["key"] == "wacc_ovr")
    gneg = [c for c in sens['cases'] if c.get('gate') is not None and c['gate'] < 0]
    gate_txt = ("收支關卡（情境 B）在下列 " + str(len(gneg)) + " 個單一輸入案例轉為負值：" + "；".join(f"{c['drv']}（{c['gate']:,.1f}）" for c in gneg) + "。") if gneg else "全部單一輸入案例的收支關卡（情境 B）都為正。"
    YS = range(2023, 2033)
    D = wb["DCF"]
    B_ = PR["B"]
    peers = "、".join(f"{lab.split('（')[0]} {inv(_k):.1f}" for _k, lab in [(x[0], x[1]) for x in PEERS] + [(x[0], x[1]) for x in PEERS4])
    gct = "；".join(f"情境 {s} `{f}`＝{v:,.1f}（PL 五格相加 {five:,.1f}）" for s, f, v, five, ok in gc)
    txt = f"""# physical_ai/denso — 電裝 Denso（6902.T）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

東證 Prime 上市（亞太掛牌）；3 月決算（IFRS）。FY2026＝2027年3月期（2026-04-01～2027-03-31，公司見通し年度）、FY2025＝2026年3月期（最新實績）。所屬線：線 2 智慧車（`physical_ai/lines/smart_car/`，ADAS Tier 1）。本 README 的數字由 `build_denso.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 實體 AI 比重（先讀；整家公司模型）
{RD['A7'].value}

- ADAS 營收 FY2025 約 5,900 億日圓、FA 約 800 億日圓，都是公司中期計畫說明會的說明值（Interested-party，有價證券報告書沒有按 ADAS 揭露）；兩者合計占 FY2025 營收 {g(f"B{VR['ai1']}")*100:.1f}%。
- 占估值約 {g(f"B{VR['ai3']}")*100:.1f}%（Assumed：公司不揭露 ADAS 與 FA 的利益，假設利益率等於全公司；利益率為全公司 0.5–1.5 倍時，比重約為此值的 0.5–1.5 倍）。
- 情境 B FY2027 營收占比：車用電子 {g(f"B{VR['sh_p_me']}")*100:.0f}%（含 ADAS）、熱管理 {g(f"B{VR['sh_p_th']}")*100:.0f}%、動力系統 {g(f"B{VR['sh_p_pt']}")*100:.0f}%、電動化 {g(f"B{VR['sh_p_el']}")*100:.0f}%。ADAS 營收水準單一驅動的反解見下方「反解」。

## 未完成、未找到與限制（先讀）
- **官方報告分部是地區別**（日本、北米、欧州、アジア、その他）；預測改用公司固定揭露的七個製品別營收（有報「製品別売上収益」），地區分部只作 FY2025 實績對帳，沒有逐年預測。製品別與子列都沒有揭露利益，利益率在全公司層級建模。
- **未找到**：FY2023 的製品別營收與無形資產取得（FY2023 FCFF 不計）；FY2024 的地區別營收；ADAS 與 FA 的實績營收（只有公司說明值）、利益與客戶別；營運資金逐年明細；受限現金餘額（未單列）；上市持股的取得成本（出售稅負以三成計）；賣方逐年共識 EPS。
- **持有股權是承重項**：其他金融資產（以股權為主）＝非流動 1,750.5 扣衍生性資產與組成不明約 50（十億日圓，2026-09-30；2026-03-31 上市 1,515.2、其中豐田汽車 1,431.2，非上市約 254 按帳面計入）以 {inv('inv_k'):.0%} 計入，每股 {g(f"B{VR['invps']}"):,.0f} 日圓，只在 DCF 腿；評價日之後的股價變動未追蹤。
- **同業倍數**：{peers}（中位數 {inv('pe_med'):.2f} 倍；Mobileye 為 Non-GAAP 調整後 EPS，口徑不同，只列對照、不進中位數）。口徑都是往後約 12 個月：前五家分子是 {PXD} 收盤、分母是本專案個股模型情境 B FY2027 EPS（不是賣方共識）；HL 萬都、BorgWarner、Aptiv 是資料商 FY2027 共識；捷太格特為 3 月期，已換算成 12 月 23 日起往後 12 個月。電裝乘目標時點之後 12 個月的 EPS（FY2027 約四分之一、FY2028 約四分之三）。**另四家自 12 月 26 日起也隨每週收盤更新**，盈餘共識日期為 12 月 4 日到 24 日。**12 月 25 日由五家改為九家**：五家的中位數落在舍弗勒，它的 FY2027 盈餘被重組費用壓低、倍數偏高，不代表產業。九家的中位數落在耐世特；另四家換用其他資料商的盈餘，中位數都不變。若仍用原五家：中位數 {c5['set'].split('＝')[1]} 倍，加權目標價 {f0(c5['tp'])} 日圓（{pc(c5['up'])}）、{c5['rt']}。未取得同日報價與預估、未納入：愛信 7259、豐田自動織機 6201、小糸 7276、Continental／Aumovio、Magna、Valeo；Bosch 未上市。日系只有捷太格特一家。相對倍數係數 1.00（未調整）。
- **公司見通し EPS 口徑**：短信 149.74 日圓以期中平均股數計；本模型 FY2026 EPS 以 2026-09-30 股數計為 {P[f"F{B_['eps']}"].value:,.1f} 日圓。2026-10-30 起的買回（上限 2,000 億日圓）不扣股數也不扣現金。
- DCF：WACC {D['B7'].value*100:.2f}%、永續成長率 {D['B8'].value*100:.2f}%；情境 B 終值占企業價值 {g(f"B{VR['tvb']}")*100:.0f}%。β {inv('beta'):.3f}＝電裝自身（0.742）與同業五家（九家中有本專案模型的五家）中位數（1.241）的中位數；只用自身時為 v0.1 的 0.742。β 的同業也改用九家時為 0.928，加權目標價 {f0(cb9['tp'])} 日圓（{pc(cb9['up'])}）、{cb9['rt']}。**WACC 9% 時**（Sens `wacc_ovr`）：加權目標價 {f0(w9['tp'])} 日圓，估值評等 {w9['rt']}。
- **終值倍數**：模型終值是 FY2032 年底次年稅後營業利益的 {D[f"B{DR['B']['mtv']}"].value:.1f} 倍（DCF 標準公式、RONIC＝WACC 的結果），現價隱含的同口徑倍數只有 {D[f"B{DR['B']['mnow']}"].value:.1f} 倍。終值若維持現在的倍數，加權目標價 {f0(cM['tp'])} 日圓（{pc(cM['up'])}）、{cM['rt']}。
- **買進不穩**：現行九家口徑下，單獨改一項的結果：WACC 高 2 個百分點 {pc(cw2['up'])}（{cw2['rt']}）、終值維持現價隱含倍數 {pc(cM['up'])}（{cM['rt']}）、FY2030 利益率 7% {pc(cm7['up'])}（{cm7['rt']}）、只用同業 β {pc(cbp['up'])}（{cbp['rt']}）。
- 租賃：租賃負債（42.0，十億日圓）已從淨現金扣除，FCFF 未另扣租賃本金；終值由稅後營業利益推算，使用權資產折舊已扣在內，兩邊一致。預測期內新增租賃未另列現金流出（一年內到期約 12.7，量級小）。
- {gate_txt}
- rf、CRP 沿用較早取值（跨模型一致，逾期）。賣方平均目標價 {f0(inv('cons_tp'))}（18 位，2026-10-20 頁面，第 2 季決算前）只作歷史對照。公司檔案中的外部數字未經本模型查核，不作依據。部分 FY2026 上期與見通し數字來自二手整理頁（決算短信摘要），半期報告書原文已核對損益與資產負債表。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- 收支關卡公式檢查（補充工作單第 7 點）：{gct}；Val 頁另有逐格相加的核對列（應為 0）。
- 獨立核對（12 月 25 日）：未參與製作者由 In、PL 頁輸入值重算三情境現金流折現、同業比較與加權目標價，與成品一致；之後同業改為九家，由製作者另寫程式重算，也與成品一致，未再經第三者核對。半期報告書原文未重讀。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價為模型 FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨資產的 {g(f"B{VR['pb']}"):.2f} 倍；現行前瞻 P/E（對公司見通し）是同業中位數的 {g(f"B{VR['pe2']}"):.2f} 倍。DCF 與 Comparable 差距大：DCF 腿含持有股權（每股 {g(f"B{VR['invps']}"):,.0f} 日圓），且假設營業利益率回到 8%（FY2023–25 最高 7.3%）；Comparable 腿只乘一年盈餘，沒有另計持股。把持股另加後的對照值 {g(f"B{VR['cmpx']}"):,.0f} 日圓。評等靠 DCF 腿支撐，單看 Comparable 不會是買進。**結論主要建立在 Assumed 與 Derived 輸入上**：FY2030 營業利益率、製品別成長率、持有股權計入比例、資本支出與營運資金比率、同業倍數（五家用本專案模型 EPS、四家用資料商共識）與 CAPM 折現率；公司見通し與中期目標是 Interested-party。ADAS（線 2 中國智能內容市場年增 × 傳導係數）不是承重項。

## 估值（評價日 2026-09-30；目標時點 {TPD}）
| 情境 | DCF（推到目標時點） | Comparable（P/E × 目標時點之後 12 個月 EPS） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，¥B） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 日圓**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {inv('px'):,.0f}（{PXD} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"C{VR['gate']}"):,.1f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）50%＋Comparable 50%（同業 9 家前瞻 P/E 中位數 {inv('pe_med'):.2f} 倍 × 各情境目標時點之後 12 個月 EPS）。子群中位數（純展示）：傳統 Tier 1 {g(f"B{VR['g1']}"):.1f} 倍、中國底盤與線控 {g(f"B{VR['g2']}"):.1f} 倍。
- 淨現金與投資（現金 − 社債及借入金 − 租賃 − 非支配（帳面）− 退職給付淨負債 × 0.7 ＋ 其他金融資產 × {inv('inv_k'):.1f} ＋ 持分法投資）{D['B10'].value:,.1f}（十億日圓），每股 {g(f"B{VR['ncps']}"):,.0f} 日圓。隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍。

## 營收與標準損益（情境 B，¥B；FY2023–25 實績、FY2026 公司見通し、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
""" + "\n".join(f"| {lab} | {yr('B', k)} |" for k, lab in (("p_th", "熱管理"), ("p_pt", "動力系統"), ("s_adas", "ADAS（命題子列）"), ("p_me", "車用電子（含 ADAS）"), ("p_el", "電動化"),
                                                       ("p_ad", "先進元件"), ("p_oa", "其他汽車"), ("s_fa", "FA（子列）"), ("p_na", "非車載"), ("rev", "營收（合併）"), ("gp", "毛利"), ("op", "營業利益"))) + f"""
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（日圓） | {yr('B','eps','{:,.1f}')} |
| FCFF | {yr('B','fcff')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |
| ADAS＋FA 占合併營收 | {yr('B','paish','{:.1%}')} |

- FY2023 製品別與子列未找到（列為「—」）；FY2023–25 的 FCFF 不計（營運資金歷史未填）。FY2026 各製品別以公司見通し的合併營收成長同比例放大（未揭露製品別見通し）。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- ADAS（命題模組）：FY2025 590（公司說明值）、FY2026 +8%；FY2027 起年增＝傳導係數（A／B／C 0.7／0.5／0.3）× 線 2 中國智能內容市場年複合成長（A＝高、B＝基準、C＝低；2026→2030、2030→2032，月數加權到 3 月期）。
- 製品別年增 FY2027–32（A／B／C）：熱管理 4%／2.5%／0.5%；動力系統 0%／−2%／−5%；車用電子（ADAS 以外）5%／3%／0.5%；電動化 10%／6%／2%；先進元件 6%／3%／0%；其他汽車 1%／0%／−2%；FA 25%／15%／5%；非車載其他 10%／5%／0%。
- 營業利益率：FY2026 公司見通し 6.5%，線性收斂到 FY2030 9.5%／8.0%／6.0%（A／B／C），之後持平；情境 B FY2027 {P[f"G{B_['opm']}"].value*100:.1f}%、FY2030 {P[f"J{B_['opm']}"].value*100:.1f}%（公司目標 10% 以上；模型 B 低於目標）。
- 業外 55、稅率 26%、非支配 35；折舊 5.0%、資本支出 5.8%、營運資金 15% × 營收增量；配息率 45%（股利不低於前一年）。
- 折現：rf 2.817%（逾期）、β {inv('beta'):.3f}、ERP 5%、CRP 0.91%、kd＝rf＋0.5pt、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):,.3f} 百萬股（無潛在稀釋）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| FY2030 營業利益率（opmt）與調整（madj） | 季度營業利益增減分析（材料費、合理化、價格轉嫁）；FY2027 公司見通し |
| 持有股權計入比例（inv_k） | 豐田汽車股價、政策保有株出售金額與出售益 |
| 同業 P/E（pe_med） | 同業股價與各模型 EPS 改版；另四家的盈餘共識（手動更新）；愛信、小糸同日報價（取得後納入） |
| 折現率（beta、wacc_adj） | 股價 β、日本國債利率、公司債利率 |
| 製品別成長（gel、gpt、gth） | 製品別売上収益（每年有報）、豐田集團產量 |
| ADAS（adk、adas_fy25） | 公司 ADAS 營收說明、日系車廠 ADAS 搭載率、線 2 中國智能內容市場 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁（含各案例的情境 B 收支關卡）；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 2 智慧車 v0.3：中國智能內容市場 2026／2030／2032 低／基準／高（下游取數，名稱「中國智能內容市場」）→ In `mkt_fy26`、`mkt_fy30`、`mkt_fy32` 的情境 C／B／A，照取，只用年複合成長率，乘以傳導係數後驅動 ADAS 子列；以月數加權對 3 月期會計年度。
- 與線模型不一致或線模型沒有的自設值：(1) 傳導係數 `adk`（0.7／0.5／0.3）——線 2 只建中國市場，海外非 Tesla ADAS 每車內容未建；(2) ADAS 與 FA 起點為公司說明值；(3) FA 成長未讀線 2a（口徑不同）。
- 只作依據、未進公式：中國 L3 滲透率、每車智能內容、城市 NOA 滲透率（2030）。
- 實體 AI 比重（占營收與占估值、評等由哪部分決定）列在「對帳」頁末段。

## 檔案
- `build_denso.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/denso`、`python3 tools/company_html/check_company_html.py physical_ai/denso`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`、`python3 tools/model_governance/excel_names.py --check <xlsx>`。

## 版本紀錄
- v0.3 r1（2026-12-31）：補上 Stub 期年數的出處說明，數值與目標價不變。
- v0.3（2026-12-26）：上游智慧車線模型（線 1b）升 v0.3，下修線控轉向、線控煞車滲透率並改算增量價值，中國智能內容市場 2030 年基準由 116.9 億改為 81.3 億美元，本模型的 ADAS 年增率隨之下修；同業每股盈餘改讀耐世特、伯特利 v0.3。同一收盤價下目標價 2,672 → 2,666 日圓、上檔 +28.3% → +28.0%，評等不變（買進）。買進仍只靠 DCF 一種方法，同業比較法低於現價。
- v0.2（2026-12-25）：修正紀錄——(1) β 由只用電裝自身，改為自身與同業倍數同一組五家的中位數；(2) 同業倍數改乘目標時點之後 12 個月的盈餘（原為 FY2027）；(3) 刪去已於 2026 年 4 月取下的羅姆收購提案風險；(4) 同業倍數清單改讀現行收盤，拓普每股盈餘改用其 v0.2 模型的 1.71 元；(5) 敏感度的終值替代法改以現行收盤計上檔（原誤用 11 月 20 日收盤），並新增四案：只用同業 β、只用自身 β、利益率 7.5% 加 β 1.12、終值維持現價隱含倍數。11 月 20 日收盤 1,900 日圓時，舊版目標價 2,732、買進。
- v0.2（補修，12 月 25 日）：同業每股盈餘改讀摩比斯、舍弗勒、伯特利 v0.2（41,131→42,629 韓元、0.56→0.383 歐元、1.22→1.33 元；耐世特、Mobileye 數值不變）。五家中位數由耐世特的 11.0 倍移到舍弗勒的 14.2 倍，加權目標價由 2,649 日圓上升，評等同為買進；舍弗勒的倍數是重組期低基期撐高的，另加「同業擴到九家」一案（中位數回到約 11 倍）。
- v0.2（同業改為九家，12 月 25 日）：基準同業由五家改為九家（另加 HL 萬都、BorgWarner、Aptiv、捷太格特），因為五家的中位數落在重組期盈餘被壓低的舍弗勒，不代表產業。四家的股價更新到 12 月 23 日、盈餘統一為往後 12 個月。中位數由 14.2 倍回到 11.0 倍（耐世特），加權目標價由 2,931 降到約 2,649 日圓，評等同為買進；原五家口徑改列敏感度。
- v0.1（2026-12-07）：初版。舊版成品移至 `dist/_待刪除/`。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    OUT = main()
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE], ["tools/model_governance/excel_names.py", "--check", OUT]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
    HTML = OUT[:-5] + ".html"
    for cmd in ([os.path.join(HERE, "gen_html_json.py"), OUT], [os.path.join(ROOT, "tools/company_html/build_company_html.py"), HERE],
                [os.path.join(ROOT, "tools/company_html/check_company_html.py"), HERE], [os.path.join(ROOT, "tools/company_html/check_layout_v13.py"), HTML, "--xlsx", OUT]):
        r = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        print("執行", os.path.basename(cmd[0]), "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
