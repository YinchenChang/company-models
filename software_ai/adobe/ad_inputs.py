# Adobe 個股模型：輸入表（In 頁）、歷史資料（Hist 頁）與 Tokenomics 快照讀取。由 build_adobe.py 匯入。
# 金額 US$M；股數百萬股。所有數字的逐列出處見 data/facts_adobe.csv（facts_adobe.py 產生）。
# 會計年度：11 月最後一個週五結束（FY2026＝2025-11-29 至 2026-11-27）。
import datetime as dt
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
D = dt.datetime
SEC = "#"
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.0.json"), encoding="utf-8"))
# ───────── 市場輸入（工作單 G14）：一律讀資料檔，不寫死；換價時只換資料檔 ─────────
import importlib.util

_SA = os.path.dirname(HERE)                                   # software_ai/
_sp = importlib.util.spec_from_file_location("swai_px", os.path.join(_SA, "data", "tools", "px.py"))
PX = importlib.util.module_from_spec(_sp)
_sp.loader.exec_module(PX)
PXD = PX.DATE                                                 # 例 20261202
PXC = PX.close("ADBE")
PXR = PX.rf("US")
PPF = f"peer_ps_{PXD}_adobe.json"
_PPJ = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", PPF), encoding="utf-8"))
PPD = _PPJ["as_of"]
PP = _PPJ["companies"]["adobe"]["groups"]["all"]
PP_OWN = _PPJ["companies"]["adobe"]["own_ps"]
_RMF = json.load(open(os.path.join(_SA, "data", "relmult_hist", "out", "adobe.json"), encoding="utf-8"))
RMJ = _RMF["groups"]["all"]
RM_GEN, RM_METHOD = _RMF["generated"], _RMF["method_version"]
GR = RMJ["growth_ratio"]
PXDATE = dt.datetime.fromisoformat(PXC["date"])
RFDATE = dt.datetime.fromisoformat(PXR["date"])
assert PXC["date"] == PPD, (PXC["date"], PPD)
PP_STALE = "、".join(PP["stale"]) if PP["stale"] else "無"
PP_N = PP["n_peers"]
_srt = sorted(PP["peers"].items(), key=lambda kv: kv[1])
_m = len(_srt) // 2
PP_MED_NAME, PP_LO_NAME, PP_LO, PP_HI_NAME, PP_HI = _srt[_m][0], _srt[_m - 1][0], _srt[_m - 1][1], _srt[_m + 1][0], _srt[_m + 1][1]
assert len(_srt) % 2 == 1 and abs(_srt[_m][1] - PP["peer_median_ps"]) < 1e-9
_PSP = f"software_ai/data/px/closes_{PXD}.csv"
# 前一版（v0.1，2026-11-29／11-30 重建）的市場輸入：只在文字中作「前一版」對照，不進任何計算
OLD = dict(px=234.79, rf=0.0485, ps_peer=4.46, ps_peer_db=7.775, px_date="2026-11-27", rf_date="2026-11-25", tp=314.90, dcf=277.81, cmp=351.98)
TKS = "data/tokenomics_snapshot_v22.0.json（Tokenomics v22.0 快照；工作單 G2.1／G11.6：無 token 揭露時以快照為 Analogy）"


def _tk(name):
    d = TK.get("items", TK)
    v = d[name]
    return v["values"] if isinstance(v, dict) else v


def tkv(name, idx=None):
    v = _tk(name)
    if isinstance(v, list):
        return float(v[idx if idx is not None else 0])
    return float(v)


# 來源簡稱（逐列出處見 facts_adobe.csv）
Q3Q = "https://www.adobe.com/cc-shared/assets/investor-relations/pdfs/adbe-10q-q326-final.pdf（10-Q，季末 2026-08-28）"
Q4PR = "https://www.sec.gov/Archives/edgar/data/796343/000079634326000177/adbeex991q426.htm（8-K 附件 99.1，Q4 FY2026 新聞稿與 FY2027 目標，2026-12-09）"
Q3PR = "https://www.sec.gov/Archives/edgar/data/0000796343/000079634326000147/adbeex991q326.htm（8-K 附件 99.1，Q3 FY2026 新聞稿，2026-09-10）"
CALL4 = "https://ppc.land/adobes-recurring-revenue-growth-to-slow-to-3-as-ai-reroutes-its-buyers/（Q4 FY2026 法說摘要，第二來源；轉述法說，2026-12-16 讀取）"
Q2PR = "https://www.sec.gov/Archives/edgar/data/0000796343/000079634326000109/adbeex991q226.htm（8-K 附件 99.1，Q2 FY2026 新聞稿，2026-06-11）"
K25 = "https://www.sec.gov/Archives/edgar/data/796343/000079634326000003/adbe-20251128.htm（10-K FY2025）"
FFX = "https://www.adobe.com/products/firefly/plans.html（Firefly 方案頁；個人方案 Standard 9.99 美元／月、2,000 點，圖像最多 400 張、5 秒影片最多 20 支）"
TEQ = "https://tradingeconomics.com/{}:us（WebFetch；2026-11-29 讀取；頁面敘述句與頁首價格不一致時見說明欄）"
NASD = "https://www.nasdaq.com/articles/adobe-q3-earnings-call-highlights（Q3 FY2026 法說摘要，第二來源；轉述法說）"
SECAPI = "https://sec-api.io/insights/adobe-adbe-q3-fy2026-earnings-analysis-arr-buybacks-ceo-transition-valuation-against-peers-and-scenarios-to-fy2029（2026-10-10；第二來源；轉述法說）"
CO = "公司自訂指標或管理層說法，傾向呈現成長與獲利改善；定義可變更"
SELL = "賣方預估；賣方有評等與投行業務關係"
NOTM = "只作對照，不進模型"
MKT = "資料商頁面，單一來源或日期口徑未核"

# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因)
INP = [
    (SEC, "A. 日期、現價、股數與資產負債（評價日 2026-08-28＝Q3 FY2026 資產負債表日；US$M；股數百萬股）"),
    ("data_date", "資料截止日（本版最晚一筆市場輸入；公司財報實績為 2026-12-09 公布的 Q4 FY2026 8-K）", "日期", None, PXDATE, None, "Derived", f"{_PSP} 價格日", "README 首列與 HTML 表頭分列資料截止日、成品日、股價基準日", None),
    ("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{_PSP}（代號 ADBE）價格日", "全批統一現價日（工作單 G14）；v0.1 為 2026-11-27", None),
    ("val_date", "評價日（最近一季資產負債表日）", "日期", None, D(2026, 8, 28), None, "Verified", Q3Q + " 資產負債表日", "Q4 FY2026 已於 2026-12-09 公布（8-K 附件 99.1），Q4 實績列在 Q4E 頁並作 DCF 第一期；評價日仍取 Q3 資產負債表日，因為期末流通股數要等 10-K（預計 2027-01）才有，現金、債務與股數必須同一日", None),
    ("fy_end", "FY2026 結束日（Q4 結束日）", "日期", None, D(2026, 11, 27), None, "Verified", "公司會計年度：11 月最後一個週五；Q3 10-Q 與 Q4 FY2026 目標", "DCF 第一期＝評價日至本日（約 91 天；本版為 Q4 實績）", None),
    ("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條", "持有期間＝現價日起 12 個月；折現期間＝評價日起", None),
    ("px", "現價（" + PXC["date"] + " 收盤）", "US$", None, PXC["close"], None, "Verified", f"{_PSP}（代號 ADBE），經 software_ai/data/tools/px.py 讀取；{PXC['source']}", "v0.1 現價 234.79（2026-11-27；Fox Business 與 StockAnalysis 兩處同值，對照 Trading Economics 234.14）；Yahoo Finance 日線收盤未還原股利，交易所官方收盤價未取得；Q4 FY2026 財報 2026-12-09 公布，現價日在公布後，已含市場反應", None),
    ("sh_basic", "流通股數（10-Q 封面，2026-09-18）", "百萬股", None, 389.2, None, "Verified", Q3Q + " 封面", "法定申報封面為主來源（工作單 G2.4）；之後的回購未計（下次財報更新）。期間不一致：股數為 2026-09-18（封面），現金與債務為 2026-08-28（資產負債表日），間隔 21 天；以 Q4 實際回購 2,024（約 8.2 百萬股）的 21÷91 估，期間內回購約 " + f"{8.2*21/91:.1f}" + " 百萬股（約 " + f"{8.2*21/91/389.2:.2%}" + "）——股數已含、現金未扣，DCF 每股價值約高估 " + f"{2200*21/91/PXC['close']/389.2:.1%}" + "（Derived 估算，不調整）", None),
    ("rsu_dil", "RSU＋PSU 流通在外（2026-08-28；RSU 12.8＋PSU 0.6）", "百萬股", None, 13.4, None, "Verified", Q3Q + " Note 9：RSU 12.8M、PSU 0.6M", "全額計入（DCF 標準規格第 3 節）", None),
    ("forfeit", "RSU／PSU 預期沒收率（1 −（預期歸屬 11.7＋0.5）÷ 流通在外 13.4）", "%", 0.0, 0.0896, 0.15, "Derived", Q3Q + " Note 9：RSU 預期歸屬 11.7M、PSU 0.5M", "由 10-Q 預期歸屬數字相除；高案 15%", None),
    ("opt_dil", "選擇權庫藏股法淨增股數", "百萬股", 0.0, 0.0, 1.0, "Assumed", Q3Q + " Note 9 摘錄未見選擇權表（未找到）", "未找到選擇權餘額與履約價；基準 0，高案 1.0 百萬股（上界試算）", None),
    ("cash_0", "現金、約當現金與短期投資（2026-08-28）", "US$M", None, "=h_cashinv_q326", None, "Derived", Q3PR + " 資產負債表：現金 4,359＋短期投資 1,280", "長期投資不計", None),
    ("debt_0", "債務本金（優先債券面額 6,150＋商業本票 250）", "US$M", None, 6400.0, None, "Verified", Q3Q + " Note 14：債券面額合計 6,150；商業本票 250（帳面 248）", "營業租賃不計入淨債務（工作單 G2.5）；沒有融資租賃（10-K FY2025 附註 1）；其中 1,350 於 12 個月內到期，公司擬再融資", None),
    ("sh_eps0", "Q4 FY2026 稀釋加權股數（EPS 用；實績）", "百萬股", None, 388.0, None, "Verified", Q4PR + " 損益表：Q4 稀釋加權股數 388", "EPS 用庫藏股法口徑；DCF 每股價值另以含全數 RSU 的評價股數（見 Val）", None),
    ("bb_q4", "Q4 FY2026 回購金額（實績）", "US$M", None, 2024.0, None, "Verified", Q4PR + " 現金流量表：Repurchases of common stock (2,024)；Q4 回購約 8.2 百萬股", "只影響現金與 EPS，不影響 FCFF DCF", None),
    ("ie_0", "利息費用（年；FY2026 實績 260）", "US$M", None, 260.0, None, "Verified", Q4PR + " 損益表：FY2026 利息費用 260", "債務維持本金不變（到期債券以新債再融資，Assumed）", None),
    (SEC, "B. 折現率、估值與目標價設定"),
    ("rf", "無風險利率（美國 10 年期公債，" + PXR["date"] + "）", "%", None, PXR["value"], None, PXR["tag"], f"software_ai/data/market_params_{PXD}.json rf.US（經 px.py 讀取）：{PXR['source']}", "v0.1 為 4.85%（FRED DGS10，2026-11-25）；本版隨全批統一值；FRED 公布 12-02 值後應複核", None),
    ("rf_date", "rf 資料日", "日期", None, RFDATE, None, "Verified", f"market_params_{PXD}.json rf.US.date", "供逾期核對（Recon）", None),
    ("beta_y", "原始 β：Yahoo Finance（5 年月報酬）", "x", 0.96, 1.41, 1.86, "Analogy", "https://finance.yahoo.com/quote/ADBE/key-statistics/（WebFetch；頁面載流通股 389.2M，即 2026-09 後；無日期標示；本版未換）", "無資料日；區間＝基準 ∓ 0.45（原始 β 動 0.45 使 Blume 調整後採用 β 動 0.30，DCF 規格第 4 節與 docs/plan/自算產業β_20261105.md 的 ∓0.3 規則，Analogy；兩來源各一案，兩來源同時動另列一案）", None),
    ("beta_fx", "原始 β：Fox Business（2026-11-27）", "x", 0.92, 1.37, 1.82, "Analogy", "https://www.foxbusiness.com/quote?stockTicker=ADBE（頁面標示 2026-11-27 13:00）", "Schwab 研究頁與 StockAnalysis 同日載 1.38（皆可能同一資料商），不當獨立來源；故只有 Yahoo 與 Fox 兩個來源（工作單 G12.2：至少兩來源，已滿足；區間∓0.45 同上）", None),
    ("blume_a", "Blume 調整權重", "x", 0.5, 0.67, 0.8, "Assumed", "Blume (1971) 慣例 β_adj＝0.67×β＋0.33", None, None),
    ("beta", "β（Blume 調整後兩來源平均）", "x", None, "=AVERAGE(blume_a*beta_y+1-blume_a,blume_a*beta_fx+1-blume_a)", None, "Derived", "兩來源 Blume 調整後平均", None, None),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格 v1.0 第 2 節預設 5%（4–6%）", None, None),
    ("kd_pre", "稅前債務成本（2035 年到期 5.30% 債券票面）", "%", 0.045, 0.053, 0.06, "Verified", Q3Q + " Note 14：5.30% 2035 年債券（2025-01 發行）", "近一次發行票面；債務占資本結構約 6%，影響小", None),
    ("tax", "稅率（NOPAT 與損益；GAAP 有效稅率）", "%", 0.18, 0.225, 0.25, "Assumed", Q4PR + "：FY2026 GAAP 有效稅率 22.4%（2,100÷9,393）、Q4 21.5%；FY2025 18%；公司 FY2027 GAAP 稅率目標約 20.5%（Interested-party，只作對照；低案 18% 涵蓋）", "2025 美國稅法預期降低現金稅率（10-Q）；未建現金稅橋（已付稅 9M26 1,529 對 GAAP 稅 1,589）", None),
    ("ng_tax", "非 GAAP 稅率（只用於非 GAAP EPS 對照；Q4 FY2026 反推）", "%", None, "=1-h_ngeps_q426*h_dsh_q426/(h_ngoi_q426+h_othinc_q426-h_intexp_q426)", None, "Derived", Q4PR + "：Q4 非 GAAP EPS 6.38、稀釋股數 388、非 GAAP 營業利益 3,046、其他收入 40、利息費用 66", "公司揭露 Q4 非 GAAP 稅率 18.0%（FY2026–FY2028 固定長期稅率），反推值與之相符；只影響非 GAAP EPS 顯示，不進 DCF", None),
    ("g_tv", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "個股 DCF 標準規格 v1.0 第 3 節：預設 3%（2–4%）", None, None),
    ("ronic_sp", "永續期 RONIC 相對 WACC 的差", "%", 0, 0, 0.05, "Assumed", "個股 DCF 標準規格：預設 RONIC＝WACC", None, None),
    ("mid", "期中慣例：年度現金流距期初", "年", None, 0.5, None, "Derived", "個股 DCF 標準規格", None, None),
    ("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "個股 DCF 標準規格：預設 25／50／25", None, None),
    ("tp_wB", "情境權重 B", "%", None, 0.5, None, "Assumed", "同上", None, None),
    ("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", None, None),
    ("w_dcf", "目標價中 DCF 的權重（其餘＝Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設 DCF 50%＋Comparable 50%", None, None),
    ("t_tgt", "折現期間：評價日 → 目標時點", "年", None, "=(tp_date-val_date)/365", None, "Derived", "(tp_date − val_date) ÷ 365", None, None),
    ("t_hold", "持有期間：股價基準日 → 目標時點", "年", None, "=(tp_date-px_date)/365", None, "Derived", "(tp_date − px_date) ÷ 365", None, None),
    ("wacc_adj", "WACC 調整（只用於敏感度；基準 0）", "%", -0.01, 0.0, 0.01, "Assumed", "個股 DCF 標準規格第 4 節：WACC ±1pt", None, None),
    ("tv_alt", "終值方法開關（0＝NOPAT 價值驅動式；1＝FCFF×(1+g) 替代法）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 4 節", "只用於敏感度", None),
    ("sbc_ab", "DCF 是否加回股票薪酬（0＝不加回；1＝加回）", "0／1", 0, 0, 1, "Assumed", "個股 DCF 標準規格第 1 節：預設不加回", "只用於敏感度", None),
    ("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）：企業價值為負的情境不以負的每股價值加權；預設、可撤回", "三情境 EV 皆為正時下限不啟動（Val 頁 DCF 目標價列說明欄顯示）", None),
    ("ps_peer", "同業中位 P/S（價格日 " + PPD + "；" + str(PP_N) + " 家）", "x", None, PP["peer_median_ps"], None, "Derived", f"software_ai/data/relmult_hist/out/{PPF}：adobe.groups.all.peer_median_ps（價格日 {PPD}；市值＝收盤×股數，÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_{PXD}.csv）", f"Comparable 主腿；{PP_N} 家同業中位；逾期同業 {PP['n_stale']} 家（{PP_STALE}）；v0.1 為 4.46（2026-11-27 目標，4 家非當日資料）；已知限制：ADSK、CRM、DOCU 等同業 TTM 營收落後一季（資料商頁面快照早於最近財報），P/S 因此略偏高（見 peer_fundamentals 備註）；中位為 {PP_MED_NAME}（{PP['peer_median_ps']:.2f}），下一個較低 {PP_LO_NAME}（{PP_LO:.2f}）、較高 {PP_HI_NAME}（{PP_HI:.2f}）：中位在 {PP_LO:.2f} 至 {PP_HI:.2f} 之間移動（{PP_LO/PP['peer_median_ps']-1:+.1%} 至 {PP_HI/PP['peer_median_ps']-1:+.1%}），見 Recon 第 4 節", None),
    ("ps_peer_date", "同業 P/S 最舊資料日", "日期", None, dt.datetime.fromisoformat(PPD), None, "Verified", f"同上（as_of {PPD}；stale 清單：{PP_STALE}）", "供逾期核對（Recon）", None),
    ("ps_peer_db", "同業中位 P/S：資料庫最近一季（" + PP["db_last_quarter"]["q"] + "；只供 Sens 對照案）", "x", None, PP["db_last_quarter"]["median"], None, "Derived", f"software_ai/data/relmult_hist/out/{PPF}：adobe.groups.all.db_last_quarter.median", f"僅 {PP['db_last_quarter']['n_peers']} 家同業在該季有值（日曆季對齊），與現價日 {PP_N} 家不可比；只供 Sens 對照案，不進主模型", None),
    ("rel_ps_now", "ADBE 現行 P/S 相對值（現價 × 流通股 ÷ 近四季營收 ÷ 同業中位 P/S）", "x", None, "=px*sh_basic/h_rev_ltm/ps_peer", None, "Derived", f"公式：現價（{PXC['date']}）× 流通股 389.2 ÷ FY2026 營收 26,642÷ 同業中位 P/S（{PPF}：own_ps {PP_OWN:.2f} 仍用第三季的近四季營收 25,970，所以略高）", "只供對照（Val 與 Recon 的現行相對值）；不進主模型", None),
    ("rm_psg_med", "relmult_hist：PSG 相對值歷史中位數（ADBE PSG ÷ 同業中位 PSG；未乘成長比）", "x", None, RMJ["psg_stats"]["median"], None, "Derived", "software_ai/data/relmult_hist/out/adobe.json：psg_stats.median（窗口 2021-12-31 至 2026-09-30）", "只供前瞻 PSG 讀數使用", None),
    # v0.4（G4）：成長比兩邊都用未來一年。舊版分子是 ADBE 前瞻、分母是同業過去 12 個月，同業也在減速，等於把係數多壓低。
    ("pg_adsk", "同業未來 12 個月營收年增：Autodesk FY2028E（2028-01 止）", "%", None, 0.1043, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/adsk/forecast/（頁面 2026-11-18）：9.24B ÷ FY2027 指引中點 8,367.5 百萬美元 − 1；與本庫 Autodesk 模型的 g_ntm_cons 同值", "賣方預估整理值，賣方有評等與投行業務關係；本庫各模型用同一個數字", "賣方預估"),
    ("pg_intu", "同業未來 12 個月營收年增：Intuit FY2027E（2027-07 止；次年 7.97%）", "%", None, 0.0796, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/intu/forecast/（頁面 2026-12-13）", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）", "賣方預估"),
    ("pg_crm", "同業未來 12 個月營收年增：Salesforce FY2028E（2028-01 止）", "%", None, 0.091, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/crm/forecast/（頁面 2026-12-15）：50.56B", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）", "賣方預估"),
    ("pg_now", "同業未來 12 個月營收年增：ServiceNow 2027E（曆年）", "%", None, 0.1869, None, "Derived", "賣方共識：https://ca.finance.yahoo.com/quote/NOW/analysis（頁面 2026-12-06）：19.26B 對 16.23B，46 位", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）", "賣方預估"),
    ("pg_wday", "同業未來 12 個月營收年增：Workday FY2028E（2028-01 止）", "%", None, 0.1044, None, "Derived", "賣方共識：https://finance.yahoo.com/quote/WDAY/analysis/（頁面 2026-11-01）：11.78B 對 10.67B，40 位；StockAnalysis 2026-12-21 擷取相同", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）", "賣方預估"),
    ("pg_team", "同業未來 12 個月營收年增：Atlassian FY2027E 與 FY2028E 平均（6 月底年度）", "%", None, 0.144, None, "Derived", "賣方共識：https://stockanalysis.com/stocks/team/forecast/（頁面 2026-11-19）：14.00% 與 14.80%", "賣方預估整理值，賣方有評等與投行業務關係；與本庫 Workday、ServiceNow 模型用同一組數字（2026-12-24 統一）", "賣方預估"),
    ("pg_docu", "同業未來 12 個月營收年增：DocuSign（以本年度公司指引代用）", "%", None, 0.09, None, "Interested-party", "本年度公司指引約 9%（下年度指引未公布）：https://www.sec.gov/Archives/edgar/data/1261333/000126133326000108/q327ex-991er.htm", "下年度指引未公布；與本庫 Adobe、Atlassian 模型用同一個數字", "公司指引"),
    ("peer_g_ttm", "對照：同業中位營收年增（過去 12 個月；v0.3 的分母）", "%", None, GR["peer_median_g"], None, "Derived", f"software_ai/data/relmult_hist/out/adobe.json：growth_ratio.peer_median_g（{GR['quarter']} 季 {GR['n_peers']} 家）", "只供對照，不進模型", None),
    ("peer_g", "同業中位營收年增（未來一年；7 家）", "%", 0.09, "=MEDIAN(pg_adsk,pg_intu,pg_crm,pg_now,pg_wday,pg_team,pg_docu)", 0.144, "Derived", "上列 7 家的中位數", "v0.4 由過去 12 個月 13.9% 改為未來一年，與分子同期間（歷史相對倍數規格第 5 節第 4 條）。低、高＝七家中第二低（DocuSign 9.0%）與第二高（Atlassian 14.4%）", None),
    ("co_g_fwd", "ADBE 前瞻營收年增（模型情境 B 的 FY2027，扣第 53 週）", "%", None, "=(PL!G" + str(5 + 37 + 8) + "-wk_extra)/PL!F" + str(5 + 37 + 8) + "-1", None, "Derived", "PL 頁情境 B FY2027 營收扣 wk_extra 後對 FY2026 的年增（模型輸出；指引中點扣第 53 週為 3.1%，與年底 ARR 年增目標約 3% 相近，Interested-party，只作對照）", "相對倍數的 PSG 讀數用前瞻成長（v0.3 起），理由見 rel_mult 列", None),
    ("rm_psg_fwd", "前瞻 PSG 讀數＝PSG 歷史中位數 × 前瞻成長比（ADBE 前瞻年增 ÷ 同業年增）", "x", None, "=rm_psg_med*co_g_fwd/peer_g", None, "Derived", "In 頁 rm_psg_med、co_g_fwd、peer_g", "工具 relmult_hist 的 psg_only 用 TTM 成長比 " + f"{GR['value']:.3f}" + "（ADBE TTM 年增 " + f"{GR['company_g']:.1%}" + "，基礎標「NTM 未取得」）；Q4 財報後 ADBE 已有前瞻成長，故改用前瞻", None),
    ("rm_min", "近 20 季 ADBE 相對 P/S 的最低值（係數下限）", "x", None, RMJ["ps_stats"]["min"], None, "Derived", "software_ai/data/relmult_hist/out/adobe.json：ps_stats.min", "v0.4（G3）：係數代表回到歷史上出現過的相對位置，所以不得低於歷史最低", None),
    ("rm_max", "近 20 季 ADBE 相對 P/S 的最高值（係數上限）", "x", None, RMJ["ps_stats"]["max"], None, "Derived", "software_ai/data/relmult_hist/out/adobe.json：ps_stats.max", "v0.4（G3）", None),
    ("rel_mult_raw", "相對倍數係數（未夾在歷史範圍內）＝√（P/S 歷史讀數 × 前瞻 PSG 讀數）", "x", None, "=SQRT(rm_ps*rm_psg_fwd)", None, "Derived", "In 頁 rm_ps、rm_psg_fwd", "並列用；ADBE 或同業前瞻年增低於 2% 時 PSG 讀數不可用（檢查見 Val 頁方法對照表）", None),
    ("rel_mult", "相對倍數係數（ADBE 對同業中位數；兩讀數幾何平均，夾在近 20 季相對 P/S 最低到最高之間）", "x", 0.596, "=MIN(rm_max,MAX(rm_min,rel_mult_raw))", RMJ["geo_base"], "Derived", f"software_ai/data/relmult_hist/out/adobe.json（方法 {RM_METHOD[:2]}，生成日 {RM_GEN}）：ps_only {RMJ['ps_reading']:.3f}；前瞻 PSG 讀數見 rm_psg_fwd。低案 0.596＝ADBE 前瞻年增取 FY2028 扣第 53 週基期的 2.5% 且不夾在歷史範圍內；高案＝工具原方法 geo_base {RMJ['geo_base']:.3f}（兩邊都用過去 12 個月成長）", "v0.4：成長比兩邊同為未來一年，並夾在歷史範圍。過去的相對溢價是在 ADBE 營收年增 10%–13%、與同業相近時形成；FY2027 指引年底 ARR 只增約 3%，若兩邊都用過去 12 個月成長，等於假設市場會把 ADBE 當成長股重新定價，與命題矛盾。已知限制：PSG 在低成長時對成長率很敏感，且不計 Adobe 約 45% 的高利潤率；前瞻成長取自模型情境 B，Comparable 不獨立於 DCF 的席位假設", None),
    ("rm_ps", "relmult_hist：ps_only 讀數（P/S 相對值歷史中位數）", "x", None, RMJ["ps_reading"], None, "Derived", "software_ai/data/relmult_hist/out/adobe.json：ps_only", "只供 Sens 案例；不進主模型", None),
    ("rm_psg", "relmult_hist：psg_only 讀數（PSG 相對值歷史中位數 × 現行成長比）", "x", None, RMJ["psg_reading"], None, "Derived", "software_ai/data/relmult_hist/out/adobe.json：psg_only（方法 v2）", "只供 Sens 案例；不進主模型", None),
    (SEC, "C. 命題驅動（原型 S：按席位計價）：核心訂閱＝席位指數 × 每席位單價指數（席位被生成式工具取代＝侵蝕）；AI-first 營收按生成請求計價（增量）；推論成本讀 Tokenomics 快照；v0.2 改讀 unit_economics"),
    ("g_osub", "其他訂閱營收年增（Publishing & Advertising 訂閱；FY2023–FY2025：115、110、106）", "%", -0.08, -0.04, 0.0, "Assumed", "FY2023→FY2025 年均 −4%（10-K）；FY2026 實績 104（9M 79＋Q4 25，Q4 為推算：訂閱 6,675 − 兩客群 6,650）", "占營收 0.4%，不承重", None),
    ("g_prod", "產品營收年增（FY2023–FY2025：460、386、325；9M26 246 對 251）", "%", -0.12, -0.05, 0.0, "Assumed", "FY2026 實績 333（+2.5%）、FY2025 −16%", "占營收 1.2%，不承重", None),
    ("g_svc", "服務與其他營收年增（FY2023–FY2025：665、598、540；9M26 334 對 409）", "%", -0.20, -0.12, -0.04, "Assumed", "FY2026 實績 438（−18.9%）、FY2025 −10%", "占營收 1.8%，不承重", None),
    ("sg_c27", "CMP 席位淨成長：FY2027（體積；不含 AI 取代與價格）", "%", 0.0, 0.02, 0.04, "Assumed", "公司未揭露席位數（未找到）。v0.3 由 4% 下修：FY2026 年底 Total Adobe ARR 年增 9.5%（目標 10.2%，未達）；FY2027 年底 ARR 年增目標約 3%、Creativity 訂閱營收目標約持平、CXO 低雙位數（Q4 8-K，Interested-party）；若第 53 週約 520 依訂閱占比分攤，Creativity 扣第 53 週約 −2%（Derived 推算）；法說稱個人用戶獲取與企業擴約不如目標（第二來源轉述）", "席位數與每席位年費未揭露，席位×單價為指數拆分，無法由公開資料單獨驗證；待 unit_economics 擴充", None),
    ("sg_c32", "CMP 席位淨成長：FY2032", "%", 0.0, 0.01, 0.025, "Assumed", "線性收斂假設，無直接證據；v0.3 由 2% 下修，與 FY2027 同步", "承重 Assumed 之一", None),
    ("pg_c", "CMP 每席位單價年增（價格、方案組合、升級）", "%", 0.0, 0.005, 0.02, "Assumed", "v0.3 由 2.5% 下修：公司稱 FY2025、FY2026 有全面調價，FY2027 不假設全面調價（Q4 法說，第二來源轉述；Interested-party）；需求轉向用量、按成果計價與短期方案", "承重 Assumed 之一", None),
    ("sg_b27", "BP&C 席位淨成長：FY2027", "%", 0.03, 0.05, 0.07, "Assumed", "v0.3 由 8% 下修：BP&C（FY2027 起改名 Productivity）訂閱年增 Q4 14%、FY2026 15%；FY2027 目標高單位數（Interested-party；是否含第 53 週公司未分項說明）；Acrobat＋Express 月活躍用戶逾 10 億、年增 40%（公司法說）", None, None),
    ("sg_b32", "BP&C 席位淨成長：FY2032", "%", 0.015, 0.03, 0.045, "Assumed", "線性收斂假設，無直接證據；v0.3 由 4% 下修", None, None),
    ("pg_b", "BP&C 每席位單價年增", "%", 0.0, 0.01, 0.025, "Assumed", "無單價揭露（未找到）；v0.3 由 2% 下修（FY2027 不假設全面調價，同 pg_c）", None, None),
    ("exp_c", "CMP 營收中按席位計價且可被生成式工具替代的占比", "%", 0.5, 0.65, 0.75, "Assumed", "v0.3 由 0.5 改為 0.65，錨點是 Creativity 占 CMP（Derived）：FY2026 Creativity 訂閱 11,890 ÷ CMP 18,280＝0.650（Q4 8-K 新揭露的三分類；CMP＝Creativity＋CXO）；CXO（AEM、Analytics、GenStudio 等）按合約或用量，不屬席位", "Creativity 內也有企業授權與 AI-first 方案，並非全部可被替代，故高案 0.75、低案 0.5；侵蝕＝取代率 × 本占比", None),
    ("exp_b", "BP&C 營收中按席位計價且可被取代的占比", "%", 0.15, 0.3, 0.5, "Assumed", "Acrobat 與 Express 多為個人或團隊席位；AI 工具對文件工作的取代未揭露", None, None),
    ("repl_A", "情境 A：每年被生成式工具取代的席位占比", "%", 0.0, 0.02, 0.04, "Assumed", "情境設定：取代慢（Adobe 以自有 Firefly 與合作模型吸收需求）；v0.3 由 1% 上調", "取代率 × 席位占比 ＝ 年侵蝕", None),
    ("repl_B", "情境 B：每年被生成式工具取代的席位占比", "%", 0.02, 0.04, 0.07, "Assumed", "情境設定：中度；v0.3 由 3% 上調：FY2027 Creativity 目標約持平（扣第 53 週推算約 −2%，Derived），而 AI-first 營收由 FY2026 實績「超過 450」到 FY2027 目標「超過 850」（法說第二來源）；推論：AI 方案在長而 Creativity 整體持平，席位營收很可能在縮（AI-first 橫跨三類，無法直接分到 Creativity）；公司不揭露席位流失（未找到），法說稱 AI 在部分 Creativity 領域是逆風（第二來源轉述）", "承重 Assumed 之一", None),
    ("repl_C", "情境 C：每年被生成式工具取代的席位占比", "%", 0.04, 0.07, 0.10, "Assumed", "情境設定：取代快（第三方生成模型與 Canva、Figma 類工具奪席）；v0.3 由 6% 上調", None, None),
    ("sem_arr", "Semrush ARR（2026-05-29 季末 Total ARR 含約 480）", "US$M", 400, 480, 520, "Interested-party", Q2PR + "：Total ARR 27.10B「包含約 4.8 億美元 Semrush」", "10-Q：併購價 1,874、2026-04-28 交割；低案為 ARR 打折（單一來源說法）", CO),
    ("sem_mo", "Semrush 計入 FY2026 的月數（2026-04-28 至 2026-11-27）", "月", None, 7.0, None, "Derived", Q3Q + " Note 3（交割日 2026-04-28）；FY2026 結束日", "FY2027 起的年化增量＝ARR ×（1 − 月數 ÷ 12），加在 CMP 核心訂閱", None),
    ("wk_extra", "FY2027 第 53 週的營收增量（只在 FY2027；FY2028 起回到 52 週）", "US$M", 450, 520, 560, "Interested-party", Q4PR + "：FY2027 為 53 週，多出的一週在 Q1，約貢獻 5.2 億美元營收", "依 FY2026 兩客群訂閱營收占比分攤到 CMP 與 BP&C；只加在 FY2027，不進席位與單價指數，所以 FY2028 營收年增會因少一週而偏低約 2 個百分點", CO),
    ("ai_arr_26", "AI-first ARR：FY2026 年底", "US$M", 600, 650, 750, "Assumed", "Q2 超過 500、Q3 超過 650（公司法說，Interested-party）；Q4 新聞稿與法說摘要未揭露年底 AI-first ARR（未找到）；FY2026 AI-first 營收「超過 450」", "v0.3 由 800 下修，等於 Q3 的「超過 650」，即刻意保守地假設 Q4 不增；模型的 AI-first 營收＝年初與年底 ARR 平均；基準 650 配合情境 B 年增 60% 得 FY2027 營收約 845，與公司 FY2027 AI-first 營收目標「超過 850」相近（Interested-party，只作對照）", None),
    ("ai_rev_26", "AI-first 營收：FY2026（含於訂閱營收；實績）", "US$M", 450, 460, 480, "Interested-party", Q4PR + "：FY2026 AI-first 營收「超過 4.5 億美元」、年增逾三倍（more than triples）", "v0.3 由 540（Assumed）改為公司揭露值；公司只寫「超過 450」，基準取 460；定義：AI 原生產品的訂閱、點數方案與企業授權營收（公司自訂）", CO),
    ("ai_sh_c", "AI-first 營收中屬 CMP 客群的占比（其餘屬 BP&C）", "%", 0.6, 0.75, 0.9, "Assumed", "Firefly 應用、點數包與 GenStudio 屬 CMP；Acrobat AI Assistant 屬 BP&C；占比未揭露（未找到）", "只影響客群拆分，不影響合併營收", None),
    ("g_ai27_A", "情境 A：AI-first ARR 年增 FY2027", "%", 0.60, 0.80, 1.20, "Assumed", "情境設定：Q3 年增逾 150%、Q2→Q3 季增約 30%；樂觀＝高成長延續", None, None),
    ("g_ai27_B", "情境 B：AI-first ARR 年增 FY2027", "%", 0.30, 0.60, 0.80, "Assumed", "情境設定：成長自 150% 逐年減速", "承重 Assumed 之一（AI 增量）", None),
    ("g_ai27_C", "情境 C：AI-first ARR 年增 FY2027", "%", 0.10, 0.30, 0.60, "Assumed", "情境設定：免費增值與第三方模型壓縮定價", None, None),
    ("g_ai32_A", "情境 A：AI-first ARR 年增 FY2032", "%", 0.15, 0.25, 0.35, "Assumed", "線性收斂假設，無直接證據", None, None),
    ("g_ai32_B", "情境 B：AI-first ARR 年增 FY2032", "%", 0.05, 0.15, 0.25, "Assumed", "同上", None, None),
    ("g_ai32_C", "情境 C：AI-first ARR 年增 FY2032", "%", 0.0, 0.05, 0.15, "Assumed", "同上", None, None),
    ("price_0", "每生成請求單價（FY2026；US$；圖像與短影片的加權）", "US$", 0.04, 0.0725, 0.15, "Assumed", FFX + "；Standard 2,000 點＝9.99 美元：圖像 5 點（約 0.025 美元）、5 秒影片 100 點（約 0.50 美元）；以 90% 圖像／10% 影片加權 ≈ 0.0725", "未揭露請求量與組合（未找到）；點數用量由公司稱 Q1 季增逾 45%（Interested-party）", None),
    ("dp_A", "情境 A：每請求單價年變動", "%", -0.05, 0.0, 0.02, "Assumed", "情境設定：價格持平", None, None),
    ("dp_B", "情境 B：每請求單價年變動", "%", -0.10, -0.05, 0.0, "Assumed", "情境設定：年降 5%", None, None),
    ("dp_C", "情境 C：每請求單價年變動", "%", -0.20, -0.10, -0.05, "Assumed", "情境設定：年降 10%（模型成本下降、競品壓價）", None, None),
    ("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 2＝0.1 小時級，向量第 2 欄）", "tok", None, tkv("IF_TaskTokFresh", 1), None, "Analogy", TKS, "Adobe 未揭露 token（未找到）；Firefly 為圖像／影片生成，非文字 token，僅以文字任務量級類比；待 AI供應鏈 登錄生成式媒體推論成本", None),
    ("tok_cache", "Tokenomics IF_TaskTokCached（向量第 2 欄）", "tok", None, tkv("IF_TaskTokCached", 1), None, "Analogy", TKS, None, None),
    ("tok_dec", "Tokenomics IF_TaskTokDec（向量第 2 欄）", "tok", None, tkv("IF_TaskTokDec", 1), None, "Analogy", TKS, None, None),
    ("ctx_m", "每生成請求相對 0.1 小時文字任務的 token 當量倍數", "x", 0.5, 1.0, 4.0, "Assumed", "媒體生成成本與文字 token 無對應（無公開換算）；基準取 1；Adobe 稱 Q3 訂閱成本年增 24%（託管與資料中心貢獻 22 個百分點，含 AI 推論）", "承重 Assumed 之一；高案 4 倍", None),
    ("succ", "任務成功率（IF_TaskSucc_Terra 任務 2）", "x", None, tkv("IF_TaskSucc_Terra", 1), None, "Analogy", TKS, "每成功請求成本＝每次嘗試成本 ÷ 成功率", None),
    ("tkp_fL", "Luna 新鮮輸入價（US$／百萬 token）", "US$", None, tkv("IF_PriceFresh_Luna"), None, "Derived", TKS, "市場價，不自行重估", None),
    ("tkp_cL", "Luna 快取輸入價", "US$", None, tkv("IF_PriceCached_Luna"), None, "Derived", TKS, None, None),
    ("tkp_oL", "Luna 輸出價", "US$", None, tkv("IF_PriceOut_Luna"), None, "Derived", TKS, None, None),
    ("tkp_fT", "Terra 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Terra"), None, "Derived", TKS, None, None),
    ("tkp_cT", "Terra 快取輸入價", "US$", None, tkv("IF_PriceCached_Terra"), None, "Derived", TKS, None, None),
    ("tkp_oT", "Terra 輸出價", "US$", None, tkv("IF_PriceOut_Terra"), None, "Derived", TKS, None, None),
    ("tkp_fS", "Sol 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Sol"), None, "Derived", TKS, None, None),
    ("tkp_cS", "Sol 快取輸入價", "US$", None, tkv("IF_PriceCached_Sol"), None, "Derived", TKS, None, None),
    ("tkp_oS", "Sol 輸出價", "US$", None, tkv("IF_PriceOut_Sol"), None, "Derived", TKS, None, None),
    ("mix_L", "模型組合：Luna 占比", "%", None, 0.2, None, "Analogy", "選哪一層價格屬類比（工作單 G2.1）；Adobe 稱混用自有 Firefly 與合作模型，比例不揭露", "區間豁免：模型組合只決定有效 token 單價；依 Tokenomics 單價，全 Luna 約為組合價的 0.1 倍（route 案，Sens 有）、全 Sol 約 2 倍（tk_pscale 高案 2.0 倍涵蓋）；三占比合計須為 100%，不單獨列區間", None),
    ("mix_T", "模型組合：Terra 占比", "%", None, 0.6, None, "Analogy", "同上", "區間豁免：同 mix_L", None),
    ("mix_S", "模型組合：Sol 占比", "%", None, 0.2, None, "Analogy", "同上", "區間豁免：同 mix_L", None),
    ("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, "Assumed", "工作單 G2.2：模型組合案例", "只用於敏感度", None),
    ("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, "Assumed", "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動）", "聯動案例見 Sens「token 價格與請求售價聯動」", None),
    ("link_pass", "token 價格是否同步傳導到請求售價（0＝否；1＝是）", "0／1", None, 0, 1, "Assumed", "工作單 G2.2：價格與成本聯動案例", "只用於敏感度；1＝請求售價乘 tk_pscale", None),
    ("pd_tok", "token 價格年變動（待 AI供應鏈 登錄）", "%", -0.40, -0.25, 0.0, "Assumed", "Tokenomics 無年降幅登錄；待 AI供應鏈 登錄", "只作敏感度標記", None),
    ("emb_pct", "內嵌 AI 推論成本占營收（FY2026；含於點數方案與 Creative Cloud 內、無單獨計價的使用）", "%", 0.0075, 0.015, 0.03, "Assumed", "10-Q：訂閱營業成本含「AI inferencing costs」；Q3 訂閱成本年增 24%、託管與資料中心貢獻 22 個百分點（Derived：約 +112 百萬／季）；YTD 年增 17%、託管貢獻 17 個百分點；GAAP 毛利率 Q3 88.7% 對 89.3%", "公司未拆分 AI 推論成本（未找到）；高案 3% ≈ 近四季託管成本增量（約 3.7 億）的 2 倍", None),
    ("emb_g", "內嵌 AI 使用量年增", "%", 0.2, 0.4, 0.8, "Assumed", "生成點數消耗 Q1 季增逾 45%（公司法說，Interested-party）；Firefly 點數包與應用 ARR Q3 季增 40%", "成本＝使用量 ×（1＋token 價格年變動）", None),
    (SEC, "D. 損益與現金流驅動（GAAP；公司 non-GAAP 只作起點與對照；近四季＝FY2026 全年實績）"),
    ("cogs_adj_sh", "GAAP 營業成本中屬非 GAAP 調節項（SBC、攤銷）的比例＝（成本內 SBC＋攤銷）÷（非 GAAP 調節總額）", "%", None, "=(h_sbccogs_9m26+h_amcogs_9m26)/(h_ngoi_9m26-h_oi_9m26)", None, "Derived", Q3Q + " Note 9（成本內 SBC 101）；非 GAAP 調節表攤銷 143 減營業費用攤銷 112", "只用於由 GAAP 成本推非 GAAP 成本", None),
    ("ng_cogs", "非 GAAP 營業成本率（含內嵌 AI 推論）", "%", None, "=h_ngcogs_ltm/h_rev_ltm", "=h_ngcogs_ltm/h_rev_ltm+0.01", "Derived", "近四季（Hist 頁；非 GAAP 成本＝GAAP 成本 − 調節項內含於成本的部分，推估）", "基準全期持平；高案＝成本率再升 1 個百分點（Q3 訂閱成本年增 24% 的延伸風險）", None),
    ("ng_opex", "非 GAAP 營業費用率（只用於 Q4 FY2026 單季；FY2027 起改依增量利益率 inc_m）", "%", None, "=h_ngopx_ltm/h_rev_ltm", None, "Derived", "近四季（Hist 頁）", "v0.3 起 Q4 為實績，本列不再進 Q4E；保留作 FY2026 費用率對照", None),
    ("inc_m", "增量非 GAAP 營業利益率（營收每增 1 美元的營業利益增量）：FY2027 起", "%", 0.26, "=(h_ngoi_ltm-h_ngoi_25)/(h_rev_ltm-h_rev_25)", 0.45, "Derived", "FY2026 對 FY2025 斜率：非 GAAP 營業利益 12,000 對 10,986、營收 26,642 對 23,769（Hist 頁）＝35.3%；其他斜率：9M26 對 9M25 36.0%、FY2024→FY2025 42.7%、Q3 年增 26%（Derived）", "近兩年的增量利益率逐年下滑（託管與資料中心成本、Semrush 併入、AI 推論），本模型取最近一年斜率（工作單 G3.1：有證據的規模經濟依歷史延伸，不凍結）；低案＝Q3 單季年增斜率 26%；高案＝全期持平於 FY2026 營業利益率約 45%（Adobe 的歷史斜率下滑，持平屬上緣）；公司 FY2027 目標約 45% 為 Interested-party 只在 Recon 對照；承重 Assumed 之一", None),
    ("sbc_pct", "股票薪酬占營收（FY2026 實績；只作對照；FY2027 起依增量 sbc_inc）", "%", None, "=h_sbc_ltm/h_rev_ltm", None, "Derived", "FY2026 現金流量表 SBC ÷ 營收（Hist 頁）", "v0.3 起 Q4 為實績，本列不再進 Q4E", None),
    ("sbc_inc", "增量股票薪酬率（營收每增 1 美元的 SBC 增量）：FY2027 起", "%", 0.048, "=(h_sbc_ltm-h_sbc_25)/(h_rev_ltm-h_rev_25)", 0.0789, "Derived", "FY2026 對 FY2025：SBC 2,102 對 1,942（Hist 頁）；FY2024→FY2025 斜率 4.8%（低案）；高案＝全期持平於 FY2026 占比 7.9%", "SBC＝近四季 SBC＋斜率×營收增量。DCF 不加回 SBC", None),
    ("adj_pct", "非 GAAP 調節其他項（收購攤銷、遞延薪酬差、收購相關費用）占營收（不含一次性減損與或有損失）", "%", 0.005, "=(h_ngoi_ltm-h_oi_ltm-h_sbc_ltm-h_oneoff_ltm)/h_rev_ltm", 0.02, "Derived", "FY2026：非 GAAP 營業利益 − GAAP 營業利益 − SBC（現金流量表）− 一次性項目 253（商譽減損 70、或有損失 92、併購費 47、重組 44；Hist 頁）", "一次性項目只計入已發生期間，不外推；Semrush 無形資產攤銷將使攤銷上升（未另建模，高案涵蓋）", None),
    ("restr_q4", "Q4 FY2026 一次性項目（重組、併購費；實績，只作對照）", "US$M", None, 66.0, None, "Verified", Q4PR + " 非 GAAP 調節表：Q4 重組與相關費用 44、併購相關費用 22", "Q4E 直接讀 Hist 頁 Q4'26 實績；Q4 併購現金支出 296（新聞稿未寫標的，推測為 Topaz Labs，未核）", None),
    ("da_pct", "折舊與攤銷占營收", "%", 0.02, "=h_da_ltm/h_rev_ltm", 0.04, "Derived", "近四季（Hist 頁；含收購無形資產攤銷與應計利息）", None, None),
    ("cx_pct", "資本支出占營收（購置不動產與設備；資本化軟體未單獨揭露）", "%", 0.005, "=h_ppe_ltm/h_rev_ltm", 0.019, "Derived", "近四季（Hist 頁）；高案＝FY2023 比率 1.9%", None, None),
    ("nwc_k", "營運資金流入 ÷ 營收增量（以遞延營收變動為代理）", "x", 0.107, "=AVERAGE((h_ddr_24+h_ddr_25)/(h_rev_25-h_rev_23),h_ddr_ltm/(h_rev_ltm-h_rev_25))", 0.248, "Derived", "FY2024–FY2025 遞延營收變動 1,080 ÷ 營收增量 4,360＝24.8%；FY2026 306 ÷ 2,873＝10.7%；基準為兩者平均", "其他營運資產負債變動（稅、應收等）未取得完整分項、波動大（9M26 −345），不計；高案＝FY2024–25 比率，低案＝FY2026", None),
    ("int_y", "現金與投資收益率（其他收入淨額 ÷ 現金與短期投資）", "%", 0.02, "=h_othinc_ltm/cash_0", 0.045, "Derived", "FY2026 其他收入 197 ÷ 現金與短期投資 5,639（Q3 末）", "利息費用另以 ie_0 計；基準取歷史比率", None),
    ("bb_pct", "回購占自由現金流比例（FY2027 起）", "%", 0.8, 0.95, 1.1, "Assumed", "FY2025 回購 11,281 對 FCF 9,852（114%）；FY2026 8,844 對 10,218（87%）", "不影響 FCFF DCF；影響每股盈餘與期末現金", None),
    (SEC, "E. 公司指引、賣方共識與其他對照（只作對照，不進模型；Interested-party）"),
    ("g_rev_q4", "指引 Q4 FY2026 營收（中點）", "US$M", None, 6825.0, None, "Interested-party", Q3PR + "：6,800–6,850", NOTM, CO),
    ("g_ngopm_q4", "指引 Q4 FY2026 非 GAAP 營業利益率", "%", None, 0.44, None, "Interested-party", Q3PR + "：約 44.0%", NOTM, CO),
    ("g_rev26", "指引 FY2026 營收（中點）", "US$M", None, 26601.0, None, "Interested-party", Q3PR + "：26,576–26,626", NOTM, CO),
    ("g_ngopm26", "指引 FY2026 非 GAAP 營業利益率", "%", None, 0.45, None, "Interested-party", Q3PR + "：約 45.0%", NOTM, CO),
    ("g_eps26", "指引 FY2026 非 GAAP EPS（中點）", "US$", None, 24.475, None, "Interested-party", Q3PR + "：24.45–24.50", NOTM, CO),
    ("g_arr26", "指引 FY2026 Total Adobe ARR 年增（年底）", "%", None, 0.102, None, "Interested-party", Q3PR + "：10.2%（Q3 實績 11.2%，含 Semrush）", NOTM, CO),
    ("g_rev27", "指引 FY2027 營收（中點；含第 53 週）", "US$M", None, 28000.0, None, "Interested-party", Q4PR + "：27,900–28,100", NOTM, CO),
    ("g_ngopm27", "指引 FY2027 非 GAAP 營業利益率", "%", None, 0.45, None, "Interested-party", Q4PR + "：約 45.0%", NOTM, CO),
    ("g_eps27", "指引 FY2027 非 GAAP EPS（中點）", "US$", None, 28.10, None, "Interested-party", Q4PR + "：28.00–28.20（稀釋股數約 365）", NOTM, CO),
    ("g_arr27", "指引 FY2027 年底 Total Adobe ARR 年增", "%", None, 0.03, None, "Interested-party", Q4PR + "：約 3%（FY2026 實績 9.5%，目標 10.2%）", NOTM, CO),
    ("g_ai27", "指引 FY2027 AI-first 營收", "US$M", None, 850.0, None, "Interested-party", CALL4 + "：「超過 8.5 億美元」", NOTM, CO),
    ("c_rev26", "賣方共識 FY2026 營收", "US$M", None, 26610.0, None, "Interested-party", "https://stockanalysis.com/stocks/adbe/forecast/（S&P Global；頁面 2026-10-13，Q3 後；Q4 財報前，已過期）：26.61B", NOTM, SELL),
    ("c_rev27", "賣方共識 FY2027 營收", "US$M", None, 29040.0, None, "Interested-party", "同上：摘要框 29.04B（明細表鎖住；Q4 財報前，已過期）", NOTM, SELL),
    ("c_eps27", "賣方共識 FY2027 非 GAAP EPS", "US$", None, 27.51, None, "Interested-party", "同上：摘要框 27.51（247wallst 2026-09-30 載 27.62）", NOTM, SELL),
    ("c_tp", "賣方平均目標價（39 位；低 195、高 373；中位 260.50）", "US$", None, 272.31, None, "Interested-party", "https://stockanalysis.com/stocks/adbe/forecast/（S&P Global，2026-10-13）", NOTM, SELL),
    ("c_date", "共識資料日", "日期", None, D(2026, 10, 13), None, "Verified", "同上頁面標示（財報後、現價日前 31 日；逾期）", NOTM, None),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
INP = _tdb.own(INP, __file__, has_src2=False)
# 情境驅動對照：(鍵, 項目, 單位, 引用鍵(A,B,C))
SCN_ROWS = [
    ("scn_repl", "每年被生成式工具取代的席位占比", "%", ("repl_A", "repl_B", "repl_C")),
    ("scn_ai27", "AI-first ARR 年增 FY2027", "%", ("g_ai27_A", "g_ai27_B", "g_ai27_C")),
    ("scn_ai32", "AI-first ARR 年增 FY2032", "%", ("g_ai32_A", "g_ai32_B", "g_ai32_C")),
    ("scn_dp", "每請求單價年變動", "%", ("dp_A", "dp_B", "dp_C")),
    ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC")),
]

# ───────── Hist ─────────
# 欄：C FY2023, D FY2024, E FY2025, F 9M25, G 9M26, H Q4'25, I FY2026＝近四季(9M26+Q4'26), J Q1'26, K Q2'26, L Q3'26, M Q4'26（v0.3 起 I 欄改為 FY2026 全年；舊版為 Q4'25＋9M26）
HCOLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M"]
HSUF = ["23", "24", "25", "9m25", "9m26", "q425", "ltm", "q126", "q226", "q326", "q426"]
HLAB = ["FY2023", "FY2024", "FY2025", "9M25", "9M26", "Q4'25", "FY2026（9M26＋Q4'26）", "Q1'26", "Q2'26", "Q3'26", "Q4'26"]
N = None
# (鍵, 項目, [FY23, FY24, FY25, 9M25, 9M26, Q4'25, (FY2026 公式或 None), Q1'26, Q2'26, Q3'26, Q4'26], 標記)
HIST = [
    ("cmp", "創意與行銷專業人士（CMP）訂閱營收", [13425, 14749, 16303, 12058, 13577, 4245, "sum", 4390, 4536, 4651, 4700], "Verified"),
    ("bpc", "商務專業人士與消費者（BP&C）訂閱營收", [4744, 5662, 6495, 4777, 5540, 1718, "sum", 1780, 1855, 1905, 1950], "Verified"),
    ("osub", "其他訂閱營收（客群外；原 Publishing & Advertising 訂閱）", [115, 110, 106, 80, 79, 26, "sum", 28, 25, 26, 25], "Verified"),
    ("sub", "訂閱營收合計", [18284, 20521, 22904, 16915, 19196, 5989, "sum", 6198, 6416, 6582, 6675], "Verified"),
    ("prod", "產品營收", [460, 386, 325, 251, 246, 74, "sum", 90, 89, 67, 87], "Verified"),
    ("svc", "服務與其他營收", [665, 598, 540, 409, 334, 131, "sum", 110, 113, 111, 104], "Verified"),
    ("rev", "營收合計", [19409, 21505, 23769, 17575, 19776, 6194, "sum", 6398, 6618, 6760, 6866], "Verified"),
    ("cogs", "營業成本（GAAP）", [2354, 2358, 2551, 1902, 2142, 649, "sum", 664, 715, 763, 813], "Verified"),
    ("rd", "研發", [3473, 3944, 4294, 3196, 3596, 1098, "sum", 1110, 1198, 1288, 1233], "Verified"),
    ("sm", "銷售與行銷", [5351, 5764, 6488, 4760, 5419, 1728, "sum", 1708, 1884, 1827, 1890], "Verified"),
    ("ga", "一般與行政（含 FY2026 商譽減損 70、或有損失）", [1413, 1529, 1573, 1152, 1497, 421, "sum", 463, 546, 488, 474], "Verified"),
    ("amort", "營業費用內無形資產攤銷", [168, 169, 157, 120, 112, 37, "sum", 35, 37, 40, 38], "Derived"),
    ("oi", "營業利益（GAAP）", [6650, 6741, 8706, 6445, 7010, 2261, "sum", 2418, 2238, 2354, 2418], "Verified"),
    ("nonop", "營業外收支淨額（利息費用、投資損益、其他收入）", [149, 190, 28, 25, 7, 3, "sum", 4, 0, 3, -42], "Verified"),
    ("pt", "稅前利益", [6799, 6931, 8734, 6470, 7017, 2264, "sum", 2422, 2238, 2357, 2376], "Verified"),
    ("tx", "所得稅費用", [1371, 1371, 1604, 1196, 1589, 408, "sum", 533, 526, 530, 511], "Verified"),
    ("ni", "稅後淨利（GAAP）", [5428, 5560, 7130, 5274, 5428, 1856, "sum", 1889, 1712, 1827, 1865], "Verified"),
    ("eps", "EPS 稀釋（GAAP；US$）", [11.82, 12.36, 16.70, 12.26, 13.47, 4.45, 18.27, 4.60, 4.25, 4.62, 4.8], "Verified"),
    ("dsh", "稀釋加權股數（百萬股）", [459, 450, 427, 430, 403, 417, 399, 411, 402, 395, 388], "Verified"),
    ("othinc", "其他收入淨額（主要為利息收入）", [246, 311, 248, 191, 157, 57, "sum", 62, 47, 48, 40], "Verified"),
    ("intexp", "利息費用", [113, 169, 263, 197, 194, 66, "sum", 63, 65, 66, 66], "Verified"),
    ("sbc", "股票薪酬（現金流量表）", [1718, 1833, 1942, 1453, 1582, 489, "sum", 509, 534, 539, 520], "Verified"),
    ("da", "折舊、攤銷與應計利息（現金流量表）", [872, 857, 818, 634, 582, 184, "sum", 174, 193, 215, 228], "Verified"),
    ("ppe", "購置不動產與設備（資本支出）", [360, 183, 179, 145, 180, 34, "sum", 37, 58, 85, 50], "Verified"),
    ("cfo", "營業現金流", [7302, 8056, 10031, 6871, 7646, 3160, "sum", 2958, 2165, 2523, 2802], "Verified"),
    ("ddr", "遞延營收變動（現金流量表）", [536, 309, 771, 275, 71, 496, "sum", 340, -223, -46, 235], "Verified"),
    ("ngoi", "營業利益（非 GAAP）", [8918, 10019, 10986, 8162, 8954, 2824, "sum", 3035, 2945, 2974, 3046], "Interested-party"),
    ("ngeps", "非 GAAP 稀釋 EPS（US$）", [16.07, 18.42, 20.94, 15.45, 18.15, 5.50, 24.52, 6.06, 5.96, 6.13, 6.38], "Interested-party"),
    ("oneoff", "一次性項目（商譽減損、或有損失、併購相關費用、重組；非 GAAP 調節項）", [160, 1063, 1, 0, 187, 1, "sum", 64, 105, 18, 66], "Derived"),
    ("sbccogs", "成本內股票薪酬（10-Q Note 9）", [N, N, N, N, 101, N, N, N, N, 35, N], "Verified"),
    ("amcogs", "成本內無形資產攤銷（非 GAAP 調節表攤銷 143 − 營業費用攤銷 112）", [N, N, N, N, 31, N, N, N, N, 18, N], "Derived"),
    ("ngcogs", "非 GAAP 營業成本（推估＝GAAP 成本 − 調節項比例×（非 GAAP 營業利益 − GAAP 營業利益））", [N, N, N, N, "={c}{cogs}-cogs_adj_sh*({c}{ngoi}-{c}{oi})", "={c}{cogs}-cogs_adj_sh*({c}{ngoi}-{c}{oi})", "sum", N, N, N, "={c}{cogs}-cogs_adj_sh*({c}{ngoi}-{c}{oi})"], "Derived"),
    ("ngopx", "非 GAAP 營業費用（推估＝營收 − 非 GAAP 成本 − 非 GAAP 營業利益）", [N, N, N, N, "={c}{rev}-{c}{ngcogs}-{c}{ngoi}", "={c}{rev}-{c}{ngcogs}-{c}{ngoi}", "sum", N, N, N, "={c}{rev}-{c}{ngcogs}-{c}{ngoi}"], "Derived"),
    ("cashinv", "現金＋短期投資（期末）", [N, N, 6595, N, N, 6595, N, 6890, 5626, 5639, 5947], "Verified"),
    ("arr", "Total Adobe ARR（期末，美元百萬；公司自訂；公司稱 FY2026 年增 9.5%，與本列兩年相除 11.5% 不同，推測為年度匯率重設基期，未核）", [N, N, 25200, N, N, 25200, N, 26060, 27100, 27500, 28100], "Interested-party"),
    ("rpo", "剩餘履約義務 RPO（期末）", [N, N, 22520, N, N, 22520, N, 22220, 22270, 22160, 23360], "Verified"),
    ("emp", "全職員工（期末）", [N, N, 31360, N, N, 31360, N, N, N, N, N], "Verified"),
    ("seg_dm", "舊分部：Digital Media 營收（FY2026 起合併為單一分部；僅對照）", [14216, 15864, 17649, N, N, N, N, N, N, N, N], "Verified"),
    ("seg_dx", "舊分部：Digital Experience 營收", [4893, 5366, 5864, N, N, N, N, N, N, N, N], "Verified"),
    ("seg_pa", "舊分部：Publishing and Advertising 營收", [300, 275, 256, N, N, N, N, N, N, N, N], "Verified"),
    ("termfee", "併購終止費（Figma；FY2024 GAAP 營業費用單獨列示，Q1 FY2024 認列；非經常）", [0, 1000, 0, 0, 0, 0, "sum", 0, 0, 0, 0], "Verified"),
]
