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
Q3PR = "https://www.sec.gov/Archives/edgar/data/0000796343/000079634326000147/adbeex991q326.htm（8-K 附件 99.1，Q3 FY2026 新聞稿，2026-09-10）"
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
    ("data_date", "資料截止日（本版最晚一筆市場輸入；公司財報實績仍為 2026-09-22 申報的 Q3 FY2026 10-Q）", "日期", None, PXDATE, None, "Derived", f"{_PSP} 價格日", "README 首列與 HTML 表頭分列資料截止日、成品日、股價基準日", None),
    ("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{_PSP}（代號 ADBE）價格日", "全批統一現價日（工作單 G14）；v0.1 為 2026-11-27", None),
    ("val_date", "評價日（最近一季資產負債表日）", "日期", None, D(2026, 8, 28), None, "Verified", Q3Q + " 資產負債表日", "Q4 FY2026 於 2026-11-27 結束、尚未公布（預計 2026-12-09，Trading Economics 行事曆）", None),
    ("fy_end", "FY2026 結束日（Q4 結束日）", "日期", None, D(2026, 11, 27), None, "Verified", "公司會計年度：11 月最後一個週五；Q3 10-Q 與 Q4 FY2026 目標", "DCF 第一期＝評價日至本日（約 91 天）", None),
    ("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條", "持有期間＝現價日起 12 個月；折現期間＝評價日起", None),
    ("px", "現價（" + PXC["date"] + " 收盤）", "US$", None, PXC["close"], None, "Verified", f"{_PSP}（代號 ADBE），經 software_ai/data/tools/px.py 讀取；{PXC['source']}", "v0.1 現價 234.79（2026-11-27；Fox Business 與 StockAnalysis 兩處同值，對照 Trading Economics 234.14）；Yahoo Finance 日線收盤未還原股利，交易所官方收盤價未取得；Q4 FY2026 財報預計約 2026-12-09，現價日在公布前", None),
    ("sh_basic", "流通股數（10-Q 封面，2026-09-18）", "百萬股", None, 389.2, None, "Verified", Q3Q + " 封面", "法定申報封面為主來源（工作單 G2.4）；之後的回購未計（下次財報更新）。期間不一致：股數為 2026-09-18（封面），現金與債務為 2026-08-28（資產負債表日），間隔 21 天；以 Q4 回購假設 bb_q4 基準 2,200 的 21÷91、現價 " + f"{PXC['close']:.2f}" + " 估，期間內回購約 " + f"{2200*21/91/PXC['close']:.1f}" + " 百萬股（約 " + f"{2200*21/91/PXC['close']/389.2:.2%}" + "）——股數已含、現金未扣，DCF 每股價值約高估 " + f"{2200*21/91/PXC['close']/389.2:.1%}" + "（Derived 估算，不調整）", None),
    ("rsu_dil", "RSU＋PSU 流通在外（2026-08-28；RSU 12.8＋PSU 0.6）", "百萬股", None, 13.4, None, "Verified", Q3Q + " Note 9：RSU 12.8M、PSU 0.6M", "全額計入（DCF 標準規格第 3 節）", None),
    ("forfeit", "RSU／PSU 預期沒收率（1 −（預期歸屬 11.7＋0.5）÷ 流通在外 13.4）", "%", 0.0, 0.0896, 0.15, "Derived", Q3Q + " Note 9：RSU 預期歸屬 11.7M、PSU 0.5M", "由 10-Q 預期歸屬數字相除；高案 15%", None),
    ("opt_dil", "選擇權庫藏股法淨增股數", "百萬股", None, 0.0, 1.0, "Assumed", Q3Q + " Note 9 摘錄未見選擇權表（未找到）", "未找到選擇權餘額與履約價；基準 0，高案 1.0 百萬股（上界試算）", None),
    ("cash_0", "現金、約當現金與短期投資（2026-08-28）", "US$M", None, "=h_cashinv_q326", None, "Derived", Q3PR + " 資產負債表：現金 4,359＋短期投資 1,280", "長期投資不計", None),
    ("debt_0", "債務本金（優先債券面額 6,150＋商業本票 250）", "US$M", None, 6400.0, None, "Verified", Q3Q + " Note 14：債券面額合計 6,150；商業本票 250（帳面 248）", "營業租賃不計入淨債務（工作單 G2.5）；融資租賃未找到（視為 0）；其中 1,350 於 12 個月內到期，公司擬再融資", None),
    ("sh_eps0", "Q4 2026 稀釋股數（EPS 用）", "百萬股", None, 389.0, None, "Interested-party", Q3PR + " Q4 FY2026 targets：稀釋股數約 389 百萬", "EPS 用庫藏股法口徑；DCF 每股價值另以含全數 RSU 的評價股數（見 Val）", CO),
    ("bb_q4", "Q4 FY2026 回購金額", "US$M", 1500, 2200, 3000, "Assumed", "Q3 回購 2,232、9M 回購 6,820（10-Q Note 11）；授權餘額 24.55B", "只影響現金與 EPS，不影響 FCFF DCF", None),
    ("ie_0", "利息費用（年；近四季 Q4'25 66＋9M26 194）", "US$M", None, 260.0, None, "Verified", Q3PR + "；Q4 FY2025 新聞稿", "債務維持本金不變（到期債券以新債再融資，Assumed）", None),
    (SEC, "B. 折現率、估值與目標價設定"),
    ("rf", "無風險利率（美國 10 年期公債，" + PXR["date"] + "）", "%", None, PXR["value"], None, PXR["tag"], f"software_ai/data/market_params_{PXD}.json rf.US（經 px.py 讀取）：{PXR['source']}", "v0.1 為 4.85%（FRED DGS10，2026-11-25）；本版隨全批統一值；FRED 公布 12-02 值後應複核", None),
    ("rf_date", "rf 資料日", "日期", None, RFDATE, None, "Verified", f"market_params_{PXD}.json rf.US.date", "供逾期核對（Recon）", None),
    ("beta_y", "原始 β：Yahoo Finance（5 年月報酬）", "x", 0.96, 1.41, 1.86, "Analogy", "https://finance.yahoo.com/quote/ADBE/key-statistics/（WebFetch；頁面載流通股 389.2M，即 2026-09 後；無日期標示）", "無資料日；區間＝基準 ∓ 0.45（原始 β 動 0.45 使 Blume 調整後採用 β 動 0.30，DCF 規格第 4 節與 docs/plan/自算產業β_20261105.md 的 ∓0.3 規則，Analogy；兩來源各一案，兩來源同時動另列一案）", None),
    ("beta_fx", "原始 β：Fox Business（2026-11-27）", "x", 0.92, 1.37, 1.82, "Analogy", "https://www.foxbusiness.com/quote?stockTicker=ADBE（頁面標示 2026-11-27 13:00）", "Schwab 研究頁與 StockAnalysis 同日載 1.38（皆可能同一資料商），不當獨立來源；故只有 Yahoo 與 Fox 兩個來源（工作單 G12.2：至少兩來源，已滿足；區間∓0.45 同上）", None),
    ("blume_a", "Blume 調整權重", "x", None, 0.67, None, "Assumed", "Blume (1971) 慣例 β_adj＝0.67×β＋0.33", None, None),
    ("beta", "β（Blume 調整後兩來源平均）", "x", None, "=AVERAGE(blume_a*beta_y+1-blume_a,blume_a*beta_fx+1-blume_a)", None, "Derived", "兩來源 Blume 調整後平均", None, None),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格 v1.0 第 2 節預設 5%（4–6%）", None, None),
    ("kd_pre", "稅前債務成本（2035 年到期 5.30% 債券票面）", "%", 0.045, 0.053, 0.06, "Verified", Q3Q + " Note 14：5.30% 2035 年債券（2025-01 發行）", "近一次發行票面；債務占資本結構約 6%，影響小", None),
    ("tax", "稅率（NOPAT 與損益；GAAP 有效稅率）", "%", 0.18, 0.225, 0.25, "Assumed", Q3Q + "：9M26 有效稅率 23%（Q3 22%）；FY2025 18%；公司 FY2026 GAAP 稅率目標約 22.5%（Interested-party，只作對照）", "2025 美國稅法預期降低現金稅率（10-Q）；未建現金稅橋（已付稅 9M26 1,529 對 GAAP 稅 1,589）", None),
    ("ng_tax", "非 GAAP 稅率（只用於非 GAAP EPS 對照；Q3 FY2026 反推）", "%", None, "=1-h_ngeps_q326*h_dsh_q326/(h_ngoi_q326+h_othinc_q326-h_intexp_q326)", None, "Derived", Q3PR + "：Q3 非 GAAP EPS 6.13、稀釋股數 395、非 GAAP 營業利益 2,974、其他收入 48、利息費用 66", "公司非 GAAP 稅率未直接取得（未找到），以 Q3 反推約 18%；只影響非 GAAP EPS 顯示，不進 DCF", None),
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
    ("rel_ps_now", "ADBE 現行 P/S 相對值（現價 × 流通股 ÷ 近四季營收 ÷ 同業中位 P/S）", "x", None, "=px*sh_basic/(h_rev_q425+h_rev_9m26)/ps_peer", None, "Derived", f"公式：現價（{PXC['date']}）× 流通股 389.2 ÷（Q4 FY2025＋9M26 營收 25,970）÷ 同業中位 P/S（{PPF}：own_ps {PP_OWN:.2f} 與此一致）", "只供對照（Val 與 Recon 的現行相對值）；不進主模型", None),
    ("rel_mult", "相對倍數係數（ADBE 對同業中位數；取相對倍數歷史讀數的幾何平均基準）", "x", RMJ["sens"]["low"], RMJ["geo_base"], RMJ["sens"]["high"], "Derived", f"software_ai/data/relmult_hist/out/adobe.json（方法 {RM_METHOD[:2]}，生成日 {RM_GEN}）：geo_base（base_source：{RMJ['base_source']}）；低／高＝sens.low／sens.high；窗口 2021-12-31 至 2026-09-30，同業 {len(RMJ['peers'])} 家", f"方法 v2（歷史相對倍數規格第 4 節 B：成長比取同業有值 ≥ max(3, ⌈n/2⌉)＝{GR['threshold']} 家的最近季，{GR['quarter']} 季 {GR['n_peers']} 家）：成長比 {GR['value']:.3f}＝ADBE TTM 營收年增 {GR['company_g']:.1%} ÷ 同業中位 {GR['peer_median_g']:.1%}；P/S 讀數 {RMJ['ps_reading']:.3f}、PSG 讀數 {RMJ['psg_reading']:.3f}，分歧 {RMJ['divergence']:.1%}（{'超過' if RMJ['divergence_gt_30pct'] else '未超過'} 30%）；歷史序列本版未加新季，數值與 v0.1（2026-11-30 重建，方法 v2）相同；兩讀數相近，但基準仍是歷史中位數的函數，屬 Derived（非 Assumed），Comparable 仍是高度承重項", None),
    ("rm_ps", "relmult_hist：ps_only 讀數（P/S 相對值歷史中位數）", "x", None, RMJ["ps_reading"], None, "Derived", "software_ai/data/relmult_hist/out/adobe.json：ps_only", "只供 Sens 案例；不進主模型", None),
    ("rm_psg", "relmult_hist：psg_only 讀數（PSG 相對值歷史中位數 × 現行成長比）", "x", None, RMJ["psg_reading"], None, "Derived", "software_ai/data/relmult_hist/out/adobe.json：psg_only（方法 v2）", "只供 Sens 案例；不進主模型", None),
    (SEC, "C. 命題驅動（原型 S：按席位計價）：核心訂閱＝席位指數 × 每席位單價指數（席位被生成式工具取代＝侵蝕）；AI-first 營收按生成請求計價（增量）；推論成本讀 Tokenomics 快照；v0.2 改讀 unit_economics"),
    ("q4g_c", "Q4 FY2026 創意與行銷專業人士（CMP）訂閱營收年增（對 Q4 FY2025 4,245）", "%", 0.095, 0.11, 0.125, "Assumed", "Q1／Q2／Q3 年增 12%／13%／13%（公司揭露，含 Semrush：Q2 約 40 百萬、Q3 全季）；基準取低於 Q3 的 13%：公司指引中點隱含全公司營收年增 10.2%，歷史上實績高於指引約 1%（Q4 FY2025 指引 6,075–6,100 對實績 6,194，Derived 未入帳）；低案約等於指引隱含", "承重 Assumed 之一（Q4 為第一期現金流）", None),
    ("q4g_b", "Q4 FY2026 商務專業人士與消費者（BP&C）訂閱營收年增（對 Q4 FY2025 1,718）", "%", 0.125, 0.14, 0.155, "Assumed", "Q1／Q2／Q3 年增 16%／16%／16%（公司揭露）；基準略降；低案約等於指引隱含", None, None),
    ("g_osub", "其他訂閱營收年增（Publishing & Advertising 訂閱；FY2023–FY2025：115、110、106）", "%", -0.08, -0.04, 0.0, "Assumed", "FY2023→FY2025 年均 −4%（10-K）", "占營收 0.4%，不承重", None),
    ("g_prod", "產品營收年增（FY2023–FY2025：460、386、325；9M26 246 對 251）", "%", -0.12, -0.05, 0.0, "Assumed", "9M26 年增 −2%、FY2025 −16%", "占營收 1.2%，不承重", None),
    ("g_svc", "服務與其他營收年增（FY2023–FY2025：665、598、540；9M26 334 對 409）", "%", -0.20, -0.12, -0.04, "Assumed", "9M26 年增 −18%、FY2025 −10%", "占營收 1.8%，不承重", None),
    ("sg_c27", "CMP 席位淨成長：FY2027（體積；不含 AI 取代與價格）", "%", 0.02, 0.04, 0.06, "Assumed", "公司未揭露席位數（未找到）；Total Adobe ARR 年增 11.2%（Q3，含 Semrush 約 2 個百分點）；FY2026 ARR 目標 10.2% 已含遞延的 Creative Cloud 調價與免費增值（公司說法）", "席位數與每席位年費未揭露，席位×單價為指數拆分，無法由公開資料單獨驗證；待 unit_economics 擴充", None),
    ("sg_c32", "CMP 席位淨成長：FY2032", "%", 0.0, 0.02, 0.03, "Assumed", "線性收斂假設，無直接證據", "承重 Assumed 之一", None),
    ("pg_c", "CMP 每席位單價年增（價格、方案組合、升級）", "%", 0.0, 0.025, 0.04, "Assumed", "公司稱已遞延 Creative Cloud 調價（Q2 法說，Interested-party；估計約一半的 ARR 影響來自遞延調價）", "承重 Assumed 之一", None),
    ("sg_b27", "BP&C 席位淨成長：FY2027", "%", 0.05, 0.08, 0.11, "Assumed", "BP&C 訂閱年增 Q1／Q2／Q3＝16%／16%／16%（含 Acrobat AI Assistant 與 Express）", None, None),
    ("sg_b32", "BP&C 席位淨成長：FY2032", "%", 0.02, 0.04, 0.06, "Assumed", "線性收斂假設，無直接證據", None, None),
    ("pg_b", "BP&C 每席位單價年增", "%", 0.0, 0.02, 0.04, "Assumed", "無單價揭露（未找到）", None, None),
    ("exp_c", "CMP 營收中按席位計價且可被生成式工具替代的占比", "%", 0.3, 0.5, 0.7, "Assumed", "Creative Cloud 個人與團隊按席位；企業 CX 方案（AEM、Analytics 等）按合約或用量，不屬席位；占比未揭露（未找到）", "承重 Assumed 之一；侵蝕＝取代率 × 本占比", None),
    ("exp_b", "BP&C 營收中按席位計價且可被取代的占比", "%", 0.15, 0.3, 0.5, "Assumed", "Acrobat 與 Express 多為個人或團隊席位；AI 工具對文件工作的取代未揭露", None, None),
    ("repl_A", "情境 A：每年被生成式工具取代的席位占比", "%", None, 0.01, None, "Assumed", "情境設定：取代慢（Adobe 以自有 Firefly 與合作模型吸收需求）", "取代率 × 席位占比 ＝ 年侵蝕", None),
    ("repl_B", "情境 B：每年被生成式工具取代的席位占比", "%", None, 0.03, None, "Assumed", "情境設定：中度；公司對 AI 威脅不揭露席位流失（未找到）；風險因素稱「AI solutions may continue to modify workforce needs」", "承重 Assumed 之一", None),
    ("repl_C", "情境 C：每年被生成式工具取代的席位占比", "%", None, 0.06, None, "Assumed", "情境設定：取代快（第三方生成模型與 Canva、Figma 類工具奪席）", None, None),
    ("sem_arr", "Semrush ARR（2026-05-29 季末 Total ARR 含約 480）", "US$M", 400, 480, 520, "Interested-party", Q2PR + "：Total ARR 27.10B「包含約 4.8 億美元 Semrush」", "10-Q：併購價 1,874、2026-04-28 交割；低案為 ARR 打折（單一來源說法）", CO),
    ("sem_mo", "Semrush 計入 FY2026 的月數（2026-04-28 至 2026-11-27）", "月", None, 7.0, None, "Derived", Q3Q + " Note 3（交割日 2026-04-28）；FY2026 結束日", "FY2027 起的年化增量＝ARR ×（1 − 月數 ÷ 12），加在 CMP 核心訂閱", None),
    ("ai_arr_26", "AI-first ARR：FY2026 年底", "US$M", 700, 800, 900, "Assumed", "Q2 超過 500、Q3 超過 650（公司法說，Interested-party）；Q3 年增逾 150%", "AI-first ARR 為公司自訂指標，未揭露美元精確值；Q4 增量取近兩季增量約 150", None),
    ("ai_rev_26", "AI-first 營收：FY2026（含於訂閱營收；四個季末 ARR 的區間平均）", "US$M", 450, 540, 620, "Assumed", "Q3 FY2025「已超過 250 年底目標」（公司）、Q2 FY2026 超過 500、Q3 超過 650；季營收≈季平均 ARR÷4", "公司未揭露 AI-first 營收（未找到）；AI-first ARR 與營收口徑不同（ARR 為年化合約值）", None),
    ("ai_sh_c", "AI-first 營收中屬 CMP 客群的占比（其餘屬 BP&C）", "%", 0.6, 0.75, 0.9, "Assumed", "Firefly 應用、點數包與 GenStudio 屬 CMP；Acrobat AI Assistant 屬 BP&C；占比未揭露（未找到）", "只影響客群拆分，不影響合併營收", None),
    ("g_ai27_A", "情境 A：AI-first ARR 年增 FY2027", "%", None, 0.80, None, "Assumed", "情境設定：Q3 年增逾 150%、Q2→Q3 季增約 30%；樂觀＝高成長延續", None, None),
    ("g_ai27_B", "情境 B：AI-first ARR 年增 FY2027", "%", None, 0.60, None, "Assumed", "情境設定：成長自 150% 逐年減速", "承重 Assumed 之一（AI 增量）", None),
    ("g_ai27_C", "情境 C：AI-first ARR 年增 FY2027", "%", None, 0.30, None, "Assumed", "情境設定：免費增值與第三方模型壓縮定價", None, None),
    ("g_ai32_A", "情境 A：AI-first ARR 年增 FY2032", "%", None, 0.25, None, "Assumed", "線性收斂假設，無直接證據", None, None),
    ("g_ai32_B", "情境 B：AI-first ARR 年增 FY2032", "%", None, 0.15, None, "Assumed", "同上", None, None),
    ("g_ai32_C", "情境 C：AI-first ARR 年增 FY2032", "%", None, 0.05, None, "Assumed", "同上", None, None),
    ("price_0", "每生成請求單價（FY2026；US$；圖像與短影片的加權）", "US$", 0.04, 0.0725, 0.15, "Assumed", FFX + "；Standard 2,000 點＝9.99 美元：圖像 5 點（約 0.025 美元）、5 秒影片 100 點（約 0.50 美元）；以 90% 圖像／10% 影片加權 ≈ 0.0725", "未揭露請求量與組合（未找到）；點數用量由公司稱 Q1 季增逾 45%（Interested-party）", None),
    ("dp_A", "情境 A：每請求單價年變動", "%", None, 0.0, None, "Assumed", "情境設定：價格持平", None, None),
    ("dp_B", "情境 B：每請求單價年變動", "%", None, -0.05, None, "Assumed", "情境設定：年降 5%", None, None),
    ("dp_C", "情境 C：每請求單價年變動", "%", None, -0.10, None, "Assumed", "情境設定：年降 10%（模型成本下降、競品壓價）", None, None),
    ("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 2＝0.1 小時級，向量第 2 欄）", "tok", None, tkv("IF_TaskTokFresh", 1), None, "Analogy", TKS, "Adobe 未揭露 token（未找到）；Firefly 為圖像／影片生成，非文字 token，僅以文字任務量級類比；待 AI供應鏈 登錄生成式媒體推論成本", None),
    ("tok_cache", "Tokenomics IF_TaskTokCached（向量第 2 欄）", "tok", None, tkv("IF_TaskTokCached", 1), None, "Analogy", TKS, None, None),
    ("tok_dec", "Tokenomics IF_TaskTokDec（向量第 2 欄）", "tok", None, tkv("IF_TaskTokDec", 1), None, "Analogy", TKS, None, None),
    ("ctx_m", "每生成請求相對 0.1 小時文字任務的 token 當量倍數", "x", 0.5, 1.0, 4.0, "Assumed", "媒體生成成本與文字 token 無對應（無公開換算）；基準取 1；Adobe 稱 Q3 訂閱成本年增 24%（託管與資料中心貢獻 22 個百分點，含 AI 推論）", "承重 Assumed 之一；高案 4 倍", None),
    ("succ", "任務成功率（IF_TaskSucc_Terra 任務 1）", "x", None, tkv("IF_TaskSucc_Terra", 1), None, "Analogy", TKS, "每成功請求成本＝每次嘗試成本 ÷ 成功率", None),
    ("tkp_fL", "Luna 新鮮輸入價（US$／百萬 token）", "US$", None, tkv("IF_PriceFresh_Luna"), None, "Derived", TKS, "市場價，不自行重估", None),
    ("tkp_cL", "Luna 快取輸入價", "US$", None, tkv("IF_PriceCached_Luna"), None, "Derived", TKS, None, None),
    ("tkp_oL", "Luna 輸出價", "US$", None, tkv("IF_PriceOut_Luna"), None, "Derived", TKS, None, None),
    ("tkp_fT", "Terra 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Terra"), None, "Derived", TKS, None, None),
    ("tkp_cT", "Terra 快取輸入價", "US$", None, tkv("IF_PriceCached_Terra"), None, "Derived", TKS, None, None),
    ("tkp_oT", "Terra 輸出價", "US$", None, tkv("IF_PriceOut_Terra"), None, "Derived", TKS, None, None),
    ("tkp_fS", "Sol 新鮮輸入價", "US$", None, tkv("IF_PriceFresh_Sol"), None, "Derived", TKS, None, None),
    ("tkp_cS", "Sol 快取輸入價", "US$", None, tkv("IF_PriceCached_Sol"), None, "Derived", TKS, None, None),
    ("tkp_oS", "Sol 輸出價", "US$", None, tkv("IF_PriceOut_Sol"), None, "Derived", TKS, None, None),
    ("mix_L", "模型組合：Luna 占比", "%", None, 0.2, None, "Analogy", "選哪一層價格屬類比（工作單 G2.1）；Adobe 稱混用自有 Firefly 與合作模型，比例不揭露", None, None),
    ("mix_T", "模型組合：Terra 占比", "%", None, 0.6, None, "Analogy", "同上", None, None),
    ("mix_S", "模型組合：Sol 占比", "%", None, 0.2, None, "Analogy", "同上", None, None),
    ("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, "Assumed", "工作單 G2.2：模型組合案例", "只用於敏感度", None),
    ("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, "Assumed", "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動）", "聯動案例見 Sens「token 價格與請求售價聯動」", None),
    ("link_pass", "token 價格是否同步傳導到請求售價（0＝否；1＝是）", "0／1", None, 0, 1, "Assumed", "工作單 G2.2：價格與成本聯動案例", "只用於敏感度；1＝請求售價乘 tk_pscale", None),
    ("pd_tok", "token 價格年變動（待 AI供應鏈 登錄）", "%", -0.40, -0.25, 0.0, "Assumed", "Tokenomics 無年降幅登錄；待 AI供應鏈 登錄", "只作敏感度標記", None),
    ("emb_pct", "內嵌 AI 推論成本占營收（FY2026；含於點數方案與 Creative Cloud 內、無單獨計價的使用）", "%", 0.0075, 0.015, 0.03, "Assumed", "10-Q：訂閱營業成本含「AI inferencing costs」；Q3 訂閱成本年增 24%、託管與資料中心貢獻 22 個百分點（Derived：約 +112 百萬／季）；YTD 年增 17%、託管貢獻 17 個百分點；GAAP 毛利率 Q3 88.7% 對 89.3%", "公司未拆分 AI 推論成本（未找到）；高案 3% ≈ 近四季託管成本增量（約 3.7 億）的 2 倍", None),
    ("emb_g", "內嵌 AI 使用量年增", "%", 0.2, 0.4, 0.8, "Assumed", "生成點數消耗 Q1 季增逾 45%（公司法說，Interested-party）；Firefly 點數包與應用 ARR Q3 季增 40%", "成本＝使用量 ×（1＋token 價格年變動）", None),
    (SEC, "D. 損益與現金流驅動（GAAP；公司 non-GAAP 只作起點與對照；近四季＝Q4 FY2025＋9M FY2026）"),
    ("cogs_adj_sh", "GAAP 營業成本中屬非 GAAP 調節項（SBC、攤銷）的比例＝（成本內 SBC＋攤銷）÷（非 GAAP 調節總額）", "%", None, "=(h_sbccogs_9m26+h_amcogs_9m26)/(h_ngoi_9m26-h_oi_9m26)", None, "Derived", Q3Q + " Note 9（成本內 SBC 101）；非 GAAP 調節表攤銷 143 減營業費用攤銷 112", "只用於由 GAAP 成本推非 GAAP 成本", None),
    ("ng_cogs", "非 GAAP 營業成本率（含內嵌 AI 推論）", "%", None, "=h_ngcogs_ltm/h_rev_ltm", "=h_ngcogs_ltm/h_rev_ltm+0.01", "Derived", "近四季（Hist 頁；非 GAAP 成本＝GAAP 成本 − 調節項內含於成本的部分，推估）", "基準全期持平；高案＝成本率再升 1 個百分點（Q3 訂閱成本年增 24% 的延伸風險）", None),
    ("ng_opex", "非 GAAP 營業費用率（只用於 Q4 FY2026 單季；FY2027 起改依增量利益率 inc_m）", "%", None, "=h_ngopx_ltm/h_rev_ltm", None, "Derived", "近四季（Hist 頁）", "Q4 為單季預測，持平於近四季（工作單 G2.3）", None),
    ("inc_m", "增量非 GAAP 營業利益率（營收每增 1 美元的營業利益增量）：FY2027 起", "%", 0.26, "=(h_ngoi_9m26-h_ngoi_9m25)/(h_rev_9m26-h_rev_9m25)", 0.4535, "Derived", "9M26 對 9M25 斜率：非 GAAP 營業利益 8,954 對 8,162、營收 19,776 對 17,575（Hist 頁）；其他斜率：FY2024→FY2025 42.7%、FY2023→FY2025 47.4%、Q3 年增 26%（Derived）", "近兩年的增量利益率逐年下滑（託管與資料中心成本、Semrush 併入、AI 推論），本模型取最近一年斜率（工作單 G3.1：有證據的規模經濟依歷史延伸，不凍結）；低案＝Q3 單季年增斜率 26%；高案＝全期持平於近四季營業利益率 45.35%（Adobe 的歷史斜率下滑，持平屬上緣）；公司 FY2026 目標約 45% 為 Interested-party 只在 Recon 對照；承重 Assumed 之一", None),
    ("sbc_pct", "股票薪酬占營收（只用於 Q4 FY2026 單季；FY2027 起改依增量 sbc_inc）", "%", None, "=h_sbc_ltm/h_rev_ltm", None, "Derived", "近四季現金流量表 SBC ÷ 營收（Hist 頁）", "Q4 為單季預測", None),
    ("sbc_inc", "增量股票薪酬率（營收每增 1 美元的 SBC 增量）：FY2027 起", "%", 0.048, "=(h_sbc_9m26-h_sbc_9m25)/(h_rev_9m26-h_rev_9m25)", 0.0797, "Derived", "9M26 對 9M25：SBC 1,582 對 1,453（Hist 頁）；FY2024→FY2025 斜率 4.8%（低案）；高案＝全期持平於近四季占比 8.0%", "SBC＝近四季 SBC＋斜率×營收增量。DCF 不加回 SBC", None),
    ("adj_pct", "非 GAAP 調節其他項（收購攤銷、遞延薪酬差、收購相關費用）占營收（不含一次性減損與或有損失）", "%", 0.005, "=(h_ngoi_ltm-h_oi_ltm-h_sbc_ltm-h_oneoff_ltm)/h_rev_ltm", 0.02, "Derived", "近四季：非 GAAP 營業利益 − GAAP 營業利益 − SBC（現金流量表）− 一次性項目 188（商譽減損 70、或有損失 92、併購費 26；Hist 頁）", "一次性項目只計入已發生期間，不外推；Semrush 無形資產攤銷將使攤銷上升（未另建模，高案涵蓋）", None),
    ("restr_q4", "Q4 FY2026 一次性項目（重組、減損、或有損失）", "US$M", None, 0.0, None, "Assumed", "10-Q 與 8-K 未見 Q4 重組公告（未找到）；Topaz Labs 併購（約 3.4 億美元現金，預計 Q4 交割）不入模型", "已發生的 9M26 一次性項目（商譽減損 70、或有損失 92）在 Hist 實績內", None),
    ("da_pct", "折舊與攤銷占營收", "%", 0.02, "=h_da_ltm/h_rev_ltm", 0.04, "Derived", "近四季（Hist 頁；含收購無形資產攤銷與應計利息）", None, None),
    ("cx_pct", "資本支出占營收（購置不動產與設備；資本化軟體未單獨揭露）", "%", 0.005, "=h_ppe_ltm/h_rev_ltm", 0.019, "Derived", "近四季（Hist 頁）；高案＝FY2023 比率 1.9%", None, None),
    ("nwc_k", "營運資金流入 ÷ 營收增量（以遞延營收變動為代理）", "x", 0.032, "=AVERAGE((h_ddr_24+h_ddr_25)/(h_rev_25-h_rev_23),h_ddr_9m26/(h_rev_9m26-h_rev_9m25))", 0.248, "Derived", "FY2024–FY2025 遞延營收變動 1,080 ÷ 營收增量 4,360＝24.8%；9M26 71 ÷ 2,201＝3.2%；基準為兩者平均", "其他營運資產負債變動（稅、應收等）未取得完整分項、波動大（9M26 −345），不計；高案＝FY2024–25 比率，低案＝9M26", None),
    ("int_y", "現金與投資收益率（其他收入淨額 ÷ 現金與短期投資）", "%", 0.02, "=h_othinc_ltm/cash_0", 0.045, "Derived", "近四季其他收入 Q4'25 57＋9M26 157 ÷ 現金與短期投資 5,639", "利息費用另以 ie_0 計；基準取歷史比率", None),
    ("bb_pct", "回購占自由現金流比例（FY2027 起）", "%", 0.8, 0.95, 1.1, "Assumed", "FY2025 回購 11,281 對 FCF 9,852（114%）；9M26 6,820 對 7,466（91%）", "不影響 FCFF DCF；影響每股盈餘與期末現金", None),
    (SEC, "E. 公司指引、賣方共識與其他對照（只作對照，不進模型；Interested-party）"),
    ("g_rev_q4", "指引 Q4 FY2026 營收（中點）", "US$M", None, 6825.0, None, "Interested-party", Q3PR + "：6,800–6,850", NOTM, CO),
    ("g_ngopm_q4", "指引 Q4 FY2026 非 GAAP 營業利益率", "%", None, 0.44, None, "Interested-party", Q3PR + "：約 44.0%", NOTM, CO),
    ("g_rev26", "指引 FY2026 營收（中點）", "US$M", None, 26601.0, None, "Interested-party", Q3PR + "：26,576–26,626", NOTM, CO),
    ("g_ngopm26", "指引 FY2026 非 GAAP 營業利益率", "%", None, 0.45, None, "Interested-party", Q3PR + "：約 45.0%", NOTM, CO),
    ("g_eps26", "指引 FY2026 非 GAAP EPS（中點）", "US$", None, 24.475, None, "Interested-party", Q3PR + "：24.45–24.50", NOTM, CO),
    ("g_arr26", "指引 FY2026 Total Adobe ARR 年增（年底）", "%", None, 0.102, None, "Interested-party", Q3PR + "：10.2%（Q3 實績 11.2%，含 Semrush）", NOTM, CO),
    ("c_rev26", "賣方共識 FY2026 營收", "US$M", None, 26610.0, None, "Interested-party", "https://stockanalysis.com/stocks/adbe/forecast/（S&P Global；頁面 2026-10-13，Q3 後）：26.61B", NOTM, SELL),
    ("c_rev27", "賣方共識 FY2027 營收", "US$M", None, 29040.0, None, "Interested-party", "同上：摘要框 29.04B（明細表鎖住）", NOTM, SELL),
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
# 欄：C FY2023, D FY2024, E FY2025, F 9M25, G 9M26, H Q4'25, I LTM(Q4'25+9M26), J Q1'26, K Q2'26, L Q3'26
HCOLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
HSUF = ["23", "24", "25", "9m25", "9m26", "q425", "ltm", "q126", "q226", "q326"]
HLAB = ["FY2023", "FY2024", "FY2025", "9M25", "9M26", "Q4'25", "近四季（Q4'25＋9M26）", "Q1'26", "Q2'26", "Q3'26"]
N = None
# (鍵, 項目, [FY23, FY24, FY25, 9M25, 9M26, Q4'25, (LTM 公式或 None), Q1'26, Q2'26, Q3'26], 標記)
HIST = [
    ("cmp", "創意與行銷專業人士（CMP）訂閱營收", [13425, 14749, 16303, 12058, 13577, 4245, "sum", 4390, 4536, 4651], "Verified"),
    ("bpc", "商務專業人士與消費者（BP&C）訂閱營收", [4744, 5662, 6495, 4777, 5540, 1718, "sum", 1780, 1855, 1905], "Verified"),
    ("osub", "其他訂閱營收（客群外；原 Publishing & Advertising 訂閱）", [115, 110, 106, 80, 79, 26, "sum", 28, 25, 26], "Verified"),
    ("sub", "訂閱營收合計", [18284, 20521, 22904, 16915, 19196, 5989, "sum", 6198, 6416, 6582], "Verified"),
    ("prod", "產品營收", [460, 386, 325, 251, 246, 74, "sum", 90, 89, 67], "Verified"),
    ("svc", "服務與其他營收", [665, 598, 540, 409, 334, 131, "sum", 110, 113, 111], "Verified"),
    ("rev", "營收合計", [19409, 21505, 23769, 17575, 19776, 6194, "sum", 6398, 6618, 6760], "Verified"),
    ("cogs", "營業成本（GAAP）", [2354, 2358, 2551, 1902, 2142, 649, "sum", 664, 715, 763], "Verified"),
    ("rd", "研發", [3473, 3944, 4294, 3196, 3596, 1098, "sum", 1110, 1198, 1288], "Verified"),
    ("sm", "銷售與行銷", [5351, 5764, 6488, 4760, 5419, 1728, "sum", 1708, 1884, 1827], "Verified"),
    ("ga", "一般與行政（含 FY2026 商譽減損 70、或有損失）", [1413, 1529, 1573, 1152, 1497, 421, "sum", 463, 546, 488], "Verified"),
    ("amort", "營業費用內無形資產攤銷", [168, 169, 157, 120, 112, 37, "sum", 35, 37, 40], "Derived"),
    ("oi", "營業利益（GAAP）", [6650, 6741, 8706, 6445, 7010, 2261, "sum", 2418, 2238, 2354], "Verified"),
    ("nonop", "營業外收支淨額（利息費用、投資損益、其他收入）", [149, 190, 28, 25, 7, 3, "sum", 4, 0, 3], "Verified"),
    ("pt", "稅前利益", [6799, 6931, 8734, 6470, 7017, 2264, "sum", 2422, 2238, 2357], "Verified"),
    ("tx", "所得稅費用", [1371, 1371, 1604, 1196, 1589, 408, "sum", 533, 526, 530], "Verified"),
    ("ni", "稅後淨利（GAAP）", [5428, 5560, 7130, 5274, 5428, 1856, "sum", 1889, 1712, 1827], "Verified"),
    ("eps", "EPS 稀釋（GAAP；US$）", [11.82, 12.36, 16.70, 12.26, 13.47, 4.45, N, 4.60, 4.25, 4.62], "Verified"),
    ("dsh", "稀釋加權股數（百萬股）", [459, 450, 427, 430, 403, 417, N, 411, 402, 395], "Verified"),
    ("othinc", "其他收入淨額（主要為利息收入）", [246, 311, 248, 191, 157, 57, "sum", 62, 47, 48], "Verified"),
    ("intexp", "利息費用", [113, 169, 263, 197, 194, 66, "sum", 63, 65, 66], "Verified"),
    ("sbc", "股票薪酬（現金流量表）", [1718, 1833, 1942, 1453, 1582, 489, "sum", 509, 534, 539], "Verified"),
    ("da", "折舊、攤銷與應計利息（現金流量表）", [872, 857, 818, 634, 582, 184, "sum", 174, 193, 215], "Verified"),
    ("ppe", "購置不動產與設備（資本支出）", [360, 183, 179, 145, 180, 34, "sum", 37, 58, 85], "Verified"),
    ("cfo", "營業現金流", [7302, 8056, 10031, 6871, 7646, 3160, "sum", 2958, 2165, 2523], "Verified"),
    ("ddr", "遞延營收變動（現金流量表）", [536, 309, 771, 275, 71, 496, "sum", 340, -223, -46], "Verified"),
    ("ngoi", "營業利益（非 GAAP）", [8918, 10019, 10986, 8162, 8954, 2824, "sum", 3035, 2945, 2974], "Interested-party"),
    ("ngeps", "非 GAAP 稀釋 EPS（US$）", [16.07, 18.42, 20.94, 15.45, 18.15, 5.50, N, 6.06, 5.96, 6.13], "Interested-party"),
    ("oneoff", "一次性項目（商譽減損、或有損失、併購相關費用；非 GAAP 調節項）", [160, 1063, 1, 0, 187, 1, "sum", 64, 105, 18], "Derived"),
    ("sbccogs", "成本內股票薪酬（10-Q Note 9）", [N, N, N, N, 101, N, N, N, N, 35], "Verified"),
    ("amcogs", "成本內無形資產攤銷（非 GAAP 調節表攤銷 143 − 營業費用攤銷 112）", [N, N, N, N, 31, N, N, N, N, 18], "Derived"),
    ("ngcogs", "非 GAAP 營業成本（推估＝GAAP 成本 − 調節項比例×（非 GAAP 營業利益 − GAAP 營業利益））", [N, N, N, N, "={c}{cogs}-cogs_adj_sh*({c}{ngoi}-{c}{oi})", "={c}{cogs}-cogs_adj_sh*({c}{ngoi}-{c}{oi})", "sum", N, N, N], "Derived"),
    ("ngopx", "非 GAAP 營業費用（推估＝營收 − 非 GAAP 成本 − 非 GAAP 營業利益）", [N, N, N, N, "={c}{rev}-{c}{ngcogs}-{c}{ngoi}", "={c}{rev}-{c}{ngcogs}-{c}{ngoi}", "sum", N, N, N], "Derived"),
    ("cashinv", "現金＋短期投資（期末）", [N, N, 6595, N, N, 6595, N, 6890, 5626, 5639], "Verified"),
    ("arr", "Total Adobe ARR（期末，美元百萬；公司自訂）", [N, N, 25200, N, N, 25200, N, 26060, 27100, 27500], "Interested-party"),
    ("rpo", "剩餘履約義務 RPO（期末）", [N, N, 22520, N, N, 22520, N, 22220, 22270, 22160], "Verified"),
    ("emp", "全職員工（期末）", [N, N, 31360, N, N, 31360, N, N, N, N], "Verified"),
    ("seg_dm", "舊分部：Digital Media 營收（FY2026 起合併為單一分部；僅對照）", [14216, 15864, 17649, N, N, N, N, N, N, N], "Verified"),
    ("seg_dx", "舊分部：Digital Experience 營收", [4893, 5366, 5864, N, N, N, N, N, N, N], "Verified"),
    ("seg_pa", "舊分部：Publishing and Advertising 營收", [300, 275, 256, N, N, N, N, N, N, N], "Verified"),
    ("termfee", "併購終止費（Figma；FY2024 GAAP 營業費用單獨列示，Q1 FY2024 認列；非經常）", [0, 1000, 0, 0, 0, 0, "sum", 0, 0, 0], "Verified"),
]
