# Oracle（ORCL）個股模型 v0.7.1（v0.7.1＝FY2028 AI 資本支出改用設備總帳；v0.6.2＝Q2 10-Q 租賃、租金、利息收入補入；v0.6.1＝Q2 10-Q 其他欄位與現價 12-18；v0.6.0＝FY27 Q2 財報滾入：評價錨點 FY27Q1 → FY27Q2〔評價日 2026-11-30〕，Thesis／CF 的 FY2027 拆成上半年實績＋下半年模型，2026-11 增資改由 11-30 資產負債表計入〔不再 pro forma〕；工作單 oracle/docs/workorders/20261215_oracle_v0.6.0_FY27Q2滾入.md）。以下為 v0.4.7 時的說明（v0.4.7＝Oracle v0.4.6 驗收報告採用項（Andy 2026-11-09 確認採用規劃書，J1–J4 預設）：kd／r_new 改用 2026-11 新債定價、非 AI 營運資金、λ 與經濟汰換壓力 Sens、評等邊界統一、tp_date 公式化；v0.4.5＝v0.4.1＝v0.4＋In 頁情境驅動對照；v0.4.2＝Sens 敏感度覆蓋（原則第 9 節）；v0.4.3＝Tokenomics 快照 v21.9；三者基準數值不變；v0.4.4＝2026-11-02 股債增資納入（In 頁 I2 節）；命題＋營收分部架構；docs/plan/個股模型原則_命題加營收分部.md）
# 用法：python3 oracle/build_oracle.py raw.xlsx ；再以 LibreOffice headless 重算：
#   soffice --headless --calc --convert-to xlsx --outdir oracle/dist raw.xlsx
# 會計年度 FY(t)＝t−1 年 6 月～t 年 5 月（FY2027＝2026-06～2027-05）。金額：十億美元（US$B），MW 為 IT 口徑（MW-IT）。
# 工作表（順序固定）：README → In → Q → Thesis → Seg → PL → CF → Val → Recon → Sens → Sources
# 環境變數 SENS_OVR＝JSON {In 鍵: 值}：只替換基準值（敏感度建置用，scripts/sens_v04.py）；成品不設。
import sys, os, re, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
OVR = json.loads(os.environ.get("SENS_OVR", "{}"))
TKV = "v22.0"   # 外部稽核優化 W3-5（2026-11-23）：快照統一到 v22.0（v21.10 → v22.0；本模型讀的名稱值逐一相同）。v0.4.3：Tokenomics 快照 v21.4 → v21.9；v0.4.5：v21.9 → v21.10（兩次基準數值都不變；名稱清單同 v21.4 快照＝microsoft/data/tokenomics_names.txt）
TKS = json.load(open(os.path.join(HERE, "data", f"tokenomics_snapshot_{TKV}.json"), encoding="utf-8"))
TK = TKS["items"]
SENS_F = os.path.join(HERE, "data", "sens_v04.json")
SENS = json.load(open(SENS_F, encoding="utf-8")) if (os.path.exists(SENS_F) and not OVR) else None
REV_F = os.path.join(HERE, "data", "reverse_v047.json")   # v0.4.7：反解（scripts/reverse_v047.py）
REV = json.load(open(REV_F, encoding="utf-8")) if (os.path.exists(REV_F) and not OVR) else None
_R5F = os.path.join(HERE, "data", "reverse_v05.json")
if REV and os.path.exists(_R5F):   # v0.7.1：評等分界與現價隱含值統一用 RevDCF 頁同一份反解（兩支程式容差不同，會顯示成 13.17 與 13.16）
    _r5 = json.load(open(_R5F, encoding="utf-8")); _p5 = next(d for d in _r5["drivers"] if d["id"] == "p_new")
    if abs(_r5["px"] - REV["px"]) < 1e-6:
        REV.update({k: _p5[k] for k in ("eq_px", "neutral") if _p5[k] is not None})
# v0.4.4：環境變數 ORCL_WF_FREEZE＝JSON {情境: {欄: [投資級債, 新股, 高息債]}}：瀑布三列改填常數（只供 scripts/decomp_v044.py 拆解用）；成品不設。
WF_FREEZE = json.loads(os.environ.get("ORCL_WF_FREEZE", "{}"))

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
KEY = PatternFill("solid", fgColor="FFF2CC"); GREY = Font(color="808080")
wb = openpyxl.Workbook()
SC = ("A", "B", "C")
SCN = {"A": "情境 A（樂觀：依公司時程交付、不延誤）", "B": "情境 B（基準：依 FY27Q1 交付速度、延誤 3 個月）", "C": "情境 C（保守：OpenAI 相關容量實現 60%、延誤 6 個月）"}
YRS = list(range(2026, 2033))                       # Seg／PL／CF 年度欄：C＝FY2026A … I＝FY2032
yc = lambda y: get_column_letter(3 + y - 2026)
FY = [y for y in YRS if y >= 2027]
# Thesis 欄（v0.6.0）：C＝FY27 上半年 H1（2026-06～11，實績期；AI 部分為估計）、D＝FY27 Q3–Q4 H2（模型）、E＝FY2027 全年、F＝FY2028 … J＝FY2032
tc = lambda y: get_column_letter(5 + y - 2027)
GEN = ("h100", "gb200", "gb300", "vr200")
GNAME = {"h100": "Hopper H100", "gb200": "GB200 NVL72", "gb300": "GB300 NVL72", "vr200": "VR200 NVL72"}


def hdr(ws, row, labels, c0=1):
    for j, h in enumerate(labels, c0):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR


def dn(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def tkv(name, g):
    return TK[name]["values"][GNAME[g]]["基準"]


# =====================================================================================
# In
# =====================================================================================
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字＝輸入；黑字＝公式；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見本頁最後一節「情境驅動對照」〔v0.4.5〕）。金額：十億美元（US$B）；MW＝IT 口徑（MW-IT）；每 MW 金額：百萬美元／MW·年（＝US$B／GW·年）"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。「沿用 v0.3.1」＝沿用 oracle/legacy_v0.3 舊引擎 company.json 已核准的參數（原出處見來源欄）"
hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
PR_Q1 = "Oracle Q1 FY27 財報新聞稿（8-K 2026-09-10 附件 99.1）"
PR_Q2 = "Oracle Q2 FY27 財報新聞稿（8-K 2026-12-14 附件 99.1；oracle/data/oracle_facts_20261215.json）"
KEEP1 = "沿用 Q1 FY27 10-Q（Q2 10-Q 已於 v0.6.1／v0.6.2 補入的欄位除外）"
FACTS2 = "oracle/data/oracle_facts_20261215.json"
K10 = "Oracle FY2026 10-K（2026-06-22；附註 13 分部）"
Q10 = "Oracle FY27 Q1 10-Q（2026-09-11）"
Q10B = "Oracle FY27 Q2 10-Q（2026-12-15；SEC 0001193125-26-497485）"
FACTS = "oracle/data/oracle_facts_20261007.json"
CO = "oracle/legacy_v0.3/company.json"

sec("A. 股價、股數")
inp("px", "現價（2026-12-23 收盤）", "US$", None, 117.82, None, "Verified", "markets/prices/closes_latest.csv（每週換價，Yahoo Finance 日線）：ORCL 2026-12-23 收盤 117.82", "v0.7.0 為 2026-12-23 收盤 117.82；v0.6.2 為 2026-12-18 收盤 120.46")
inp("px_date", "現價日（px 的收盤日）", "日期", None, "=DATE(2026,12,23)", None, "Verified", "同 px", "README、Val 與 tp_date 以本列組字（原則第 10 節第 13、26 條）；v0.6.2 為 2026-12-18")
inp("sh_out", "普通股流通在外（Q2 10-Q 封面，2026-12-10；已含 2026-11-04 新股）", "十億股", None, 3.023736, None, "Interested-party", Q10 + " 封面（" + FACTS + " sh.out.20260907）", "Q1 FY27 已含 ATM 發行 1.41 億股；2026-11-04 交割的新股另列 ex_sh（I2 節）")
inp("opt_dil", "稀釋股數加項（選擇權等）", "十億股", None, 0.034, None, "Derived", "Q1 FY27 稀釋加權 3.000 − 基本加權 2.966（" + FACTS + " sh.dilW／sh.basicW.fy27q1）", "各年沿用。與另一算法 opt_dil_alt（下一列）差 1.40%，超過 1% 門檻：主值維持本列，待 Andy 決定（Gemini G-A01 第 19 批 A01-orcl-02）；Sens 另列一案")
inp("opt_dil_alt", "稀釋股數加項：另一算法（待 Andy 決定；只作 Sens）", "十億股", None, "=0.076+0.005*(1-49.37/px)", None, "Assumed", "FY26 10-K 附註 11：服務型未歸屬 RSU 約 81 百萬股、既得選擇權約 5 百萬股（加權履約價 49.37）；" + Q10 + " 只揭露 Q1 新授予 RSU 2 百萬股與選擇權約 0.4 百萬股、沒收與取消 4 百萬股，未揭露期末餘額與 Q1 既得數（Gemini G-A01 第 19 批 A01-orcl-02）", "推估成分：期末未歸屬 RSU 約 76 百萬股為 Gemini 以 10-K 餘額經 Q1 變動推估（Q1 既得數未揭露，屬推估）；選擇權 5 百萬股以現價庫藏股法（約 2.56）。合計約 0.0786（以 101.19 計），比主值 0.034 多 0.044（評價股數約 +1.40%）。DCF 標準規格第 3 節：差距 >1% 須並列請示")
inp("mcps_sh", "強制轉換特別股轉換股數（2029-01-15，FY2029 計入）", "十億股", None, 0.031238, None, "Derived", "Series D 50,000 股 × 轉換比率上限 624.7657（" + FACTS + " mcps.convShares）", "沿用 v0.3.1：一律轉股、取稀釋最大")

sec("B. 命題：已連網 MW 路徑與延誤（沿用 v0.3.1 scenarios.mwPath／delayMonths）")
inp("mw_fy26", "已連網 AI MW-IT（FY2026 年底）", "MW", None, 2035, None, "Derived", "FY26 交付 1.2 GW（IT 口徑，不再除 1.2）＋期初 835；Q2 FY27 法說：Abilene 455,000 顆 GB200「across 832 megawatts of IT load」；公司逐季揭露的 MW 即 IT 口徑（Abilene 直接證實，其他站點為推論）", "v0.7.0；v0.6.2 為 1,835（把公司數字當設施口徑再除 PUE 1.2）")
inp("mw_q1", "已連網 AI MW-IT（FY27Q1 末，2026-08-31）", "MW", None, 2885, None, "Derived", "2,035 ＋ Q1 交付 850 MW（IT 口徑）；Q2 FY27 法說：Abilene 455,000 顆 GB200「across 832 megawatts of IT load」；公司逐季揭露的 MW 即 IT 口徑（Abilene 直接證實，其他站點為推論）", "v0.7.0；v0.6.2 為 2,543")
inp("mw_q2", "已連網 AI MW-IT（FY27Q2 末，2026-11-30；v0.6.0 錨點）", "MW", "=mw_q1+350", "=mw_q1+850", "=mw_q1+1000", "Assumed", "本季交付 MW 未揭露：比照 Q1 的 850 MW。低＝法說「上半年交付超過 FY26 全年 1.2 GW」只保證 350；高＝Q1 法說預告每季約 1 GW", "v0.7.0；v0.6.2 為 3,251")
for s, p, c, d in (("A", 4000, 9017, 0), ("B", 3400, 9017, 3), ("C", 1200, 6564, 6)):
    inp(f"pace_{s}", f"情境 {s}：併網速度", "MW-IT／年", None, p, None, "Interested-party／Derived" if s != "C" else "Derived",
        {"A": "公司 Q1 預告每季約 1 GW × 4（IT 口徑，v0.7.0 起不除 1.2）", "B": "FY27Q1 實際 850 MW × 4（IT 口徑）", "C": "FY26 歷史 1.2 GW（IT 口徑）"}[s], "沿用 v0.3.1（" + CO + " scenarios.mwPath.pace）")
    inp(f"cap_{s}", f"情境 {s}：合約容量上限（已簽站點）", "MW-IT", None, c, None, "Derived／Assumed" if s == "C" else "Derived",
        "2,885 ＋ Oracle 承租五個 Stargate 站點 8.1 GW（Epoch 估計，設施）÷ 1.2 − 已交付 Abilene 618＝9,017；核對：公司計畫 FY27–FY28 部署約 7 GW → 約 9,035" + ("；C＝2,885＋（9,017 − 2,885）× OpenAI 相關實現 60%（Project Jupiter 不可抗力，2026-09-24；區間 50–70%）" if s == "C" else ""), "沿用 v0.3.1（" + CO + " scenarios.mwPath.contracted）；上限以後不假設新簽站點")
    inp(f"delay_{s}", f"情境 {s}：建設延誤（計費路徑後移月數）", "月", None, d, None, "Assumed",
        "沿用 v0.3.1（" + CO + " scenarios.delayMonths）：保守 6（Jupiter 天然氣管線延後近 6 個月）、基準 3、積極 0", "敏感度 0／3／6／12 月")
inp("u_bill", "計費比例（計費 MW ÷ 延誤後在役 MW）", "x", None, 0.95, None, "Assumed", "定義：計費 MW ÷ 延誤後在役 MW（模型參數）。公司稱 AI 基礎設施利用率 97.9%（Q1 FY27 法說，Interested-party），分母與計費口徑未揭露，只作參照", "v0.7.0 起每 MW 年收入由公司營收與 RPO 除以計費 MW 推得，計費比例在分子分母抵銷，改它不影響目標價，所以不再列敏感度")

sec("C. 命題：世代組合（沿用 v0.3.1 fleet；Assumed）")
for g, v, lo, hi in (("h100", 0.20, 0.10, 0.30), ("gb200", 0.55, 0.45, 0.70), ("gb300", 0.25, 0.10, 0.35)):
    inp(f"om_{g}", f"Q1 末在役世代占比：{GNAME[g]}", "%", lo, v, hi, "Assumed", "Oracle 未揭露機隊世代組合（找不到）；Abilene（已連網約 20%）為 GB200（二手）", "沿用 v0.3.1（" + CO + " fleet.openMix）")
inp("nm27_gb300", "FY2027 新增產能中 GB300 占比（其餘 VR200）", "%", None, 1.0, None, "Assumed", "沿用 v0.3.1 fleet.newMix：FY27 GB300 100%", "VR200 2027 下半年起交付")
inp("nm28_gb300", "FY2028 新增產能中 GB300 占比（其餘 VR200）", "%", 0.0, 0.5, 1.0, "Assumed", "沿用 v0.3.1 fleet.newMix：FY28 GB300 50%／VR200 50%", "區間：VR200 提前或延後一年")
inp("nm29_gb300", "FY2029 起新增產能中 GB300 占比（其餘 VR200）", "%", 0.0, 0.0, 0.5, "Assumed", "沿用 v0.3.1 fleet.newMix：FY29–FY31 VR200 100%", "—")
inp("rf_h100_30", "FY2030 汰換：H100 在役量的比例（換成 VR200）", "%", None, 0.5, None, "Assumed", "GPU 經濟壽命 6 年（Tokenomics IF_DeprLifeIT；Oracle 伺服器耐用年限 6 年，10-K）：H100 約 FY24–FY25 上線", "v0.3.1 為觸頂後穩態汰換；本版改依世代年份（判斷，見報告第 5 節）")
inp("rf_h100_31", "FY2031 汰換：H100 在役量的比例", "%", None, 0.5, None, "Assumed", "同上", "—")
inp("rf_gb200_32", "FY2032 汰換：GB200 在役量的比例", "%", None, 1.0, None, "Assumed", "GB200 約 FY26 上線", "GB300 以後的汰換落在 FY2033 以後（模型期外；永續價值改用穩態汰換）")

sec(f"D. 命題：每 MW 經濟性（Tokenomics {TKV} 快照，基準成本情境；修正一自 v19.0 升級，與 MAG 相同；v0.4.3 由 v21.4 換入 v21.9、v0.4.5 換 v21.10、外部稽核優化 W3-5〔2026-11-23〕換 v22.0，基準欄不變）")
for g in GEN:
    inp(f"he_{g}", f"每 MW 年持有成本（經濟口徑）IF_HoldEcon｜{GNAME[g]}", "US$M／MW·年", round(TK["IF_HoldEcon"]["values"][GNAME[g]]["低成本"], 4), round(tkv("IF_HoldEcon", g), 4), round(TK["IF_HoldEcon"]["values"][GNAME[g]]["高成本"], 4), "Derived", f"oracle/data/tokenomics_snapshot_{TKV}.json（Tokenomics {TKV}，{TKS['source']['commit'][:7]}；名稱清單同 microsoft/data）Interface!13 列", "低／高＝Tokenomics 低成本／高成本情境（只作敏感度）")
for g in GEN:
    inp(f"cx_{g}", f"每 MW IT 資本支出 IF_CapexIT｜{GNAME[g]}", "US$M／MW", None, round(tkv("IF_CapexIT", g), 4), None, "Derived", "同上 Interface!9 列（只含 IT；機房以租賃取得）", "沿用 v0.3.1 methodology.perMw.capexName")
for g in GEN:
    inp(f"ox_{g}", f"每 MW 年營運費用（不含折舊；含電費）IF_OpexGW｜{GNAME[g]}", "US$M／MW·年", None, round(tkv("IF_OpexGW", g), 4), None, "Derived", "同上 IF_OpexGW（電費、IT 與廠房維護、人員、稅與保險）", "本版新增：AI 營運成本由 Tokenomics 正向推導（v0.3.1 用 EBITDAR 率）")
inp("life_ai", "AI 設備折舊年限", "年", 5, 6, 6, "Derived", f"Tokenomics IF_DeprLifeIT｜GB300 基準 {TK['IF_DeprLifeIT']['values']['GB300 NVL72']['基準']:g}（高成本 {TK['IF_DeprLifeIT']['values']['GB300 NVL72']['高成本']:g}；{TKV}）。口徑：會計折舊年限，不等於 GPU 經濟競爭壽命；同一年限也驅動穩態汰換資本支出", "Oracle 伺服器與網通設備耐用年限 6 年（10-K，" + FACTS + " ppe.serverLife，會計估計）；Sens：5／7 年＋經濟汰換壓力 4 年（Assumed，待 Tokenomics 登錄，v0.4.7）")
inp("p_long", "對照：IREN–Microsoft GB300 五年約的每 MW 年收入（v0.7.0 起不進基準）", "US$M／MW·年", None, 9.7, None, "Analogy", "IREN 新聞稿 2025-11-03：$9.7bn ÷ 5 年 ÷ 200 MW（critical IT load；全套 GPU 雲端服務；含 20% 預付）", "別家公司的合約，只作對照；In 頁 p_src＝0 時重現 v0.6.2 的算法")
inp("p_spot", "現貨價格證據：H100 Silicon Data 指數", "US$／GPU-hr", None, 2.82, None, "Verified", "Silicon Data H100 Index（2026-10-06）", "沿用 v0.3.1")
inp("gh_h100", "每 GPU 小時持有成本 IF_GPUhrEcon｜Hopper H100", "US$／GPU-hr", None, round(TK["IF_GPUhrEcon"]["values"]["Hopper H100"]["基準"], 5), None, "Derived", f"Tokenomics {TKV} 快照", "—")
inp("od_share", "隨需（現貨）占計費產能比例（只套在新增產能）", "%", 0.0, 0.02, 0.05, "Derived", "Q2 FY27 公司簡報：98% 的 AI 產能已簽約（Interested-party）→ 餘 2%", "v0.7.0；v0.6.2 為 10%（Assumed），高估現貨高價的占比")
inp("k_long", "舊法：長約定價倍數（＝IREN 長約價 ÷ GB300 持有成本；只供 p_src＝0）", "x", None, "=p_long/he_gb300", None, "Derived", "v0.6.2 以前的基準", "只作對照")
inp("k_spot", "現貨定價倍數 k_現貨", "x", None, "=p_spot/gh_h100", None, "Derived", "H100 現貨指數 ÷ H100 每 GPU 小時持有成本", "—")
inp("k_mix", "舊法：定價倍數 k（隨需占比加權；只供 p_src＝0）", "x", None, "=od_share*k_spot+(1-od_share)*k_long", None, "Derived", "k＝隨需占比 × k_現貨 ＋（1 − 隨需占比）× k_長約", "每 MW 年收入＝在役世代加權 IF_HoldEcon × k；不以 Oracle 營收、RPO、指引反推")
inp("k_adj", "新增產能每 MW 年收入的調整係數（敏感度用；基準 1）", "x", 0.9, 1.0, 1.2, "Assumed", "敏感度 ×0.9／×1.2；只乘評價日之後的收入，不乘已實現的上半年", "—")
inp("lam", "成長型資本支出提前比例 λ（次期新增產能的設備在本期付款）", "%", 0.20, 0.35, 0.50, "Assumed", "沿用 v0.3.1 defaults.lambda；外部依據：未找到", "v0.7.1 起不影響 FY2028 自己的新增設備，只決定 FY2029 起的新增設備有多少提前一年付（含 FY2028 先付的 FY2029 設備）；Sens 20%／50%（v0.4.7）；可證偽指標：10-Q 在建工程（CIP）÷ 次年新增產能的資本支出")

sec("E. 命題：租賃（v0.6.2：Q2 10-Q 未起租 263B、FY27Q3 起租；Q2 已起租部分另列）")
inp("lease_unc", "未起租租賃承諾（未折現；FY27Q2 末）", "US$B", None, 263.0, None, "Interested-party", Q10B + " 附註 Leases（" + FACTS2 + " lease.uncommenced.fy27q2）", "FY27Q3 至 FY2029 起租、期限 15–19 年（Q1 10-Q 為 288、FY27Q2 起租）")
inp("lease_unc_q1", "未起租租賃承諾（未折現；FY27Q1 末，只供推算 Q2 已起租額）", "US$B", None, 288.0, None, "Interested-party", Q10 + " 附註 6（" + FACTS + " lease.uncommenced.fy27q1）", "v0.6.2 新增；v0.6.1 以前即 lease_unc")
inp("lease_c2", "Q2 FY27 已起租的原未起租租約（淨額推論）", "US$B", None, "=lease_unc_q1-lease_unc", None, "Derived", "未起租承諾 288 → 263 的淨減少（判斷題 L1）", "淨額：＝Q2 起租額 − Q2 新簽未起租額；公司未分開揭露，所以 25 是 Q2 起租額的下限估計。Q2 起計入 AI 機房租金（季初起租、lease_term 年直線），現值已含在 11-30 在帳租賃負債")
inp("lease_q", "未起租租約起租季數（FY27Q3 起平均）", "季", None, 10, None, "Interested-party", Q10B + " 附註 Leases：FY27 Q3 至 FY2029 起租", "FY27Q3–FY29Q4 共 10 季（v0.6.1 以前為 FY27Q2 起 11 季）")
inp("lease_qh1", "評價日（FY27Q2 末）已起租季數（排程內）", "季", None, 0, None, "Derived", "v0.6.2：排程起點移到 FY27Q3，H1 內 0 季（v0.6.1 以前為 1：Q2）", "Q2 已起租部分由 lease_c2 另列，避免重複")
inp("lease_q0", "FY2027 年底已起租季數（FY27Q3 起每季一批）", "季", None, 2, None, "Derived", "FY27Q3、Q4 兩季", "之後每年＋4 季，至 lease_q 為止")
inp("lease_term", "未起租租約期限（直線付租）", "年", 15, 17, 19, "Assumed", "沿用 v0.3.1：區間中點 17 年", "10 季平均起租（FY27Q3–FY29Q4）；三情境相同（合約性，不隨 MW 縮放）")
inp("oplease_q1", "營業租賃負債（FY27Q2 末；鍵名沿用）", "US$B", None, 42.488, None, "Interested-party", Q10B + "（" + FACTS2 + " bs.opLease.fy27q2）", "流動 4.693＋非流動 37.795；Q1 末 34.621")
inp("finlease_q1", "融資租賃負債（FY27Q2 末；列入淨負債與 WACC 的負債；鍵名沿用）", "US$B", None, 10.515, None, "Interested-party", Q10B + "（" + FACTS2 + " bs.finLease.fy27q2）", "修正一：列入淨負債（F6）；流動 0.826＋非流動 9.689；Q1 末 9.185")
inp("lease_on", "在帳租賃負債（營業＋融資，FY27Q2 末）", "US$B", None, "=oplease_q1+finlease_q1", None, "Interested-party", Q10B + "（" + FACTS2 + " bs.opLease／bs.finLease.fy27q2）", "不含未起租；已含 Q2 起租部分的現值")
inp("lease_r", "租賃折現率", "%", None, 0.057, None, "Verified", K10 + " 營業／融資租賃加權平均折現率 5.7%", "沿用 v0.3.1")
inp("oplcost_q1", "營業租賃費用（Q2 FY27；鍵名沿用）", "US$B", None, 1.318, None, "Interested-party", Q10B + "（" + FACTS2 + " lease.opCost.fy27q2）", "H1 2.419；Q1 1.101")
inp("rent_on", "在帳租約年租金（營業租賃費用年化；算槓桿用）", "US$B", None, "=oplcost_q1*4", None, "Derived", Q10B + " 營業租賃費用 1.318 × 4", "已含在各分部成本內，只用於調整後槓桿")

sec("F. 命題：OCI 其他（非 AI）營收路徑")
inp("gna0", "OCI 其他（非 AI）年增：FY2027", "%", 0.20, "=(rev_cg_q1*(1-ai_shr)*g_core+(q1_oci-rev_cg_q1)*0.2)/(q1_oci-rev_cg_q1*ai_shr)", 0.63, "Derived", "加權：公司說「不含 GPU 的核心運算與儲存」年增 63%（Q2 FY27 法說，Interested-party），只套在 CPU 那一塊；其餘非 AI 雲端維持 20%（Assumed）。低＝全部 20%；高＝全部 63%", "v0.7.0；v0.6.2 為 20%（10–30%）。檢查建議整塊用 63%，但那句話只講核心運算與儲存，不含資料庫等")
inp("gnaLT", "OCI 其他（非 AI）年增：FY2032（線性收斂）", "%", 0.05, 0.08, 0.12, "Assumed", "一般 IaaS 長期成長", "—")

sec("G. 其他營收線：長期年增（FY2032；FY2027 起點＝近四季年增率，Q 頁 Derived，線性收斂）")
for k, nm, v, lo, hi, note in (("saas", "Cloud Applications（SaaS）", 0.08, 0.05, 0.10, "沿用 v0.3.1 legacyBiz SaaS gLT 8%"),
                                ("lic", "Software license", -0.02, -0.05, 0.0, "v0.3.1 為授權＋支援合併 −1%；本版拆開，授權 −2%（判斷）"),
                                ("sup", "Software support", -0.01, -0.03, 0.01, "v0.3.1 為授權＋支援合併 −1%"),
                                ("hw", "Hardware", 0.0, -0.03, 0.03, "沿用 v0.3.1 legacyBiz 硬體 0%"),
                                ("svc", "Services", 0.03, 0.0, 0.05, "沿用 v0.3.1 legacyBiz 服務 3%")):
    inp(f"gLT_{k}", f"{nm} 長期年增（FY2032）", "%", lo, v, hi, "Assumed", note, "FY2028–FY2031 由近四季年增率線性收斂")

sec("H. 分部利潤率、未分攤費用（Q 頁實績推得）")
inp("m_hw", "Hardware 分部利潤率", "%", None, "=Q!L17/Q!L8", None, "Derived", K10 + "：FY2026 硬體分部利潤 2,017 ÷ 營收 3,084", "Q1 FY27 為 58.4%")
inp("m_svc", "Services 分部利潤率", "%", None, "=Q!L18/Q!L9", None, "Derived", K10 + "：FY2026 服務分部利潤 1,533 ÷ 營收 5,743", "Q1 FY27 為 31.5%")
inp("m_sw", "Cloud and software 分部中「OCI AI 以外」的利潤率（以 Q1 FY27 校準）", "%", None, "=Thesis!C47", None, "Derived", "（Q1 FY27 分部利潤 9.358 − 命題估計的 Q1 OCI AI 貢獻）÷（Q1 分部營收 17.157 − 命題估計的 Q1 OCI AI 營收）；見 Thesis 頁 C 欄", "對照：FY2024（AI 規模化前）雲端與軟體分部利潤率 64.1%（Q 頁）")
inp("m_adj", "「OCI AI 以外」利潤率調整（敏感度用；基準 0）", "pt", -0.03, 0.0, 0.03, "Assumed", "SaaS 占比上升、授權與支援下滑的組合效果未分開建模", "—")
inp("un_rr", "未分攤費用 FY27 Q3–Q4 每季 ÷ Q1 實績", "x", 1.0, "=Q!L20/4/Q!I20", 1.35, "Assumed", "修正一預設：回到 FY2026 季均 4.353（Q1 FY27 3.527 偏低，可能含一次性因素）", "低＝Q1 實績水準（v0.4 原預設）；Sens 頁列示")
inp("un_g", "未分攤費用（研發、管理、攤銷、SBC 等）年增（FY2028 起）", "%", 0.02, 0.04, 0.06, "Assumed", "無：公司不揭露未分攤費用預算", "SBC 同比例")
inp("sbc_q1", "股份基礎給付 SBC（Q1 FY27）", "US$B", None, 1.127, None, "Interested-party", Q10 + "（" + FACTS + " is.sbc.fy27q1）", "FY2026 4.811")
inp("sbc_q2", "股份基礎給付 SBC（Q2 FY27）", "US$B", None, 1.14, None, "Interested-party", PR_Q2 + " 非 GAAP 調節表（is.sbc.fy27q2）；六個月 2.267", "—")
inp("da_q1", "折舊與攤銷（Q1 FY27）", "US$B", None, "=Q!I24", None, "Interested-party", "Q 頁", "—")
inp("amort", "無形資產攤銷（年）", "US$B", None, "=(da_q1-dep_q1)*4", None, "Derived", "Q1 FY27 D&A 3.358 − 折舊 3.200（" + FACTS + " is.da／dep.fy27q1）× 4", "FY2026 1.671，逐年下降；各年沿用 Q1 年化（偏高）")
inp("dep_q1", "PP&E 折舊（Q1 FY27）", "US$B", None, 3.2, None, "Interested-party", Q10 + "（" + FACTS + " dep.fy27q1）", "—")
inp("dep_q2", "PP&E 折舊（Q2 FY27；v0.6.0 起 AI 在役折舊基數）", "US$B", None, 4.169, None, "Derived", PR_Q2 + "：Q2 D&A 4.348（六個月 7.325＋0.381 − Q1 10-Q 3.358）− Q2 攤銷 0.179（調節表）（is.dep.fy27q2）", "以六個月折舊 7.325 − Q1 10-Q 3.200 計為 4.125（Q1 值為約數，差 0.044）；10-Q 原值待 v0.6.1")
inp("dep_fy24", "PP&E 折舊（FY2024，AI 規模化前）", "US$B", None, 3.129, None, "Verified", K10 + "（" + FACTS + " is.dep.fy2024）", "—")
inp("nonai_dep_q", "非 AI 折舊（每季）", "US$B", None, "=dep_fy24/4", None, "Derived", K10 + "：FY2024（AI 規模化前）折舊 3.129 ÷ 4", "Q1 其餘折舊視為 AI 在役設備；FY2028 起隨非 AI 營收等比例")
inp("cip_q1", "在建工程（FY27Q1 末；只供 cip_q2 推估）", "US$B", None, 48.546, None, "Interested-party", Q10 + "（" + FACTS + " bs.cip.fy27q1）", "判斷：Q1 末之前的支出不是已在 Q1 折舊內，就是在建工程")
inp("capex_h1", "資本支出（FY27 上半年 H1）", "US$B", None, 59.324, None, "Interested-party", PR_Q2 + " 現金流量表六個月（cf.capex.h1fy27）；Q2 30.825", "FY27 全年＝H1 實績＋H2 模型（指引 90–95 不變，下半年隱含 30.7–35.7）")
inp("cip_q2", "在建工程（FY27Q2 末；推估，視為 AI 設備，FY27 H2 起投入使用）", "US$B", None, 54.9, None, "Derived", "將就：缺 Q2 在建工程（10-Q）。投入資本守恆推估：cip_q1 ＋ Q2 AI 資本支出 −（dep_q2 − dep_q1）× 4 × life_ai（Thesis 頁 Q1 校準節）", "判斷題 J8：直接沿用 Q1 值 48.546 會把 Q2 約 30 的 AI 資本支出中尚未轉入在役的部分從折舊基礎漏掉（折舊偏低、EPS 偏高）；守恆推估使投入資本與 v0.5.6 口徑一致；改沿用 Q1 值時加權目標價 −0.26（折舊稅盾變小；scripts/decomp_v060.py 備忘 b）")
inp("nonai_cx", "非 AI 資本支出 ÷ 非 AI 營收", "%", 0.08, 0.13, 0.15, "Verified", "FY2024（AI 規模化前）實績：資本支出 6.866 ÷ 營收 52.961＝13.0%（10-K）", "v0.7.0；v0.6.2 為 8%（Assumed，比自己的實績低）。實績含早期雲端擴建，所以低值仍留 8%；非 AI 折舊另以 FY2024 水準隨非 AI 營收等比例")

sec("I. 現金流、融資（沿用 v0.3.1 defaults；FY27 以 Q1 實績＋指引為錨）")
inp("capex_g27", "FY2027 資本支出（公司指引中點）", "US$B", 90, 92.5, 95, "Interested-party", "Q1 FY27 法說：FY27 資本支出 90–95（二手逐字稿；" + FACTS + " guide.fy27.capex）", "C10：近期以實績＋公司指引為錨；FY2028 起由命題推導")
inp("prepay_cov", "客戶出資覆蓋比（預付 ÷ AI 資本支出）", "%", 0.222, 0.243, 0.37, "Derived", "FY27 指引：資本支出 90–95、淨現金資本支出 ≤70 → 22.2–26.3% 中點（沿用 v0.3.1 defaults.prepay.capexCover）", "高＝Q1 實際 37.0%")
inp("prepay_open", "客戶預付（重大財務組成）累計現金（FY27Q2 末）", "US$B", None, 15.955, None, "Derived", "FY26 4.592 ＋ Q1 FY27 11.363（" + FACTS + " prepay.cash.cum）", "5 年認列為非現金營收（自營運現金扣除）")
inp("prepay_yrs", "預付認列年數", "年", 3, 5, 5, "Assumed", "沿用 v0.3.1：OpenAI 合約 2027 起 5 年", "—")
inp("etr", "有效稅率", "%", 0.126, 0.151, 0.17, "Interested-party", PR_Q1 + "：Q1 FY27 GAAP 有效稅率 15.1%", "FY2026 12.62%（10-K）")
inp("debt_q2", "借款（FY27Q2 末帳面：應付票據流動＋非流動；含 2026-11-04 新票據 10.0）", "US$B", None, 134.851, None, "Interested-party", PR_Q2 + " 資產負債表：Notes payable and other borrowings 流動 9.924＋非流動 124.927（bs.npCur／npNonCur.fy27q2）", "帳面值（Q1 為面額 125.0、帳面 125.337）；Q2 10-Q 面額合計 134.9（事實總帳 debt.face.fy27q2）；逐檔明細與到期表仍為 Q1 口徑，待下版；到期再融資假設以相同利率展延")
inp("int_q2", "利息費用（Q2 FY27）", "US$B", None, "=Q!I26", None, "Interested-party", "Q 頁（" + PR_Q2 + "）", "含 11-04 新票據 26 天")
inp("ii_q1", "利息收入（Q1 FY27）", "US$B", None, 0.306, None, "Interested-party", PR_Q1 + "（" + FACTS + " is.interestIncome.fy27q1）", "Q 頁未列（新聞稿只有 Q1）")
inp("ii_q2", "利息收入（Q2 FY27）", "US$B", None, 0.288, None, "Interested-party", Q10B + " 附註 Non-Operating Income（" + FACTS2 + " is.interestIncome.fy27q2）", "H1 0.594；v0.6.2 新增（v0.6.1 以前 FY27 H1 以 Q1 × 2 計）")
inp("r_old", "既有借款平均利率（Q2 利息費用扣新票據 26 天後年化 ÷ 既有借款）", "%", None, "=(int_q2-ex_nt_r*ex_nt_par*(DATE(2026,11,30)-ex_date)/365)*4/(debt_q2-ex_nt_par)", None, "Derived", PR_Q1 + "：Q1 利息費用 1.428", "—")
inp("r_new", "新增投資級債利率（瀑布補缺口的新債）", "%", 0.07, "=ex_nt_r", 0.0865, "Derived", "v0.4.7（J1）：2026-11-02 五檔新債面額加權票息（發行即市場價；In 頁 ex_nt_r）", "舊值 5.8%（v0.3.1 新債票面）只作歷史對照；Sens 低／高＝本批最短 2029 年 7.00%／最長 2046 年 8.65%")
inp("r_junk", "高息債利率", "%", None, 0.12, None, "Assumed", "沿用 v0.3.1 defaults.junkRate", "—")
inp("r_cash", "現金利息收益率", "%", None, "=ii_q2*4/cashonly_q2", None, "Derived", Q10B + "：Q2 利息收入 0.288 ÷ 期末現金 33.884 × 4（v0.6.1 以前用 Q1：0.306 ÷ 36.369 × 4）", "期末現金含 11-04 增資（只在帳上 26 天），收益率略偏低；改用 Q1、Q2 末平均現金時為 3.28%")
inp("cashonly_q1", "現金與約當現金（FY27Q1 末；v0.6.2 起只作對照）", "US$B", None, 36.369, None, "Interested-party", Q10 + "（" + FACTS + " bs.cash.fy27q1）", "—")
inp("cashonly_q2", "現金與約當現金（FY27Q2 末）", "US$B", None, 33.884, None, "Interested-party", PR_Q2 + " 資產負債表（bs.cash.fy27q2）", "已含 2026-11-04 交割的股債增資")
inp("mktsec_q2", "有價證券（FY27Q2 末）", "US$B", None, 0.854, None, "Interested-party", PR_Q2 + " 資產負債表（bs.mktSec.fy27q2）", "—")
inp("cash_q2", "現金與有價證券（FY27Q2 末）", "US$B", None, "=cashonly_q2+mktsec_q2", None, "Interested-party", PR_Q2 + " 資產負債表", "—")
inp("inv_nm", "非上市投資（股權與債權；FY27Q1 末）", "US$B", None, 2.4, None, "Verified", Q10 + " 附註 1 Non-Marketable Investments：non-marketable equity securities and debt investments totaled $2.4 billion（2026-08-31；2026-05-31 為 2.3）；主要為 TikTok USDS Joint Venture LLC（權益法，持股 15%）（Gemini G-A01 第 19 批 A01-orcl-01）", "DCF 標準規格第 3a 節：非營業權益投資以帳面計入；從評價日（Val 淨借款列）與 FY2028 年底淨借款扣除，FY2028 以帳面持平計；v0.5.6 新增")
inp("nci_q1", "非控制權益（FY27Q1 末）", "US$B", None, 0.424, None, "Verified", Q10 + " 資產負債表 Noncontrolling interests 424 百萬美元（2026-08-31；2026-05-31 為 548）（Gemini G-A01 第 19 批 A01-orcl-01）", "屬子公司少數股東（主要為 Oracle Financial Services Software、日本 Oracle），從股權價值扣除（加進淨借款）；FY2028 以帳面持平計；v0.5.6 新增")
inp("min_cash", "最低現金", "US$B", None, 10, None, "Assumed", "沿用 v0.3.1 defaults.minCash", "循環額度 10 不列入")
inp("lev_max", "投資級上限：（借款＋租賃負債）÷（EBITDA＋租金）", "x", 4.0, 4.5, 5.0, "Assumed", "沿用 v0.3.1 defaults.debtEbitdaMax（租賃調整後）", "只限制新增投資級債；超過走股權再走高息債")
inp("eq_cap", "每年新股上限（占市值）", "%", None, 0.05, None, "Assumed", "沿用 v0.3.1 defaults.eqCapPct", "Q1 FY27 已用 ATM 發行 19.9（不計入模型期）")
inp("eq_tol", "「需要新股或高息債」判定門檻（技術容忍值）", "US$B", None, 0.05, None, "Assumed", "低於此額視為不需要", "—")
inp("eq_disc", "新股發行折價", "%", None, 0.10, None, "Assumed", "沿用 v0.3.1 defaults.eqDisc", "—")
inp("dps_q", "普通股每季股利", "US$／股", None, 0.50, None, "Interested-party", PR_Q1 + "（Q1 FY27 宣告）", "不回購（沿用 v0.3.1；授權餘額 6.3）")
inp("pref_h1", "特別股股利（FY27 上半年 H1）", "US$B", None, 0.163, None, "Interested-party", PR_Q2 + " 損益表六個月（Q1 0.081、Q2 0.081）", "—")
inp("shd_h1", "稀釋加權股數（FY27 上半年 H1）", "十億股", None, 3.046, None, "Interested-party", PR_Q2 + " 損益表六個月（sh.dilW.h1fy27）", "Q2 單季 3.092")
inp("pref27", "特別股股利：FY27 Q3–Q4", "US$B", None, 0.244, None, "Derived", "6.50% Series D $5B × 6.5% × 3 季（沿用 v0.3.1 defaults.dividend.preferred）", "FY28 0.325、FY29 0.244（2029-01-15 轉換）")
inp("pref28", "特別股股利：FY2028", "US$B", None, 0.325, None, "Derived", "同上", "—")
inp("pref29", "特別股股利：FY2029", "US$B", None, 0.244, None, "Derived", "同上", "—")
inp("cfo_h1", "營運現金流（FY27 上半年 H1）", "US$B", None, 29.51, None, "Interested-party", PR_Q2 + " 現金流量表六個月（含客戶預付 11.867；cf.cfo.h1fy27）", "FY27 全年＝H1 實績＋H2 模型；Q1 23.103、Q2 6.407")
inp("capex_q1", "資本支出（Q1 FY27）", "US$B", None, 28.499, None, "Interested-party", Q10, "—")
inp("div_h1", "股利支付（普通股＋特別股，FY27 上半年 H1）", "US$B", None, 3.171, None, "Interested-party", PR_Q2 + " 現金流量表六個月（cf.div.h1fy27）", "—")
K10CF = "Oracle FY2026 10-K 合併現金流量表（https://www.sec.gov/Archives/edgar/data/1341439/000119312526277521/R8.htm）"
for yy, v_, det in ((2024, -0.488, "應收 −0.965、預付及其他資產 ＋0.542、應付及其他負債 −0.594、應付所得稅 −0.127、其他遞延收入 ＋0.656"),
                    (2025, -1.500, "應收 −0.653、預付及其他資產 ＋0.266、應付及其他負債 −0.608、應付所得稅 −0.659、其他遞延收入 ＋0.154"),
                    (2026, -0.457, "應收 −2.190、預付及其他資產 ＋2.179、應付及其他負債 −0.240、應付所得稅 −0.256、其他遞延收入 ＋0.050")):
    inp(f"h_dnwc{yy % 100}", f"歷史：營運資產負債變動的現金效果 FY{yy}（不含有重大財務組成的客戶預付）", "US$B", None, v_, None, "Verified", K10CF + "：" + det, "負＝營運資金增加（耗用現金）；客戶預付 FY2026 ＋4.592 另列（prepay_*）")
for yy, v_, src_ in ((2023, 49.954, "Oracle FY2024 10-K 損益表"), (2024, 52.961, K10), (2025, 57.399, K10), (2026, 67.357, K10)):
    inp(f"h_rev{yy % 100}", f"歷史：合併營收 FY{yy}", "US$B", None, v_, None, "Verified", src_ + "（" + FACTS + " is.rev.total）" if yy > 2023 else src_, "—")
inp("nwc_r", "營運資金增加 ÷ 營收增量（預付除外；公司整體）", "%", "=MIN(-h_dnwc24/(h_rev24-h_rev23),-h_dnwc25/(h_rev25-h_rev24),-h_dnwc26/(h_rev26-h_rev25))", "=-(h_dnwc24+h_dnwc25+h_dnwc26)/(h_rev26-h_rev23)", "=MAX(-h_dnwc24/(h_rev24-h_rev23),-h_dnwc25/(h_rev25-h_rev24),-h_dnwc26/(h_rev26-h_rev25))", "Derived", "FY2024–FY2026 合計：營運資金增加 ÷ 營收增量（DCF 標準規格：FCFF 扣營運資金增加；v0.4.7 新增，驗收報告 M5）", "低／高＝三年各年比率的最小／最大；營收增量扣除預付認列（非現金營收）")

PR_EX = "Oracle 新聞稿 Oracle Announces Pricing of $20 Billion of Common Stock and Senior Notes（PRNewswire 2026-11-02，https://www.prnewswire.com/news-releases/oracle-announces-pricing-of-20-billion-of-common-stock-and-senior-notes-302927244.html）"
sec("I2. 2026-11-02 股債增資（2026-11-04 交割＝FY27Q2；v0.6.0 起已含在 2026-11-30 資產負債表，不再 pro forma 注入；本節保留為事實與 kd／r_new 的來源）")
inp("ex_sh", "新增普通股（2026-11-04 交割）", "十億股", None, 0.086206897, None, "Verified", PR_EX + "：86,206,897 股", "發行人原文；未提超額配售選擇權（不存在於新聞稿）")
inp("ex_px", "新股發行價", "US$", None, 116.0, None, "Verified", PR_EX + "：$116.00／股", "較 2026-10-30 收盤 130.67 折價 11.2%（二手報導）")
inp("ex_eq_gross", "新股發行總額（毛額）", "US$B", None, "=ex_sh*ex_px", None, "Derived", "86,206,897 × 116.00＝10.000", "—")
inp("ex_eq_net", "新股淨額（扣承銷折讓與費用）", "US$B", None, 9.9, None, "Verified", PR_EX + "：「approximately $9.9 billion」", "新聞稿為約數")
for yy, cp, par in ((2029, 0.07, 2.0), (2031, 0.0745, 1.75), (2033, 0.0785, 2.25), (2037, 0.08, 2.5), (2046, 0.0865, 1.5)):
    inp(f"ex_n{yy % 100:02d}", f"優先無擔保票據 {cp*100:.3f}% {yy} 年到期：面額", "US$B", None, par, None, "Verified", PR_EX, "到期日只揭露年份（月日：找不到，424B5 在本環境無法開啟）；到期以相同票息展延（同既有借款）")
    inp(f"ex_c{yy % 100:02d}", f"優先無擔保票據 {yy} 年到期：票息", "%", None, cp, None, "Verified", PR_EX, "—")
inp("ex_nt_par", "新票據面額合計", "US$B", None, "=ex_n29+ex_n31+ex_n33+ex_n37+ex_n46", None, "Derived", "五檔合計 10.00", "進借款本金、調整後槓桿、WACC 負債權重")
inp("ex_nt_r", "新票據加權平均票息", "%", None, "=IF(ex_n29+ex_n31+ex_n33+ex_n37+ex_n46=0,0,(ex_n29*ex_c29+ex_n31*ex_c31+ex_n33*ex_c33+ex_n37*ex_c37+ex_n46*ex_c46)/(ex_n29+ex_n31+ex_n33+ex_n37+ex_n46))", None, "Derived", "面額加權：7.000%～8.650% → 7.768%", "利息＝ex_nt_par × ex_nt_r（FY2027 按交割後天數）")
inp("ex_nt_net", "新票據淨額（扣承銷折讓與費用）", "US$B", None, 10.0, None, "Verified", PR_EX + "：「approximately $10.0 billion」", "新聞稿為約數（四捨五入到 0.1）")
inp("ex_date", "交割日", "日期", None, "=DATE(2026,11,4)", None, "Verified", PR_EX + "：expected to close on November 4, 2026", "FY27Q2（2026-09-01～11-30）")
inp("ex_pf", "增資 pro forma 注入開關（0＝不注入：11-30 資產負債表已含；1＝重複計入，只供拆解）", "—", None, 0, None, "Assumed", "工作單第 3 節第 2 點：增資不重複計（v0.4.4 起的 pro forma 注入改為 0，保留說明列）", "設 1 時 CF 頁 FY2027 加回已發生增資淨額、借款加新票據、股數加新股、Val 淨借款與股數同步：只用來量化「若重複計入」的錯誤幅度（報告拆解）")
inp("fin_cap", "公司上限：FY2027–FY2030 新增資本市場融資（不含既有債再融資）", "US$B", None, 20.0, None, "Interested-party", "Oracle 投資人日新聞稿 Oracle Investor Day 2026: Accelerating Value Creation（2026-10-28，https://investor.oracle.com/investor-news/news-details/2026/Oracle-Investor-Day-2026-Accelerating-Value-Creation/default.aspx）：「limiting additional capital raises through FY30 to $20 billion」，預計股 10、債（毛額）10；另計 Q1 FY27 已完成的 ATM 20", "只作檢查列（CF 頁），不設成瀑布硬限制（判斷題預設）；本次增資已一次用完")

sec("J. 評價（沿用 v0.3.1 CAPM 輸入；權重為判斷預設）")
inp("rf", "無風險利率（美國 10 年期公債，2026-10-26）", "%", None, 0.05, None, "Verified", "美國財政部 10 年期公債殖利率 2026-10-26：5.00%（與 Amazon v0.3 同一輸入，跨模型一致；修正一追加）", "v0.4 初版為 2026-10-20 的 5.12%（oracle/data/oracle_facts_20261022.json val.ust10.treasury.20261020）")
inp("beta_r1", "原始 Beta 來源 1（5 年；Seeking Alpha／Yahoo）", "x", None, 1.77, None, "Interested-party", FACTS + " val.beta.sa／val.beta.yahoo（2026-10-07）", "兩站同值，視為一個來源")
inp("beta_r2", "原始 Beta 來源 2（5 年月資料）", "x", None, 1.712, None, "Interested-party", "oracle/data/oracle_facts_20261022.json val.beta.cand1（2026-10 初）", "—")
inp("beta", "Beta（Blume 調整：0.67 × 原始＋0.33，兩來源中位數）", "x", 1.2, "=MEDIAN(0.67*beta_r1+0.33,0.67*beta_r2+0.33)", 2.0, "Derived", "修正一（F4）：v0.4 原為原始 1.77", "Sens：1.5／2.0")
inp("erp", "股權風險溢酬", "%", None, 0.05, None, "Assumed", "沿用 v0.3.1", "—")
inp("kd", "稅前債務成本（約 10 年期）", "%", 0.07, "=ex_c37", 0.0865, "Derived", "v0.4.7（J1）：2026-11-02 發行 8.000% 2037 年到期票據（最接近 10 年期；發行即市場價，In 頁 ex_c37）", "舊值 5.8%（2026-02 發行 5.70% 2036 票據票面）只作歷史對照；Sens 低／高＝本批 2029 年 7.00%／2046 年 8.65%")
inp("wacc_adj", "WACC 調整（敏感度用；基準 0）", "pt", -0.01, 0.0, 0.01, "Assumed", "Sens：±1 個百分點、WACC × g 格", "—")
inp("ronic_adj", "永續期新投資報酬率 RONIC − WACC（基準 0）", "pt", None, 0.0, 0.05, "Assumed", "修正一（F5）：RONIC＝WACC（永續成長不創造價值）", "Sens：WACC＋5pt")
inp("val_date", "評價日（FY27Q2 季末）", "日期", None, "=DATE(2026,8,31)", None, "Verified", "FY27Q1 10-Q 資產負債表日", "—")
inp("tp_date", "目標價時點（現價日＋12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "現價日＋12 個月（公式；原則第 10 節第 26 條，v0.4.7）", "評價日價值以 ke 推到本日、扣期間股利（不需驗收清單 X20）")
inp("fy28_end", "FY2028 年底（分部加總錨定日）", "日期", None, "=DATE(2028,5,31)", None, "Verified", "會計年度 5 月底", "—")
inp("tp_g", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "沿用 v0.3.1 valuation.g", "—")
inp("w_dcf", "目標價中 DCF 的權重（其餘為分部加總）", "%", 0.3, 0.5, 0.7, "Assumed", "工作單預設 50%（與 AI半導體 v2「DCF＋Comparable 各半」一致；Comparable 在分部層做）", "Andy 可改")
for s, w in (("A", 0.25), ("B", 0.5), ("C", 0.25)):
    inp(f"w{s}", f"目標價情境權重 {s}", "%", None, w, None, "Assumed", "工作單預設 A 25%／B 50%／C 25%", "Andy 可改")
PXS = json.load(open(os.path.join(HERE, "data", "peers_sw_latest.json"), encoding="utf-8"))   # 固定檔名（oracle/px_peers.py 產生；asOf 必須等於現價日，見下方檢查；v0.6.1 起同業收盤 2026-12-18（closes_latest.csv）；v0.6.0 為 12-11，判斷題 J6）；v0.5.4–v0.5.6 為 peers_sw_20261120.json
PXD = PXS["asOf"]
inp("ev_crwv", f"CoreWeave 企業價值（{PXD} 近似）", "US$B", None, PXS["neocloud"]["CRWV"]["evNew"], None, "Derived", f"px_peers.py：EV 新＝EV 現行 {PXS['neocloud']['CRWV']['evOld']}（2026-11-20）＋市值（11-20）{PXS['neocloud']['CRWV']['mcOld']} ×（{PXD} 收盤 {PXS['neocloud']['CRWV']['closeNew']} ÷ 11-20 收盤 {PXS['neocloud']['CRWV']['closeOld']} − 1）；收盤取自 markets/prices/closes_latest.csv；淨負債不變（近似）", "v0.5.4–v0.5.6 為 67.82（2026-11-20）；v0.5.3 為 75.33（2026-11-13）")
inp("eb_crwv", "CoreWeave 2027 年共識 EBITDA", "US$B", None, 16.656, None, "Interested-party", "coreweave/data/consensus_crwv_20260925.json FY27（MarketScreener）", "—")
inp("ev_nbis", f"Nebius 企業價值（{PXD} 近似）", "US$B", None, PXS["neocloud"]["NBIS"]["evNew"], None, "Derived", f"px_peers.py：EV 新＝EV 現行 {PXS['neocloud']['NBIS']['evOld']}（2026-11-20）＋市值（11-20）{PXS['neocloud']['NBIS']['mcOld']} ×（{PXD} 收盤 {PXS['neocloud']['NBIS']['closeNew']} ÷ 11-20 收盤 {PXS['neocloud']['NBIS']['closeOld']} − 1）；收盤取自 markets/prices/closes_latest.csv；淨負債不變（近似）", "v0.5.4–v0.5.6 為 24.25（2026-11-20）；v0.5.3 為 33.65（2026-11-13）")
inp("eb_nbis", "Nebius 2027 年共識 EBITDA", "US$B", None, 6.194, None, "Interested-party", "nebius/data/consensus_nbis_20261007.json FY27（MarketScreener）", "—")
inp("mult_oci", "OCI AI 前瞻 EV/EBITDA（neocloud 同業中位數；修正一起只作對照列）", "x", 4.81, "=MEDIAN(Val!D61:D62)", 7.88, "Derived", "CoreWeave、Nebius：EV（收盤日見 Val 頁同業表）÷ 2027 年共識 EBITDA", "第三家同業（IREN、WhiteFiber）EBITDA 共識：未找到；v0.3.1 為 6x [Assumed]")
def _sw(t, nm, key):
    v = PXS["peers"][t]
    inp(key, f"{nm} NTM EV/EBITDA", "x", None, v["new"], None, "Derived", FACTS + f" val.peer.{t.lower()}（2026-10-07 {v['old1007']}；px1113、px1120 換價至 2026-11-20 {v['old']}；px_peers.py 換價至 {PXD}：{v['method']}；收盤 {v['closeOld']} → {v['closeNew']}；原式（倍數 × 收盤比）對照 {v['newScaled']}）", f"{PXD} 換價（{v['tag']}；外部稽核優化 W3-7：{'已分離淨負債' if v['separated'] else '仍為整體縮放（近似）'}）；v0.5.4–v0.5.6 為 2026-11-20 值 {v['old']}；2026-10-07 原值 {v['old1007']}；同業用 {PXD} 收盤（判斷題 J6）")
_sw("MSFT", "Microsoft", "pm_msft")
_sw("SAP", "SAP", "pm_sap")
_sw("CRM", "Salesforce", "pm_crm")
_sw("ADBE", "Adobe", "pm_adbe")
_sw("NOW", "ServiceNow", "pm_now")
inp("mult_sw", "其餘業務（軟體、硬體、服務）前瞻 EV/EBITDA（軟體同業中位數）", "x", PXS["lo"], "=MEDIAN(pm_msft,pm_sap,pm_crm,pm_adbe,pm_now)", PXS["hi"], "Derived", "Microsoft、SAP、Salesforce、Adobe、ServiceNow NTM EV/EBITDA（股價與未來 12 個月權重都以 " + PXD + " 為準；共識擷取 2026-10-07；Val 頁同業表；Sens 低／高＝Salesforce／Microsoft；外部稽核優化 W3-7（2026-11-23）：MSFT、CRM 換價已分離淨負債，SAP、ADBE、NOW 仍為整體縮放（近似，repo 內無市值）；全部用原式時中位數 " + f"{PXS['medianScaled']}、低值 {PXS['loScaled']}" + "）", "硬體與服務以軟體倍數計（偏高，影響小，見報告第 5 節）")
inp("mult_leg", "傳統業務（授權、支援、硬體、服務）前瞻 EV/EBITDA", "x", 7.5, "=MEDIAN(pm_crm,pm_adbe)", 10.5, "Derived", "軟體同業中成熟、低成長的兩家（Salesforce、Adobe；" + PXD + " 換價後 " + f"{PXS['peers']['CRM']['new']}、{PXS['peers']['ADBE']['new']}" + "；CRM 已分離淨負債、ADBE 仍為整體縮放〔近似〕，兩家都用原式時為 " + f"{PXS['legacyMedianScaled']}" + "）中位數；修正一（F2／核對意見 3）", "高成長的 SaaS 與 OCI 非 AI 仍用軟體中位數")
inp("split_mode", "其餘業務 EBITDA 拆分法（0＝成長型與傳統同利潤率 m_sw；1＝授權＋支援 m_ls、成長型以 Q1 推得）", "—", None, 0, None, "Assumed", "第二次核對意見 5：替代拆法列 Sens", "—")
inp("m_ls", "授權＋支援利潤率（split_mode＝1 時）", "%", None, 0.85, None, "Assumed", "第二次核對意見 5（支援為高利潤率維護合約）", "—")
inp("ai_floor", "OCI AI 企業價值取下限 0（1＝是；敏感度用）", "—", None, 0, None, "Assumed", "第二次核對意見 5：情境 C 的負值 AI 腿是否截為 0", "預設 0（保留價值毀損）")
inp("mult_adj", "分部倍數調整係數（敏感度用；基準 1）", "x", 0.8, 1.0, 1.2, "Assumed", "敏感度 ±20%", "—")

sec("K. 共識與公司指引（只作 Recon 對帳，不作校準）")
inp("cons_tp", "市場共識目標價（S&P，43 家平均；Q2 財報後）", "US$", None, 204.36, None, "Interested-party", "S&P Global Market Intelligence 經 StockAnalysis（43 家平均 204.36，2026-12-17；Blockchain.News 2026-12-17 轉引 https://blockchain.news/news/20261217-price-prediction-orcl-earnings-beat-lifts-orcl-toward-resistance ；StockAnalysis 本環境無法直連）", "MarketBeat 222.36（45 家，2026-12-18，https://www.marketbeat.com/stocks/NYSE/ORCL/forecast/）；TipRanks 205.47（34 家，同上 Blockchain.News 轉引）；v0.6.1 以前為 2026-10-20 的 237.36（MarketBeat 249.52）")
for y, r, e, eps in ((2027, 90.423, 51.942, 6.643), (2028, 131.711, 74.642, 9.144), (2029, 183.655, 107.543, 13.43)):
    inp(f"cr{y}", f"共識營收 FY{y}", "US$B", None, r, None, "Interested-party", "MarketScreener（S&P Capital IQ 系，2026-10-22；consensus_orcl_20261022.json）", "LSEG FY27 90.42、FY28 131.77" if y < 2029 else "第二來源：未找到")
    inp(f"ce{y}", f"共識 EBITDA FY{y}（非 GAAP 營業利益＋折舊）", "US$B", None, e, None, "Interested-party", "同上", "口徑：不含 SBC 費用")
    inp(f"cp{y}", f"共識 GAAP EPS FY{y}", "US$", None, eps, None, "Interested-party", "MarketScreener（2026-10-07 值沿用）", "調整後 EPS：FY27 8.14、FY28 11.00（LSEG）" if y < 2029 else "FY29 第二來源：未找到")
for y, cx, fc in ((2027, 93.961, -37.32), (2028, 100.962, -32.56), (2029, 84.848, 6.154)):
    inp(f"cx{y}", f"共識資本支出 FY{y}", "US$B", None, cx, None, "Interested-party", "MarketScreener（2026-10-07 值沿用；consensus_orcl_20261022.json）", "第二來源：未找到")
    inp(f"cf{y}", f"共識自由現金流 FY{y}", "US$B", None, fc, None, "Interested-party", "同上", "第二來源：未找到")
for y, v in ((2027, 32), (2028, 73), (2029, 114), (2030, 144)):
    inp(f"go{y}", f"公司 OCI 營收路徑 FY{y}", "US$B", None, v, None, "Interested-party", "Oracle Q4 FY26 新聞稿（2026-06-10；" + FACTS + " guide.ociPath.fy26pr）", "2025-10 分析師日：FY30 OCI 166、總營收 225" if y == 2030 else "—")
inp("g_rev27", "公司 FY2027 營收指引（下限）", "US$B", None, 90, None, "Interested-party", PR_Q1, "—")
inp("rpo_1336", "RPO 中 13–36 個月認列的比例", "%", None, 0.37, None, "Interested-party", Q10 + "（" + FACTS + " rpo.split.fy27q1）", "12 個月內 13%、37–60 個月 34%、其後 16%")
inp("rpo", "剩餘履約義務 RPO（FY27Q2 末）", "US$B", None, 638, None, "Interested-party", PR_Q2 + "：RPO 638（年增 115）；Reuters 2026-12-14：約 15% 於 12 個月內、39% 於 13–36 個月認列", "OpenAI 約占一半（二手，Moody's 判斷）；本季因 2026-11 商務部新規移除部分合約，金額未揭露 → 不加回（判斷題 J2）")
inp("rpo_q1", "RPO（FY27Q1 末，對照）", "US$B", None, 664, None, "Interested-party", Q10 + "：12 個月內 13%、13–36 個月 37%、37–60 個月 34%、其後 16%", "只供 Recon RPO 橋")
inp("rpo_new", "本季新簽 AI 雲端基礎設施合約（Q2 FY27）", "US$B", None, 42, None, "Interested-party", "Reuters 2026-12-14（AOL 轉載）；" + PR_Q2, "Google、Meta 等；只供 Recon RPO 橋")
inp("fd_pp", "公司預計遞延的前期現金支出：客戶預付", "US$B", None, 40, None, "Interested-party", PR_Q2 + "（fund.deferred）", "合計約 110＝客戶預付 40＋客戶自備硬體 45＋供應商融資 25；只作 Recon 驗證列（判斷題 J4），不改基準瀑布")
inp("fd_hw", "公司預計遞延的前期現金支出：客戶自備硬體", "US$B", None, 45, None, "Interested-party", PR_Q2 + "（fund.deferred）", "客戶自備硬體＝Oracle 不必出資的設備；v0.7.1 起依 byo_r 從 FY27 下半年與 FY2028 新增產能的設備支出扣除")
inp("fd_vf", "公司預計遞延的前期現金支出：供應商融資", "US$B", None, 25, None, "Interested-party", PR_Q2 + "（fund.deferred）", "類負債：只列 Debt 頁備忘，不進淨借款與瀑布")
inp("oai_annual", "Oracle–OpenAI 合約年額（約 $300bn ÷ 5 年）", "US$B／年", None, 60, None, "Interested-party", "WSJ 轉述（The Register 2025-09-11），未經當事方證實", "只作對照")
IDAY = "Oracle 投資人日新聞稿（2026-10-28，investor.oracle.com；二手轉載 StockTitan 同文）"
inp("gi_fcf29", "投資人日：FY2029 自由現金流目標（下限）", "US$B", None, 30.0, None, "Interested-party", IDAY + "：「free cash flow target of $30 billion+ for FY29」", "另稱 FY2028 下半年自由現金流轉正、FY2029 起成長自籌（模型只有年度，見 Recon）")
inp("gi_nd29", "投資人日：FY2029 淨負債 ÷ 調整後 EBITDA 目標（上限）", "x", None, 3.5, None, "Interested-party", IDAY + "：net debt to adjusted EBITDA below 3.5x in FY29", "—")
inp("gi_rev30", "投資人日：FY2030 總營收目標（下限）", "US$B", None, 225.0, None, "Interested-party", IDAY + "：$225B+ in FY30（FY26–FY30 年複合成長 35% 以上；與 2025-10 分析師日相同）", "另：FY30 非 GAAP 營業利益率 ≥40%、非 GAAP EPS ≥21；FY27 營收 ≥90、非 GAAP EPS 8.10 重申；資本支出 FY27–FY28 見頂、FY29 下降（無金額）")
inp("tp_v031", "v0.3.1 基準目標價（加權）", "US$", 77.4, 84.2, 91.9, "Derived", "oracle/legacy_v0.3 交接檔 v0.3.1：保守 77.4／基準 84.2／積極 91.9（賣出）", "只作對照，不進模型（只被 Recon 引用）；Recon v0.4 vs v0.3.1")
sec("K2. 每 MW 年收入：Oracle 自己的數據（v0.7.0；放在最後一節，既有列號不動）")
inp("p_src", "每 MW 年收入來源（1＝Oracle 自己的營收與 RPO；0＝v0.6.2 舊法：借 IREN–Microsoft 合約）", "—", 0, 1, None, "Assumed", "判斷：公司自己的合約優先於別家合約", "舊法結果見 Sens 頁")
inp("rev_cg_q1", "公司揭露：CPU 與 GPU 營收（Q1 FY27，單季）", "US$B", None, 6.5, None, "Interested-party", "Q1 FY27 財報簡報（oracle/data/oracle_facts_20261007.json rev.cpuGpu.fy27q1）：$6.5 billion，年增 151%", "占 OCI 7.388 的 88%；公司沒有定義，也沒有再拆 GPU")
inp("ai_shr", "CPU 與 GPU 營收中 AI 算力的占比", "%", 0.78, 0.87, 0.95, "Assumed", "公司未拆分（找不到）。基準讓 Q1 非 AI 雲端占 OCI 約 23%，落在原模型 12–30% 區間中段", "低高值對應非 AI 占比約 31%／16%")
inp("p_old", "既有機隊每計費 MW 年收入（Q1 FY27 實績換算）", "US$M／MW·年", None, "=rev_cg_q1*4*ai_shr/((mw_fy26+mw_q1)/2*u_bill)*1000", None, "Derived", "CPU 與 GPU 營收年化 × AI 占比 ÷（平均在役 × 計費比例）", "用在 FY27 Q1 末以前已連網的 MW。巧合地接近 IREN 的 9.70，但這是 Oracle 自己的營收")
inp("g_core", "公司揭露：不含 GPU 的核心運算與儲存年增", "%", None, 0.63, None, "Interested-party", "Q2 FY27 法說逐字稿（公司）：core compute and storage business, excluding GPU workloads, grew 63%", "只用於 gna0 的加權")
inp("rpo_3760", "RPO 中 37–60 個月認列的比例", "%", None, 0.33, None, "Interested-party", "Oracle FY27 Q2 10-Q 附註 Revenue Recognition：≤12 個月 15%、13–36 個月 39%、37–60 個月 33%、其後 13%", "這一段（2029-12～2031-11）是已簽站點全部上線之後，最能反映滿載時的合約年額")
inp("rpo_na", "RPO 37–60 個月桶中非 AI 雲端合約的金額（兩年合計）", "US$B", None, "=67.9*0.1", None, "Assumed", "AI 大約之前的 RPO 為 67.9（2023-05-31 10-K，SEC XBRL），假設一成落在 37–60 個月", "沒有揭露；兩桶都加倍時的目標價見 Sens 頁")
inp("p_rpo", "來源一（只看 37–60 個月，對照）：公司 RPO 推得的新增產能每計費 MW 年收入", "US$M／MW·年", None, "=((rpo*rpo_3760-rpo_na)/2-mw_q1*u_bill*p_old/1000)/((cap_B-mw_q1)*u_bill)*1000", None, "Derived", "（37–60 個月 RPO 年額 − 非 AI − 既有機隊）÷（已簽上限 − 既有）計費 MW；RPO 638、33% 出自 10-Q", "MW 端是推估，不是公司揭露；假設既有機隊到時按原價續約（公司稱續約溢價 20%，未採用）")
inp("p_rpo_lo", "來源一的保守讀法：新舊產能同一價格", "US$M／MW·年", None, "=(rpo*rpo_3760-rpo_na)/2/(cap_B*u_bill)*1000", None, "Derived", "同上，不扣既有機隊、除以全部計費 MW", "當作低值")
inp("p_oai", "來源二：媒體報導的 OpenAI 合約每 MW 年收入", "US$M／MW·年", None, "=oai_annual/4.5", None, "Interested-party", "WSJ 轉述（The Register 2025-09-11）：約 3,000 億美元、5 年、4.5 GW；兩家公司都沒有證實", "與來源一並列，不進基準。電力口徑未明：若 4.5 GW 是設施口徑，換成 IT 為下一列")
inp("p_oai_hi", "來源二若 4.5 GW 為設施口徑（÷ PUE 1.2）", "US$M／MW·年", None, "=p_oai*1.2", None, "Derived", "同上 × 1.2", "當作高值")
inp("rpo_na2", "RPO 13–36 個月桶中非 AI 雲端合約的金額（兩年合計）", "US$B", "=67.9*0.4", "=67.9*0.4*1.25", "=67.9*0.4*1.5", "Assumed", "AI 大約之前的 RPO 為 67.9（2023-05-31 10-K，SEC XBRL），假設四成落在 13–36 個月，再加計三年來的成長（低 1.0 倍、基準 1.25 倍、高 1.5 倍）", "公司沒有揭露 RPO 的 AI 占比；扣得越多，新增產能價越低")
inp("p_rpo2", "來源一（兩桶合看，採用）：公司 RPO 第 13–60 個月推得的新增產能每計費 MW 年收入", "US$M／MW·年", None, "=(rpo*(rpo_1336+rpo_3760)-rpo_na2-rpo_na-my_old*u_bill*p_old/1000)/(my_new*u_bill)*1000", None, "Derived", "（四年 RPO − 非 AI − 既有機隊營收）÷ 同四年（2027-12～2031-11）情境 B 新增產能的計費 MW·年（Thesis 頁尾）", "用四年 72% 的 RPO，不只用一桶。弱點：第一桶偏高也可能是上線比模型快，而不是價格較高；所以單桶結果 p_rpo 並列")
inp("byo_r", "FY27 下半年與 FY2028 新增產能的設備由客戶自備的比例", "%", 0, "=fd_hw*0.5/(fd_pp+fd_hw+fd_vf)", 0.259, "Assumed", "Q2 FY27 新聞稿與法說：FY27–FY28 部署 7 GW，前期資金約減半，其中預付 40、客戶自備硬體 45、供應商融資 25 → 自備占全部需求 45 × 50% ÷ 110＝20%", "v0.7.1：改套在 FY27 下半年與 FY2028 的全部新增產能（設備總帳；舊版只減 FY2028 的 65%）。自備合約的收入較低（法說中分析師稱約少三成），已含在 RPO 平均價裡。低＝不計；高＝公司說的 45 全部落在這段期間：45 ÷ 情境 B 新增設備 173.5＝25.9%（v0.7.1 r1 更正；原 41% 等於 71，超過公司說的總額）")
inp("p_new", "採用：新增產能每計費 MW 年收入（FY27 Q1 末以後連網的 MW 與汰換後的設備）", "US$M／MW·年", "=p_rpo_lo", "=p_rpo2", "=p_oai_hi", "Derived", "基準＝來源一兩桶合看（公司自己的 RPO）；低＝來源一的保守讀法；高＝來源二的設施口徑讀法", "與媒體報導的 OpenAI 合約換算值接近。全期持平，不因換成 VR200 而調高；合約五年後能否維持這個價格沒有證據")

sec("K3. 設備總帳：FY2028 資本支出怎麼算（v0.7.1；放在最後一節，既有列號不動）")
inp("cx_src", "FY2028 AI 資本支出算法（1＝設備總帳；0＝v0.7.0 舊法）", "—", 0, 1, None, "Assumed", "判斷：舊法假設 FY2028 新增設備的 35% 已在 FY2027 付掉，但 FY2027 直接用公司指引，沒有核對指引裝不裝得下", "0 可重現 v0.7.0")
inp("eq_q2", "電腦、網路與機器設備原值（FY27Q2 末）", "US$B", None, 101.461, None, "Verified", "Oracle FY27 Q2 10-Q（2026-12-15；SEC 0001193125-26-497485）附註 3 Property, Plant and Equipment：Computer, network, machinery and equipment 101,461 百萬美元（2026-11-30；2026-05-31 為 59,634）", "期末數；不含建物與租賃改良 30.363")
inp("eq_fy24", "電腦、網路與機器設備原值（FY2024 末；當作非 AI 設備）", "US$B", None, 20.989, None, "Verified", "Oracle FY2024 10-K 附註 Property, Plant and Equipment：20,989 百萬美元（2024-05-31；https://www.sec.gov/Archives/edgar/data/1341439/000095017024075605/R50.htm）", "假設 AI 規模化前的設備量之後不變；與非 AI 折舊沿用 FY2024 水準的做法一致")
inp("pre_open", "FY27Q2 末已入帳、還沒連網的 AI 設備", "US$B", 0, "=MAX(0,eq_q2-eq_fy24+cip_q2-(mw_q1*(om_h100*cx_h100+om_gb200*cx_gb200+om_gb300*cx_gb300)+(mw_q2-mw_q1)*(nm27_gb300*cx_gb300+(1-nm27_gb300)*cx_vr200))/1000)", "=cip_q2", "Derived", "AI 設備原值（101.461 − 20.989）＋在建工程 48.796 − 已連網 MW 的設備成本（世代占比 × IF_CapexIT）", "低＝0；高＝在建工程全部是還沒連網的設備。這是新算法最弱的一項：10-K 說在建工程主要是待部署的伺服器、網路設備與租賃改良，但沒有拆金額或對應的 MW。折舊換算的在役原值 81.3 可互核（差 0.8）。帳上含未付款（FY27Q2 末 6.8），假設金額持平")

base_vals = {}
IR_O = {}
r = 4
# 2026-12-14：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)
_pd = next(str(x[4]) for x in rows if x[0] == "px_date"); _pd = "%s-%02d-%02d" % tuple(int(v) for v in re.findall(r"\d+", _pd)) if _pd.startswith("=DATE") else _pd[:10]
if _pd != PXD: sys.exit(f"同業收盤日 {PXD} 與現價日 {_pd} 不同：先跑 python3 oracle/px_peers.py（或 oracle/scripts/weekly_px.py）")
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in OVR:
        base = OVR[key]
    base_vals[key] = (lo, base, hi)
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
            if unit in ("%", "pt"): c.number_format = "0.0%"
            elif unit == "x": c.number_format = "0.000"
            elif unit == "日期": c.number_format = "yyyy-mm-dd"
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    dn(key, f"In!$E${r}")
    if lo is not None: dn(key + "_lo", f"In!$D${r}")
    if hi is not None: dn(key + "_hi", f"In!$F${r}")
    if key in ("w_dcf", "wA", "wB", "wC"):
        for c in range(1, 10): IN.cell(r, c).fill = KEY
    IR_O[key] = r
    r += 1
# v0.4.1：情境驅動對照（規格 docs/plan/個股模型原則_命題加營收分部.md 第 8 節；只引用上方各列）
r += 1
IN.cell(r, 1, "L. 情境驅動對照（三情境並排，進主模型的加權目標價；本節只引用上方各列，修改請改上方藍字。上方「敏感度低／高」欄只用於 Sens 頁，不進目標價）").font = BOLD; r += 1
hdr(IN, r, ["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "標記", "說明"]); r += 1
for key, item, unit, ks, fmt, note in (
        ("scn_pace", "併網速度", "MW-IT／年", ("pace_A", "pace_B", "pace_C"), "#,##0", "C 的合約容量上限與速度同時下修"),
        ("scn_cap", "合約容量上限（已簽站點）", "MW-IT", ("cap_A", "cap_B", "cap_C"), "#,##0", "—"),
        ("scn_delay", "建設延誤（計費路徑後移月數）", "月", ("delay_A", "delay_B", "delay_C"), "0", "—"),
        ("scn_w", "情境權重", "%", ("wA", "wB", "wC"), "0%", "[判斷] 黃底，Andy 可改")):
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, k_ in zip((4, 5, 6), ks):
        IN.cell(r, j, f"=E{IR_O[k_]}").number_format = fmt
    IN.cell(r, 7, "Derived"); IN.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；" + note)
    r += 1
for col, w in zip("ABCDEFGHI", [14, 60, 12, 10, 11, 10, 18, 80, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"


# =====================================================================================
# Q：實績（8 季＋FY2024–FY2026）
# =====================================================================================
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績（十億美元）。會計年度 FY(t)＝t−1 年 6 月～t 年 5 月。藍字＝輸入；黑字＝公式。季度＝公司新聞稿「Supplemental analysis of GAAP revenues」；年度＝10-K（經查核）"
Q["A2"] = "資料取自 oracle/data/oracle_facts_20261007.json（v0.1a 起 SEC 一手資料：10-K [Verified]、10-Q 與新聞稿 [Interested-party]）；FY27 Q2 取自 oracle/data/oracle_facts_20261215.json（Q2 新聞稿；分部利潤等 10-Q 欄位 v0.6.1 起取自 Q2 10-Q）。v0.6.0：8 季視窗後移一季（移除 FY25 Q2、新增 FY27 Q2）。官方報告分部（10-K 附註 13）：雲端與軟體（Cloud and software）、硬體、服務；營收線（新聞稿）：Cloud Infrastructure、Cloud Applications、Software license、Software support、Hardware、Services"
QC = ["FY25 Q3（2024-12～2025-02）", "FY25 Q4（～05）", "FY26 Q1（～08）", "FY26 Q2（～11）", "FY26 Q3（～2026-02）", "FY26 Q4（～05）", "FY27 Q1（2026-06～08）", "FY27 Q2（2026-09～11）", "FY2024", "FY2025", "FY2026"]
hdr(Q, 3, ["項目"] + QC + ["標記", "來源", "說明"])
QK = ["fy25q3", "fy25q4", "fy26q1", "fy26q2", "fy26q3", "fy26q4", "fy27q1", "fy27q2", "fy2024", "fy2025", "fy2026"]
F_ = {it["id"]: it["value"] for g in json.load(open(os.path.join(HERE, "data", "oracle_facts_20261007.json"), encoding="utf-8"))["groups"].values() for it in g if isinstance(it, dict) and "id" in it}
# v0.6.0：FY27 Q2 新聞稿事實（只取數值）
F_.update({it["id"]: it["value"] for g in json.load(open(os.path.join(HERE, "data", "oracle_facts_20261215.json"), encoding="utf-8"))["groups"].values() for it in g if isinstance(it, dict) and isinstance(it.get("value"), (int, float))})
SQ = "公司財報新聞稿（8-K 附件 99.1，各季）；FY2024–FY2026＝10-K"
def fv(fid, k):
    v = F_.get(f"{fid}.{k}")
    return None if v is None else v / 1000.0
def qline(r, label, fid, tag="Verified（年度）／Interested-party（季度）", src=SQ, note="", fmt="#,##0.000", vals=None):
    Q.cell(r, 1, label)
    for j, k in enumerate(QK):
        v = vals[j] if vals is not None else fv(fid, k)
        if v is None: continue
        c = Q.cell(r, 2 + j, v); c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    Q.cell(r, 13, tag); Q.cell(r, 14, src); Q.cell(r, 15, note)
LINES = [("Cloud Infrastructure（OCI）", "is.rev.iaas"), ("Cloud Applications（SaaS）", "is.rev.saas"), ("Software license", "is.rev.swLic"),
         ("Software support", "is.rev.swSup"), ("Hardware", "is.rev.hw"), ("Services", "is.rev.svc")]
for i, (lab, fid) in enumerate(LINES):
    qline(4 + i, lab, fid)
qline(10, "合併營收（公司揭露）", "is.rev.total")
cols = [get_column_letter(2 + j) for j in range(11)]
qline(11, "分部：Cloud and software（＝OCI＋SaaS＋授權＋支援）", None, tag="Derived", src=K10 + "：雲端與軟體分部營收＝雲端（IaaS＋SaaS）＋軟體（授權＋支援）", note="FY2026 58.530、Q1 FY27 17.157（10-K／10-Q 分部表）；Q2 FY27 19.965（新聞稿營收線加總）", vals=[f"=SUM({c}4:{c}7)" for c in cols])
qline(12, "分部：Hardware", None, tag="Derived", src=K10, vals=[f"={c}8" for c in cols])
qline(13, "分部：Services", None, tag="Derived", src=K10, vals=[f"={c}9" for c in cols])
qline(14, "檢查：營收線合計 − 合併營收（應為 0）", None, tag="—", src="—", vals=[f"=SUM({c}4:{c}9)-{c}10" for c in cols])
qline(15, "檢查：分部合計 − 合併營收（應為 0）", None, tag="—", src="—", vals=[f"=SUM({c}11:{c}13)-{c}10" for c in cols])
SEGM = "10-K 附註 13（年度）；10-Q 附註 9（Q1 FY27 與去年同季）；Q2 FY27：Q2 10-Q（2026-12-15）分部表（v0.6.1）"
qline(16, "分部利潤：Cloud and software", None, tag="Verified（年度）／Interested-party（季度）", src=SEGM, note="分部利潤只含直接成本，不含研發、管理、無形資產攤銷、重組、SBC、利息。FY25 Q3–Q4、FY26 Q2–Q4 季度分部利潤：未找到（10-Q 在本環境無法開啟）；FY27 Q2：Q2 10-Q 分部表原值（v0.6.1；v0.6.0 曾以 m_sw 推估）",
      vals=[None, None, 7.691, None, None, None, 9.358, 10.765, 28.514, 30.930, 34.468])
qline(17, "分部利潤：Hardware", None, src=SEGM, note="季度（除 Q1 FY27）：未找到；Q2 FY27 待 10-Q", vals=[None] * 6 + [0.452, 0.433, 1.915, 1.918, 2.017])
qline(18, "分部利潤：Services", None, src=SEGM, note="季度（除 Q1 FY27）：未找到；Q2 FY27 待 10-Q", vals=[None] * 6 + [0.445, 0.398, 0.916, 0.993, 1.533])
qline(19, "分部利潤合計", None, tag="Derived", src="—", vals=[None] * 6 + ["=SUM(H16:H18)", "=SUM(I16:I18)"] + [f"=SUM({c}16:{c}18)" for c in "JKL"])
qline(20, "未分攤費用（＝分部利潤合計 − 營業利益）", None, tag="Derived", src="—", note="研發、管理、無形資產攤銷、重組、SBC、收購相關等；Q2 FY27 待 10-Q（PL 頁另以推估值使 H1 營業利益對到實績）", vals=[None] * 6 + ["=H19-H21", "=I19-I21"] + [f"={c}19-{c}21" for c in "JKL"])
qline(21, "營業利益（GAAP）", "is.ebit")
qline(22, "檢查：分部利潤三項合計 − 公司揭露分部利潤合計（FY2026 38.018，應為 0）", None, tag="—", src=K10, vals=[None] * 10 + ["=L19-L51"])
qline(23, "營業利益（非 GAAP）", "is.ebitNG", tag="Interested-party")
qline(24, "折舊與攤銷（D&A）", "is.da")
qline(25, "股份基礎給付（SBC）", "is.sbc")
qline(26, "利息費用", "is.intExp")
qline(27, "淨利（GAAP）", "is.ni")
qline(28, "營運現金流", "cf.cfo")
qline(29, "資本支出（現金）", "cf.capex")
qline(30, "自由現金流（營運現金流 − 資本支出）", None, tag="Derived", src="—", vals=[f"={c}28-{c}29" for c in cols])
qline(31, "股利支付（普通股＋特別股）", "cf.div", note="季度（除 FY27 Q1、Q2）：未找到；Q2＝六個月 3.171 − Q1 1.565（Derived）")
qline(32, "買回普通股", "cf.buyback", note="季度（除 Q1 FY27）：未找到；Q2 新聞稿現金流量表無買回列")
qline(33, "檢查：自由現金流 − 公司揭露值（應為 0）", None, tag="—", src="—",
      vals=[f"={get_column_letter(2+j)}30-{F_.get('cf.fcf.'+k)/1000}" if F_.get('cf.fcf.' + k) is not None else None for j, k in enumerate(QK)])
Q.cell(35, 1, "近四季年增率（FY26Q3–FY27Q2 合計 ÷ FY25Q3–FY26Q2 合計 − 1；Seg 頁 FY2027 起點；沿用 v0.3.1 g0 方法；v0.6.0 視窗後移一季）").font = BOLD
for i, (lab, fid) in enumerate(LINES):
    rr = 36 + i
    Q.cell(rr, 1, f"{lab}：近四季年增")
    Q.cell(rr, 2, f"=SUM(F{4+i}:I{4+i})/SUM(B{4+i}:E{4+i})-1").number_format = "0.0%"
    Q.cell(rr, 13, "Derived")
Q.cell(43, 1, "利潤率對照").font = BOLD
Q.cell(44, 1, "Cloud and software 分部利潤率"); [Q.cell(44, 2 + j, f"={c}16/{c}11") for j, c in enumerate(cols) if c in "DHJKL"]
Q.cell(45, 1, "FY2024 Cloud and software 分部利潤率（AI 規模化前；In 頁 m_sw 的對照）"); Q["B45"] = "=J16/J11"
for rr in (44, 45):
    for c in range(2, 13): Q.cell(rr, c).number_format = "0.0%"
Q.cell(47, 1, "其他實績（PL 頁引用）").font = BOLD
qline(48, "特別股股利", None, vals=[None] * 6 + [0.081, 0.081, None, None, 0.103], note="FY2026 特別股股利 103（損益表）；Q1、Q2 FY27 各 81")
qline(49, "稀釋加權股數（十億股）", None, vals=[None] * 6 + [3.000, 3.092, 2.823, 2.866, 2.914])
qline(50, "稀釋 EPS（GAAP，美元）", None, vals=[None] * 6 + [1.56, 1.58, 3.71, 4.34, 5.83], fmt="0.00")
qline(51, "公司揭露分部利潤合計", None, vals=[None] * 10 + [38.018], note="10-K 附註 13（" + FACTS + " seg.total.margin.fy2026）")
Q.column_dimensions["A"].width = 62
for j in range(11): Q.column_dimensions[get_column_letter(2 + j)].width = 12
Q.column_dimensions["M"].width = 22; Q.column_dimensions["N"].width = 60; Q.column_dimensions["O"].width = 60
Q.freeze_panes = "B4"
for k, rr in (("oci", 4), ("saas", 5), ("lic", 6), ("sup", 7), ("hw", 8), ("svc", 9), ("rev", 10), ("cs", 11)):
    dn(f"q1_{k}", f"Q!$H${rr}"); dn(f"q2_{k}", f"Q!$I${rr}"); dn(f"a26_{k}", f"Q!$L${rr}"); dn(f"q0_{k}", f"Q!$D${rr}"); dn(f"q0b_{k}", f"Q!$E${rr}")   # v0.6.0：q1＝FY27Q1（H）、q2＝FY27Q2（I）、q0／q0b＝FY26Q1／Q2
for i, k in enumerate(("oci", "saas", "lic", "sup", "hw", "svc")):
    dn(f"g0_{k}", f"Q!$B${36+i}")


# =====================================================================================
# Thesis：命題模組（OCI AI 算力）
# =====================================================================================
TH = wb.create_sheet("Thesis")
TH["A1"] = "Thesis — 命題模組（v0.6.0 錨點 FY27Q2：C＝FY27 上半年實績期〔AI 部分為估計〕、D＝FY27 Q3–Q4 模型）：OCI 的已簽約 backlog（RPO 638B，OpenAI／Stargate 集中）能否以高於資金成本的報酬轉成營收與現金。只驅動 Cloud Infrastructure 營收線的「OCI AI 算力」子列；AI 資本支出接到 AI 折舊與分部利潤"
TH["A2"] = "已連網 MW（期末）＝MIN(合約上限, 前期＋併網速度 × 期間)；計費 MW＝（平均在役 − 延誤月數 ÷ 12 × 期間新增速度）× 計費比例；每 MW 年收入＝既有機隊用 Oracle 自己的 Q1 FY27 實績換算價、新增產能用公司 RPO 推得的合約價，依 MW 加權（v0.7.0；頁尾有組成）；營運費用＝在役 MW × IF_OpexGW；租金＝Q2 已起租 25B（288 → 263 的淨減少）＋未起租 263B 自 FY27Q3 依 10 季起租、17 年直線；折舊＝Q2 在役基數（dep_q2 年化）＋在建工程（cip_q2 推估）＋新資本支出 ÷ 6 年（當年半年）"
TCOLS = ["項目", "單位", "FY27 H1（2026-06～11，估計）", "FY27 Q3–Q4（模型）", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032", "說明"]
hdr(TH, 3, TCOLS)
TL = {"C": 0.5, "D": 0.5, "E": 1, "F": 1, "G": 1, "H": 1, "I": 1, "J": 1}
TR = {}
r = 4
ALLC = "CDEFGHIJ"; FC = "FGHIJ"
def put(ws, row, lab, unit, vals, fmt="#,##0.000", note=None, bold=False):
    ws.cell(row, 1, lab).font = Font(bold=bold); ws.cell(row, 2, unit)
    for c, v in vals.items():
        if v is None: continue
        x = ws[f"{c}{row}"]; x.value = v; x.number_format = fmt
    if note: ws.cell(row, 11 if ws.title == "Thesis" else 10, note)
for s in SC:
    TH.cell(r, 1, SCN[s]).font = BOLD; r += 1
    R = {}
    def nr(k):
        global r
        R[k] = r; r += 1; return R[k]
    cap, pace, dly = f"cap_{s}", f"pace_{s}", f"delay_{s}"
    # 期間長度
    put(TH, nr("L"), "期間長度", "年", {c: TL[c] for c in ALLC}, "0.00")
    # 已連網 MW（期末）
    v = {"C": "=mw_q2", "D": f"=MIN({cap},mw_q2+{pace}*D{R['L']})", "E": f"=D{R['L']+1}"}
    prevc = {"F": "E", "G": "F", "H": "G", "I": "H", "J": "I"}
    for c in "FG": v[c] = f"=MIN({cap},{prevc[c]}{R['L']+1}+{pace}*{c}{R['L']})"
    for k_, c in enumerate("HIJ", 1):
        p_ = f"{prevc[c]}{R['L']+1}"; inc = f"MAX(0,MIN({cap},{p_}+{pace})-{p_})"
        v[c] = f"={p_}+{inc}+(tp_g*{p_}-{inc})*{k_}/3"
    put(TH, nr("conn"), "已連網 AI MW-IT（期末）", "MW", v, "#,##0", "FY2028–29：MIN(上限 " + cap + ", 前期＋速度)；FY2030–32：新增量線性收斂到「前期 × 永續成長 g」（修正一 F5；超過已簽上限的部分視為新簽約）")
    v = {"C": f"=C{R['conn']}-mw_fy26", "D": f"=D{R['conn']}-C{R['conn']}", "E": f"=E{R['conn']}-mw_fy26"}
    for c in FC: v[c] = f"={c}{R['conn']}-{prevc[c]}{R['conn']}"
    put(TH, nr("add"), "期間新增已連網 MW", "MW", v, "#,##0")
    v = {"C": f"=((mw_fy26+mw_q1)/2+(mw_q1+C{R['conn']})/2)/2", "D": f"=(C{R['conn']}+D{R['conn']})/2", "E": f"=(C{{a}}*C{R['L']}+D{{a}}*D{R['L']})/E{R['L']}"}
    for c in FC: v[c] = f"=({prevc[c]}{R['conn']}+{c}{R['conn']})/2"
    ra = nr("avg"); v["E"] = v["E"].replace("{a}", str(ra))
    put(TH, ra, "平均已連網 MW", "MW", v, "#,##0")
    v = {"C": f"=C{ra}", "D": f"=MAX(0,D{ra}-{dly}/12*D{R['add']}/D{R['L']})", "E": f"=(C{{x}}*C{R['L']}+D{{x}}*D{R['L']})/E{R['L']}"}
    for c in FC: v[c] = f"=MAX(0,{c}{ra}-{dly}/12*{c}{R['add']}/{c}{R['L']})"
    rl = nr("lag"); v["E"] = v["E"].replace("{x}", str(rl))
    put(TH, rl, "延誤後平均在役 MW（H1 為實績期，不延誤）", "MW", v, "#,##0", "延誤月數：In 頁 " + dly + "；H1 平均＝兩季各自期初期末平均再平均")
    put(TH, nr("bill"), "計費 MW（× 計費比例）", "MW", {c: f"={c}{rl}*u_bill" for c in ALLC}, "#,##0")
    # 世代存量（期末）
    TH.cell(r, 1, "世代存量（期末，MW）：Q1 末依 In 頁占比、Q2 新增依 FY2027 新增組合（C 欄＝Q2 末）；之後新增依 In 頁新增組合；汰換換成 VR200").font = GREY; r += 1
    for g in GEN: R[f"st_{g}"] = r + GEN.index(g)
    cR = R["conn"]; aR = R["add"]
    rf = {"H": f"C{R['st_h100']}*rf_h100_30", "I": f"C{R['st_h100']}*rf_h100_31", "J": f"C{R['st_gb200']}*rf_gb200_32"}
    for g in GEN:
        rr = R[f"st_{g}"]
        v = {"C": {"h100": "=mw_q1*om_h100", "gb200": "=mw_q1*om_gb200", "gb300": f"=mw_q1*om_gb300+(C{cR}-mw_q1)*nm27_gb300", "vr200": f"=(C{cR}-mw_q1)*(1-nm27_gb300)"}[g]}
        if g in ("h100", "gb200"):
            v["D"] = f"=C{rr}"; v["E"] = f"=D{rr}"
            for c in FC: v[c] = f"={prevc[c]}{rr}" + (f"-{rf[c]}" if (g == "h100" and c in "HI") or (g == "gb200" and c == "J") else "")
        elif g == "gb300":
            v["D"] = f"=C{rr}+D{aR}*nm27_gb300"; v["E"] = f"=D{rr}"
            v["F"] = f"=E{rr}+F{aR}*nm28_gb300"
            for c in "GHIJ": v[c] = f"={prevc[c]}{rr}+{c}{aR}*nm29_gb300"
        else:
            v["D"] = f"=C{rr}+D{aR}*(1-nm27_gb300)"; v["E"] = f"=D{rr}"
            v["F"] = f"=E{rr}+F{aR}*(1-nm28_gb300)"
            for c in "GHIJ": v[c] = f"={prevc[c]}{rr}+{c}{aR}*(1-nm29_gb300)" + (f"+{rf[c]}" if c in rf else "")
        put(TH, rr, f"  {GNAME[g]}", "MW", v, "#,##0")
    r += 4
    put(TH, nr("stchk"), "檢查：世代存量合計 − 已連網 MW（應為 0）", "MW", {c: f"=SUM({c}{R['st_h100']}:{c}{R['st_vr200']})-{c}{cR}" for c in ALLC}, "0.000")
    # 平均世代占比 → 每 MW 錨、營運費用
    def mixsum(c, pref):
        if c == "C":      # v0.6.0：H1＝Q1 末（mw_q1 × 占比）與 Q2 末存量平均加權
            return "(" + "+".join(f"(mw_q1*om_{g}+C{R['st_'+g]})*{pref}_{g}" for g in GEN if g != "vr200") + f"+C{R['st_vr200']}*{pref}_vr200)/(mw_q1+C{cR})"
        p = {"D": "C", "F": "E", "G": "F", "H": "G", "I": "H", "J": "I"}[c]
        return "(" + "+".join(f"({p}{R['st_'+g]}+{c}{R['st_'+g]})*{pref}_{g}" for g in GEN) + f")/({p}{cR}+{c}{cR})"
    v = {c: "=" + mixsum(c, "he") for c in "CDFGHIJ"}
    rh = nr("anc"); v["E"] = f"=(C{rh}*C{R['bill']}*C{R['L']}+D{rh}*D{R['bill']}*D{R['L']})/(C{R['bill']}*C{R['L']}+D{R['bill']}*D{R['L']})"
    put(TH, rh, "每 MW 錨：在役世代加權 IF_HoldEcon", "US$M／MW·年", v, "0.00", f"期初＋期末存量平均加權（Tokenomics {TKV} 基準成本）")
    put(TH, nr("pm"), "每 MW 年收入（錨 × k × k 調整）", "US$M／MW·年", {c: f"={c}{rh}*k_mix*k_adj" for c in ALLC}, "0.00", "k：In 頁 k_mix")
    v = {c: f"={c}{R['bill']}*{c}{R['pm']}*{c}{R['L']}/1000" for c in "CDFGHIJ"}; v["E"] = f"=C{r}+D{r}"
    put(TH, nr("rev"), "OCI AI 算力營收（命題子列）", "US$B", v, "#,##0.00", "H1 為估計（H1 實際 OCI 17.425 的 AI 部分；其餘為非 AI 殘差）")
    v = {c: "=" + mixsum(c, "ox") for c in "CDFGHIJ"}
    rox = nr("oxm"); v["E"] = f"=(C{rox}*C{rl}*C{R['L']}+D{rox}*D{rl}*D{R['L']})/(C{rl}*C{R['L']}+D{rl}*D{R['L']})"
    put(TH, rox, "每 MW 年營運費用：在役世代加權 IF_OpexGW", "US$M／MW·年", v, "0.000")
    v = {c: f"={c}{rl}*{c}{rox}*{c}{R['L']}/1000" for c in "CDFGHIJ"}; v["E"] = f"=C{r}+D{r}"
    put(TH, nr("opex"), "AI 營運費用（電費、維護、人員、稅與保險；不含折舊、租金）", "US$B", v, "#,##0.00", "延誤後在役 MW × 每 MW 營運費用")
    full = "lease_unc/lease_term"
    c2 = "lease_c2/lease_term"          # v0.6.2：Q2 已起租部分（未起租承諾 288 → 263 的淨減少），Q2 起每年付租
    SQ = lambda m: f"IF({m}<=lease_q,({m})*(({m})+1)/2,lease_q*(lease_q+1)/2+(({m})-lease_q)*lease_q)"
    v = {"C": f"={c2}/4+{full}*{SQ('lease_qh1')}/(lease_q*4)", "D": f"={c2}/2+{full}*({SQ('lease_q0')}-{SQ('lease_qh1')})/(lease_q*4)", "E": "=C{}+D{}"}
    for k_, c in enumerate("FGHIJ", 1):
        v[c] = f"={c2}+{full}*({SQ(f'lease_q0+4*{k_}')}-{SQ(f'lease_q0+4*{k_ - 1}')})/(lease_q*4)"
    for c in "FGHIJ": v[c] += f"+MAX(0,{c}{ra}-cap_B)*(lease_unc+lease_c2)/lease_term/(cap_B-mw_q1)"
    rr = nr("rent"); v["E"] = f"=C{rr}+D{rr}"
    put(TH, rr, "AI 機房租金（Q2 已起租 lease_c2＋未起租 263B 自 FY27Q3 依序起租＋超過已簽範圍的新租約）", "US$B", v, "#,##0.00", "v0.6.2：Q2 已起租的 lease_c2 自 Q2 起直線付租；未起租 lease_unc 自 FY27Q3 起 lease_q 季平均起租（第 j 季已起租 MIN(j, lease_q)／lease_q）、lease_term 年直線；平均在役超過 cap_B 的部分以同一每 MW 租金（(lease_unc＋lease_c2)÷ lease_term ÷（cap_B − mw_q1））加計（修正一）")
    # 資本支出
    v = {"C": f"=capex_h1-nonai_cx*(q1_rev+q2_rev-C{R['rev']})", "E": f"=capex_g27-nonai_cx*(Seg!D{{tot}}-E{R['rev']})"}
    rcx = nr("cxg")
    v["D"] = f"=E{rcx}-C{rcx}"
    nxt = {"F": "G", "G": "H", "H": "I", "I": "J", "J": None}
    cxn = {"F": "(nm28_gb300*cx_gb300+(1-nm28_gb300)*cx_vr200)", "G": "(nm29_gb300*cx_gb300+(1-nm29_gb300)*cx_vr200)"}
    for c in "HIJ": cxn[c] = cxn["G"]
    for c in FC:
        v[c] = f"=({c}{aR}*(1-lam)*{cxn[c]}" + (f"+{nxt[c]}{aR}*lam*{cxn[nxt[c]]}" if nxt[c] else f"+{c}{aR}*(1+tp_g)*lam*{cxn[c]}") + ")/1000"
    v["F"] = v["F"] + "*(1-byo_r)"      # 客戶自備硬體（v0.7.0）
    put(TH, rcx, "AI 成長型資本支出（H1＝實績 − 非 AI；FY27＝指引中點 − 非 AI；其後＝新增 MW × IF_CapexIT，λ 提前付款）", "US$B", v, "#,##0.00", "FY2027：In 頁 capex_g27（三情境相同）；FY2028 扣掉客戶自備硬體 byo_r")
    v = {c: "=0" for c in "CDEFG"}; v.update({"H": f"={rf['H']}*cx_vr200/1000", "I": f"={rf['I']}*cx_vr200/1000", "J": f"={rf['J']}*cx_vr200/1000"})
    put(TH, nr("cxr"), "AI 汰換資本支出（依世代年份，換成 VR200）", "US$B", v, "#,##0.00")
    put(TH, nr("cx"), "AI 資本支出合計", "US$B", {c: f"={c}{rcx}+{c}{R['cxr']}" for c in ALLC}, "#,##0.00")
    # 折舊
    put(TH, nr("dbase"), "Q2 在役 AI 設備折舊（年率；扣汰換世代）", "US$B／年",
        {**{c: "=(dep_q2-nonai_dep_q)*4" for c in "CDEFG"},
         "H": f"=MAX(0,(dep_q2-nonai_dep_q)*4-rf_h100_30*mw_q1*om_h100*cx_h100/life_ai/1000)",
         "I": f"=MAX(0,(dep_q2-nonai_dep_q)*4-(rf_h100_30+rf_h100_31)*mw_q1*om_h100*cx_h100/life_ai/1000)",
         "J": f"=MAX(0,(dep_q2-nonai_dep_q)*4-(rf_h100_30+rf_h100_31)*mw_q1*om_h100*cx_h100/life_ai/1000-rf_gb200_32*mw_q1*om_gb200*cx_gb200/life_ai/1000)"}, "#,##0.00",
        "Q2 折舊 4.169（新聞稿推得）− 非 AI 折舊（FY2024 水準）；汰換世代的舊折舊扣除；C 欄只作對照（H1 折舊用實績）")
    v = {"C": "=dep_q1+dep_q2-2*nonai_dep_q", "D": f"=D{R['dbase']}*D{R['L']}+(cip_q2+D{R['cx']})/life_ai*D{R['L']}/2"}
    for c in FC:
        prior = "+".join(f"{x}{R['cx']}" for x in "FGHIJ"[:"FGHIJ".index(c)])
        v[c] = f"={c}{R['dbase']}+(cip_q2+D{R['cx']}" + (f"+{prior}" if prior else "") + f")/life_ai+{c}{R['cx']}/life_ai/2"
    rd = nr("dep"); v["E"] = f"=C{rd}+D{rd}"
    put(TH, rd, "AI 折舊（進分部利潤與營業利益）", "US$B", v, "#,##0.00", "H1＝Q1、Q2 實際折舊 − 非 AI；其後：在建工程（cip_q2 推估）與 FY27 H2 起的資本支出 ÷ 6 年，當年半年")
    put(TH, nr("ebitda"), "OCI AI EBITDA（租金後）", "US$B", {c: f"={c}{R['rev']}-{c}{R['opex']}-{c}{R['rent']}" for c in ALLC}, "#,##0.00")
    put(TH, nr("contrib"), "OCI AI 分部利潤貢獻（營業利益口徑）", "US$B", {c: f"={c}{R['ebitda']}-{c}{rd}" for c in ALLC}, "#,##0.00", "進 PL 頁 Cloud and software 分部利潤")
    put(TH, nr("om"), "OCI AI 營業利益率", "%", {c: f"=IF({c}{R['rev']}=0,0,{c}{R['contrib']}/{c}{R['rev']})" for c in ALLC}, "0.0%")
    # 非 AI
    v = {"C": f"=q1_oci+q2_oci-C{R['rev']}", "D": f"=C{{o}}/2*((1+gna0)^0.375+(1+gna0)^0.625)", "E": "=C{o}+D{o}"}
    ro = nr("oth")
    v = {k: x.replace("{o}", str(ro)) for k, x in v.items()}
    gr = ro + 1
    for i, c in enumerate(FC, 1):
        v[c] = f"={prevc[c]}{ro}*(1+{c}{gr})"
    put(TH, ro, "OCI 其他（非 AI）營收（子列）", "US$B", v, "#,##0.00", "H1＝實際 OCI − 命題 AI 估計（殘差）；H2＝H1 季均（約 Q1 末水準）× 成長 2 季（v0.6.0 由 3 季改 2 季）；之後依成長路徑")
    put(TH, nr("othg"), "  OCI 其他年增", "%", {c: f"=gna0+(gnaLT-gna0)*{i}/5" for i, c in enumerate(FC, 1)}, "0.0%")
    put(TH, nr("oci"), "Cloud Infrastructure（OCI）營收", "US$B", {c: f"={c}{R['rev']}+{c}{ro}" for c in ALLC}, "#,##0.00")
    put(TH, nr("ocim"), "OCI（含非 AI）營業利益率（非 AI 以 m_sw 計）", "%", {c: f"=({c}{R['contrib']}+(m_sw+m_adj)*{c}{ro})/{c}{R['oci']}" for c in ALLC}, "0.0%")
    # 報酬
    put(TH, nr("nopat"), "OCI AI 稅後營業利益", "US$B", {c: f"={c}{R['contrib']}*(1-etr)" for c in ALLC}, "#,##0.00")
    v = {"C": "=(dep_q2-nonai_dep_q)*4*life_ai", "D": f"=C{{k}}+cip_q2", "E": f"=D{{k}}+D{R['cx']}"}
    rk = nr("cap")
    v = {k_: x.replace("{k}", str(rk)) for k_, x in v.items()}
    for c in FC: v[c] = f"={prevc[c]}{rk}+{prevc[c] if prevc[c] != 'E' else 'E'}{R['cx']}*0" if False else f"={prevc[c]}{rk}+{c}{R['cx']}"
    v["F"] = f"=E{rk}+F{R['cx']}"
    put(TH, rk, "AI 累計投入資本（毛額，期末）", "US$B", v, "#,##0.0", "Q2 在役基數（年折舊 × 6）＋在建工程（cip_q2）＋其後資本支出；機房以租賃取得不計；C 欄＝在役基數、D 欄＝加在建工程（E 起才是期末）")
    put(TH, nr("roic"), "AI 增量 ROIC（稅後營業利益 ÷ 期初投入資本毛額）", "%", {c: f"={c}{R['nopat']}/{prevc[c]}{rk}" for c in FC}, "0.0%", "對照 Val 頁 WACC")
    TR[s] = R
    r += 1
# Q1 校準：m_sw（只用情境 B 的 Q1 估計；三情境 Q1 相同）
rr = TH.max_row + 1
RB = TR["B"]
TH.cell(rr + 1, 1, "Q1 FY27 校準（三情境 Q1 相同；v0.6.0 起 C 欄改為 H1，Q1 估計另算於本節，公式同 v0.5.6 的 C 欄）：Cloud and software 分部中「OCI AI 以外」的利潤率 m_sw（Q2 分部利潤待 10-Q，校準維持 Q1）").font = BOLD
Q1C = rr + 2      # Q1 估計：平均在役、每 MW 錨、營收、營運費用、折舊、貢獻
_q1avg = "(mw_fy26+mw_q1)/2"
_q1anc = "(" + "+".join(f"om_{g}*he_{g}" for g in GEN if g != "vr200") + ")"
_q1ox = "(" + "+".join(f"om_{g}*ox_{g}" for g in GEN if g != "vr200") + ")"
for i, (lab, f_, fmt) in enumerate((("Q1 估計：平均已連網 MW", f"={_q1avg}", "#,##0"),
                                    ("Q1 估計：OCI AI 算力營收（平均 MW × 計費比例 × 既有機隊每 MW 年收入 × 0.25 年）", f"={_q1avg}*u_bill*IF(p_src=1,p_old,{_q1anc}*k_mix*k_adj)*0.25/1000", "#,##0.000"),
                                    ("Q1 估計：AI 營運費用", f"={_q1avg}*{_q1ox}*0.25/1000", "#,##0.000"),
                                    ("Q1 估計：AI 折舊（Q1 折舊 − 非 AI）", "=dep_q1-nonai_dep_q", "#,##0.000"),
                                    ("Q1 估計：OCI AI 分部利潤貢獻（Q1 無未起租租金）", f"=C{rr+3}-C{rr+4}-C{rr+5}", "#,##0.000"))):
    TH.cell(Q1C + i, 1, lab); TH[f"C{Q1C+i}"] = f_; TH[f"C{Q1C+i}"].number_format = fmt
Q1REV, Q1CON = f"Thesis!$C${Q1C+1}", f"Thesis!$C${Q1C+4}"
CAL = Q1C + 5
TH.cell(CAL, 1, "Q1 分部利潤 − 命題 OCI AI 貢獻（估計）"); TH[f"C{CAL}"] = f"=Q!H16-C{Q1C+4}"
TH.cell(CAL + 1, 1, "Q1 分部營收 − 命題 OCI AI 營收（估計）"); TH[f"C{CAL+1}"] = f"=Q!H11-C{Q1C+1}"
TH.cell(CAL + 2, 1, "m_sw（In 頁引用）"); TH[f"C{CAL+2}"] = f"=C{CAL}/C{CAL+1}"; TH[f"C{CAL+2}"].number_format = "0.0%"
TH.cell(CAL + 3, 1, "對照：FY2024 雲端與軟體分部利潤率（AI 規模化前）"); TH[f"C{CAL+3}"] = "=Q!B45"; TH[f"C{CAL+3}"].number_format = "0.0%"
TH.cell(CAL + 4, 1, "對照：Q1 OCI 非 AI 殘差占 OCI 比例（v0.3.1 區間 12–30%）"); TH[f"C{CAL+4}"] = f"=(q1_oci-C{Q1C+1})/q1_oci"; TH[f"C{CAL+4}"].number_format = "0.0%"
for x in range(CAL, CAL + 2): TH[f"C{x}"].number_format = "#,##0.000"
M_SW_CELL = f"Thesis!C{CAL+2}"
for _r in range(4, IN.max_row + 1):
    if IN.cell(_r, 1).value == "m_sw" and "m_sw" not in OVR: IN.cell(_r, 5).value = "=" + M_SW_CELL
# v0.6.0：Q2 末在建工程推估（投入資本守恆；判斷題 J8）＝cip_q1＋Q2 AI 資本支出 −（dep_q2 − dep_q1）× 4 × life_ai
CIP = CAL + 5
TH.cell(CIP, 1, "Q2 AI 資本支出（估計）＝Q2 資本支出 − 非 AI ×（Q2 營收 − Q2 OCI AI 營收估計〔H1 − Q1〕）")
TH[f"C{CIP}"] = f"=(capex_h1-capex_q1)-nonai_cx*(q2_rev-(C{RB['rev']}-C{Q1C+1}))"; TH[f"C{CIP}"].number_format = "#,##0.000"
TH.cell(CIP + 1, 1, "對照：Q2 末在建工程守恆推估（v0.6.0 用值；v0.6.1 起 In 頁 cip_q2 改用 10-Q 原值 48.796）＝cip_q1＋上列 −（dep_q2 − dep_q1）× 4 × life_ai")
TH[f"C{CIP+1}"] = f"=cip_q1+C{CIP}-(dep_q2-dep_q1)*4*life_ai"; TH[f"C{CIP+1}"].number_format = "#,##0.000"
for _r in range(4, IN.max_row + 1):
    pass   # v0.6.1：cip_q2 改用 Q2 10-Q 原值（In 頁輸入表），本列推估只作對照
# RPO 轉換檢查
RP = CIP + 3
TH.cell(RP, 1, "RPO 轉換檢查（命題的對照列；不作校準）").font = BOLD
hdr(TH, RP + 1, ["項目", "單位", "A", "B", "C", "說明"])
TH.cell(RP + 2, 1, "RPO 13–36 個月部分的年化認列（約 FY2028Q3–FY2030Q2）"); TH.cell(RP + 2, 2, "US$B／年")
for j, s in enumerate(SC): TH.cell(RP + 2, 3 + j, "=rpo*rpo_1336/2").number_format = "#,##0.0"
TH.cell(RP + 2, 6, "RPO 含所有合約（OCI、SaaS、支援）；OpenAI 約一半（二手）")
TH.cell(RP + 3, 1, "模型 FY2029 OCI AI 營收 ÷ RPO 年化認列"); TH.cell(RP + 3, 2, "x")
for j, s in enumerate(SC): TH.cell(RP + 3, 3 + j, f"=G{TR[s]['rev']}/(rpo*rpo_1336/2)").number_format = "0.00"
TH.cell(RP + 4, 1, "模型 FY2029 OCI AI 營收 ÷ OpenAI 合約年額 60"); TH.cell(RP + 4, 2, "x")
for j, s in enumerate(SC): TH.cell(RP + 4, 3 + j, f"=G{TR[s]['rev']}/oai_annual").number_format = "0.00"
TH.cell(RP + 5, 1, "模型 FY2029 OCI（含非 AI）÷ 公司 OCI 路徑 FY2029（114）"); TH.cell(RP + 5, 2, "x")
for j, s in enumerate(SC): TH.cell(RP + 5, 3 + j, f"=G{TR[s]['oci']}/go2029").number_format = "0.00"
RPO_ROWS = (RP + 2, RP + 5)
# 命題答案摘要（核心問題：FY2029 OCI 營收與營業利益率 vs 資本支出與租約、資金缺口）
SM = RP + 7
TH.cell(SM, 1, "命題答案摘要（FY2029；核心問題）").font = BOLD
hdr(TH, SM + 1, ["項目", "單位", "情境 A", "情境 B", "情境 C", "說明"])
SUMQ = [("OCI 營收 FY2029（含非 AI）", "US$B", lambda s: f"=G{TR[s]['oci']}", "#,##0.0", "公司路徑 114"),
        ("其中 OCI AI 算力營收 FY2029", "US$B", lambda s: f"=G{TR[s]['rev']}", "#,##0.0", ""),
        ("OCI AI 營業利益率 FY2029（含 AI 折舊、租金）", "%", lambda s: f"=G{TR[s]['om']}", "0.0%", ""),
        ("OCI（含非 AI）營業利益率 FY2029", "%", lambda s: f"=G{TR[s]['ocim']}", "0.0%", ""),
        ("AI 資本支出累計 FY2027–FY2029", "US$B", lambda s: f"=E{TR[s]['cx']}+F{TR[s]['cx']}+G{TR[s]['cx']}", "#,##0.0", ""),
        ("AI 機房租金 FY2029", "US$B", lambda s: f"=G{TR[s]['rent']}", "#,##0.0", "Q2 已起租＋未起租 263B 起租"),
        ("AI 增量 ROIC FY2029", "%", lambda s: f"=G{TR[s]['roic']}", "0.0%", "對照 WACC（Val 頁）"),
        ("收支關卡：FY2027–FY2031 自由現金流扣股利", "US$B", lambda s: f"=CF!{'CDE'[SC.index(s)]}4", "#,##0.0", "CF 頁")]
for i, (lab, unit, f, fmt, note) in enumerate(SUMQ):
    rr_ = SM + 2 + i
    TH.cell(rr_, 1, lab); TH.cell(rr_, 2, unit); TH.cell(rr_, 6, note)
    for j, s in enumerate(SC):
        TH.cell(rr_, 3 + j, f(s)).number_format = fmt
SUM_ROWS = (SM + 1, SM + 1 + len(SUMQ))
# v0.7.0：每 MW 年收入＝既有機隊 × 自己的實績價＋新增產能 × RPO 推得的合約價（放在頁尾，既有列號不動；上方「每 MW 年收入」列引用本節）
PB0 = SM + 2 + len(SUMQ) + 1
TH.cell(PB0, 1, "每 MW 年收入的組成（v0.7.0）：既有機隊用 Q1 FY27 實績換算價 p_old；FY27 Q1 末以後連網與汰換後的 MW 用新增產能價 p_new（公司 RPO 推得）").font = BOLD
hdr(TH, PB0 + 1, TCOLS)
rr_ = PB0 + 2; MIX = {}
for s in SC:
    R = TR[s]; M = MIX[s] = {"old": rr_, "new": rr_ + 1, "pn": rr_ + 2, "pm": rr_ + 3}
    h, g = f"$C${R['st_h100']}", f"$C${R['st_gb200']}"
    kept = {"C": "mw_q1", "D": "mw_q1", "F": "mw_q1", "G": "mw_q1", "H": f"(mw_q1-{h}*rf_h100_30/2)", "I": f"(mw_q1-{h}*(rf_h100_30+rf_h100_31/2))", "J": f"(mw_q1-{h}*(rf_h100_30+rf_h100_31)-{g}*rf_gb200_32/2)"}
    v = {c: f"=MIN({c}{R['lag']},{kept[c]})" for c in "DFGHIJ"}; v["C"] = "=((mw_fy26+mw_q1)/2+mw_q1)/2"
    put(TH, M["old"], f"情境 {s}：既有機隊平均在役 MW（扣已汰換）", "MW", v, "#,##0", "H1＝Q1 平均與 Q1 末的平均")
    put(TH, M["new"], f"情境 {s}：新增產能平均在役 MW（延誤後）", "MW", {c: f"={c}{R['lag']}-{c}{M['old']}" for c in "CDFGHIJ"}, "#,##0")
    put(TH, M["pn"], f"情境 {s}：新增產能每計費 MW 年收入（合約價與現貨加權）", "US$M／MW·年", {c: "=((1-od_share)*p_new+od_share*k_spot*he_gb300)" + ("" if c == "C" else "*k_adj") for c in "CDFGHIJ"}, "0.00", "現貨只占 od_share")
    put(TH, M["pm"], f"情境 {s}：混合後每計費 MW 年收入", "US$M／MW·年", {c: f"=({c}{M['old']}*p_old+{c}{M['new']}*{c}{M['pn']})/{c}{R['lag']}" for c in "CDFGHIJ"}, "0.00", "舊約價格全期持平")
    for c in "CDFGHIJ": TH[f"{c}{R['pm']}"].value = f"=IF(p_src=1,{c}{M['pm']},{c}{R['anc']}*k_mix*k_adj)"
    TH[f"E{R['pm']}"].value = f"=E{R['rev']}/(C{R['bill']}*C{R['L']}+D{R['bill']}*D{R['L']})*1000"
    TH.cell(R['pm'], 1).value = "每 MW 年收入（既有機隊實績價與新增產能合約價加權；頁尾有組成）"; TH.cell(R['pm'], 11).value = "In 頁 K2 節；p_src＝0 時改用 v0.6.2 舊法（錨 × k）"
    rr_ += 4
# RPO 第 13–60 個月（2027-12～2031-11）對應的情境 B 平均在役 MW·年：FY2028 下半年＋FY2029–FY2031＋FY2032 上半年
_M, _R = MIX["B"], TR["B"]
TH.cell(rr_ + 1, 1, "RPO 第 13–60 個月（2027-12～2031-11）對應的 MW·年（情境 B；供 In 頁 p_rpo2）").font = BOLD
TH.cell(rr_ + 2, 1, "既有機隊"); TH.cell(rr_ + 2, 2, "MW·年"); TH.cell(rr_ + 2, 3, f"=0.5*F{_M['old']}+G{_M['old']}+H{_M['old']}+I{_M['old']}+0.25*(I{_M['old']}+J{_M['old']})")
TH.cell(rr_ + 3, 1, "新增產能"); TH.cell(rr_ + 3, 2, "MW·年"); TH.cell(rr_ + 3, 3, f"=0.5*(F{_M['new']}+F{_R['add']}/4)+G{_M['new']}+H{_M['new']}+I{_M['new']}+0.25*(I{_M['new']}+J{_M['new']})")
TH.cell(rr_ + 3, 11, "FY2028 下半年平均＝全年平均＋全年新增 ÷ 4；FY2032 上半年平均≈FY2031 與 FY2032 全年平均的中點")
for _k in (2, 3): TH.cell(rr_ + _k, 3).number_format = "#,##0"
dn("my_old", f"Thesis!$C${rr_ + 2}"); dn("my_new", f"Thesis!$C${rr_ + 3}")
# v0.7.1：設備總帳（FY27 下半年＋FY2028）。FY2027 用公司指引為錨，所以 FY2028 要補足「總需求 − 已入帳 − FY27 下半年會付」的差額，不能直接假設 35% 已先付
LG0 = rr_ + 5
TH.cell(LG0, 1, "設備總帳：FY2028 AI 資本支出（v0.7.1；US$B）＝新增設備總額 − 客戶自備 ＋ FY2029 設備先付 − 已入帳未連網 − FY27 下半年資本支出").font = BOLD
hdr(TH, LG0 + 1, ["項目", "單位", "情境 A", "情境 B", "情境 C", "說明"])
LG = {k: LG0 + 2 + i for i, k in enumerate(("h2", "f28", "byo", "nxt", "pre", "cxh2", "raw", "old", "dif", "prev"))}
_c27 = "(nm27_gb300*cx_gb300+(1-nm27_gb300)*cx_vr200)"
for k, lab, note in (("h2", "FY27 下半年新增產能的設備", "新增 MW × IF_CapexIT"),
                     ("f28", "FY2028 新增產能的設備", "新增 MW × IF_CapexIT"),
                     ("byo", "減：客戶自備硬體", "byo_r × 上兩列；不經過 Oracle 的資本支出"),
                     ("nxt", "加：FY2029 新增設備在 FY2028 先付（λ）", "lam × FY2029 新增"),
                     ("pre", "減：FY27Q2 末已入帳、未連網的設備", "In 頁 pre_open"),
                     ("cxh2", "減：FY27 下半年 AI 資本支出", "公司全年指引中點 − 上半年實績 − 非 AI"),
                     ("raw", "FY2028 AI 資本支出（總帳；負值結轉到 FY2029）", "供應商融資不扣：設備和債務都是真的，只是晚付。上半年 4.0 的短期融資已含在公司資本支出內；其餘約 25（含未動用的 15.7 貸款）動用後怎麼入帳，公司沒有說明，所以公司日後報的數字可能比本列低"),
                     ("old", "對照：v0.7.0 舊法", "新增 × (1 − λ) × (1 − byo_r) ＋ λ × 次年"),
                     ("dif", "差額（新 − 舊）", ""),
                     ("prev", "舊法隱含：FY2027 要先付的 FY2028 設備（λ）", "舊法從 FY2028 扣掉、但 FY2027 沒有核對的金額")):
    TH.cell(LG[k], 1, lab); TH.cell(LG[k], 2, "US$B"); TH.cell(LG[k], 6, note)
for j, s in enumerate(SC):
    c = "CDE"[j]; R = TR[s]; aR = R["add"]; cg = R["cxg"]
    f_old, g_old = TH[f"F{cg}"].value[1:], TH[f"G{cg}"].value[1:]
    for k, f_ in (("h2", f"=D{aR}*{_c27}/1000"), ("f28", f"=F{aR}*{cxn['F']}/1000"), ("byo", f"=-byo_r*({c}{LG['h2']}+{c}{LG['f28']})"),
                  ("nxt", f"=G{aR}*lam*{cxn['G']}/1000"), ("pre", "=-pre_open"), ("cxh2", f"=-D{cg}"),
                  ("raw", f"=SUM({c}{LG['h2']}:{c}{LG['cxh2']})"), ("old", "=" + f_old), ("dif", f"=F{cg}-{c}{LG['old']}"), ("prev", f"=F{aR}*lam*{cxn['F']}/1000")):
        TH[f"{c}{LG[k]}"] = f_; TH[f"{c}{LG[k]}"].number_format = "#,##0.0"
    TH[f"F{cg}"] = f"=IF(cx_src=1,MAX(0,{c}{LG['raw']}),{c}{LG['old']})"
    TH[f"G{cg}"] = f"=IF(cx_src=1,MAX(0,{g_old}+MIN(0,{c}{LG['raw']})),{g_old})"
    TH.cell(cg, 1).value = "AI 成長型資本支出（H1＝實績 − 非 AI；FY27＝指引中點 − 非 AI；FY2028＝頁尾設備總帳；其後＝新增 MW × IF_CapexIT，λ 提前付款）"
    TH.cell(cg, 11).value = "FY2027：In 頁 capex_g27（三情境相同）；FY2028：頁尾設備總帳（v0.7.1），已扣客戶自備硬體"
TH.column_dimensions["A"].width = 66; TH.column_dimensions["B"].width = 14
for c in "CDEFGHIJ": TH.column_dimensions[c].width = 12
TH.column_dimensions["K"].width = 70
TH.freeze_panes = "C4"


# =====================================================================================
# Seg：營收分部層
# =====================================================================================
SG = wb.create_sheet("Seg")
SG["A1"] = "Seg — 營收分部層：營收線（公司新聞稿）→ 官方報告分部（10-K 附註 13：Cloud and software、Hardware、Services）→ 合併營收。FY2026 為實績（Q 頁）；FY2027＝H1 實績（Q1＋Q2）＋Q3–Q4 模型（v0.6.0）；延伸到 FY2032"
SG["A2"] = "驅動：OCI AI 算力＝Thesis 頁命題模組；OCI 其他＝成長路徑；SaaS、授權、支援、硬體、服務＝FY2027 為 H1 實績＋去年 Q3–Q4 ×（1＋近四季年增率），其後線性收斂到 In 頁長期年增（三情境相同）。核對列：子列合計＝母列、分部合計＝合併營收"
YH = ["項目", "單位"] + [f"FY{y}" + ("A" if y == 2026 else "") for y in YRS] + ["說明"]
hdr(SG, 3, YH)
r = 4
SG.cell(r, 1, "共同（三情境相同）：OCI 以外的營收線").font = BOLD; r += 1
SGC = {}
OTH = (("saas", "Cloud Applications（SaaS）"), ("lic", "Software license"), ("sup", "Software support"), ("hw", "Hardware"), ("svc", "Services"))
for k, lab in OTH:
    rv, rg = r, r + 1
    SG.cell(rv, 1, lab); SG.cell(rv, 2, "US$B"); SG.cell(rg, 1, f"  {lab} 年增"); SG.cell(rg, 2, "%")
    SG[f"C{rv}"] = f"=a26_{k}"; SG[f"D{rv}"] = f"=q1_{k}+q2_{k}+(a26_{k}-q0_{k}-q0b_{k})*(1+g0_{k})"
    SG[f"D{rg}"] = f"=D{rv}/C{rv}-1"
    for i, y in enumerate(range(2028, 2033), 1):
        c = yc(y); p = yc(y - 1)
        SG[f"{c}{rg}"] = f"=g0_{k}+(gLT_{k}-g0_{k})*{i}/5"
        SG[f"{c}{rv}"] = f"={p}{rv}*(1+{c}{rg})"
    for c in "CDEFGHI":
        SG[f"{c}{rv}"].number_format = "#,##0.000"; SG[f"{c}{rg}"].number_format = "0.0%"
    SG.cell(rv, 10, "FY2027＝H1 實績（Q1＋Q2）＋（FY2026 − FY26Q1 − FY26Q2）×（1＋近四季年增率 Q 頁）；FY2028 起年增率線性收斂到 In 頁 gLT_" + k)
    SGC[k] = rv; r += 2
r += 1
SR = {}
for s in SC:
    SG.cell(r, 1, SCN[s]).font = BOLD; r += 1
    R = {}; T = TR[s]
    def srow(k, lab, vals, fmt="#,##0.000", note=None):
        global r
        R[k] = r; SG.cell(r, 1, lab); SG.cell(r, 2, "US$B" if fmt != "0.0%" else "%")
        for c, v in vals.items():
            SG[f"{c}{r}"] = v; SG[f"{c}{r}"].number_format = fmt
        if note: SG.cell(r, 10, note)
        r += 1
    srow("oci", "Cloud Infrastructure（OCI）", {"C": "=a26_oci", **{yc(y): f"={yc(y)}{r+1}+{yc(y)}{r+2}" for y in FY}}, note="FY2026 實績（不拆 AI／非 AI：公司未揭露）")
    srow("ai", "　OCI AI 算力（命題子列）", {yc(y): f"=Thesis!{tc(y)}{T['rev']}" for y in FY}, note="Thesis 頁命題模組")
    srow("oth", "　OCI 其他（非 AI）（子列）", {yc(y): f"=Thesis!{tc(y)}{T['oth']}" for y in FY})
    for k, lab in OTH:
        srow(k, lab, {c: f"={c}{SGC[k]}" for c in "CDEFGHI"})
    srow("cs", "分部：Cloud and software", {c: f"={c}{R['oci']}+{c}{R['saas']}+{c}{R['lic']}+{c}{R['sup']}" for c in "CDEFGHI"}, note="10-K 官方分部（雲端與軟體）")
    srow("shw", "分部：Hardware", {c: f"={c}{R['hw']}" for c in "CDEFGHI"})
    srow("ssvc", "分部：Services", {c: f"={c}{R['svc']}" for c in "CDEFGHI"})
    srow("tot", "合併營收", {c: f"={c}{R['cs']}+{c}{R['shw']}+{c}{R['ssvc']}" for c in "CDEFGHI"})
    srow("g", "  合併營收年增", {c: f"={c}{R['tot']}/{p}{R['tot']}-1" for c, p in zip("DEFGHI", "CDEFGH")}, "0.0%")
    srow("chk1", "檢查：OCI 子列合計 − OCI（應為 0）", {yc(y): f"={yc(y)}{R['ai']}+{yc(y)}{R['oth']}-{yc(y)}{R['oci']}" for y in FY}, "0.000")
    srow("chk2", "檢查：營收線合計 − 合併營收（應為 0）", {c: f"={c}{R['oci']}+{c}{R['saas']}+{c}{R['lic']}+{c}{R['sup']}+{c}{R['hw']}+{c}{R['svc']}-{c}{R['tot']}" for c in "CDEFGHI"}, "0.000")
    srow("chk3", "檢查：FY2026 合併營收 − 公司揭露（應為 0）", {"C": f"=C{R['tot']}-a26_rev"}, "0.000")
    SR[s] = R; r += 1
SG.column_dimensions["A"].width = 46; SG.column_dimensions["B"].width = 8
for c in "CDEFGHI": SG.column_dimensions[c].width = 12
SG.column_dimensions["J"].width = 80
SG.freeze_panes = "C4"
# Thesis 的 FY2027 非 AI 資本支出需要合併營收：用情境 B 的 D 欄（三情境 FY2027 營收僅 OCI AI 不同 → 改用各自情境）
for s in SC:
    T = TR[s]
    TH[f"E{T['cxg']}"] = f"=capex_g27-nonai_cx*(Seg!D{SR[s]['tot']}-E{T['rev']})"


# =====================================================================================
# PL：分部營收 → 分部利潤 → 合併營業利益 → 淨利 → EPS
# =====================================================================================
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 三情境損益（十億美元；EPS 美元）。分部營收（Seg 頁）→ 分部利潤（Cloud and software＝OCI AI 貢獻〔Thesis 頁，含 AI 折舊與租金〕＋其餘營收 × m_sw；硬體、服務＝營收 × FY2026 利潤率）→ 減未分攤費用＝GAAP 營業利益 → 利息、稅 → 淨利 → EPS（GAAP）"
PL["A2"] = "FY2026 為實績；FY2027＝H1 實績＋Q3–Q4 模型（v0.6.0；Q2 分部利潤待 10-Q：以 m_sw 推估，未分攤費用取殘差，使 H1 營業利益＝實績 6.728＋7.430）。持股評價損益：預測期設 0。EPS 為 GAAP 稀釋口徑（共識 GAAP EPS 對照見 Recon）"
hdr(PL, 3, YH)
r = 4
PL.cell(r, 1, "分部核對（三情境合計絕對差；每年度應為 0）").font = BOLD; r += 1
CHK_SEG = r; PL.cell(r, 1, "檢查：分部合計 − 合併營收"); r += 1
CHK_SUB = r; PL.cell(r, 1, "檢查：子列合計 − 母列（OCI 兩子列；Cloud and software 四營收線）"); r += 1
CHK_SUM = r; PL.cell(r, 1, "檢查：營收線合計 − 合併營收"); r += 2
PR_ = {}
for s in SC:
    PL.cell(r, 1, SCN[s]).font = BOLD; r += 1
    R = {}; T = TR[s]; G = SR[s]
    def prow(k, lab, vals, fmt="#,##0.000", note=None, unit="US$B"):
        global r
        R[k] = r; PL.cell(r, 1, lab); PL.cell(r, 2, unit)
        for c, v in vals.items():
            if v is None: continue
            PL[f"{c}{r}"] = v; PL[f"{c}{r}"].number_format = fmt
        if note: PL.cell(r, 10, note)
        r += 1
    for k, lab in (("oci", "Cloud Infrastructure（OCI）"), ("ai", "　OCI AI 算力（命題子列）"), ("oth", "　OCI 其他（非 AI）（子列）"),
                   ("saas", "Cloud Applications（SaaS）"), ("lic", "Software license"), ("sup", "Software support"), ("hw", "Hardware"), ("svc", "Services")):
        prow(k, lab, {c: (f"=Seg!{c}{G[k]}" if not (k in ("ai", "oth") and c == "C") else None) for c in "CDEFGHI"})
    prow("cs", "分部：Cloud and software", {c: f"={c}{R['oci']}+{c}{R['saas']}+{c}{R['lic']}+{c}{R['sup']}" for c in "CDEFGHI"})
    prow("shw", "分部：Hardware", {c: f"={c}{R['hw']}" for c in "CDEFGHI"})
    prow("ssvc", "分部：Services", {c: f"={c}{R['svc']}" for c in "CDEFGHI"})
    prow("rev", "合併營收", {c: f"=Seg!{c}{G['tot']}" for c in "CDEFGHI"})
    prow("revg", "  合併營收年增", {c: f"={c}{R['rev']}/{p}{R['rev']}-1" for c, p in zip("DEFGHI", "CDEFGH")}, "0.0%", unit="%")
    msw = "(m_sw+m_adj)"
    # v0.6.0：FY2027＝Q1 實績＋Q2 推估（Q2 OCI AI 貢獻＝H1 − Q1 估計；其餘 × m_sw）＋H2 模型
    q2cs = "Q!I16"   # v0.6.1：Q2 分部利潤改用 10-Q 原值（v0.6.0 為 m_sw 推估：((Thesis!C contrib − Q1 貢獻)＋m_sw ×（Q2 營收 − Q2 OCI AI 營收估計）)）
    v = {"C": "=Q!L16", "D": f"=Q!H16+{q2cs}+Thesis!D{T['contrib']}+{msw}*((D{R['cs']}-Q!H11-Q!I11)-Thesis!D{T['rev']})"}
    for y in range(2028, 2033): v[yc(y)] = f"=Thesis!{tc(y)}{T['contrib']}+{msw}*({yc(y)}{R['cs']}-Thesis!{tc(y)}{T['rev']})"
    prow("mcs", "分部利潤：Cloud and software", v, note="OCI AI 貢獻（Thesis，含 AI 折舊與租金）＋（分部營收 − OCI AI 營收）× m_sw")
    prow("mcs_ai", "  其中：OCI AI 貢獻（命題）", {yc(y): f"=Thesis!{tc(y)}{T['contrib']}" for y in FY})
    prow("mhw", "分部利潤：Hardware", {"C": "=Q!L17", "D": f"=Q!H17+m_hw*(D{R['shw']}-Q!H12)", **{yc(y): f"=m_hw*{yc(y)}{R['shw']}" for y in range(2028, 2033)}})
    prow("msvc", "分部利潤：Services", {"C": "=Q!L18", "D": f"=Q!H18+m_svc*(D{R['ssvc']}-Q!H13)", **{yc(y): f"=m_svc*{yc(y)}{R['ssvc']}" for y in range(2028, 2033)}})
    prow("mtot", "分部利潤合計", {c: f"={c}{R['mcs']}+{c}{R['mhw']}+{c}{R['msvc']}" for c in "CDEFGHI"})
    prow("mcsr", "  Cloud and software 分部利潤率", {c: f"={c}{R['mcs']}/{c}{R['cs']}" for c in "CDEFGHI"}, "0.0%", unit="%")
    q2un = "Q!I20"   # v0.6.1：Q2 未分攤費用＝10-Q 分部利潤合計 − 營業利益（v0.6.0 為推估）
    prow("un", "未分攤費用（研發、管理、攤銷、SBC 等）", {"C": "=Q!L20", "D": f"=Q!H20+{q2un}+Q!H20*2*un_rr", **{yc(y): f"={yc(y-1)}{r}*(1+un_g)" for y in range(2028, 2033)}}, note="FY2027＝Q1 實績＋Q2 推估（Q2 分部利潤推估 − Q2 營業利益實績 7.430，殘差）＋Q1 實績 × 2 × un_rr；其後年增 un_g")
    prow("oi", "營業利益（GAAP）", {c: f"={c}{R['mtot']}-{c}{R['un']}" for c in "CDEFGHI"})
    prow("oim", "  營業利益率", {c: f"={c}{R['oi']}/{c}{R['rev']}" for c in "CDEFGHI"}, "0.0%", unit="%")
    prow("ociom", "  OCI AI 營業利益率（命題）", {yc(y): f"=Thesis!{tc(y)}{T['om']}" for y in FY}, "0.0%", unit="%")
    prow("int", "利息費用", {"C": "=Q!L26", **{yc(y): f"=CF!{yc(y)}{{int}}" for y in FY}}, note="CF 頁：既有借款 × r_old＋期初新債 × r_new＋高息債 × 12%")
    prow("ii", "利息收入", {"C": None, **{yc(y): f"=CF!{yc(y)}{{ii}}" for y in FY}}, note="FY2026 含在其他收益（未拆）")
    prow("pti", "稅前利益", {"C": f"=Q!L27/(1-Q!L26*0+0.1262)" if False else None, **{yc(y): f"={yc(y)}{R['oi']}-{yc(y)}{R['int']}+{yc(y)}{R['ii']}" for y in FY}}, note="其他收益與持股評價損益：預測期設 0")
    prow("tax", "所得稅", {yc(y): f"={yc(y)}{R['pti']}*etr" for y in FY})
    prow("ni", "淨利", {"C": "=Q!L27", **{yc(y): f"={yc(y)}{R['pti']}-{yc(y)}{R['tax']}" for y in FY}})
    prow("pref", "特別股股利", {"C": "=Q!L48", "D": "=pref_h1+pref27", "E": "=pref28", "F": "=pref29", "G": "=0", "H": "=0", "I": "=0"}, note="FY27 H1 實績 0.163＋Q3–Q4；2029-01-15 強制轉換")
    prow("nic", "歸屬普通股淨利", {c: f"={c}{R['ni']}-{c}{R['pref']}" for c in "CDEFGHI"})
    prow("sh", "稀釋股數", {"C": "=Q!L49", **{yc(y): f"=CF!{yc(y)}{{shd}}" for y in FY}}, unit="十億股")
    prow("eps", "EPS（GAAP 稀釋）", {"C": "=Q!L50", **{yc(y): f"={yc(y)}{R['nic']}/{yc(y)}{R['sh']}" for y in FY}}, "0.00", unit="US$")
    prow("epsg", "  EPS 年增", {c: f"={c}{R['eps']}/{p}{R['eps']}-1" for c, p in zip("DEFGHI", "CDEFGH")}, "0.0%", unit="%")
    v = {"C": "=Q!L24", "D": f"=Q!H24+Q!I24+Thesis!D{T['dep']}+nonai_dep_q*2+amort*0.5"}
    for y in range(2028, 2033): v[yc(y)] = f"=Thesis!{tc(y)}{T['dep']}+nonai_dep_q*({yc(y)}{R['rev']}-Thesis!{tc(y)}{T['rev']})/((q1_rev+q2_rev-Thesis!C{T['rev']})/2)+amort"
    prow("da", "折舊與攤銷（D&A）", v, note="FY2027＝H1 實績＋H2：AI 折舊（Thesis）＋非 AI 折舊（FY2024 水準每季 0.782；其後隨非 AI 營收相對 H1 季均等比例）＋無形資產攤銷（新聞稿攤銷表）")
    prow("sbc", "股份基礎給付（SBC）", {"C": "=Q!L25", "D": "=sbc_q1+sbc_q2+sbc_q1*2*un_rr", **{yc(y): f"={yc(y-1)}{r}*(1+un_g)" for y in range(2028, 2033)}})
    prow("ebitda", "EBITDA（營業利益＋D&A）", {c: f"={c}{R['oi']}+{c}{R['da']}" for c in "CDEFGHI"})
    prow("aebitda", "調整後 EBITDA（＋SBC；共識與同業口徑）", {c: f"={c}{R['ebitda']}+{c}{R['sbc']}" for c in "CDEFGHI"})
    prow("chk", "檢查：FY2026 營業利益 − 公司揭露 20.606（應為 0）", {"C": f"=C{R['oi']}-Q!L21"}, "0.000")
    PR_[s] = R; r += 1
for c in "CDEFGHI":
    PL[f"{c}{CHK_SEG}"] = "=" + "+".join(f"ABS({c}{PR_[s]['cs']}+{c}{PR_[s]['shw']}+{c}{PR_[s]['ssvc']}-{c}{PR_[s]['rev']})" for s in SC)
    PL[f"{c}{CHK_SUM}"] = "=" + "+".join(f"ABS({c}{PR_[s]['oci']}+{c}{PR_[s]['saas']}+{c}{PR_[s]['lic']}+{c}{PR_[s]['sup']}+{c}{PR_[s]['hw']}+{c}{PR_[s]['svc']}-{c}{PR_[s]['rev']})" for s in SC)
    sub = "+".join(f"ABS({c}{PR_[s]['oci']}+{c}{PR_[s]['saas']}+{c}{PR_[s]['lic']}+{c}{PR_[s]['sup']}-{c}{PR_[s]['cs']})" for s in SC)
    if c != "C":
        sub += "+" + "+".join(f"ABS({c}{PR_[s]['ai']}+{c}{PR_[s]['oth']}-{c}{PR_[s]['oci']})" for s in SC)
    PL[f"{c}{CHK_SUB}"] = "=" + sub
    for x in (CHK_SEG, CHK_SUB, CHK_SUM): PL[f"{c}{x}"].number_format = "0.000"
PL.column_dimensions["A"].width = 48; PL.column_dimensions["B"].width = 8
for c in "CDEFGHI": PL.column_dimensions[c].width = 12
PL.column_dimensions["J"].width = 80
PL.freeze_panes = "C4"


# =====================================================================================
# CF：現金流與融資瀑布（收支模組）
# =====================================================================================
CF = wb.create_sheet("CF")
CF["A1"] = "CF — 現金流與融資瀑布（收支模組）。營運現金＝淨利＋D&A＋SBC＋客戶預付流入 − 預付認列（非現金營收）；資本支出＝AI（Thesis）＋非 AI；自由現金流扣股利後的缺口依序由現金（保留最低 10）→ 投資級債（租賃調整後槓桿 ≤ 4.5×）→ 新股（每年 ≤ 市值 5%）→ 高息債 補足"
CF["A2"] = "FY2027＝H1 實績＋Q3–Q4 模型（瀑布只計 Q3–Q4，起點為 Q2 末〔2026-11-30〕現金；v0.6.0）。2026-11-04 交割的股債增資已含在 11-30 資產負債表的現金、借款與股數，不再另外注入（「已發生增資淨額」列改為 0，ex_pf＝1 時才重複計入，只供拆解）；新票據 10.0 的票息 7.77% 另計利息。利息以期初餘額計（不循環）。租賃負債＝在帳 53.0（Q2 10-Q，已含 Q2 起租部分；v0.6.2）＋FY27Q3 起已起租的未起租租約現值（17 年、5.7%）"
hdr(CF, 3, ["項目", "單位", "情境 A", "情境 B", "情境 C", "說明"])
GATE = 4
CF.cell(GATE, 1, "收支關卡：自由現金流扣股利（五年合計）"); CF.cell(GATE, 2, "US$B")
CF.cell(GATE + 1, 1, "融資需求（五年合計）：新增投資級債"); CF.cell(GATE + 1, 2, "US$B")
CF.cell(GATE + 2, 1, "融資需求（五年合計）：新股"); CF.cell(GATE + 2, 2, "US$B")
CF.cell(GATE + 3, 1, "融資需求（五年合計）：高息債"); CF.cell(GATE + 3, 2, "US$B")
CF.cell(GATE + 4, 1, "調整後槓桿峰值（FY2027–FY2031）"); CF.cell(GATE + 4, 2, "x")
CF.cell(GATE + 5, 1, "是否需要發新股或高息債（五年）"); CF.cell(GATE + 5, 2, "—")
CF.cell(GATE + 6, 1, "累計自由現金流（五年合計）"); CF.cell(GATE + 6, 2, "US$B")
CF.cell(GATE + 7, 1, "檢查：收支關卡＝首年起五年自由現金流扣股利（逐欄加總，應為 0）"); CF.cell(GATE + 7, 2, "US$B")
CF.cell(GATE + 8, 1, "FY2027–FY2030 模型外部融資合計（已發生增資毛額＋瀑布新增投資級債、新股、高息債）"); CF.cell(GATE + 8, 2, "US$B")
CF.cell(GATE + 9, 1, "對照：公司上限（投資人日 2026-10-28，FY2027–FY2030 新增融資 ≤ 20；Interested-party）"); CF.cell(GATE + 9, 2, "US$B")
CF.cell(GATE + 10, 1, "超出公司上限（＞0＝模型需要的融資超過公司承諾；不設成硬限制）"); CF.cell(GATE + 10, 2, "US$B")
CF.cell(GATE + 11, 1, "超出上限的年份（瀑布另需外部融資的年度，FY2027–FY2030）"); CF.cell(GATE + 11, 2, "—")
CF.cell(GATE + 8, 6, "增資以毛額計（新股 86,206,897 × 116＋票據面額 10.0；v0.6.0 起已在 Q2 末資產負債表，本列仍計入以對照公司上限）；公司上限不含既有債到期再融資（模型的到期借款以原利率展延，亦不計入）；Q2 新聞稿：公司稱 FY27–FY30 資金已足")
CF.cell(GATE, 6, "FY2027–FY2031 自由現金流 − 普通股與特別股股利 的合計（負值＝需外部融資；地圖收支關卡讀這一列）")
r = 17
CFH = r
hdr(CF, r, YH); r += 1
CR_ = {}
for s in SC:
    CF.cell(r, 1, SCN[s]).font = BOLD; r += 1
    R = {}; T = TR[s]; P = PR_[s]
    def crow(k, lab, vals, fmt="#,##0.000", note=None, unit="US$B"):
        global r
        R[k] = r; CF.cell(r, 1, lab); CF.cell(r, 2, unit)
        for c, v in vals.items():
            if v is None: continue
            CF[f"{c}{r}"] = v; CF[f"{c}{r}"].number_format = fmt
        if note: CF.cell(r, 10, note)
        r += 1
    rows_spec = ["ni", "da", "sbc", "ppin", "pprec", "nwc", "cfo", "cxai", "cxna", "cx", "fcf", "div", "fcfd", "L", "cash0", "flow", "exf", "need", "ebr", "lease", "cap", "ig", "eq", "hy", "cash1", "igc", "hyc", "debt", "lev", "sh0", "neweq", "sh1", "shd", "int", "ii"]
    base = r
    RR = {k: base + i for i, k in enumerate(rows_spec)}
    R.update(RR)
    def F(k): return RR[k]
    vals = {}
    L = {"D": 0.5, **{yc(y): 1 for y in range(2028, 2033)}}
    # 期間長度
    CF.cell(F("L"), 1, "瀑布期間長度（FY2027 只計 Q3–Q4）"); CF.cell(F("L"), 2, "年")
    for c, v in L.items(): CF[f"{c}{F('L')}"] = v
    crow_ = lambda k, lab, vals, fmt="#,##0.000", note=None, unit="US$B": (CF.cell(F(k), 1, lab), CF.cell(F(k), 2, unit), [setattr(CF[f"{c}{F(k)}"], "value", v) or setattr(CF[f"{c}{F(k)}"], "number_format", fmt) for c, v in vals.items() if v is not None], CF.cell(F(k), 10, note) if note else None)
    crow_("ni", "淨利", {c: f"=PL!{c}{P['ni']}" for c in "CDEFGHI"})
    crow_("da", "折舊與攤銷", {c: f"=PL!{c}{P['da']}" for c in "CDEFGHI"})
    crow_("sbc", "SBC（非現金）", {c: f"=PL!{c}{P['sbc']}" for c in "CDEFGHI"})
    crow_("ppin", "客戶預付流入（AI 資本支出 × 覆蓋比）", {"D": f"=prepay_cov*Thesis!D{T['cx']}", **{yc(y): f"=prepay_cov*Thesis!{tc(y)}{T['cx']}" for y in range(2028, 2033)}}, note="FY2027 只計 Q3–Q4（H1 實績 11.867 已在營運現金流）")
    v = {}
    CC = "DEFGHI"
    for i, c in enumerate(CC):
        e_ = "+".join(f"{x}{F('L')}" for x in CC[: i + 1]); s_ = "+".join(f"{x}{F('L')}" for x in CC[:i]) or "0"
        f_ = f"=prepay_open/prepay_yrs*MAX(0,MIN({e_},prepay_yrs)-MIN({s_},prepay_yrs))"
        for j, x in enumerate(CC[:i]):
            k_ = i - j
            f_ += f"+{x}{F('ppin')}/prepay_yrs*MAX(0,MIN({k_},prepay_yrs)-MIN({k_ - 1},prepay_yrs))"
        v[c] = f_
    crow_("pprec", "預付認列（非現金營收，自營運現金扣除）", v, note="期初餘額（Q2 末 16.459）自 FY27Q3 起、各年新流入自次年起，皆依 prepay_yrs 年直線（一般化）")
    crow_("nwc", "營運資金增加（預付除外；公司整體）", {"D": f"=nwc_r*(PL!D{P['rev']}-D{F('pprec')}/D{F('L')}-PL!C{P['rev']})*D{F('L')}",
                                              **{yc(y): f"=nwc_r*((PL!{yc(y)}{P['rev']}-{yc(y)}{F('pprec')})-(PL!{yc(y-1)}{P['rev']}-{yc(y-1)}{F('pprec')}/{yc(y-1)}{F('L')}))" for y in range(2028, 2033)}},
          note="v0.4.7：nwc_r ×（營收 − 預付認列）的年增量；FY2027 只計 Q3–Q4（× 0.5），H1 實績已在營運現金流")
    crow_("cfo", "營運現金流", {"C": "=Q!L28", "D": f"=cfo_h1+(D{F('ni')}-Q!H27-Q!I27)+(D{F('da')}-Q!H24-Q!I24)+(D{F('sbc')}-sbc_q1-sbc_q2)+D{F('ppin')}-D{F('pprec')}-D{F('nwc')}",
                               **{yc(y): f"={yc(y)}{F('ni')}+{yc(y)}{F('da')}+{yc(y)}{F('sbc')}+{yc(y)}{F('ppin')}-{yc(y)}{F('pprec')}-{yc(y)}{F('nwc')}" for y in range(2028, 2033)}},
         note="FY2027＝H1 實績 29.510＋Q3–Q4（H2 淨利、D&A、SBC 以全年模型 − H1 實績）；v0.4.7 起扣營運資金增加（上一列）")
    crow_("cxai", "資本支出：AI（Thesis）", {yc(y): f"=Thesis!{tc(y)}{T['cx']}" for y in FY})
    crow_("cxna", "資本支出：非 AI", {"D": f"=capex_g27-D{F('cxai')}", **{yc(y): f"=nonai_cx*(PL!{yc(y)}{P['rev']}-Thesis!{tc(y)}{T['rev']})" for y in range(2028, 2033)}})
    crow_("cx", "資本支出合計", {"C": "=Q!L29", **{yc(y): f"={yc(y)}{F('cxai')}+{yc(y)}{F('cxna')}" for y in FY}}, note="FY2027＝公司指引中點 92.5（含 H1 實績 59.324；Q2 新聞稿重申 90–95）")
    crow_("fcf", "自由現金流", {c: f"={c}{F('cfo')}-{c}{F('cx')}" for c in "CDEFGHI"})
    crow_("div", "股利（普通股＋特別股）", {"C": "=Q!L31", "D": f"=div_h1+dps_q*2*(D{F('sh0')}+ex_pf*ex_sh)+pref27", **{yc(y): f"=dps_q*4*{yc(y)}{F('sh0')}+PL!{yc(y)}{P['pref']}" for y in range(2028, 2033)}})
    crow_("fcfd", "自由現金流扣股利", {c: f"={c}{F('fcf')}-{c}{F('div')}" for c in "CDEFGHI"})
    # 瀑布
    crow_("cash0", "期初現金（FY2027＝Q2 末）", {"D": "=cash_q2", **{yc(y): f"={yc(y-1)}{F('cash1')}" for y in range(2028, 2033)}})
    crow_("flow", "融資前現金流（FY2027 只計 Q3–Q4）", {"D": f"=D{F('fcfd')}-(cfo_h1-capex_h1-div_h1)", **{yc(y): f"={yc(y)}{F('fcfd')}" for y in range(2028, 2033)}})
    crow_("exf", "已發生增資淨額（2026-11-04 交割：新股 9.9＋票據 10.0；v0.6.0 起為 0）", {"D": "=ex_pf*(ex_eq_net+ex_nt_net)", **{yc(y): "=0" for y in range(2028, 2033)}}, note="v0.6.0：增資已含在 Q2 末現金 33.884（期初現金列），本列改為 0 以免重複計入（工作單第 3 節第 2 點）；ex_pf＝1 只供拆解")
    crow_("need", "外部融資需求（扣除可動用現金與已發生增資後）", {c: f"=MAX(0,-({c}{F('flow')}+{c}{F('cash0')}+{c}{F('exf')}-min_cash))" for c in "DEFGHI"})
    crow_("ebr", "EBITDA＋租金（槓桿分母）", {c: f"=PL!{c}{P['ebitda']}+Thesis!{tc(int('20'+str(26+'CDEFGHI'.index(c))))}{T['rent']}*0+rent_on" for c in "DEFGHI"}, note="EBITDA 已扣 AI 租金；加回 AI 租金與在帳租金")
    for c in "DEFGHI":
        y = 2026 + "CDEFGHI".index(c)
        CF[f"{c}{F('ebr')}"] = f"=PL!{c}{P['ebitda']}+Thesis!{tc(y)}{T['rent']}+rent_on"
    full = "lease_unc/lease_term"
    frac = {"D": "6/11*0.5", "E": "7/11", "F": "1", "G": "1", "H": "1", "I": "1"}
    for c in "DEFGHI":
        y = 2026 + "CDEFGHI".index(c)
        CF[f"{c}{F('lease')}"] = f"=lease_on+Thesis!{tc(y)}{T['rent']}/(lease_unc/lease_term)*{full}*(1-(1+lease_r)^-lease_term)/lease_r" if False else f"=lease_on+MIN(1,(lease_q0+4*{"DEFGHI".index(c)})/lease_q)*{full}*(1-(1+lease_r)^-lease_term)/lease_r"
        CF[f"{c}{F('lease')}"].number_format = "#,##0.0"
    CF.cell(F("lease"), 1, "租賃負債（在帳＋已起租的未起租租約現值，期末）"); CF.cell(F("lease"), 2, "US$B")
    CF.cell(F("lease"), 10, "期末已起租比例＝MIN(1,(lease_q0＋4 × 年數)÷ lease_q)；在帳部分持平（判斷）")
    crow_("cap", "投資級債可新增額度", {c: f"=MAX(0,lev_max*{c}{F('ebr')}/{c}{F('L')}-{c}{F('lease')}-({'debt_q2' if c == 'D' else chr(ord(c)-1)+str(F('igc'))}+{'0' if c == 'D' else ''}))" for c in "DEFGHI"},
         note="lev_max ×（EBITDA＋租金，年化）− 租賃負債 − 既有借款")
    for c in "DEFGHI":
        prev_debt = "(debt_q2+ex_pf*ex_nt_par)" if c == "D" else f"(debt_q2+ex_pf*ex_nt_par+{chr(ord(c)-1)}{F('igc')})"
        CF[f"{c}{F('cap')}"] = f"=MAX(0,lev_max*{c}{F('ebr')}-{c}{F('lease')}-{prev_debt})"
    crow_("ig", "新增投資級債", {c: f"=MIN({c}{F('need')},{c}{F('cap')})" for c in "DEFGHI"})
    crow_("eq", "新股", {c: f"=MIN({c}{F('need')}-{c}{F('ig')},eq_cap*px*{c}{F('sh0')}*{c}{F('L')})" for c in "DEFGHI"})
    crow_("hy", "高息債", {c: f"={c}{F('need')}-{c}{F('ig')}-{c}{F('eq')}" for c in "DEFGHI"})
    for c, v3 in WF_FREEZE.get(s, {}).items():          # v0.4.4：拆解用（scripts/decomp_v044.py）；成品不設
        for k_, v_ in zip(("ig", "eq", "hy"), v3): CF[f"{c}{F(k_)}"] = v_
    crow_("cash1", "期末現金", {c: f"={c}{F('cash0')}+{c}{F('flow')}+{c}{F('exf')}+{c}{F('ig')}+{c}{F('eq')}+{c}{F('hy')}" for c in "DEFGHI"})
    crow_("igc", "累計新增投資級債（期末）", {"D": f"=D{F('ig')}", **{yc(y): f"={yc(y-1)}{F('igc')}+{yc(y)}{F('ig')}" for y in range(2028, 2033)}})
    crow_("hyc", "累計高息債（期末）", {"D": f"=D{F('hy')}", **{yc(y): f"={yc(y-1)}{F('hyc')}+{yc(y)}{F('hy')}" for y in range(2028, 2033)}})
    crow_("debt", "借款合計（期末；Q2 末帳面已含 2026-11 新票據 10.0）", {c: f"=debt_q2+ex_pf*ex_nt_par+{c}{F('igc')}+{c}{F('hyc')}" for c in "DEFGHI"})
    crow_("lev", "調整後槓桿（借款＋租賃負債）÷（EBITDA＋租金）", {c: f"=({c}{F('debt')}+{c}{F('lease')})/{c}{F('ebr')}" for c in "DEFGHI"}, "0.00", unit="x")
    crow_("sh0", "期初普通股（十億股）", {"D": "=sh_out", **{yc(y): f"={yc(y-1)}{F('sh1')}" for y in range(2028, 2033)}}, unit="十億股")
    crow_("neweq", "新發行股數", {c: f"={c}{F('eq')}/(px*(1-eq_disc))" for c in "DEFGHI"}, unit="十億股")
    crow_("sh1", "期末普通股", {c: f"={c}{F('sh0')}+{c}{F('neweq')}" + ("+ex_pf*ex_sh" if c == "D" else "") + ("+mcps_sh" if c == "F" else "") for c in "DEFGHI"}, unit="十億股", note="期初（sh_out）已含 2026-11-04 新股 0.0862；FY2029 加強制轉換特別股 0.031")
    crow_("shd", "稀釋股數（平均＋選擇權）", {"D": f"=0.5*shd_h1+0.5*((D{F('sh0')}+D{F('sh1')})/2+ex_pf*ex_sh+opt_dil)", **{yc(y): f"=({yc(y)}{F('sh0')}+{yc(y)}{F('sh1')})/2+opt_dil" for y in range(2028, 2033)}}, unit="十億股", note="FY2027＝H1 實績稀釋加權 3.046 與 H2 平均（含選擇權）各半")
    crow_("int", "利息費用", {"D": f"=Q!H26+Q!I26+(r_old*(debt_q2-ex_nt_par)+ex_nt_r*ex_nt_par*(1+ex_pf))*0.5", **{yc(y): f"=r_old*(debt_q2-ex_nt_par)+ex_nt_r*ex_nt_par*(1+ex_pf)+r_new*{yc(y-1)}{F('igc')}+r_junk*{yc(y-1)}{F('hyc')}" for y in range(2028, 2033)}}, note="FY2027＝H1 實績 2.959＋Q3–Q4（既有借款 × r_old＋新票據 10.0 × 7.77%）；瀑布新債以期初餘額計息")
    crow_("ii", "利息收入", {"D": f"=ii_q1+ii_q2+r_cash*(D{F('cash0')}+D{F('exf')})*0.5", **{yc(y): f"=r_cash*{yc(y)}{F('cash0')}" for y in range(2028, 2033)}}, note="FY2027＝H1 實績 0.594（Q1 0.306＋Q2 0.288，Q2 10-Q；v0.6.2）＋Q3–Q4")
    r = base + len(rows_spec)
    CR_[s] = R; r += 1
# 回填 PL 的 CF 參照
for s in SC:
    P = PR_[s]; C_ = CR_[s]
    for k, rk in (("int", "int"), ("ii", "ii"), ("sh", "shd")):
        for y in FY:
            c = yc(y)
            PL[f"{c}{P[k]}"] = f"=CF!{c}{C_[rk]}"
# 收支關卡摘要
for j, s in enumerate(SC):
    c = "CDE"[j]; C_ = CR_[s]
    CF[f"{c}{GATE}"] = f"=SUM(D{C_['fcfd']}:H{C_['fcfd']})"
    CF[f"{c}{GATE+1}"] = f"=SUM(D{C_['ig']}:H{C_['ig']})"
    CF[f"{c}{GATE+2}"] = f"=SUM(D{C_['eq']}:H{C_['eq']})"
    CF[f"{c}{GATE+3}"] = f"=SUM(D{C_['hy']}:H{C_['hy']})"
    CF[f"{c}{GATE+4}"] = f"=MAX(D{C_['lev']}:H{C_['lev']})"
    CF[f"{c}{GATE+5}"] = f'=IF({c}{GATE+2}+{c}{GATE+3}>eq_tol,"需要","不需要")'
    CF[f"{c}{GATE+6}"] = f"=SUM(D{C_['fcf']}:H{C_['fcf']})"
    CF[f"{c}{GATE+7}"] = f"={c}{GATE}-(" + "+".join(f"{x}{C_['fcfd']}" for x in "DEFGH") + ")"
    CF[f"{c}{GATE+8}"] = f"=ex_eq_gross+ex_nt_par+SUM(D{C_['ig']}:G{C_['ig']})+SUM(D{C_['eq']}:G{C_['eq']})+SUM(D{C_['hy']}:G{C_['hy']})"
    CF[f"{c}{GATE+9}"] = "=fin_cap"
    CF[f"{c}{GATE+10}"] = f"=MAX(0,{c}{GATE+8}-{c}{GATE+9})"
    CF[f"{c}{GATE+11}"] = '=IF(' + f"{c}{GATE+10}<=eq_tol,\"未超出\"," + "&".join(f'IF(SUM({x}{C_["ig"]},{x}{C_["eq"]},{x}{C_["hy"]})>eq_tol,"FY{y} ","")' for x, y in zip("DEFG", (2027, 2028, 2029, 2030))) + ")"
    for x in range(GATE, GATE + 11):
        CF[f"{c}{x}"].number_format = "0.00" if x == GATE + 4 else "#,##0.0"
CF.column_dimensions["A"].width = 50; CF.column_dimensions["B"].width = 8
for c in "CDEFGHI": CF.column_dimensions[c].width = 12
CF.column_dimensions["J"].width = 70; CF.column_dimensions["F"].width = 14
CF.freeze_panes = "C4"


# =====================================================================================
# Val：DCF 50%＋分部加總（SOTP）50%
# =====================================================================================
V = wb.create_sheet("Val")
V["A1"] = "Val — 目標價（現價日＋12 個月；日期與期間見第 12、15 列）＝DCF（UFCF、WACC）50%＋分部加總 50%（OCI AI 以 AI 模組自身 DCF 計，同業倍數版列對照；SaaS 與 OCI 非 AI × 軟體同業倍數；授權、支援、硬體、服務 × 成熟軟體倍數）；情境權重 A 25%／B 50%／C 25%（判斷預設，Andy 可改）"
V["A2"] = "評價日 2026-11-30（FY27Q2 資產負債表，Q2 新聞稿；v0.6.0）：現金、借款、股數已含 2026-11-04 交割的股債增資，不再 pro forma；融資租賃、非控制權益、非上市投資改用 Q2 10-Q（v0.6.1／v0.6.2）。SBC 口徑（F2）：DCF 以 GAAP 營業利益計（SBC 視為現金成本、股數不另計稀釋）；分部加總的 EBITDA 加回 SBC（與同業倍數同口徑）。淨借款含融資租賃 10.515（Q2 10-Q；v0.6.2，Q1 為 9.185）；營業租賃不列（UFCF 已扣租金）。永續期：RONIC＝WACC（F5），AI 折舊＝穩態汰換"
hdr(V, 3, ["項目", "單位", "數值", "", "", "說明"])
def vrow(row, lab, unit, val, fmt="#,##0.00", note=None):
    V.cell(row, 1, lab); V.cell(row, 2, unit)
    if val is not None:
        V.cell(row, 3, val).number_format = fmt
    if note: V.cell(row, 6, note)
vrow(4, "現價", "US$", "=px", note='="In 頁 px（"&TEXT(px_date,"yyyy-mm-dd")&" 收盤，Q2 財報公布後；markets/prices/closes_latest.csv，Yahoo Finance 日線；v0.6.0 為 12-14 收盤 98.60〔財報前〕）；v0.5.4–v0.5.6 為 2026-11-20 收盤 101.19、v0.5.3 為 2026-11-13 收盤 125.35"')
vrow(5, "股權成本 ke（CAPM：rf＋β × ERP；β 為 Blume 調整）", "%", "=rf+beta*erp", "0.00%")
vrow(6, "稅後債務成本（約 10 年期）", "%", "=kd*(1-etr)", "0.00%")
vrow(7, "股權市值（現價 × 流通股〔已含 2026-11 新股〕）", "US$B", "=px*(sh_out+ex_pf*ex_sh)", "#,##0.0")
vrow(8, "負債（借款：Q2 末帳面，已含 2026-11 新票據；＋融資租賃）", "US$B", "=debt_q2+ex_pf*ex_nt_par+finlease_q1", "#,##0.0")
vrow(9, "WACC（＋wacc_adj，敏感度用，基準 0）", "%", "=(C7*C5+C8*C6)/(C7+C8)+wacc_adj", "0.00%", "修正一（F4）：Blume β、約 10 年期 kd、負債含融資租賃（強制轉換特別股視為股權）")
vrow(10, "淨借款（借款＋融資租賃＋非控制權益 − 現金 − 非上市投資；FY27Q2 末）", "US$B", "=debt_q2+finlease_q1+nci_q1-cash_q2-inv_nm+ex_pf*(ex_nt_par-ex_eq_net-ex_nt_net)", "#,##0.0", "修正一：含融資租賃（F6）；v0.5.6：扣非上市投資 2.4、加非控制權益 0.424（10-Q 2026-08-31；Gemini G-A01 第 19 批 A01-orcl-01）；v0.6.1 改 Q2 10-Q 2.5、0.478；v0.6.2 融資租賃改 Q2 10-Q 10.515；v0.6.0：借款與現金改用 Q2 新聞稿資產負債表，2026-11 增資已在帳上（不再 pro forma）")
vrow(11, "完全稀釋股數（流通〔已含 2026-11 新股〕＋選擇權＋強制轉換特別股）", "十億股", "=sh_out+ex_pf*ex_sh+opt_dil+mcps_sh", "0.000")
vrow(12, "折現期間：目標價時點距評價日", "年", "=(tp_date-val_date)/365.25", "0.000", "In 頁 val_date → tp_date（評價日＝最近一季資產負債表日）")
vrow(15, "持有期間：目標價時點距現價日", "年", "=(tp_date-px_date)/365.25", "0.000", '="現價日 "&TEXT(px_date,"yyyy-mm-dd")&" → 目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")&"；上檔空間為此期間的報酬，非年化（原則第 10 節第 5 條）"')
vrow(13, "FY2028 年底距目標價時點", "年", "=(fy28_end-tp_date)/365.25", "0.000", "分部加總錨定日 → 目標價時點")
vrow(14, "永續期新投資報酬率 RONIC", "%", "=C9+ronic_adj", "0.00%", "RONIC＝WACC：永續成長不創造價值（F5）；Sens：WACC＋5pt")
for nm, ref in (("ke", "Val!$C$5"), ("wacc", "Val!$C$9"), ("netdebt0", "Val!$C$10"), ("shfd", "Val!$C$11"), ("t_tp", "Val!$C$12"), ("t_28", "Val!$C$13"), ("ronic", "Val!$C$14")):
    dn(nm, ref)
r = 16
V.cell(r, 1, "0.1 DCF（無槓桿自由現金流，WACC；SBC 為現金成本）").font = BOLD; r += 1
hdr(V, r, ["項目", "折現年數 t"] + [f"情境 {s}" for s in SC] + ["說明"]); r += 1
TT = {2027: 0.25, 2028: 1.0, 2029: 2.0, 2030: 3.0, 2031: 4.0, 2032: 5.0}   # v0.6.0：評價日 2026-11-30，FY2027 剩 Q3–Q4（期中 0.25 年）
DC = {}
for y in FY:
    V.cell(r, 1, f"  UFCF FY{y}" + ("（Q3–Q4）" if y == 2027 else "")); V.cell(r, 2, TT[y]).number_format = "0.000"
    for j, s in enumerate(SC):
        P = PR_[s]; T = TR[s]; C_ = CR_[s]; c = yc(y)
        if y == 2027:
            f = f"=(PL!D{P['oi']}-Q!H21-Q!I21)*(1-etr)+(PL!D{P['da']}-Q!H24-Q!I24)-(CF!D{C_['cx']}-capex_h1)+CF!D{C_['ppin']}-CF!D{C_['pprec']}-CF!D{C_['nwc']}"
        else:
            f = f"=PL!{c}{P['oi']}*(1-etr)+PL!{c}{P['da']}-CF!{c}{C_['cx']}+CF!{c}{C_['ppin']}-CF!{c}{C_['pprec']}-CF!{c}{C_['nwc']}"
        V.cell(r, 3 + j, f).number_format = "#,##0.00"
    DC[y] = r; r += 1
V.cell(r, 2, None)
V.cell(r, 1, "  永續期 NOPAT（FY2032 營業利益，AI 折舊改為穩態汰換；稅後）")
for j, s in enumerate(SC):
    P = PR_[s]; T = TR[s]
    V.cell(r, 3 + j, f"=(PL!I{P['oi']}+Thesis!J{T['dep']}-Thesis!J{T['conn']}*cx_vr200/life_ai/1000)*(1-etr)").number_format = "#,##0.00"
V.cell(r, 6, "穩態 AI 折舊＝穩態汰換資本支出＝已連網 MW × VR200 每 MW 資本支出 ÷ 年限（修正一：取代 FY2032 帳面 AI 折舊）"); DC["tvb"] = r; r += 1
V.cell(r, 1, "  永續價值（FY2032 年底，t＝5.5；NOPAT ×(1＋g)×(1 − g ÷ RONIC) ÷ (WACC − g)）"); V.cell(r, 2, 5.5)
for j in range(3):
    cc = get_column_letter(3 + j)
    V.cell(r, 3 + j, f"={cc}{DC['tvb']}*(1+tp_g)*(1-tp_g/ronic)/(wacc-tp_g)").number_format = "#,##0.0"
V.cell(r, 6, "再投資率＝g ÷ RONIC（成長所需資本支出與 g 一致，F5）")
DC["tv"] = r; r += 1
V.cell(r, 1, "企業價值（評價日）")
for j in range(3):
    cc = get_column_letter(3 + j)
    V.cell(r, 3 + j, "=" + "+".join(f"{cc}{DC[y]}/(1+wacc)^$B${DC[y]}" for y in FY) + f"+{cc}{DC['tv']}/(1+wacc)^$B${DC['tv']}").number_format = "#,##0.0"
DC["ev"] = r; r += 1
V.cell(r, 1, "  其中：永續價值現值占比")
for j in range(3):
    cc = get_column_letter(3 + j)
    V.cell(r, 3 + j, f"={cc}{DC['tv']}/(1+wacc)^$B${DC['tv']}/{cc}{DC['ev']}").number_format = "0.0%"
DC["tvsh"] = r; r += 1
V.cell(r, 1, "股權價值（企業價值 − 淨借款〔含融資租賃〕）")
for j in range(3):
    cc = get_column_letter(3 + j)
    V.cell(r, 3 + j, f"={cc}{DC['ev']}-netdebt0").number_format = "#,##0.0"
DC["eqv"] = r; r += 1
V.cell(r, 1, "DCF 每股價值（評價日；小於 0 取 0）")
for j in range(3):
    cc = get_column_letter(3 + j)
    V.cell(r, 3 + j, f"=MAX(0,{cc}{DC['eqv']}/shfd)").number_format = "#,##0.00"
DC["ps"] = r; r += 1
V.cell(r, 1, "DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）")
for j in range(3):
    cc = get_column_letter(3 + j)
    V.cell(r, 3 + j, f"=MAX(0,{cc}{DC['ps']}*(1+ke)^t_tp-dps_q*4*t_tp)").number_format = "#,##0.00"
    V.cell(r, 3 + j).fill = KEY
DC["v12"] = r; r += 2
# SOTP
V.cell(r, 1, "0.2 分部加總（FY2029 EBITDA × 前瞻倍數；OCI AI 以 AI 模組 DCF）").font = BOLD; r += 1
hdr(V, r, ["同業", "代號", "EV（US$B）", "前瞻 EV/EBITDA", "日期", "來源與標記"]); r += 1
V.cell(r, 1, "OCI AI 同業（neocloud）：EV ÷ 2027 年共識 EBITDA（修正一起只作對照列）").font = GREY; r += 1
for nm, tk, ev, eb, dt, src in (("CoreWeave", "CRWV", "ev_crwv", "eb_crwv", PXD, "In 頁 ev_crwv、eb_crwv（MarketScreener，Interested-party）"),
                                ("Nebius", "NBIS", "ev_nbis", "eb_nbis", PXD, "In 頁 ev_nbis、eb_nbis（MarketScreener，Interested-party）")):
    V.cell(r, 1, nm); V.cell(r, 2, tk); V.cell(r, 3, f"={ev}").number_format = "#,##0.0"
    V.cell(r, 4, f"={ev}/{eb}").number_format = "0.00"; V.cell(r, 5, dt); V.cell(r, 6, src); r += 1
OCI_PEERS = (r - 2, r - 1)
V.cell(r, 1, "  第三家（IREN、WhiteFiber）：EBITDA 共識未找到——不符合「至少 3 家」規格；本版 OCI AI 主值改用 DCF，倍數只作對照").font = GREY; r += 1
V.cell(r, 1, "其餘業務同業（軟體）：NTM EV/EBITDA（SBC 加回口徑）").font = GREY
V.cell(r, 7, "原式（倍數 × 收盤比）對照").font = GREY; r += 1      # 外部稽核優化 W3-7（2026-11-23）：換價改分離淨負債後，保留原式結果對照
SW0 = r
for nm, tk, m in (("Microsoft", "MSFT", "=pm_msft"), ("SAP", "SAP", "=pm_sap"), ("Salesforce", "CRM", "=pm_crm"), ("Adobe", "ADBE", "=pm_adbe"), ("ServiceNow", "NOW", "=pm_now")):
    V.cell(r, 1, nm); V.cell(r, 2, tk); c = V.cell(r, 4, m); c.number_format = "0.00"
    V.cell(r, 5, f"{PXD}（換價）"); V.cell(r, 6, f"oracle/data/oracle_facts_20261007.json val.peer.{tk.lower()}（EV ÷ 共識 EBITDA 時間加權，2026-10-07；px1113、px1120 換價至 2026-11-20（{PXS['peers'][tk]['old']}）、px_peers.py 換價至 {PXD}：" + ("已分離淨負債（EV 只有市值部分隨股價變；W3-7）" if PXS['peers'][tk]['separated'] else "倍數 × 收盤比——仍為整體縮放（近似；repo 內無市值，等於假設淨負債隨股價等比例變動）") + f"，2026-10-07 原值 {PXS['peers'][tk]['old1007']}；Derived）；會計口徑："
                                     + ("IFRS 16（租賃費用不在 EBITDA 內）" if tk == "SAP" else "US GAAP（營業租賃費用在 EBITDA 內）"))
    V.cell(r, 7, PXS["peers"][tk]["newScaled"]).number_format = "0.00"; r += 1
SW_PEERS = (SW0, r - 1)
V.cell(r, 1, "  口徑（v0.4.7）：本模型 EV 只含融資租賃、OCI AI EBITDA 為租金後（US GAAP 營業租賃），與 US GAAP 同業一致；中位數恰為 SAP（IFRS 16），換成 US GAAP 口徑時 SAP 倍數會略高，量化：未取得（租賃負債規模未查）").font = GREY; r += 1
for _r in range(4, IN.max_row + 1):
    k_ = IN.cell(_r, 1).value
    if k_ == "mult_oci" and "mult_oci" not in OVR: IN.cell(_r, 5).value = f"=MEDIAN(Val!D{OCI_PEERS[0]}:D{OCI_PEERS[1]})"
r += 1
hdr(V, r, ["項目", "單位"] + [f"情境 {s}" for s in SC] + ["說明"]); r += 1
SO_ = {}
col = lambda s: get_column_letter(3 + SC.index(s))
def vr(k, lab, unit, f, fmt="#,##0.00", note=None):
    global r
    V.cell(r, 1, lab); V.cell(r, 2, unit)
    for j, s in enumerate(SC):
        V.cell(r, 3 + j, f(s)).number_format = fmt
    if note: V.cell(r, 6, note)
    SO_[k] = r; r += 1
vr("e_oci", "FY2029 OCI AI EBITDA（租金後）", "US$B", lambda s: f"=Thesis!G{TR[s]['ebitda']}", note="Thesis 頁")
for k, y in enumerate(range(2029, 2033), 1):
    vr(f"aif{y}", f"  OCI AI 自由現金流 FY{y}（EBITDA − 稅 − AI 資本支出＋預付淨額）", "US$B",
       lambda s, y=y: f"=Thesis!{tc(y)}{TR[s]['ebitda']}-etr*Thesis!{tc(y)}{TR[s]['contrib']}-Thesis!{tc(y)}{TR[s]['cx']}+CF!{yc(y)}{CR_[s]['ppin']}-CF!{yc(y)}{CR_[s]['pprec']}")
vr("ai_tv", "  OCI AI 永續價值（FY2032 年底；穩態汰換、RONIC＝WACC）", "US$B",
   lambda s: f"=(Thesis!J{TR[s]['ebitda']}-Thesis!J{TR[s]['conn']}*cx_vr200/life_ai/1000)*(1-etr)*(1+tp_g)*(1-tp_g/ronic)/(wacc-tp_g)", "#,##0.0")
vr("ev_oci", "OCI AI 企業價值（AI 模組 DCF，FY2028 年底；主值）", "US$B",
   lambda s: "=IF(ai_floor=1,MAX(0,§),§)".replace("§", "+".join(f"{col(s)}{SO_[f'aif{y}']}/(1+wacc)^{k - 0.5}" for k, y in enumerate(range(2029, 2033), 1)) + f"+{col(s)}{SO_['ai_tv']}/(1+wacc)^4"), "#,##0.0",
   note="修正一（F3）：同一 WACC；FY2029–FY2032 期中折現到 FY2028 年底")
vr("ev_ocim", "  對照：OCI AI 企業價值（× neocloud 倍數 mult_oci）", "US$B", lambda s: f"={col(s)}{SO_['e_oci']}*mult_oci*mult_adj", "#,##0.0", note="v0.4 原主值；只作對照")
vr("e_rest", "FY2029 其餘業務調整後 EBITDA（合併調整後 EBITDA − OCI AI；SBC 加回）", "US$B", lambda s: f"=PL!F{PR_[s]['aebitda']}-{col(s)}{SO_['e_oci']}", note="SBC 加回（與同業倍數同口徑，F2）")
vr("mg", "  成長型利潤率（split_mode＝0：m_sw；＝1：由 Q1 分部利潤扣授權＋支援 m_ls 後推得）", "%",
   lambda s: f"=IF(split_mode=1,((m_sw+m_adj)*(Q!H11-{Q1REV})-m_ls*(q1_lic+q1_sup))/(q1_saas+q1_oci-{Q1REV}),m_sw+m_adj)", "0.0%")
vr("ml", "  授權＋支援利潤率（split_mode＝0：m_sw；＝1：m_ls）", "%", lambda s: "=IF(split_mode=1,m_ls,m_sw+m_adj)", "0.0%")
vr("g_sh", "  其中成長型（SaaS＋OCI 非 AI）占比（依分部利潤貢獻分攤）", "%",
   lambda s: f"={col(s)}{SO_['mg']}*(PL!F{PR_[s]['saas']}+PL!F{PR_[s]['oth']})/({col(s)}{SO_['mg']}*(PL!F{PR_[s]['saas']}+PL!F{PR_[s]['oth']})+{col(s)}{SO_['ml']}*(PL!F{PR_[s]['lic']}+PL!F{PR_[s]['sup']})+m_hw*PL!F{PR_[s]['hw']}+m_svc*PL!F{PR_[s]['svc']})", "0.0%")
vr("ev_g", "成長型企業價值（× 軟體同業中位數 mult_sw）", "US$B", lambda s: f"={col(s)}{SO_['e_rest']}*{col(s)}{SO_['g_sh']}*mult_sw*mult_adj", "#,##0.0")
vr("ev_l", "傳統業務企業價值（授權、支援、硬體、服務 × mult_leg）", "US$B", lambda s: f"={col(s)}{SO_['e_rest']}*(1-{col(s)}{SO_['g_sh']})*mult_leg*mult_adj", "#,##0.0", note="修正一：成熟軟體倍數（Salesforce、Adobe 中位數）")
vr("ev", "企業價值（FY2028 年底）", "US$B", lambda s: f"={col(s)}{SO_['ev_oci']}+{col(s)}{SO_['ev_g']}+{col(s)}{SO_['ev_l']}", "#,##0.0")
vr("nd", "淨借款（FY2028 年底：借款＋融資租賃＋非控制權益 − 現金 − 非上市投資）", "US$B", lambda s: f"=CF!E{CR_[s]['debt']}+finlease_q1+nci_q1-CF!E{CR_[s]['cash1']}-inv_nm", "#,##0.0")
vr("sh", "完全稀釋股數（FY2028 年底）", "十億股", lambda s: f"=CF!E{CR_[s]['sh1']}+opt_dil+mcps_sh", "0.000")
vr("ps", "分部加總每股價值（FY2028 年底）", "US$", lambda s: f"=MAX(0,({col(s)}{SO_['ev']}-{col(s)}{SO_['nd']})/{col(s)}{SO_['sh']})")
vr("v12", "分部加總每股價值（折回目標價時點，加回期間股利）", "US$", lambda s: f"=({col(s)}{SO_['ps']}+dps_q*4*t_28)/(1+ke)^t_28", note="FY2028 年底 → 目標價時點（Val 頁 t_28）")
for j in range(3): V.cell(SO_["v12"], 3 + j).fill = KEY
vr("v12m", "  對照：分部加總每股（OCI AI 以同業倍數）", "US$", lambda s: f"=(MAX(0,({col(s)}{SO_['ev']}-{col(s)}{SO_['ev_oci']}+{col(s)}{SO_['ev_ocim']}-{col(s)}{SO_['nd']})/{col(s)}{SO_['sh']})+dps_q*4*t_28)/(1+ke)^t_28")
vr("oci_sh", "OCI AI 占分部加總企業價值", "%", lambda s: f"={col(s)}{SO_['ev_oci']}/{col(s)}{SO_['ev']}", "0.0%")
r += 1
V.cell(r, 1, "0.3 結論").font = BOLD; r += 1
hdr(V, r, ["項目", "單位"] + [f"情境 {s}" for s in SC] + ["說明"]); r += 1
vr("tps", "情境目標價（DCF × w_dcf＋分部加總 ×（1 − w_dcf））", "US$", lambda s: f"=w_dcf*{col(s)}{DC['v12']}+(1-w_dcf)*{col(s)}{SO_['v12']}")
hdr(V, r, ["項目", "單位", "數值", "對照", "對照", "說明"]); r += 1
CON = {}
def cr(k, lab, unit, f, fmt="#,##0.00", note=None, d=None, e=None, fill=False):
    global r
    V.cell(r, 1, lab); V.cell(r, 2, unit); V.cell(r, 3, f).number_format = fmt
    if d is not None: V.cell(r, 4, d[0]).number_format = d[1]
    if e is not None: V.cell(r, 5, e[0]).number_format = e[1]
    if note: V.cell(r, 6, note)
    if fill:
        for c in range(1, 7): V.cell(r, c).fill = KEY
    CON[k] = r; r += 1
wsum = lambda row: f"=wA*C{row}+wB*D{row}+wC*E{row}"
cr("dcf", "DCF 目標價（情境加權）", "US$", wsum(DC["v12"]))
cr("comp", "Comparable 目標價（市場主流同業法）：分部加總混合版——OCI AI 以 AI 模組 DCF", "US$", wsum(SO_["v12"]), note="不是純同業法（v0.4.7 改名，驗收報告 H3）：OCI AI 以 AI 模組 DCF（neocloud 同業只有 2 家，不符「至少 3 家」）；SaaS 與 OCI 非 AI × 軟體倍數；傳統業務 × 成熟軟體倍數；情境加權。純倍數版見下方「對照」列")
cr("tp", "目標價（DCF 與 Comparable 加權）", "US$", f"=w_dcf*C{r-2}+(1-w_dcf)*C{r-1}", fill=True, note='="DCF 權重 "&TEXT(w_dcf,"0%")&"、分部加總權重 "&TEXT(1-w_dcf,"0%")&"；情境權重 A／B／C "&TEXT(wA,"0%")&"／"&TEXT(wB,"0%")&"／"&TEXT(wC,"0%")')
cr("px", '="現價（"&TEXT(px_date,"yyyy-mm-dd")&" 收盤）"', "US$", "=px", note="v0.7.0：2026-12-23 收盤 117.82；v0.6.2：2026-12-18 收盤 120.46；v0.5.4–v0.5.6：2026-11-20 收盤 101.19；v0.5.3：2026-11-13 收盤 125.35；v0.5.2 以前：2026-11-05 收盤 115.16")
cr("cons", "市場共識目標價", "US$", "=cons_tp", note="S&P（43 家平均，2026-12-17，Q2 財報後；MarketBeat 222.36）；Interested-party")
cr("up", "上檔空間：加權目標價", "%", f"=C{CON['tp']}/px-1", "0.0%", fill=True)
cr("upc", "上檔空間：Comparable 目標價", "%", f"=C{CON['comp']}/px-1", "0.0%")
cr("tier", "上檔空間級距", "—", f'=IF(C{CON["up"]}>0.5,"大於 50%",IF(C{CON["up"]}>0.25,"25%–50%",IF(C{CON["up"]}>=0,"0%–25%",IF(C{CON["up"]}>=-0.25,"0%～−25%",IF(C{CON["up"]}>=-0.5,"−25%～−50%","小於 −50%")))))', "@", note="邊界與投資建議、目標價總表工具（tools/target_summary/build_summary.py）相同（v0.4.7，原則第 10 節第 24 條）")
cr("rec", "投資建議", "—", f'=IF(C{CON["up"]}>0.5,"強力買進",IF(C{CON["up"]}>0.25,"買進",IF(C{CON["up"]}>=-0.25,"中立",IF(C{CON["up"]}>=-0.5,"放空","強力放空"))))', "@", fill=True,
   note="五級固定規則：> +50% 強力買進、+25%～+50%（含 +50%）買進、−25%～+25%（含兩端）中立、−50%～−25%（含 −50%）放空、< −50% 強力放空；邊界與目標價總表工具相同（v0.4.7）")
cr("band", "價格帶（DCF 不如預期～順利）", "US$", f"=E{DC['v12']}", d=(f"=C{DC['v12']}", "#,##0.00"), note="C＝情境 C 的 DCF 價值（悲觀情境價）、D＝情境 A 的 DCF 價值（皆推到 12 個月後）")
cr("bear", "悲觀情境價（情境 C DCF）", "US$", f"=E{DC['v12']}")
cr("dcfvs", "DCF 情境價值推到 12 個月後（A／B／C）", "US$", f"=C{DC['v12']}", d=(f"=D{DC['v12']}", "#,##0.00"), e=(f"=E{DC['v12']}", "#,##0.00"))
cr("gcons", "與市場共識目標價的差距", "%", f"=C{CON['tp']}/cons_tp-1", "0.0%")
cr("tvsh", "DCF 永續價值占比（情境 B）", "%", f"=D{DC['tvsh']}", "0.0%")
cr("compm", "對照：加權目標價（分部加總的 OCI AI 改用同業倍數）", "US$", f"=w_dcf*C{CON['dcf']}+(1-w_dcf)*({wsum(SO_['v12m'])[1:]})", note="v0.4 原口徑；差額＝AI 資本密集度（F3）")
cr("aiw", "分部加總中 OCI AI（AI 模組 DCF）占加權目標價", "%", f"=(1-w_dcf)*(wA*C{SO_['ev_oci']}/C{SO_['sh']}+wB*D{SO_['ev_oci']}/D{SO_['sh']}+wC*E{SO_['ev_oci']}/E{SO_['sh']})/(1+ke)^t_28/C{CON['tp']}", "0.0%",
   note="v0.4.7（驗收報告 H3）：DCF 半邊另含全部 AI 現金流（與其餘業務不可分離），所以 AI 模組 DCF 對目標價的實際影響大於本列；方法權重 50／50 不等於兩個獨立估值")
cr("wchk", "檢查：情境權重合計（應為 1）", "x", "=ROUND(wA+wB+wC,6)", "0.000")
cr("meth", "目標價方法", "—", "DCF（UFCF、WACC、永續 g、RONIC＝WACC）與分部加總（FY2029 EBITDA × 同業前瞻倍數；OCI AI 以 AI 模組 DCF）各半；情境 A／B／C 權重 25／50／25。偏誤方向：OCI 同業只有兩家（不符合至少三家，只作對照）；傳統業務倍數取成熟軟體兩家；永續價值占 DCF 比例高，對 WACC 與 g 敏感（Sens 頁）", "@")
V.column_dimensions["A"].width = 62; V.column_dimensions["B"].width = 12
for c in "CDE": V.column_dimensions[c].width = 14
V.column_dimensions["F"].width = 90
VAL = {"DC": DC, "SO": SO_, "CON": CON, "PEERS": [OCI_PEERS, SW_PEERS]}


# =====================================================================================
# Recon
# =====================================================================================
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 逐分部、逐營收線對照市場共識與公司指引（校準時未使用）；另列 v0.4 vs v0.3.1。共識不分部（只有合併營收、EBITDA、EPS）：分部層的共識「未找到」，OCI 以公司營收路徑對照"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
r = 4
def rec(lab, ref, model, src, note="", fmt="#,##0.00", pct=True):
    global r
    RC.cell(r, 1, lab)
    if ref is not None: RC.cell(r, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        c = 3 + 2 * j
        RC.cell(r, c, model(s)).number_format = fmt
        if ref is not None:
            RC.cell(r, c + 1, f"={get_column_letter(c)}{r}/B{r}-1" if pct else f"={get_column_letter(c)}{r}-B{r}").number_format = "0.0%" if pct else fmt
    RC.cell(r, 9, src); RC.cell(r, 10, note); r += 1
RC.cell(r, 1, "A. 合併（共識）").font = BOLD; r += 1
for y in (2027, 2028, 2029):
    rec(f"合併營收 FY{y} vs 共識", f"=cr{y}", lambda s, y=y: f"=PL!{yc(y)}{PR_[s]['rev']}", "MarketScreener（S&P 系）")
for y in (2027, 2028, 2029):
    rec(f"調整後 EBITDA FY{y} vs 共識（非 GAAP 營業利益＋折舊）", f"=ce{y}", lambda s, y=y: f"=PL!{yc(y)}{PR_[s]['aebitda']}", "同上", "模型＝GAAP 營業利益＋D&A＋SBC；共識口徑不含攤銷，略有差異")
for y in (2027, 2028, 2029):
    rec(f"GAAP EPS FY{y} vs 共識", f"=cp{y}", lambda s, y=y: f"=PL!{yc(y)}{PR_[s]['eps']}", "MarketScreener（2026-10-07 值）")
for y in (2027, 2028, 2029):
    rec(f"資本支出 FY{y} vs 共識", f"=cx{y}", lambda s, y=y: f"=CF!{yc(y)}{CR_[s]['cx']}", "MarketScreener（2026-10-07 值）", "模型只建已簽站點（上限 9,017 MW-IT），FY2029 起資本支出低於共識：觀點（見報告第 5 節）")
for y in (2027, 2028, 2029):
    rec(f"自由現金流 FY{y} vs 共識（差距以金額計）", f"=cf{y}", lambda s, y=y: f"=CF!{yc(y)}{CR_[s]['fcf']}", "MarketScreener（2026-10-07 值）", "", pct=False)
rec("FY2027 營收 vs 公司指引下限 90", "=g_rev27", lambda s: f"=PL!D{PR_[s]['rev']}", "Q2 FY27 新聞稿（重申 >90）", "指引為下限")
rec("FY2027 資本支出 vs 公司指引 90–95", "=capex_g27", lambda s: f"=CF!D{CR_[s]['cx']}", "Q2 FY27 新聞稿（重申 90–95）", "本版以指引中點為錨（恆等）；下半年隱含 30.7–35.7（指引 − H1 實績 59.324）")
rec("FY2027 下半年自由現金流 vs 公司說法約 −5（差距以金額計；驗證列，不校準）", -5, lambda s: f"=CF!D{CR_[s]['fcf']}-(cfo_h1-capex_h1)", "Q2 FY27 新聞稿、Reuters 2026-12-14", "公司稱下半年 FCF 約 −5（資本支出提前）；模型＝FY2027 全年 FCF − H1 實績 −29.814", pct=False)
rec("Q3 FY27 營收年增 vs 公司指引 36%–40% 中點（驗證列；模型無單季，用 H2 ÷ 去年 H2 − 1 近似）", 0.38, lambda s: f"=(PL!D{PR_[s]['rev']}-q1_rev-q2_rev)/(a26_rev-q0_rev-q0b_rev)-1", "Q2 FY27 新聞稿", "口徑不同（Q3 單季 vs H2）：只作量級對照", "0.0%", pct=False)
RC.cell(r, 1, "B. 逐分部與營收線（共識未分部：未找到；OCI 對照公司路徑）").font = BOLD; r += 1
for y in (2027, 2028, 2029, 2030):
    rec(f"Cloud Infrastructure（OCI）FY{y} vs 公司 OCI 營收路徑", f"=go{y}", lambda s, y=y: f"=PL!{yc(y)}{PR_[s]['oci']}", "Oracle Q4 FY26 新聞稿（Interested-party）", "公司路徑不作校準")
for lab, k in (("Cloud Applications（SaaS）", "saas"), ("Software license", "lic"), ("Software support", "sup"), ("Hardware", "hw"), ("Services", "svc")):
    rec(f"{lab} FY2027：共識未找到（列模型值）", None, lambda s, k=k: f"=PL!D{PR_[s][k]}", "未找到", "共識不分營收線")
for lab, k in (("分部：Cloud and software", "cs"), ("分部：Hardware", "shw"), ("分部：Services", "ssvc")):
    rec(f"{lab} FY2027：共識未找到（列模型值）", None, lambda s, k=k: f"=PL!D{PR_[s][k]}", "未找到", "共識不分部")
RC.cell(r, 1, "B2. 投資人日（2026-10-28）公司說法：只作驗證列，不反推 k 或每 MW 價格（v0.4.4）").font = BOLD; r += 1
rec("FY2029 自由現金流 vs 公司目標 ≥30（差距以金額計）", "=gi_fcf29", lambda s: f"=CF!F{CR_[s]['fcf']}", "投資人日新聞稿（Interested-party）", "不能直接比：模型只建已簽站點，這是停止擴張後的現金流；公司的目標同時要繼續擴張到 FY2030 營收 225 以上", pct=False)
rec("FY2028 自由現金流（公司：下半年轉正；模型只有年度，差距以金額計）", 0, lambda s: f"=CF!E{CR_[s]['fcf']}", "投資人日新聞稿", "年度為負不必然違背「下半年轉正」", pct=False)
rec("資本支出 FY2029 − FY2028（公司：FY27–FY28 見頂、FY29 下降；負值＝相符）", 0, lambda s: f"=CF!F{CR_[s]['cx']}-CF!E{CR_[s]['cx']}", "投資人日新聞稿", "", pct=False)
rec("FY2029 淨借款 ÷ 調整後 EBITDA vs 公司目標 < 3.5x（差距以倍數計）", "=gi_nd29", lambda s: f"=(CF!F{CR_[s]['debt']}+finlease_q1-CF!F{CR_[s]['cash1']})/PL!F{PR_[s]['aebitda']}", "投資人日新聞稿（Q2 新聞稿重申 FY29 FCF >30、FY30 營收 ≥225）", "模型淨借款含融資租賃、不含營業租賃；調整後 EBITDA 加回 SBC", "0.00", pct=False)
rec("FY2030 合併營收 vs 公司目標 ≥225", "=gi_rev30", lambda s: f"=PL!G{PR_[s]['rev']}", "投資人日新聞稿", "模型只建已簽站點：差距＝命題（見報告）")
RC.cell(r, 1, "B3. Q2 FY27 新聞稿：RPO 與客戶出資（v0.6.0；只作驗證列，不校準）").font = BOLD; r += 1
rec("RPO 淨變動（對照＝Q2 末 − Q1 末 −26）vs 新簽 − 認列（模型欄；差距＝其他，含新規移除）", "=rpo-rpo_q1", lambda s: "=rpo_new-q2_rev", "Q2 新聞稿；Reuters", "RPO 淨變動 −26＝新簽 42 − 認列約 22（以 Q2 營收近似，估計）− 其他（含商務部新規移除）約 46（殘差，Derived）；移除金額公司未揭露 → 不加回（判斷題 J2）", pct=False)
rec("　其中：其他（含新規移除）殘差", None, lambda s: "=rpo_q1+rpo_new-q2_rev-rpo", "Derived", "殘差＝Q1 末 664＋新簽 42 − 認列約 22 − Q2 末 638；含移除、匯率、合約修改等，無法再拆", pct=False)
rec("客戶出資 110（預付 40＋自備硬體 45＋供應商融資 25）÷ 模型 FY27 H2–FY2029 AI 資本支出", "=prepay_cov_hi", lambda s: f"=(fd_pp+fd_hw+fd_vf)/(Thesis!D{TR[s]['cx']}+Thesis!F{TR[s]['cx']}+Thesis!G{TR[s]['cx']})", "Q2 新聞稿（Interested-party）", "對照值＝Sens 的 prepay_cov 高端 37%；若本列高於對照，表示現有 Sens 高端不足以涵蓋公司說法（三項性質不同：只有預付 40 屬模型的預付機制；自備硬體 45 由 byo_r 減少 FY2028 資本支出；供應商融資 25 為類負債）", "0.0%", pct=False)
rec("　只計客戶預付 40 ÷ 同期 AI 資本支出（對照模型 prepay_cov）", "=prepay_cov", lambda s: f"=fd_pp/(Thesis!D{TR[s]['cx']}+Thesis!F{TR[s]['cx']}+Thesis!G{TR[s]['cx']})", "Q2 新聞稿", "與模型客戶出資覆蓋比同口徑", "0.0%", pct=False)
RC.cell(r, 1, "C. 命題檢查（不為對上而調參數）").font = BOLD; r += 1
rec("Q1 FY27 OCI 非 AI 殘差占比 vs v0.3.1 區間上緣 30%", 0.30, lambda s: f"=(q1_oci-{Q1REV})/q1_oci", "v0.3.1 E2", "殘差由 In 頁 ai_shr（CPU 與 GPU 營收中 AI 的占比，Assumed）決定", "0.0%", pct=False)
rec("FY27 H1 OCI 非 AI 殘差占比（v0.6.0 錨點）", 0.30, lambda s: f"=Thesis!C{TR[s]['oth']}/(q1_oci+q2_oci)", "Thesis 頁 C 欄", "H1 OCI 17.425 − 命題 AI 估計；Q2 交付 MW 為 Assumed（mw_q2）", "0.0%", pct=False)
rec("m_sw（Q1 校準）vs FY2024 雲端與軟體分部利潤率", "=Q!B45", lambda s: "=m_sw", "Q 頁", "兩者接近＝Q1 的 OCI AI 貢獻估計合理", "0.0%", pct=False)
rec("FY2029 OCI AI 營收 vs OpenAI 合約年額 60", "=oai_annual", lambda s: f"=Thesis!G{TR[s]['rev']}", "WSJ 轉述（未證實）", "")
rec("FY2029 OCI AI 營業利益率 vs 公司說法：AI 合約毛利率 30–40% 中點", 0.35, lambda s: f"=Thesis!G{TR[s]['om']}", "2025-10 分析師日（Interested-party）", "口徑不同：模型為營業利益率（含折舊、租金）；外部報導毛利率 13.9%（The Information）", "0.0%", pct=False)
rec("FY2029 AI 增量 ROIC vs WACC", "=wacc", lambda s: f"=Thesis!G{TR[s]['roic']}", "Val 頁", "低於 WACC＝AI 擴張摧毀價值", "0.0%", pct=False)
RC.cell(r, 1, "D. v0.4 vs v0.3.1（目標價與主要差異來源）").font = BOLD; r += 1
rec("情境目標價 vs v0.3.1（A 對積極、B 對基準、C 對保守）", None, lambda s: f"=Val!{get_column_letter(3+SC.index(s))}{VAL['SO']['tps']}", "v0.3.1 交接檔", "")
for j, s in enumerate(SC):
    RC.cell(r - 1, 2 + 0, None)
RC.cell(r, 1, "v0.3.1 情境目標價（積極／基準／保守）"); RC.cell(r, 3, "=tp_v031_hi"); RC.cell(r, 5, "=tp_v031"); RC.cell(r, 7, "=tp_v031_lo")
for c in (3, 5, 7): RC.cell(r, c).number_format = "#,##0.00"
RC.cell(r, 10, "v0.3.1：DCF 45%＋分部 EV/EBITDA 55%（OCI 6x、傳統事業 15.02x，錨定 FY29）"); r += 1
RC.cell(r, 1, "差異來源（定性；數字拆解見報告第 6 節）"); RC.cell(r, 10, "(1) 營收結構：SaaS、授權、支援、硬體、服務各自路徑，OCI 拆 AI／非 AI；(2) AI 折舊與租金進分部利潤與 EPS；(3) 評價法：DCF 50%＋分部加總 50%、OCI 倍數改為同業中位數、情境權重 25／50／25；(4) 市場資料：現價 129.13 → 126.06"); r += 1
RC.cell(r, 1, "E. 反解（v0.4.7；scripts/reverse_v047.py 以整本重算求解，只動新增產能價 p_new、其餘基準不變；原則第 10 節第 4 條）").font = BOLD; r += 1
REVR = {}
if REV:
    for k_, lab_, note_ in (("eq_px", "支持現價所需的新增產能合約價 p_new（加權目標價＝現價）", "目標價等於現價的點，不是評等門檻"),
                            ("neutral", "評等在放空與中立之間翻轉的 p_new（上檔空間＝−25%）", "評等真正翻轉的條件（README 失效條件 (1)）")):
        RC.cell(r, 1, lab_); RC.cell(r, 2, "=p_new").number_format = "0.00"; RC.cell(r, 3, REV[k_]).number_format = "0.00"; RC.cell(r, 3).font = BLUE
        RC.cell(r, 4, f"=C{r}/B{r}-1").number_format = "0.0%"; RC.cell(r, 9, f"重算日期 {REV['date']}；B＝現行 p_new、C＝反解值（US$M／MW-IT·年）、D＝需變動幅度"); RC.cell(r, 10, note_)
        REVR[k_] = r; r += 1
else:
    RC.cell(r, 1, "未重算（data/reverse_v047.json 不存在）"); r += 1
RC.column_dimensions["A"].width = 62
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 80


# =====================================================================================
# Sens：建置時以完整模型重算（scripts/sens_v04.py）
# =====================================================================================
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（低／高），以完整模型重算加權目標價與 FY2029 指標（scripts/sens_v04.py 建置時以 LibreOffice 重算整本活頁簿；數值寫入此頁）"
SE["A2"] = "未重算（data/sens_v04.json 不存在）" if SENS is None else f"重算日期 {SENS['date']}；基準加權目標價 {SENS['base']['tp']:.4f}（應等於 Val 頁加權目標價，見下方檢查列）"
hdr(SE, 3, ["輸入", "低／高設定", "低：加權目標價", "低：相對基準", "高：加權目標價", "高：相對基準", "最大絕對變動", "低：FY2029 OCI AI 營業利益率（B）", "高：FY2029 OCI AI 營業利益率（B）", "低：收支關卡（B）", "高：收支關卡（B）", "鍵"])
SENS_ROWS = (4, 4); SENS_GRID = None
if SENS:
    rr = 4
    for case in SENS["cases"]:
        SE.cell(rr, 1, case["label"]); SE.cell(rr, 2, case["setting"])
        SE.cell(rr, 3, case["lo"]["tp"]).number_format = "#,##0.00"; SE.cell(rr, 4, f"=C{rr}/Val!$C${CON['tp']}-1").number_format = "0.0%"
        SE.cell(rr, 5, case["hi"]["tp"]).number_format = "#,##0.00"; SE.cell(rr, 6, f"=E{rr}/Val!$C${CON['tp']}-1").number_format = "0.0%"
        SE.cell(rr, 7, f"=MAX(ABS(D{rr}),ABS(F{rr}))").number_format = "0.0%"
        SE.cell(rr, 8, case["lo"]["om29"]).number_format = "0.0%"; SE.cell(rr, 9, case["hi"]["om29"]).number_format = "0.0%"
        SE.cell(rr, 10, case["lo"]["gate"]).number_format = "#,##0.0"; SE.cell(rr, 11, case["hi"]["gate"]).number_format = "#,##0.0"
        SE.cell(rr, 12, case.get("key") or " ".join(dict.fromkeys(list(case["lo_ovr"]) + list(case["hi_ovr"]))))   # v0.4.2：鍵欄（原則第 9 節）
        for c in (3, 5, 8, 9, 10, 11): SE.cell(rr, c).font = BLUE
        rr += 1
    SENS_ROWS = (4, rr - 1)
    SE.cell(rr + 1, 1, "快照檢查：data/sens_v04.json 的基準加權目標價（建置時重算的快照值）− Val 頁現值（應為 0；不為 0＝Sens 已過期，重跑 scripts/sens_v04.py）"); SE.cell(rr + 1, 3, f"={SENS['base']['tp']}-Val!C{CON['tp']}").number_format = "0.0000"
    SENS_CHK = rr + 1
    if SENS.get("grid"):
        g0 = rr + 5
        SE.cell(g0, 1, "WACC × 永續成長率 g：加權目標價（完整重算；列＝WACC 調整、欄＝g）").font = BOLD
        hdr(SE, g0 + 1, ["WACC 調整", "", "g＝2%", "g＝3%", "g＝4%"])
        for i, w in enumerate((-0.01, 0.0, 0.01)):
            SE.cell(g0 + 2 + i, 1, f"WACC {'−1pt' if w < 0 else ('基準' if w == 0 else '+1pt')}")
            for j, g in enumerate((0.02, 0.03, 0.04)):
                v = [x["tp"] for x in SENS["grid"] if abs(x["wacc_adj"] - w) < 1e-9 and abs(x["tp_g"] - g) < 1e-9][0]
                c = SE.cell(g0 + 2 + i, 3 + j, v); c.number_format = "#,##0.00"; c.font = BLUE
        SENS_GRID = (g0, g0 + 4)
    SE.cell(rr + 3, 1, "說明：tornado 以「低：相對基準」「高：相對基準」兩欄；情境結構（A／B／C）不變，只動一個輸入。容量情境本身的差異見 Val 頁情境目標價。"
                       "v0.4.2 起依個股模型原則第 9 節：In 頁每個有低／高的鍵都有案例（L 欄「鍵」），IF_HoldEcon 四世代同時一案（he_all）；tp_v031（v0.3.1 目標價）只作對照，不進模型。"
                       "mult_oci（OCI AI 同業倍數）不列：修正一起分部加總的 OCI AI 以 AI 模組自身 DCF 計，本倍數只進 Val 對照列，重算變動為 0（v0.4.4 重算 4.81x／7.88x：74.6671／74.6671；scripts/decomp_v044.py）")
SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 40
for c in "CDEFGHIJK": SE.column_dimensions[c].width = 14
SE.column_dimensions["L"].width = 30


# =====================================================================================
# Sources
# =====================================================================================
SO = wb.create_sheet("Sources")
SO["A1"] = "來源（每列：編號、文件、日期、網址、標記）。SEC 網站在建置環境的 shell 被擋（403）：SEC 文件數字取自 v0.1a 事實總帳（oracle/data/oracle_facts_20261007.json，當時直接自 EDGAR 取得）；v0.6.0 的 Q2 新聞稿以 WebFetch 讀 SEC 原文核對（oracle/data/oracle_facts_20261215.json）"; SO["A1"].font = BOLD
hdr(SO, 2, ["編號", "文件", "日期", "網址", "標記"])
srcs = [("Oracle Q2 FY27 財報新聞稿（8-K 附件 99.1；v0.6.0 錨點季；StockTitan 全文轉載同文）", "2026-12-14", "https://www.sec.gov/Archives/edgar/data/1341439/000119312526495937/orcl-ex99_1.htm ；https://www.stocktitan.net/news/ORCL/oracle-announces-strong-q2-results-beating-revenue-guidance-by-6g7trb5eb9z1.html", "Interested-party"),
        ("Reuters：Oracle forecasts third-quarter revenue（AOL 轉載；RPO 移除合約、15%／39% 認列比例、新簽 42）", "2026-12-14", "https://www.aol.com/articles/oracle-forecasts-third-quarter-revenue-210701000.html", "Interested-party"),
        ("Oracle 事實總帳 v0.6.0（Q2 FY27 新聞稿逐項再核、現價兩來源）", "2026-12-15", "oracle/data/oracle_facts_20261215.json", "Interested-party／Verified"),
        ("現價：Motley Fool Stock Market Today 2026-12-14（報價框 98.60，+1.42）；第二來源 HK MoneyClub 2026-12-15（盤後 102.17、+3.62% 反推 98.60）", "2026-12-14", "https://www.fool.com/coverage/stock-market-today/2026/12/14/stock-market-today-dec-14-oracle-s-ai-revenue-surges-146-but-massive-spending-raises-questions/ ；https://www.hkmoneyclub.com/en/2026/12/15/oracle-shares-surge-as-much-as-6-post-market-as-q2-cloud-revenue-grows-80-free-cash-flow-at-negative-24-4-billion/", "Verified"),
        (f"同業收盤（{PXD}；MSFT、SAP、CRM、ADBE、NOW、CRWV、NBIS）：每週換價 Yahoo Finance 日線", PXD, "markets/prices/closes_latest.csv；oracle/px_peers.py → oracle/data/peers_sw_latest.json", "Verified"),
        ("Oracle Q2 FY27 法說逐字稿（公司 IR；Abilene IT 負載、核心運算年增 63%、上半年交付）", "2026-12-14", "https://s23.q4cdn.com/440135859/files/content_files/Oracle_Q2_FY2027_Transcript.pdf", "Interested-party"),
        ("Oracle Q1 FY27 財報簡報（CPU 與 GPU 營收 6.5）", "2026-09-10", "https://s23.q4cdn.com/440135859/files/content_files/Q1-FY27-Oracle-Earnings-Slides.pdf", "Interested-party"),
        ("Oracle RPO 歷史值（SEC XBRL companyfacts）", "2026-12-15", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001341439.json", "Verified"),
        ("Oracle FY2026 10-K（附註 13 分部、經查核財報）", "2026-06-22", "https://www.sec.gov/Archives/edgar/data/1341439/000119312526277521/orcl-20260531.htm", "Verified"),
        ("Oracle FY27 Q1 10-Q（附註 6 租賃、附註 9 分部）", "2026-09-11", "https://www.sec.gov/Archives/edgar/data/1341439/000119312526389274/orcl-20260831.htm", "Interested-party"),
        ("Oracle Q1 FY27 財報新聞稿（8-K 附件 99.1）", "2026-09-10", "https://www.sec.gov/Archives/edgar/data/1341439/000119312526387905/orcl-ex99_1.htm", "Interested-party"),
        ("Oracle Q4 FY26 財報新聞稿（OCI 營收路徑）", "2026-06-10", "https://s23.q4cdn.com/440135859/files/doc_earnings/2026/q4/earnings-result/4q26-pressrelease-final.pdf", "Interested-party"),
        ("Oracle 事實總帳 v0.1a（434 筆，SEC 一手）", "2026-10-07", "oracle/data/oracle_facts_20261007.json", "Verified／Interested-party"),
        ("Oracle 事實總帳 v0.3.1 增補（現價、共識、美債、同業 EV）", "2026-10-22", "oracle/data/oracle_facts_20261022.json", "Verified／Interested-party"),
        ("市場共識（MarketScreener／S&P、LSEG）", "2026-10-22", "oracle/data/consensus_orcl_20261022.json", "Interested-party"),
        ("現價：FinancialContent 歷史股價（2026-11-03 收盤 126.19；11-02 收盤 119.22）", "2026-11-04", "https://www.financialcontent.com/quote/NY%3AORCL/historical", "Verified"),
        ("現價：Yahoo Finance ORCL 日線（2026-11-20 收盤 101.19；closes_20261109_20261120.csv；v0.5.3 為 2026-11-13 收盤 125.35；v0.5.2 以前 2026-11-05 收盤 115.16）", "2026-11-21", "https://query1.finance.yahoo.com/v8/finance/chart/ORCL?range=5d&interval=1d", "Verified"),
        ("現價第二來源：CNBC 2026-11-05 盤勢（Oracle 跌近 7%）", "2026-11-05", "https://www.cnbc.com/2026/11/04/stock-market-today-live-updates.html", "Verified"),
        ("v0.4.3 現價：stockanalysis.com 歷史股價（2026-10-26 收盤 126.06；10-30 收盤 130.67 兩站相同）", "2026-10-27", "https://stockanalysis.com/stocks/orcl/history/", "Verified"),
        ("Oracle 新聞稿：Oracle Announces Pricing of $20 Billion of Common Stock and Senior Notes（股 86,206,897 × $116；票據五檔 10.0；11-04 交割）", "2026-11-02", "https://www.prnewswire.com/news-releases/oracle-announces-pricing-of-20-billion-of-common-stock-and-senior-notes-302927244.html", "Verified"),
        ("Oracle 投資人日新聞稿：Oracle Investor Day 2026: Accelerating Value Creation（FY27–FY30 新增融資上限 20、FY29 自由現金流 ≥30）", "2026-10-28", "https://investor.oracle.com/investor-news/news-details/2026/Oracle-Investor-Day-2026-Accelerating-Value-Creation/default.aspx", "Interested-party"),
        ("信評：Moody's 維持 Baa2、展望負向；Fitch 'BBB'、展望穩定（Newsquawk 2026-11-02 轉述）", "2026-11-02", "https://www.newsquawk.com/headlines/moodys-ratings-affirms-oracles-orcl-baa2-rating-on-new-note-offering-outlook-remains-negative ；https://www.newsquawk.com/headlines/fitch-rates-oracles-orcl-senior-notes-offering-and-affirms-its-idr-at-bbb-outlook-stable", "Interested-party"),
        ("現價對照：markets/invest_map/data/prices.csv（2026-10-23 收盤 126.16）", "2026-10-23", "markets/invest_map/data/prices.csv", "Verified"),
        (f"Tokenomics {TKV} 快照（IF_HoldEcon、IF_CapexIT、IF_OpexGW、IF_DeprLifeIT）", TKS["source"]["extractedAt"], f"oracle/data/tokenomics_snapshot_{TKV}.json（YinchenChang/Tokenomics {TKS['source']['commit'][:7]}，{TKS['source']['file']}；名稱清單同 microsoft/data）", "Derived"),
        ("IREN–Microsoft GB300 五年約 $9.7bn", "2025-11-03", "https://iren.gcs-web.com/news-releases/news-release-details/iren-secures-97bn-ai-cloud-contract-microsoft", "Derived"),
        ("Silicon Data H100 Index", "2026-10-06", "https://www.silicondata.com/products/silicon-index/h100", "Verified"),
        ("Oracle–OpenAI 約 $300bn／4.5 GW（WSJ 轉述）", "2025-09-11", "https://www.theregister.com/2025/09/11/openai_reportedly_on_the_hook/", "Interested-party"),
        ("CoreWeave 共識（MarketScreener）", "2026-09-25", "coreweave/data/consensus_crwv_20260925.json", "Interested-party"),
        ("Nebius 共識（MarketScreener）", "2026-10-07", "nebius/data/consensus_nbis_20261007.json", "Interested-party"),
        ("v0.3.1 舊引擎參數（company.json）與交接檔", "2026-10-22", "oracle/legacy_v0.3/company.json；oracle/docs/handoff/20261022_Oracle收支模型_交接檔_v0_3_1.md", "—"),
        ("研究筆記：官方營收線、主要客戶（新聞稿、10-K 風險因子）", "2026-10-27", "研究檔（本專案研究代理）", "Interested-party"),
        ("SemiAnalysis", "—", "未使用", "—")]
for i, (a, d, u, t) in enumerate(srcs, 3):
    SO.cell(i, 1, i - 2); SO.cell(i, 2, a); SO.cell(i, 3, d); SO.cell(i, 4, u); SO.cell(i, 5, t)
SO.column_dimensions["B"].width = 70; SO.column_dimensions["C"].width = 12; SO.column_dimensions["D"].width = 110; SO.column_dimensions["E"].width = 22


# =====================================================================================
# README（公式引用數字）
# =====================================================================================
RD = wb.create_sheet("README", 0)
B_ = PR_["B"]; TB = TR["B"]; CB = CR_["B"]
up = f"Val!C{CON['up']}"; tp = f"Val!C{CON['tp']}"
lines = [
    ("Oracle（ORCL）個股模型 v0.5.1（命題＋營收分部架構＋收支模組；v0.5.1 套用 HTML 版面 v1.0〔README 末尾新增展示層與命題回覆，其餘各頁數值同 v0.5.0〕；v0.5.0 新增收支模組六頁，既有頁數值同 v0.4.7；v0.4.7 採用 v0.4.6 驗收報告：kd／r_new 改用 2026-11 新債定價、非 AI 營運資金、評等邊界統一；v0.4.6 換現價 2026-11-05 收盤 115.16；2026-11-02 股債增資納入〔v0.4.4〕；Tokenomics 快照 v21.10〔v0.4.5，基準數值不變〕、" + TKV + "〔外部稽核優化 W3-5，2026-11-23，基準數值不變〕）　2026-11-10", True),
    ("命題：OCI 已簽約的 backlog（RPO 約 6,380 億美元（FY27Q2 末），約一半來自 OpenAI／Stargate）能否以高於資金成本的報酬轉成營收與現金，同時不把資產負債表撐破。命題模組（已連網 MW × 每 MW 年收入〔既有機隊實績價與 RPO 推得的新增產能價加權〕、延誤、租金、AI 折舊）只驅動 Cloud Infrastructure 營收線的「OCI AI 算力」子列；SaaS、授權、支援、硬體、服務各有自己的成長路徑。", False),
    ("核心問題：FY2029 的 OCI 營收與營業利益率，相對於資本支出與租約的擴張，以及 Oracle 的資金缺口（自由現金流為負）要如何補。", False),
    (f'="投資建議："&Val!C{CON["rec"]}&"（加權目標價 US$"&TEXT({tp},"0.0")&"，現價 US$"&TEXT(px,"0.00")&"〔"&TEXT(px_date,"yyyy-mm-dd")&"〕，上檔空間 "&TEXT({up},"+0.0%;-0.0%")&"）——條件式：在新增產能每計費 MW 年收入 p_new "&TEXT(p_new,"0.00")&"（由公司 RPO 推得）、計費比例 "&TEXT(u_bill,"0%")&"、AI 設備折舊年限 "&TEXT(life_ai,"0")&" 年（Tokenomics）的基準假設下；失效條件見本頁末"', True),
    (f'="重點觀察 1：情境 B 的 FY2029 OCI 營收 "&TEXT(PL!F{B_["oci"]},"0.0")&" 十億美元（其中 AI 算力 "&TEXT(PL!F{B_["ai"]},"0.0")&"），是公司路徑 114 的 "&TEXT(Thesis!D{RPO_ROWS[1]},"0%")&"；OCI AI 營業利益率 "&TEXT(Thesis!G{TB["om"]},"0.0%")&"，AI 增量 ROIC "&TEXT(Thesis!G{TB["roic"]},"0.0%")&"，對照 WACC "&TEXT(wacc,"0.0%")&"。"', False),
    (f'="重點觀察 2：收支關卡（FY2027–FY2031 自由現金流扣股利合計）情境 A／B／C 為 "&TEXT(CF!C{GATE},"0")&"／"&TEXT(CF!D{GATE},"0")&"／"&TEXT(CF!E{GATE},"0")&" 十億美元；情境 B 在 2026-11-04 已交割的股債增資 20（已含在 Q2 末資產負債表）之外，另需新增投資級債 "&TEXT(CF!D{GATE+1},"0")&"、新股 "&TEXT(CF!D{GATE+2},"0")&"、高息債 "&TEXT(CF!D{GATE+3},"0")&"，調整後槓桿峰值 "&TEXT(CF!D{GATE+4},"0.00")&" 倍；FY2027–FY2030 模型外部融資合計 "&TEXT(CF!D{GATE+8},"0.0")&"，對照公司上限 "&TEXT(fin_cap,"0")&"（"&IF(CF!D{GATE+10}>eq_tol,"超出 "&TEXT(CF!D{GATE+10},"0.0"),"未超出")&"）。"', False),
    (f'="重點觀察 3：DCF 情境加權 "&TEXT(Val!C{CON["dcf"]},"0.0")&"、分部加總 "&TEXT(Val!C{CON["comp"]},"0.0")&"（OCI AI 以 AI 模組 DCF 計，只占情境 B 分部企業價值的 "&TEXT(Val!D{SO_["oci_sh"]},"0%")&"）。若 OCI AI 改用 neocloud 同業倍數，加權目標價為 "&TEXT(Val!C{CON["compm"]},"0.0")&"：差額就是 AI 的資本密集度（汰換資本支出幾乎吃掉 EBITDA）；市場共識目標價 "&TEXT(cons_tp,"0")&"，高出本模型 "&TEXT(cons_tp/{tp}-1,"0%")&"。"', False),
    ("", False),
    ("會計年度：FY(t)＝t−1 年 6 月～t 年 5 月。FY2027＝上半年實績（2026-06～11，Q1＋Q2）＋Q3–Q4 模型（v0.6.0；評價日 2026-11-30）；延伸到 FY2032。金額十億美元，MW 為 IT 口徑。Q2 的分部利潤、在建工程、股數（v0.6.1）與租賃、營業租賃費用、利息收入（v0.6.2）已改用 Q2 10-Q；債務逐檔與到期表仍為 Q1 10-Q 口徑。", False),
    ("營收分部層：官方報告分部（10-K 附註 13）＝Cloud and software（雲端與軟體）、Hardware、Services；其下營收線（新聞稿）＝Cloud Infrastructure（OCI）、Cloud Applications（SaaS）、Software license、Software support（以上屬 Cloud and software）、Hardware、Services。命題子列：OCI＝OCI AI 算力（命題模組）＋OCI 其他（非 AI，成長路徑）；子列合計＝母列（PL 頁核對列）。", False),
    ("驅動 → 推導對照（每頁輸入、推導量、因果方向）", True),
    ("Thesis：In 頁 MW 速度、上限、延誤、計費比例、世代組合、每 MW 年收入（K2 節）、Tokenomics 每 MW 成本 → 已連網／計費 MW → OCI AI 營收；營運費用＝在役 MW × IF_OpexGW；租金＝Q2 已起租＋未起租 263B 起租（v0.6.2）；AI 資本支出（FY27＝指引中點、其後新增 MW × IF_CapexIT、汰換依世代年份）→ AI 折舊 → OCI AI 分部利潤貢獻 → ROIC。", False),
    ("Seg：近四季年增率（Q 頁）→ 線性收斂到長期年增（In 頁 G 節）→ SaaS、授權、支援、硬體、服務；OCI＝Thesis 兩子列 → 三分部 → 合併營收。", False),
    ("PL：分部利潤＝OCI AI 貢獻＋其餘雲端與軟體營收 × m_sw（Q1 FY27 校準，對照 FY2024 64.1%；Q2 分部利潤待 10-Q，校準維持 Q1）；硬體、服務 × FY2026 利潤率；− 未分攤費用 → GAAP 營業利益 → 利息（CF 頁）、稅 → 淨利 → EPS。", False),
    ("CF：淨利＋D&A＋SBC＋客戶預付 − 預付認列 → 營運現金；− 資本支出 → 自由現金流；− 股利 → 收支關卡；缺口 → 現金（Q2 末 34.7，已含 2026-11-04 股債增資）→ 投資級債 → 新股 → 高息債（融資瀑布沿用 v0.3.1）→ 股數、淨借款、槓桿；FY2027–FY2030 模型外部融資合計對照公司上限 20（只檢查，不設硬限制）。", False),
    ('="Val：DCF（UFCF、WACC、g "&TEXT(tp_g,"0%")&"）"&TEXT(w_dcf,"0%")&"＋分部加總（OCI AI 以 AI 模組 DCF、SaaS 與 OCI 非 AI × 軟體倍數、傳統業務 × 成熟軟體倍數，FY2029 EBITDA）"&TEXT(1-w_dcf,"0%")&"；情境 "&TEXT(wA,"0%")&"／"&TEXT(wB,"0%")&"／"&TEXT(wC,"0%")&"；五級投資建議。Recon：共識與公司路徑對照、反解；Sens：一次動一個輸入的完整重算。"', False),
    ("", False),
    ("與 v0.3.1 的差異：v0.3.1 是 CRWV 樣板（OCI MW × 每 MW 收入＋傳統事業四線壓成成長率），本版改為官方分部與六條營收線；AI 營運費用由 Tokenomics 正向推導（取代 EBITDAR 率校準）、AI 折舊與租金進分部利潤與 EPS；評價改為 DCF 50%＋分部加總 50%。舊引擎保留在 oracle/legacy_v0.3/。", False),
    ("標記：Verified、Interested-party、Analogy、Assumed、Derived；SemiAnalysis 未使用。SEC 網站在建置環境被擋，SEC 數字取自 v0.1a 事實總帳。", False),
    ("已知限制：(1) OCI 的 AI／非 AI 拆分不存在公開資料，Q1 非 AI 為殘差；(2) 季度分部利潤只有 Q1 FY27 與 FY26Q1；(3) OCI 同業倍數只有兩家；(4) 營運資金以 FY2024–FY2026 公司整體比率簡化建模（v0.4.7；不分 AI／非 AI）；(5) 在帳租賃負債持平、到期借款以原利率展延；(6) 續約價格不建模、舊約價格全期持平（公司稱續約 +20%）。", False),
]
LIFE_ROW = next((SENS_ROWS[0] + i for i, c in enumerate(SENS["cases"]) if c["label"] == "AI 折舊年限"), None) if SENS else None
NEU = f"Recon!C{REVR['neutral']}" if REV else "NA()"; EQP = f"Recon!C{REVR['eq_px']}" if REV else "NA()"
lines += [
    ("", False),
    ("v0.4.7 變更（Oracle v0.4.6 驗收報告採用項；Andy 2026-11-09 確認採用規劃書、J1–J4 照預設）：kd＝2037 年 8.00% 新債、r_new＝五檔加權 7.77%（舊 5.8% 只作對照）；CF 加營運資金增加；Sens 加 λ、營運資金比率、經濟汰換壓力 4 年；評等邊界與目標價總表一致；tp_date＝現價日＋12 個月；Comparable 列標明為分部加總混合版並揭露 AI 模組 DCF 占比。採用規劃書：Drive 03-AI半導體/Claude outputs/20261109_Oracle驗收v0.4.6_採用規劃書.md。", False),
    ("失效條件（可觀察；寫的是評等翻轉的條件）", True),
    (f'="(1) 新增產能合約價：每計費 MW 年收入在 US$"&TEXT({NEU},"0.00")&"m 以上是中立、以下是放空（現行 "&TEXT(p_new,"0.00")&"；媒體報導的 OpenAI 合約換算 "&TEXT(p_oai,"0.00")&"）；達 "&TEXT({EQP},"0.00")&" 時加權目標價等於現價（Recon E 節，整本重算反解）。"', False),
    ("(2) 計費與交付：公司每季揭露的 AI 利用率、OCI 營收連續兩季高於情境 A 路徑（Thesis 頁），表示延誤與計費比例假設過於保守。", False),
    ((f'="(3) 設備壽命：Oracle 10-K 伺服器耐用年限或 Tokenomics IF_DeprLifeIT 上修到 7 年時，加權目標價為 "&TEXT(Sens!E{LIFE_ROW},"0.0")&"（Sens）；反之經濟壽命短於 5 年則偏空更強。"' if LIFE_ROW else "(3) 設備壽命：見 Sens 頁 AI 折舊年限列。"), False),
    ("風險登錄（原則第 10 節第 10、19 條：風險｜是否建模｜理由｜觀察指標）", True),
    ("R1 未起租 US$263bn（FY27Q2 末；Q1 末 288）租約可否撤銷｜未建模｜10-Q 未揭露撤銷條款，沒有輸入；情境 C 容量縮減而租金不縮減＝保守｜10-Q 附註 6 租約條款、站點取消或延後公告", False),
    ("R2 OpenAI 集中（RPO 約一半，二手）｜已建模：情境 C（OpenAI 相關容量實現 60%、延誤 6 個月）｜單一客戶超過一成的事件型風險進情境，不進基準｜OpenAI 融資與付款、Stargate 站點進度", False),
    ("R3 take-or-pay 強度與客戶預付｜部分建模：客戶出資覆蓋比、預付認列年數 Sens｜合約條款未揭露｜10-Q 客戶預付餘額、RPO 12 個月內認列比例", False),
    ("R4 融資管道與信評｜已建模：融資瀑布、投資級槓桿上限、公司 20 上限檢查｜—｜Moody's Baa2 負向展望、新債殖利率與利差", False),
    ("承重 Assumed 驅動的可證偽指標（原則第 10 節第 20 條）：ai_shr、p_new → 每季 CPU 與 GPU 營收、交付 MW 與 RPO 分桶；λ → 10-Q 在建工程 ÷ 次年新增產能資本支出；od_share → 公司揭露的隨需／長約比例；delay_* → 站點併網與供電公告；nwc_r → 10-Q／10-K 現金流量表營運資產負債變動。", False),
]
lines += [
    ("", False),
    ("v0.5.0（2026-11-10，收支型個股樣板；Andy 2026-11-10：Oracle 兼有新雲與傳統業務，作為混合業務公司的樣板，補回 RPO、站點、融資、資金瀑布的逐年模型與反向 DCF）：新增 Fund（來源／用途／缺口／瀑布，全部引用 CF 頁）、RPO（合約排程對模型交付，同口徑）、Sites（具名站點）、Debt（逐檔、到期表、再融資備忘）、Lease（租賃到期表與未起租）、RevDCF（反向 DCF）六頁。只新增工作表：既有各頁數值與 v0.4.7 逐格相同，加權目標價、投資建議不變。到期借款在基準仍假設以原利率展延；Debt 頁列出以 r_new 再融資的增額利息作備忘。", False),
]
# v0.5.2：README 第 1 列版本文字（只改版號與日期；其餘文字不動）
_t0 = lines[0][0]
assert "個股模型 v0.5.1（命題＋營收分部架構＋收支模組；" in _t0 and _t0.endswith("　2026-11-10"), _t0[-40:]
lines[0] = (_t0.replace("個股模型 v0.5.1（命題＋營收分部架構＋收支模組；", "個股模型 v0.7.1（命題＋營收分部架構＋收支模組；v0.7.1 FY2028 AI 資本支出改用設備總帳〔舊法把 FY2028 設備的 35% 當作 FY2027 已付，沒有核對公司指引〕；v0.7.0 每 MW 年收入改用 Oracle 自己的營收與 RPO〔第 13–60 個月兩桶合看；不再借 IREN–Microsoft 合約〕、客戶自備硬體從 FY2028 資本支出扣除、軟體同業未來 12 個月權重隨現價日移動、公司 MW 改視為 IT 口徑、非 AI 資本支出率與現貨占比改用公司自己的數據、現價 2026-12-23 收盤；v0.6.2 Q2 10-Q 租賃、租金與利息收入補入〔未起租 263、FY27Q3 起租；在帳租賃 53.0〕；v0.6.1 Q2 10-Q 補入、現價 2026-12-18 收盤；v0.6.0 FY27 Q2 財報滾入〔結構改版：評價錨點 FY27Q1 → FY27Q2、評價日 2026-11-30；2026-11 增資改由 Q2 資產負債表計入；現價 2026-12-14 收盤〕；v0.5.6 Gemini G-A01 第 19 批〔會改值〕：權益橋加非上市投資 2.4、扣非控制權益 0.424，稀釋股數另一算法並列待 Andy 決定；v0.5.5 外部稽核優化第三波〔會改值〕：軟體同業 EV／EBITDA 換價改為分離淨負債〔W3-7；CRM〕、Tokenomics 快照 v21.10 → v22.0〔W3-5，所讀名稱數值相同〕，現價不變；v0.5.4 只換現價與同業報價為 2026-11-20 收盤〔工作單 px1120〕；v0.5.3 只換為 2026-11-13 收盤〔工作單 px1113〕；v0.5.2 套用 HTML 版面 v1.3 並新增 IS、Coord 兩頁〔既有各頁數值同 v0.5.1〕；", 1)[:-len("2026-11-10")] + "2026-12-25", lines[0][1])
for i, (t, b) in enumerate(lines, 1):
    RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# v0.5.0：收支模組（Fund、RPO、Sites、Debt、Lease、RevDCF）——只新增工作表，不改既有儲存格（oracle/funding_v05.py）
import funding_v05
REV5_F = os.path.join(HERE, "data", "reverse_v05.json")
REV5 = json.load(open(REV5_F, encoding="utf-8")) if (os.path.exists(REV5_F) and not OVR) else None
ST5_F = os.path.join(HERE, "data", "stress_v05.json")
ST5 = json.load(open(ST5_F, encoding="utf-8")) if (os.path.exists(ST5_F) and not OVR) else None
FUND = funding_v05.add_funding_sheets({"wb": wb, "TR": TR, "PR": PR_, "CR": CR_, "SC": SC, "SCN": SCN, "tc": tc, "CON": CON, "REV5": REV5, "STRESS": ST5})
# v0.5.1：HTML 版面 v1.0 的展示層與命題回覆（docs/plan/個股HTML版面規格.md「改寫既有個股時的做法」第 1 步）；全部公式帶數字，附在 README 末尾（既有列號不動）
FS_ = FUND["Fund"]["SUM"]; RRB = FUND["RPO"]["R"]["B"]; RVR = FUND["RevDCF"]["R"]; STR_ = FUND["Fund"]["STRESS"]
_v = lambda k: f"Val!C{CON[k]}"
_om, _roic = f"Thesis!G{TB['om']}", f"Thesis!G{TB['roic']}"
_tr, _ty, _wf, _lev, _exf, _sh = (f"Fund!D{FS_[k]}" for k in ("trough", "tyear", "wf", "lev", "exf", "short"))
_FB = FUND["Fund"]["R"]["B"]; _FH = FUND["Fund"]["hdr"]
_levy = f'INDEX(Fund!$D${_FH}:$I${_FH},MATCH(MAX(Fund!D{_FB["lev"]}:H{_FB["lev"]}),Fund!D{_FB["lev"]}:H{_FB["lev"]},0))'   # 槓桿峰值所在期間
_rev_eq = f"RevDCF!E{RVR['p_new']}" if "p_new" in RVR else None
_rev_neu = f"RevDCF!J{RVR['p_new']}" if "p_new" in RVR else None
_rev_hi = f"RevDCF!H{RVR['p_new']}" if "p_new" in RVR else None
_st6 = ((f"Fund!E{STR_['wf'][0] + 2}", f"Fund!E{STR_['eqhy'][0] + 2}", f"Fund!E{STR_['wf'][0] + 3}", f"Fund!E{STR_['eqhy'][0] + 3}")
        if STR_ else None)   # 延誤 6、9 個月 × 覆蓋比基準（壓力表第 3、4 列，第 2 欄）
show = [
    ("展示層（HTML 版面 v1.0 用；公式帶數字，與上方原列並存）", True),
    ('="OCI 已簽約的 backlog（RPO "&TEXT(rpo,"0")&" 十億美元，約一半來自 OpenAI／Stargate）能否以高於資金成本的報酬轉成營收與現金，同時不把資產負債表撐破。"', False),
    ('="交付：已簽約站點的 AI 容量（上限 "&TEXT(cap_B,"#,##0")&" MW-IT）能否如期上線、計費；情境 B 依 FY27Q1 交付速度每年新增 "&TEXT(pace_B,"#,##0")&" MW、延誤 "&TEXT(delay_B,"0")&" 個月。"', False),
    ('="報酬：每 MW 年收入（既有機隊 "&TEXT(p_old,"0.0")&"、新增產能 "&TEXT(p_new,"0.0")&" 百萬美元，都由公司自己的數據換算）扣掉營運費用、機房租金與設備折舊後，AI 投入資本的報酬能否高於資金成本（WACC "&TEXT(wacc,"0.0%")&"）。"', False),
    ('="資金：AI 擴張期自由現金流為負，缺口能否在不失去投資級（租賃調整後槓桿上限 "&TEXT(lev_max,"0.0")&" 倍）、不大量發新股的前提下補上。"', False),
    (f'="結論是"&{_v("rec")}&"：加權目標價 "&TEXT({_v("tp")},"0.0")&" 美元，比現價 "&TEXT(px,"0.00")&" 美元"&IF({_v("up")}<0,"低 "&TEXT(-{_v("up")},"0%"),"高 "&TEXT({_v("up")},"0%"))&"；只看同業比較的目標價 "&TEXT({_v("comp")},"0.0")&" 美元，"&IF({_v("comp")}<px,"低於","高於")&"現價。"', False),
    (f'="雲端營收長得快，AI 算力扣掉設備折舊和機房租金後，"&IF({_roic}<wacc,"賺不回","賺得回")&"資金成本：情境 B 的 FY2029 OCI 營收約 "&TEXT(PL!F{B_["oci"]}*10,"#,##0")&" 億美元，其中 AI 算力的營業利益率 "&TEXT({_om},"0.0%")&"，AI 投入資本的報酬 "&TEXT({_roic},"0.0%")&"，"&IF({_roic}<wacc,"低於","高於")&"資金成本 "&TEXT(wacc,"0.0%")&"。"', False),
    (f'="錢夠不夠用：最缺錢的是 "&{_ty}&"，情境 B 若不再融資，"&IF({_tr}<0,"現金會比零還少約 "&TEXT(-{_tr}*10,"#,##0")&" 億美元","現金最低仍有約 "&TEXT({_tr}*10,"#,##0")&" 億美元")&"，比要保留的最低現金 "&TEXT(min_cash*10,"#,##0")&" 億美元"&IF({_sh}>0,"少","多")&"約 "&TEXT(ABS({_sh})*10,"#,##0")&" 億（起點的 Q2 末現金已含 11 月募得的約 200 億美元）"&IF({_wf}>0.05,"；這個缺口由再外部融資約 "&TEXT({_wf}*10,"#,##0")&" 億美元補上","，不需要再籌資（前提是只建已簽站點）")&"。租賃調整後槓桿最高 "&TEXT({_lev},"0.0")&" 倍（出現在 "&{_levy}&"），"&IF({_lev}>lev_max,"超過","未超過")&"維持投資級的上限 "&TEXT(lev_max,"0.0")&" 倍。"', False),
    (('="條件式：在新增產能合約價 "&TEXT(p_new,"0.00")&"（百萬美元／計費 MW·年，由公司 RPO 推得）、計費比例 "&TEXT(u_bill,"0%")&"、AI 設備折舊 "&TEXT(life_ai,"0")&" 年（Tokenomics）的基準假設下成立' + (f'；評等在 "&TEXT({_rev_neu},"0.00")&" 翻轉（以上中立、以下放空；反向 DCF）' if _rev_neu else "") + '"'), False),
    ("命題回覆（HTML 第一章，命題正下方預設摺疊；依模型計算，公式帶數字）", True),
    (f'="交付能否如期？答：情境 B 的 FY2029 OCI 營收 "&TEXT(PL!F{B_["oci"]},"0.0")&" 十億美元（其中 AI 算力 "&TEXT(PL!F{B_["ai"]},"0.0")&"），是公司路徑 "&TEXT(go2029,"0")&" 的 "&TEXT(Thesis!D{RPO_ROWS[1]},"0%")&"。合約排程能否被交付，公開資料無法判定：FY2029 的交付缺口（須由 OCI 認列的排程 − 模型 OCI 營收）在下限口徑為 "&TEXT(RPO!F{RRB["gap"]},"+0.0;-0.0")&"、上限口徑為 "&TEXT(RPO!F{RRB["gaphi"]},"+0.0;-0.0")&" 十億美元，正負號"&IF(SIGN(RPO!F{RRB["gap"]})=SIGN(RPO!F{RRB["gaphi"]}),"相同","不同")&"（公司未揭露 RPO 的業務別；RPO 頁）。"', False),
    ((f'="報酬能否高於資金成本？答："&IF({_roic}<wacc,"不能","能")&"。情境 B 的 FY2029 OCI AI 營業利益率 "&TEXT({_om},"0.0%")&"、AI 增量 ROIC "&TEXT({_roic},"0.0%")&"，對照 WACC "&TEXT(wacc,"0.0%")&"。'
      + (f'反向 DCF：只靠新增產能合約價支持現價，需每計費 MW 每年 "&TEXT({_rev_eq},"0.00")&" 百萬美元（基準 "&TEXT(p_new,"0.00")&"，敏感度上限 "&TEXT({_rev_hi},"0.00")&"）。' if _rev_eq else "") + '"'), False),
    ((f'="資金缺口能否在投資級內補上？答：情境 B "&IF({_lev}>lev_max,"不能完全做到","可以")&"，前提是只建已簽站點、之後不再擴張。不做任何新融資時，現金在 "&{_ty}&" 降到谷底 "&TEXT({_tr},"0.0")&" 十億美元（起點 Q2 末現金已含 2026-11 增資）；瀑布另需 "&TEXT({_wf},"0.0")&"，調整後槓桿峰值 "&TEXT({_lev},"0.00")&" 倍（出現在 "&{_levy}&"，上限 "&TEXT(lev_max,"0.0")&"）。'
      + (f'建設延誤拉長到 6 個月時另需 "&TEXT({_st6[0]},"0.0")&"（其中新股＋高息債 "&TEXT({_st6[1]},"0.0")&"）；拉長到 9 個月時另需 "&TEXT({_st6[2]},"0.0")&"，其中新股＋高息債 "&TEXT({_st6[3]},"0.0")&"：投資級債的額度被槓桿上限用完後，缺口改由新股與高息債補（Fund 頁壓力表）。' if _st6 else "") + '"'), False),
]
r0_ = RD.max_row + 2
for i, (t, b) in enumerate(show):
    RD.cell(r0_ + i, 1, t).font = Font(bold=b)
# v0.5.2：HTML 版面 v1.3 補缺項（IS 頁、Sens 白話標籤、README 展示層列）與 Coord 頁「三層協調」（oracle/v052_post.py；只新增，不改既有格）
import v052_post
assert OVR or (_rev_neu and _rev_eq and _rev_hi), "RevDCF p_new 列不存在"   # px1113：敏感度建置（SENS_OVR）不載反向 DCF 快照，列不存在屬正常
V052 = v052_post.apply(wb, {"HERE": HERE, "TKS": TKS, "TKV": TKV, "GEN": GEN, "GNAME": GNAME, "QR": {"capex": 29, "oci": 4}, "PR": PR_, "TR": TR, "CR": CR_, "CON": CON, "GATE": GATE,
                            "SENS_ROWS": SENS_ROWS, "REV_NEU": _rev_neu, "REV_EQ": _rev_eq, "REV_HI": _rev_hi, "FB_LEV": _FB["lev"], "OCI_SH": f"Val!D{SO_['oci_sh']}",
                            "TPS_A": f"Val!C{SO_['tps']}", "TPS_B": f"Val!D{SO_['tps']}", "TPS_C": f"Val!E{SO_['tps']}"})
order = ["README", "In", "Q", "Thesis", "Seg", "PL", "IS", "CF", "Fund", "RPO", "Sites", "Debt", "Lease", "Val", "RevDCF", "Recon", "Coord", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
wb.save(sys.argv[1])
if os.environ.get("ORCL_ROWMAP"):
    json.dump({"TR": TR, "SR": SR, "PR": PR_, "CR": CR_, "VAL": VAL, "GATE": GATE, "CFH": CFH, "CHK": [CHK_SEG, CHK_SUB, CHK_SUM], "RPO": RPO_ROWS, "SUM": SUM_ROWS, "SENS": SENS_ROWS, "GRID": SENS_GRID, "CAL": CAL, "SGC": SGC, "FUND": FUND, "V052": V052},
              open(os.environ["ORCL_ROWMAP"], "w"), ensure_ascii=False, indent=1)
