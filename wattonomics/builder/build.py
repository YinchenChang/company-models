# Wattonomics（瓦帳；舊名 瓦帳）建檔程式
# 用法：
#   首版（由種子建）：python3 wattonomics/builder/build.py --out build/raw/<YYYYMMDD>_Wattonomics_v0.1.xlsx
#   之後各版（Excel 優先）：python3 wattonomics/builder/build.py --base wattonomics/model/<現行>.xlsx --out <raw.xlsx>
#     2026-12-12 起：In 頁輸入（口徑、標記、來源、說明、各年值或低／基準／高）一律讀輸入表 wattonomics/data/inputs/in.csv；--base 只用來沿用檔名的版本與日期。種子只用於輸入表裡還沒有的鍵。
# 產出後以 LibreOffice headless 重算存檔（見 wattonomics/README.md），重算錯誤須為 0。
# 原則（比照 siliconomics/builder/build.py）：Excel 是唯一事實來源；本程式只產生公式頁與格式，計算一律為 Excel 公式。
import argparse, json, os, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
GL = os.path.dirname(HERE)
ROOT = os.path.dirname(GL)
VERSION = "v0.3.9"
# v0.1.9（工作單 20261102 F4）：Siliconomics R4 橋接 r1 活頁簿（Bridge 頁 b8＝推得淨新增上線 IT GW）；只作並列，首建讀入 In S8，之後以 In 為準
SIL_R4_R1 = os.path.join(ROOT, "siliconomics", "docs", "reports", "r4_bridge",
                         "20261031_R4對帳橋接_Siliconomics側_r1.xlsx")


def _sil_r1_on():
    ws = openpyxl.load_workbook(SIL_R4_R1, data_only=True)["Bridge"]
    hdr_ = {ws.cell(3, c).value: c for c in range(1, 10)}
    row = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "b8")
    assert "淨新增上線" in str(ws.cell(row, 2).value), ws.cell(row, 2).value
    return {str(y): ws.cell(row, hdr_[str(y)]).value for y in (2026, 2027, 2028, 2029)}


SIL_R1_ON = _sil_r1_on()
# 獨立核對 R2：markets/chip_bridge 的分世代 NVIDIA 內容（只作備忘）
# v0.3.6 之後：橋接表成品每次升版都換檔名（v0.2.2→v0.2.3→v0.2.4），且 CI 要求 dist 只有一個 xlsx，
# 因此不再寫死檔名，改取 dist 內唯一的 xlsx（只作備忘；第 44、7 列同義、B–D 值與舊版相同；In 值以 --base 為準）
import glob
_cb = sorted(glob.glob(os.path.join(ROOT, "markets", "chip_bridge", "dist", "*.xlsx")))
assert len(_cb) == 1, f"markets/chip_bridge/dist 內應剛好一個 xlsx，實際 {len(_cb)} 個"
CB_FILE = _cb[0]


def _cb_nvc():
    ws = openpyxl.load_workbook(CB_FILE, data_only=True)["Bridge"]
    assert str(ws["A44"].value).startswith("NVIDIA 合計 ÷ IT capex") and "IT 設備" in str(ws["A7"].value)
    return {c: ws[f"{c}44"].value * ws[f"{c}7"].value for c in "BCD"}


CB_NVC = _cb_nvc()
# v0.2 V1、V1b（工作單 20261104）：承租玩家輸入（首建讀此，之後以 In 為準）
LEASE_IN = [
    ("lease_orcl", "Oracle 承租比例（廠房、土地、電力由房東出資的占比）", 0.8, 1.0, 1.0, "Interested-party（Oracle 管理層）／Analogy", "SRC_GL_335",
     "E#5：Oracle 2025-12-10 法說稱資本支出『not for land, buildings, or power』，以租賃取得（單一管理層來源；E#6 同一發言）；2028 年 T2 九站開發商皆第三方（E#8、E#12–E#14）。低 0.8＝在建工程可能含少量自有建物（Oracle 診斷反證 1）"),
    ("lease_crwv", "CoreWeave 承租比例", 0.75, 0.85, 1.0, "Derived（個股模型）／Assumed 區間", "SRC_GL_336",
     "coreweave/company.json leases.facts.share 0.85（第三方租賃占機房取得比例；CoreWeave 收支模型 v4_12）；DCD 2026：現有逾 1 GW 全部為長約租賃、首座自建站年內上線（高 1.0）；個股模型站點表承租 1,516 MW ÷（承租＋自建 1,916）＝0.79（低端參考 0.75）"),
    ("lease_nbis", "Nebius 承租比例", 0.10, 0.25, 0.30, "Derived（個股模型）／Interested-party（Nebius）", "SRC_GL_336",
     "nebius/company.json leases.facts.share 0.25（第三方租賃占機房取得比例；Nebius 個股模型 v0_5_2）；Nebius 稱逾 75% 已簽電力來自自有基礎設施（convergedigest；低端 0.10）；New Jersey Vineland 為 build-to-suit 承租"),
    ("finl_orcl", "Oracle 承租廠房中融資租賃占比", 0.0, 0.21, 0.40, "Derived／Assumed 區間", "SRC_GL_335",
     "FY27Q1 帳上融資租賃負債 9.185 ÷（營業租賃負債 34.621＋9.185）＝0.21（chat 端 11-04 依 10-Q 數值提供）；2,880 億未起租租約的分類未揭露 → 區間 0–0.40 [Assumed]"),
    ("finl_crwv", "CoreWeave 承租廠房中融資租賃占比", 0.0, 0.0134, 0.10, "Derived／Assumed 區間", "SRC_GL_336",
     "coreweave/company.json finLeaseLiab 0.221 ÷（opLeaseLiab 16.319＋0.221）＝0.013（2026Q2 10-Q）；未來租約分類未揭露 → 高 0.10 [Assumed]"),
    ("finl_nbis", "Nebius 承租廠房中融資租賃占比", 0.0, 0.0, 0.10, "Derived／Assumed 區間", "SRC_GL_336",
     "nebius/company.json finLeaseLiab 0、financePayments 全 0（最新 6-K／20-F 數值，個股模型）；高 0.10 [Assumed]"),
    ("lease_msft", "Microsoft 承租比例（v0.3.5 ⑤；基準 0、只作 Sens）", 0.0, 0.0, 1.0, "Assumed（推不出可信值）", "SRC_GL_347",
     "v0.3.5（Andy 2026-11-15 19:15 照預設）：Microsoft 10-Q（2026-09-30，sec.gov 原文）租賃附註只揭露租賃總額，不揭露廠房中承租的比例：營業租賃負債 27.477、融資租賃負債 70.973、融資租賃資產（成本）89.779、未起租租約 364.6（主要為資料中心，FY2027–2034 起租、租期 1–20 年），租賃標的含資料中心與相關基礎設施、伺服器與網路設備。承租比例推不出可信值 → 基準 0（廠房全在資本支出，＝v0.3.4），高 1.0 只作 Sens（CapexGW s_leasehi）"),
    ("finl_msft", "Microsoft 承租廠房中融資租賃占比（v0.3.5 ⑤）", 0.443, 0.721, 0.844, "Derived（Microsoft 10-Q／10-K 租賃附註）", "SRC_GL_347",
     "基準 0.721＝2026-09-30 融資租賃負債 70.973 ÷（營業 27.477＋融資 70.973）；低 0.443＝FY27Q1 新增使用權資產 融資 5.192 ÷（營業 6.523＋融資 5.192）（2026-07 起新資料中心租約改營業租賃）；高 0.844＝FY2026 全年新增 融資 24.608 ÷（營業 4.555＋融資 24.608）〔FY2026 各季數取自 fourweekmba 轉述，二手、未核原文〕。基準與低值為 sec.gov 10-Q 原文。只在 lease_msft＞0 時有作用"),
    ("lease_term", "融資租賃本金攤還年限（營業現金流加回本金用）", 15, 15, 20, "Assumed", "SRC_GL_335",
     "Oracle 未起租租約 15–19 年（E#10）；本金加回＝累計融資租賃廠房（上線年）÷ 本值（直線法，Assumed；等額付款早期本金較少，直線為上限讀法）"),
]

# v0.3.1 Z2（工作單 20261114）：④ Wattonomics 覆蓋缺口（七家以外買方未入；全市場上線 GW）。首建讀此，之後以 In 為準
# 項目與基準值：2027 時差來源診斷（20261103）橋接表「全市場 GW」欄；低／高＝同表 NV GW 欄低／高 × 該項（全市場 GW ÷ NV GW）（Derived）
# 合計讀法（同診斷「立場推導」與 Siliconomics baseline_bridge In cov4）：低＝只計 (a)；基準＝(a)＋Σ(b)；高＝基準＋殘差（原值高用 (a) 基準、實績下限讀法高用 (a) 高）
G4_IN = [
    ("g4_a_orig", "④(a) 七家 2027 資本支出高於 Y9（原值，算力收支 11-03）", 0, 1.84, 5.55, "Assumed", "SRC_GL_340",
     "2027 時差來源診斷 (a)：NV GW 1.34（0–4.04）→ 全市場 1.84；高 5.55＝4.04 × 1.84 ÷ 1.34（Derived）。證據等級：無（公司 2027 指引與共識屬 Interested-party）；升級觀察點：2026Q4 10-K 與 2027 資本支出指引（2027-01／02）"),
    ("g4_a_w2", "④(a) 七家多花：實績下限讀法（W-2：10-Q 實績外推下限）", 0, 0.06, 0.92, "Derived（10-Q 實績外推）／Assumed 區間", "SRC_GL_341",
     "W-2（算力收支 11-05）：七家 2026 Q1–Q3 10-Q 實績外推的下限 0.06（0–0.92）取代 1.84；CoreWeave 2026Q3 10-Q 未取得（不是 0），Z1 證據到後補。W-2 原檔未入 repo（Siliconomics baseline_bridge In cov4 記其結果）"),
    ("g4_b1", "④(b1) Oracle／Stargate 園區超出 Oracle 資本支出", 0, 0.77, 1.54, "Assumed", "SRC_GL_340",
     "診斷 (b1)：NV GW 0.56（0–1.12）→ 全市場 0.77；高 1.54（Derived 換算）。與 Oracle 資本支出部分重疊（扣重疊讀法另列）；升級觀察點：Oracle FY27Q2 10-Q（2026-12）資本支出與 Stargate 站點上線 MW"),
    ("g4_b2", "④(b2) xAI（模型資本支出以外的宣稱容量）", 0, 0.75, 2.67, "Assumed", "SRC_GL_340",
     "診斷 (b2)：NV GW 0.55（0–1.96）→ 全市場 0.75；高 2.67（Derived 換算）。證據等級：Interested-party 宣稱；升級觀察點：Colossus 2 已上線 MW、電力合約文件"),
    ("g4_b3", "④(b3) 主權 AI", 0, 0.65, 2.71, "Assumed", "SRC_GL_340",
     "診斷 (b3)：NV GW 0.48（0–2.00）→ 全市場 0.65；高 2.71（Derived 換算）。證據等級：無；升級觀察點：已簽電力合約、融資或租約文件（等級 2）"),
    ("g4_b4", "④(b4) 其他新雲與 Anthropic 夥伴", 0, 0.80, 2.00, "Assumed", "SRC_GL_340",
     "診斷 (b4)：NV GW 0.58（0–1.45）→ 全市場 0.80；高 2.00（Derived 換算）。升級觀察點：CoreWeave 2026Q3（11-10）、Nebius 2026Q3（11-12）、IREN Q1 FY27 已簽約容量（Z1）"),
    ("g4_resid", "④ 殘差（只進高端讀法）", None, 3.47, None, "Derived", "SRC_GL_340",
     "診斷「立場推導」：高 8.28＝A 組 4.81＋全部殘差 3.47（全市場 GW；θ 0.5）；殘差可能在 GW、每 GW 內容或 NVIDIA 指引，現有證據無法分配，基準不分配"),
    ("w2gap", "W2 新雲、主權站點清單結束後年增歸零（與 ④ 不重疊部分）", 0, 1.12, 1.95, "Assumed", "SRC_GL_344",
     "算力收支 11-05 回執第 2 節（Siliconomics baseline_bridge In cov2）：2026–2028＝0、2029＝1.12（0–1.95）"),
]
# v0.3.2 W-1：七家以外買方路徑（X1–X7；chat 端補充 1–8）。T2 納入列的 MW＝這些值 × w1_und（Checks E-W1）
W1_IN = [
    ("w1_und", "X2 未揭露客戶中屬七家以外的比例（先扣已公開七家合約，其餘未揭露客戶）", "%", 0.0, 0.5, 1.0, "Assumed",
     "工作單 X2（Andy 10:53 照預設）：未揭露客戶部分基準 50% 屬七家以外，區間 0–100%；改本值須同步改 T2 的 cp_neo_iren27、cp_neo_bp1、cp_w1u_crusoe27–29 的 MW（Checks E-W1 會報不符）；區間以 Compare I 節敏感度列並列"),
    ("w1_it_ratio", "X5 gross 電力 → IT 換算：Galaxy Helios 526 MW IT ÷ 800 MW 毛電力", "比", None, 0.66, None, "Derived",
     "W1#30（核對小誤已更正：Galaxy 官方新聞稿 2026-07-06；133 MW 關鍵 IT、526 MW 關鍵 IT、800 MW gross power）；W1_verify：口徑更正 Crusoe 6 GW／1 GW 原文明寫 gross → 依 X5 換算（Galaxy 0.66）。單一公司比例，視為 Analogy 參照"),
    ("w1_crusoe_gross", "Crusoe 已簽約容量（gross）", "MW", None, 6000, None, "Interested-party",
     "W1#32（核對屬實：Crusoe 2026-09-17 新聞稿：6GW+ of gross contracted capacity、1 GW of gross capacity delivered and operational；公司自揭、口徑 gross）；未分年"),
    ("w1_crusoe_ded", "Crusoe 容量中已公開屬七家的部分（IT）：Abilene OpenAI 824＋Microsoft Abilene 鄰近 672＋Google Goodnight 618", "MW", None, 2114, None, "Derived",
     "補充 1：Abilene 為 OpenAI 站點 → 全額扣除（824＝cp_orcl_abl 618＋206）；X2：已公開七家合約 Microsoft Abilene 鄰近 2 × 336（cp_msft_abl、cp_msft_abl2）、Google Goodnight 103＋103＋412（cp_googl_gn1–3，Crusoe 建、售予 Google）。這些容量在 orcl、msft、googl 營運者路徑內，不重複計入 neo"),
    ("w1_iren_lab", "IREN『Leading Frontier AI Lab』擴約容量（IT；客戶未揭露）", "MW", None, 300, None, "Interested-party",
     "W1_verify 第四節（IREN Q1 FY27 後與未具名 Leading Frontier AI Lab 擴約，0.3 GW IT 的計畫支撐 >4B ARR；客戶是不是七家未揭露，依 X2 處理）"),
    ("w1_bp1", "Hut 8 Beacon Point 容量（IT；承租方未揭露）", "MW", None, 352, None, "Interested-party",
     "A#（I 段部分確認：352 MW-IT 屬實；承租方未揭露；W1 證據表無簽約資料）"),
    ("w1_crwv_q3", "CoreWeave 2026Q3 在役電力（critical IT load；2026 年底下限）", "MW", None, 1700, None, "Verified",
     "r1 第 5 項（chat 端 2026-11-14）：CoreWeave 2026Q3 新聞稿『Added more than 200 MWs of active power to reach over 1.7 GW』，CFO『more than 1.7 gigawatts of critical IT load』（evidence_raw/Z1_earnings_20261114.md A2-1；W1_verify #1 屬實；已獨立核對）。模型 CoreWeave 2026 年底（CapexGW 資本支出路徑）原為 1.498 GW → 依證據至少 1.7 GW：CapexGW crwv 2026 年新增＝MAX（資本支出路徑, 本值 − 2025 年底）；2027 年起沿用資本支出路徑年新增"),
    ("coord_enter", "協調規則 v1.1 緩衝區：由無證據進入有證據的門檻（第二次判定起）", "%", 0.50, 0.55, 0.60, "Assumed",
     "r1 第 7 項（chat 端）：規則 v1.1 C3 第二次判定起 55%／45% 緩衝；退出門檻＝coord_thr 低（45%）"),
    ("coord_buf_on", "協調規則緩衝區開關（1＝套緩衝；0＝回首次判定 coord_thr 50%）", "旗標", None, 1, None, "Derived",
     "r1 第 7 項：v0.3.1 為首次判定（門檻 50%），v0.3.2 為第二次判定，套緩衝"),
    ("prev_ev_w_2026", "上次判定（v0.3.1）Wattonomics 該年是否有證據（1＝是）", "旗標", None, 1, None, "Derived",
     "v0.3.1 WIF_Evidence_2026＝0.887（門檻 50%）→ 有證據；r1 第 7 項"),
    ("prev_ev_w_2027", "上次判定（v0.3.1）Wattonomics 該年是否有證據（1＝是）", "旗標", None, 0, None, "Derived",
     "v0.3.1 WIF_Evidence_2027＝0.494（門檻 50%）→ 無證據；r1 第 7 項"),
    ("prev_ev_w_2028", "上次判定（v0.3.1）Wattonomics 該年是否有證據（1＝是）", "旗標", None, 1, None, "Derived",
     "v0.3.1 WIF_Evidence_2028＝0.535（門檻 50%）→ 有證據；r1 第 7 項"),
    ("prev_ev_w_2029", "上次判定（v0.3.1）Wattonomics 該年是否有證據（1＝是）", "旗標", None, 0, None, "Derived",
     "v0.3.1 WIF_Evidence_2029＝0.202（門檻 50%）→ 無證據；r1 第 7 項"),
    ("prev_ev_w_2030", "上次判定（v0.3.1）Wattonomics 該年是否有證據（1＝是）", "旗標", None, 0, None, "Derived",
     "v0.3.1 WIF_Evidence_2030＝0.218（門檻 50%）→ 無證據；r1 第 7 項"),
    ("prev_ev_s_2026", "上次判定（v0.3.1）Siliconomics 該年是否有證據（1＝是；v0.3.6 起只供 Wattonomics 側自評參考）", "旗標", None, 0, None, "Derived",
     "v0.3.1 csil（In sil_ev）2026＝0.44（< 50%）→ 無證據；r1 第 7 項"),
    ("prev_ev_s_2027", "上次判定（v0.3.1）Siliconomics 該年是否有證據（1＝是）", "旗標", None, 0, None, "Derived",
     "v0.3.1 csil（In sil_ev）2027＝0（< 50%）→ 無證據；r1 第 7 項"),
    ("prev_ev_s_2028", "上次判定（v0.3.1）Siliconomics 該年是否有證據（1＝是）", "旗標", None, 0, None, "Derived",
     "v0.3.1 csil（In sil_ev）2028＝0（< 50%）→ 無證據；r1 第 7 項"),
    ("prev_ev_s_2029", "上次判定（v0.3.1）Siliconomics 該年是否有證據（1＝是）", "旗標", None, 0, None, "Derived",
     "v0.3.1 csil（In sil_ev）2029＝0（< 50%）→ 無證據；r1 第 7 項"),
    ("prev_ev_s_2030", "上次判定（v0.3.1）Siliconomics 該年是否有證據（1＝是）", "旗標", None, 0, None, "Derived",
     "v0.3.1 csil（In sil_ev）2030＝0（< 50%）→ 無證據；r1 第 7 項"),
    ("xc_crwv_oai", "CoreWeave 對 OpenAI 累計承諾合約", "US$B", None, 22.4, None, "Interested-party", "W1#7（核對屬實：11.9B〔2025-03〕＋4B〔2025-05〕＋6.5B〔2025-09-25〕；二手＋既有知識）。X2 交叉檢核用，不入基準"),
    ("xc_crwv_meta", "CoreWeave 對 Meta 合約（14.2B 至 2031＋2026-04 追加約 21B 至 2032）", "US$B", None, 35.2, None, "Interested-party", "W1#8（核對屬實：14.2B〔2025-09-30 8-K〕；21B〔2026-04-09〕）。X2 交叉檢核用，不入基準"),
    ("xc_crwv_bl", "CoreWeave backlog（RPO 加其他承諾）", "US$B", None, 132.5, None, "Verified", "W1#6（核對屬實：IR 約 132.5B）"),
    ("xc_nbis_msft", "Nebius 對 Microsoft 合約（17.4B，最高可到 19.4B）", "US$B", 17.4, 17.4, 19.4, "Interested-party", "W1#16（核對小誤：簽約日 2025-09-08；17.4B 最高 19.4B 屬實；合約沒有寫 300 MW）。X2 交叉檢核用，不入基準"),
    ("xc_nbis_meta", "Nebius 對 Meta 合約（5 年）", "US$B", None, 3.0, None, "Interested-party", "W1#17（核對屬實：Nebius Q3'25 股東信）"),
    ("xc_nbis_rpo", "Nebius RPO", "US$B", None, 38.7, None, "Verified", "W1#15（核對屬實：6-K RPO 38.7B）"),
    ("oem_dell", "Dell FY27（2026-02～2027-01）AI 伺服器營收指引", "US$B", None, 74, None, "Interested-party",
     "W1#58（核對屬實：raised by $14 billion to $74 billion）；OEM 交叉檢核列，不入基準（X1(3)）"),
    ("oem_smci", "Supermicro FY27（2026-07～2027-06）全年營收指引（含非 AI）", "US$B", 72, 77, 82, "Interested-party",
     "W1#61（核對屬實：多家一致 72–82B）；營收含非 AI 伺服器，只作上限交叉檢核"),
    ("oem_hpe", "HPE Q3 FY26 AI 系統營收 × 4（年化）", "US$B", None, 6.4, None, "Derived",
     "W1#63（約 1.6B／季；無法核對，不採為基準、只作交叉檢核）"),
]
# v0.3.1 Z3、Z4：協調狀態與證據比例的輸入（年份與旗標；不入基準）
COORD_IN = [
    ("g4_y0", "④ 起算年（之前＝0）", "年", None, 2027, None, "Derived", "SRC_GL_343", "Siliconomics baseline_bridge：④ 2026＝0、2027–2029＝同值"),
    ("w2_in_den", "W2 是否計入證據比例分母（1＝計入；0＝不計）", "旗標", None, 0, None, "Derived", "SRC_GL_344",
     "r2（chat 端）：2029–2030 X6 已補新雲、主權的 Assumed 年增（含 W2 同一範圍：站點清單結束後新雲、主權年增歸零），再加 w2gap（各 1.12）會重複；預設 0（不計入分母）。W2 基準未入主路徑，無重複入基準；改 1 還原 v0.3.1 分母"),
    ("w2gap_y0", "W2 起算年（之前＝0）", "年", None, 2029, None, "Derived", "SRC_GL_344", "算力收支 11-05 回執：只有 2029 有值"),
    ("gap_carry30", "2030 年 ④ 與 W2 是否延續 2029 值（1＝延續）", "旗標", 0, 1, 1, "Assumed", "SRC_GL_343",
     "工作單要求 WIF_Evidence 輸出到 2030，但 ④、W2 只量到 2029；預設延續（同 2028–29 延續 2027 的做法），0＝2030 不計（待判斷）"),
    ("ev_actyr", "最新已公布資本支出實績年（之前各年＝全年實績；之後＝0）", "年", None, 2026, None, "Derived", "SRC_GL_342",
     "2026Q3 財報季（11 月）：2025 全年已由 10-K 公布；2026 只到 Q1–Q3；2027 起尚無實績（工作單 Z4：尚無實績的年份＝0）"),
    ("coord_thr", "「有證據」門檻（基準 50%；低＝退出 45%、高＝67% 對照）", "%", 0.45, 0.50, 0.67, "Assumed", "SRC_GL_343",
     "協調規則 C3、J2：首次判定以 50% 為界；緩衝區進入 55%／退出 45% 自第二次起適用；67% 只作對照"),
    ("coord_cov_done", "Wattonomics 覆蓋是否已補齊（1＝是）", "旗標", None, 0, None, "Derived", "SRC_GL_343",
     "v0.3.1 未含七家以外買方路徑（v0.3.2 W-1）；協調規則 v1.1：丙與上游有證據的乙須覆蓋已補齊才改基準，未補齊前標「對帳中」"),
] + [(f"sil_ev_{y}", f"（停用 v0.3.6；Compare H3 改讀 sil_bs_ev_{y}）舊 Siliconomics 證據比例 {y}（AI半導體 橋接表 scov）", "%", lo_, b_, hi_, "Assumed", "SRC_GL_343", n_)
     for y, lo_, b_, hi_, n_ in ((2026, 0.44, 0.44, 0.65, "AI半導體 橋接表 In scov_2026：NVIDIA FY2027 Q1＋Q2 資料中心實績 164.2 ÷ 錨點 375.46；高＝FY27Q3（11-19）公布後約 0.65（未公布前不算）；Siliconomics 下一版自量後改讀其快照"),
                                 (2027, 0, 0, 0.10, "AI半導體 橋接表 In scov_2027：無實績；產能是上限不是需求證據"),
                                 (2028, 0, 0, 0, "同上（無實績、無已簽約訂單）"), (2029, 0, 0, 0, "同上"),
                                 (2030, 0, 0, 0, "Siliconomics 只到 2029；2030 視為無證據"))]
# v0.3.1 Z4：七家 2026 已公布資本支出實績（曆年 Q1–Q3；與 In Y9 同口徑：Microsoft、Meta 含融資租賃，Alphabet、Amazon、Oracle、CoreWeave、Nebius 現金）
ACT26 = {
    "msft": (118.1, "FY26Q3 31.9＋FY26Q4 41.0＋FY27Q1 45.2（公司口徑含融資租賃；microsoft/data/microsoft_facts_20261008.json capexFL.fy26q3／q4、FundRaw F#231）＝2026-01–09；Y9 FY2026 145.3 同口徑"),
    "googl": (131.953, "9M2026 PP&E 購置（FundRaw F#240，Q 段核對；Alphabet 融資租賃極小）"),
    "amzn": (172.188, "9M2026 資本支出淨額（FundRaw F#248，Q 段核對）；Y9 為現金淨額口徑（2026 指引約 220）"),
    "meta": (85.824, "9M2026 PP&E 購置＋融資租賃本金（FundRaw F#94，屬實）；Y9 含融資租賃本金口徑"),
    "orcl": (63.627, "FY26Q3 18.635＋FY26Q4 16.493＋FY27Q1 28.499（現金；oracle/data/oracle_facts_20261007.json cf.capex.fy26q3／q4／fy27q1）＝2025-12–2026-08（財年 6–5 月，與曆年 Q1–Q3 差 1 個月）"),
    "crwv": (16.139, "2026H1 公司口徑 CapEx（應計；FundRaw F#148 說明欄；現金 14.117）；個股模型 Y9 為公司口徑。Q1–Q3 見 act26z1_crwv（Z1，待核對）"),
    "nbis": (8.13, "2026H1 Q1 2.473＋Q2 5.657（現金；FundRaw F#162，已改引 6-K）。Q1–Q3 見 act26z1_nbis（Z1，待核對）"),
}
# v0.3.1 Z1：CoreWeave、Nebius 2026Q3 實績（evidence_raw/Z1_earnings_20261114.md B13、B15；待未參與代理核對，z1_act_on＝0 時不採用）
ACT26Z1 = {
    "crwv": (23.558, "Z1 B13（已核對）：現金 PP&E 購置九個月 7,695＋6,422＋9,441＝23,558 US$M（10-Q、XBRL）。採現金口徑：公司口徑（應計）Q1 6.8 屬未核對子項，不入分子；分母 In Y9 為個股模型 CapEx，現金低於應計 → 比例偏低（保守）"),
    "nbis": (15.4307, "Z1 B15（已核對）：現金（PP&E 與無形資產購置）九個月 2,472.9＋5,657.4＋7,300.4＝15,430.7 US$M（6-K Ex.99.1）；2026 指引已上調至約 27（公司口徑未定義）"),
}

DATE = "20261102"
TK_SNAPSHOT = os.path.join(GL, "data", "tokenomics_snapshot_v22.0.json")   # v0.3.6：Tokenomics v22.0（main 79f6b30；本庫讀的 23 個名稱與 v21.10 逐值相同）   # v0.3 Y1：Tokenomics v21.10（master 9e91447）   # v0.2 V8：Tokenomics master 最新 v21.9（tools/tokenomics/import_tokenomics.py 抽取；含 IF_FacilityGW）；Siliconomics 仍用 v21.7
SIL_DIR = os.path.join(ROOT, "siliconomics", "data")
BSTAT = os.path.join(SIL_DIR, "baseline_status.json")
try:
    BS_COMMIT = __import__("subprocess").run(["git", "-C", ROOT, "log", "-1", "--format=%h %cs", "--", BSTAT], capture_output=True, text=True).stdout.strip() or "未取得"
except Exception:
    BS_COMMIT = "未取得"   # v0.3.6：逐年協調狀態唯一權威（規則 v1.4.3；Siliconomics export_baseline_status.py 產生）
SEED = os.path.join(HERE, "seed", "seed_v0.1.json")
TK_EXTRA = os.path.join(HERE, "seed", "tk_extra_v21.7.json")   # 快照未含、直接讀 Tokenomics 活頁簿的名稱（R1 裁定）
EVID = os.path.join(HERE, "seed", "evidence_v0.1.json")         # tools/import_evidence.py 由 evidence_raw 產生
FUND = os.path.join(HERE, "seed", "funding_v0.1.4.json")        # tools/import_funding.py 由 F_funding.csv、P_facility_power.csv 產生（附 G 段判定）
CAMPUS_ADD = sorted(__import__("glob").glob(os.path.join(HERE, "seed", "campus_v*_add.json")))   # v0.1.2 起新增的 T2 園區列（各版一檔；園區候選回查＋獨立抽查後合併；值之後由 Excel 讀回）
SEG = os.path.join(ROOT, "markets", "invest_map", "data", "segments_ai_semis_v0.2.3.csv")   # AI半導體 次產業比例（最新版）
SEG_COMMIT = "5dea5c8"
GAPSEED = os.path.join(HERE, "seed", "gap_models_v0.5.3.json")   # v0.5.3：OpenAI v0.6.10、Anthropic v0.3.2 重取（--only oai,ant；其餘 9 家與 v0.5.2 種子逐值相同）；v0.5.2：Oracle v0.7.1 重取（--only orcl；其餘 10 家與 v0.5.0 種子逐值相同）； v0.5.0：11 家全部重取現行個股模型，並加 Oracle、CoreWeave 自己的容量（mw）； v0.4.2：Oracle v0.7.0 重取（--only orcl；其餘 10 家與 v0.4.1 種子逐值相同）； v0.4.1：Oracle v0.6.1 重取（--only orcl；其餘 10 家與 v0.3.6 種子逐值相同）； v0.3.6：OpenAI v0_6_6、Anthropic v0_2_3、WhiteFiber v0.4.2 重取（--only oai,ant,wyfi；Y9 值與 v0.3.5 種子逐值相同，只換檔名與 commit）； v0.3.5 ⑥：11 家全部重取（Meta、Oracle 列位修正、Anthropic v0_2_2、OpenAI／Anthropic 營業現金流不加回自有資本支出）；v0.3.4：   # v0.3.4：CoreWeave v5.0.3、Nebius v0.6.1、WhiteFiber v0.4.1 改讀 Thesis／CF 頁（--only crwv,nbis,wyfi；其餘同 v0.2.1 種子）   # v0.2.1 W4：Anthropic 改 v0.1.8（其餘同 v0.1.8 種子）   # tools/import_gap_models.py：Gap 頁個股模型基準值（In Y9 首建；--refresh-y9 時改以本檔覆寫 Y9）
GP = ["msft", "googl", "amzn", "meta", "orcl", "crwv", "nbis", "wyfi", "xai", "oai", "ant"]   # Gap 頁：11 家代表玩家（本專案覆蓋，不含中國；Andy 2026-10-31 12:58）
GPN = {"msft": "Microsoft", "googl": "Alphabet", "amzn": "Amazon", "meta": "Meta", "orcl": "Oracle", "crwv": "CoreWeave", "nbis": "Nebius",
       "wyfi": "WhiteFiber", "xai": "SpaceX／xAI", "oai": "OpenAI", "ant": "Anthropic"}
GSRC = {p: f"SRC_GL_{310 + i}" for i, p in enumerate(GP)}
GFB_EXCL = {"oai": "OpenAI／Stargate 自建 GW 由 SPV 擁有（不在 11 家擁有容量內）", "ant": "Anthropic 容量在其他新雲（TeraWulf、Fluidstack 等，Players neo）與 Amazon，由出租方擁有"}

BLUE = Font(color="0000FF"); GREEN = Font(color="008000"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7"); KEY = PatternFill("solid", fgColor="FFF2CC")
PEND = PatternFill("solid", fgColor="FFFF00"); WRAP = Alignment(wrap_text=True, vertical="top")
YEARS = list(range(2023, 2033))           # 2023＝期初存量年；輸出 2024–2032
OUTY = [y for y in YEARS if y >= 2024]
YC = {y: get_column_letter(4 + i) for i, y in enumerate(YEARS)}   # 計算頁：D..M
IC = {y: get_column_letter(8 + i) for i, y in enumerate(YEARS)}   # In 頁：H..Q
SCEN = ["A"]   # v0.2 V5：需求 B、C 與延遲 D1、D2 已刪（Andy 2026-11-02 15:58 三層只給基準）；內部鍵仍用 A／D0（*_A_D0_* 名稱下游在讀）
DLY = ["D0"]
BASE_LAB = "基準（公告時程＋已確認延遲）"
# v0.2 各項改動開關（影響表逐項量測用；正式建置全部為 1；環境變數 WO_OFF＝逗號分隔的項目可關閉，例如 WO_OFF=V1b）
_OFF = set(os.environ.get("WO_OFF", "").split(","))
SO_SITE = "V6" not in _OFF
HISTB_ON = "H1" not in _OFF   # v0.3.9 H1：Gap 歷史年（2024–2025）AI 資本支出改讀實績（WO_OFF=H1 可關閉，回 GW 推算）
# v0.3.9 H1：xAI 歷史年 AI 資本支出實績（SpaceX 424B4 分部資本支出 AI；現金口徑＝現金流量表 PP&E 購置；不含已入帳未付款與以其他融資取得）
HISTACT = {"xai": {2024: (5.633, "SpaceX 424B4 分部資本支出表 AI 2024＝5,633 US$M（mag/extract/docs/2026Q3/text/spacex_424B4.txt；三分部合計 11,163＝現金流量表 PP&E 購置）"),
                   2025: (12.727, "SpaceX 424B4 分部資本支出表 AI 2025＝12,727 US$M（同上；三分部合計 20,737＝現金流量表 PP&E 購置）")}}
# v0.3.9 H1b：xAI 歷史年非 AI 資本支出實績（同表 Space＋Connectivity；使需要合計與全公司營業現金流同為全公司口徑）
HISTNAI = {"xai": {2024: (5.530, "SpaceX 424B4 分部資本支出表 2024：Space 2,032＋Connectivity 3,498＝5,530 US$M（同表；AI 5,633；合計 11,163）"),
                   2025: (8.010, "SpaceX 424B4 分部資本支出表 2025：Space 3,832＋Connectivity 4,178＝8,010 US$M（同表；AI 12,727；合計 20,737）")}}
RETIRE = "V7" not in _OFF
LEASE_ON = "V1" not in _OFF
FINL_ON = "V1b" not in _OFF
ORCL_SPLIT = "V2" not in _OFF
NV_V4 = "V4" not in _OFF
NNV_RES = False   # v0.3 Y3：殘差法由逐買方 NVIDIA 份額取代
NVSH = "Y3" not in _OFF
NVCG = "Y2" not in _OFF
BUY = {"googl": "goog", "amzn": "amzn", "msft": "msft", "meta": "meta", "orcl": "orcl", "xai": "xai", "oai": "oai", "crwv": "neo", "nbis": "neo", "wyfi": "neo", "neo": "neo", "cn": "cn", "sov": "sov", "oth": "sov", "ant": "anth"}   # v0.3 Y3：Wattonomics 玩家 → Siliconomics 買方鍵   # v0.2.1 W1：非 NVIDIA 占比殘差法
RET_SPREAD = "W2" not in _OFF   # v0.2.1 W2：新納入存量汰換年份攤提
LEASEP = ("orcl", "crwv", "nbis", "msft")   # v0.3.5 ⑤：Microsoft 列承租玩家（lease_msft 基準 0，只作 Sens）
PAYYR_ON = "P1" not in _OFF   # v0.3.5 ①：Gap 主讀法改付款年 GW（WO_OFF=P1 可關閉，回上線年）
BU_LAST = 2030   # v0.5.0：主路徑由玩家加總到這一年；之後才用市場年增率收斂到 g_lt
OWNMW = ("orcl", "crwv") if "OWNMW" not in _OFF else ()   # WO_OFF=OWNMW 可關閉（回資本支出推得，敏感度用）； v0.5.0：公司逐季揭露在役／已連網容量的兩家，2026 年起主路徑直接用個股模型容量（In Y9 gmw_<p>），資本支出推得的 GW 只作對照
AISPLIT = ("msft", "googl", "amzn", "meta", "orcl", "crwv", "nbis")   # v0.5.0：七家都讀各自個股模型的 AI 占比（原只有 Oracle；其餘借用 85%）； v0.2 V2：AI 占比改讀個股模型 AI／非 AI 拆分（In Y9）   # v0.2 V1：承租玩家（廠房多由房東出資）
GENS = ["H100", "GB200", "GB300", "VR200", "RU"]
GEN_NAME = {"H100": "Hopper H100", "GB200": "GB200 NVL72", "GB300": "GB300 NVL72", "VR200": "VR200 NVL72", "RU": "Rubin Ultra"}


# 延遲候選中沒有對應 T2 列者（工作單 20261102 E13；判定見 evidence_raw/D_review_20261102.md）
DELAY_TRACK = [
    ("D#16", "Oracle × OpenAI 部分站點（未指明哪些站）", "Bloomberg 報導 2027→2028（勞工與材料短缺）；Oracle 公開否認合約所需站點延遲", "報導、公司否認（E12：M＝0；無對應 T2 列）"),
    ("D#19", "Nebius／DataOne 新澤西首期 50 MW", "SemiAnalysis：目標 4 個月、實際約 10–11 個月（延約 6–7 個月）；單一來源。EQ#8（11-04，Aterio 衛星判讀）：約 140 MW 可能滑到 2027。v0.3.1 Z1（A3-3）：Nebius 2026Q3 股東信（公司揭露）稱 Microsoft 合約容量年底交付過半、剩餘批次延至 2Q27（DataOne 臨時發電退役、改燃料電池）", "已核對屬實（2026-11-14）：剩餘批次（不到一半，量未揭露）由 2026 年底延至 2Q27，約延 4–6 個月；MW 未揭露 → 不新增 T2 列、不改基準，只追蹤"),
    # v0.3.1 Z1（工作單 20261114；證據 evidence_raw/Z1_earnings_20261114.md；全部待核對、不入基準）
    ("Z1#A1-3", "IREN Childress Horizon 2–4（Microsoft；T2 cp_neo_iren）", "IREN Q1 FY27 新聞稿與 10-Q（2026-11-05；公司揭露）：0.3 GW（IT）原訂 2026 年底完成，改 2027-01、可能延到 2027-02；10-Q 載明係 Microsoft 要求的網路設計變更（交付日延後、無延遲抵免）。EQ#7（Aterio 衛星判讀）佐證", "已核對屬實（2026-11-14）：入基準——T2 cp_neo_iren 擴為 H2–4（150 MW IT）M＝1（2026-12 → 2027-01；可能再延到 02，不計）；mw_neo 2026 年底 1,300 → 1,150、T1 al_neo_msft 2026 0.2 → 0.05（r2：已確認延遲只移動時點、不增加總量）。延遲量是 3 × 50 MW IT，不是 0.3 GW 計畫規模"),
    ("Z1#A3-4", "Nebius 第三方共置站點（未逐站指名；含新澤西剩餘批次）", "Nebius 2026Q3 股東信（2026-11-12）：數個共置站點交付日移到 2027 上半年；自有站點準時或提前；2026 營收落在區間低端、ARR 目標約延 2 個月", "已核對屬實：部分共置站點由 2026 延至 1H27（約延 1–6 個月），量未揭露 → 只追蹤、不改基準"),
    ("Z1#A2-6", "CoreWeave（全公司）", "CoreWeave 2026Q3 新聞稿、10-Q 與逐字稿：無第三方資料中心延遲揭露；CEO 稱「delivering capacity ahead of plan」、2027 交付無重大風險；Q3 capex 因 Q4 交付提前而超出指引", "已核對：無延遲"),
    ("EQ#5（Z1 A4）", "Microsoft 第三方容量（IREN、Nebius 等）", "Microsoft FY27Q1 法說（10-28）：第三方容量交付延到 FY27 H2（2027-01～06）；日曆年 2026 資本支出指引 175 → 約 170。Z1 A4-5：IREN（A1-4）、Nebius 新澤西（A3-3）兩筆公司揭露的延遲都落在 FY27 H2，與此一致", "二手（一致）：Microsoft 第三方容量移至 FY27 H2（2027-01～06），無 MW、未指站點 → 只列 EQ#5 追蹤"),
]


def numv(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def hdr(ws, row, labels, c0=1):
    for j, h in enumerate(labels, c0):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR


def name(wb, nm, ref):
    wb.defined_names[nm] = DefinedName(nm, attr_text=ref)


def load_base_inputs(path):
    """讀回現行 Excel 的 In 頁（Excel 優先）：{鍵: {欄: 值}}（C、E–Q 欄）"""
    if not path:
        return {}
    ws = openpyxl.load_workbook(path, data_only=False)["In"]
    out = {}
    for r in range(5, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if not k or not ws.cell(r, 19).value:
            continue
        out[k] = {c: ws.cell(r, c).value for c in [2, 3] + list(range(5, 18))}
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", help="前一版 xlsx：只用來沿用檔名的版本與日期。In 頁輸入不再由它讀回（2026-12-12 起輸入由 data/inputs/in.csv 擁有）")
    ap.add_argument("--inputs", default=os.path.join(os.path.dirname(HERE), "data", "inputs", "in.csv"), help="輸入表 CSV（預設 wattonomics/data/inputs/in.csv）")
    ap.add_argument("--inputs-from-base", action="store_true", help="舊行為：In 頁輸入讀回 --base 的 Excel（只供重現 2026-12-12 以前的歷史腳本；正式建置不得使用）")
    ap.add_argument("--out", required=True)
    ap.add_argument("--version")
    ap.add_argument("--date")
    ap.add_argument("--sil-snapshot", help="v0.3.3：指定 Siliconomics 快照檔名（siliconomics/data/ 下）；預設讀 CURRENT_SNAPSHOT。單層改值 PR 用來固定上游版本")
    ap.add_argument("--refresh-y9", action="store_true", help="In Y9（g* 鍵）改讀 GAPSEED（個股模型重取後；工作單 20261102 E7），其餘輸入仍讀 --base")
    ap.add_argument("--refresh-y9-only", help="v0.2.1：只重取這些玩家的 In Y9（逗號分隔，例如 ant）")
    a = ap.parse_args()
    if a.base:
        fn = os.path.basename(a.base)
        if a.version is None and "_v" in fn:
            a.version = "v" + fn.rsplit("_v", 1)[1].rsplit(".xlsx", 1)[0]
        if a.date is None and fn[:8].isdigit():
            a.date = fn[:8]
    a.version = a.version or VERSION
    a.date = a.date or DATE
    seed = json.load(open(SEED, encoding="utf-8"))
    for fp in CAMPUS_ADD:
        add = json.load(open(fp, encoding="utf-8"))
        have = {c["key"] for c in seed["campus"]}
        assert not have & {c["key"] for c in add["campus"]}, "新增園區鍵與既有重複"
        seed["campus"] += add["campus"]
        seed["sources"] += [x for x in add.get("sources", []) if x["id"] not in {y["id"] for y in seed["sources"]}]
    if a.inputs_from_base:
        base = load_base_inputs(a.base)
    else:   # 規則檔《範圍_AI供應鏈》第 28 條：輸入由 CSV 擁有
        sys.path.insert(0, os.path.join(os.path.dirname(HERE), "tools"))
        import inputs_csv as _ICSV
        base = _ICSV.load(a.inputs)
        if a.base:
            _old = load_base_inputs(a.base)
            _diff = sorted(k for k in set(_old) | set(base) if _old.get(k) != base.get(k))
            if _diff:
                print(f"輸入表與 --base 的 In 頁不同 {len(_diff)} 鍵（以輸入表為準）：{', '.join(_diff[:12])}{'…' if len(_diff) > 12 else ''}")
    tk = json.load(open(TK_SNAPSHOT, encoding="utf-8"))
    tkx = json.load(open(TK_EXTRA, encoding="utf-8"))
    sil_fn = a.sil_snapshot or open(os.path.join(SIL_DIR, "CURRENT_SNAPSHOT"), encoding="utf-8").read().strip()
    sil = json.load(open(os.path.join(SIL_DIR, sil_fn), encoding="utf-8"))
    BS = json.load(open(BSTAT, encoding="utf-8"))
    BS_DESC = f"siliconomics/data/baseline_status.json，來源 {BS.get('source')}（repo main {BS_COMMIT}）"
    P = seed["players"]; PK = [p["key"] for p in P]; PN = {p["key"]: p["name"] for p in P}
    PN["ant"] = "Anthropic 直接採購（Broadcom TPU；晶片由另設公司持有）"   # v0.5.1：原「Anthropic 自建」（恆為 0）
    U = seed["users"]

    wb = openpyxl.Workbook()
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    TKS = wb.create_sheet("TK_In")
    SL = wb.create_sheet("SIL_In")
    PL = wb.create_sheet("Players")
    MX = wb.create_sheet("Matrix")
    PP = wb.create_sheet("Pipeline")
    DL = wb.create_sheet("Delay")
    CX = wb.create_sheet("CapexGW")
    DP = wb.create_sheet("Deploy")
    C0 = wb.create_sheet("C0")
    C1 = wb.create_sheet("C1")
    CP = wb.create_sheet("Compare")
    FD = wb.create_sheet("Funding")
    GA = wb.create_sheet("Gap")
    FR = wb.create_sheet("FundRaw")
    FC = wb.create_sheet("Facility")
    SG = wb.create_sheet("SegIn")
    SP = wb.create_sheet("Spend")
    IF = wb.create_sheet("Interface")
    CK = wb.create_sheet("Checks")
    DC = wb.create_sheet("Decisions")
    EV = wb.create_sheet("DB_Evidence")
    SR = wb.create_sheet("Sources")
    RQ = wb.create_sheet("Requests")

    # ================= In：藍字輸入（Excel 擁有） =================
    IN["A1"] = ("In — 瓦帳輸入（藍字＝輸入，由本活頁簿擁有；要改值直接改本頁，builder 重建時以 --base 讀回）。"
                "純量列：H／I／J＝低／基準／高，具名範圍＝鍵（I 欄）；年度列：H–Q＝2023–2032；T1 分配表、T2 園區表見節標題")
    IN["A2"] = ("標記：Verified／Interested-party（寫明是誰）／Analogy／Assumed（給低／高）／Derived（寫明換算）／待證據（值留空）。"
                "來源 ID 見 Sources 頁；說明欄的 A#n／B#n／D#n＝evidence_raw 列號（DB_Evidence 頁，含 C 段判定）。"
                "口徑：IT／設施／未說明／晶片（主口徑 IT GW；設施 ÷ IF_FacilityGW；未說明者基準取 IT 讀法）。S 欄＝輸入列類型（治理檢查用）")
    hdr(IN, 4, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明"] + [str(y) for y in YEARS] + ["", "類型"])
    INROW = {}; INKIND = {}
    r = 5

    Y9KEYS = {f"g{it}_{p}" for it in ("ocf", "capai", "nai", "cap", "bb", "cash", "mw") for p in GP}
    if a.refresh_y9_only:
        a.refresh_y9 = True
        Y9KEYS = {f"g{it}_{p}" for it in ("ocf", "capai", "nai", "cap", "bb", "cash", "mw") for p in a.refresh_y9_only.split(",")}

    def B(key, col, default):
        if a.refresh_y9 and key in Y9KEYS:
            return default
        if key in base and col in base[key]:
            return base[key][col]
        return default

    def sec(title):
        nonlocal r
        IN.cell(r, 1, title).font = BOLD; r += 1

    def meta(key, label, basis, unit, tag, src, note, kind):
        IN.cell(r, 1, key); IN.cell(r, 2, label)
        IN.cell(r, 3, B(key, 3, basis)); IN.cell(r, 4, unit)
        IN.cell(r, 5, B(key, 5, tag)); IN.cell(r, 6, B(key, 6, src)); IN.cell(r, 7, B(key, 7, note))
        IN.cell(r, 19, kind)
        if B(key, 5, tag) == "待證據":
            for j in range(1, 8): IN.cell(r, j).fill = PEND
        INROW[key] = r; INKIND[key] = kind

    def scalar(s):
        nonlocal r
        k = s["key"]
        meta(k, s["label"], s.get("basis", "—"), s["unit"], s["tag"], s["src"], s.get("note", ""), 1)
        for col, v in ((8, s.get("lo")), (9, s.get("base")), (10, s.get("hi"))):
            v = B(k, col, v)
            if v is not None:
                c = IN.cell(r, col, v); c.font = BLUE
                if s["unit"] == "%": c.number_format = "0.0%"
        name(wb, k, f"In!$I${r}")
        if B(k, 8, s.get("lo")) is not None: name(wb, k + "_lo", f"In!$H${r}")
        if B(k, 10, s.get("hi")) is not None: name(wb, k + "_hi", f"In!$J${r}")
        r += 1

    def yrow(key, label, basis, unit, tag, src, note, vals, kind=2, fmt="#,##0.0##"):
        nonlocal r
        meta(key, label, basis, unit, tag, src, note, kind)
        for y in YEARS:
            v = B(key, 8 + YEARS.index(y), vals.get(str(y)))
            if v is not None:
                c = IN.cell(r, 8 + YEARS.index(y), v); c.font = BLUE; c.number_format = fmt
        r += 1

    for s in seed["scalars"]:
        if "sec" in s:
            if s["sec"].startswith("S2. 基建延遲參數"): continue   # v0.2 V5：D1／D2 參數刪除
            sec(s["sec"]); continue
        if s["key"].startswith("dly_"): continue
        scalar(s)
    sec("S5. 玩家非 NVIDIA 占比覆寫（未列者＝市場 NonNV 比例）")
    for p, o in seed["nnv"].items():
        if p.startswith("_"): continue
        scalar(dict(key=f"nnv_{p}", label=f"{PN[p]} 新增 GW 非 NVIDIA 占比", unit="%", base=o["base"], tag=o["tag"], src=o["src"], note=o["note"]))
    sec("S6. 個股模型財年結束月（C1 曆年→財年換算）")
    FYE = {}
    for p, o in seed["capex"].items():
        if p.startswith("_"): continue
        fsrc = seed.get("fye_src", {}).get(p, o["src"])
        scalar(dict(key=f"fye_{p}", label=f"{PN[p]} 財年結束月", unit="月", base=o["fye"], tag="Verified", src=fsrc,
                    note=("company.json calendar.fiscalYearEndMonth" if p != "meta" else "Meta 財年＝曆年（A#63 8-K Ex.99.1 期末 2026-09-30 為第三季）")))
        FYE[p] = f"fye_{p}"
    sec("S7. v0.1.8 Wattonomics 自有參數（R4 歸因 r1 Independent Analysis 第 1、5 點；工作單 20261102 E6、E9；值與 Siliconomics ②③ 相同，但屬 Wattonomics 權威）")
    scalar(dict(key="lag_on", label="甲2 付款（出貨）到上線延遲（付款年 → 上線年平移）", unit="月", lo=3, base=4.5, hi=6, tag="Assumed", src="SRC_GL_330",
                note="R4 歸因 r1 d2（tools/r4_attrib.py）：上線年＝(1−lag)·GW_t＋lag·GW_t−1 − inv·(GW_t − GW_t−1)，lag＝本值 ÷ 12；與 inv_on 合計約 5.7 個月效果；撤回 GL01-08『IT 付款年＝上線年』"))
    scalar(dict(key="inv_on", label="甲2 未上線庫存 ÷ 年出貨（庫存增量自上線扣除）", unit="%", lo=0.05, base=0.10, hi=0.20, tag="Assumed", src="SRC_GL_330",
                note="R4 歸因 r1 d2；與 Siliconomics ③ 同值（Wattonomics 自有參數）"))
    scalar(dict(key="oth_gmult", label="「其他（企業、學研）」2026 起年底 GW 年增率 ÷ 市場（不含「其他」）年底 GW 年增率", unit="x", lo=0, base=1, hi=1.5, tag="Analogy", src="SRC_GL_330",
                note="R4 歸因 r1 d5（2026 起不再持平）；低＝持平（0）、高＝市場成長率 × 1.5；類比：企業與學研隨整體市場擴充"))
    S_LAST = r - 1

    sec("Y0. Epoch AI 晶片功耗（MW，晶片層；IT＝× 倍數：Google、Amazon 用 C 段 2025 更正值 ÷ 2025 晶片功耗，其他用 k_chip2it）")
    CHIP = {}
    for p in PK:
        o = seed["chip"].get(p)
        if o:
            yrow(f"chip_{p}", f"{PN[p]} 擁有 AI 晶片功耗（年底）", "晶片", "MW", "Analogy", "SRC_GL_203" if p == "xai" else "SRC_GL_200", o["note"], o["y"], fmt="#,##0.0")
            CHIP[p] = INROW[f"chip_{p}"]
    sec("Y1. 玩家年底上線 MW（營運者口徑；輸入優先於晶片換算；空白＝由晶片、觀測、內插或園區延伸補值，見 Players 與 Decisions GL01-03）")
    for p in PK:
        o = seed["mw"].get(p)
        if o:
            yrow(f"mw_{p}", f"{PN[p]} 年底上線 MW", o["basis"], "MW", o["tag"], o["src"], o["note"], o["y"], fmt="#,##0.0")
        else:
            yrow(f"mw_{p}", f"{PN[p]} 年底上線 MW", "IT", "MW", "Derived", "SRC_GL_203", "無直接年底輸入：由 Y0 晶片 × 倍數、S3 觀測與 T2 園區延伸推得（Players）", {}, fmt="#,##0.0")
    sec("Y2. 個股模型資本支出（公司財年；欄＝財年，US$B；PR #190 未合併前讀現行 company.json／data）")
    for p in PK:
        o = seed["capex"].get(p)
        if o and o["y"]:
            yrow(f"cap_{p}", f"{PN[p]} 資本支出（財年）", "—", "US$B", o["tag"], o["src"], o["note"], o["y"], fmt="#,##0.0")
        else:
            yrow(f"cap_{p}", f"{PN[p]} 資本支出（財年）", "—", "US$B", "待證據", "SRC_GL_000", (o or {}).get("note", "待證據（無個股模型或未取得）"), {}, fmt="#,##0.0")
    sec("Y3. 非 AI 資本支出（公司財年，US$B；C1 加回）")
    for p in PK:
        yrow(f"nai_{p}", f"{PN[p]} 非 AI 資本支出（財年）", "—", "US$B", "待證據", "SRC_GL_000", "待證據；空白視為 0（C1 推算偏低）", {}, fmt="#,##0.0")
    sec("Y4. 使用者總量（報導或使用者模型；只作 Matrix 欄和對照）")
    for o in seed["usertotals"]:
        yrow(o["key"], o["label"], o["basis"], "GW", o["tag"], o["src"], o["note"], o["y"], fmt="0.00")
    sec("Y5. 第三方總量（C0 佐證；只作佐證，不校準）")
    for o in seed["thirdparty"]:
        yrow(o["key"], o["label"], o["basis"], "GW", o.get("tag", "待證據"), o.get("src", "SRC_GL_000"), o.get("note", "待證據"), o.get("y", {}), fmt="0.00")
    sec("Y6. 世代組合（新增 GW；NVIDIA 內部占比；空白年＝Players 頁由 SIL_In 推導〔Derived〕）")
    mx = seed["mix"]
    for g in GENS:
        yrow(f"mix_{g}", f"新增 GW 世代占比：{GEN_NAME[g]}", "—", "%", mx["tag_nv"], mx["src_nv"], mx["note_nv"], mx["nv"].get(g, {}), fmt="0%")
    yrow("nnv_mkt", "市場新增 GW 非 NVIDIA 占比（覆寫；空白＝SIL 推導，2023–25 沿用 2026、2030–32 沿用 2029）", "—", "%", "待證據", "SRC_GL_000",
         "2026–29 預設由 Siliconomics Units × 每顆 IT capex 推導（Derived）；2023–25 無來源，沿用 2026 值待決", {}, fmt="0%")
    # ---- Y9：資金缺口（Gap 頁）個股模型基準值；首建讀 seed，之後以本頁為準 ----
    GSEED = json.load(open(GAPSEED, encoding="utf-8")) if os.path.exists(GAPSEED) else {"players": {}}
    sec("Y9. 資金缺口：個股模型基準值（欄＝公司財年；Gap 頁依財年結束月換成曆年；tools/import_gap_models.py 首建，之後以本頁為準；空白＝無模型值，不外推、不補估）")
    GITEM = (("ocf", "營業現金流"), ("capai", "AI 資本支出（模型；對照）"), ("nai", "非 AI 資本支出"), ("cap", "資本支出合計（模型；對照）"), ("bb", "買回＋股利（備忘）"), ("mw", "在役／已連網容量（公司口徑，財年末）"))
    for p in GP:
        g = GSEED["players"].get(p, {})
        src_ = f"{g.get('file', '')}（commit {g.get('commit', '')}）"
        for it, lab in GITEM:
            if it == "mw" and p not in OWNMW: continue
            d = g.get("items", {}).get(it, {"values": {}, "cells": {}, "labels": [], "note": "無模型值"})
            vals = {k: v for k, v in d["values"].items() if v is not None}
            if vals:
                miss = [k for k, v in d["values"].items() if v is None]
                cells = "、".join(f"FY{k} {c}" for k, c in d["cells"].items() if d["values"].get(k) is not None)
                note = (f"{src_}；{cells}；標籤 {'；'.join(d['labels'])}；財年結束月 {g.get('fye', 12)}"
                        + (f"；無模型值：FY{'、FY'.join(miss)}" if miss else "") + (f"；{d['note']}" if d.get("note") else ""))
            else:
                note = f"無模型值（{src_}）：{d.get('note', '')}"
            yrow(f"g{it}_{p}", f"{GPN[p]} {lab}（財年，基準情境）", "IT" if it == "mw" else "—", "MW" if it == "mw" else g.get("unit", "US$B"), g.get("tag", "Derived"), GSRC[p], note, vals)
        c_ = g.get("cash", {})
        scalar(dict(key=f"gcash_{p}", label=f"{GPN[p]} 期初現金（{c_.get('asof', '')}）", unit=g.get("unit", "US$B"), base=c_.get("value"),
                    tag=g.get("tag", "Derived"), src=GSRC[p], note=f"{src_} {c_.get('cell', '')}「{c_.get('label', '')}」；{c_.get('asof', '')}"))
    Y_LAST = r - 1

    UK = [u["key"] for u in U]
    sec("T1. 營運者 → 使用者分配（每列一筆：H 營運者鍵、I 使用者鍵〔" + "／".join(UK) + "〕、J 形式〔比＝占營運者年底 GW 比例；GW＝絕對值〕、K／L／M＝2025／2026／2027 年底；未列＝未分配）")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "營運者", "使用者", "形式", "2025", "2026", "2027"]); r += 1
    AL0 = r
    for al in seed["alloc"]:
        k = al["key"]
        meta(k, f"{PN[al['op']]} → {dict((u['key'], u['name']) for u in U)[al['user']]}", "IT", al["form"], al["tag"], al["src"], al["note"], 3)
        for j, v in enumerate((al["op"], al["user"], al["form"]) + tuple(al["y"])):
            v = B(k, 8 + j, v)
            if v is not None:
                c = IN.cell(r, 8 + j, v); c.font = BLUE
        r += 1
    AL1 = r - 1
    r += 1
    sec("T2. 園區管線（H 營運者鍵、I 使用者鍵、J MW、K 公告上線年、L 公告上線月、M 已確認延遲〔月；v0.1.8 起進基準，只填達『已確認延遲』門檻者：公司本身揭露，或兩家以上獨立可信媒體報導且公司未否認，並經未參與代理開原文核對〕、"
        "N 納入〔1＝計入；2＝只進電力證據路徑，不入 Players／Pipeline〕、O 已確保電力〔1＝是；D2 不適用〕、P 延遲證據 ID、Q 延遲確認等級／追蹤狀態）")
    hdr(IN, r, ["鍵", "園區", "口徑", "單位", "標記", "來源 ID", "說明", "營運者", "使用者", "MW", "上線年", "上線月", "已確認延遲月", "納入", "已確保電力", "延遲證據", "延遲確認等級"]); r += 1
    CAMP = []
    for cp in seed["campus"]:
        k = cp["key"]
        meta(k, B(k, 2, cp["name"]), cp["basis"], "MW", cp["tag"], cp["src"], cp["note"], 4)   # v0.2 修訂：T2 園區名稱也以 Excel 為準（edits 可改 B 欄）
        for j, f in enumerate(("op", "user", "mw", "year", "month", "delay", "inc", "sec", "dly_ev", "dly_grade")):
            v = B(k, 8 + j, cp.get(f))
            if v is not None and v != "":
                c = IN.cell(r, 8 + j, v); c.font = BLUE
        if not B(k, 14, cp.get("inc")):
            for j in range(1, 8): IN.cell(r, j).font = Font(color="808080")
        CAMP.append((k, r)); r += 1
    # ---- S8（v0.1.9；工作單 20261102 F4、F7）：NVIDIA 資料中心營收對帳點輸入。放在頁尾，既有列位不動 ----
    r += 1
    sec("S8. v0.1.9 NVIDIA 資料中心營收對帳點（Compare 頁 F 節；只並列、不校準，不入基準；純量 H／I／J＝低／基準／高）")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    scalar(dict(key="nv_dc_cy25", label="NVIDIA 資料中心營收 CY2025（≈FY2026）", unit="US$B", base=193.7, tag="Verified", src="SRC_GL_332",
                note="NVIDIA 8-K：FY26 Q1–Q4 資料中心 39.1／41.1／51.2／62.3（nvidia/build_nvidia.py Q 頁；Siliconomics R4 橋接 r1 In nv_dc_25 同值）"))
    scalar(dict(key="nv_dc_cy26", label="NVIDIA 資料中心營收 CY2026（≈FY2027 錨點）", unit="US$B", lo=363.4, base=375.46, hi=387.5,
                tag="Verified／Interested-party／Assumed", src="SRC_GL_332",
                note="Q1、Q2 實績 75.2／89.0（8-K，Verified）＋Q3 指引中點（公司指引，Interested-party）＋Q4 假設（季增 10%，Assumed；NVIDIA 個股模型 v0.2.3 錨點，Siliconomics R4 橋接 r1 nv_dc_26）。"
                     "低／高＝Q3 中點 ±2%（指引區間）且 Q4＝Q3 中點 ×（1＋0%／20%）（Derived：Q3＋Q4＝211.26 → Q3≈100.6、Q4≈110.7；低＝164.2＋98.6＋100.6、高＝164.2＋102.6＋120.7）"))
    scalar(dict(key="nv_fy27_tot", label="NVIDIA FY2027 總營收（共識，CY2027 推算的基期）", unit="US$B", lo=396, base=403, hi=410, tag="Interested-party／Derived", src="SRC_GL_333",
                note="AI半導體 11-02 送件（Siliconomics R4 橋接 r2 md『2027 年新證據』）：FY2027 共識約 3,960–4,100 億美元；基準取中點 403（NVIDIA 個股模型 v0.2.3 錨點 404.6、共識約 411.7 只作對照）"))
    scalar(dict(key="nv_fy28_g", label="NVIDIA FY2028 營收年增（CFO 指引，約 CY2027）", unit="%", base=0.70, tag="Interested-party", src="SRC_GL_333",
                note="NVIDIA FY27 Q2 法說（2026-08-26）CFO：FY2028 營收預期年增約 70%，供給受限下的預估（公司指引；二手摘要，原文待人工複核，見 nvidia/README.md）。DB_Evidence N#1：只作對帳點，不入基準"))
    scalar(dict(key="nv_dc_sh", label="NVIDIA 資料中心占總營收比（FY27 Q2 實績）", unit="%", base=0.925, tag="Verified", src="SRC_GL_333",
                note="FY27 Q2 資料中心 89.0 ÷ 總營收（AI半導體 11-02 送件，資料中心占比 92.5%）；CY2027 資料中心營收＝nv_fy27_tot ×（1＋nv_fy28_g）× 本值（Derived；低／基準／高 ≈ 622.7／633.7／644.7）"))
    for k_, lab_, col_ in (("nvc_cb_gb", "chip_bridge：每 IT GW NVIDIA 內容 GB300", "B"), ("nvc_cb_vr26", "chip_bridge：每 IT GW NVIDIA 內容 VR200（2026 HBM 價）", "C"),
                           ("nvc_cb_vr27", "chip_bridge：每 IT GW NVIDIA 內容 VR200（2027 HBM 價，NVIDIA 吸收）", "D")):
        scalar(dict(key=k_, label=lab_ + "（備忘）", unit="US$B/GW", base=CB_NVC[col_], tag="Derived", src="SRC_GL_334",
                    note=f"markets/chip_bridge/dist/{os.path.basename(CB_FILE)} Bridge!{col_}44（NVIDIA 合計 ÷ IT capex）× Bridge!{col_}7（IT 設備 $B/GW）；AI半導體產品、非 TK 權威，只作備忘（獨立核對 R2）"))
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明"] + [str(y) for y in YEARS]); r += 1
    yrow("sil_r1_on", "Siliconomics R4 橋接 r1：推得淨新增上線 IT GW（b8；情境 A）", "IT", "GW", "Derived", "SRC_GL_331",
         f"{os.path.basename(SIL_R4_R1)} Bridge 頁 b8（Siliconomics v0.9 × Wattonomics v0.1.6；淨額＝已扣汰換 2%）；只作並列（工作單 F4）。r2（毛額，2026–2029＝20.81／36.17／52.63／62.70）不另列",
         SIL_R1_ON, fmt="0.000")
    # ---- S9（v0.2 V1、V1b；工作單 20261104）：承租玩家只算 IT＋融資租賃廠房。放在頁尾，既有列位不動 ----
    r += 1
    sec("S9. v0.2 承租玩家（Oracle、CoreWeave、Nebius）：承租比例、融資租賃占比（V1、V1b；Andy 2026-11-04 08:06、08:21）；純量 H／I／J＝低／基準／高")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    for k_, lab_, lo_, b_, hi_, tag_, src_, note_ in LEASE_IN:
        scalar(dict(key=k_, label=lab_, unit=("年" if k_ == "lease_term" else "%"), lo=lo_, base=b_, hi=hi_, tag=tag_, src=src_, note=note_))
    # v0.3.5 ⑦：CoreWeave FY2026 現金資本支出（Gap 頁「現金口徑差額」備忘；不進缺口）
    scalar(dict(key="capcash26_crwv", label="CoreWeave FY2026 現金資本支出（個股模型 CF 頁；Gap 備忘用）", unit="US$B", base=30.644, tag="Derived（個股模型；9M 現金 23.558 為 10-Q 實績）", src="SRC_GL_315",
                note="coreweave/dist/20261114_CoreWeave個股模型_v5.0.3.xlsx CF!D48 情境 B「現金資本支出」30.644（＝9M 現金購置 23.558＋Q4 模型）；In Y9 gcap_crwv FY2026 37.736 為公司口徑（應計，Thesis!E66），兩者差＝2026 年底應付款；FY2027 起個股模型兩口徑相同。v0.3.5（Andy 2026-11-15 19:15 照預設）：GW 路徑與 Gap 維持應計，差額只列備忘"))
    sec("S10. v0.2 汰換（V7；Deploy 汰換列與淨新增列）")
    scalar(dict(key="life_ret", label="AI 資料中心 IT 設備壽命（汰換年限；取整數年）", unit="年", lo=5, base=6, hi=7, tag="Assumed", src="SRC_GL_339",
                note="工作單 20261104 V7：6 年〔TK 折舊年限〕，Assumed 5–7。汰換 GW_t＝t − 壽命 年的裝機：年新增毛額（2024 起）＋新納入存量（2023 年底存量與 2024–2025 新納入）平均攤到認列年與前 5 年共 6 個年份（v0.2.1 W2）；世代別依裝機年份的 Players 世代組合與非 NVIDIA 占比，早於 2023 歸 H100"))
    sec("S11. v0.2 NVIDIA 對帳點備忘（V4；只作備忘，不入基準）")
    scalar(dict(key="nvc_rev_gb", label="每 IT GW NVIDIA 內容：營收口徑 GB300（GPU 模組全價；不含 scale-out 中 NVIDIA 部分）", unit="US$B/GW", base=24.88, tag="Derived", src="SRC_GL_338",
                note="2027 時差來源診斷（20261103）：chip_bridge Rack × 每 GW 架數；營收口徑仍不含 scale-out 中 NVIDIA 部分，偏低"))
    scalar(dict(key="nvc_rev_vr", label="每 IT GW NVIDIA 內容：營收口徑 VR200（同上）", unit="US$B/GW", base=26.13, tag="Derived", src="SRC_GL_338", note="同上；Rubin Ultra 備忘列用本值"))
    scalar(dict(key="nv_jhh", label="黃仁勳：每 GW 對 NVIDIA 營收（晶片口徑，Andy 11-04）", unit="US$B/GW", lo=40, base=45, hi=50, tag="Interested-party（NVIDIA，黃仁勳）", src="SRC_GL_338",
                note="2027 診斷證據 E#17（2025-09，每 GW 400–500 億）、E#16（2026-10，兩 GW 約 800 億）；GW 為晶片口徑（Andy 2026-11-04 07:47），換成每 IT GW＝本值 ÷ k_chip2it（Compare 備忘列）"))
    # ---- S12（v0.3.1；工作單 20261114 Z2–Z4；三層基準協調規則 v1.1）：放在頁尾，既有列位不動 ----
    r += 1
    sec("S12. v0.3.1 三層基準協調（工作單 20261114 Z2–Z4；docs/plan/三層基準協調規則.md v1.1）：④ 覆蓋缺口、W2、證據比例；純量 H／I／J＝低／基準／高；不入基準")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    for k_, lab_, lo_, b_, hi_, tag_, src_, note_ in G4_IN:
        scalar(dict(key=k_, label=lab_, unit="GW", basis="IT", lo=lo_, base=b_, hi=hi_, tag=tag_, src=src_, note=note_))
    for k_, lab_, unit_, lo_, b_, hi_, tag_, src_, note_ in COORD_IN:
        scalar(dict(key=k_, label=lab_, unit=unit_, lo=lo_, base=b_, hi=hi_, tag=tag_, src=src_, note=note_))
    for p_, (v_, note_) in ACT26.items():
        scalar(dict(key=f"act26_{p_}", label=f"{PN[p_]} 2026 已公布資本支出實績（Q1–Q3；與 In Y9 同口徑）", unit="US$B", base=v_,
                    tag=("Verified（只到 H1；z1_act_on＝1 時改用 act26z1）" if p_ in ("crwv", "nbis") else
                         "Verified／二手（一致）：FY27Q1 公司口徑 45.2 為逐字稿轉載" if p_ == "msft" else "Verified"), src="SRC_GL_342", note=note_))
    for p_, (v_, note_) in ACT26Z1.items():
        scalar(dict(key=f"act26z1_{p_}", label=f"{PN[p_]} 2026 Q1–Q3 資本支出實績（Z1 財報季證據）", unit="US$B", base=v_, tag=("Verified（10-Q 現金；已核對 Z1）" if p_ == "crwv" else "Verified（6-K 現金；已核對 Z1）"), src="SRC_GL_345", note=note_))
    scalar(dict(key="z1_act_on", label="Z1 CoreWeave、Nebius Q1–Q3 實績是否採用（1＝核對屬實後採用；0＝沿用 H1）", unit="旗標", base=1, tag="Derived（核對旗標）", src="SRC_GL_345",
                note="工作單 Z1：新證據列須經未參與代理核對才入；2026-11-14 未參與代理核對屬實（evidence_raw/Z1_earnings_20261114_verify.md）→ 1"))
    # ---- S13（v0.3.2；工作單 20261114 W-1；X1–X7）：七家以外買方路徑的參數與 OEM 交叉檢核輸入。放在頁尾，既有列位不動 ----
    r += 1
    sec("S13. v0.3.2 W-1 七家以外買方路徑（新雲、主權；OEM 交叉檢核）：未揭露客戶比例、口徑換算、Crusoe 扣除、OEM 營收；純量 H／I／J＝低／基準／高；T2 納入列的 MW 由這些值推得（Checks E-W1 核對）")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    for k_, lab_, unit_, lo_, b_, hi_, tag_, note_ in W1_IN:
        scalar(dict(key=k_, label=lab_, unit=unit_, lo=lo_, base=b_, hi=hi_, tag=tag_, src="SRC_GL_349", note=note_))   # v0.3.5：W-1 證據原為 SRC_GL_346，與 v0.3.3 SpaceX 424B4 撞號，改 349
    # ---- S14（v0.3.6；檢核清單 A 節第 4 項；規則 v1.4.3）：Siliconomics 權威協調狀態（siliconomics/data/baseline_status.json）。每次建置由 json 重寫（不讀 --base），放在頁尾，既有列位不動 ----
    r += 1
    sec(f"S14. v0.3.6 Siliconomics 權威協調狀態（{BS_DESC}）：建置時由 json 重寫、不讀 --base；Wattonomics 不自行判定逐年狀態")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    for y in (2026, 2027, 2028, 2029, 2030):
        yy = BS["years"].get(str(y))
        for k_ in (f"sil_bs_lab_{y}", f"sil_bs_ev_{y}"): base.pop(k_, None)
        if yy:
            st_ = yy.get("status"); lab_ = yy.get("label")
            note_ = (f"baseline_status.json years.{y}：status＝{st_}、label＝{lab_}；reconciling＝{yy.get('reconciling')}" +
                     (f"；對帳單 {yy.get('recon_doc')}（期限 {yy.get('deadline')}）" if yy.get("recon_doc") else ""))
            txt_ = f"{st_}｜{lab_}"
            ev_ = yy["siliconomics"]["evidence_share"]
        else:
            note_ = f"baseline_status.json 無 {y} 年（Siliconomics 只到 2029）"; txt_ = "（Siliconomics 無此年狀態）"; ev_ = {}
        scalar(dict(key=f"sil_bs_lab_{y}", label=f"Siliconomics 權威狀態 {y}（status｜label）", unit="文字", base=txt_, tag="Derived", src="SRC_GL_351", note=note_))
        scalar(dict(key=f"sil_bs_ev_{y}", label=f"Siliconomics 證據比例 {y}（baseline_status siliconomics.evidence_share；低／基準／高）", unit="%",
                    lo=ev_.get("lo"), base=ev_.get("base"), hi=ev_.get("hi"), tag="Derived", src="SRC_GL_351",
                    note=(f"baseline_status.json years.{y}.siliconomics.evidence_share（Siliconomics 自量，規則 v1.1 定義）" if ev_ else note_ + "；值留空")))
    # ---- S15（v0.3.9 H1）：歷史年 AI 資本支出實績（Gap 頁歷史年主讀法）。放在頁尾，既有列位不動 ----
    r += 1
    sec("S15. v0.3.9 歷史年 AI 資本支出實績（Gap 頁 2024–2025 主讀法；現金口徑；Andy 2026-11-19 19:16）")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    for p_, d_ in HISTACT.items():
        for y_, (v_, note_) in d_.items():
            scalar(dict(key=f"acthist_{p_}_{y_}", label=f"{PN[p_]} {y_} AI 資本支出實績（現金口徑）", unit="US$B", base=v_, tag="Verified", src="SRC_GL_352", note=note_))
    for p_, d_ in HISTNAI.items():
        for y_, (v_, note_) in d_.items():
            scalar(dict(key=f"acthist_nai_{p_}_{y_}", label=f"{PN[p_]} {y_} 非 AI 資本支出實績（現金口徑）", unit="US$B", base=v_, tag="Verified", src="SRC_GL_352", note=note_))
    # ---- S16（v0.4.0）：政治與融資折減（2029、2030 年新增 GW）。放在頁尾，既有列位不動 ----
    r += 1
    sec("S16. v0.4.0 政治與融資折減（2029、2030 年主路徑年新增 IT GW 的折減比例；Assumed，只給區間；Andy 2026-12-16 選「改基準點值」）")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    for k_, lab_, lo_, b_, hi_, note_ in (
            ("pol_h_2029", "四大雲端（Microsoft、Alphabet、Amazon、Meta）2029 年新增折減比例", -0.05, 0.10, 0.20,
             "2029 年四大雲端年新增有站點證據的不到一成，其餘由資本支出路徑推得（個股模型資本支出，已排到 2032 年；v0.4.0 原寫「以年增 10% 外推」，v0.5.0 更正）；折減理由：2026-11 期中選舉後各州資料中心暫停與併網審查趨嚴、德州議會會期（2027-01-12 至 05-31）結果未定。負值＝比現行外推更高（高情境）"),
            ("pol_h_2030", "四大雲端 2030 年新增折減比例", -0.10, 0.05, 0.15,
             "同上；2030 年離政治事件較遠、且被延後的案子可能在 2030 年補上，故基準折減小於 2029 年"),
            ("pol_c_2029", "靠融資的買方（Oracle、OpenAI、xAI、CoreWeave、Nebius、WhiteFiber、其他新雲、主權、Anthropic）2029 年新增折減比例", 0.0, 0.15, 0.40,
             "折減理由：新雲融資成本上升（CoreWeave 債券殖利率約 18%）、Bloomberg Intelligence 下修新雲 2027–2030 年支出、Oracle 未履約訂單季減與自由現金流為負。只有方向有證據，幅度為 Assumed"),
            ("pol_c_2030", "靠融資的買方 2030 年新增折減比例", 0.0, 0.15, 0.40, "同 2029 年")):
        scalar(dict(key=k_, label=lab_, unit="%", lo=lo_, base=b_, hi=hi_, tag="Assumed", src="SRC_GL_353", note=note_))
    scalar(dict(key="pol_on", label="政治與融資折減總開關（1＝扣，0＝全部不扣）", unit="旗標", lo=0, base=1, hi=1, tag="Assumed", src="SRC_GL_353",
                note="v0.5.0：讓折減可以一次關掉。三種做法的年新增 GW 見 Interface WIF_MktGW_AddNoPol_<年>（全部不扣）、WIF_MktGW_AddPolOld_<年>（v0.4.0 的四個比例全扣）與 WIF_MktGW_Add_<年>（基準）"))
    scalar(dict(key="pol_h_2030_old", label="（對照）四大雲端 2030 年折減比例：v0.4.0 的值", unit="%", lo=-0.10, base=0.05, hi=0.15, tag="Assumed", src="SRC_GL_353",
                note="只用來算對照列 WIF_MktGW_AddPolOld_2030；不進基準"))
    # ---- S18（v0.5.0）：三家前三季實績（FundRaw 只收到 2026 上半年；閱讀頁用）----
    r += 1
    sec("S18. v0.5.0 CoreWeave、Nebius、SpaceX 2026 年前三季實績：營業現金流與現金資本支出（個股模型 In 頁；閱讀頁「已發生的融資」用，不進缺口計算）")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    for p_, o_, c9_, sid_, f_ in (("crwv", 5.638, 23.558, "SRC_GL_315", "coreweave/dist/20261225_CoreWeave個股模型_v5.1.0.xlsx In!94、95"), ("nbis", 4.231, 15.431, "SRC_GL_316", "nebius/dist/20261224_Nebius個股模型_v0.6.7.xlsx In!92、93"),
                                  ("xai", 13.097, 48.069, "SRC_GL_318", "spacex/dist/20261224_SpaceX個股模型_v0.3.xlsx In!176、177（SpaceX 全公司）")):
        scalar(dict(key=f"fund9_ocf_{p_}", label=f"{PN[p_]} 2026 年前三季營業現金流", unit="US$B", base=o_, tag="Verified", src=sid_, note=f_))
        scalar(dict(key=f"fund9_cap_{p_}", label=f"{PN[p_]} 2026 年前三季現金資本支出", unit="US$B", base=c9_, tag="Verified", src=sid_, note=f_))
    # ---- S17（v0.5.0）：使用者 GW 對照（公司模型）。放在頁尾，既有列位不動 ----
    r += 1
    sec("S17. v0.5.0 模型商使用的算力：個股模型供給 GW（合約＋自建，年平均；只作對照，不進市場 GW）")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明"] + [str(y) for y in YEARS]); r += 1
    for k_, lab_, f_, cell_, v_ in (("usr_oai_m", "OpenAI 供給 GW 合計（合約＋自建；年平均）", "openai/dist/20261228_OpenAI收支模型_v0_6_10.xlsx", "Compute!D87:I87", (1.22960317460317, 2.83420634920635, 6.81676916879132, 11.5383118108672, 14.0383241866794, 16.0901396295613)),
                                    ("usr_ant_m", "Anthropic 供給 GW 合計（合約＋自建；年平均）", "anthropic/dist/20261228_Anthropic收支模型_v0_3_2.xlsx", "Compute!D91:I91", (0.879682997118156, 2.61286172937862, 9.58645850910255, 13.2266901919758, 13.3649656506347, 13.4512592450615))):
        yrow(k_, lab_, "IT", "GW", "Derived（個股模型）", "SRC_GL_315", f"{f_} {cell_}；含尚未揭露站點的合約量，與本頁年底報導值口徑不同（年平均對年底），不可相減", dict(zip((str(y) for y in range(2025, 2031)), v_)), fmt="0.000")
    # ---- S19（v0.5.1）：Anthropic 直接向 Broadcom 取得的 TPU。放在頁尾，既有列位不動 ----
    r += 1
    sec("S19. v0.5.1 Anthropic 直接採購的 TPU（Broadcom 供貨、另設公司買下後出租；基準假設不在雲端業者資本支出裡；算式見 CapexGW 頁尾）")
    hdr(IN, r, ["鍵", "項目", "口徑", "單位", "標記", "來源 ID", "說明", "低", "基準", "高"]); r += 1
    for k_, lab_, v_, note_ in (
            ("atpu_cum_2026", "Broadcom 供 Anthropic 的 TPU：累計到 2026 年", 1.0, "Broadcom 2026-03 財報會議（轉載）：2026 年供 Anthropic 1 GW 的 TPU。Broadcom 有銷售誘因；電力口徑未說明，讀成設施電力再換成 IT"),
            ("atpu_cum_2027", "同上：累計到 2027 年", 4.0, "同一場合：2027 年需求逾 3 GW（取 3；「逾」未計入）→ 1＋3＝4"),
            ("atpu_cum_2028", "同上：累計到 2028 年", 4.5, "Broadcom 8-K 2026-04-06：2027 年起約 3.5 GW 新一代 TPU，且以 Anthropic 商業表現為條件 → 1＋3.5＝4.5；全部在 2028 年底前上線為假設")):
        scalar(dict(key=k_, label=lab_, unit="GW", base=v_, tag="Interested-party", src="SRC_GL_354", note=note_))
    scalar(dict(key="atpu_mode", label="Anthropic 直接採購 TPU 的讀法（0＝不納入；1＝基準；2＝高值）", unit="旗標", lo=0, base=1, hi=2, tag="Assumed", src="SRC_GL_354",
                note="低值 0：扣掉的站點以外，其餘可能都落在 Alphabet、其他新雲的假設值或尚未揭露的雲端站點裡，外部資料分不開"))
    yrow("atpu_hi_add", "Anthropic 直接採購 TPU 年新增：高值", "IT", "GW", "Assumed", "SRC_GL_354",
         "各年分別取高，不是同一個情境。2026＝當年上線 0.4375 − 已列站點 0.231（不當成已在 Alphabet 內）；2027＝Broadcom 數字讀成 IT 電力且 2027 年交 3.5 GW（0.475×1＋0.525×3.5 − 已列站點 0.743）；2028＝照 2027 年步調續交（3÷1.2 − 已列站點 0.446，且不扣新雲假設值）；2029–2030＝續約，取 2027–28 年基準的平均，沒有合約依據",
         {"2026": 0.21, "2027": 1.57, "2028": 2.05, "2029": 0.9, "2030": 0.9}, fmt="0.00")
    IN_LAST = r - 1
    for col, w in zip("ABCDEFGHIJKLMNOPQRS", (16, 50, 8, 7, 18, 12, 70) + (9,) * 11 + (5,)):
        IN.column_dimensions[col].width = w

    # ================= TK_In：Tokenomics 鏡像（只讀） =================
    src = tk["source"]
    TKS["A1"] = (f"TK_In — Tokenomics 取數（只讀鏡像；權威在 Tokenomics）：{src['file']}（{src['version']}，commit {src['commit'][:7]}，擷取 {src['extractedAt']}）。"
                 f"Wattonomics 自抽快照 wattonomics/data/{os.path.basename(TK_SNAPSHOT)}（tools/tokenomics/import_tokenomics.py；名稱清單＝v21.10 快照同 23 名，含 IF_FacilityGW）；綠字不得修改")
    TKS["A2"] = "快照註記：" + src.get("note", "")
    hdr(TKS, 4, ["名稱（TK）", "世代／項目", "本庫名稱", "低", "基準", "高", "單位", "TK 位置"])
    gens = {g["name"]: g["code"] for g in src["generations"]}
    rr = 5; TKN = set()
    allitems = list(tk["items"].items()) + [(k, dict(v, _extra=True)) for k, v in tkx["items"].items() if k not in tk["items"]]
    for nm_, it in allitems:
        short = nm_[3:]
        if it.get("_extra"):
            it = dict(it, ref=f"{tkx['source']['path']} {it['ref']}（快照未含；直接讀活頁簿，commit {tkx['source']['commit']}，SRC_GL_006）")
        if it.get("kind") == "gen_cost":
            for g, vv in it["values"].items():
                sname = f"TK_{short}_{gens.get(g, g)}"
                TKS.cell(rr, 1, nm_); TKS.cell(rr, 2, g); TKS.cell(rr, 3, sname)
                for j, c_ in ((4, "低成本"), (5, "基準"), (6, "高成本")):
                    TKS.cell(rr, j, vv[c_]).font = GREEN
                TKS.cell(rr, 7, it.get("unit")); TKS.cell(rr, 8, it.get("ref"))
                name(wb, sname, f"TK_In!$E${rr}"); name(wb, sname + "_lo", f"TK_In!$D${rr}"); name(wb, sname + "_hi", f"TK_In!$F${rr}")
                TKN.add(sname); rr += 1
        else:
            vals = it.get("values") or it.get("value")
            sname = f"TK_{short}"
            TKS.cell(rr, 1, nm_); TKS.cell(rr, 2, it.get("label")); TKS.cell(rr, 3, sname)
            if isinstance(vals, list):
                for j, x in zip((4, 5, 6), vals): TKS.cell(rr, j, x).font = GREEN
            else:
                TKS.cell(rr, 5, vals).font = GREEN
            TKS.cell(rr, 7, it.get("unit")); TKS.cell(rr, 8, it.get("ref"))
            name(wb, sname, f"TK_In!$E${rr}"); name(wb, sname + "_lo", f"TK_In!$D${rr}"); name(wb, sname + "_hi", f"TK_In!$F${rr}")
            TKN.add(sname); rr += 1
    TK_LAST = rr - 1
    HAS_FACGW = "IF_FacilityGW" in tk["items"]
    for col, w in zip("ABCDEFGH", (22, 40, 26, 10, 10, 10, 12, 20)):
        TKS.column_dimensions[col].width = w

    # ================= SIL_In：Siliconomics 鏡像（只讀） =================
    sn = sil["names"]; ssrc = sil["source"]
    SL["A1"] = (f"SIL_In — Siliconomics 取數（只讀鏡像；權威在 AI半導體）：{ssrc['file']}（{ssrc['version']}，sha256 {ssrc['sha256'][:12]}）。"
                "由 siliconomics/data/CURRENT_SNAPSHOT 指向；綠字不得修改")
    hdr(SL, 3, ["名稱（SIF_）", "本庫名稱", "單位", "值（純量）／2023"] + [str(y) for y in YEARS[1:]])
    SILS = {}; SILV = {}
    rr = 4
    SL.cell(rr, 1, "A. 純量").font = BOLD; rr += 1
    scal = [("SIF_vr26", "x"), ("SIF_vr26_lo", "x"), ("SIF_vr26_hi", "x")] + [(f"SIF_it_{k}", "US$K／顆") for k in ("GB", "VR", "RU", "HP", "AMD8", "AMDR", "TPU", "TRN", "ASIC")]
    # v0.1.9（工作單 20261102 F5）：每顆 GPU 的 NVIDIA 內容（GB300；Siliconomics R4 橋接 nvc_gb_tk＝TK IF_GPUsPerGW GB300 × 本值）
    scal += [("SIF_nv_content", "US$K／顆"), ("SIF_nv_content_lo", "US$K／顆"), ("SIF_nv_content_hi", "US$K／顆")]
    # v0.3 Y2（R7）：分世代每 IT GW NVIDIA 內容；Y3：逐買方 NVIDIA 份額（加速器採購金額口徑）；Siliconomics v0.13.1
    for g_ in ("H100", "GB200", "GB300", "VR200_26", "VR200", "RU"):
        for x_ in ("", "_lo", "_hi"):
            scal.append((f"SIF_NVContentGW_{g_}{x_}", "US$B／IT GW"))
    NVSHN = sorted(k for k in sn if k.startswith("SIF_nvsh_"))
    scal += [(k, "比（金額）") for k in NVSHN]
    for nm_, unit in scal:
        nn = "SIL_" + nm_[4:]
        SL.cell(rr, 1, nm_); SL.cell(rr, 2, nn); SL.cell(rr, 3, unit)
        SL.cell(rr, 4, sn[nm_]).font = GREEN
        name(wb, nn, f"SIL_In!$D${rr}"); SILS[nm_] = nn; rr += 1
    rr += 1
    SL.cell(rr, 1, "B. 年度（欄 D–M＝2023–2032；Siliconomics 只到 2029）").font = BOLD; rr += 1
    vec = []
    for k in ("bw", "rb", "ru", "hp", "amd", "tpu", "trn", "oth"):
        vec.append((f"SIF_UnitsPlat_{k}", 2025, "百萬顆"))
    # v0.2.2 X1（AI半導體 11-03 回執）：Siliconomics v0.13 只讀基準名稱 *_Base（A／B／C 名稱即將刪除）
    vec.append(("SIF_UnitsCoef_Base", 2025, "x"))
    vec.append(("SIF_DeployGW_Base", 2026, "GW（成本等值；出貨年）"))
    vec.append(("SIF_AIITCapex_Base", 2026, "US$B"))
    vec.append(("SIF_ITCapexPerGW", 2026, "US$B/GW"))
    # v0.2.2 X4：Siliconomics v0.13 Cap 頁（供給上限；校準原則第 2 條）
    vec.append(("SIF_CapGW_Base", 2026, "GW（成本等值；出貨年；供給上限）"))
    vec.append(("SIF_CapHead_Base", 2026, "比（Siliconomics 自身 headroom）"))
    vec.append(("SIF_CoWoSUtil_Base", 2026, "比"))
    vec.append(("SIF_HBMUtil_Base", 2026, "比"))
    vec.append(("SIF_CapOnlineGW_Base", 2026, "GW（可支撐新增上線 IT GW，毛額；v0.13.1）"))
    for nm_, y0, unit in vec:
        SL.cell(rr, 1, nm_); SL.cell(rr, 3, unit)
        for i, v in enumerate(sn[nm_]):
            y = y0 + i
            if v is not None:
                SL.cell(rr, YEARS.index(y) + 4, v).font = GREEN
                SILV[(nm_, y)] = f"SIL_In!${YC[y]}${rr}"
        rr += 1
    for col, w in zip("ABCDEFGHIJKLM", (26, 16, 14, 14) + (10,) * 9):
        SL.column_dimensions[col].width = w

    def sv(nm_, y):
        return SILV[(nm_, y)]

    # ================= Players：玩家 × 年 =================
    PL["A1"] = ("Players — 玩家 × 年（2023–2032）年底上線 IT GW（＝TK GW；甲：公告路徑；營運者口徑）。已知值優先序：In Y1 輸入（設施 ÷ IF_FacilityGW）→ Y0 晶片功耗 × 倍數 → "
                "S3 觀測＋觀測後至年底的 T2 園區上線量；兩已知值間線性內插；最後已知值後＝前年＋當年 T2 園區（D0）；第一個已知值前留空（GL01-03）")
    PL["A2"] = "旗標：1 輸入／5 晶片換算／2 觀測／3 內插／4 園區延伸／0 未知。年新增＝年底差（第一個已知年為『新納入存量』，不計新增）。低／高列：晶片換算用 k_chip2it 區間或 C 段區間，其餘＝基準"
    hdr(PL, 3, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"])
    r = 4
    PL.cell(r, 1, "世代組合（新增 GW；NVIDIA 內部占比）與換算係數").font = BOLD; r += 1
    MIXR = {}
    RUSH = r + len(GENS) + 1
    for g in GENS:
        ir = INROW[f"mix_{g}"]
        PL.cell(r, 1, f"世代占比：{GEN_NAME[g]}"); PL.cell(r, 2, f"mix_{g}"); PL.cell(r, 3, "%")
        for y in YEARS:
            c = YC[y]; inref = f"In!${IC[y]}${ir}"
            if y <= 2025:
                d = "0"
            elif y == 2026:
                d = {"GB300": "(1-SIL_vr26)", "VR200": "SIL_vr26"}.get(g, "0")
            elif y <= 2029:
                d = {"VR200": f"(1-{c}${RUSH})", "RU": f"{c}${RUSH}"}.get(g, "0")
            else:
                d = f"{YC[2029]}{r}"
            PL.cell(r, YEARS.index(y) + 4, f'=IF({inref}<>"",{inref},{d})').number_format = "0%"
        MIXR[g] = r; r += 1
    PL.cell(r, 1, "世代占比合計（須＝1）"); PL.cell(r, 3, "%")
    for y in YEARS:
        PL.cell(r, YEARS.index(y) + 4, f"=SUM({YC[y]}{MIXR[GENS[0]]}:{YC[y]}{MIXR[GENS[-1]]})").number_format = "0%"
    MIXSUM = r; r += 1
    assert r == RUSH
    PL.cell(r, 1, "Rubin Ultra 占 Rubin 平台 GW 比（Derived：Units ÷ TK 每 GW GPU 數）"); PL.cell(r, 3, "%")
    for y in (2027, 2028, 2029):
        ru, rb = sv("SIF_UnitsPlat_ru", y), sv("SIF_UnitsPlat_rb", y)
        PL.cell(r, YEARS.index(y) + 4, f"=({ru}/TK_GPUsPerGW_RU)/({rb}/TK_GPUsPerGW_VR200+{ru}/TK_GPUsPerGW_RU)").number_format = "0.0%"
    PL.cell(r, 14, "工作單：Rubin Ultra 比例讀 Siliconomics Units；以每 GW GPU 數換成 GW 占比（GL01-11）；2027 Blackwell 2.4M 顆不計（工作單：2027 起 VR200）")
    r += 1
    NNVR = r
    PL.cell(r, 1, "市場新增 GW 非 NVIDIA 占比"); PL.cell(r, 2, "nnv_mkt"); PL.cell(r, 3, "%")
    ir = INROW["nnv_mkt"]
    for y in YEARS:
        inref = f"In!${IC[y]}${ir}"
        if 2026 <= y <= 2029:
            amd = "SIL_it_AMD8" if y == 2026 else "SIL_it_AMDR"
            nnv = f"({sv('SIF_UnitsPlat_amd', y)}*{amd}+{sv('SIF_UnitsPlat_tpu', y)}*SIL_it_TPU+{sv('SIF_UnitsPlat_trn', y)}*SIL_it_TRN+{sv('SIF_UnitsPlat_oth', y)}*SIL_it_ASIC)"
            nv = f"({sv('SIF_UnitsPlat_bw', y)}*SIL_it_GB+{sv('SIF_UnitsPlat_rb', y)}*SIL_it_VR+{sv('SIF_UnitsPlat_ru', y)}*SIL_it_RU+{sv('SIF_UnitsPlat_hp', y)}*SIL_it_HP)"
            d = f"{nnv}/({nnv}+{nv})"
        elif y < 2026:
            d = f"{YC[2026]}{r}"
        else:
            d = f"{YC[2029]}{r}"
        PL.cell(r, YEARS.index(y) + 4, f'=IF({inref}<>"",{inref},{d})').number_format = "0.0%"
    PL.cell(r, 14, "Derived：Siliconomics Units 非 NVIDIA 平台 IT capex 占比（工作單第 2 節）；2023–25 沿用 2026（待決）、2030–32 沿用 2029")
    r += 1
    FACR = r
    PL.cell(r, 1, "每 IT GW 對應設施電力（TK IF_FacilityGW，世代加權）"); PL.cell(r, 3, "x")
    for y in YEARS:
        c = YC[y]
        PL.cell(r, YEARS.index(y) + 4, "=" + "+".join(f"{c}{MIXR[g]}*TK_FacilityGW_{g}" for g in GENS)).number_format = "0.000"
    PL.cell(r, 14, "TK_In（Tokenomics v21.7 Interface 第 8 列；快照未含，直接讀活頁簿，SRC_GL_006）；非 NVIDIA 以 NVIDIA 世代加權近似")
    r += 1
    MULT = {}
    for p in PK:
        if p not in CHIP: continue
        cr = CHIP[p]; c25 = f"In!${IC[2025]}${cr}"
        ov = seed["ovr"].get(p)
        PL.cell(r, 1, f"晶片 → IT 倍數：{PN[p]}"); PL.cell(r, 2, f"mult_{p}"); PL.cell(r, 3, "x")
        if ov:
            f0, flo, fhi = f"={ov}/{c25}", f"={ov}_lo/{c25}", f"={ov}_hi/{c25}"
            PL.cell(r, 14, f"C 段 2025 更正值 {ov} ÷ 2025 晶片功耗（D＝基準、E＝低、F＝高）")
        else:
            f0, flo, fhi = "=k_chip2it", "=k_chip2it_lo", "=k_chip2it_hi"
            PL.cell(r, 14, "k_chip2it（D＝基準、E＝低、F＝高）")
        for j, f in ((4, f0), (5, flo), (6, fhi)):
            PL.cell(r, j, f).number_format = "0.000"
        MULT[p] = (f"Players!$D${r}", f"Players!$E${r}", f"Players!$F${r}"); r += 1
    r += 1
    PR = {}
    OBS = {p for p in PK if f"obs_{p}" in INROW or f"obschip_{p}" in INROW}
    CAMPSUM = lambda p, y: f'SUMIFS(Pipeline!$L${{c0}}:$L${{c1}},Pipeline!$C${{c0}}:$C${{c1}},"{p}",Pipeline!$O${{c0}}:$O${{c1}},1,Pipeline!$N${{c0}}:$N${{c1}},{y})'
    PLAYER_CELLS = []   # (row, col, formula template needing c0/c1)
    RNG = {"neo": {2025: "rng25_neo"}, "cn": {2025: "rng25_cn", 2026: "rng26_cn"}}
    for p in PK:
        ir = INROW[f"mw_{p}"]
        PL.cell(r, 1, PN[p]).font = BOLD; PL.cell(r, 2, p); PL.cell(r, 14, f"In 第 {ir} 列；口徑＝In!C{ir}")
        r += 1
        rows = {}
        for k, lab, unit in (("in", "輸入（IT GW；設施 ÷ IF_FacilityGW）", "GW"), ("chip", "晶片換算 IT GW", "GW"), ("k", "已知值", "GW"),
                             ("L", "前一已知值", "GW"), ("LY", "前一已知年", "年"), ("N", "下一已知值", "GW"), ("NY", "下一已知年", "年"),
                             ("cp", "當年 T2 園區上線（D0，IT GW）", "GW"), ("tk", "年底上線 IT GW", "GW"), ("f", "旗標", "—"),
                             ("lo", "年底上線 IT GW：低", "GW"), ("hi", "年底上線 IT GW：高", "GW"),
                             ("alt", "另讀（口徑未說明者讀為設施 ÷ IF_FacilityGW）", "GW"), ("avg", "年平均 IT GW", "GW"),
                             ("add", "年新增 IT GW", "GW"), ("stk", "新納入存量 IT GW", "GW"), ("nnv", "新增 GW 非 NVIDIA 占比", "%")):
            rows[k] = r; PL.cell(r, 1, "　" + lab); PL.cell(r, 2, f"{p}_{k}"); PL.cell(r, 3, unit); r += 1
        for i, y in enumerate(YEARS):
            c = YC[y]; inref = f"In!${IC[y]}${ir}"; col = i + 4
            pc = YC.get(y - 1); nc = YC.get(y + 1)
            if p == "oth" and y == 2025 and "other_incl_china" in INROW:
                PL.cell(rows["in"], col, f'=IF({inref}<>"",{inref}/1000,IF(other_incl_china=1,oth_excn,oth_full)/1000)').number_format = "0.000"
            else:
                PL.cell(rows["in"], col, f'=IF({inref}="","",IF(In!$C${ir}="設施",{inref}/1000/{c}${FACR},{inref}/1000))').number_format = "0.000"
            if p in CHIP:
                cref = f"In!${IC[y]}${CHIP[p]}"
                PL.cell(rows["chip"], col, f'=IF({cref}="","",{cref}*{MULT[p][0]}/1000)').number_format = "0.000"
            else:
                PL.cell(rows["chip"], col, '=""')
            PLAYER_CELLS.append((rows["cp"], col, "=" + CAMPSUM(p, y)))
            IN_, CH_ = f"{c}{rows['in']}", f"{c}{rows['chip']}"
            if p in OBS:
                if f"obschip_{p}" in INROW:
                    ov = f"obschip_{p}*{MULT[p][0]}/1000"
                else:
                    ov = f"obs_{p}/1000"
                after = (f'SUMIFS(Pipeline!$L${{c0}}:$L${{c1}},Pipeline!$C${{c0}}:$C${{c1}},"{p}",Pipeline!$O${{c0}}:$O${{c1}},1,'
                         f'Pipeline!$M${{c0}}:$M${{c1}},">"&obsd_{p},Pipeline!$M${{c0}}:$M${{c1}},"<="&{y + 1})')   # v0.1.8：基準時點（公告＋已確認延遲）
                kf = f'=IF({IN_}<>"",{IN_},IF({CH_}<>"",{CH_},IF(INT(obsd_{p})={y},{ov}+{after},"")))'
                PLAYER_CELLS.append((rows["k"], col, kf))
            else:
                PL.cell(rows["k"], col, f'=IF({IN_}<>"",{IN_},IF({CH_}<>"",{CH_},""))')
            K = f"{c}{rows['k']}"
            if pc is None:
                PL.cell(rows["L"], col, f'=IF({K}<>"",{K},"")'); PL.cell(rows["LY"], col, f'=IF({K}<>"",{y},"")')
            else:
                PL.cell(rows["L"], col, f'=IF({K}<>"",{K},{pc}{rows["L"]})'); PL.cell(rows["LY"], col, f'=IF({K}<>"",{y},{pc}{rows["LY"]})')
            if nc is None:
                PL.cell(rows["N"], col, f'=IF({K}<>"",{K},"")'); PL.cell(rows["NY"], col, f'=IF({K}<>"",{y},"")')
            else:
                PL.cell(rows["N"], col, f'=IF({K}<>"",{K},{nc}{rows["N"]})'); PL.cell(rows["NY"], col, f'=IF({K}<>"",{y},{nc}{rows["NY"]})')
            Lr, LYr, Nr, NYr, CP_ = (f"{c}{rows[x]}" for x in ("L", "LY", "N", "NY", "cp"))
            prevv = f"{pc}{rows['tk']}" if pc else '""'
            ext = f'IF({prevv}<>"",{prevv}+{CP_},"")' if pc else '""'
            if p == "cn" and 2027 <= y <= 2030:
                ext = (f'IF({YC[2026]}{rows["tk"]}="","",{YC[2026]}{rows["tk"]}*(cn_tot26*(cn_tot30/cn_tot26)^(({y}-2026)/4))*(cn_sh26+(cn_sh30-cn_sh26)*({y}-2026)/4)'
                       f'/(cn_tot26*cn_sh26))')
            elif p == "cn" and y > 2030:
                ext = f'IF({prevv}<>"",{prevv}*(1+g_lt),"")'
            cc = PL.cell(rows["tk"], col, f'=IF({K}<>"",{K},IF(AND({Lr}<>"",{Nr}<>""),{Lr}+({Nr}-{Lr})*({y}-{LYr})/({NYr}-{LYr}),{ext}))')
            cc.number_format = "0.000"; cc.fill = KEY
            PL.cell(rows["f"], col, f'=IF({IN_}<>"",1,IF({CH_}<>"",5,IF({K}<>"",2,IF(AND({Lr}<>"",{Nr}<>""),3,IF({c}{rows["tk"]}<>"",4,0)))))')
            T = f"{c}{rows['tk']}"
            # 低／高
            lo, hi = T, T
            if p in CHIP:
                cref = f"In!${IC[y]}${CHIP[p]}"
                lo = f'IF(AND({c}{rows["f"]}=5,{cref}<>""),{cref}*{MULT[p][1]}/1000,{T})'
                hi = f'IF(AND({c}{rows["f"]}=5,{cref}<>""),{cref}*{MULT[p][2]}/1000,{T})'
                if p == "msft" and y == 2025:
                    lo = f"MIN({lo},msft_guardian_lo/1000)"
            if p in OBS and any(sc.get("key") == f"obs_{p}" and sc.get("lo") is not None for sc in seed["scalars"]):
                lo = f'IF({c}{rows["f"]}=2,{T}-(obs_{p}-obs_{p}_lo)/1000,{lo})'
                hi = f'IF({c}{rows["f"]}=2,{T}+(obs_{p}_hi-obs_{p})/1000,{hi})'
            if p == "oth" and y == 2025 and "other_incl_china" in INROW:
                lo = "IF(other_incl_china=1,oth_excn_lo,oth_full_lo)/1000"; hi = "IF(other_incl_china=1,oth_excn_hi,oth_full_hi)/1000"
            elif p in RNG and y in RNG[p]:
                nm_ = RNG[p][y]; div = f"/{c}${FACR}" if p in ("cn", "oth") else ""
                lo = f"{nm_}_lo/1000{div}"; hi = f"{nm_}_hi/1000{div}"
            PL.cell(rows["lo"], col, f'=IF({T}="","",{lo})').number_format = "0.000"
            PL.cell(rows["hi"], col, f'=IF({T}="","",{hi})').number_format = "0.000"
            PL.cell(rows["alt"], col, f'=IF({T}="","",IF(In!$C${ir}="未說明",{T}/{c}${FACR},{T}))').number_format = "0.000"
            if pc is None:
                PL.cell(rows["avg"], col, '=""'); PL.cell(rows["add"], col, 0)
                PL.cell(rows["stk"], col, f'=IF({T}<>"",{T},0)').number_format = "0.000"
            else:
                PT = f"{pc}{rows['tk']}"
                PL.cell(rows["avg"], col, f'=IF(AND({PT}<>"",{T}<>""),({PT}+{T})/2,"")').number_format = "0.000"
                PL.cell(rows["add"], col, f'=IF(AND({PT}<>"",{T}<>""),{T}-{PT},0)').number_format = "0.000"
                PL.cell(rows["stk"], col, f'=IF(AND({PT}="",{T}<>""),{T},0)').number_format = "0.000"
            PL.cell(rows["nnv"], col, (f"=nnv_{p}" if f"nnv_{p}" in INROW else f"={c}${NNVR}")).number_format = "0.0%"
        PR[p] = rows; r += 1
    PL.cell(r, 1, "市場合計（Σ 營運者；主要玩家＋其他）").font = BOLD; r += 1
    TOT = {}
    for k, lab, key in (("tk", "年底上線 IT GW（＝TK GW）", "ye"), ("lo", "年底上線 IT GW：低", "lo"), ("hi", "年底上線 IT GW：高", "hi"),
                        ("alt", "年底上線 IT GW（另讀：口徑未說明者讀為設施）", "alt"), ("fac", "年底上線 設施 GW（IT × IF_FacilityGW）", "fac"),
                        ("avg", "年平均 IT GW", "avg"), ("add", "年新增 IT GW", "add"), ("stk", "新納入存量 IT GW", "stk"),
                        ("cnx", "年底上線 IT GW（不含中國）", "cnx"), ("cnt", "有值玩家數", "cnt")):
        PL.cell(r, 1, lab); PL.cell(r, 2, f"mkt_{key}")
        for i, y in enumerate(YEARS):
            c = YC[y]
            if key == "fac":
                f = f"={c}{TOT['ye']}*{c}${FACR}"
            elif key == "avg":
                f = '=""' if i == 0 else f"=({YC[y - 1]}{TOT['ye']}+{c}{TOT['ye']})/2"
            elif key == "cnt":
                f = "=COUNT(" + ",".join(f"{c}{PR[p]['tk']}" for p in PK) + ")"
            elif key == "cnx":
                f = f"={c}{TOT['ye']}-N({c}{PR['cn']['tk']})"
            else:
                f = "=SUM(" + ",".join(f"{c}{PR[p][k]}" for p in PK) + ")"
            cc = PL.cell(r, i + 4, f); cc.number_format = "0" if key == "cnt" else "0.000"
            if key == "ye": cc.fill = KEY
        TOT[key] = r; r += 1
    PL_LAST = r
    PL.column_dimensions["A"].width = 52; PL.column_dimensions["B"].width = 12; PL.column_dimensions["N"].width = 60
    for y in YEARS: PL.column_dimensions[YC[y]].width = 9

    # ================= Matrix：營運者 × 使用者 =================
    MX["A1"] = ("Matrix — 營運者 × 使用者（年底 IT GW）。列＝營運者（Players 年底值），欄＝使用者：In T1 每筆分配（比＝× 營運者年底 GW；GW＝絕對值）加總；"
                "『未分配』＝列和缺口（無揭露者；Decisions GL01-15）。列和＝Players；欄和合計＝總量（市場總量只按營運者加總一次）")
    r = 3; MXR = {}
    NU = len(U); UNC = 3 + NU; SUMC = UNC + 1; PLC = UNC + 2; DFC = UNC + 3
    L = get_column_letter
    for yi, y in enumerate((2025, 2026, 2027)):
        vcol = L(11 + yi)   # In T1：K／L／M
        MX.cell(r, 1, f"{y} 年底").font = BOLD; r += 1
        hdr(MX, r, ["營運者", "鍵"] + [u["name"] for u in U] + ["未分配", "列和", "Players", "差"]); r += 1
        r0 = r
        for p in PK:
            MX.cell(r, 1, PN[p]); MX.cell(r, 2, p)
            MX.cell(r, PLC, f"=N(Players!{YC[y]}{PR[p]['tk']})").font = GREEN
            P_ = f"${L(PLC)}{r}"
            for j, u in enumerate(U):
                f = (f'=SUMPRODUCT((In!$H${AL0}:$H${AL1}="{p}")*(In!$I${AL0}:$I${AL1}="{u["key"]}")*'
                     f'((In!$J${AL0}:$J${AL1}="比")*{P_}+(In!$J${AL0}:$J${AL1}<>"比"))*In!{vcol}${AL0}:{vcol}${AL1})')
                MX.cell(r, 3 + j, f).number_format = "0.000"
            MX.cell(r, UNC, f"={P_}-SUM(C{r}:{L(UNC - 1)}{r})").number_format = "0.000"
            MX.cell(r, SUMC, f"=SUM(C{r}:{L(UNC)}{r})").number_format = "0.000"
            MX.cell(r, DFC, f"={L(SUMC)}{r}-{L(PLC)}{r}").number_format = "0.000000"
            MX.cell(r, PLC).number_format = "0.000"
            r += 1
        r1 = r - 1
        MX.cell(r, 1, "欄和（使用者合計）").font = BOLD
        for j in range(3, DFC + 1):
            col = L(j)
            MX.cell(r, j, f"=SUM({col}{r0}:{col}{r1})").number_format = "0.000"
        MXR[y] = dict(r0=r0, r1=r1, sum=r); r += 1
        for ukey, uk in (("usr_oai", "oai"), ("usr_ant", "ant")):
            ir = INROW[ukey]; ucol = 3 + [u["key"] for u in U].index(uk); UC = L(ucol)
            MX.cell(r, 1, f"對照：{ukey} 報導值（口徑 In!C{ir}；未說明讀為 IT）")
            MX.cell(r, ucol, f'=IF(In!{IC[y]}{ir}="","",IF(In!$C${ir}="設施",In!{IC[y]}{ir}/Players!{YC[y]}${FACR},In!{IC[y]}{ir}))').number_format = "0.000"
            MX.cell(r, SUMC, f'=IF(OR({UC}{r}="",N({UC}{r})=0),"",{UC}{MXR[y]["sum"]}/{UC}{r})').number_format = "0.00"
            MX.cell(r, PLC, "← 矩陣欄和 ÷ 報導（< 1＝揭露不足，差額在『未分配』）")
            r += 1
            mr_ = INROW[ukey + "_m"]
            MX.cell(r, 1, f"對照：{ukey}_m 個股模型供給 GW（年平均；v0.5.0）")
            MX.cell(r, ucol, f'=IF(In!{IC[y]}{mr_}="","",In!{IC[y]}{mr_})').number_format = "0.000"
            MX.cell(r, PLC, "← 年平均，與本表年底口徑不同；矩陣只列站點與合約可指認者，其餘留在『未分配』")
            r += 1
        r += 1
    MX_LAST = r
    MX.column_dimensions["A"].width = 46
    for j in range(3, DFC + 1): MX.column_dimensions[L(j)].width = 10

    # ================= Pipeline：園區管線 × 延遲情景 =================
    PP["A1"] = ("Pipeline — 上線事件（IT GW；v0.2 起只有基準：公告時程＋已確認延遲）。事件＝(1) 園區（In T2，有上線年月且納入＝1）＋(2) 各玩家各年『未分園區殘差』＝Players 年新增 − 該年 T2 園區；"
                "＋新納入存量。時間為小數年（年 Y 月 M 底＝Y＋M/12；Y 年底＝Y＋1）。基準時點＝公告上線年月＋In T2 M 欄已確認延遲月（asof 後者平移）。殘差在年內均勻上線（觀測年在觀測時點前已上線）。"
                "v0.2（工作單 20261104 V5）：原延遲情境 D1、D2（已停用）的欄位、矩陣與公式已刪除")
    r = 3
    PP.cell(r, 1, "A. 園區（In T2 鏡像與上線時點）").font = BOLD; r += 1
    hdr(PP, r, ["園區鍵", "名稱", "營運者", "使用者", "MW", "口徑", "納入", "上線年", "上線月", "已確認延遲月", "t 公告", "IT GW", "t 基準（公告＋已確認延遲）",
                "基準上線年", "有效納入", "已確保電力"]); r += 1
    CR0 = r
    for k, ir in CAMP:
        PP.cell(r, 1, k); PP.cell(r, 2, f"=In!B{ir}").font = GREEN
        for j, col in ((3, "H"), (4, "I"), (5, "J"), (7, "N"), (8, "K"), (9, "L"), (16, "O")):
            PP.cell(r, j, f'=IF(In!{col}{ir}="","",In!{col}{ir})').font = GREEN
        PP.cell(r, 10, f"=N(In!M{ir})").font = GREEN   # 已知延遲月：一律數值（空白＝0；文字 "" 在比較中會被當成大於 0）
        PP.cell(r, 6, f"=In!C{ir}").font = GREEN
        PP.cell(r, 11, f'=IF(OR(H{r}="",I{r}=""),9999,H{r}+I{r}/12)').number_format = "0.000"
        PP.cell(r, 12, f'=IF(E{r}="",0,IF(F{r}="設施",E{r}/1000/INDEX(Players!$D${FACR}:$M${FACR},1,MAX(1,MIN(10,H{r}-2022))),E{r}/1000*g_ITtoFac))').number_format = "0.000"
        PP.cell(r, 13, f"=IF(K{r}>asof,K{r}+N(J{r})/12,K{r})").number_format = "0.000"   # v0.1.8 E1：基準＝公告＋已確認延遲
        PP.cell(r, 14, f'=IF(K{r}=9999,"",ROUNDUP(M{r},0)-1)')
        PP.cell(r, 15, f"=IF(AND(N(G{r})=1,K{r}<9999,L{r}>0),1,0)")
        r += 1
    CR1 = r - 1
    for (rr_, cc_, f) in PLAYER_CELLS:
        PL.cell(rr_, cc_, f.replace("{c0}", str(CR0)).replace("{c1}", str(CR1))).number_format = "0.000"
    rng = lambda col: f"${col}${CR0}:${col}${CR1}"
    r += 1
    PP.cell(r, 1, "B. 未分園區殘差（IT GW；Players 年新增 − 該營運者該年基準上線的 T2 園區）").font = BOLD; r += 1
    hdr(PP, r, ["玩家", "鍵", "類別"] + [str(y) for y in YEARS]); r += 1
    RES = {}; ROBS = {}; RUNI = {}
    for kind, store in (("殘差合計", RES), ("觀測型", ROBS), ("均勻型", RUNI)):
        for p in PK:
            PP.cell(r, 1, PN[p]); PP.cell(r, 2, p); PP.cell(r, 3, kind)
            for y in OUTY:
                c = YC[y]
                if store is RES:
                    f = f'=Players!{c}{PR[p]["add"]}-SUMIFS({rng("L")},{rng("C")},"{p}",{rng("O")},1,{rng("N")},{y})'
                elif store is ROBS:
                    f = f"=IF(Players!{c}{PR[p]['f']}=2,{c}{RES[p]},0)"
                else:
                    f = f"={c}{RES[p]}-{c}{ROBS[p]}"
                PP.cell(r, YEARS.index(y) + 4, f).number_format = "0.000"
            store[p] = r; r += 1
        r += 1
    AGG = {}
    for key, lab, f_ in (("res", "殘差合計", lambda c: f"=SUM({c}{RES[PK[0]]}:{c}{RES[PK[-1]]})"),
                         ("robs", "觀測型殘差合計", lambda c: f"=SUM({c}{ROBS[PK[0]]}:{c}{ROBS[PK[-1]]})"),
                         ("runi", "均勻型殘差合計", lambda c: f"=SUM({c}{RUNI[PK[0]]}:{c}{RUNI[PK[-1]]})"),
                         ("camp", "園區（基準上線年）合計", None),
                         ("stk", "新納入存量（Players）", lambda c: f"=Players!{c}{TOT['stk']}"),
                         ("addchk", "殘差＋園區（須＝Players 年新增）", None),
                         ("pwr", "電力證據路徑：T2 納入＝2 的供電合約列基準上線（IT GW；不入 Players，只用於 WIF_Coverage_Power）", None)):
        PP.cell(r, 1, lab).font = BOLD
        for y in YEARS:
            c = YC[y]
            if key == "camp":
                f = f'=SUMIFS({rng("L")},{rng("O")},1,{rng("N")},{y})'
            elif key == "addchk":
                f = f"={c}{AGG['res']}+{c}{AGG['camp']}"
            elif key == "pwr":
                f = f'=SUMIFS({rng("L")},{rng("G")},2,{rng("N")},{y})'
            elif y == 2023 and key in ("res", "robs", "runi"):
                f = 0
            else:
                f = f_(c)
            PP.cell(r, YEARS.index(y) + 4, f).number_format = "0.000"
        AGG[key] = r; r += 1
    r += 1
    PP.cell(r, 1, "C. 均勻型事件的年底上線比例矩陣（列＝年底 z，欄＝事件年 y；asof 前部分已上線）").font = BOLD; r += 1
    FRAC = {"D0": {}}
    hdr(PP, r, ["基準", "年底 z", ""] + [""] + [str(y) for y in OUTY]); r += 1
    for z in YEARS:
        PP.cell(r, 1, f"{z} 年底"); PP.cell(r, 2, z)
        for y in OUTY:
            p1 = f"MAX(0,MIN({z}+1,{y}+MAX(0,MIN(1,asof-{y})))-{y})"
            p2 = f"MAX(0,MIN({z}+1,{y}+1)-MAX({y},asof))"
            PP.cell(r, YEARS.index(y) + 4, f"={p1}+{p2}").number_format = "0.00"
        FRAC["D0"][z] = r; r += 1
    r += 1
    PP.cell(r, 1, "D. 年底上線 IT GW（基準）").font = BOLD; r += 1
    hdr(PP, r, ["項目", "", ""] + [str(y) for y in YEARS]); r += 1
    PA = {}
    def prow(key, lab, fz):
        nonlocal r
        PP.cell(r, 1, lab)
        for z in YEARS:
            cc = PP.cell(r, YEARS.index(z) + 4, fz(z)); cc.number_format = "0.000"
        PA[key] = r; r += 1
    prow("stkc", "新納入存量累計", lambda z: f"=SUM($D${AGG['stk']}:{YC[z]}{AGG['stk']})")
    prow("obsc", "觀測型殘差累計", lambda z: f"=SUM($D${AGG['robs']}:{YC[z]}{AGG['robs']})")
    prow("uniD0", "均勻型殘差（依上線比例）", lambda z: f"=SUMPRODUCT($E${AGG['runi']}:$M${AGG['runi']},$E${FRAC['D0'][z]}:$M${FRAC['D0'][z]})")
    L_, O_, M_ = (rng(x) for x in "LOM")
    prow("campD0", "園區（基準時點）", lambda z: f"=SUMPRODUCT({L_},{O_},({M_}<={z}+1)*1)")
    prow("yeD0", "年底上線 IT GW（基準）", lambda z: f"={YC[z]}{PA['stkc']}+{YC[z]}{PA['obsc']}+{YC[z]}{PA['uniD0']}+{YC[z]}{PA['campD0']}")
    PP.cell(PA["yeD0"], 1).font = BOLD
    for z in YEARS: PP.cell(PA["yeD0"], YEARS.index(z) + 4).fill = KEY
    prow("addD0", "年新增 IT GW（毛額，未扣汰換；不含新納入存量）",
         lambda z: "=0" if z == 2023 else f"={YC[z]}{PA['yeD0']}-{YC[z - 1]}{PA['yeD0']}-{YC[z]}{AGG['stk']}")
    PP_LAST = r
    PP.column_dimensions["A"].width = 40; PP.column_dimensions["B"].width = 26
    for col in "CDEFGHIJKLMNOPQRS": PP.column_dimensions[col].width = 9

    # ================= CapexGW：甲2 資本支出推得 GW =================
    CX["A1"] = ("CapexGW — 甲2：資本支出推得 GW（MSFT、GOOGL、AMZN、META、ORCL、CRWV、NBIS）。v0.1.8：財年資本支出改讀 In Y9（個股模型基準情境），Y9 缺年用 In Y2（標『代入』）"
                "→ 補值（最後年後 ×（1＋cap_g_ext））→ 曆年（財年結束月拆分）→ × AI 占比 → 當年 GW 資金＝IT 占比 × 當年＋廠房占比 ×（w0 當年＋w1 前一年＋w2 前兩年；lag_bldg；t−1、t−2 缺值時代入：缺 t−2 用 t−1、兩者皆缺用當年）"
                "→ ÷ 每 IT GW 合計資本支出（TK IF_CapexTotal 世代加權；NonNV × 持有比 × VR200）＝年新增 IT GW（付款年）→ 付款年轉上線年（lag_on、inv_on；R4 r1 d2）。[Derived]；輸入為 Interested-party／個股模型")
    CX["A2"] = ("主路徑：2024–2025 用 甲（Players：園區＋實測）；2026 起五家用 甲2 上線年（GL01-19、GL01-23 v0.1.8 改），Oracle、CoreWeave 用個股模型容量（v0.5.0）；xAI 2026 起用 SpaceX 個股模型 AI 資本支出推得（E8）；"
                "「其他（企業、學研）」2026 起隨市場成長（E9）；其餘玩家仍用 甲。v0.5.0：Oracle、CoreWeave 2026 起主路徑改用個股模型容量（gmw），甲2 只作對照；AI 占比改讀各公司模型。GL01-21（廠房多由房東出資者可能低估）仍待決")
    hdr(CX, 3, ["項目", "玩家", "單位"] + [str(y) for y in YEARS] + ["說明"])
    r = 4
    CX.cell(r, 1, "廠房提前入帳權重 w0／w1／w2（lag_bldg）")
    CX.cell(r, 4, "=MAX(0,1-lag_bldg/12)"); CX.cell(r, 5, "=MAX(0,MIN(lag_bldg/12,2-lag_bldg/12))"); CX.cell(r, 6, "=MAX(0,MIN(1,lag_bldg/12-1))")
    XW = (f"CapexGW!$D${r}", f"CapexGW!$E${r}", f"CapexGW!$F${r}"); r += 1
    XWV = {}
    for sx, nm_ in (("lo", "lag_bldg_lo"), ("hi", "lag_bldg_hi")):
        CX.cell(r, 1, f"敏感度：w0／w1／w2（{nm_}）")
        CX.cell(r, 4, f"=MAX(0,1-{nm_}/12)"); CX.cell(r, 5, f"=MAX(0,MIN({nm_}/12,2-{nm_}/12))"); CX.cell(r, 6, f"=MAX(0,MIN(1,{nm_}/12-1))")
        XWV[sx] = (f"CapexGW!$D${r}", f"CapexGW!$E${r}", f"CapexGW!$F${r}"); r += 1
    CX.cell(r, 1, "NVIDIA 每 IT GW IT capex（世代加權）"); CX.cell(r, 3, "US$B")
    for y in YEARS:
        c = YC[y]; CX.cell(r, YEARS.index(y) + 4, "=" + "+".join(f"Players!{c}{MIXR[g]}*TK_CapexIT_{g}" for g in GENS)).number_format = "0.00"
    XIT = r; r += 1
    CX.cell(r, 1, "NVIDIA 每 IT GW 廠房 capex（世代加權）"); CX.cell(r, 3, "US$B")
    for y in YEARS:
        c = YC[y]; CX.cell(r, YEARS.index(y) + 4, "=" + "+".join(f"Players!{c}{MIXR[g]}*TK_CapexFacility_{g}" for g in GENS)).number_format = "0.00"
    XFAC = r; r += 2
    PLAT = {p_["key"]: p_["nnv_plat"] for p_ in P}
    CAPP = ["msft", "googl", "amzn", "meta", "orcl", "crwv", "nbis"]
    LAGY = "(lag_on/12)"   # 付款 → 上線延遲（年）
    XR = {}; XRX = {}; XRO = {}
    # v0.4.0：政治與融資折減（In S16）。只作用於 2029、2030 年；折減列（pcut＝折減前年新增 × 比例）集中寫在本頁最下方，
    # 既有列位不動；公式先以 @@PC_<玩家>@@ 代表該玩家折減列的列號，寫完頁尾後再代換
    POL_H = ("msft", "googl", "amzn", "meta")
    POL_C = ("orcl", "oai", "xai", "crwv", "nbis", "wyfi", "neo", "sov", "ant")
    POL_Y = (2029, 2030)
    PCBASE = {}   # 玩家 → {年: 折減前年新增的公式片段}
    def polname(p, y):
        if y not in POL_Y: return None
        return f"pol_h_{y}" if p in POL_H else (f"pol_c_{y}" if p in POL_C else None)

    def capex_chain(rows, y, col, c, airef, PIT, PFA):
        """當年 GW 資金（廠房提前）：t−1、t−2 缺值時代入（v0.1.8 GL01-23 改：缺 t−2 用 t−1，兩者皆缺用當年；R4 r1）"""
        pa = f"{YC[y - 1]}{rows['ai']}" if YC.get(y - 1) else None
        pa2 = f"{YC[y - 2]}{rows['ai']}" if YC.get(y - 2) else None
        cur = f"{c}{airef}"
        CX.cell(rows["a1"], col, f'=IF({cur}="","",IF({pa}="",{cur},{pa}))' if pa else f'=IF({cur}="","",{cur})').number_format = "0.0"
        if pa and pa2:
            CX.cell(rows["a2"], col, f'=IF({cur}="","",IF(OR({pa}="",{pa2}=""),{c}{rows["a1"]},{pa2}))').number_format = "0.0"
        else:
            CX.cell(rows["a2"], col, f"={c}{rows['a1']}").number_format = "0.0"
        CX.cell(rows["sub"], col, (f'=IF({cur}="","",IF({pa}="","代入：t−1、t−2 以當年",IF({pa2}="","代入：t−2 以 t−1","")))' if (pa and pa2) else
                                   (f'=IF({cur}="","",IF({pa}="","代入：t−1、t−2 以當年","代入：t−2 以 t−1"))' if pa else f'=IF({cur}="","","代入：t−1、t−2 以當年")')))
        A1, A2 = f"{c}{rows['a1']}", f"{c}{rows['a2']}"
        CX.cell(rows["fund"], col, f'=IF({cur}="","",{PIT}/({PIT}+{PFA})*{cur}+{PFA}/({PIT}+{PFA})*({XW[0]}*{cur}+{XW[1]}*{A1}+{XW[2]}*{A2}))').number_format = "0.0"
        cc = CX.cell(rows["gw"], col, f'=IF({c}{rows["fund"]}="","",{c}{rows["fund"]}/({PIT}+{PFA}))'); cc.number_format = "0.000"
        return A1, A2

    def online_rows(rows, y, col, c, shift_cond=None):
        """x＝付款年 GW（缺值以 甲 代入）；on＝上線年（與 tools/r4_attrib.py d2 同式）"""
        CX.cell(rows["x"], col, f'=IF({c}{rows["gw"]}="",{c}{rows["site"]},{c}{rows["gw"]})').number_format = "0.000"
        X = f"{c}{rows['x']}"
        if YC.get(y - 1):
            PX = f"{YC[y - 1]}{rows['x']}"
            sh = f"(1-{LAGY})*{X}+{LAGY}*{PX}-inv_on*({X}-{PX})"
            f = f"=IF({shift_cond},{sh},{X})" if shift_cond else f"={sh}"
        else:
            f = f"={X}"
        cc = CX.cell(rows["on"], col, f); cc.number_format = "0.000"; cc.fill = KEY

    for p in CAPP:
        cr = INROW[f"cap_{p}"]; gr = INROW[f"gcap_{p}"]; fye = FYE.get(p, "12"); aik = f"ai_{p}" if f"ai_{p}" in INROW else "ai_sh"
        CX.cell(r, 1, PN[p]).font = BOLD; CX.cell(r, 2, p)
        CX.cell(r, 14, f"In 第 {gr} 列（Y9 個股模型基準，財年）優先，缺年用第 {cr} 列（Y2）；AI 占比＝{aik}；財年結束月＝{fye}")
        r += 1
        rows = {}
        for k, lab, unit in (("in9", "財年資本支出（In Y9 個股模型基準；v0.1.8 起採用）", "US$B"), ("in2", "財年資本支出（In Y2；C1／Compare 對照，Y9 缺年代入）", "US$B"),
                             ("in", "財年資本支出（採用：Y9 優先，缺年用 Y2）", "US$B"), ("insrc", "　採用來源", "—"),
                             ("cnt", "　已知值累計個數", "—"), ("N", "　下一已知值", "US$B"), ("fy", "財年資本支出（補值）", "US$B"),
                             ("cy", "曆年資本支出", "US$B"), ("aish", "財年 AI 占比（v0.5.0：各公司個股模型 AI ÷ 資本支出合計，In Y9；沒有拆分的年份沿用該公司下一個有拆分的年份）", "%"),
                             ("fyai", "財年 AI 資本支出（補值 × 財年 AI 占比）", "US$B"), ("ai", "曆年 AI 資本支出", "US$B"), ("pit", "每 IT GW IT capex", "US$B"), ("pfac", "每 IT GW 廠房 capex（全額）", "US$B"),
                             ("own", "　廠房自付比＝1 − 承租比例 ×（1 − 融資租賃占比）（v0.2 V1、V1b；非承租玩家＝1）", "x"), ("pfo", "每 IT GW 廠房 capex（承租方帳上：自有＋融資租賃）", "US$B"),
                             ("a1", "　廠房提前：t−1 AI 資本支出（缺值以當年代入）", "US$B"), ("a2", "　廠房提前：t−2 AI 資本支出（缺值以 t−1 代入）", "US$B"), ("sub", "　代入標記（GL01-23 改）", "—"),
                             ("fund", "當年上線 GW 的資金（廠房提前入帳）", "US$B"), ("gw", "甲2 年新增 IT GW（付款年）", "GW"),
                             ("x", "甲2 付款年（缺值以 甲 代入）", "GW"), ("on", "甲2 年新增 IT GW（上線年；lag_on、inv_on）", "GW"),
                             ("coye", "個股模型的容量路徑：曆年底 IT GW（v0.5.0；只有 Oracle、CoreWeave；財年末依月數內插）", "GW"),
                             ("add0", "折減前年新增 IT GW（v0.5.0：有個股模型容量者＝個股模型容量的增量；其餘＝甲2 上線年）", "GW"),
                             ("ship", "設備出貨年 GW（NVIDIA 對帳用；v0.5.0：有個股模型容量者＝上線增量往前移 lag_on；其餘＝甲2 付款年）", "GW"),
                             ("site", "甲 年新增 IT GW（Players）", "GW"),
                             ("main", "主路徑 年新增 IT GW（2026 起＝折減前 − 折減）", "GW"), ("ye", "主路徑 年底 IT GW", "GW"),
                             ("s_ailo", "敏感度：甲2 年新增（付款年；AI 占比 低）", "GW"), ("s_aihi", "敏感度：甲2 年新增（付款年；AI 占比 高）", "GW"),
                             ("s_laglo", "敏感度：甲2 年新增（付款年；lag_bldg 低）", "GW"), ("s_laghi", "敏感度：甲2 年新增（付款年；lag_bldg 高）", "GW"),
                             ("s_leasehi", "敏感度：甲2 年新增（付款年；承租比例高、融資租賃占比低＝營業租賃廠房最多；v0.3.5 ⑤，非承租玩家＝基準）", "GW")):
            rows[k] = r; CX.cell(r, 1, "　" + lab); CX.cell(r, 2, f"{p}_{k}"); CX.cell(r, 3, unit); r += 1
        for i, y in enumerate(YEARS):
            c = YC[y]; col = i + 4; pc = YC.get(y - 1); nc = YC.get(y + 1)
            CX.cell(rows["in9"], col, f'=IF(In!{IC[y]}{gr}="","",In!{IC[y]}{gr})').font = GREEN
            CX.cell(rows["in2"], col, f'=IF(In!{IC[y]}{cr}="","",In!{IC[y]}{cr})').font = GREEN
            I9, I2 = f"{c}{rows['in9']}", f"{c}{rows['in2']}"
            CX.cell(rows["in"], col, f'=IF({I9}<>"",{I9},IF({I2}<>"",{I2},""))').number_format = "0.0"
            CX.cell(rows["insrc"], col, f'=IF({I9}<>"","Y9",IF({I2}<>"","Y2（代入）",""))')
            IN_ = f"{c}{rows['in']}"
            # Excel 相容（2026-11-25）：首欄須是數值，不是邏輯值。Excel 比較時邏輯值恆大於數字（FALSE>0 為 TRUE），
            # 首欄留邏輯值會讓次欄「前一年已知值個數>0」誤判為真，再去乘空字串 → #VALUE!（LibreOffice 把 FALSE 當 0，所以看不到）
            CX.cell(rows["cnt"], col, f'=({IN_}<>"")*1' + (f"+{pc}{rows['cnt']}" if pc else "")).number_format = "0"
            CX.cell(rows["N"], col, f'=IF({IN_}<>"",{IN_},' + (f"{nc}{rows['N']})" if nc else '"")'))
            prevfy = f"{pc}{rows['fy']}" if pc else '""'
            prevcnt = f"{pc}{rows['cnt']}" if pc else "0"
            CX.cell(rows["fy"], col, f'=IF({IN_}<>"",{IN_},IF({prevcnt}>0,{prevfy}*(1+cap_g_ext),""))').number_format = "0.0"
            FY_ = f"{c}{rows['fy']}"
            nfy = f"{nc}{rows['fy']}" if nc else f'IF({FY_}="","",{FY_}*(1+cap_g_ext))'
            CX.cell(rows["cy"], col, f'=IF(OR({FY_}="",AND({fye}<12,{nfy}="")),"",{FY_}*{fye}/12+IF({fye}<12,{nfy},0)*(12-{fye})/12)').number_format = "0.0"
            if p in AISPLIT and ORCL_SPLIT:
                ra_, rc_ = INROW[f"gcapai_{p}"], INROW[f"gcap_{p}"]
                A9, C9, N9 = f"In!{IC[y]}{ra_}", f"In!{IC[y]}{rc_}", f"In!{IC[y]}{INROW['gnai_' + p]}"
                nxt_ = f"{nc}{rows['aish']}" if nc else aik   # v0.5.0：該年沒有拆分時，沿用該公司下一個有拆分的年份，不借用別家比例
                CX.cell(rows["aish"], col, f'=IF(N({C9})>0,IF(ISNUMBER({A9}),{A9}/{C9},IF(ISNUMBER({N9}),1-{N9}/{C9},{nxt_})),{nxt_})').number_format = "0.0%"
                CX.cell(rows["fyai"], col, f'=IF({FY_}="","",{FY_}*{c}{rows["aish"]})').number_format = "0.0"
                FA_ = f"{c}{rows['fyai']}"
                nfa = f"{nc}{rows['fyai']}" if nc else f'IF({FA_}="","",{FA_}*(1+cap_g_ext))'
                CX.cell(rows["ai"], col, f'=IF(OR({FA_}="",AND({fye}<12,{nfa}="")),"",{FA_}*{fye}/12+IF({fye}<12,{nfa},0)*(12-{fye})/12)').number_format = "0.0"
            else:
                CX.cell(rows["aish"], col, f"={aik}").number_format = "0.0%"
                CX.cell(rows["fyai"], col, f'=IF({FY_}="","",{FY_}*{aik})').number_format = "0.0"
                CX.cell(rows["ai"], col, f'=IF({c}{rows["cy"]}="","",{c}{rows["cy"]}*{aik})').number_format = "0.0"
            nnv = f"Players!{c}{PR[p]['nnv']}"
            CX.cell(rows["pit"], col, f"=(1-{nnv})*{c}${XIT}+{nnv}*TK_NonNV_Hold_{PLAT[p]}*TK_CapexIT_VR200").number_format = "0.00"
            CX.cell(rows["pfac"], col, f"=(1-{nnv})*{c}${XFAC}+{nnv}*TK_NonNV_Hold_{PLAT[p]}*TK_CapexFacility_VR200").number_format = "0.00"
            if p in LEASEP and LEASE_ON:
                CX.cell(rows["own"], col, f"=1-lease_{p}*(1-{('finl_' + p) if FINL_ON else '0'})").number_format = "0.000"
            else:
                CX.cell(rows["own"], col, 1)
            CX.cell(rows["pfo"], col, f"={c}{rows['own']}*{c}{rows['pfac']}").number_format = "0.00"
            PIT, PFA = f"{c}{rows['pit']}", f"{c}{rows['pfo']}"
            A1, A2 = capex_chain(rows, y, col, c, rows["ai"], PIT, PFA)
            G_ = f"{c}{rows['gw']}"
            AS_ = f"{c}{rows['aish']}"   # v0.5.0：占比區間沿用 ai_sh 低／高相對基準的比例，上限 100%（全 AI 的新雲不變）
            CX.cell(rows["s_ailo"], col, f'=IF({G_}="","",{G_}*IF({AS_}>=0.9999,1,{aik}_lo/{aik}))').number_format = "0.000"
            CX.cell(rows["s_aihi"], col, f'=IF({G_}="","",{G_}*MIN(1/{AS_},{aik}_hi/{aik}))').number_format = "0.000"
            cur = f"{c}{rows['ai']}"
            for sx in ("lo", "hi"):
                W = XWV[sx]
                CX.cell(rows["s_lag" + sx], col, f'=IF({cur}="","",({PIT}/({PIT}+{PFA})*{cur}+{PFA}/({PIT}+{PFA})*({W[0]}*{cur}+{W[1]}*{A1}+{W[2]}*{A2}))/({PIT}+{PFA}))').number_format = "0.000"
            if p in LEASEP and LEASE_ON:
                PFH = f"((1-lease_{p}_hi*(1-finl_{p}_lo))*{c}{rows['pfac']})"
                CX.cell(rows["s_leasehi"], col, f'=IF({cur}="","",({PIT}/({PIT}+{PFH})*{cur}+{PFH}/({PIT}+{PFH})*({XW[0]}*{cur}+{XW[1]}*{A1}+{XW[2]}*{A2}))/({PIT}+{PFH}))').number_format = "0.000"
            else:
                CX.cell(rows["s_leasehi"], col, f"={G_}").number_format = "0.000"
            CX.cell(rows["site"], col, f"=Players!{c}{PR[p]['add']}").font = GREEN
            online_rows(rows, y, col, c)
            if p in OWNMW and y >= 2025:   # v0.5.0：個股模型容量（不論設備由誰出錢；含客戶自備硬體）
                rm_ = INROW[f"gmw_{p}"]; M9 = lambda z: f"In!{IC[z]}{rm_}"
                if y == 2025: f_ = f"=N(Players!{c}{PR[p]['tk']})"
                elif int(GSEED["players"].get(p, {}).get("fye", 12)) == 12: f_ = f"={M9(y)}/1000"
                elif nc: f_ = f"=({M9(y)}+({M9(y + 1)}-{M9(y)})*(12-{fye})/12)/1000"
                else: f_ = f"=({M9(y)}+({M9(y)}-{M9(y - 1)})*(12-{fye})/12)/1000"   # 最後一年之後沿用前一年增量
                CX.cell(rows["coye"], col, f_).number_format = "0.000"
            if p in OWNMW and y >= 2026:
                CX.cell(rows["add0"], col, f"={c}{rows['coye']}-{pc}{rows['coye']}").number_format = "0.000"
                CX.cell(rows["ship"], col, f"=(1-{LAGY})*{c}{rows['add0']}+{LAGY}*" + (f"{nc}{rows['add0']}" if nc else f"{c}{rows['add0']}")).number_format = "0.000"
            else:
                CX.cell(rows["add0"], col, f"={c}{rows['on']}").number_format = "0.000"
                CX.cell(rows["ship"], col, f"={c}{rows['x']}").number_format = "0.000"
            CX.cell(rows["main"], col, f'=IF({y}>=2026,{c}{rows["add0"]},{c}{rows["site"]})-{c}@@PC_{p}@@').number_format = "0.000"
            PCBASE.setdefault(p, {})[y] = f"{c}{rows['add0']}"
            if pc is None:
                CX.cell(rows["ye"], col, f"=N(Players!{c}{PR[p]['tk']})").number_format = "0.000"
            else:
                CX.cell(rows["ye"], col, f"=IF({y}>=2026,{pc}{rows['ye']}+{c}{rows['main']},N(Players!{c}{PR[p]['tk']}))").number_format = "0.000"
        XR[p] = rows; r += 1
    # ---- xAI：SpaceX 個股模型 AI 資本支出 ÷ xAI 每 GW（Gap 同一組成本），同 E6 平移；前一年無模型值時不平移（R4 d4；工作單 20261102 E8） ----
    p = "xai"; gr = INROW["gcapai_xai"]
    CX.cell(r, 1, PN[p] + "（v0.1.8：模型資本支出推得；工作單 E8）").font = BOLD; CX.cell(r, 2, p)
    CX.cell(r, 14, f"In 第 {gr} 列（Y9 gcapai_xai，SpaceX 個股模型 AI 資本支出，財年＝曆年）；每 GW＝Gap 頁 xai 同式（玩家 NonNV × 持有比）")
    r += 1
    rows = {}
    for k, lab, unit in (("ai", "曆年 AI 資本支出（In Y9 個股模型）", "US$B"), ("pit", "每 IT GW IT capex（Gap 同式）", "US$B"), ("pfac", "每 IT GW 廠房 capex（Gap 同式）", "US$B"),
                         ("a1", "　廠房提前：t−1（缺值以當年代入）", "US$B"), ("a2", "　廠房提前：t−2（缺值以 t−1 代入）", "US$B"), ("sub", "　代入標記", "—"),
                         ("fund", "當年上線 GW 的資金（廠房提前入帳）", "US$B"), ("gw", "模型推得年新增 IT GW（付款年）", "GW"),
                         ("x", "付款年（缺值以 甲 代入）", "GW"), ("on", "年新增 IT GW（上線年；前一年無模型值時不平移）", "GW"),
                         ("site", "甲 年新增 IT GW（Players）", "GW"), ("main", "主路徑 年新增 IT GW（2026 起有模型值＝上線年）", "GW"), ("ye", "主路徑 年底 IT GW", "GW")):
        rows[k] = r; CX.cell(r, 1, "　" + lab); CX.cell(r, 2, f"{p}_{k}"); CX.cell(r, 3, unit); r += 1
    for i, y in enumerate(YEARS):
        c = YC[y]; col = i + 4; pc = YC.get(y - 1)
        CX.cell(rows["ai"], col, f'=IF(In!{IC[y]}{gr}="","",In!{IC[y]}{gr})').font = GREEN
        nnv = f"Players!{c}{PR[p]['nnv']}"
        CX.cell(rows["pit"], col, f"=(1-{nnv})*{c}${XIT}+{nnv}*TK_NonNV_Hold_{PLAT[p]}*TK_CapexIT_VR200").number_format = "0.00"
        CX.cell(rows["pfac"], col, f"=(1-{nnv})*{c}${XFAC}+{nnv}*TK_NonNV_Hold_{PLAT[p]}*TK_CapexFacility_VR200").number_format = "0.00"
        capex_chain(rows, y, col, c, rows["ai"], f"{c}{rows['pit']}", f"{c}{rows['pfac']}")
        CX.cell(rows["site"], col, f"=Players!{c}{PR[p]['add']}").font = GREEN
        online_rows(rows, y, col, c, shift_cond=(f'{YC[y - 1]}{rows["ai"]}<>""' if pc else None))
        _xb = f'IF(AND({y}>=2026,{c}{rows["ai"]}<>""),{c}{rows["on"]},{c}{rows["site"]})'
        CX.cell(rows["main"], col, f'={_xb}-{c}@@PC_{p}@@').number_format = "0.000"
        PCBASE.setdefault(p, {})[y] = _xb
        PTK = f"Players!{c}{PR[p]['tk']}"
        CX.cell(rows["ye"], col, (f'=IF({y}>=2026,{pc}{rows["ye"]}+{c}{rows["main"]},IF({PTK}="","",{PTK}))' if pc else f'=IF({PTK}="","",{PTK})')).number_format = "0.000"
    XRX[p] = rows; r += 1
    # ---- r1 X6：新雲、主權（七家以外）：主路徑＝MAX（有證據撐住的年增量, 原 ④ Assumed 年增）；Players 維持站點（SiteOnly 不含 Assumed 補差額） ----
    for p in ("neo", "sov"):
        CX.cell(r, 1, PN[p] + "（r1 X6：主路徑＝MAX（證據, Assumed 年增）；Compare I 節）").font = BOLD; CX.cell(r, 2, p)
        CX.cell(r, 14, "site＝Players（T2 納入列；SiteOnly）；main＝Compare I 節 X6 基準年新增（開關關閉年＝T2 納入列）；adj 由 main − site 進 Deploy 主路徑調整（2026–2030），與七家 甲2 同機制")
        r += 1
        rows = {}
        for k, lab, unit in (("site", "甲 年新增 IT GW（Players；T2 納入列）", "GW"), ("main", "主路徑 年新增 IT GW（X6：MAX（證據, Assumed））", "GW"), ("ye", "主路徑 年底 IT GW", "GW")):
            rows[k] = r; CX.cell(r, 1, "　" + lab); CX.cell(r, 2, f"{p}_{k}"); CX.cell(r, 3, unit); r += 1
        for i, y in enumerate(YEARS):
            c = YC[y]; col = i + 4; pc = YC.get(y - 1)
            CX.cell(rows["site"], col, f"=Players!{c}{PR[p]['add']}").font = GREEN
            CX.cell(rows["main"], col, (f"=@@X6B_{p}_{y}@@-{c}@@PC_{p}@@" if y >= 2026 else f"={c}{rows['site']}")).number_format = "0.000"
            PCBASE.setdefault(p, {})[y] = f"@@X6B_{p}_{y}@@"
            PTK = f"Players!{c}{PR[p]['tk']}"
            CX.cell(rows["ye"], col, (f'=IF({y}>=2026,{pc}{rows["ye"]}+{c}{rows["main"]},IF({PTK}="","",{PTK}))' if pc else f'=IF({PTK}="","",{PTK})')).number_format = "0.000"
        XRX[p] = rows; r += 1
    # ---- 其他（企業、學研）：2026 起隨市場（不含「其他」）年底 GW 成長率 × oth_gmult（R4 d5；工作單 20261102 E9；Analogy） ----
    p = "oth"
    CX.cell(r, 1, PN[p] + "（v0.1.8：2026 起隨市場成長；工作單 E9；Analogy）").font = BOLD; CX.cell(r, 2, p)
    CX.cell(r, 14, "市場（不含其他）＝Players 市場合計 − 其他 ＋ Σ（七家與 xAI 的 CapexGW 主路徑年底 − Players 年底）；低＝持平（oth_gmult_lo＝0）、高＝× 1.5")
    r += 1
    rows = {}
    for k, lab, unit in (("mx", "市場（不含「其他」）年底 IT GW（主路徑，A、基準）", "GW"), ("g", "市場（不含「其他」）年底 GW 年增率", "%"),
                         ("site", "甲 年新增 IT GW（Players；2026 起持平）", "GW"), ("ye", "主路徑 年底 IT GW", "GW"), ("main", "主路徑 年新增 IT GW", "GW")):
        rows[k] = r; CX.cell(r, 1, "　" + lab); CX.cell(r, 2, f"{p}_{k}"); CX.cell(r, 3, unit); r += 1
    for i, y in enumerate(YEARS):
        c = YC[y]; col = i + 4; pc = YC.get(y - 1)
        adj_ = "+".join(f"(N({c}{R_['ye']})-N(Players!{c}{PR[q]['tk']}))" for q, R_ in list(XR.items()) + [("xai", XRX["xai"]), ("neo", XRX["neo"]), ("sov", XRX["sov"])])
        # v0.4.0：「其他」（企業、學研）不折減——市場（不含其他）年底加回已含在 adj_ 內的累計折減
        back_ = "+".join(f"SUM($D@@PC_{q}@@:{c}@@PC_{q}@@)" for q in list(XR) + ["xai", "neo", "sov"])
        CX.cell(rows["mx"], col, f"=Players!{c}{TOT['ye']}-N(Players!{c}{PR['oth']['tk']})+{adj_}+{back_}").number_format = "0.000"
        CX.cell(rows["g"], col, (f"=IF(N({pc}{rows['mx']})=0,0,{c}{rows['mx']}/{pc}{rows['mx']}-1)" if pc else "=0")).number_format = "0.0%"
        CX.cell(rows["site"], col, f"=Players!{c}{PR[p]['add']}").font = GREEN
        PTK = f"Players!{c}{PR[p]['tk']}"
        CX.cell(rows["ye"], col, (f'=IF({y}>=2026,{pc}{rows["ye"]}*(1+{c}{rows["g"]}*oth_gmult),IF({PTK}="","",{PTK}))' if pc else f'=IF({PTK}="","",{PTK})')).number_format = "0.000"
        CX.cell(rows["main"], col, (f"=IF({y}>=2026,{c}{rows['ye']}-{pc}{rows['ye']},{c}{rows['site']})" if pc else f"={c}{rows['site']}")).number_format = "0.000"
    XRX[p] = rows; r += 1
    CX.cell(r, 1, "七家合計（主路徑調整含 xAI、其他）").font = BOLD; r += 1
    XT = {}
    ADJP = list(XR.values()) + list(XRX.values())
    POL_SITE = ("oai", "wyfi", "ant")
    for k, lab in (("gw", "甲2 年新增 IT GW（付款年；缺值以 甲 代入）"), ("on", "甲2 年新增 IT GW（上線年）"), ("site", "甲 年新增 IT GW"),
                   ("adj", "主路徑調整（2026–2030：各玩家主路徑 − 站點清單 − 折減；其他隨市場）"),
                   ("s_ailo", "敏感度：甲2 年新增（付款年；AI 占比 低）"), ("s_aihi", "敏感度：甲2 年新增（付款年；AI 占比 高）"),
                   ("s_laglo", "敏感度：甲2 年新增（付款年；lag_bldg 低）"), ("s_laghi", "敏感度：甲2 年新增（付款年；lag_bldg 高）")):
        CX.cell(r, 1, lab)
        for y in YEARS:
            c = YC[y]
            if k == "adj":
                # v0.4.0：只有站點證據的靠融資買方（OpenAI、WhiteFiber、Anthropic；頁尾）main − site＝−折減；v0.5.1：Anthropic 另加直接採購的 TPU（頁尾 ant_dir）
                f = f"=IF(AND({y}>=2026,{y}<={BU_LAST})," + "+".join(f"({c}{R_['main']}-{c}{R_['site']})" for R_ in ADJP) + "".join(f"-{c}@@PC_{q}@@" for q in POL_SITE) + f"+{c}@@ANTDIR@@,0)"
            elif k in ("site", "on"):
                f = "=" + "+".join(f"{c}{XR[p][k]}" for p in CAPP)
            else:   # 甲2 缺值（資本支出最早已知年之前）以 甲 代入
                f = "=" + "+".join(f'IF({c}{XR[p][k]}="",{c}{XR[p]["site"]},{c}{XR[p][k]})' for p in CAPP)
            CX.cell(r, YEARS.index(y) + 4, f).number_format = "0.000"
        XT[k] = r; r += 1
    # ---- v0.4.0：政治與融資折減（頁尾；既有列位不動）----
    r += 1
    CX.cell(r, 1, "v0.4.0 政治與融資折減（In S16；Assumed）：只作用 2029、2030 年；折減＝折減前年新增 × 比例；主路徑年新增＝折減前 − 折減").font = BOLD
    CX.cell(r, 14, "四大雲端用 pol_h_<年>、靠融資買方用 pol_c_<年>；中國與「其他」不折減；SiteOnly（Players）不折減。Andy 2026-12-16 選「改基準點值」（Decisions GL01-127）")
    r += 1
    # v0.5.1：Anthropic 直接採購的 TPU（In S19）。Broadcom 交貨 → IT 電力 → 上線年 → 扣掉已列在其他新雲的站點與新雲假設值
    AT = {}
    ATSITE = {2026: ("cp_w1_abern", "cp_w1_lmar26"), 2027: ("cp_neo_twf1", "cp_neo_barber", "cp_neo_lmar", "cp_w1_lmar_cb4", "cp_w1s_barber39"), 2028: ("cp_neo_twf2", "cpx_neo_hut8")}
    for k, lab, unit, note_ in (
            ("del", "Broadcom 當年交貨（累計值相減）", "GW", "In S19 atpu_cum_*；Interested-party"),
            ("it", "　換成 IT 電力（÷ 設施對 IT 倍數）", "GW", "Broadcom 未說明口徑；讀成 IT 電力時見高值"),
            ("onl", "　當年上線（lag_on、inv_on 同主路徑；2028 年把剩下的全部上線）", "GW", "同一批 GW 只上線一次：2026–2028 年合計＝累計交貨"),
            ("listed", "　扣：已列在其他新雲的 Anthropic 站點（Fluidstack、TeraWulf、Cipher、Hut 8）", "GW", "這些站點已在「其他新雲」算過；清單＝" + "、".join(k_ for v_ in ATSITE.values() for k_ in v_)),
            ("over", "　扣：其他新雲基準中沒有站點的假設值（可能就是同一批機房）", "GW", "Compare I 節 x6n_asm；2028 年才有值"),
            ("hi", "　對照：高值（In S19 atpu_hi_add）", "GW", "低值＝0"),
            ("dir", "Anthropic 直接採購 TPU：基準年新增（2027 年起；2026 年視為已在 Alphabet 自營機房內＝0）", "GW", "2026 年 Google 稱供 Anthropic 逾 1 GW（Interested-party），與 Broadcom 的 1 GW 分不開，所以 2026 年不另加；atpu_mode＝2 時改用高值")):
        AT[k] = r; CX.cell(r, 1, lab); CX.cell(r, 2, f"ant_{k}"); CX.cell(r, 3, unit); CX.cell(r, 14, note_); r += 1
    for i, y in enumerate(YEARS):
        c = YC[y]; col = i + 4; pc = YC.get(y - 1)
        f_ = dict.fromkeys(AT, "=0")
        if 2026 <= y <= 2028:
            f_["del"] = "=atpu_cum_2026" if y == 2026 else f"=atpu_cum_{y}-atpu_cum_{y - 1}"
            f_["it"] = f"={c}{AT['del']}/Players!{c}${FACR}"
            LI = "(lag_on/12+inv_on)"
            f_["onl"] = (f"=SUM({YC[2026]}{AT['it']}:{c}{AT['it']})-SUM({YC[2026]}{AT['onl']}:{pc}{AT['onl']})" if y == 2028 else
                         f"=(1-{LI})*{c}{AT['it']}" + (f"+{LI}*{pc}{AT['it']}" if y == 2027 else ""))
            f_["listed"] = "=" + "+".join(f'SUMIFS(Pipeline!$L${CR0}:$L${CR1},Pipeline!$A${CR0}:$A${CR1},"{k_}",Pipeline!$N${CR0}:$N${CR1},{y},Pipeline!$O${CR0}:$O${CR1},1)' for k_ in ATSITE[y])
            f_["over"] = f"=@@X6A_neo_{y}@@"
        if y >= 2026: f_["hi"] = f"=N(In!{IC[y]}{INROW['atpu_hi_add']})"
        base_ = f"MAX(0,{c}{AT['onl']}-{c}{AT['listed']}-{c}{AT['over']})" if y in (2027, 2028) else "0"
        if y >= 2026: f_["dir"] = f"=IF(atpu_mode=0,0,IF(atpu_mode=2,{c}{AT['hi']},{base_}))"
        for k, v in f_.items(): CX.cell(AT[k], col, v).number_format = "0.000"
    for p in POL_SITE:   # 只有站點證據的靠融資買方：主路徑＝Players 站點（Anthropic 另加直接採購的 TPU，v0.5.1）− 折減
        rows = {}
        dir_ = (lambda c: f"+{c}{AT['dir']}") if p == "ant" else (lambda c: "")
        for k, lab, unit in (("site", "甲 年新增 IT GW（Players；站點證據）", "GW"), ("main", "主路徑 年新增 IT GW（站點 − 折減）", "GW"), ("ye", "主路徑 年底 IT GW（Players 年底 − 累計折減）", "GW")):
            rows[k] = r; CX.cell(r, 1, f"{PN[p]}：{lab}"); CX.cell(r, 2, f"{p}_{k}"); CX.cell(r, 3, unit); r += 1
        for i, y in enumerate(YEARS):
            c = YC[y]; col = i + 4
            CX.cell(rows["site"], col, f"=Players!{c}{PR[p]['add']}").font = GREEN
            CX.cell(rows["main"], col, f"={c}{rows['site']}{dir_(c)}-{c}@@PC_{p}@@").number_format = "0.000"
            PTK = f"Players!{c}{PR[p]['tk']}"
            cum_ = f"+SUM($D{AT['dir']}:{c}{AT['dir']})" if p == "ant" else ""
            CX.cell(rows["ye"], col, f'=IF({PTK}="","",{PTK}{cum_}-SUM($D@@PC_{p}@@:{c}@@PC_{p}@@))').number_format = "0.000"
            PCBASE.setdefault(p, {})[y] = f"{c}{rows['site']}{dir_(c)}"
        XRO[p] = rows
    PCROW = {}
    for p in list(XR) + ["xai", "neo", "sov"] + list(POL_SITE):
        CX.cell(r, 1, f"{PN[p]}：政治與融資折減（折減前年新增 × 比例）"); CX.cell(r, 2, f"{p}_pcut"); CX.cell(r, 3, "GW")
        for i, y in enumerate(YEARS):
            n_ = polname(p, y)
            CX.cell(r, i + 4, f"=({PCBASE[p][y]})*{n_}*pol_on" if n_ else "=0").number_format = "0.000"
        PCROW[p] = r; r += 1
    CX.cell(r, 1, "政治與融資折減合計（四大雲端＋靠融資買方；IT GW）").font = BOLD; CX.cell(r, 2, "pcut_total"); CX.cell(r, 3, "GW")
    CX.cell(r, 14, "Deploy 用：2029、2030 年已含在主路徑調整內；2031–32＝0（不折減）")
    for i, y in enumerate(YEARS):
        CX.cell(r, i + 4, "=" + "+".join(f"{YC[y]}{PCROW[p]}" for p in PCROW)).number_format = "0.000"
    PCUT_TOT = r; r += 1
    PCUT_SX = {}
    for sx_, lab_ in (("_lo", "折減比例取低值（In S16 低欄；年新增區間的高端）"), ("_hi", "折減比例取高值（In S16 高欄；年新增區間的低端）")):
        CX.cell(r, 1, f"　敏感度：政治與融資折減合計，{lab_}"); CX.cell(r, 2, "pcut_total" + sx_); CX.cell(r, 3, "GW")
        for i, y in enumerate(YEARS):
            terms_ = [f"({PCBASE[p][y]})*{polname(p, y)}{sx_}*pol_on" for p in PCROW if polname(p, y)]
            CX.cell(r, i + 4, ("=" + "+".join(terms_)) if terms_ else "=0").number_format = "0.000"
        PCUT_SX[sx_] = r; r += 1
    CX.cell(r, 1, "　對照：v0.4.0 的四個折減比例全扣（四大雲端 2030 年 5%）"); CX.cell(r, 2, "pcut_total_old"); CX.cell(r, 3, "GW")
    for i, y in enumerate(YEARS):   # v0.5.0：只供三種做法並列，不進基準
        old_ = {("h", 2029): "pol_h_2029", ("h", 2030): "pol_h_2030_old", ("c", 2029): "pol_c_2029", ("c", 2030): "pol_c_2030"}
        terms_ = [f"({PCBASE[p][y]})*{old_[('h' if p in POL_H else 'c', y)]}" for p in PCROW if polname(p, y)]
        CX.cell(r, i + 4, ("=" + "+".join(terms_)) if terms_ else "=0").number_format = "0.000"
    PCUT_OLD = r; r += 1
    import re as _re0
    for _row in CX.iter_rows():
        for _c in _row:
            if isinstance(_c.value, str) and "@@PC_" in _c.value:
                _c.value = _c.value.replace("@@ANTDIR@@", str(AT["dir"]))
                _c.value = _re0.sub(r"@@PC_([a-z]+)@@", lambda m: str(PCROW[m.group(1)]), _c.value)
    CX_LAST = r
    CX.column_dimensions["A"].width = 44; CX.column_dimensions["N"].width = 50

    # ================= Deploy：需求情景 × 延遲情景（主路徑＋SiteOnly） =================
    DP["A1"] = ("Deploy — 市場總 GW（年底、年平均、年新增）基準（公告時程＋已確認延遲）。主路徑：2024–2025＝Pipeline（甲：園區＋實測）；2026–2030 Microsoft、Alphabet、Amazon、Meta、Nebius 用 甲2 上線年（各公司自己的 AI 占比），Oracle、CoreWeave 用個股模型容量（v0.5.0），xAI 用模型資本支出、"
                "其他隨市場（CapexGW 主路徑調整，差額視為年內均勻上線）；2028–29 年新增不乘 Siliconomics 顆數係數（v0.2.2 X2；原乘 A＝1）；2031–32 年新增＝前年年底 × g，g＝年底 GW 年增率由 2030 值線性收斂到 g_lt（GL01-07；v0.5.0 起 2030 年也由玩家加總）。v0.4.0 起主路徑 2029、2030 年另扣「政治與融資折減」（In S16，Assumed；本頁最下方三列）：g 與「前年年底 × g」走未折減鏈，2031–32 年新增不變（GL01-127）。"
                "SiteOnly＝只有 甲（站點證據）。")
    DP["A2"] = ("下游取用 2027 年後數值前看覆蓋率（WIF_Coverage_<yyyy>：有證據支撐的新增 GW ÷ 主路徑新增 GW；< 0.5 時 Checks WARN）。"
                "v0.2（工作單 20261104 V5）：三層只給基準（Andy 2026-11-02 15:58），需求 B、C 與延遲 D1、D2 的列已刪除；B 欄『基準』＝公告時程＋已確認延遲")
    hdr(DP, 3, ["項目", "口徑", ""] + [str(y) for y in YEARS] + ["說明"])
    r = 4; DR = {}
    def drow(key, lab, s, D, fy, fmt="0.000", fill=None, note=None):
        nonlocal r
        DP.cell(r, 1, lab); DP.cell(r, 2, "基準" if s == "A" else s); DP.cell(r, 3, "")
        for y in YEARS:
            cc = DP.cell(r, YEARS.index(y) + 4, fy(y)); cc.number_format = fmt
            if fill: cc.fill = fill
        if note: DP.cell(r, 14, note)
        DR[key] = r; r += 1
    drow("pipeadd", "Pipeline 基準年新增（毛額，未扣汰換；不含新納入存量；甲）", "", "", lambda y: f"=Pipeline!{YC[y]}{PA['addD0']}")
    drow("adj", "主路徑調整（CapexGW；2026–2030：各玩家主路徑 − 站點清單 − 折減；其他隨市場）", "", "", lambda y: f"=CapexGW!{YC[y]}{XT['adj']}")
    drow("stk", "新納入存量", "", "", lambda y: f"=Pipeline!{YC[y]}{AGG['stk']}")
    r += 1
    VAR = (("", "主路徑", True), ("_SO", "SiteOnly（只有 甲）", False))
    s = "A"; D = "D0"

    def retire_rows():
        """v0.2 V7：汰換列與淨新增列（主路徑；既有毛額列不改值）。v0.2.1 W2：新納入存量（2023 年底存量、2024–2025 新納入）平均攤到認列年與前 5 年共 6 個年份"""
        nonlocal r
        NA, YE = DR["naAD0"], DR["yeAD0"]
        STK = DR["stk"]
        drow("yr", "年份（計算用）", "A", "", lambda y: f"={y}", fmt="0")
        drow("vint", "汰換用裝機年份量：年新增毛額（2024 起；新納入存量另列，W2 攤到 6 個年份）" if RET_SPREAD else "汰換用裝機年份量（2023＝年底存量；2024 起＝年新增毛額＋新納入存量）", "A", "",
             (lambda y: "=0" if y == 2023 else f"={YC[y]}{NA}") if RET_SPREAD else (lambda y: f"={YC[y]}{YE}" if y == 2023 else f"={YC[y]}{NA}+{YC[y]}${DR['stk']}"),
             note="V7：每一年裝機視為同一年份（vintage）；v0.2.1 W2：新納入存量（含 2023 年底存量）攤到認列年 Y 與 Y−5…Y−1，汰換於 Y−5＋壽命 … Y＋壽命 各 1／6（站點或 In 無年份資料）")
        V = f"$D${DR['vint']}:$M${DR['vint']}"
        YR = f"$D${DR['yr']}:$M${DR['yr']}"; SV = f"$D${STK}:$M${STK}"
        NNV_ = f"Players!$D${NNVR}:$M${NNVR}"
        def ret(y, lf="life_ret", g=None):
            k = f"({y}-ROUND({lf},0)-2022)"
            base_ = f"INDEX({V},1,{k})"
            if g == "nnv": base_ += f"*INDEX({NNV_},1,{k})"
            elif g: base_ += f"*(1-INDEX({NNV_},1,{k}))*INDEX(Players!$D${MIXR[g]}:$M${MIXR[g]},1,{k})"
            flow = "0" if y == 2023 else f"IF({y}-ROUND({lf},0)>=2023,{base_},0)"
            if not RET_SPREAD:
                return f"={flow}"
            v_ = f"({y}-ROUND({lf},0))"
            sh = f"(({v_}>={YR}-5)*({v_}<={YR}))"
            # 獨立核對（v0.2.1）第 3 項：攤到前幾年的存量用「實際年份 v」的世代組合；v 早於 2023（Players 首年）一律歸最舊世代 H100、非 NVIDIA 占比用 2023 欄
            kv = f"MAX(1,{v_}-2022)"
            nnv_v = f"INDEX({NNV_},1,{kv})"
            if g is None: mult = "1"
            elif g == "nnv": mult = nnv_v
            else:
                mix_v = f"IF({v_}<2023,{1 if g == GENS[0] else 0},INDEX(Players!$D${MIXR[g]}:$M${MIXR[g]},1,{kv}))"
                mult = f"(1-{nnv_v})*{mix_v}"
            return f"={flow}+SUMPRODUCT({SV},{sh}*1)/6*{mult}"
        tmp = "" if RET_SPREAD else "（暫定）"
        drow("ret", f"汰換 IT GW{tmp}（壽命 life_ret 年；Assumed 5–7）", "A", "", ret,
             note=("V7：汰換＝t − 壽命 年的裝機量；新納入存量依 W2 攤到 6 個年份（v0.2.1；2025 年新納入 10.08 GW〔含中國 8.33〕於 2026–2031 各汰換 1／6）；世代別用實際年份（裝機年 v）的 Players 世代組合，v 早於 2023 歸 H100（最舊世代）" if RET_SPREAD else "V7：汰換＝t − 壽命 年的裝機量"))
        for g in GENS:
            drow("ret_" + g, f"　其中 NVIDIA {GEN_NAME[g]}", "A", "", lambda y, g=g: ret(y, g=g))
        drow("ret_nnv", "　其中 非 NVIDIA", "A", "", lambda y: ret(y, g="nnv"))
        drow("retchk", "　檢查：世代合計 − 汰換（須＝0）", "A", "", lambda y: f"=SUM({YC[y]}{DR['ret_' + GENS[0]]}:{YC[y]}{DR['ret_nnv']})-{YC[y]}{DR['ret']}", fmt="0.000000")
        drow("net", "年新增 IT GW（淨額＝毛額 − 汰換；不含新納入存量）", "A", "", lambda y: f"={YC[y]}{NA}-{YC[y]}{DR['ret']}", fill=KEY,
             note="V7：R4 比較讀淨額或毛額由 AI半導體 決定；毛額列名不變" + ("" if RET_SPREAD else "（2030–32 暫定）") + "。2032 年毛額 18.25 偏低是 g_lt 收斂假設（2030–32 年增率線性收斂到 g_lt）造成，不是證據；2032 淨新增為負由此而來")
        drow("ye_net", "年底在役 IT GW（淨額＝年底上線累計 − 累計汰換；v0.5.0）", "A", "", lambda y: f"={YC[y]}{YE}-SUM($D{DR['ret']}:{YC[y]}{DR['ret']})", fill=KEY,
             note="「年底上線」是歷年新增的累計，沒有扣掉壽命到期的設備；本列才是年底還在運轉的量")
        drow("ret_lo", "　敏感度：汰換（壽命 life_ret_lo 年）", "A", "", lambda y: ret(y, "life_ret_lo"))
        drow("ret_hi", "　敏感度：汰換（壽命 life_ret_hi 年）", "A", "", lambda y: ret(y, "life_ret_hi"))
    for sfx, vlab, use_adj in VAR:
        DP.cell(r, 1, f"■ {vlab}（基準）").font = Font(bold=True, size=12); r += 1
        ra_, rg_, rd_ = r, r + 1, r + 2
        # v0.4.0：主路徑另留「未折減鏈」（頁尾三列：折減、未折減年新增、未折減差額；先以 @@D_*@@ 代表列號，寫完頁尾後代換）。
        # g 與 2030–32 的「前年年底 × g」都走未折減鏈，折減只在 2029、2030 年各扣一次，不經 g 連帶壓低 2031–32。SiteOnly 無折減
        def yeprev(y, use_adj=use_adj):
            if use_adj:
                return f"(Pipeline!{YC[y - 1]}{PA['yeD0']}+SUM($E$@@D_dl0@@:{YC[y - 1]}@@D_dl0@@))"
            return f"(Pipeline!{YC[y - 1]}{PA['yeD0']}+SUM($E${rd_}:{YC[y - 1]}{rd_}))"
        def fadd(y, s=s, use_adj=use_adj):
            c = YC[y]
            base_ = f"({c}${DR['pipeadd']}+{c}${DR['adj']})" if use_adj else f"{c}${DR['pipeadd']}"
            if y == 2023: return "=0"
            if y <= 2027: return f"={base_}"
            if y <= BU_LAST: return f"={base_}"   # v0.5.0：2030 年也由各玩家加總（原＝前年年底 × 收斂中的年增率）；v0.2.2 X2：不再乘 Siliconomics 顆數係數（地位鏈：Wattonomics 在上游；原 SIF_UnitsCoef_A＝1，數值不變）
            if not use_adj and SO_SITE: return f"={base_}"   # v0.2 V6（K4 乙）：SiteOnly 2030–32 直接加總站點證據
            if use_adj: return f"={c}@@D_add0@@-{c}@@D_pcut@@"   # v0.4.0：未折減鏈（前年年底 × g）− 政治與融資折減
            return f"={yeprev(y)}*{c}{rg_}"
        drow(f"add{s}{sfx}", "年新增（基準，計算用）", s, D, fadd)
        def fg(y, use_adj=use_adj):
            if y < 2029: return '=""'
            L_ = BU_LAST if use_adj else 2029
            if y <= L_: return f"=IFERROR({YC[y]}{'@@D_add0@@' if use_adj else ra_}/{yeprev(y)},g_lt)"
            return f"=${YC[L_]}${rg_}+(g_lt-${YC[L_]}${rg_})*({y}-{L_})/{2032 - L_}"
        drow(f"g{s}{sfx}", "年底 GW 年增率 g（主路徑 2030 年以前＝年新增 ÷ 前一年底，2031–32 線性收斂到 g_lt；SiteOnly 自 2029）" + ("" if use_adj or not SO_SITE else "〔SiteOnly 2030–32 不用，K4 乙〕"), s, "", fg, "0.0%")
        drow(f"dl{s}{sfx}", "差額（相對 Pipeline 基準年新增；均勻上線）", s, "", lambda y, sfx=sfx: "=0" if y == 2023 else f"={YC[y]}{DR['add' + s + sfx]}-{YC[y]}${DR['pipeadd']}")
        def fye(z, sfx=sfx):
            return f"=Pipeline!{YC[z]}{PA['yeD0']}+SUMPRODUCT($E${DR['dl' + s + sfx]}:$M${DR['dl' + s + sfx]},Pipeline!$E${FRAC['D0'][z]}:$M${FRAC['D0'][z]})"
        drow(f"ye{s}{D}{sfx}", "年底上線 IT GW", s, D, fye, fill=KEY)
        DP.cell(DR[f"ye{s}{D}{sfx}"], 1).font = BOLD
        drow(f"avg{s}{D}{sfx}", "年平均 IT GW", s, D, lambda y, sfx=sfx: '=""' if y == 2023 else f"=({YC[y - 1]}{DR['ye' + s + D + sfx]}+{YC[y]}{DR['ye' + s + D + sfx]})/2")
        drow(f"na{s}{D}{sfx}", "年新增 IT GW（毛額，未扣汰換〔汰換列 v0.2〕；不含新納入存量）", s, D,
             lambda y, sfx=sfx: "=0" if y == 2023 else f"={YC[y]}{DR['ye' + s + D + sfx]}-{YC[y - 1]}{DR['ye' + s + D + sfx]}-{YC[y]}${DR['stk']}")
        if use_adj and RETIRE:
            retire_rows()
        r += 1
    DP.cell(r, 1, "覆蓋率（有證據支撐的年新增 ÷ 主路徑年新增；基準；MIN 1；主路徑 ≤ 0 時＝1）").font = BOLD
    for y in YEARS:
        c = YC[y]
        DP.cell(r, YEARS.index(y) + 4, f'=IF({y}<=2025,1,IF({c}{DR["naAD0"]}<=0,1,MIN(1,MAX(0,{c}{DR["naAD0_SO"]})/{c}{DR["naAD0"]})))').number_format = "0.00"
    DR["cov"] = r; r += 1
    DP.cell(r, 1, "覆蓋率（含電力證據路徑：SiteOnly 年新增＋T2 納入＝2 的已核准供電合約列；基準；MIN 1）").font = BOLD
    for y in YEARS:
        c = YC[y]
        DP.cell(r, YEARS.index(y) + 4, f'=IF({y}<=2025,1,IF({c}{DR["naAD0"]}<=0,1,MIN(1,MAX(0,{c}{DR["naAD0_SO"]}+Pipeline!{c}{AGG["pwr"]})/{c}{DR["naAD0"]})))').number_format = "0.00"
    DR["covp"] = r; r += 2
    DP.cell(r, 1, "對外發布：只有基準（公告時程＋已確認延遲）；Interface 名稱 WIF_MktGW_<YE|Avg|Add>_<yyyy>（v0.2 新別名）與舊名 *_A_D0_*（A_D0 為舊名，v0.3 刪）同值").font = BOLD
    # ---- v0.4.0：政治與融資折減與未折減鏈（頁尾；既有列位不動）----
    r += 2
    DP.cell(r, 1, "v0.4.0 政治與融資折減（In S16；Assumed）與未折減鏈（計算用）").font = BOLD; r += 1
    _ra, _rg = DR["addA"], DR["gA"]
    drow("pcut", "政治與融資折減（CapexGW 合計；2029、2030 年；2029 年已含在主路徑調整內）", "A", "", lambda y: f"=CapexGW!{YC[y]}{PCUT_TOT}",
         note="各玩家折減前年新增 × In S16 比例；主路徑 2029、2030 年新增＝未折減 − 本列；2031–32 不折減")
    drow("add0A", "未折減年新增（2029 以前＝年新增＋折減；2030–32＝未折減前年年底 × g）", "A", "",
         lambda y: "=0" if y == 2023 else (f"={YC[y]}{_ra}+{YC[y]}{DR['pcut']}" if y <= BU_LAST else
                                             f"=(Pipeline!{YC[y - 1]}{PA['yeD0']}+SUM($E$@@D_dl0@@:{YC[y - 1]}@@D_dl0@@))*{YC[y]}{_rg}"))
    drow("dl0A", "未折減差額（相對 Pipeline 基準年新增）", "A", "", lambda y: "=0" if y == 2023 else f"={YC[y]}{DR['add0A']}-{YC[y]}${DR['pipeadd']}")
    drow("addnopol", "對照：完全不扣折減的年新增 IT GW（v0.5.0；不隨 pol_on 改變）", "A", "", lambda y: f"={YC[y]}{DR['naAD0']}+{YC[y]}{DR['pcut']}")
    drow("addpolold", "對照：v0.4.0 四個折減比例全扣的年新增 IT GW（v0.5.0）", "A", "", lambda y: f"={YC[y]}{DR['naAD0']}+{YC[y]}{DR['pcut']}-CapexGW!{YC[y]}{PCUT_OLD}")
    drow("addxcn", "年新增 IT GW，不含中國（v0.5.0；毛額）", "A", "", lambda y: f"={YC[y]}{DR['naAD0']}-N(Players!{YC[y]}{PR['cn']['add']})", fill=KEY, note="中國多為國產晶片，不會變成 NVIDIA 等供應鏈的訂單；中國數字為 Rystad 單一來源推估，2027 年起為 Assumed 路徑")
    drow("yexcn", "年底上線 IT GW，不含中國（v0.5.0；毛額累計）", "A", "", lambda y: f"={YC[y]}{DR['yeAD0']}-N(Players!{YC[y]}{PR['cn']['tk']})", fill=KEY)
    drow("addpollo", "年新增 IT GW 區間低端（折減比例取高值；只 2029、2030 年不同於基準）", "A", "",
         lambda y: f"={YC[y]}{DR['naAD0']}+{YC[y]}{DR['pcut']}-CapexGW!{YC[y]}{PCUT_SX['_hi']}", fill=KEY, note="＝基準年新增＋基準折減 − 高折減；折減比例為 Assumed，區間只反映折減比例的低／高，不含其他不確定性")
    drow("addpolhi", "年新增 IT GW 區間高端（折減比例取低值；負值＝比現行外推更高）", "A", "",
         lambda y: f"={YC[y]}{DR['naAD0']}+{YC[y]}{DR['pcut']}-CapexGW!{YC[y]}{PCUT_SX['_lo']}", fill=KEY)
    _dtok = {"pcut": DR["pcut"], "add0": DR["add0A"], "dl0": DR["dl0A"]}
    import re as _re1
    for _row in DP.iter_rows():
        for _c in _row:
            if isinstance(_c.value, str) and "@@D_" in _c.value:
                _c.value = _re1.sub(r"@@D_([a-z0-9]+)@@", lambda m: str(_dtok[m.group(1)]), _c.value)
    DP_LAST = r + 1
    DP.column_dimensions["A"].width = 46
    for col in "BC": DP.column_dimensions[col].width = 6
    DP.column_dimensions["N"].width = 30

    # ================= C0：由下而上 vs 第三方 =================
    C0["A1"] = ("C0 — 市場總 GW：由下而上（Pipeline D0＝Σ 營運者，IT GW）vs 第三方總量（設施 ÷ IF_FacilityGW 換成 IT）。兩讀並列：(a) 由下而上含中國；"
                "(b) 不含中國（假設 Epoch『Other』已含中國買家晶片，C 段 A#116）。第三方只作佐證、不校準；雙方皆 Verified 才判『對得上／偏差』，否則『證據不足（帶內／帶外）』")
    C0["A2"] = ("注意（C 段 6.4）：Epoch 由晶片 × 約 2.5 到設施；本庫晶片 × k_chip2it（基準 1.85）× 1.2＝2.22。倍數未統一前，比值接近 1 不代表由下而上與 Epoch 吻合。"
                "晶片合約（AMD、Broadcom、NVIDIA）不入 C0（Requests R4）")
    hdr(C0, 3, ["項目", "來源鍵", "口徑"] + [str(y) for y in YEARS] + ["說明"])
    r = 4
    BUR = {}
    for k, lab, f in (("a", "(a) 由下而上 年底 IT GW（含中國；Pipeline D0）", lambda c: f"=Pipeline!{c}{PA['yeD0']}"),
                      ("alo", "　(a) 低（Players 低列合計）", lambda c: f"=Players!{c}{TOT['lo']}"),
                      ("ahi", "　(a) 高（Players 高列合計）", lambda c: f"=Players!{c}{TOT['hi']}"),
                      ("b", "(b) 由下而上 年底 IT GW（不含中國）", lambda c: f"={c}{BUR['a']}-N(Players!{c}{PR['cn']['tk']})"),
                      ("blo", "　(b) 低", lambda c: f"={c}{BUR['alo']}-N(Players!{c}{PR['cn']['lo']})"),
                      ("bhi", "　(b) 高", lambda c: f"={c}{BUR['ahi']}-N(Players!{c}{PR['cn']['hi']})")):
        C0.cell(r, 1, lab); C0.cell(r, 2, "BU" + k)
        if k in ("a", "b"): C0.cell(r, 1).font = BOLD
        for y in YEARS: C0.cell(r, YEARS.index(y) + 4, f(YC[y])).number_format = "0.000"
        BUR[k] = r; r += 1
    C0.cell(r, 1, "有值玩家數（共 %d 列）" % len(PK))
    for y in YEARS: C0.cell(r, YEARS.index(y) + 4, f"=Players!{YC[y]}{TOT['cnt']}")
    r += 2
    C0R = {}
    for o in seed["thirdparty"]:
        ir = INROW[o["key"]]
        C0.cell(r, 1, o["label"]).font = BOLD; C0.cell(r, 2, o["key"]); C0.cell(r, 3, f"=In!C{ir}")
        r += 1
        C0.cell(r, 1, "　原值（GW）")
        for y in YEARS: C0.cell(r, YEARS.index(y) + 4, f'=IF(In!{IC[y]}{ir}="","",In!{IC[y]}{ir})').font = GREEN
        rv = r; r += 1
        C0.cell(r, 1, "　換算後 IT GW（設施 ÷ IF_FacilityGW）")
        for y in YEARS:
            c = YC[y]
            C0.cell(r, YEARS.index(y) + 4, f'=IF({c}{rv}="","",IF(In!$C${ir}="設施",{c}{rv}/Players!{c}${FACR},{c}{rv}))').number_format = "0.000"
        rc = r; r += 1
        for rd_, lab in (("a", "(a) 含中國"), ("b", "(b) 不含中國")):
            C0.cell(r, 1, f"　比值 {lab}（由下而上 ÷ 第三方；括號＝低–高）")
            for y in YEARS:
                c = YC[y]
                C0.cell(r, YEARS.index(y) + 4, f'=IF(OR({c}{rc}="",N({c}{rc})=0),"",{c}${BUR[rd_]}/{c}{rc})').number_format = "0.00"
            rr_ = r; r += 1
            C0.cell(r, 1, f"　比值區間 {lab}")
            for y in YEARS:
                c = YC[y]
                C0.cell(r, YEARS.index(y) + 4, f'=IF(OR({c}{rc}="",N({c}{rc})=0),"",TEXT({c}${BUR[rd_ + "lo"]}/{c}{rc},"0.00")&"–"&TEXT({c}${BUR[rd_ + "hi"]}/{c}{rc},"0.00"))')
            r += 1
            C0.cell(r, 1, f"　狀態 {lab}")
            for y in YEARS:
                c = YC[y]
                C0.cell(r, YEARS.index(y) + 4,
                        f'=IF({c}{rr_}="","無資料",IF(AND(In!$E${ir}="Verified",FALSE),IF(ABS({c}{rr_}-1)<=tolband,"對得上","偏差"),"證據不足（"&IF(ABS({c}{rr_}-1)<=tolband,"帶內","帶外")&"）"))')
            C0.cell(r, 14, "由下而上為混合標記（Derived），v0.1 一律不判『對得上』")
            C0R[(o["key"], rd_)] = (rr_, r); r += 1
        r += 1
    C0_LAST = r
    C0.column_dimensions["A"].width = 48; C0.column_dimensions["N"].width = 40
    for y in YEARS: C0.column_dimensions[YC[y]].width = 13

    # ================= C1：資本支出對帳 =================
    C1["A1"] = ("C1 — 資本支出對帳：瓦帳推算＝Σ 世代 新增 IT GW × TK IF_CapexIT（每 IT GW；上線年入帳）＋ IF_CapexFacility（提前 lag_bldg 月入帳）；"
                "非 NVIDIA 部分＝持有比 IF_NonNV_Hold_* × VR200 每 GW；＋非 AI 資本支出（In Y3）；曆年按財年結束月換算成財年 vs 個股模型（In Y2）。"
                "第一個已知年的存量不計資本支出；2031–32 廠房缺次年上線量，偏低")
    C1["A2"] = ("MSFT、GOOGL、AMZN、META、ORCL、CRWV、NBIS 與 xAI 2026 起標『同源（不對帳）』（v0.1.8 起；原 2027）：主路徑 2026 起的 GW 由同一份資本支出推得（CapexGW 甲2，讀 In Y9），再與資本支出比對是循環；"
                "只有 2024–2025（GW 來自園區與實測）做真對帳。本頁比值仍以 甲（SiteOnly）對 In Y2 計算，供參考（In Y2 保留作 C1／Compare 對照，工作單 20261102 E7）")
    hdr(C1, 3, ["項目", "玩家", "單位"] + [str(y) for y in YEARS] + ["可能原因／說明"])
    r = 4
    C1.cell(r, 1, "廠房提前入帳權重（lag_bldg 月 → l＝月/12；0≤l≤2）").font = BOLD; r += 1
    C1.cell(r, 1, "w0（上線當年）"); C1.cell(r, 4, "=MAX(0,1-lag_bldg/12)").number_format = "0.00"; W0 = f"$D${r}"; r += 1
    C1.cell(r, 1, "w1（前一年）"); C1.cell(r, 4, "=MAX(0,MIN(lag_bldg/12,2-lag_bldg/12))").number_format = "0.00"; W1 = f"$D${r}"; r += 1
    C1.cell(r, 1, "w2（前兩年）"); C1.cell(r, 4, "=MAX(0,MIN(1,lag_bldg/12-1))").number_format = "0.00"; W2 = f"$D${r}"; r += 1
    C1.cell(r, 1, "NVIDIA 每 IT GW IT capex（世代加權，US$B）")
    for y in YEARS:
        c = YC[y]
        C1.cell(r, YEARS.index(y) + 4, "=" + "+".join(f"Players!{c}{MIXR[g]}*TK_CapexIT_{g}" for g in GENS)).number_format = "0.00"
    NVIT = r; r += 1
    C1.cell(r, 1, "NVIDIA 每 IT GW 廠房 capex（世代加權，US$B）")
    for y in YEARS:
        c = YC[y]
        C1.cell(r, YEARS.index(y) + 4, "=" + "+".join(f"Players!{c}{MIXR[g]}*TK_CapexFacility_{g}" for g in GENS)).number_format = "0.00"
    NVFAC = r; r += 2
    PLAT = {p["key"]: p["nnv_plat"] for p in P}
    REASON = {"msft": "未含融資租賃（10-K 另計）；租用 neocloud 容量（約 1.1 GW）不在資本支出；非 AI 待證據；財年 MW 置於曆年（GL01-04）",
              "googl": "TPU 每 GW 成本以持有比近似；含非 AI（搜尋、YouTube 等）；Epoch 推估 MW",
              "amzn": "資本支出含零售物流（非 AWS）；Trainium 每 GW 成本以持有比近似",
              "orcl": "Stargate 站點多為承租（房東資本支出）；財年 5 月；MW 為模型路徑",
              "crwv": "建物多為房東（Core Scientific、Galaxy）承租；公司資本支出含預付",
              "nbis": "自建＋承租混合；connected 口徑未說明",
              "wyfi": "共識資本支出未取得",
              "meta": "Hyperion、El Paso 為 80/20 合資，資本支出不在 Meta 帳上；含融資租賃本金；租用 CoreWeave、Nebius、Crusoe 不在資本支出",
              "xai": "SpaceX 合併報表未取得；表後發電資本支出另計"}
    C1R = {}
    for p in PK:
        rows = PR[p]; plat = PLAT[p]
        cr = INROW[f"cap_{p}"]; nr = INROW[f"nai_{p}"]
        fye = FYE.get(p, "12")
        C1.cell(r, 1, PN[p]).font = BOLD; C1.cell(r, 2, p); C1.cell(r, 14, REASON.get(p, "個股模型待證據"))
        r += 1
        ra = r
        C1.cell(r, 1, "　IT 資本支出（上線年）"); C1.cell(r, 3, "US$B")
        for y in YEARS:
            c = YC[y]
            C1.cell(r, YEARS.index(y) + 4, f"=Players!{c}{rows['add']}*((1-Players!{c}{rows['nnv']})*{c}${NVIT}+Players!{c}{rows['nnv']}*TK_NonNV_Hold_{plat}*TK_CapexIT_VR200)").number_format = "0.0"
        r += 1; rb = r
        C1.cell(r, 1, "　廠房資本支出（按上線年）"); C1.cell(r, 3, "US$B")
        for y in YEARS:
            c = YC[y]
            own_ = f"*CapexGW!{c}{XR[p]['own']}" if p in LEASEP and p in XR else ""   # v0.2 V1：承租玩家只計自付廠房
            C1.cell(r, YEARS.index(y) + 4, f"=Players!{c}{rows['add']}*((1-Players!{c}{rows['nnv']})*{c}${NVFAC}+Players!{c}{rows['nnv']}*TK_NonNV_Hold_{plat}*TK_CapexFacility_VR200){own_}").number_format = "0.0"
        r += 1; rc = r
        C1.cell(r, 1, "　廠房資本支出（入帳曆年，提前 lag_bldg）"); C1.cell(r, 3, "US$B")
        for y in YEARS:
            t = [f"{YC[y]}{rb}*{W0}"]
            if y + 1 in YC: t.append(f"{YC[y + 1]}{rb}*{W1}")
            if y + 2 in YC: t.append(f"{YC[y + 2]}{rb}*{W2}")
            C1.cell(r, YEARS.index(y) + 4, "=" + "+".join(t)).number_format = "0.0"
        r += 1; rd = r
        C1.cell(r, 1, "　瓦帳推算 AI 資本支出（曆年）"); C1.cell(r, 3, "US$B")
        for y in YEARS: C1.cell(r, YEARS.index(y) + 4, f"={YC[y]}{ra}+{YC[y]}{rc}").number_format = "0.0"
        r += 1; re_ = r
        C1.cell(r, 1, "　瓦帳推算資本支出（財年；含非 AI）"); C1.cell(r, 3, "US$B")
        for y in YEARS:
            c = YC[y]
            prev = f"+{YC[y - 1]}{rd}*(12-{fye})/12" if y - 1 in YC else ""
            C1.cell(r, YEARS.index(y) + 4, f"={c}{rd}*{fye}/12{prev}+N(In!{IC[y]}{nr})").number_format = "0.0"
        r += 1; rf = r
        C1.cell(r, 1, "　個股模型資本支出（財年；In Y2）"); C1.cell(r, 3, "US$B")
        for y in YEARS: C1.cell(r, YEARS.index(y) + 4, f'=IF(In!{IC[y]}{cr}="","",In!{IC[y]}{cr})').font = GREEN
        r += 1; rg = r
        C1.cell(r, 1, "　比值（瓦帳 ÷ 個股模型）"); C1.cell(r, 3, "x")
        for y in YEARS:
            c = YC[y]
            C1.cell(r, YEARS.index(y) + 4, f'=IF(OR({c}{rf}="",N({c}{rf})=0),"",{c}{re_}/{c}{rf})').number_format = "0.00"
        r += 1
        C1.cell(r, 1, "　狀態"); C1.cell(r, 3, "—")
        for y in YEARS:
            c = YC[y]
            C1.cell(r, YEARS.index(y) + 4,
                    '="同源（不對帳）"' if (p in ("msft", "googl", "amzn", "meta", "orcl", "crwv", "nbis", "xai") and y >= 2026) else
                    f'=IF({c}{rg}="","無個股值",IF({c}{re_}=0,"瓦帳無新增",IF(AND(In!$E${cr}="Verified",FALSE),IF(ABS({c}{rg}-1)<=tolband,"對得上","偏差"),"證據不足（"&IF(ABS({c}{rg}-1)<=tolband,"帶內","帶外")&"）")))')
        C1R[p] = dict(gl=re_, model=rf, ratio=rg, st=r); r += 2
    C1_LAST = r
    C1.column_dimensions["A"].width = 44; C1.column_dimensions["N"].width = 70
    for y in YEARS: C1.column_dimensions[YC[y]].width = 13

    # ================= Compare：瓦帳 vs Siliconomics 成本等值 GW；敏感度 =================
    CP["A1"] = (f"Compare — 瓦帳年新增 IT GW（主路徑與 SiteOnly；基準）vs Siliconomics SIF_DeployGW_Base（{ssrc['version']} 基準；成本等值 IT GW：AI IT 資本支出 ÷ 每 IT GW IT capex；出貨年）。"
                "兩者口徑不同，只並列、不校準。下半部為敏感度（xAI 宣稱、AI 占比、lag_bldg）、F 節 NVIDIA 對帳點、G 節供給上限、H 節三層基準協調（v0.3.1）")
    hdr(CP, 3, ["項目", "口徑", ""] + [str(y) for y in YEARS] + ["說明"])
    r = 4; CPR = {}
    s = "A"
    CP.cell(r, 1, "Siliconomics 部署 GW（成本等值；基準）"); CP.cell(r, 2, "基準")
    for y in (2026, 2027, 2028, 2029): CP.cell(r, YEARS.index(y) + 4, f"={sv('SIF_DeployGW_Base', y)}").number_format = "0.00"
    CP.cell(r, 14, f"SIL_In SIF_DeployGW_Base（Siliconomics {ssrc['version']} 基準；IT 電力；出貨年；規劃書 r1）")
    CPR["sil" + s] = r; r += 1
    for sfx, vl in (("", "主路徑"), ("_SO", "SiteOnly")):
        D = "D0"
        CP.cell(r, 1, f"瓦帳 年新增 IT GW（淨；{vl}）"); CP.cell(r, 2, "基準")
        for y in YEARS: CP.cell(r, YEARS.index(y) + 4, f"=Deploy!{YC[y]}{DR['na' + s + D + sfx]}").number_format = "0.00"
        CP.cell(r, 14, "列名沿用（AI半導體 r4_bridge 依列名讀取）；值為毛額（未扣汰換），淨額見 Deploy 汰換列")
        CPR[f"gl{s}{D}{sfx}"] = r; r += 1
        CP.cell(r, 1, f"比值（瓦帳 {vl} ÷ Siliconomics）"); CP.cell(r, 2, "基準")
        for y in (2026, 2027, 2028, 2029):
            c = YC[y]; CP.cell(r, YEARS.index(y) + 4, f'=IF(N({c}{CPR["sil" + s]})=0,"",{c}{CPR["gl" + s + "D0" + sfx]}/{c}{CPR["sil" + s]})').number_format = "0.00"
        CPR["r" + s + sfx] = r; r += 1
    r += 1
    CP.cell(r, 1, "敏感度（基準年底 IT GW；主路徑）").font = BOLD; r += 1
    CP.cell(r, 1, "主路徑 年底 IT GW"); CP.cell(r, 2, "基準")
    for y in YEARS: CP.cell(r, YEARS.index(y) + 4, f"=Deploy!{YC[y]}{DR['yeAD0']}").number_format = "0.00"
    SB = r; r += 1
    xi = INROW["tgt_xai_27"]
    CP.cell(r, 1, "主路徑 ＋ xAI 宣稱增量（2027 年底 10 GW − 主路徑 xAI；2028 起持平）"); CP.cell(r, 2, "基準")
    for y in YEARS:
        c = YC[y]
        f = f"={c}{SB}" if y < 2027 else f"={c}{SB}+MAX(0,tgt_xai_27-N(Players!{YC[2027]}{PR['xai']['tk']}))"
        CP.cell(r, YEARS.index(y) + 4, f).number_format = "0.00"
    CP.cell(r, 14, f"In 第 {xi} 列（B#46；Interested-party 單一說法，不入主路徑）"); CPR["sxai"] = r; r += 1
    for k, lab in (("s_ailo", "AI 占比 低（ai_sh_lo、ai_amzn_lo）"), ("s_aihi", "AI 占比 高"), ("s_laglo", "lag_bldg 低（12 月）"), ("s_laghi", "lag_bldg 高（24 月）")):
        CP.cell(r, 1, f"主路徑（{lab}）"); CP.cell(r, 2, "基準")
        for y in YEARS:
            c = YC[y]
            if y < 2026:
                f = f"={c}{SB}"
            else:
                zs = [z for z in range(2026, BU_LAST + 1) if z <= y]
                f = f"={c}{SB}+" + "+".join(f"(CapexGW!{YC[z]}{XT[k]}-CapexGW!{YC[z]}{XT['gw']}" + "".join(f"-(N(CapexGW!{YC[z]}{XR[p_][k]})-N(CapexGW!{YC[z]}{XR[p_]['gw']}))" for p_ in OWNMW) + ")" for z in zs)   # v0.5.2：Oracle、CoreWeave 主路徑用容量，不隨 AI 占比或廠房提前月數變
            CP.cell(r, YEARS.index(y) + 4, f).number_format = "0.00"
        CP.cell(r, 14, "2026–2030 甲2 年新增（付款年）差額累加（近似：未經上線年平移；2031 起不再傳遞到收斂規則）"); CPR[k] = r; r += 1
    r += 1
    for t_ in ("差額原因（v0.1 第 3 階段）：",
              "1. 出貨年 ≠ 上線年：Siliconomics 是出貨（資本支出）年的成本等值 GW；瓦帳是上線年，建物提前 lag_bldg 入帳。",
              "2. 覆蓋：SiteOnly 只有站點證據（雲端大廠不公布遠期園區；『未找到』不等於『不存在』），2026 起主路徑七家改用 甲2 上線年（CapexGW，v0.1.8）、xAI 用模型資本支出、其他隨市場成長。其餘玩家（新雲、主權、中國）仍只有 甲。",
              "3. 成本等值 vs 實體：Siliconomics 以 NVIDIA 每 GW 成本換算 ASIC 支出，ASIC 實體 GW 被低估約 0.3–4.3 GW（2026；規劃書第 6 節第 1 點）。",
              "4. 中國：Siliconomics 顆數含中國出貨（H200 等），瓦帳中國為 Rystad 容量 × AI 占比。"):
        CP.cell(r, 1, t_); r += 1
    # ---- F. NVIDIA 資料中心營收對帳點（v0.1.9；工作單 20261102 F4–F6；只並列、不校準，不改基準） ----
    r += 1
    RY = (2025, 2026, 2027)
    CP.cell(r, 1, "F. NVIDIA 資料中心營收對帳點（v0.1.9；2025–2027；只並列、不校準、不入基準。Andy 11-02 16:22：差很大時各層先用自己的數字，上游先更新再對帳）").font = BOLD; r += 1
    hdr(CP, r, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"]); r += 1
    NVR = {}

    def nrow(key, label, unit, fdict, note="", fmt="0.00"):
        nonlocal r
        CP.cell(r, 1, label); CP.cell(r, 2, key); CP.cell(r, 3, unit)
        for y, f in fdict.items():
            c = CP.cell(r, YEARS.index(y) + 4 if isinstance(y, int) else 4, f); c.number_format = fmt
        CP.cell(r, 14, note); NVR[key] = r; r += 1

    CP.cell(r, 1, "F1. 每 IT GW NVIDIA 內容（$B/GW；分世代；純量放 D 欄）").font = BOLD; r += 1
    nrow("nv_sh", "NVIDIA 占 GB300 機架價比（Derived）", "x", {"s": "=72*SIL_nv_content/(1000*TK_RackPrice_GB300)"},
         "＝每架 72 顆 × Siliconomics nv_content（每顆 NVIDIA 內容，GB300）÷ TK IF_RackPrice GB300（$M/架）；Siliconomics R4 橋接 nvc_gb_tk 20.84＝TK IF_GPUsPerGW GB300 × nv_content，本列把同一個數拆成機架價 × 占比", "0.000")
    for g in GENS:
        if NVCG:
            sg = {"VR200": "VR200"}.get(g, g)
            f, note = f"=SIL_NVContentGW_{sg}", f"v0.3.1 W-3：Siliconomics {ssrc['version']} SIF_NVContentGW_{sg}（R7 營收口徑，決策 S44；低 SIL_NVContentGW_{sg}_lo、高 _hi）" + ("；VR200 每 IT GW NVIDIA 營收 低 19.67／基準 26.13／高 29.30（v0.18；2026、2027 同值）" if g == "VR200" else "")
            nrow(f"nvc_{g}", f"每 IT GW NVIDIA 內容：{GEN_NAME[g]}", "$B/GW", {"s": f}, note)
            if g == "VR200":
                nrow("nvc_VR200_26", "每 IT GW NVIDIA 內容：VR200 NVL72（2026 HBM 價；2026 年用）", "$B/GW", {"s": "=SIL_NVContentGW_VR200_26"}, "v0.3 Y2：SIF_NVContentGW_VR200_26")
            continue
        if g == "GB300":
            f, note = "=TK_GPUsPerGW_GB300*SIL_nv_content/1E6", "Derived：TK IF_GPUsPerGW GB300 × SIL nv_content ÷ 1E6（與 Siliconomics R4 橋接 In nvc_gb_tk 同法同值）"
        elif g in ("H100", "GB200"):
            f, note = f"=TK_RacksPerGW_{g}*TK_RackPrice_{g}*$D${NVR['nv_sh']}/1000", "Analogy：TK IF_RacksPerGW × IF_RackPrice × GB300 的 NVIDIA 占比（假設 NVIDIA 占機架價比與 GB300 相同）"
        else:
            f, note = f"=$D${NVR['nvc_GB300']}", "Assumed〔VR200 未拆分：TK 無權威分世代值〕→ 用 GB300 值（工作單 F5）。markets/chip_bridge v0.2.2 Bridge 第 44 列已有 VR200 拆分 23.47（2026 HBM 價）／21.85（2027 HBM 價、NVIDIA 吸收），屬 AI半導體產品、非 TK，只列備忘（下方備忘列）；Requests R7 請 Tokenomics 採用權威分世代值"
        nrow(f"nvc_{g}", f"每 IT GW NVIDIA 內容：{GEN_NAME[g]}", "$B/GW", {"s": f}, note)
    for g in ("VR200", "RU"):
        nrow(f"nvcm_{g}", f"（備忘）{GEN_NAME[g]} 若沿用 GB300 的 NVIDIA 占比", "$B/GW", {"s": f"=TK_RacksPerGW_{g}*TK_RackPrice_{g}*$D${NVR['nv_sh']}/1000"},
             "只作備忘，不進 (5)：VR200 機架價含約 $1M NAND 等非 NVIDIA 內容（markets/chip_bridge），占比不能直接沿用")

    for px, title in (("w", "F2. Wattonomics 基準（公告時程＋已確認延遲）"), ("s", f"F3. Siliconomics 基準（{ssrc['version']}；出貨年直接讀 SIF_DeployGW_Base；v0.2.2 X3，AI半導體 11-03 回執建議；只作參考）")):
        CP.cell(r, 1, title).font = BOLD; r += 1
        if px == "w":
            nrow("w1", "(1) Wattonomics 上線年新增 IT GW（基準；毛額）", "GW", {y: f"=Deploy!{YC[y]}{DR['naAD0']}" for y in (2025, 2026, 2027, 2028)},
                 "Deploy 基準年新增（毛額；2028 欄只供 (2) 使用）")
            ys = RY
        else:
            nrow("s1", "(1) Siliconomics 部署 GW（出貨年；成本等值；SIF_DeployGW_Base）", "GW", {y: f"={sv('SIF_DeployGW_Base', y)}" for y in (2026, 2027)},
                 "v0.2.2 X3：不再走上線年往返換算（往返會重複計入上線延遲與庫存調整；AI半導體 11-03 回執第 2 節）。In S8 sil_r1_on 不再使用（保留作紀錄）")
            ys = (2026, 2027)
        o = NVR[px + "1"]
        MIRR = lambda ref_y, ref_n: f"(1-lag_on/12-inv_on)*{ref_y}+(lag_on/12+inv_on)*{ref_n}"
        if px == "w" and NV_V4:
            # v0.2 V4（2027 診斷「現在可做」1–3）：七家與 xAI 直接用付款年 GW；其餘逐家以上線年鏡像式反推；NVIDIA GW 逐家（各家非 NVIDIA 占比；中國 NVIDIA 占比 0）
            CP.cell(r, 1, "　F2a. 逐家出貨年 GW 與 NVIDIA 出貨 GW（v0.2 V4）").font = BOLD; r += 1
            SH = {}; NVG = {}; ONL = {}
            KNOWN = [q for q in PK if f"nnv_{q}" in INROW] + ["cn"]
            RESTP = [q for q in PK if q not in KNOWN]
            for q in PK:
                if q in XR:
                    on_ = lambda y, q=q: f"CapexGW!{YC[y]}{XR[q]['main']}"
                    sh_ = lambda y, q=q: f"=CapexGW!{YC[y]}{XR[q]['ship']}"; how = "設備出貨年 GW（CapexGW；有個股模型容量者由個股模型容量推得，其餘＝甲2 付款年）"
                elif q == "xai":
                    on_ = lambda y, q=q: f"CapexGW!{YC[y]}{XRX[q]['main']}"
                    sh_ = lambda y, q=q: f"=CapexGW!{YC[y]}{XRX[q]['x']}"; how = "付款年 GW（SpaceX 模型資本支出推得，缺值以 甲 代入）"
                else:
                    on_ = (lambda y, q=q: f"CapexGW!{YC[y]}{(XRX.get(q) or XRO[q])['main']}") if (q in XRX or q in XRO) else (lambda y, q=q: f"Players!{YC[y]}{PR[q]['add']}")
                    sh_ = lambda y, on_=on_: "=" + MIRR(on_(y), on_(y + 1)); how = "上線年鏡像式反推"
                ONL[q] = on_
                nrow(px + "sh_" + q, f"　{PN[q]}：出貨年 GW（{how}）", "GW", {y: sh_(y) for y in ys}, fmt="0.000")
                SH[q] = NVR[px + "sh_" + q]
            if NNV_RES:
                # v0.2.1 W1：殘差法（逐家值玩家維持；其餘共用殘差），權重＝本節出貨年 GW
                cnv = lambda y: "(" + "+".join(f"Players!{YC[y]}{MIXR[g]}*TK_CapexIT_{g}" for g in GENS) + ")"
                SN = lambda y: f"Players!{YC[y]}{NNVR}"
                nrow(px + "gmkt", "　W1：市場非 NVIDIA 占比（GW 口徑）＝(s ÷ c_nn) ÷ (s ÷ c_nn ＋ (1 − s) ÷ c_nv)；s＝Players $ 占比，c_nn＝spend_nnv_hold × TK_CapexIT_VR200，c_nv＝NVIDIA 世代加權 TK_CapexIT", "%",
                     {y: f"=({SN(y)}/(spend_nnv_hold*TK_CapexIT_VR200))/({SN(y)}/(spend_nnv_hold*TK_CapexIT_VR200)+(1-{SN(y)})/{cnv(y)})" for y in ys},
                     "v0.2.1 W1：$ 占比換成 GW 占比（非 NVIDIA 每 GW IT capex 較低）", "0.0%")
                kn = lambda y: "+".join(f"{YC[y]}{SH[q]}*" + ("1" if q == "cn" else f"nnv_{q}") for q in KNOWN)
                tot = lambda y, qs: "(" + "+".join(f"{YC[y]}{SH[q]}" for q in qs) + ")"
                nrow(px + "resraw", "　W1：殘差占比（未設下限）＝（市場 GW 占比 × Σ 出貨 − Σ 逐家值玩家非 NVIDIA 出貨）÷ 其餘玩家出貨", "%",
                     {y: f"=IFERROR(({YC[y]}{NVR[px + 'gmkt']}*{tot(y, PK)}-({kn(y)}))/{tot(y, RESTP)},{YC[y]}{NVR[px + 'gmkt']})" for y in ys},
                     "逐家值：In S5 覆寫（" + "、".join(PN[q] for q in KNOWN if q != "cn") + "）與中國＝1；其餘：" + "、".join(PN[q] for q in RESTP), "0.0%")
                nrow(px + "res", "　W1：殘差占比（採用；< 0 時＝0，Checks W1-K1 WARN）", "%", {y: f"=MAX(0,{YC[y]}{NVR[px + 'resraw']})" for y in ys}, "", "0.0%")
            if NVSH:
                cnv = lambda y: "(" + "+".join(f"Players!{YC[y]}{MIXR[g]}*TK_CapexIT_{g}" for g in GENS) + ")"
                def sv_(q, y, x=""):
                    b_ = BUY[q]; yy = str(y)[2:]
                    k_ = f"SIF_nvsh_{b_}_{yy}{x}"
                    if k_ not in sn: k_ = f"SIF_nvsh_{b_}_{int(yy) + 1}{x}"   # 2025 無值（oai、anth）→ 沿用 2026（GL01-80）
                    return "SIL_" + k_[4:]
                for q in PK:
                    c_ = lambda y, q=q: f"(TK_NonNV_Hold_{PLAT[q]}*TK_CapexIT_VR200/{cnv(y)})"
                    for x_, lab_ in (("", ""), ("_lo", "：低"), ("_hi", "：高")):
                        nrow(px + "gs" + x_ + "_" + q, f"　{PN[q]}：NVIDIA GW 占比{lab_}＝s ÷（s ＋（1 − s）÷ c）；s＝SIF_nvsh_{BUY[q]}（金額），c＝非 NVIDIA 每 GW ÷ NVIDIA 每 GW（TK；c < 1 → 同樣金額買到較多非 NVIDIA GW）", "%",
                             {y: f"={sv_(q, y, x_)}/({sv_(q, y, x_)}+(1-{sv_(q, y, x_)})/{c_(y)})" for y in ys},
                             ("c＝TK 持有比 × IT capex 比（非 NVIDIA 平台持有比 × VR200 IT capex ÷ NVIDIA 世代加權 IT capex），只是加速器成本比的近似值；「其他（企業、學研）」借用主權 AI（sov）的份額；換算式為「÷ c」（工作單原寫「× c」，方向反了，已改正；GL01-80）" if (q == PK[0] and x_ == "") else ""), fmt="0.0%")
            for q in PK:
                if NVSH:
                    nnvq = f"(1-{{y}}{NVR[px + 'gs_' + q]})"; lab_ = f"〔v0.3 Y3：逐買方份額 {BUY[q]}〕"
                elif q == "cn":
                    nnvq = "1"; lab_ = "〔中國 NVIDIA 占比 0：NVIDIA 指引不含中國〕"
                elif NNV_RES and q in RESTP:
                    nnvq = f"{{y}}{NVR[px + 'res']}"; lab_ = "〔W1 殘差占比〕"
                else:
                    nnvq = f"Players!{{y}}{PR[q]['nnv']}"; lab_ = ""
                nrow(px + "nv_" + q, f"　{PN[q]}：NVIDIA 出貨 GW＝出貨 ×（1 − 非 NVIDIA 占比）" + lab_, "GW",
                     {y: f"={YC[y]}{SH[q]}*(1-{nnvq.format(y=YC[y])})" for y in ys}, fmt="0.000")
                NVG[q] = NVR[px + "nv_" + q]
            nrow(px + "onchk", "　檢查：Σ逐家上線年新增 − (1)（須＝0）", "GW", {y: "=" + "+".join(ONL[q](y) for q in PK) + f"-{YC[y]}{o}" for y in ys}, fmt="0.000000")
            nrow(px + "2", "(2) 出貨年 GW（七家與 xAI 付款年＋其餘鏡像；v0.2 V4）", "GW", {y: "=" + "+".join(f"{YC[y]}{SH[q]}" for q in PK) for y in ys},
                 "七家與 xAI 直接用付款年 GW（不由上線年反推）；其餘玩家：出貨_t＝(1−L)·上線_t＋L·上線_t+1＋inv·(上線_t+1 − 上線_t)（L＝lag_on ÷ 12、inv＝inv_on）")
            nrow(px + "3", "(3) 非 NVIDIA 占比（有效＝1 −（4）÷（2）；逐家加權，中國計為非 NVIDIA）", "%", {y: "" for y in ys}, "", "0.0%")
            r3 = NVR[px + "3"]
            nrow(px + "4", "(4) NVIDIA 出貨 GW＝Σ逐家", "GW", {y: "=" + "+".join(f"{YC[y]}{NVG[q]}" for q in PK) for y in ys})
            for y in ys:
                CP.cell(r3, YEARS.index(y) + 4, f"=1-{YC[y]}{NVR[px + '4']}/{YC[y]}{NVR[px + '2']}").number_format = "0.0%"
            if NVSH:
                for x_, lab_ in (("_lo", "低"), ("_hi", "高")):
                    nrow(px + "4" + x_, f"　(4) {lab_}（逐買方份額{lab_}值）", "GW", {y: "=" + "+".join(f"{YC[y]}{SH[q]}*{YC[y]}{NVR[px + 'gs' + x_ + '_' + q]}" for q in PK) for y in ys})
                nrow(px + "4s", "　敏感度：(4) 若金額份額直接當 GW 份額（不換算 c）", "GW", {y: "=" + "+".join(f"{YC[y]}{SH[q]}*{sv_(q, y)}" for q in PK) for y in ys},
                     "AI半導體 建議的「資本支出 × 加速器占比 × NVIDIA 占比」屬金額加權；本列為不換算 c 的對照")
                ACCNV = lambda y: cnv(y)
                ACCNN = lambda q: f"TK_NonNV_Hold_{PLAT[q]}*TK_CapexIT_VR200"
                nvd = lambda y, qs: "(" + "+".join(f"{YC[y]}{NVG[q]}" for q in qs) + f")*{ACCNV(y)}"
                totd = lambda y, qs: nvd(y, qs) + "+" + "+".join(f"({YC[y]}{SH[q]}-{YC[y]}{NVG[q]})*{ACCNN(q)}" for q in qs)
                nrow(px + "dsh", "　加權 NVIDIA 占比（金額口徑）＝Σ NVIDIA GW × NVIDIA 每 GW ÷ Σ（NVIDIA＋非 NVIDIA）金額；對照由上而下 82%（2025）／80%（2026）", "%",
                     {y: f"={nvd(y, PK)}/({totd(y, PK)})" for y in ys}, "AI半導體 11-04 回執第 3 節：供應商營收由上而下約 82%／80%。金額加權約 70%，比由上而下低，會壓低對帳比值；這個差距與「Wattonomics 對 NVIDIA 份額高的買方（新雲、主權、企業）覆蓋不足」的推論方向一致", "0.0%")
                nrow(px + "gsh", "　加權 NVIDIA 占比（GW 口徑）＝(4) ÷ (2)", "%", {y: f"={YC[y]}{NVR[px + '4']}/{YC[y]}{NVR[px + '2']}" for y in ys}, "", "0.0%")
                HS = ["msft", "googl", "amzn", "meta"]
                nrow(px + "hsc", "　備忘：四大雲 NVIDIA 金額 ÷ 全部 NVIDIA 金額（對照 NVIDIA FY27 Q2 Hyperscale 54.7%）", "%",
                     {y: "=(" + "+".join(f"{YC[y]}{NVG[q]}" for q in HS) + ")/(" + "+".join(f"{YC[y]}{NVG[q]}" for q in PK) + ")" for y in ys}, "加速器占比校準的對照；只作備忘", "0.0%")
            nrow(px + "3m", "（備忘）v0.1.9 讀法：市場 $ 占比（Players nnv_mkt）", "%", {y: f"=Players!{YC[y]}{NNVR}" for y in ys}, "Siliconomics Units × 每顆 IT capex 的 $ 占比；2027 診斷：$ 占比當 GW 占比會使 NVIDIA GW 偏高", "0.0%")
        else:
            nrow(px + "2", "(2) 出貨年 GW（＝(1)，直接讀出貨年）", "GW", {y: f"={YC[y]}{o}" for y in ys},
                 "v0.2.2 X3：Siliconomics 側直接讀出貨年值") if px == "s" else nrow(px + "2", "(2) 出貨年 GW（上線年反推）", "GW",
                 {y: "=" + MIRR(f"{YC[y]}{o}", f"{YC[y + 1]}{o}") for y in ys},
                 "出貨_t＝(1−L)·上線_t＋L·上線_t+1＋inv·(上線_t+1 − 上線_t)，L＝lag_on ÷ 12、inv＝inv_on（甲2 平移的同參數鏡像；非遞迴近似，與 Siliconomics 改讀設計同式）")
            nrow(px + "3", "(3) 非 NVIDIA 占比（市場新增 GW；出貨年）", "%", {y: f"=Players!{YC[y]}{NNVR}" for y in ys}, "Players nnv_mkt（Derived：Siliconomics Units × 每顆 IT capex 的 $ 占比＝Siliconomics 自己的口徑）；成本等值 GW 下，NVIDIA 成本等值 GW＝部署 GW ×（1 − $ 占比）；2025 沿用 2026 值", "0.0%")
            nrow(px + "4", "(4) NVIDIA 出貨 GW＝(2)×(1−(3))", "GW", {y: f"={YC[y]}{NVR[px + '2']}*(1-{YC[y]}{NVR[px + '3']})" for y in ys})
        NVC = lambda g, y, x="": (f"SIL_NVContentGW_{('VR200_26' if (g == 'VR200' and y <= 2026) else g)}{x}") if NVCG else f"$D${NVR['nvc_' + g]}"
        nrow(px + "5", "(5) 每 IT GW NVIDIA 營收（世代加權；R7 營收口徑；W-3 區間見低／高列）", "$B/GW",
             {y: "=" + "+".join(f"Players!{YC[y]}{MIXR[g]}*{NVC(g, y)}" for g in GENS) for y in ys},
             "v0.3.1 W-3：Σ Players 世代占比（新增 GW；NVIDIA 內部）× Siliconomics R7 分世代每 IT GW NVIDIA 營收（營收口徑；VR200 低 19.67／基準 26.13）" if NVCG else "Σ Players 世代占比 × F1 各世代；VR200、Rubin Ultra 用 GB300 值〔VR200 未拆分〕")
        if NVCG:
            nrow(px + "5lo", "　(5) 低（R7 低值；VR200 19.67）", "$B/GW", {y: "=" + "+".join(f"Players!{YC[y]}{MIXR[g]}*{NVC(g, y, '_lo')}" for g in GENS) for y in ys})
            nrow(px + "5hi", "　(5) 高（R7 高值；VR200 29.30）", "$B/GW", {y: "=" + "+".join(f"Players!{YC[y]}{MIXR[g]}*{NVC(g, y, '_hi')}" for g in GENS) for y in ys})
        nrow(px + "6", "(6) 隱含 NVIDIA 資料中心營收＝(4)×(5)", "US$B", {y: f"={YC[y]}{NVR[px + '4']}*{YC[y]}{NVR[px + '5']}" for y in ys}, "", "0.0")
        act = {2025: "=nv_dc_cy25", 2026: "=nv_dc_cy26", 2027: "=nv_fy27_tot*(1+nv_fy28_g)*nv_dc_sh"}
        actlo = {2025: "=nv_dc_cy25", 2026: "=nv_dc_cy26_lo", 2027: "=nv_fy27_tot_lo*(1+nv_fy28_g)*nv_dc_sh"}
        acthi = {2025: "=nv_dc_cy25", 2026: "=nv_dc_cy26_hi", 2027: "=nv_fy27_tot_hi*(1+nv_fy28_g)*nv_dc_sh"}
        nrow(px + "7", "(7) NVIDIA 資料中心營收：實績／指引（基準）", "US$B", {y: act[y] for y in ys},
             "2025 Verified；2026 Q1–Q2 Verified＋Q3 指引（Interested-party）＋Q4 Assumed（2026 實績校準保留）；2027＝FY2027 共識 ×（1＋FY2028 指引年增 70%）× 資料中心占比 92.5%（Derived／Interested-party）——v0.3.1 W-3：2027 欄只作參照列，不作校準目標", "0.0")
        nrow(px + "7lo", "　(7) 低", "US$B", {y: actlo[y] for y in ys}, "", "0.0")
        nrow(px + "7hi", "　(7) 高", "US$B", {y: acthi[y] for y in ys}, "", "0.0")
        nrow(px + "8", "(8) 比值＝(6)÷(7)" + ("（2025 實績年依 C0 判讀；2026–2027 未校準）" if px == "w" and NV_V4 else ""), "x", {y: f"={YC[y]}{NVR[px + '6']}/{YC[y]}{NVR[px + '7']}" for y in ys},
             (("2025 為實績年，依 C0 判讀；水準受非 NVIDIA 占比口徑影響，已開對帳單（Drive 02-AI供應鏈/對帳/）（Checks N-K0，v0.3.6；協調規則 v1.4.3 C0）。2026 含指引與假設、2027 為指引參照：未校準，判讀看 (13) 成長比較。v0.3 Y3：非 NVIDIA 占比改讀 Siliconomics 逐買方份額（金額）換 GW 份額；Y2：內容改讀 R7 分世代值" if NVSH else "未校準比值不作判讀") if px == "w" and NV_V4 else ""), "0.000")
        nrow(px + "8s", "　判定（tolband；2027 對指引只作參照）", "—", {y: (f'="參照（指引，不判定）："&IF(ABS({YC[y]}{NVR[px + "8"]}-1)<=tolband,"帶內","帶外")' if y >= 2027 else (f'=IF(ABS({YC[y]}{NVR[px + "8"]}-1)<=tolband,"一致（帶內）","帶外：實績年，依 C0 開對帳單（Checks N-K0）")' if (y == 2025 and px == "w") else f'=IF(ABS({YC[y]}{NVR[px + "8"]}-1)<=tolband,"一致（帶內）","帶外：待診斷")')) for y in ys},
             "三層對帳規則：帶內＝一致；帶外＝待診斷（各層先用自己的數字，上游先更新再對帳；不自動調參數）", "General")
        nrow(px + "8lo", "　比值（以 (7) 高）", "x", {y: f"={YC[y]}{NVR[px + '6']}/{YC[y]}{NVR[px + '7hi']}" for y in ys}, "", "0.000")
        nrow(px + "8hi", "　比值（以 (7) 低）", "x", {y: f"={YC[y]}{NVR[px + '6']}/{YC[y]}{NVR[px + '7lo']}" for y in ys}, "", "0.000")
        if px == "w" and NVSH:
            nrow("w8glo", "　比值（逐買方份額低）", "x", {y: f"={YC[y]}{NVR['w4_lo']}*{YC[y]}{NVR['w5']}/{YC[y]}{NVR['w7']}" for y in ys}, "", "0.000")
            nrow("w8ghi", "　比值（逐買方份額高）", "x", {y: f"={YC[y]}{NVR['w4_hi']}*{YC[y]}{NVR['w5']}/{YC[y]}{NVR['w7']}" for y in ys}, "", "0.000")
            nrow("w8clo", "　比值（R7 內容低）", "x", {y: f"={YC[y]}{NVR['w4']}*{YC[y]}{NVR['w5lo']}/{YC[y]}{NVR['w7']}" for y in ys}, "", "0.000")
            nrow("w8chi", "　比值（R7 內容高）", "x", {y: f"={YC[y]}{NVR['w4']}*{YC[y]}{NVR['w5hi']}/{YC[y]}{NVR['w7']}" for y in ys}, "", "0.000")
        nrow(px + "9", "(9) 反解：要對上 (7) 所需的每 IT GW NVIDIA 內容＝(7)÷(4)", "$B/GW", {y: f"={YC[y]}{NVR[px + '7']}/{YC[y]}{NVR[px + '4']}" for y in ys})
        nrow(px + "9lo", "　(9) 以 (7) 低", "$B/GW", {y: f"={YC[y]}{NVR[px + '7lo']}/{YC[y]}{NVR[px + '4']}" for y in ys})
        nrow(px + "9hi", "　(9) 以 (7) 高", "$B/GW", {y: f"={YC[y]}{NVR[px + '7hi']}/{YC[y]}{NVR[px + '4']}" for y in ys})
        if px == "w" and NV_V4:
            # v0.2 V4（2027 診斷「現在可做」3）：2026 校準與所需內容成長；判定以成長比較
            nrow("wcal", "(10) 2026 校準係數 λ＝2026 (9) ÷ 2026 (5)（以 2026 實績校準每 GW 內容水準）", "x", {2026: f"={YC[2026]}{NVR['w9']}/{YC[2026]}{NVR['w5']}"},
                 "水準誤差（混合口徑內容偏低、NVIDIA GW 口徑）同時影響兩年；校準後只比成長", "0.000")
            nrow("wreqg", "(11) 所需內容成長＝2027 (9) ÷ 2026 (9)", "x", {2027: f"={YC[2027]}{NVR['w9']}/{YC[2026]}{NVR['w9']}"}, "", "0.000")
            nrow("wcg", "(12) 模型內容成長＝2027 (5) ÷ 2026 (5)", "x", {2027: f"={YC[2027]}{NVR['w5']}/{YC[2026]}{NVR['w5']}"},
                 ("v0.3.1：R7 營收口徑分世代值（Siliconomics v0.18；VR200 2026、2027 同為 26.13）加權" if NVCG else "1.000 來自佔位值"), "0.000")
            nrow("wcalr", "(13) 參照：校準後 2027 比值＝(12) ÷ (11)＝2027 (6) × λ ÷ 2027 (7)（對 NVIDIA 指引；只作參照，不作校準目標，W-3）", "x", {2027: f"={YC[2027]}{NVR['wcg']}/{YC[2027]}{NVR['wreqg']}"}, "", "0.000")
            nrow("wcals", "　參照（以成長比較；tolband；不判定）", "—", {2027: f'="參照（指引，不作校準目標）："&IF(ABS({YC[2027]}{NVR["wcalr"]}-1)<=tolband,"帶內","帶外")'},
                 "v0.3.1 W-3：NVIDIA 指引（FY2028 年增 70%）屬 Interested-party，只作參照列、不作校準目標；2026 實績校準（λ）保留", "General")
            nrow("wrev5", "（備忘）(5) 營收口徑：GB300 24.88、VR200／Rubin Ultra 26.13（不含 scale-out 中 NVIDIA 部分）", "$B/GW",
                 {y: "=" + "+".join(f"Players!{YC[y]}{MIXR[g]}*" + ({"GB300": "nvc_rev_gb", "VR200": "nvc_rev_vr", "RU": "nvc_rev_vr"}.get(g) or f"$D${NVR['nvc_' + g]}") for g in GENS) for y in ys}, "只作備忘", "0.00")
            nrow("wrev8", "（備忘）比值（營收口徑）", "x", {y: f"={YC[y]}{NVR['w4']}*{YC[y]}{NVR['wrev5']}/{YC[y]}{NVR['w7']}" for y in ys}, "只作備忘", "0.000")
            nrow("wrevg", "（備忘）營收口徑內容成長 2027 ÷ 2026", "x", {2027: f"={YC[2027]}{NVR['wrev5']}/{YC[2026]}{NVR['wrev5']}"}, "只作備忘", "0.000")
            nrow("wjhh", "（備忘）黃仁勳每 GW（晶片口徑，Andy 11-04）換成每 IT GW＝nv_jhh ÷ k_chip2it", "$B/GW", {"s": "=nv_jhh/k_chip2it"},
                 "nv_jhh 40–50（晶片 GW）÷ k_chip2it 1.85 ≈ 21.6–27.0 每 IT GW；只作備忘", "0.00")
        nrow(px + "5m", "（備忘）(5) 若 VR200、Rubin Ultra 沿用 GB300 NVIDIA 占比", "$B/GW",
             {y: "=" + "+".join(f"Players!{YC[y]}{MIXR[g]}*$D${NVR[('nvcm_' if g in ('VR200', 'RU') else 'nvc_') + g]}" for g in GENS) for y in ys}, "只作備忘")
        nrow(px + "8m", "（備忘）比值（用上列內容）", "x", {y: f"={YC[y]}{NVR[px + '4']}*{YC[y]}{NVR[px + '5m']}/{YC[y]}{NVR[px + '7']}" for y in ys}, "只作備忘", "0.000")
        for tg, nm_cb, lab_cb in (("cb26", "nvc_cb_vr26", "2026 HBM 價"), ("cb27", "nvc_cb_vr27", "2027 HBM 價、NVIDIA 吸收")):
            nrow(px + "5" + tg, f"（備忘）(5) VR200、Rubin Ultra 用 chip_bridge VR200（{lab_cb}）", "$B/GW",
                 {y: "=" + "+".join(f"Players!{YC[y]}{MIXR[g]}*" + (nm_cb if g in ("VR200", "RU") else f"$D${NVR['nvc_' + g]}") for g in GENS) for y in ys},
                 f"Derived：markets/chip_bridge v0.2.2 Bridge 第 44 列 × 第 7 列（In {nm_cb}）；Rubin Ultra 無 chip_bridge 值，用 VR200 值；只作備忘，不進基準", "0.00")
            nrow(px + "8" + tg, f"（備忘）比值（chip_bridge {lab_cb}）", "x", {y: f"={YC[y]}{NVR[px + '4']}*{YC[y]}{NVR[px + '5' + tg]}/{YC[y]}{NVR[px + '7']}" for y in ys}, "只作備忘", "0.000")
            nrow(px + "9" + tg, f"（備忘）所需內容 (9) ÷ chip_bridge 內容（{lab_cb}）", "x", {y: f"={YC[y]}{NVR[px + '9']}/{YC[y]}{NVR[px + '5' + tg]}" for y in ys}, "＞1＝即使用 chip_bridge 內容仍不足", "0.000")
        if px == "s":
            nrow("s8ai", "（備忘）AI半導體 回執口徑比值（2026 用 chip_bridge 2026 HBM 價、2027 用 2027 HBM 價；回執第 2 節 1.017／1.044）", "x",
                 {2026: f"={YC[2026]}{NVR['s8cb26']}", 2027: f"={YC[2027]}{NVR['s8cb27']}"}, "v0.2.2 X3：與 AI半導體 回執對照；基準列 (8) 用 Wattonomics 內容（TK GB300 20.84）", "0.000")
    # ---- G. 供給上限（v0.2.2 X4；校準原則第 2 條「基準 GW＝需求側錨點，但不得超過供給產能」；只檢查，不截斷） ----
    r += 1
    CP.cell(r, 1, f"G. 供給上限（v0.2.2 X4；Siliconomics {ssrc['version']} Cap 頁；只檢查、不截斷基準）").font = BOLD; r += 1
    hdr(CP, r, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"]); r += 1
    CY = (2026, 2027, 2028, 2029)
    nrow("cap", "供給上限可支撐 GW（SIF_CapGW_Base；成本等值、出貨年）", "GW", {y: f"={sv('SIF_CapGW_Base', y)}" for y in CY}, "Siliconomics v0.13：CoWoS、HBM 等產能可支撐的部署 GW（成本等值＝AI IT 資本支出 ÷ NVIDIA 每 GW IT capex）。注意：2026 年上限就等於 Siliconomics 自己的需求（CapHead 0、HBM 利用率 1.0），所以 2026 年的 headroom（約 8%）是與 Siliconomics 需求對帳，不是獨立的供給檢驗")
    nrow("capship", "Wattonomics 出貨年 GW（市場；上線年新增鏡像反推）", "GW", {y: "=" + "(1-lag_on/12-inv_on)*Deploy!" + YC[y] + str(DR['naAD0']) + "+(lag_on/12+inv_on)*Deploy!" + YC[y + 1] + str(DR['naAD0']) for y in CY},
         "口徑對齊 1：上線年 → 出貨年（全市場一律用鏡像式；毛額）。F2 對七家與 xAI 改用付款年 GW、其餘鏡像；若本節也改用付款年，2026 headroom 為 6.4%")
    nrow("capfx", "成本等值換算係數＝Wattonomics 每 IT GW IT capex（Spend 頁同式）÷ SIF_ITCapexPerGW", "x", {y: f"=((1-Players!{YC[y]}{NNVR})*CapexGW!{YC[y]}{XIT}+Players!{YC[y]}{NNVR}*spend_nnv_hold*TK_CapexIT_VR200)/{sv('SIF_ITCapexPerGW', y)}" for y in CY},
         "口徑對齊 2：Wattonomics 為實體 IT GW；Siliconomics 為成本等值（NVIDIA 每 GW），非 NVIDIA 每 GW 較便宜 → 係數 < 1。限制：係數以 $ 占比當 GW 權重；市場含中國而上限多半不含——兩項都使 Wattonomics 偏高（保守方向）。各種讀法下 2026 headroom 介於 6%–18%", "0.000")
    nrow("capw", "Wattonomics 出貨年 GW（成本等值）＝出貨 × 係數", "GW", {y: f"={YC[y]}{NVR['capship']}*{YC[y]}{NVR['capfx']}" for y in CY})
    nrow("caphead", "headroom＝上限 − Wattonomics（GW）", "GW", {y: f"={YC[y]}{NVR['cap']}-{YC[y]}{NVR['capw']}" for y in CY})
    nrow("capheadp", "headroom 比＝headroom ÷ 上限", "比", {y: f"={YC[y]}{NVR['caphead']}/{YC[y]}{NVR['cap']}" for y in CY}, "< 0＝Wattonomics 基準超過供給上限（Checks X4-K1 WARN；預設不截斷，判斷題）", "0.0%")
    nrow("capsil", "（備忘）Siliconomics 自身 headroom（SIF_CapHead_Base）", "比", {y: f"={sv('SIF_CapHead_Base', y)}" for y in CY}, "Siliconomics 部署 GW 相對其上限；2027 為負＝Siliconomics 需求高於上限", "0.0%")
    nrow("capcw", "（備忘）CoWoS 利用率（SIF_CoWoSUtil_Base）", "比", {y: f"={sv('SIF_CoWoSUtil_Base', y)}" for y in CY}, "", "0.0%")
    nrow("caphb", "（備忘）HBM 利用率（SIF_HBMUtil_Base）", "比", {y: f"={sv('SIF_HBMUtil_Base', y)}" for y in CY}, "", "0.0%")
    # v0.3 Y4：主檢查＝可支撐新增上線 IT GW（毛額；Siliconomics v0.13.1 Wattonomics 可比口徑），直接對 Deploy 毛額年新增；上方成本等值比較保留作第二口徑
    nrow("con", "主檢查：可支撐新增上線 IT GW（SIF_CapOnlineGW_Base；毛額）", "GW", {y: f"={sv('SIF_CapOnlineGW_Base', y)}" for y in CY},
         "v0.3 Y4：Siliconomics v0.13.1（推得上線 GW × 可支撐 ÷ 基準部署）；只含 CoWoS、HBM（電力、前段未建）。注意：(1) 可支撐上線 GW 是成本等值口徑，Deploy 毛額是實體 GW，兩者比較的結果偏保守；(2) 2026 年上限就等於 Siliconomics 自己推得的上線量，不是獨立的供給檢驗")
    nrow("conw", "Wattonomics 基準年新增 IT GW（毛額；Deploy）", "GW", {y: f"=Deploy!{YC[y]}{DR['naAD0']}" for y in CY})
    nrow("conh", "headroom＝可支撐 − Wattonomics", "GW", {y: f"={YC[y]}{NVR['con']}-{YC[y]}{NVR['conw']}" for y in CY})
    nrow("conhp", "headroom 比", "比", {y: f"={YC[y]}{NVR['conh']}/{YC[y]}{NVR['con']}" for y in CY}, "< 0 → Checks X4-K1 WARN；只檢查、不截斷", "0.0%")
    # ---- H. 三層基準協調（v0.3.1；工作單 20261114 Z2–Z4、W-3、W-4；規則 v1.1）：只並列與標示，不改任何基準 ----
    r += 1
    CP.cell(r, 1, "H. 三層基準協調（v0.3.1；docs/plan/三層基準協調規則.md v1.1）：④ 覆蓋缺口兩讀法、證據比例（全市場分母）、逐年協調狀態、調整後比值、五家資本支出與 Siliconomics 顆數並排。只並列與標示，不改任何基準 GW").font = BOLD; r += 1
    CP.cell(r, 1, "本節依規則 v1.1 逐年列協調狀態（甲／乙／丙＋「對帳中」標示），取代舊的「2028–29 只警示」判定；④ 與 W2 不入基準（判斷題預設，GL01-84）"); r += 1
    # H1：④ 兩欄並列（原值；實績下限讀法）
    CP.cell(r, 1, "H1. ④ Wattonomics 覆蓋缺口（七家以外買方未入；全市場上線 GW；2027 起每年同值）——兩讀法並列").font = BOLD; r += 1
    hdr(CP, r, ["項目", "鍵", "單位", "原值 低", "原值 基準", "原值 高", "實績下限 低", "實績下限 基準", "實績下限 高", "證據等級", "", "", "", "升級觀察點／說明"]); r += 1
    G4R = {}
    def g4row(key, lab, cells, lev, note, bold=False):
        nonlocal r
        CP.cell(r, 1, lab); CP.cell(r, 2, key); CP.cell(r, 3, "GW")
        for col_, f_ in cells.items():
            c_ = CP.cell(r, col_, f_); c_.number_format = "0.00"
        CP.cell(r, 10, lev); CP.cell(r, 14, note)
        if bold: CP.cell(r, 1).font = BOLD
        G4R[key] = r; r += 1
    B4 = ("g4_b1", "g4_b2", "g4_b3", "g4_b4")
    SB4 = "+".join(("g4_b1", "g4_b2"))   # v0.3.2 r1 X6：(b3)(b4) 已入主路徑（Assumed 點值補差額），不再進 ④ 合計
    g4row("g4a", "(a) 七家資本支出高於 Y9（實績下限讀法＝10-Q 實績外推下限）", {4: "=g4_a_orig_lo", 5: "=g4_a_orig", 6: "=g4_a_orig_hi", 7: "=g4_a_w2_lo", 8: "=g4_a_w2", 9: "=g4_a_w2_hi"},
          "原值：無（指引、共識）；下限讀法：等級 1 實績外推", "升級：2026Q4 10-K 與 2027 資本支出指引（2027-01／02）；W-2 原檔未入 repo")
    g4row("g4a_crwv", "　其中 CoreWeave（實績下限讀法）", {8: "未取得"}, "未取得（不是 0）", "CoreWeave 2026Q3 10-Q（2026-11-10）未取得；Z1 證據到後補（下限讀法 0.06 不含 CoreWeave）")
    CP.cell(G4R["g4a_crwv"], 8).number_format = "General"
    for k_, lab_, lev_, note_ in (("g4_b1", "(b1) Oracle／Stargate 園區超出 Oracle 資本支出", "Interested-party（公司公告時程）", "與 Oracle 資本支出部分重疊（下方扣重疊讀法）；升級：Oracle FY27Q2 10-Q（2026-12）、Stargate 站點已上線 MW"),
                                  ("g4_b2", "(b2) xAI", "Interested-party（xAI 宣稱）", "升級：Colossus 2 已上線 MW、電力合約文件（等級 2）"),
                                  ("g4_b3", "(b3) 主權 AI（r1 X6：已入主路徑，不在 ④ 合計）", "Assumed（入主路徑）", "r1 X6：主權基準＝MAX（已簽約站點證據年增, 本列 Assumed 年增）；Assumed 部分入基準、不入證據比例分子、留在分母；本列不在下方 ④ 合計（Compare I 節 X6）"),
                                  ("g4_b4", "(b4) 其他新雲與 Anthropic 夥伴（r1 X6：已入主路徑，不在 ④ 合計）", "Assumed（入主路徑）", "r1 X6：新雲基準＝MAX（實績與已簽約站點證據年增〔含 Anthropic 夥伴〕, 本列 Assumed 年增）；證據先算、Assumed 只補差額；CoreWeave、Nebius 仍在甲2 資本支出路徑")):
        g4row(k_, lab_, {4: f"={k_}_lo", 5: f"={k_}", 6: f"={k_}_hi", 7: f"={k_}_lo", 8: f"={k_}", 9: f"={k_}_hi"}, lev_, note_)
    g4row("g4res", "殘差（只進高端讀法）", {6: "=g4_resid", 9: "=g4_resid"}, "無（無法分配）", "2027 時差來源診斷：殘差可能在 GW、每 GW 內容或 NVIDIA 指引；基準不分配")
    g4row("g4tot", "④ 合計（低＝只計 (a)；基準＝(a)＋Σ(b)；高＝基準＋殘差）",
          {4: "=g4_a_orig", 5: f"=g4_a_orig+{SB4}", 6: f"=g4_a_orig+{SB4}+g4_resid", 7: "=g4_a_w2", 8: f"=g4_a_w2+{SB4}", 9: f"=g4_a_w2_hi+{SB4}+g4_resid"},
          "合計以 Assumed 為主", "r1 X6：(b3)(b4) 已入主路徑、不在本合計（避免分母重複）＝(a)＋b1＋b2；v0.3.1 含 b3、b4 的舊讀法：原值 1.84／4.81／8.28、實績下限讀法 0.06／3.03／7.36（Siliconomics baseline_bridge In cov4 同值）", True)
    T4 = G4R["g4tot"]
    g4row("g4ovl", "　扣 Oracle 重疊（b1）讀法", {4: f"=D{T4}", 5: f"=E{T4}-g4_b1", 6: f"=F{T4}-g4_b1", 7: f"=G{T4}", 8: f"=H{T4}-g4_b1", 9: f"=I{T4}-g4_b1"},
          "", "低讀法不含 (b)，不扣；原值基準 4.04（同 R4 r4_bridge 註記）、實績下限讀法基準 2.26")
    G4O, G4W = f"$E${T4}", f"$H${T4}"
    # H2：證據比例（規則 v1.1 全市場分母）
    EY = (2026, 2027, 2028, 2029, 2030)
    CP.cell(r, 1, "H2. 證據比例 WIF_Evidence（規則 v1.1：分子＝站點證據＋七家已公布資本支出實績支撐的年新增；分母＝主路徑年新增＋④〔實績下限讀法基準〕＋W2）").font = BOLD; r += 1
    hdr(CP, r, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"]); r += 1
    yon = lambda y, y0: f"IF({y}<{y0},0,IF({y}<=2029,1,gap_carry30))"
    nrow("evg4w", "④ 覆蓋缺口（實績下限讀法基準）", "GW", {y: f"={yon(y, 'g4_y0')}*Compare!{G4W}" for y in EY}, "2026＝0；2027–2029＝H1 實績下限基準；2030 依 gap_carry30（預設延續）")
    nrow("evg4o", "④ 覆蓋缺口（原值讀法基準；對照）", "GW", {y: f"={yon(y, 'g4_y0')}*Compare!{G4O}" for y in EY})
    nrow("evw2", "W2 新雲、主權站點清單結束後年增歸零（揭露）", "GW", {y: f"=w2_in_den*{yon(y, 'w2gap_y0')}*w2gap" for y in EY},
         "算力收支 11-05 回執第 2 節：站點清單在 2029 結束，主路徑把新雲、主權的年增算成 0；W2 是與 ④ 不重疊的部分（Assumed 0–1.95）")
    nrow("evmain", "主路徑年新增 IT GW（毛額；Deploy）", "GW", {y: f"=Deploy!{YC[y]}{DR['naAD0']}" for y in EY})
    nrow("evden", "分母＝主路徑＋④（實績下限讀法）＋W2", "GW", {y: f"={YC[y]}{NVR['evmain']}+{YC[y]}{NVR['evg4w']}+{YC[y]}{NVR['evw2']}" for y in EY}, "規則 v1.1 分母：未覆蓋的買方以 C2 ① 估值計入分母、不計入分子")
    # v0.3.7 C4a：2028–29 區間改走「分母 ④ 軸」（2027 的分子軸在 2028–29 塌縮：七家實績支撐 evact＝0 → 低＝基準＝高）。[Assumed] 區間，依據＝H1 ④ 實績下限讀法自身的低／高（G、I 欄）
    G4WL, G4WH = f"$G${T4}", f"$I${T4}"
    nrow("evden_lo", "　分母（低端比例用）＝主路徑＋④ 實績下限讀法『高』＋W2（v0.3.7，只用於 2028–29）", "GW", {y: f"={YC[y]}{NVR['evmain']}+{yon(y, 'g4_y0')}*Compare!{G4WH}+{YC[y]}{NVR['evw2']}" for y in EY},
         "[Assumed] ④ 實績下限讀法高端（H1 I 欄）；2028–29 的證據比例低端＝基準分子 ÷ 本分母。2026–27、2030 不使用", "0.00")
    nrow("evden_hi", "　分母（高端比例用）＝主路徑＋④ 實績下限讀法『低』＋W2（v0.3.7，只用於 2028–29）", "GW", {y: f"={YC[y]}{NVR['evmain']}+{yon(y, 'g4_y0')}*Compare!{G4WL}+{YC[y]}{NVR['evw2']}" for y in EY},
         "[Assumed] ④ 實績下限讀法低端（H1 G 欄）；2028–29 的證據比例高端＝字面讀法分子 ÷ 本分母。2026–27、2030 不使用", "0.00")
    nrow("evcn", "　扣：中國（單一第三方總量推估，沒有逐站點證據；v0.5.0 起不算證據）", "GW", {y: f"=MAX(0,N(Players!{YC[y]}{PR['cn']['add']}))" for y in EY}, "v0.4.2 以前算在分子 1 內，使證據比例偏高")
    nrow("evso", "分子 1：站點證據年新增（SiteOnly；等級 3 已確認站點，按上線年計＝只撐到上線年）", "GW", {y: f"=MAX(0,Deploy!{YC[y]}{DR['naAD0_SO']})" for y in EY}, "同 WIF_Coverage 的分子（v0.3.2：未扣 W-1 假設部分；見下一列）")
    W1U_KEYS = ["cp_neo_iren27", "cp_neo_bp1", "cp_w1u_crusoe27", "cp_w1u_crusoe28", "cp_w1u_crusoe29"]
    nrow("evw1u", "　扣：W-1 未揭露客戶 × 50% 的 Assumed 部分（T2 納入列；不是證據，自分子 1 扣除）", "GW",
         {y: "=" + "+".join(f'SUMIFS(Pipeline!$L${CR0}:$L${CR1},Pipeline!$A${CR0}:$A${CR1},"{k_}",Pipeline!$N${CR0}:$N${CR1},{y},Pipeline!$O${CR0}:$O${CR1},1)' for k_ in W1U_KEYS) for y in EY},
         "v0.3.2 X2：未揭露客戶部分是 [Assumed]（基準 50%）入主路徑但不算證據；鍵＝cp_neo_iren27、cp_neo_bp1、cp_w1u_crusoe27–29")
    # v0.5.0（獨立核對）：有不可抗力報導的站點、內插值與超出主路徑的站點量不算證據
    _cr = lambda k_: CR0 + [k for k, _ in CAMP].index(k_)
    nrow("evjup", "　扣：據報導已發不可抗力通知的站點（Oracle Project Jupiter；Bloomberg，Oracle 稱仍如期）", "GW",
         {y: "=" + "+".join(f"IF(N(Pipeline!N{_cr(k_)})={y},Pipeline!O{_cr(k_)}*Pipeline!L{_cr(k_)},0)" for k_ in ("cp_orcl_jup", "cp_orcl_jup_p27")) for y in EY}, "時程有爭議，保守起見不當成證據；站點仍留在站點清單與主路徑（FundRaw F#133）")
    nrow("evcwi", "　扣：CoreWeave 2027 年起由已簽約總量內插的部分（沒有具名園區）", "GW",
         {y: "=0" if y < 2027 else f"=MAX(0,Players!{YC[y]}{PR['crwv']['add']}-Players!{YC[y]}{PR['crwv']['cp']})" for y in EY}, "只有具名園區（T2）算證據")
    SITECUT = lambda p, y: f"-{YC[y]}{NVR['evjup']}" if p == "orcl" else f"-{YC[y]}{NVR['evcwi']}" if p == "crwv" else ""   # 該家站點量中不算證據的部分
    LG = "(lag_on/12)"
    ACTX = lambda p: f"IF(z1_act_on=1,act26z1_{p},act26_{p})" if p in ACT26Z1 else f"act26_{p}"
    for p in CAPP:
        R_ = XR[p]
        nrow(f"evf_{p}", f"　{PN[p]}：付款年實績比例（ev_actyr 之前＝1；當年＝Q1–Q3 實績 ÷ 曆年路徑資本支出；之後＝0）", "%",
             {y: f"=IF({y}<ev_actyr,1,IF({y}=ev_actyr,IFERROR(MIN(1,{ACTX(p)}/CapexGW!{YC[y]}{R_['cy']}),0),0))" for y in YEARS},
             ("各家以已公布年初至今實績 ÷ 同口徑的曆年路徑資本支出（In Y9）算比例，不跨口徑相加金額：Microsoft 含融資租賃、Meta 含融資租賃本金、Amazon 現金淨額、CoreWeave 公司口徑（應計）、Alphabet／Oracle／Nebius 現金；Oracle 財年錯開 1 個月" if p == CAPP[0] else ""), "0.0%")
        nrow(f"evs_{p}", f"　{PN[p]}：實績支撐付款年 GW＝比例 × 甲2 付款年 GW", "GW", {y: f"={YC[y]}{NVR['evf_' + p]}*N(CapexGW!{YC[y]}{R_['x']})" for y in YEARS}, fmt="0.000")
        S_ = NVR["evs_" + p]
        nrow(f"evo_{p}", f"　{PN[p]}：實績支撐上線年 GW（lag_on、inv_on 同主路徑甲2）", "GW",
             {y: (f"=(1-{LG})*{YC[y]}{S_}+{LG}*{YC[y - 1]}{S_}-inv_on*({YC[y]}{S_}-{YC[y - 1]}{S_})" if y > YEARS[0] else f"={YC[y]}{S_}") for y in YEARS}, fmt="0.000")
        nrow(f"evx_{p}", f"　{PN[p]}：實績支撐超出該家站點證據的部分＝MAX(0, 上線年實績支撐 − 甲 站點年新增)", "GW",
             {y: f"=MAX(0,{YC[y]}{NVR['evo_' + p]}-(N(CapexGW!{YC[y]}{R_['site']}){SITECUT(p, y)}))" for y in EY}, fmt="0.000")
    nrow("evact", "七家實績支撐年新增（上線年；等級 1）", "GW", {y: "=" + "+".join(f"{YC[y]}{NVR['evo_' + p]}" for p in CAPP) for y in EY},
         "2026 起尚無實績的付款年＝0；2027 上線年仍含 2026 付款的時差部分（lag_on、inv_on）")
    nrow("evex", "分子 2：七家實績支撐超出站點證據的部分（去重）", "GW", {y: "=" + "+".join(f"{YC[y]}{NVR['evx_' + p]}" for p in CAPP) for y in EY},
         "同一 GW 可能既是站點證據又是資本支出實績：逐家取兩者較大者，避免重複計入（GL01-86）")
    nrow("evover", "　扣：單一玩家站點證據超出該家主路徑年新增的部分（七家、SpaceX／xAI；OpenAI＝折減量）", "GW",
         {y: "=" + "+".join([f"MAX(0,Players!{YC[y]}{PR[q]['add']}{SITECUT(q, y)}-CapexGW!{YC[y]}{(XR.get(q) or XRX[q])['main']})" for q in list(XR) + ["xai"]] + [f"CapexGW!{YC[y]}{PCROW['oai']}"]) for y in EY}, "證據不能比被證明的量還大")
    EVCUT = lambda y: "-".join(f"{YC[y]}{NVR[k_]}" for k_ in ("evcn", "evw1u", "evjup", "evcwi", "evover"))
    nrow("evnum", "分子（採用）＝分子 1 − 中國 − W-1 假設部分 − 不可抗力站點 − CoreWeave 內插 − 超出主路徑 ＋ 分子 2", "GW", {y: f"={YC[y]}{NVR['evso']}-{EVCUT(y)}+{YC[y]}{NVR['evex']}" for y in EY})
    nrow("ev", "WIF_Evidence＝MIN(1, 分子 ÷ 分母)（規則 v1.1 口徑）", "比", {y: f"=IF({YC[y]}{NVR['evden']}<=0,1,MIN(1,{YC[y]}{NVR['evnum']}/{YC[y]}{NVR['evden']}))" for y in EY},
         "下游與協調狀態讀本列；舊 WIF_Coverage 保留不改義（只量自身路徑、只計站點）", "0.0%")
    for c_ in range(4, 14): CP.cell(NVR["ev"], c_).fill = KEY
    DENH = lambda y: f"{YC[y]}{NVR['evden_hi']}" if y in (2028, 2029) else f"{YC[y]}{NVR['evden']}"
    DENL = lambda y: f"{YC[y]}{NVR['evden_lo']}" if y in (2028, 2029) else f"{YC[y]}{NVR['evden']}"
    nrow("evlit", "　高：工作單字面讀法（分子 1＋七家實績支撐全額，不去重；上限 1）＝WIF_Evidence_Hi", "比", {y: f"=IF({DENH(y)}<=0,1,MIN(1,({YC[y]}{NVR['evso']}-{EVCUT(y)}+{YC[y]}{NVR['evact']})/{DENH(y)}))" for y in EY},
         "v0.3.6 區間高端（檢核清單 A 節第 3 項）：七家站點與七家資本支出實績是同一批 GW 的兩種證據，相加會重複計入，故為上限讀法", "0.0%")
    nrow("evlo", "　低：只計站點證據（SiteOnly 分子 1 − W-1 假設部分；不計七家已公布資本支出實績支撐）＝WIF_Evidence_Lo", "比", {y: f"=IF({DENL(y)}<=0,1,MIN(1,MAX(0,{YC[y]}{NVR['evso']}-{EVCUT(y)})/{DENL(y)}))" for y in EY},
         "v0.3.6 區間低端：同分母；分子只留等級 3 已確認站點（＝本列與基準的差即七家實績超出站點的部分 evex）", "0.0%")
    nrow("evxcn", "不含中國的證據比例＝分子 ÷（分母 − 中國年新增）（v0.5.0）", "比", {y: f"=MIN(1,{YC[y]}{NVR['evnum']}/({YC[y]}{NVR['evden']}-{YC[y]}{NVR['evcn']}))" for y in EY}, "只看本供應鏈會接到訂單的部分", "0.0%")
    nrow("evo", "　對照：分母用 ④ 原值讀法", "比", {y: f"=IF(({YC[y]}{NVR['evmain']}+{YC[y]}{NVR['evg4o']}+{YC[y]}{NVR['evw2']})<=0,1,MIN(1,{YC[y]}{NVR['evnum']}/({YC[y]}{NVR['evmain']}+{YC[y]}{NVR['evg4o']}+{YC[y]}{NVR['evw2']})))" for y in EY}, "", "0.0%")
    nrow("evcov", "　對照：v1.0 量法 WIF_Coverage（自身路徑分母、只計站點）", "比", {y: f"=Deploy!{YC[y]}{DR['cov']}" for y in EY}, "", "0.0%")
    # H3：逐年協調狀態
    CP.cell(r, 1, "H3. 逐年協調狀態（v0.3.6 起改為參考：依規則 v1.4.3，逐年協調狀態的唯一權威是 Siliconomics siliconomics/data/baseline_status.json；下列 Wattonomics 側自評只作參考，不作判定）").font = BOLD; r += 1
    hdr(CP, r, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"]); r += 1
    nrow("csilst", "Siliconomics 權威狀態（baseline_status.json；status｜label）", "—", {y: f"=sil_bs_lab_{y}" for y in EY},
         f"In S14 sil_bs_lab_*（Derived，SRC_GL_351）：{BS_DESC}；建置時由 json 重寫。下游與協調判定只讀本列（權威在 Siliconomics）", "General")
    for c_ in range(4, 14): CP.cell(NVR["csilst"], c_).fill = KEY
    nrow("csil", "Siliconomics 證據比例（baseline_status siliconomics.evidence_share.base）", "比", {y: f"=sil_bs_ev_{y}" for y in EY},
         "v0.3.6：改讀 In S14 sil_bs_ev_*（Siliconomics 自量；低／高見 In）；取代 v0.3.1 In sil_ev_* 舊值（0.44／0／0／0／0，已停用）。2030 Siliconomics 無值（空白＝0）", "0.0%")
    nrow("csillo", "　Siliconomics 證據比例 低", "比", {y: f"=sil_bs_ev_{y}_lo" for y in EY if BS["years"].get(str(y))}, "", "0.0%")
    nrow("csilhi", "　Siliconomics 證據比例 高", "比", {y: f"=sil_bs_ev_{y}_hi" for y in EY if BS["years"].get(str(y))}, "", "0.0%")
    CP.cell(r, 1, "　以下為 Wattonomics 側自評（參考，不作判定）：以本庫證據比例與上列 Siliconomics 證據比例套規則 C3 緩衝區；未含規則 v1.3「區間跨線即待定」與 v1.4 連續法，與權威狀態不同時以權威為準").font = BOLD; r += 1
    EVc = lambda y: f"{YC[y]}{NVR['ev']}"; SVc = lambda y: f"{YC[y]}{NVR['csil']}"
    # r1 第 7 項：緩衝區（規則 v1.1 C3 第二次判定起）：上次無證據 → 須 ≥ coord_enter（55%）才進入；上次有證據 → 須 < coord_thr 低（45%）才退出
    bf = lambda ev_, pv_: f'IF(coord_buf_on=1,IF({pv_}=1,{ev_}>=coord_thr_lo,{ev_}>=coord_enter),{ev_}>=coord_thr)'
    nrow("cpw", "〔自評參考〕上次判定（v0.3.1）Wattonomics 是否有證據（In prev_ev_w_*；1＝是）", "旗標", {y: f"=prev_ev_w_{y}" for y in EY}, "以 v0.3.1 結果填（WIF_Evidence 0.887／0.494／0.535／0.202／0.218；門檻 50%）", "0")
    nrow("cps", "〔自評參考〕上次判定（v0.3.1）Siliconomics 是否有證據（In prev_ev_s_*；1＝是）", "旗標", {y: f"=prev_ev_s_{y}" for y in EY}, "v0.3.1 csil 0.44／0／0／0／0（< 50%）", "0")
    nrow("cfw", "〔自評參考〕本次 Wattonomics 有證據（緩衝：進入 ≥ coord_enter 55%、退出 < 45%）", "旗標", {y: f"=IF({bf(EVc(y), YC[y] + str(NVR['cpw']))},1,0)" for y in EY}, "規則 v1.1 C3：第二次判定起套 55%／45% 緩衝；coord_buf_on＝0 回首次判定 50%", "0")
    nrow("cfs", "〔自評參考〕本次 Siliconomics 有證據（同緩衝；讀上列 baseline_status 基準值）", "旗標", {y: f"=IF({bf(SVc(y), YC[y] + str(NVR['cps']))},1,0)" for y in EY}, "", "0")
    stf = lambda y, t: f'=IF(AND({EVc(y)}>={t},{SVc(y)}>={t}),"甲",IF(OR({EVc(y)}>={t},{SVc(y)}>={t}),"乙","丙"))'
    nrow("cst", "Wattonomics 側自評（參考，不作判定）：狀態（有證據旗標：緩衝區 55%／45%；甲乙丙）", "—", {y: f'=IF(AND({YC[y]}{NVR["cfw"]}=1,{YC[y]}{NVR["cfs"]}=1),"甲",IF(OR({YC[y]}{NVR["cfw"]}=1,{YC[y]}{NVR["cfs"]}=1),"乙","丙"))' for y in EY}, "甲＝兩層都有證據；乙＝只有一層；丙＝兩層都是外推", "General")
    nrow("cst67", "　Wattonomics 側自評（參考，不作判定）：狀態（門檻 67%；對照）", "—", {y: stf(y, "coord_thr_hi") for y in EY}, "", "General")
    nrow("clead", "　Wattonomics 側自評（參考，不作判定）：乙狀態時有證據的一層", "—", {y: f'=IF({YC[y]}{NVR["cst"]}="乙",IF({YC[y]}{NVR["cfw"]}=1,"Wattonomics","Siliconomics"),"—")' for y in EY}, "", "General")
    tagf = lambda y: (f'=IF({YC[y]}{NVR["cst"]}="甲","甲：兩層都有證據，±15% 容差對帳（橋接表 ③；不在容差內則對帳中、待診斷）",'
                      f'IF(AND({YC[y]}{NVR["cst"]}="乙",{YC[y]}{NVR["clead"]}="Siliconomics"),"乙（Siliconomics 有證據）：Siliconomics 為準；Wattonomics 只經對帳單吸收下游實績（C5）",'
                      f'IF(coord_cov_done=1,IF({YC[y]}{NVR["cst"]}="乙","乙（Wattonomics 有證據）：Wattonomics 為準","丙：上游約束（Wattonomics 換算值）"),'
                      f'IF({YC[y]}{NVR["cst"]}="乙","對帳中（乙、Wattonomics 有證據；待覆蓋補齊 v0.3.2）","對帳中（丙；待覆蓋補齊 v0.3.2）"))))')
    nrow("ctag", "Wattonomics 側自評（參考，不作判定）：協調標示", "—", {y: tagf(y) for y in EY}, "v0.3.6：只作參考；權威狀態見本節第一列（baseline_status.json）。規則 C3、C6；coord_cov_done＝1（v0.3.2 W-1 完成後覆蓋視為補齊）", "General")
    # H4：④＋W2 調整後比值（兩讀法）
    CP.cell(r, 1, "H4. 調整後比值（Wattonomics 年新增＋④＋W2）÷ Siliconomics 部署 GW（SIF_DeployGW_Base）——④ 兩讀法並列").font = BOLD; r += 1
    nrow("ar0", "比值（未調整；同上方「比值（瓦帳 主路徑 ÷ Siliconomics）」）", "x", {y: f"={YC[y]}{CPR['rA']}" for y in CY}, "", "0.000")
    nrow("arw", "比值（＋④ 實績下限讀法＋W2）", "x", {y: f"=({YC[y]}{NVR['evmain']}+{YC[y]}{NVR['evg4w']}+{YC[y]}{NVR['evw2']})/{sv('SIF_DeployGW_Base', y)}" for y in CY},
         "工作單「W1＋W2 調整後比值」依 Siliconomics r4_bridge p5（Wattonomics 調整後＝＋④＋W2）讀為 ④＋W2（待判斷）；口徑不同（上線年實體 vs 出貨年成本等值），只並列", "0.000")
    nrow("aro", "比值（＋④ 原值讀法＋W2）", "x", {y: f"=({YC[y]}{NVR['evmain']}+{YC[y]}{NVR['evg4o']}+{YC[y]}{NVR['evw2']})/{sv('SIF_DeployGW_Base', y)}" for y in CY}, "", "0.000")
    # H5：W-4 五家資本支出與 Siliconomics 顆數假設並排
    CP.cell(r, 1, "H5. 五家資本支出（Wattonomics 甲2，In Y9 個股模型）與 Siliconomics 顆數假設並排（W-4；只並列）").font = BOLD; r += 1
    hdr(CP, r, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"]); r += 1
    OWN = {"googl": ("SIF_UnitsPlat_tpu", "Google TPU 顆數（全部 TPU，含外售／外租）"), "amzn": ("SIF_UnitsPlat_trn", "AWS Trainium 顆數"),
           "msft": ("SIF_UnitsPlat_oth", "其他 ASIC 顆數合計（含 Maia、MTIA、Ascend；無逐家拆分）"), "meta": ("SIF_UnitsPlat_oth", "其他 ASIC 顆數合計（含 MTIA、Maia、Ascend；無逐家拆分）")}
    W4Y = (2026, 2027, 2028, 2029)
    for p in ("msft", "googl", "amzn", "meta", "orcl"):
        R_ = XR[p]
        nrow(f"w4cy_{p}", f"{PN[p]}：曆年資本支出（CapexGW；In Y9）", "US$B", {y: f"=CapexGW!{YC[y]}{R_['cy']}" for y in W4Y}, "", "0.0")
        nrow(f"w4ai_{p}", f"　{PN[p]}：曆年 AI 資本支出", "US$B", {y: f"=CapexGW!{YC[y]}{R_['ai']}" for y in W4Y}, "", "0.0")
        nrow(f"w4gw_{p}", f"　{PN[p]}：甲2 年新增 IT GW（付款年）", "GW", {y: f"=CapexGW!{YC[y]}{R_['gw']}" for y in W4Y}, "", "0.00")
        nrow(f"w4sh_{p}", f"　Siliconomics：{PN[p]} 加速器採購中 NVIDIA 金額份額（SIF_nvsh_{BUY[p]}）", "比",
             {y: f"=SIL_nvsh_{BUY[p]}_{str(y)[2:]}" for y in (2026, 2027)}, "Siliconomics 逐買方份額只到 2027", "0.0%")
        if p in OWN:
            k_, lab_ = OWN[p]
            nrow(f"w4u_{p}", f"　Siliconomics：{lab_}", "百萬顆", {y: f"={sv(k_, y)}" for y in W4Y}, "原始顆數（2027 為 HBM 截頂後；未乘 S33 係數）", "0.00")
        else:
            nrow(f"w4u_{p}", f"　Siliconomics：{PN[p]} 無自研加速器顆數（AMD、NVIDIA 為全市場平台顆數，無逐家拆分）", "—", {}, "")
    nrow("w4coef", "Siliconomics 基準顆數係數（SIF_UnitsCoef_Base；決策 S33）", "x", {y: f"={sv('SIF_UnitsCoef_Base', y)}" for y in W4Y},
         "S33 型水準係數（規則 v1.1 改寫對象）；Wattonomics 不乘（GL01-76），只揭露", "0.00")
    nrow("w4raw", "Siliconomics 原始顆數讀數（供給側）＝SIF_DeployGW_Base ÷ 係數", "GW", {y: f"={sv('SIF_DeployGW_Base', y)}/{sv('SIF_UnitsCoef_Base', y)}" for y in W4Y}, "", "0.00")
    # ---- I. W-1 七家以外買方路徑（v0.3.2；工作單 20261114 X1–X7）：三條線、敏感度、OEM 交叉檢核 ----
    r += 1
    CP.cell(r, 1, "I. 七家以外買方路徑（v0.3.2 W-1；In T2 neo／sov 納入列＋S13 參數）：三條線（新雲、主權、OEM 交叉檢核）、敏感度。新路徑取代 neo、sov 站點路徑（X7）；CoreWeave、Nebius 仍在甲2 資本支出路徑，不重複計").font = BOLD; r += 1
    CP.cell(r, 1, "規則：先扣已公開的對七家合約（納入＝0，改 1 即還原）、其餘未揭露客戶基準 50%（0–100%）；Anthropic 經 Fluidstack 租用算 Anthropic（七家以外）；出租方與承租方同一批 MW 只算一次（以最終使用者計）；MW 未標口徑取 IT；2028–29 只有實績與已簽約撐住的部分入基準。主權：只有已簽約站點入基準，目標與 MOU 只入 Sens"); r += 1
    hdr(CP, r, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"]); r += 1
    W1Y = (2026, 2027, 2028, 2029)
    PLN, PLS = PR["neo"], PR["sov"]
    X6Y = tuple(y for y in YEARS if y >= 2026)
    nrow("x6_on", "X6 開關：Assumed 補差額年（④ 起算年 g4_y0 起；2027–2029＝1；2030 依 gap_carry30；2031 起＝0）", "—", {y: (f"={yon(y, 'g4_y0')}" if y <= 2030 else "=0") for y in X6Y},
         "r1 第 1 項（chat 端 2026-11-14；Andy 11:26『沒有證據時先靠該層非證據的估計，證據到哪就到哪』、規則 v1.1『覆蓋缺口不得當需求不足』）：七家以外每條線、每年，基準＝MAX（有證據撐住的年增量, 原 ④ 的 Assumed 年增）", "0")
    for L_, p_, bk_, nm_ in (("n", "neo", "g4_b4", "新雲（其他新雲，不含 CoreWeave、Nebius）"), ("s", "sov", "g4_b3", "主權（中國以外）")):
        nrow(f"x6{L_}_cp", f"X6 {nm_}：T2 納入列年新增（Players 當年 T2 園區上線）", "GW", {y: f"=Players!{YC[y]}{PR[p_]['cp']}" for y in X6Y}, "", "0.000")
        nrow(f"x6{L_}_u", "　其中 X2 未揭露客戶 × w1_und（T2 Assumed 列；不是證據）", "GW", {y: (f"={YC[y]}{NVR['evw1u']}" if (L_ == "n" and y <= 2030) else "=0") for y in X6Y},
             "cp_neo_iren27、cp_neo_bp1、cp_w1u_crusoe27–29" if L_ == "n" else "主權無未揭露客戶列", "0.000")
        nrow(f"x6{L_}_e", "　E＝有證據撐住的年增量（等級 1 實績、等級 2 已簽約、等級 3 已確認站點）", "GW", {y: f"={YC[y]}{NVR['x6' + L_ + '_cp']}-{YC[y]}{NVR['x6' + L_ + '_u']}" for y in X6Y}, "", "0.000")
        S26 = "+".join(f'SUMIFS(Pipeline!$L${CR0}:$L${CR1},Pipeline!$A${CR0}:$A${CR1},"{k_}",Pipeline!$N${CR0}:$N${CR1},2026)' for k_ in ("cp_w1s_kddi", "cp_w1s_reliance"))
        nrow(f"x6{L_}_a", f"　A＝原 ④ 的 Assumed 年增（{bk_}）" + ("；2026 主權＝KDDI 堺 48 MW＋Reliance 120 MW（Assumed 點值，r2）" if L_ == "s" else ""), "GW",
             {y: (f"={S26}" if (L_ == "s" and y == 2026) else f"={YC[y]}{NVR['x6_on']}*{bk_}") for y in X6Y},
             f"{bk_}：基準 0.65（主權）／0.80（新雲），低 0、高 2.71／2.00（Assumed；診斷 (b3)(b4)）。r2 第 4 項：主權 2026 依規則 C0 第 7 點不得歸零，以 KDDI 堺 48 MW 已營運（僅媒體標題）＋Reliance 120 MW 年底投運指引＝0.168 GW 入基準（區間 0–0.168）、不入證據分子、進分母" if L_ == "s" else f"{bk_}：基準 0.80，低 0、高 2.00（Assumed；診斷 (b4)）", "0.000")
        nrow(f"x6{L_}_base", "　基準年新增＝MAX（E, A）；開關關閉年＝T2 納入列", "GW", {y: (f"=MAX({YC[y]}{NVR['x6' + L_ + '_e']},{YC[y]}{NVR['x6' + L_ + '_a']})" if (L_ == "s" and y == 2026) else f"=IF({YC[y]}{NVR['x6_on']}=0,{YC[y]}{NVR['x6' + L_ + '_cp']},MAX({YC[y]}{NVR['x6' + L_ + '_e']},{bk_}))") for y in X6Y},
             "證據比 Assumed 大時用證據；證據部分（含已入基準的 Anthropic 夥伴）先算，Assumed 只補差額（不重複）", "0.000")
        nrow(f"x6{L_}_top", "　補差額＝基準 − T2 納入列（進 CapexGW 主路徑與 Deploy 主路徑調整；可為負：T2 的 50% 未揭露客戶列被 MAX 取代）", "GW", {y: f"={YC[y]}{NVR['x6' + L_ + '_base']}-{YC[y]}{NVR['x6' + L_ + '_cp']}" for y in X6Y}, "", "0.000")
        nrow(f"x6{L_}_asm", "　Assumed 部分＝基準 − E（入基準、不入證據比例分子、留在分母）", "GW", {y: f"={YC[y]}{NVR['x6' + L_ + '_base']}-{YC[y]}{NVR['x6' + L_ + '_e']}" for y in X6Y}, "", "0.000")
        nrow(f"x6{L_}_hix", "　高端增量＝MAX（E, A 高）− 基準", "GW", {y: f"=IF({YC[y]}{NVR['x6_on']}=0,0,MAX({YC[y]}{NVR['x6' + L_ + '_e']},{bk_}_hi)-{YC[y]}{NVR['x6' + L_ + '_base']})" for y in X6Y}, "高值＝原區間高（2.71／2.00）", "0.000")

    nrow("w1n_ye", "線 1 新雲（其他新雲；不含 CoreWeave、Nebius）：年底上線 IT GW", "GW", {y: f"=N(CapexGW!{YC[y]}{XRX['neo']['ye']})" for y in YEARS}, "2024、2025 為既有存量輸入（500 MW 2025，Assumed）；2026 起＝前年＋T2 納入列＋X6 補差額", "0.000")
    nrow("w1n_add", "　年新增 IT GW（基準）", "GW", {y: f"=CapexGW!{YC[y]}{XRX['neo']['main']}" for y in YEARS if y >= 2026}, "", "0.000")
    nrow("w1n_asm", "　　其中 Assumed（X6：MAX 補差額；不計證據；v0.4.0 起先扣政治與融資折減）", "GW", {y: f"=MAX(0,{YC[y]}{NVR['x6n_asm']}-CapexGW!{YC[y]}{PCROW['neo']})" for y in EY}, "", "0.000")
    nrow("w1n_ev", "　　其中 有證據撐住（實績、已簽約、已確認站點）", "GW", {y: f"={YC[y]}{NVR['x6n_e']}" for y in EY}, "cp_w1_lmar26（63 MW；已扣 2025 年底已運轉 39 MW）、cp_w1_abern、cp_neo_twf1／twf2、cp_neo_lmar（CB-5）、cp_w1_lmar_cb4、cp_neo_barber（168）、cpx_neo_hut8（Anthropic；等級 2、3）", "0.000")
    nrow("w1s_ye", "線 2 主權（中國以外）：年底上線 IT GW", "GW", {y: f"=N(CapexGW!{YC[y]}{XRX['sov']['ye']})" for y in YEARS}, "無已簽約站點證據（HUMAIN＝目標／framework、Reliance＝指引、KDDI＝標題、Stargate UAE＝OpenAI 七家、Mistral 96 MW＝公司公告）→ E＝0，基準＝Assumed 年增（g4_b3）", "0.000")
    nrow("w1s_add", "　年新增 IT GW（基準）", "GW", {y: f"=CapexGW!{YC[y]}{XRX['sov']['main']}" for y in YEARS if y >= 2026}, "", "0.000")
    nrow("w1s_asm", "　　其中 Assumed（X6；v0.4.0 起先扣政治與融資折減）", "GW", {y: f"=MAX(0,{YC[y]}{NVR['x6s_asm']}-CapexGW!{YC[y]}{PCROW['sov']})" for y in EY}, "", "0.000")
    nrow("w1s_ev", "　　其中 有證據撐住", "GW", {y: f"={YC[y]}{NVR['x6s_e']}" for y in EY}, "", "0.000")
    nrow("w1_tot", "線 1＋線 2 年新增 IT GW（基準）", "GW", {y: f"={YC[y]}{NVR['w1n_add']}+{YC[y]}{NVR['w1s_add']}" for y in W1Y}, "", "0.000")
    kl = lambda keys, y, onlyinc=False: "+".join(f'SUMIFS(Pipeline!$L${CR0}:$L${CR1},Pipeline!$A${CR0}:$A${CR1},"{k_}",Pipeline!$N${CR0}:$N${CR1},{y}' + (f',Pipeline!$O${CR0}:$O${CR1},1' if onlyinc else '') + ')' for k_ in keys)
    SENS_A = ["cp_neo_monarch1", "cpx_neo_nexus", "cpx_neo_gsyd1", "cp_sov_hum1", "cp_sov_hum2", "cp_sov_hum3", "cp_w1s_reliance", "cp_w1s_kddi", "cpx_sov_ajm", "cpx_sov_esgiga", "cpx_sov_mis"]
    SENS_B = ["cp_neo_iren", "cp_neo_pf2", "cp_w1d_aws_cipher", "cp_w1d_df2", "cpx_sov_uae", "cpx_neo_cer"]   # v0.3.5 ④：Nscale→Microsoft（Sines、Texas、Narvik）已改納入、記在出租方，移出 Sens(b)
    nrow("w1_sa", "Sens(a) 只入 Sens 的七家以外容量（計畫、目標、指引、媒體標題；若全部計入的年新增）", "GW", {y: "=" + kl(SENS_A, y) for y in W1Y},
         "cp_neo_monarch1（Nscale Monarch 1,350 MW）、Nexus Hubbard 500 MW（Anthropic；MW 未揭露）、GreenSquareDC 15 MW、HUMAIN 三列（目標）、Reliance 120 MW（指引）、KDDI 48 MW（標題）、Khazna Ajman 30 MW、西班牙 Gigafactory 55 MW；上線年依公告時程（HUMAIN 2026-12／2027／2030 不在 2026–2029 內者只計對應年）", "0.000")
    nrow("w1_sb", "Sens(b) X2 去重還原：對七家合約（若改納入＝1 的年新增）", "GW", {y: "=" + kl(SENS_B, y) for y in W1Y},
         "IREN→Microsoft H2–4（已確認延遲，基準年 2027；v0.3.5 查證為 Microsoft 融資租賃、維持不納入）、Applied Digital PF2／DF2（視為七家）、Cipher→AWS 300 MW、Stargate UAE（OpenAI）、Cerebras 750 MW（OpenAI）", "0.000")
    nrow("w1_alt", "對照：若基準＝MAX（E ＋ T2 的 50% 未揭露客戶列, A）的年新增差（新雲；不入基準）", "GW", {y: f"=IF({YC[y]}{NVR['x6_on']}=0,0,MAX({YC[y]}{NVR['x6n_e']}+{YC[y]}{NVR['x6n_u']},{YC[y]}{NVR['x6n_a']}/{YC[y]}{NVR['x6_on']})-{YC[y]}{NVR['x6n_base']})" for y in W1Y},
         "r1 之前（v0.3.2 首版）基準＝T2 納入列（含 50% 未揭露客戶）；r1 改 MAX（E, A），本列顯示兩讀法差", "0.000")
    nrow("w1_lo", "七家以外年新增：低＝只有證據（E）", "GW", {y: f"={YC[y]}{NVR['x6n_e']}+{YC[y]}{NVR['x6s_e']}" for y in W1Y}, "", "0.000")
    nrow("w1_hi", "七家以外年新增：高＝原區間高（MAX（E, A 高））；v0.4.0 起 2029 年已扣政治與融資折減", "GW", {y: f"={YC[y]}{NVR['w1_tot']}+{YC[y]}{NVR['x6n_hix']}+{YC[y]}{NVR['x6s_hix']}" for y in W1Y}, "Sens(a)(b) 是另一讀法（證據層級放寬），不加總；見上列", "0.000")
    nrow("w1_oem", "線 3 OEM 交叉檢核：AI 伺服器營收（Dell FY27 指引＋Supermicro FY27 中點＋HPE 年化；US$B；不入基準）", "US$B", {2026: "=oem_dell+oem_smci+oem_hpe"},
         "Supermicro 含非 AI、營收含銷給七家與新雲者；Dell／Supermicro／HPE 財年錯開（約 CY2026 至 2027H1）；只作上限交叉檢核（X1(3)）", "0.0")
    nrow("w1_oemgw", "　隱含 GW 上限＝營收 ÷ 每 IT GW IT capex（NVIDIA 世代加權；2026 值）", "GW", {2026: f"={YC[2026]}{NVR['w1_oem']}/CapexGW!{YC[2026]}{XIT}"},
         "伺服器只是 IT capex 的一部分（其餘為網路、儲存）→ 此值是 OEM 路徑 GW 的上限讀法", "0.00")
    nrow("w1_oemr", "　七家以外基準年新增 ÷ OEM 隱含 GW 上限", "比", {2026: f"={YC[2026]}{NVR['w1_tot']}/{YC[2026]}{NVR['w1_oemgw']}"},
         "新雲、主權在 OEM 出貨中的占比越低，基準越可能低估（NVIDIA 稱新雲、主權、企業等約占資料中心一半：只有轉載、無直接引語，參照列 W1#67）", "0.0%")
    # r1 X6：CapexGW neo／sov 主路徑年新增改為 Compare 儲存格參照
    import re as _re
    _tm = {}
    for L_, p_ in (("n", "neo"), ("s", "sov")):
        for y in X6Y:
            _tm[f"X6B_{p_}_{y}"] = f"Compare!{YC[y]}{NVR['x6' + L_ + '_base']}"
    for y in X6Y: _tm[f"X6A_neo_{y}"] = f"Compare!{YC[y]}{NVR['x6n_asm']}"   # v0.5.1：新雲基準中沒有站點的假設值
    for _row in CX.iter_rows():
        for _c in _row:
            if isinstance(_c.value, str) and "@@" in _c.value:
                _c.value = _re.sub(r"@@(X6[AB]_[a-z]+_\d{4})@@", lambda m: _tm[m.group(1)], _c.value)
    # ---- r1 第 5 項：CoreWeave、Nebius 容量交叉檢核與 X2 去重可見性（r2 補建：r1 的程式誤刪） ----
    r += 1
    CP.cell(r, 1, "I2. CoreWeave、Nebius 容量交叉檢核與 X2 去重可見性（r1 第 5 項；r2 補建）").font = BOLD; r += 1
    hdr(CP, r, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"]); r += 1
    XC4 = (2026, 2027, 2028, 2029)
    nrow("xc_crwv_ev", "CoreWeave 2026Q3 在役電力（IT；Verified；2026 年底下限；In w1_crwv_q3）", "GW", {2026: "=w1_crwv_q3/1000"}, "IR：Added more than 200 MWs of active power to reach over 1.7 GW；CFO：critical IT load（Z1 A2-1）", "0.000")
    nrow("xc_crwv_ye", "　模型 CoreWeave 年底上線 IT GW（CapexGW；2026 取 MAX（資本支出路徑, 證據））", "GW", {y: f"=CapexGW!{YC[y]}{XR['crwv']['ye']}" for y in XC4}, "", "0.000")
    nrow("xc_crwv_pth", "　　對照：未套下限的資本支出路徑 2026 年底（v0.3.1 值）", "GW", {2026: f"=CapexGW!{YC[2025]}{XR['crwv']['ye']}+CapexGW!{YC[2026]}{XR['crwv']['on']}"}, "1.498 GW（< 證據 1.7 GW）", "0.000")
    nrow("xc_crwv_gd", "　年底指引 > 1.85 GW（Interested-party；只入 Sens）", "GW", {2026: f"=In!{IC[2026]}{INROW['mw_crwv']}/1000"}, "公司指引；模型 2026 年底 1.70 GW 低於指引", "0.000")
    nrow("xc_nbis_ev", "Nebius 在役或 connected 電力：Q3 6-K 沒有揭露數字（只有已簽約 >4 GW）→ 不調整", "GW", {}, "Z1 A3-2：無 MW；Q1 信 800 MW–1 GW 年底 connected 目標在 Q3 信文字版未重申", "0.000")
    nrow("xc_nbis_ye", "　模型 Nebius 年底上線 IT GW（CapexGW）", "GW", {y: f"=CapexGW!{YC[y]}{XR['nbis']['ye']}" for y in XC4}, "", "0.000")
    nrow("xc_nbis_gd", "　年底 connected 目標（In mw_nbis 2026；Interested-party）", "GW", {2026: f"=In!{IC[2026]}{INROW['mw_nbis']}/1000"}, "", "0.000")
    nrow("xc_crwv_sh", "X2 去重可見性：CoreWeave 對 OpenAI＋Meta 合約占 backlog", "%", {2026: "=(xc_crwv_oai+xc_crwv_meta)/xc_crwv_bl"}, "OpenAI 22.4B、Meta 35.2B；餘為 Microsoft 及未具名客戶", "0.0%")
    nrow("xc_crwv_gw", "　對應 CoreWeave 年底 GW（按合約金額比例；資訊列，不自買方扣）", "GW", {y: f"={YC[y]}{NVR['xc_crwv_ye']}*${YC[2026]}${NVR['xc_crwv_sh']}" for y in XC4}, "金額比例只是量級；實際 GW 分配未揭露", "0.00")
    nrow("xc_nbis_sh", "X2 去重可見性：Nebius 對 Microsoft＋Meta 合約占 RPO（2026 欄＝低 17.4B；2027 欄＝高 19.4B）", "%", {2026: "=(xc_nbis_msft_lo+xc_nbis_meta)/xc_nbis_rpo", 2027: "=(xc_nbis_msft_hi+xc_nbis_meta)/xc_nbis_rpo"}, "借用年欄作低、高", "0.0%")
    nrow("xc_nbis_gw", "　對應 Nebius 年底 GW（按合約金額比例，低；資訊列，不自買方扣）", "GW", {y: f"={YC[y]}{NVR['xc_nbis_ye']}*${YC[2026]}${NVR['xc_nbis_sh']}" for y in XC4}, "", "0.00")
    CP.cell(r, 1, "不需另扣的理由：CoreWeave、Nebius 在 Players 是各自一個玩家（不在 neo 內），GW 只在營運者計一次（甲2 資本支出路徑）；Meta、Microsoft、OpenAI 付給兩家的是服務採購，不在買方自己的資本支出路徑（甲2 以買方自有資本支出推 GW）。上方兩列顯示重疊量級。待判斷：Microsoft 融資租賃（lease_msft）是否含 Nebius／IREN 等第三方容量；OpenAI 路徑與 CoreWeave 容量的分界"); r += 1
    CP_LAST = r
    CP.column_dimensions["A"].width = 40; CP.column_dimensions["N"].width = 60

    # ================= FundRaw：F 段融資證據（G 段判定；Funding 頁以 SUMIFS 讀本頁） =================
    fund = json.load(open(FUND, encoding="utf-8"))
    for e in fund["funding"]:   # v0.5.0：NVIDIA 對 Ohio 園區的擔保為記者轉述、尚未簽約，不是已發生的融資
        if e["id"] == "F#180":
            e["use"] = 0; e["gnote"] = (e["gnote"] or "") + "；v0.5.0：尚未簽約，改不採用（原採用＝1）"
    FR["A1"] = ("FundRaw — F_funding.csv 全部列（USD B）＋G 段獨立核對判定與更正（tools/import_funding.py）。採用＝1：G 段判屬實、小誤已更正、§4 重算確認或已改引 6-K；"
                "無法核對與未抽查＝0（只列此頁）。期間桶：2024／2025／2026（最新期）、post（期後）、guide（指引）、other")
    hdr(FR, 3, ["ID", "玩家", "鍵", "期間", "桶", "項目", "值", "單位", "說明", "標記", "來源", "網址", "G 段判定", "G 段更正", "採用"])
    r = 4
    for e in fund["funding"]:
        for j, k in enumerate(("id", "player", "pkey", "period", "bucket", "item", "value", "unit", "detail", "tag", "source", "url", "verdict", "gnote", "use"), 1):
            c = FR.cell(r, j, e[k] if e[k] is not None else "")
            if k == "value" and e["use"]: c.font = BLUE
        if not e["use"]:
            for j in range(1, 16): FR.cell(r, j).font = Font(color="808080")
        r += 1
    FR0, FR1 = 4, r - 1
    for col, w in zip("ABCDEFGHIJKLMNO", (8, 14, 6, 12, 7, 18, 9, 7, 50, 18, 30, 30, 14, 40, 5)):
        FR.column_dimensions[col].width = w
    def fsum(pk, b, items):
        its = items if isinstance(items, (list, tuple)) else [items]
        return "+".join(f'SUMIFS(FundRaw!$G${FR0}:$G${FR1},FundRaw!$C${FR0}:$C${FR1},"{pk}",FundRaw!$E${FR0}:$E${FR1},"{b}",FundRaw!$F${FR0}:$F${FR1},"{it}",FundRaw!$O${FR0}:$O${FR1},1)' for it in its)
    def fcnt(pk, b, items):
        its = items if isinstance(items, (list, tuple)) else [items]
        return "+".join(f'COUNTIFS(FundRaw!$C${FR0}:$C${FR1},"{pk}",FundRaw!$E${FR0}:$E${FR1},"{b}",FundRaw!$F${FR0}:$F${FR1},"{it}",FundRaw!$O${FR0}:$O${FR1},1)' for it in its)

    # ================= Funding：玩家 × 年 資金來源 =================
    FD["A1"] = ("Funding — 玩家 × 期間（2024、2025、2026 最新期；USD B）的資本支出與資金來源。數值以 SUMIFS 由 FundRaw（只取採用＝1）彙總；空白＝未揭露或未採用。"
                "資金來源比例＝支付順序（Decisions GL11-02）：內部現金 → 融資租賃 → 股權 → 債 → 其餘（現金水位／未揭露）；表外與尚未起租另列，不進分母")
    FD["A2"] = "期間標籤見 FundRaw 與 import_funding.py BUCKET（財年：Microsoft 7–6 月、Oracle 6–5 月）；期後事件與指引（post／guide）另列於下方"
    FD["A3"] = ("兩種口徑：【支付順序】假設資本支出先由營業現金流支付、再依序租賃→股權→債，所以營業現金流足以支付時外部資金比例為 0（外部資金被排在營業現金流之後，例如 GOOGL 2025 發債 64.6、"
                "META 2025 發債 30 與 Hyperion 27.3 都不出現）；【總額】＝期間外部資金全額（發債＋定期貸款＋GPU 債＋私募信貸＋新增融資租賃＋表外合資＋股權）÷ 資本支出，與營業現金流 ÷ 資本支出並列，"
                "兩者合計可 > 100%（多出的部分用於回饋、現金水位或期後）。互動頁預設顯示總額口徑")
    FITEMS = [("ocf", "營業現金流", ["ocf"]), ("capex_cash", "現金資本支出", ["capex_cash"]), ("fin_lease", "新增融資租賃", ["fin_lease_new"]),
              ("capex_fl", "含融資租賃資本支出", ["capex_incl_fl"]), ("fcf", "自由現金流", ["fcf"]),
              ("bond", "公司債", ["bond_issue"]), ("term", "定期貸款", ["term_loan"]), ("gpu", "GPU 擔保債", ["gpu_debt"]), ("pc", "私募信貸", ["private_credit"]),
              ("ndc", "淨負債變化", ["net_debt_change"]), ("lnc", "尚未起租租賃承諾（期末存量）", ["lease_not_commenced"]),
              ("jv", "表外合資曝險（當期出資／債）", ["jv_offbalance"]), ("jvx", "合資最大損失曝險（存量）", ["jv_exposure"]),
              ("eq", "股權募資", ["equity_round"]), ("vf", "供應商融資／策略投資", ["vendor_financing"]), ("bb", "買回＋股利", ["buyback_div"]),
              ("talks", "洽談中（不計入）", ["gpu_debt_talks"]), ("refi", "再融資（不重複計入）", ["bridge_refi"])]
    hdr(FD, 4, ["玩家", "鍵", "期間", "期間標籤"] + [x[1] for x in FITEMS] + ["資本支出（分母）", "內部現金", "融資租賃", "股權", "債", "其餘",
                                                     "內部現金 %", "融資租賃 %", "股權 %", "債 %", "其餘 %", "外部募資合計", "債 ÷ 外部", "股 ÷ 外部", "租賃 ÷ 外部",
                                                     "【總額】外部資金", "【總額】外部 ÷ 資本支出", "【總額】營業現金流 ÷ 資本支出", "【總額】債 ÷ 資本支出", "【總額】股 ÷ 資本支出", "【總額】租賃＋表外 ÷ 資本支出"])
    FCOL = {k: get_column_letter(5 + i) for i, (k, _, _) in enumerate(FITEMS)}
    base_ = 5 + len(FITEMS)
    RC = {k: get_column_letter(base_ + i) for i, k in enumerate(("den", "s_int", "s_fl", "s_eq", "s_debt", "s_res", "p_int", "p_fl", "p_eq", "p_debt", "p_res", "ext", "x_debt", "x_eq", "x_fl",
                                                                 "g_ext", "g_extr", "g_ocfr", "g_debtr", "g_eqr", "g_flr"))}
    r = 5; FDR = {}
    FPL = [("msft", "Microsoft"), ("googl", "Alphabet"), ("amzn", "Amazon"), ("meta", "Meta"), ("orcl", "Oracle"), ("crwv", "CoreWeave"), ("nbis", "Nebius"),
           ("xai", "xAI（SpaceX）"), ("oai", "OpenAI"), ("ant", "Anthropic")]
    for pk, pn in FPL:
        for b in ("2024", "2025", "2026"):
            lab = fund["bucket"].get(pn, {}).get(b)
            if not lab: continue
            FD.cell(r, 1, pn); FD.cell(r, 2, pk); FD.cell(r, 3, int(b)); FD.cell(r, 4, lab[0])
            for k, _, its in FITEMS:
                c = FD.cell(r, int(openpyxl.utils.column_index_from_string(FCOL[k])), f'=IF(({fcnt(pk, b, its)})=0,"",{fsum(pk, b, its)})')
                c.number_format = "0.0"
            V = lambda k: f"N({FCOL[k]}{r})"
            den = f'IF({FCOL["capex_fl"]}{r}<>"",{FCOL["capex_fl"]}{r},IF({FCOL["capex_cash"]}{r}<>"",{FCOL["capex_cash"]}{r}+{V("fin_lease")},""))'
            FD[f"{RC['den']}{r}"] = f"={den}"
            D = f"{RC['den']}{r}"
            CC_, CF_ = f"{FCOL['capex_cash']}{r}", f"{FCOL['capex_fl']}{r}"
            FD[f"{RC['s_fl']}{r}"] = f'=IF({D}="","",IF(AND({CF_}<>"",{CC_}<>""),MAX(0,{CF_}-{CC_}),{V("fin_lease")}))'
            FD[f"{RC['s_int']}{r}"] = f'=IF(OR({D}="",{FCOL["ocf"]}{r}=""),"",MAX(0,MIN({V("ocf")},{D}-N({RC["s_fl"]}{r}))))'
            FD[f"{RC['s_eq']}{r}"] = f'=IF({D}="","",MAX(0,MIN({V("eq")},{D}-N({RC["s_int"]}{r})-N({RC["s_fl"]}{r}))))'
            FD[f"{RC['s_debt']}{r}"] = f'=IF({D}="","",MAX(0,MIN({V("bond")}+{V("term")}+{V("gpu")}+{V("pc")},{D}-N({RC["s_int"]}{r})-N({RC["s_fl"]}{r})-N({RC["s_eq"]}{r}))))'
            FD[f"{RC['s_res']}{r}"] = f'=IF({D}="","",{D}-N({RC["s_int"]}{r})-N({RC["s_fl"]}{r})-N({RC["s_eq"]}{r})-N({RC["s_debt"]}{r}))'
            for s_, p_ in (("s_int", "p_int"), ("s_fl", "p_fl"), ("s_eq", "p_eq"), ("s_debt", "p_debt"), ("s_res", "p_res")):
                c = FD.cell(r, openpyxl.utils.column_index_from_string(RC[p_]), f'=IF(OR({D}="",N({D})=0,{RC[s_]}{r}=""),"",{RC[s_]}{r}/{D})'); c.number_format = "0%"; c.fill = KEY
            FD[f"{RC['ext']}{r}"] = f'={V("bond")}+{V("term")}+{V("gpu")}+{V("pc")}+{V("eq")}+{V("fin_lease")}'
            for x_, k_ in (("x_debt", f'{V("bond")}+{V("term")}+{V("gpu")}+{V("pc")}'), ("x_eq", V("eq")), ("x_fl", V("fin_lease"))):
                c = FD.cell(r, openpyxl.utils.column_index_from_string(RC[x_]), f'=IF(N({RC["ext"]}{r})=0,"",({k_})/{RC["ext"]}{r})'); c.number_format = "0%"
            # 總額口徑：期間外部資金全額（不排序）÷ 資本支出；營業現金流 ÷ 資本支出
            FL_ = f'IF(AND({CF_}<>"",{CC_}<>""),MAX(0,{CF_}-{CC_}),{V("fin_lease")})'
            FD[f"{RC['g_ext']}{r}"] = f'={V("bond")}+{V("term")}+{V("gpu")}+{V("pc")}+{FL_}+{V("jv")}+{V("eq")}'
            for k_, num in (("g_extr", f"{RC['g_ext']}{r}"), ("g_ocfr", f'{FCOL["ocf"]}{r}'), ("g_debtr", f'({V("bond")}+{V("term")}+{V("gpu")}+{V("pc")})'),
                            ("g_eqr", V("eq")), ("g_flr", f'({FL_}+{V("jv")})')):
                cond = f'OR({D}="",N({D})=0' + (f',{FCOL["ocf"]}{r}=""' if k_ == "g_ocfr" else "") + ")"
                c = FD.cell(r, openpyxl.utils.column_index_from_string(RC[k_]), f'=IF({cond},"",{num}/{D})'); c.number_format = "0%"
                if k_ in ("g_extr", "g_ocfr"): c.fill = KEY
            FD[f"{RC['g_ext']}{r}"].number_format = "0.0"
            for k in ("den", "s_int", "s_fl", "s_eq", "s_debt", "s_res", "ext"):
                FD[f"{RC[k]}{r}"].number_format = "0.0"
            FDR[(pk, b)] = r; r += 1
    FD_LAST_DATA = r - 1
    r += 1
    FD.cell(r, 1, "期後事件與指引（不進比例；FundRaw 桶 post／guide，採用＝1）").font = BOLD; r += 1
    hdr(FD, r, ["玩家", "期間", "項目", "值", "說明", "ID", "G 段判定"]); r += 1
    for e in fund["funding"]:
        if e["use"] and e["bucket"] in ("post", "guide") and e["pkey"]:
            for j, v in enumerate((e["player"], e["period"], e["item"], e["value"], e["detail"], e["id"], e["verdict"]), 1):
                FD.cell(r, j, v)
            r += 1
    r += 1
    FD.cell(r, 1, "注意：Anthropic 2026 的 SPV 35 已完成（F#190），另 36 為洽談中（F#191，G 段更正）；>71 屬二手轉述、未證實。xAI 2026 過橋 20 為再融資，不與債 25 重複（F#209、F#214）").font = BOLD; r += 2
    FD.cell(r, 1, "循環融資（誰投資誰 → 誰向誰買算力；F.md 第三節 17 條，依 G 段判定標注）").font = BOLD; r += 1
    hdr(FD, r, ["#", "投資方／供應商", "被投資方／客戶", "融資或投資", "回流的算力或採購", "證據（F#）"]); r += 1
    CIRC0 = r
    for i, c_ in enumerate(seed["circular"], 1):
        FD.cell(r, 1, i)
        for j, v in enumerate(c_, 2): FD.cell(r, j, v).alignment = WRAP
        r += 1
    CIRC1 = r - 1
    FD_LAST = r
    FD.column_dimensions["A"].width = 14; FD.column_dimensions["D"].width = 10
    for j in range(5, base_ + 15): FD.column_dimensions[get_column_letter(j)].width = 10

    # ---- C1 廣義口徑對照（寫回 C1 頁；Funding 已建）----
    r = C1_LAST + 1
    C1.cell(r, 1, "C1b. 廣義口徑對照：資本支出（含融資租賃）＋ 尚未起租租賃變化（期末 − 期初）；Microsoft 曆年 2026 起把資料中心租約改列營業租賃，"
                  "報告資本支出會低估實際投入（F#29）。原口徑（上方 C1）保留；本節只在期初、期末尚未起租都有證據時計算").font = BOLD; r += 1
    hdr(C1, r, ["玩家", "鍵", "期間", "期間標籤", "資本支出（含融資租賃）", "尚未起租 期初", "尚未起租 期末", "尚未起租變化", "廣義口徑", "個股模型（財年）", "廣義 ÷ 個股", "說明"]); r += 1
    C1B0 = r
    for pk in ("msft", "googl", "amzn", "meta", "orcl", "crwv", "nbis"):
        for b in ("2024", "2025", "2026"):
            fr = FDR.get((pk, b))
            if not fr: continue
            prv = FDR.get((pk, str(int(b) - 1)))
            C1.cell(r, 1, PN[pk]); C1.cell(r, 2, pk); C1.cell(r, 3, int(b)); C1.cell(r, 4, f"=Funding!D{fr}").font = GREEN
            C1.cell(r, 5, f"=Funding!{RC['den']}{fr}").font = GREEN
            C1.cell(r, 6, f"=Funding!{FCOL['lnc']}{prv}" if prv else '=""').font = GREEN
            C1.cell(r, 7, f"=Funding!{FCOL['lnc']}{fr}").font = GREEN
            C1.cell(r, 8, f'=IF(OR(F{r}="",G{r}=""),"",G{r}-F{r})').number_format = "0.0"
            C1.cell(r, 9, f'=IF(OR(E{r}="",H{r}=""),"",E{r}+H{r})').number_format = "0.0"
            cr = INROW[f"cap_{pk}"]
            C1.cell(r, 10, f'=IF(In!{IC[int(b)]}{cr}="","",In!{IC[int(b)]}{cr})').font = GREEN
            C1.cell(r, 11, f'=IF(OR(I{r}="",J{r}="",LEFT(D{r},2)="20"),"",I{r}/J{r})').number_format = "0.00"
            C1.cell(r, 12, "期間非全年（H1／9M）時不算比值；尚未起租為承諾（未來 1–20 年起租），廣義口徑是上限讀法")
            r += 1
    C1_LAST = r
    C1.column_dimensions["L"].width = 50

    # ================= Facility：每 IT GW 廠房資本支出拆分與市場層 =================
    FC["A1"] = ("Facility — 每 IT GW 廠房資本支出（TK IF_CapexFacility，世代加權；VR200 12.67 $B）拆分（P_facility_power.md 建議表，G 段核對）；"
                "備援發電機改為倍數 × 單價（基準 1.6 × 1.0，Decisions GL11-04），差額從『其他專業服務』扣；殘差列『其他／未拆』使合計＝TK。"
                "自建發電另列（不在 12.67 內）：每 IT GW 1.44 GW × 單價，乘自建比例。市場金額＝主路徑（A、D0）年新增 IT GW × 每 GW 各項")
    hdr(FC, 3, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"])
    r = 4
    FC.cell(r, 1, "每 IT GW 廠房資本支出（TK，世代加權）").font = BOLD
    for y in YEARS:
        c = YC[y]
        FC.cell(r, YEARS.index(y) + 4, "=" + "+".join(f"Players!{c}{MIXR[g]}*TK_CapexFacility_{g}" for g in GENS)).number_format = "0.00"
    FTK = r; r += 1
    FACI = [("dist", "配電", "=fac_dist"), ("gen", "備援發電機（倍數 × 單價）", "=fac_gen_mult*fac_gen_px"), ("ups", "UPS 與電池", "=fac_ups"),
            ("cool", "冷卻", "=fac_cool"), ("bldg", "建築（殼體與結構）", "=fac_bldg"), ("labor", "施工人工與工程設計", "=fac_labor"),
            ("prof", "其他專業服務（扣 genset 調整差額）", "=fac_prof0-(fac_gen_mult*fac_gen_px-fac_gen_px0)"), ("net", "網路、消防、安防、BMS", "=fac_net"),
            ("land", "土地", "=fac_land")]
    FCR = {}
    for k, lab, f in FACI:
        FC.cell(r, 1, "　" + lab); FC.cell(r, 2, f"fac_{k}"); FC.cell(r, 3, "$B/IT GW")
        for y in YEARS:
            FC.cell(r, YEARS.index(y) + 4, f).number_format = "0.00"
        FCR[k] = r; r += 1
    FC.cell(r, 1, "　其他／未拆（殘差＝TK − Σ 上列）"); FC.cell(r, 2, "fac_resid"); FC.cell(r, 3, "$B/IT GW")
    for y in YEARS:
        c = YC[y]
        FC.cell(r, YEARS.index(y) + 4, f"={c}{FTK}-SUM({c}{FCR['dist']}:{c}{FCR['land']})").number_format = "0.00"
    FCR["resid"] = r; r += 1
    FC.cell(r, 1, "　拆分合計（須＝TK）"); FC.cell(r, 3, "$B/IT GW")
    for y in YEARS:
        c = YC[y]; FC.cell(r, YEARS.index(y) + 4, f"=SUM({c}{FCR['dist']}:{c}{FCR['resid']})").number_format = "0.00"
    FCR["sum"] = r; r += 1
    FC.cell(r, 1, "　自建發電（另計，不在 TK 廠房內；僅有自建的園區）"); FC.cell(r, 2, "fac_self"); FC.cell(r, 3, "$B/IT GW")
    for y in YEARS: FC.cell(r, YEARS.index(y) + 4, "=self_gw*self_px").number_format = "0.00"
    FCR["self_unit"] = r; r += 2
    FC.cell(r, 1, "實物量（每 IT GW）").font = BOLD; r += 1
    for k, lab, f, unit in (("q_fac", "設施電力", None, "GW"), ("q_gen", "備援發電機", "=fac_gen_mult", "GW"), ("q_self", "自建發電（有自建者）", "=self_gw", "GW"),
                            ("q_xfmr", "主變壓器（含一台退出備援；P#50 ModulEdge、ComEd 例）", "=xfmr_gva", "GVA")):
        FC.cell(r, 1, "　" + lab); FC.cell(r, 3, unit)
        for y in YEARS:
            FC.cell(r, YEARS.index(y) + 4, f if f else f"=Players!{YC[y]}{FACR}").number_format = "0.00"
        FCR[k] = r; r += 1
    r += 1
    FC.cell(r, 1, "市場層（主路徑 A、D0 年新增 IT GW × 每 GW 各項；US$B）").font = BOLD; r += 1
    FC.cell(r, 1, "　年新增 IT GW（主路徑 A、D0）"); FC.cell(r, 3, "GW")
    for y in YEARS: FC.cell(r, YEARS.index(y) + 4, f"=MAX(0,Deploy!{YC[y]}{DR['naAD0']})").number_format = "0.00"
    FADD = r; r += 1
    FMK = {}
    for k, lab, _ in FACI + [("resid", "其他／未拆", None)]:
        FC.cell(r, 1, f"　市場：{lab}"); FC.cell(r, 2, f"mkt_{k}"); FC.cell(r, 3, "US$B")
        for y in YEARS:
            c = YC[y]; FC.cell(r, YEARS.index(y) + 4, f"={c}${FADD}*{c}{FCR[k]}").number_format = "0.0"
        FMK[k] = r; r += 1
    FC.cell(r, 1, "　市場：廠房合計（TK）"); FC.cell(r, 3, "US$B")
    for y in YEARS:
        c = YC[y]; FC.cell(r, YEARS.index(y) + 4, f"=SUM({c}{FMK['dist']}:{c}{FMK['resid']})").number_format = "0.0"
    FMK["sum"] = r; r += 1
    FC.cell(r, 1, "　市場：自建發電（× 自建比例 self_sh）"); FC.cell(r, 2, "mkt_self"); FC.cell(r, 3, "US$B")
    for y in YEARS:
        c = YC[y]; FC.cell(r, YEARS.index(y) + 4, f"={c}${FADD}*self_sh*{c}{FCR['self_unit']}").number_format = "0.0"
    FMK["self"] = r; r += 1
    FC.cell(r, 1, "　市場：備援發電機裝置量（GW）"); FC.cell(r, 3, "GW")
    for y in YEARS:
        c = YC[y]; FC.cell(r, YEARS.index(y) + 4, f"={c}${FADD}*fac_gen_mult").number_format = "0.0"
    FMK["q_gen"] = r; r += 1
    FC.cell(r, 1, "　市場：自建發電容量（GW）"); FC.cell(r, 3, "GW")
    for y in YEARS:
        c = YC[y]; FC.cell(r, YEARS.index(y) + 4, f"={c}${FADD}*self_sh*self_gw").number_format = "0.0"
    FMK["q_self"] = r; r += 2
    FC.cell(r, 1, "延遲佐證：美國表後自建發電 規劃 btm_plan 90 GW／運轉 btm_run 2 GW（P#39，Cleanview；G 段屬實）→ 運轉 ÷ 規劃").font = BOLD
    FC.cell(r, 4, "=btm_run/btm_plan").number_format = "0.0%"; r += 1
    FC_LAST = r
    FC.column_dimensions["A"].width = 46; FC.column_dimensions["N"].width = 40

    # ================= SegIn：AI半導體 次產業比例鏡像 =================
    import csv as _csv
    SG["A1"] = (f"SegIn — AI半導體 次產業『GB300 對照 ÷ IT』比例（只讀鏡像；權威在 AI半導體）：markets/invest_map/data/segments_ai_semis_v0.2.3.csv（commit {SEG_COMMIT}）。"
                "比例為 NVIDIA 平台橋接表（合計 100%），Spend 頁套到全部 IT capex（ASIC 為近似）")
    hdr(SG, 3, ["次產業", "鍵", "GB300 對照 ÷ IT", "2027 金額 ÷ AI IT capex（參考）", "金額標記", "來源欄"])
    SEGK = {"運算": "compute", "記憶體": "memory", "網通": "network", "代工與封測": "foundry", "載板與 PCB": "substrate", "電源與散熱": "power_thermal",
            "伺服器組裝": "server", "儲存與管理": "storage"}
    r = 4; SGR = {}
    for row_ in _csv.DictReader(open(SEG, encoding="utf-8-sig")):
        nm_ = row_["次產業"]
        if nm_ not in SEGK: continue
        v = row_["GB300 對照 ÷ IT"].strip().rstrip("%")
        SG.cell(r, 1, nm_); SG.cell(r, 2, SEGK[nm_])
        c = SG.cell(r, 3, float(v) / 100); c.font = GREEN; c.number_format = "0.0%"
        SG.cell(r, 4, row_["2027 金額 ÷ AI IT capex"]); SG.cell(r, 5, row_["金額標記"]); SG.cell(r, 6, "GB300 對照 ÷ IT")
        name(wb, f"SEG_{SEGK[nm_]}", f"SegIn!$C${r}"); SGR[SEGK[nm_]] = r; r += 1
    SG.cell(r, 1, "合計（須＝100%）").font = BOLD
    SG.cell(r, 3, f"=SUM(C4:C{r - 1})").number_format = "0.0%"; SGSUM = r
    SG.column_dimensions["A"].width = 16; SG.column_dimensions["D"].width = 28

    # ================= Spend：年 × 項目 市場金額 =================
    SP["A1"] = ("Spend — 年 × 項目的 AI 資料中心市場金額（US$B）＝主路徑（A、D0）年新增 IT GW ×（每 IT GW IT capex × SegIn 次產業比例）＋ Facility 各項 ＋ 自建發電。"
                "每 IT GW IT capex＝(1 − 市場 NonNV 比) × NVIDIA 世代加權 IF_CapexIT ＋ NonNV 比 × spend_nnv_hold × VR200 IF_CapexIT（Decisions GL11-05）。上線年口徑（非出貨年）")
    hdr(SP, 3, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"])
    r = 4
    SP.cell(r, 1, "年新增 IT GW（主路徑 A、D0）"); SP.cell(r, 3, "GW")
    for y in YEARS: SP.cell(r, YEARS.index(y) + 4, f"=Facility!{YC[y]}{FADD}").number_format = "0.00"
    SADD = r; r += 1
    SP.cell(r, 1, "每 IT GW IT capex（US$B）"); SP.cell(r, 3, "$B/IT GW")
    for y in YEARS:
        c = YC[y]
        nv = "+".join(f"Players!{c}{MIXR[g]}*TK_CapexIT_{g}" for g in GENS)
        SP.cell(r, YEARS.index(y) + 4, f"=(1-Players!{c}{NNVR})*({nv})+Players!{c}{NNVR}*spend_nnv_hold*TK_CapexIT_VR200").number_format = "0.00"
    SIT = r; r += 2
    SPR = {}
    SP.cell(r, 1, "A. IT 設備（依 AI半導體 次產業比例）").font = BOLD; r += 1
    SEGL = {"compute": "運算", "memory": "記憶體", "network": "網通", "foundry": "代工封測", "substrate": "載板與 PCB", "power_thermal": "電源散熱（機架內）",
            "server": "伺服器組裝", "storage": "儲存與管理"}
    for k in ("compute", "memory", "network", "foundry", "substrate", "power_thermal", "server", "storage"):
        SP.cell(r, 1, "　" + SEGL[k]); SP.cell(r, 2, f"it_{k}"); SP.cell(r, 3, "US$B")
        for y in YEARS:
            c = YC[y]; SP.cell(r, YEARS.index(y) + 4, f"={c}${SADD}*{c}${SIT}*SEG_{k}").number_format = "0.0"
        SPR["it_" + k] = r; r += 1
    SP.cell(r, 1, "　IT 設備小計"); SP.cell(r, 3, "US$B")
    for y in YEARS:
        c = YC[y]; SP.cell(r, YEARS.index(y) + 4, f"=SUM({c}{SPR['it_compute']}:{c}{SPR['it_storage']})").number_format = "0.0"
    SPR["it_sum"] = r; r += 1
    SP.cell(r, 1, "B. 廠房（Facility 頁）").font = BOLD; r += 1
    for k, lab, _ in FACI + [("resid", "其他／未拆", None)]:
        SP.cell(r, 1, "　" + lab); SP.cell(r, 2, f"fac_{k}"); SP.cell(r, 3, "US$B")
        for y in YEARS: SP.cell(r, YEARS.index(y) + 4, f"=Facility!{YC[y]}{FMK[k]}").font = GREEN
        SPR["fac_" + k] = r; r += 1
    SP.cell(r, 1, "　廠房小計"); SP.cell(r, 3, "US$B")
    for y in YEARS:
        c = YC[y]; SP.cell(r, YEARS.index(y) + 4, f"=SUM({c}{SPR['fac_dist']}:{c}{SPR['fac_resid']})").number_format = "0.0"
    SPR["fac_sum"] = r; r += 1
    SP.cell(r, 1, "C. 自建發電（不在 TK 內；× 自建比例）"); SP.cell(r, 2, "self_gen"); SP.cell(r, 3, "US$B")
    for y in YEARS: SP.cell(r, YEARS.index(y) + 4, f"=Facility!{YC[y]}{FMK['self']}").font = GREEN
    SPR["self_gen"] = r; r += 1
    SP.cell(r, 1, "合計（IT＋廠房＋自建發電）").font = BOLD; SP.cell(r, 3, "US$B")
    for y in YEARS:
        c = YC[y]; cc = SP.cell(r, YEARS.index(y) + 4, f"={c}{SPR['it_sum']}+{c}{SPR['fac_sum']}+{c}{SPR['self_gen']}"); cc.number_format = "0.0"; cc.fill = KEY
    SPR["total"] = r; r += 1
    SP.cell(r, 1, "對照：Siliconomics AI IT 資本支出（v0.13 基準 SIF_AIITCapex_Base；出貨年）"); SP.cell(r, 3, "US$B")
    for y in (2026, 2027, 2028, 2029): SP.cell(r, YEARS.index(y) + 4, f"={sv('SIF_AIITCapex_Base', y)}").number_format = "0.0"
    SPR["sil"] = r; r += 1
    SP.cell(r, 1, "備忘：其中出租方廠房資本支出（Oracle、CoreWeave、Nebius 承租廠房的營業租賃部分；資本支出入帳年；已含在上方廠房小計，不另加；Gap 同列）"); SP.cell(r, 2, "fac_lessor_memo"); SP.cell(r, 3, "US$B")
    SPR["fac_lessor_memo"] = r; SP_LESSOR = r; r += 1
    SP_LAST = r
    SP.column_dimensions["A"].width = 44

    # ================= Gap：資金缺口（v0.1.7；規劃 docs/plan/20261031_主要玩家資金缺口_規劃.md、工作單 20261031_Wattonomics_v0.1.7_資金缺口.md） =================
    GA["A1"] = ("Gap — 資金缺口（11 家代表玩家，本專案覆蓋，不含中國；Andy 2026-10-31 12:58：收支只算 11 家，中國與其他只留需求與下游）。"
                "需要＝11 家 AI 資料中心資本支出（新增 IT GW × 每 IT GW 建置成本；TK IF_CapexTotal；廠房依 lag_bldg 提前；每 GW 只在擁有者計一次；無 GW 證據的年份用個股模型值）＋11 家非 AI 資本支出；"
                "錢從哪來＝11 家全公司營業現金流（不扣買回與股利，Andy 04:20）＋已觀測外部融資（2024–2025）；累計仍未安排＝累計尚需 − 期初現金。US$B；曆年")
    GA["A2"] = ("11 家代表玩家：Microsoft、Alphabet、Amazon、Meta、Oracle、CoreWeave、Nebius、WhiteFiber、SpaceX／xAI、OpenAI、Anthropic。中國與其他廠商（其他新雲、主權 AI、OpenAI／Stargate SPV、企業學研）"
                "的需求保留在 Deploy、Spend 與下游（Siliconomics、個股），不納入本頁收支；本頁只留一列參考。情景：11 家年新增 GW 依市場年新增比例縮放 [Assumed]（GL01-38）；營業現金流固定為個股模型基準（G5）；覆蓋率 < 0.35 的年份屬情景")
    hdr(GA, 3, ["項目", "鍵", "單位"] + [str(y) for y in YEARS] + ["說明"])
    OUTG = list(range(2024, 2031))
    GROW = {}
    r = 4

    def gline(key, lab, unit, fy, years=YEARS, fmt="0.0", note=None, bold=False, fill=None):
        nonlocal r
        GA.cell(r, 1, lab); GA.cell(r, 2, key); GA.cell(r, 3, unit)
        if bold: GA.cell(r, 1).font = BOLD
        for y in years:
            f = fy(y)
            if f is None: continue
            cc = GA.cell(r, YEARS.index(y) + 4, f); cc.number_format = fmt
            if fill: cc.fill = fill
        if note: GA.cell(r, 14, note)
        GROW[key] = r; r += 1
        return r - 1

    def gsec(t):
        nonlocal r
        r += 1; GA.cell(r, 1, t).font = Font(bold=True, size=12); r += 1

    G = lambda key, y: f"{YC[y]}{GROW[key]}"
    # ---- A. 每 IT GW 建置成本（市場） ----
    gsec("A. 每 IT GW 建置成本（市場；US$B／IT GW；IT＝Spend 頁同一公式，廠房＝CapexGW 同一公式套市場 NonNV 比）")
    GA.cell(r, 1, "廠房提前入帳權重 w0／w1／w2（引用 CapexGW；lag_bldg）")
    for j, w in enumerate(XW): GA.cell(r, 4 + j, f"={w}").number_format = "0.00"
    GROW["w"] = r; r += 1
    GW0, GW1, GW2 = (f"Gap!$D${GROW['w']}", f"Gap!$E${GROW['w']}", f"Gap!$F${GROW['w']}")
    gline("nnv", "市場新增 GW 非 NVIDIA 占比（Players）", "%", lambda y: f"=Players!{YC[y]}{NNVR}", fmt="0.0%")
    gline("pit", "每 IT GW IT capex（＝Spend 頁）", "$B/IT GW", lambda y: f"=Spend!{YC[y]}{SIT}", fmt="0.00",
          note="(1 − NonNV) × NVIDIA 世代加權 IF_CapexIT ＋ NonNV × spend_nnv_hold × VR200 IF_CapexIT（GL11-05）")
    gline("pfac", "每 IT GW 廠房 capex", "$B/IT GW",
          lambda y: f"=(1-{G('nnv', y)})*CapexGW!{YC[y]}{XFAC}+{G('nnv', y)}*spend_nnv_hold*TK_CapexFacility_VR200", fmt="0.00",
          note="(1 − NonNV) × NVIDIA 世代加權 IF_CapexFacility ＋ NonNV × spend_nnv_hold × VR200 IF_CapexFacility（CapexGW 同式，市場 NonNV）")
    gline("pgw", "每 IT GW 建置成本合計（IT＋廠房）", "$B/IT GW", lambda y: f"={G('pit', y)}+{G('pfac', y)}", fmt="0.00", bold=True, fill=KEY)
    GA.cell(r, 1, "　項目展開（IT 依 SegIn 次產業比例；廠房依 Facility 頁拆分比例 × 本頁廠房每 GW）").font = BOLD; r += 1
    GITEMS = [("it_" + k, "IT：" + v, f"*SEG_{k}") for k, v in (("compute", "運算晶片"), ("memory", "記憶體"), ("network", "網通與光模組"), ("foundry", "代工封測"),
                                                                ("substrate", "載板與 PCB"), ("power_thermal", "機架內電源散熱"), ("server", "伺服器組裝"), ("storage", "儲存與管理"))]
    GFAC = [("fac_" + k, "廠房：" + lab, k) for k, lab in (("dist", "配電"), ("gen", "備援發電機"), ("ups", "UPS 與電池"), ("cool", "冷卻"), ("bldg", "建築"),
                                                         ("labor", "施工人工與設計"), ("prof", "其他專業服務"), ("net", "網路、消防、安防"), ("land", "土地"), ("resid", "其他／未拆"))]
    for k, lab, m in GITEMS:
        gline("i_" + k, "　" + lab, "$B/IT GW", lambda y, m=m: f"={G('pit', y)}{m}", fmt="0.00")
    for k, lab, fk in GFAC:
        gline("i_" + k, "　" + lab, "$B/IT GW", lambda y, fk=fk: f"={G('pfac', y)}*Facility!{YC[y]}{FCR[fk]}/Facility!{YC[y]}{FTK}", fmt="0.00")
    gline("isum", "　項目合計（須＝每 GW 建置成本）", "$B/IT GW", lambda y: f"=SUM({YC[y]}{GROW['i_' + GITEMS[0][0]]}:{YC[y]}{GROW['i_' + GFAC[-1][0]]})", fmt="0.00")
    gline("iself", "　備忘：自建發電（Spend 另計，不在 IF_CapexTotal，不進需要）", "$B/IT GW", lambda y: f"=Facility!{YC[y]}{FCR['self_unit']}*self_sh", fmt="0.00")
    gline("cov", "覆蓋率（WIF_Coverage；A、D0）", "比", lambda y: f"=Deploy!{YC[y]}{DR['cov']}", fmt="0.00")
    gline("covflag", "年份性質", "—", lambda y: f'=IF({G("cov", y)}<0.35,"情景（覆蓋率 < 0.35）","")', years=OUTG, fmt="General")
    GA.cell(r, 1, "對照：年化持有成本（TK AL_HoldGen／IF_HoldGen 世代加權 × 年平均 GW；G1 對照列）")
    GA.cell(r, 4, "待 TK：Tokenomics 快照 v21.7 未含年化持有成本名稱（Requests R6）；本版不列數值，不自行估算"); GROW["hold"] = r; r += 1

    # ---- B. 玩家層 ----
    gsec("B. 玩家層（11 家代表玩家；曆年；US$B；基準＝公告時程＋已確認延遲）。AI 資本支出＝玩家年新增 IT GW（主路徑：七家 2026 起甲2 上線年、xAI 2026 起模型資本支出推得，其餘甲）× 玩家每 GW（CapexGW／C1 同式），廠房提前 lag_bldg")
    CAPP7 = set(XR)
    FULL = {}
    for (pk, b), fr in FDR.items():
        pn = dict(FPL)[pk]
        lab_ = fund["bucket"].get(pn, {}).get(b, [""])[0]
        FULL[(pk, int(b))] = (fr, str(lab_).startswith(("CY", "FY")))
    GPR = {}
    GAPREF = {}   # 缺口列引用（G-K5 公式文字檢查用）

    def fyexpr(p, inkey, y, fund_col=None, scale=""):
        """財年值：In Y9（模型）優先；否則 Funding 全年觀測（只用期間標籤為 CY／FY 的全年列）"""
        ir = INROW[inkey]; inref = f"In!{IC[y]}{ir}"
        fb = FULL.get((p, y)) if fund_col else None
        if fb and fb[1]:
            fc = f"Funding!{fund_col}{fb[0]}"
            return f'IF({inref}<>"",{inref}{scale},IF({fc}<>"",{fc},""))'
        return f'IF({inref}<>"",{inref}{scale},"")'

    def cyexpr(rowkey, y, fye):
        """曆年＝財年 × fye/12 ＋ 次財年 ×（12 − fye）/12（CapexGW、C1 同法）；缺任一 → 空白"""
        a_ = f"{YC[y]}{GPR[p_cur][rowkey]}"
        if fye == 12: return f"={a_}"
        b_ = f"{YC[y + 1]}{GPR[p_cur][rowkey]}"
        return f'=IF(OR({a_}="",{b_}=""),"",{a_}*{fye}/12+{b_}*{12 - fye}/12)'
    for p in GP:
        p_cur = p
        fye = int(GSEED["players"].get(p, {}).get("fye", 12))
        zs = "/(10*gfx_cny)" if p == "zhipu" else ""
        GA.cell(r, 1, f"{GPN[p]}" + ("（只列，不進合計；RMB 億 ÷ 10 ÷ gfx_cny）" if p == "zhipu" else "")).font = BOLD; GA.cell(r, 2, p)
        GA.cell(r, 14, f"財年結束月 {fye}；來源 {GSRC[p]}（In Y9）"); r += 1
        rows = {}; GPR[p] = rows

        def pl(k, lab, unit, fy, years=YEARS, fmt="0.0", note=None, fill=None):
            nonlocal r
            GA.cell(r, 1, "　" + lab); GA.cell(r, 2, f"{p}_{k}"); GA.cell(r, 3, unit)
            for y in years:
                f = fy(y)
                if f is None: continue
                cc = GA.cell(r, YEARS.index(y) + 4, f); cc.number_format = fmt
                if fill: cc.fill = fill
            if note: GA.cell(r, 14, note)
            rows[k] = r; r += 1
        if p != "zhipu":
            if p in CAPP7:
                pl("add", "年新增 IT GW（主路徑；擁有者；＝WIF_Gap_Player_<p>_<yyyy>_AddGW）", "GW", lambda y: f"=CapexGW!{YC[y]}{XR[p]['main']}", fmt="0.000", note="CapexGW 主路徑（2026 起＝甲2 上線年；Oracle、CoreWeave＝個股模型容量；v0.1.8）")
                pl("pit", "每 IT GW IT capex（CapexGW）", "$B/IT GW", lambda y: f"=CapexGW!{YC[y]}{XR[p]['pit']}", fmt="0.00")
                pl("pfac", "每 IT GW 廠房 capex（CapexGW；承租方帳上：自有＋融資租賃，v0.2 V1、V1b）", "$B/IT GW", lambda y: f"=CapexGW!{YC[y]}{XR[p]['pfo']}", fmt="0.00")
                pl("pfacf", "每 IT GW 廠房 capex（CapexGW；全額，出租方列用）", "$B/IT GW", lambda y: f"=CapexGW!{YC[y]}{XR[p]['pfac']}", fmt="0.00")
            else:
                if p == "oai":
                    pl("spv", "備忘：OpenAI／Stargate 自建 年新增 IT GW（SPV 擁有，歸市場其餘）", "GW", lambda y: f"=Players!{YC[y]}{PR[p]['add']}", fmt="0.000",
                       note="規劃書 §3.3：Stargate SoftBank、SB Energy 等 SPV 視同市場其餘的擁有者；OpenAI 只承擔租金（已在營業現金流）")
                    pl("add", "年新增 IT GW（擁有者口徑）", "GW", lambda y: "=0", fmt="0.000", note="SPV 擁有 → 0（GL01-31）")
                elif p in XRX:
                    pl("add", "年新增 IT GW（主路徑；擁有者；2026 起＝SpaceX 模型 AI 資本支出推得，CapexGW）", "GW", lambda y: f"=CapexGW!{YC[y]}{XRX[p]['main']}", fmt="0.000",
                       note="工作單 20261102 E8：模型 AI 資本支出 ÷ 本頁同一組每 GW 成本，同 E6 平移（2026 不平移）")
                else:
                    pl("add", "年新增 IT GW（Players 甲；擁有者）", "GW", lambda y: f"=Players!{YC[y]}{PR[p]['add']}", fmt="0.000")
                nv = lambda y: f"Players!{YC[y]}{PR[p]['nnv']}"
                pl("pit", "每 IT GW IT capex（C1 同式）", "$B/IT GW", lambda y: f"=(1-{nv(y)})*CapexGW!{YC[y]}{XIT}+{nv(y)}*TK_NonNV_Hold_{PLAT[p]}*TK_CapexIT_VR200", fmt="0.00")
                pl("pfac", "每 IT GW 廠房 capex（C1 同式）", "$B/IT GW", lambda y: f"=(1-{nv(y)})*CapexGW!{YC[y]}{XFAC}+{nv(y)}*TK_NonNV_Hold_{PLAT[p]}*TK_CapexFacility_VR200", fmt="0.00")

            # v0.3.5 ①（Andy 2026-11-15 19:15 照預設，報告 20261115_v0.3.4 §2.4 選項 A）：Gap 主讀法改用付款年新增 GW × 每 GW（廠房提前）；
            # 上線年回推保留為並列欄（o0–o2、ai_on）。七家與 xAI 2026 起讀 CapexGW 付款年列（x），2025 以前與無付款年 GW 的玩家＝上線年 add
            if PAYYR_ON and p in CAPP7:
                pl("addpay", "年新增 IT GW（付款年；Gap 主讀法；2026 起＝CapexGW 甲2 付款年，之前＝主路徑）", "GW",
                   lambda y: (f"=CapexGW!{YC[y]}{XR[p]['x']}" if y >= 2026 else f"={YC[y]}{rows['add']}"), fmt="0.000",
                   note="v0.3.5 ①：付款年 GW（資金付出年）；上線年 GW 見上一列（WIF_Gap_Player_<p>_<yyyy>_AddGW）")
            elif PAYYR_ON and p in XRX:
                pl("addpay", "年新增 IT GW（付款年；Gap 主讀法；2026 起有模型值＝CapexGW 付款年）", "GW",
                   lambda y: (f'=IF(CapexGW!{YC[y]}{XRX[p]["ai"]}<>"",CapexGW!{YC[y]}{XRX[p]["x"]},{YC[y]}{rows["add"]})' if y >= 2026 else f"={YC[y]}{rows['add']}"), fmt="0.000")
            else:
                pl("addpay", "年新增 IT GW（Gap 主讀法；本玩家無付款年 GW，＝上線年）", "GW", lambda y: f"={YC[y]}{rows['add']}", fmt="0.000",
                   note="v0.3.5 ①：無 CapexGW 付款年列（WhiteFiber 讀 Players；OpenAI、Anthropic 擁有者 GW＝0），主讀法＝上線年")

            def aif(y):
                c, t = YC[y], []
                t.append(f"{c}{rows['add']}*({c}{rows['pit']}+{GW0}*{c}{rows['pfac']})")
                for k_, w_ in ((1, GW1), (2, GW2)):
                    if y + k_ in YC: t.append(f"{w_}*{YC[y + k_]}{rows['add']}*{YC[y + k_]}{rows['pfac']}")
                return "=" + "+".join(t)
            def comp(y, k_, pit, pfac, w, src="addpay"):
                if y + k_ not in YC: return "=0"
                c, cn = YC[y], YC[y + k_]
                if k_ == 0: return f"={c}{rows[src]}*({pit(y)}+{GW0}*{pfac(y)})"
                return f"={w}*{cn}{rows[src]}*{pfac(y + k_)}"
            OWN_PIT = lambda y: f"{YC[y]}{rows['pit']}"; OWN_PFA = lambda y: f"{YC[y]}{rows['pfac']}"
            MK_PIT = lambda y: f"Gap!{YC[y]}${GROW['pit']}"
            MK_PFA = (lambda y, p=p: f"Gap!{YC[y]}${GROW['pfac']}*CapexGW!{YC[y]}{XR[p]['own']}") if p in CAPP7 else (lambda y: f"Gap!{YC[y]}${GROW['pfac']}")
            # v0.3.5 主控決定（落實①原意「需要端反映付款年實際花費」）：七家與 xAI 2026 起主讀法＝選項 B：CapexGW 曆年（付款年）AI 資本支出金額
            # （已含當年付出的廠房提前款，故組成 1、2 當年記 0，不重複計）；選項 A（付款年 GW × 每 GW）與上線年回推皆為並列欄
            for k_, w_ in ((0, None), (1, GW1), (2, GW2)):
                pl(f"a{k_}", f"　並列讀法 A（付款年 GW × 每 GW）組成：{['當年 IT＋當年廠房 w0', '次年 GW 的廠房 w1（提前入帳）', '後年 GW 的廠房 w2（提前入帳）'][k_]}", "US$B",
                   lambda y, k_=k_, w_=w_: comp(y, k_, OWN_PIT, OWN_PFA, w_), years=OUTG)
            pl("ai_a", "並列讀法 A：AI 資料中心資本支出（付款年新增 GW × 每 GW；廠房提前）", "US$B", lambda y: f"={YC[y]}{rows['a0']}+{YC[y]}{rows['a1']}+{YC[y]}{rows['a2']}", years=OUTG)
            HB_FROM = 2024 if HISTB_ON else 2026   # v0.3.9 H1：七家 2024–2025 有 CapexGW 曆年 AI 資本支出（公告 × AI 占比）者改讀該值
            if PAYYR_ON and p in CAPP7:
                BSRC = lambda y: f"CapexGW!{YC[y]}{XR[p]['ai']}"; BCOND = lambda y: (f'AND({y}>={HB_FROM},ISNUMBER({BSRC(y)}))')
            elif PAYYR_ON and p in XRX:
                BSRC = lambda y, p=p: (f"acthist_{p}_{y}" if (HISTB_ON and y in HISTACT.get(p, {})) else f"CapexGW!{YC[y]}{XRX[p]['ai']}")
                BCOND = lambda y, p=p: (f'ISNUMBER({BSRC(y)})' if (HISTB_ON and y in HISTACT.get(p, {})) else f'AND({y}>=2026,ISNUMBER({BSRC(y)}))')
            else:
                BSRC = None
            for k_ in (0, 1, 2):
                lab_ = ["當年（B 年＝付款年 AI 資本支出金額；其餘＝A 組成 0）", "次年 GW 的廠房 w1（B 年記 0：已含在付款年金額）", "後年 GW 的廠房 w2（B 年記 0）"][k_]
                if BSRC is None:
                    pl(f"c{k_}", f"　AI 資本支出組成（主讀法）：{lab_}", "US$B", lambda y, k_=k_: f"={YC[y]}{rows['a' + str(k_)]}", years=OUTG)
                else:
                    pl(f"c{k_}", f"　AI 資本支出組成（主讀法）：{lab_}", "US$B",
                       lambda y, k_=k_: (f"=IF({BCOND(y)},{BSRC(y)},{YC[y]}{rows['a0']})" if k_ == 0 else f"=IF({BCOND(y)},0,{YC[y]}{rows['a' + str(k_)]})"), years=OUTG)
            pl("ai_gw", "AI 資料中心資本支出（主讀法：七家、xAI 2026 起＝付款年 AI 資本支出金額〔選項 B〕；v0.3.9 起 2024–2025 有實績者＝實績；其餘＝GW 推算）＝組成合計", "US$B", lambda y: f"={YC[y]}{rows['c0']}+{YC[y]}{rows['c1']}+{YC[y]}{rows['c2']}", years=OUTG)
            for k_, w_ in ((0, None), (1, GW1), (2, GW2)):
                pl(f"o{k_}", f"　並列讀法（上線年，v0.3.4 以前主讀法）組成 {k_}", "US$B", lambda y, k_=k_, w_=w_: comp(y, k_, OWN_PIT, OWN_PFA, w_, "add"), years=OUTG)
            pl("ai_on", "並列讀法：AI 資料中心資本支出（上線年新增 GW × 每 GW；廠房提前；v0.3.4 以前主讀法）", "US$B", lambda y: f"={YC[y]}{rows['o0']}+{YC[y]}{rows['o1']}+{YC[y]}{rows['o2']}", years=OUTG)
            for k_, w_ in ((0, None), (1, GW1), (2, GW2)):
                pl(f"m{k_}", f"　敏感度 M1（每 GW 改用市場平均）組成 {k_}", "US$B", lambda y, k_=k_, w_=w_: comp(y, k_, MK_PIT, MK_PFA, w_), years=OUTG)
        else:
            pl("ai_gw", "AI 資料中心資本支出", "US$B", lambda y: "=0", years=OUTG, note="智譜不是 Wattonomics 營運者（容量在『中國合計』）；自有算力資本支出基準 0（模型 D11r）")
            pl("ai_on", "並列讀法：上線年", "US$B", lambda y: "=0", years=OUTG)
            pl("ai_a", "並列讀法 A", "US$B", lambda y: "=0", years=OUTG)
        # 非 AI、模型資本支出、營業現金流、買回股利（財年 → 曆年）
        pl("nai_fy", "非 AI 資本支出（財年；模型）", "US$B", lambda y: "=" + fyexpr(p, f"gnai_{p}", y, None, zs))
        pl("nai_cy", "非 AI 資本支出（曆年；空白＝無模型值；v0.3.9 H1b：xAI 2024–2025＝424B4 實績）", "US$B",
           lambda y: (f"=acthist_nai_{p}_{y}" if (HISTB_ON and y in HISTNAI.get(p, {})) else cyexpr("nai_fy", y, fye)), years=OUTG)
        if p in CAPP7:
            aik_ = f"ai_{p}" if f"ai_{p}" in INROW else "ai_sh"
            pl("nai_fb", "非 AI 資本支出替代旗標", "—", lambda y: ((f'=IF(ISNUMBER(CapexGW!{YC[y]}{XR[p]["cy"]}),"B 年：CapexGW 曆年資本支出 − AI（合計恆等）",' if (PAYYR_ON and y >= 2026) else "=IF(FALSE,\"\",")
                                                              + f'IF({YC[y]}{rows["nai_cy"]}<>"","",IF(CapexGW!{YC[y]}{XR[p]["cy"]}<>"",'
                                                              f'"以 CapexGW 資本支出 × (1−AI 占比) 替代（模型無拆分）","無模型值（以 0 計）")))'), years=OUTG, fmt="General",
               note=f"[Derived] 模型無非 AI 拆分的年份：CapexGW 曆年資本支出（In Y2，財年按月數換曆年；同 CapexGW）×（1 − {aik_}）")
            def _nai(y, p=p, aik_=aik_):
                old_ = (f'IF({YC[y]}{rows["nai_cy"]}<>"",{YC[y]}{rows["nai_cy"]},IF(CapexGW!{YC[y]}{XR[p]["cy"]}<>"",CapexGW!{YC[y]}{XR[p]["cy"]}'
                        + (f'-N(CapexGW!{YC[y]}{XR[p]["ai"]})' if (p in AISPLIT and ORCL_SPLIT) else f'*(1-{aik_})') + ',0))')
                if PAYYR_ON and y >= 2026:   # v0.3.5 核對 High 1：B 年非 AI＝CapexGW 曆年資本支出 − B 主讀法 AI，使 AI＋非 AI＝公司合計（In Y9 曆年化）
                    cy_, ai_ = f"CapexGW!{YC[y]}{XR[p]['cy']}", f"CapexGW!{YC[y]}{XR[p]['ai']}"
                    return f'=IF(AND(ISNUMBER({cy_}),ISNUMBER({ai_})),{cy_}-{ai_},{old_})'
                return "=" + old_
            pl("nai", "非 AI 資本支出（曆年；2026 起〔B 年〕＝CapexGW 曆年資本支出 − AI；之前模型優先，缺則 Y2 × (1−AI 占比)，仍缺以 0 計）", "US$B", _nai, years=OUTG)
        else:
            pl("nai_fb", "非 AI 資本支出替代旗標", "—", lambda y: f'=IF({YC[y]}{rows["nai_cy"]}<>"","","無模型值（以 0 計；無 Y2 資本支出）")', years=OUTG, fmt="General")
            pl("nai", "非 AI 資本支出（曆年；無模型值以 0 計，G2）", "US$B", lambda y: f"=N({YC[y]}{rows['nai_cy']})", years=OUTG)
        pl("cap_fy", "資本支出合計（財年；模型；對照）", "US$B", lambda y: "=" + fyexpr(p, f"gcap_{p}", y, None, zs))
        pl("cap", "資本支出合計（曆年；模型；對照）", "US$B", lambda y: cyexpr("cap_fy", y, fye), years=OUTG)
        pl("cai_fy", "AI 資本支出（財年；模型；對照）", "US$B", lambda y: "=" + fyexpr(p, f"gcapai_{p}", y, None, zs))
        pl("cai", "對照：個股模型 AI 資本支出（曆年；空白＝無模型值）", "US$B", lambda y: cyexpr("cai_fy", y, fye), years=OUTG)
        if p in CAPP7:
            pl("capx", "對照：CapexGW 曆年 AI 資本支出（v0.1.8 起 In Y9 優先、缺年 Y2 × AI 占比）", "US$B", lambda y: f"=CapexGW!{YC[y]}{XR[p]['ai']}", years=OUTG)
        if p == "crwv":
            pl("cashmemo", "備忘：現金口徑差額＝資本支出合計（公司口徑，應計）− 現金資本支出（v0.3.5 ⑦；不進缺口；正＝Gap 需要比現金口徑多）", "US$B",
               lambda y: f"={YC[y]}{rows['cap']}-capcash26_crwv", years=[2026],
               note="In capcash26_crwv（CF!D48）；其中 AI ≈ 差額 × ai_sh，非 AI ≈ 差額 ×（1 − ai_sh）；FY2027 起個股模型兩口徑相同")
        ocol = FCOL["ocf"] if p in dict(FPL) else None
        pl("ocf_fy", "營業現金流（財年；模型，缺則 Funding 全年觀測）", "US$B", lambda y: "=" + fyexpr(p, f"gocf_{p}", y, ocol, zs))
        pl("ocf_src", "　營業現金流來源（財年）", "—", lambda y: (f'=IF(In!{IC[y]}{INROW["gocf_" + p]}<>"","模型",IF({YC[y]}{rows["ocf_fy"]}<>"","Funding 觀測","無模型值"))'), fmt="General")
        if p in LEASEP and p in CAPP7 and "c0" in rows:
            # v0.2 V1、V1b：出租方列（營業租賃廠房）、融資租賃廠房（資金來源）與營業現金流本金加回（Andy 11-04 08:06、08:21）
            def fullfac(y):
                t = [f"{GW0}*{YC[y]}{rows['addpay']}*{YC[y]}{rows['pfacf']}"]   # v0.3.5 ①：廠房付款時點隨主讀法（付款年 GW）
                for k_, w_ in ((1, GW1), (2, GW2)):
                    if y + k_ in YC: t.append(f"{w_}*{YC[y + k_]}{rows['addpay']}*{YC[y + k_]}{rows['pfacf']}")
                return "(" + "+".join(t) + ")"
            FLF = f"finl_{p}" if FINL_ON else "0"
            LSF = f"lease_{p}" if LEASE_ON else "0"
            pl("lessor", "出租方廠房資本支出（承租 GW 的營業租賃部分 × 全額廠房；廠房提前 lag_bldg；不入 11 家收支，歸市場其餘）", "US$B",
               lambda y: f"={LSF}*(1-{FLF})*{fullfac(y)}", years=OUTG)
            pl("fl_cap", "融資租賃廠房資本支出（承租方帳上；已含在 AI 資本支出；資金來源＝融資租賃，同 Funding「新增融資租賃」類）", "US$B",
               lambda y: f"={LSF}*{FLF}*{fullfac(y)}", years=OUTG)
            pl("fl_on", "　融資租賃廠房（上線年金額＝年新增 GW × 全額廠房 × 承租 × 融資占比）", "US$B",
               lambda y: f"={LSF}*{FLF}*{YC[y]}{rows['add']}*{YC[y]}{rows['pfacf']}", years=OUTG)
            pl("fl_pr", "　營業現金流本金加回＝Σ（2026 起融資租賃廠房上線年金額）÷ lease_term（直線法；個股模型把租金全列營業，利息部分留在營業現金流）", "US$B",
               lambda y: (f"=SUM({YC[2026]}{rows['fl_on']}:{YC[y]}{rows['fl_on']})/lease_term" if y >= 2026 else "=0"), years=OUTG)
            pl("ocf_m", "營業現金流（曆年；個股模型，租金後）", "US$B", lambda y: cyexpr("ocf_fy", y, fye), years=OUTG)
            pl("ocf", "營業現金流（曆年；全公司；個股模型＋融資租賃本金加回；空白＝無模型值）", "US$B",
               lambda y: f'=IF({YC[y]}{rows["ocf_m"]}="","",{YC[y]}{rows["ocf_m"]}+{YC[y]}{rows["fl_pr"]})', years=OUTG, fill=KEY,
               note="營業租賃部分的租金已在個股模型營業現金流內（Oracle v0.4.2 Thesis 第 57 列 → CF!55），不另扣；融資租賃本金償還屬籌資活動、不在營業現金流（若改用財報實際營業現金流，須另扣融資租賃本金）")
        else:
            pl("ocf", "營業現金流（曆年；全公司；空白＝無模型值）", "US$B", lambda y: cyexpr("ocf_fy", y, fye), years=OUTG, fill=KEY)
        if p in GFB_EXCL:
            pl("ai_fb", "模型值替代（無 GW 證據）", "—", lambda y: '=""', years=OUTG, fmt="General",
               note=GFB_EXCL[p] + "：不替代（避免與市場以外的容量重複）")
        else:
            pl("ai_fb", "模型值替代（無 GW 證據）", "—", lambda y: (f'=IF(AND(ABS({YC[y]}{rows["ai_gw"]})<1E-9,{YC[y]}{rows["ocf"]}<>"",ISNUMBER({YC[y]}{rows["cai"]})),'
                                                                  f'IF(N({YC[y]}{rows["cai"]})>0,"模型值替代（無 GW 證據）",""),"")'), years=OUTG, fmt="General",
               note="營業現金流有計、但 GW 推算 AI 資本支出為 0（沒有 GW 證據）的年份，改用個股模型 AI 資本支出，計為擁有者需要；市場合計同額加上（不從市場其餘扣）")
        pl("ai", "AI 資料中心資本支出（採用：主讀法〔2024–2025 有實績者＝實績，其餘 GW 推算〕；無 GW 證據時用模型值）", "US$B",
           lambda y: f'=IF({YC[y]}{rows["ai_fb"]}<>"",{YC[y]}{rows["cai"]},{YC[y]}{rows["ai_gw"]})', years=OUTG, fill=KEY)
        if p in CAPP7:
            pl("ai_mc", "並列讀法：AI 資本支出依個股模型基準（2027–2030；模型缺值時用 GW 推算）", "US$B",
               lambda y: (f'=IF(ISNUMBER({YC[y]}{rows["cai"]}),{YC[y]}{rows["cai"]},{YC[y]}{rows["ai"]})' if y >= 2027 else f"={YC[y]}{rows['ai']}"), years=OUTG)
        else:
            pl("ai_mc", "並列讀法：AI 資本支出（非七家＝主讀法）", "US$B", lambda y: f"={YC[y]}{rows['ai']}", years=OUTG)
        bcol = FCOL["bb"] if p in dict(FPL) else None
        pl("bb_fy", "買回＋股利（財年；備忘）", "US$B", lambda y: "=" + fyexpr(p, f"gbb_{p}", y, bcol, zs))
        pl("bb", "備忘：可削減緩衝＝買回＋股利（曆年；不進缺口）", "US$B", lambda y: cyexpr("bb_fy", y, fye), years=OUTG)
        pl("need", "需要合計（AI＋非 AI）", "US$B", lambda y: f"={YC[y]}{rows['ai']}+{YC[y]}{rows['nai']}", years=OUTG)
        pl("self", "自籌比＝營業現金流 ÷（AI＋非 AI）", "x", lambda y: f'=IF(OR({YC[y]}{rows["ocf"]}="",{YC[y]}{rows["need"]}<=0),"",{YC[y]}{rows["ocf"]}/{YC[y]}{rows["need"]})', years=OUTG, fmt="0.00")
        pl("gap", "缺口＝（AI＋非 AI）− 營業現金流（正＝需外部資金）", "US$B", lambda y: f'=IF({YC[y]}{rows["ocf"]}="","",{YC[y]}{rows["need"]}-{YC[y]}{rows["ocf"]})', years=OUTG, fill=KEY)
        GAPREF[p] = (rows["gap"], rows["self"], rows["bb"], rows["bb_fy"])
        # 已觀測融資（2024–2025；Funding 總額口徑；財年公司換曆年）
        if p in dict(FPL):
            def fext(y, piece):
                def one(yy):
                    fb = FULL.get((p, yy))
                    if not fb or not fb[1]: return None
                    fr = fb[0]
                    debt = f"N(Funding!{FCOL['bond']}{fr})+N(Funding!{FCOL['term']}{fr})+N(Funding!{FCOL['gpu']}{fr})+N(Funding!{FCOL['pc']}{fr})"
                    return {"all": f"N(Funding!{RC['g_ext']}{fr})", "debt": f"({debt})", "eq": f"N(Funding!{FCOL['eq']}{fr})",
                            "lj": f"(N(Funding!{RC['g_ext']}{fr})-({debt})-N(Funding!{FCOL['eq']}{fr}))"}[piece]
                a_ = one(y)
                if fye == 12: return f"={a_ or 0}"
                b_ = one(y + 1)
                return f"={a_ or 0}*{fye}/12+{b_ or 0}*{12 - fye}/12"
            for k_, lab_ in (("ext", "已觀測外部融資（Funding 總額口徑）"), ("ext_debt", "　其中：債（公司債、定期貸款、GPU 擔保、私募信貸）"),
                             ("ext_eq", "　其中：股權"), ("ext_lj", "　其中：新增融資租賃＋表外合資")):
                pl(k_, lab_ + ("；財年按月數換曆年" if fye != 12 else ""), "US$B", lambda y, k_=k_: fext(y, {"ext": "all", "ext_debt": "debt", "ext_eq": "eq", "ext_lj": "lj"}[k_]),
                   years=[2024, 2025], fill=KEY if k_ == "ext" else None)
            pl("imp", "推算尚需＝缺口 − 已觀測（2024–2025）", "US$B", lambda y: f'=IF({YC[y]}{rows["gap"]}="","",{YC[y]}{rows["gap"]}-{YC[y]}{rows["ext"]})', years=[2024, 2025])
            fr26 = FULL.get((p, 2026), (None,))[0]
            def latest(col):
                a26 = f"Funding!{col}{FDR[(p, '2026')]}" if (p, "2026") in FDR else None
                a25 = f"Funding!{col}{FDR[(p, '2025')]}" if (p, "2025") in FDR else None
                if a26 and a25: return f'IF({a26}<>"",{a26},N({a25}))'
                return f"N({a26 or a25})" if (a26 or a25) else "0"
            pl("lnc", "已簽未起租租賃（最近一期存量；Funding）", "US$B", lambda y: f"={latest(FCOL['lnc'])}", years=[2026], note="備忘：市場內移轉，不作來源（G4 更正）")
            pl("jvx", "表外合資承諾（最大損失曝險存量；Funding）", "US$B", lambda y: f"={latest(FCOL['jvx'])}", years=[2026], note="備忘：不作來源")
            pl("ext26", "備忘：2026 年已觀測外部融資（Funding 2026 期間，總額口徑；G4 不計入來源）", "US$B",
               lambda y: (f"=N(Funding!{RC['g_ext']}{FDR[(p, '2026')]})" if (p, "2026") in FDR else "=0"), years=[2026])
        if p in dict(FPL):
            cq = (f'FundRaw!$C${FR0}:$C${FR1},"{p}",FundRaw!$F${FR0}:$F${FR1},"cash_level",FundRaw!$D${FR0}:$D${FR1},"2025-12-31",FundRaw!$O${FR0}:$O${FR1},1')
            pl("cash_obs", "期初現金（Funding 觀測：FundRaw cash_level，2025-12-31，採用＝1）", "US$B",
               lambda y: f'=IF(COUNTIFS({cq})=0,"未取得",SUMIFS(FundRaw!$G${FR0}:$G${FR1},{cq}))', years=[2026], fmt="0.0",
               note="證據列進 F_funding.csv（item＝cash_level、period＝2025-12-31）並經 G／Q 段判定採用後，重建即自動帶入")
            pl("cash", "期初現金（採用：Funding 觀測優先，未取得時用 In Y9 個股模型值；一次性，只進累計）", "US$B",
               lambda y: f'=IF(ISNUMBER({YC[y]}{rows["cash_obs"]}),{YC[y]}{rows["cash_obs"]},N(gcash_{p}){zs})', years=[2026],
               note="模型值：" + str(IN.cell(INROW[f"gcash_{p}"], 2).value))
            pl("cash_src", "　期初現金來源", "—", lambda y: f'=IF(ISNUMBER({YC[y]}{rows["cash_obs"]}),"Funding 觀測","個股模型（In Y9）")', years=[2026], fmt="General")
        else:
            pl("cash", "期初現金（In Y9 個股模型值；Funding 無此玩家；一次性，只進累計）", "US$B", lambda y: f"=N(gcash_{p}){zs}", years=[2026], note=str(IN.cell(INROW[f"gcash_{p}"], 2).value))
        pl("fcf", "自由現金流＝營業現金流 −（AI＋非 AI）", "US$B", lambda y: f'=IF({YC[y]}{rows["ocf"]}="","",{YC[y]}{rows["ocf"]}-{YC[y]}{rows["need"]})', years=OUTG)
        pl("gr", "缺口占資本支出", "%", lambda y: f'=IF(OR({YC[y]}{rows["gap"]}="",{YC[y]}{rows["need"]}<=0),"",{YC[y]}{rows["gap"]}/{YC[y]}{rows["need"]})', years=OUTG, fmt="0%")
        r += 1

    def verdict(fcf_row, gr_row, miss_expr):
        F = {y: f"{YC[y]}{fcf_row}" for y in range(2026, 2031)}
        R_ = {y: f"N({YC[y]}{gr_row})" for y in range(2026, 2031)}
        consec = "OR(" + ",".join(f"AND({R_[y]}>0.3,{R_[y + 1]}>0.3,{R_[y + 2]}>0.3)" for y in (2026, 2027, 2028)) + ")"
        turn = '"—"'
        for y in (2030, 2029, 2028, 2027, 2026):
            turn = f'IF(AND({",".join(F[z] + ">=0" for z in range(y, 2031))}),"{y}",{turn})'
        return (f'=IF({miss_expr}>0,"未定（資料不足）",IF(OR({F[2030]}<0,{consec}),"OpenAI 型",'
                f'IF(MIN({F[2026]}:{F[2030]})>=0,"Anthropic 型（2026–2030 皆為正）","Anthropic 型（"&{turn}&" 起轉正）")))')
    GPL = list(GP)
    GA.cell(r, 1, "玩家判讀（2026–2030；G3 門檻：2030 自由現金流 < 0，或缺口占資本支出 > 30% 連 3 年＝OpenAI 型；否則 Anthropic 型；營業現金流有缺＝未定）").font = BOLD; r += 1
    for p in GP:
        rows = GPR[p]
        GA.cell(r, 1, f"　{GPN[p]}"); GA.cell(r, 2, f"{p}_verdict")
        GA.cell(r, 4, verdict(rows["fcf"], rows["gr"], f'SUMPRODUCT(({YC[2026]}{rows["ocf"]}:{YC[2030]}{rows["ocf"]}="")*1)'))
        rows["verdict"] = r; r += 1

    # ---- C. 11 家合計 ----
    gsec("C. 11 家代表玩家（本專案覆蓋，不含中國）合計；基準")
    SUM11 = lambda k, y: "=" + "+".join(f"N({YC[y]}{GPR[p][k]})" for p in GPL)
    gline("t_ai", "11 家 AI 資料中心資本支出（擁有者口徑；含模型值替代）", "US$B", lambda y: SUM11("ai", y), years=OUTG, fill=KEY)
    gline("t_ai_gw", "　其中 GW 推算部分", "US$B", lambda y: SUM11("ai_gw", y), years=OUTG)
    gline("t_fb", "　其中模型值替代（無 GW 證據；不在市場 GW 內，市場合計同額加上）", "US$B", lambda y: f"={G('t_ai', y)}-{G('t_ai_gw', y)}", years=OUTG)
    gline("t_ai_on", "並列讀法：11 家 GW 推算 AI 資本支出（上線年；v0.3.4 以前主讀法）", "US$B", lambda y: SUM11("ai_on", y), years=OUTG)
    gline("t_ai_a", "並列讀法 A：11 家 AI 資本支出（付款年 GW × 每 GW）", "US$B", lambda y: SUM11("ai_a", y), years=OUTG)
    gline("t_ai_payon", "　主讀法 − 上線年並列（GW 推算部分）", "US$B", lambda y: f"={G('t_ai_gw', y)}-{G('t_ai_on', y)}", years=OUTG)
    gline("t_ai_capxon8", "　對照：七家＋xAI 付款年 AI 資本支出 − 上線年並列（主讀法 B 應與上一列逐年相同）", "US$B",
          lambda y: "=" + "+".join([f"N(CapexGW!{YC[y]}{XR[q]['ai']})-N({YC[y]}{GPR[q]['ai_on']})" for q in GPL if q in XR] + [f"N(CapexGW!{YC[y]}{XRX['xai']['ai']})-N({YC[y]}{GPR['xai']['ai_on']})"]), years=OUTG)
    gline("t_ai_capxon", "　對照：七家＋xAI＋WhiteFiber 付款年輸入（CapexGW 曆年 AI 資本支出；WhiteFiber 個股模型）− 上線年並列（報告 20261115_v0.3.4 §2.2 差額定義）", "US$B",
          lambda y: "=" + "+".join([f"N(CapexGW!{YC[y]}{XR[q]['ai']})-N({YC[y]}{GPR[q]['ai_on']})" for q in GPL if q in XR]
                                    + [f"N(CapexGW!{YC[y]}{XRX['xai']['ai']})-N({YC[y]}{GPR['xai']['ai_on']})", f"N({YC[y]}{GPR['wyfi']['cai']})-N({YC[y]}{GPR['wyfi']['ai_on']})"]), years=OUTG)
    gline("t_fbn", "　模型值替代格數", "格", lambda y: "=" + "+".join(f'({YC[y]}{GPR[p]["ai_fb"]}<>"")' for p in GPL), years=OUTG, fmt="0")
    gline("t_ai_mc", "並列讀法：11 家 AI 資本支出（七家 2027–2030 依個股模型基準）", "US$B", lambda y: SUM11("ai_mc", y), years=OUTG)
    gline("t_add", "11 家年新增 IT GW（擁有者口徑；基準；＝WIF_Gap_Add11＝Σ逐家 AddGW）", "GW", lambda y: SUM11("add", y), years=OUTG, fmt="0.000", fill=KEY)
    gline("t_nai", "11 家非 AI 資本支出", "US$B", lambda y: SUM11("nai", y), years=OUTG)
    gline("t_naifbn", "　非 AI 以 Y2 × (1−AI 占比) 替代的格數（七家）", "格", lambda y: "=" + "+".join(f'({YC[y]}{GPR[p]["nai_fb"]}="以 CapexGW 資本支出 × (1−AI 占比) 替代（模型無拆分）")' for p in GPL), years=OUTG, fmt="0")
    gline("t_nai0n", "　非 AI 無模型值、以 0 計的格數", "格", lambda y: "=" + "+".join(f'(LEFT({YC[y]}{GPR[p]["nai_fb"]},5)="無模型值（")' for p in GPL), years=OUTG, fmt="0")
    gline("t_ocf", "11 家營業現金流（不扣買回股利；承租玩家含融資租賃本金加回）", "US$B", lambda y: SUM11("ocf", y), years=OUTG, fill=KEY)
    LPS = [p for p in GPL if "lessor" in GPR[p]]
    gline("t_lessor", "出租方廠房資本支出（Oracle、CoreWeave、Nebius 營業租賃部分；不入 11 家收支；含在市場其餘參考列）", "US$B",
          lambda y: "=" + ("+".join(f"{YC[y]}{GPR[p]['lessor']}" for p in LPS) or "0"), years=OUTG)
    gline("t_flcap", "融資租賃廠房資本支出（11 家；已含在 AI 資本支出；來源③）", "US$B", lambda y: "=" + ("+".join(f"{YC[y]}{GPR[p]['fl_cap']}" for p in LPS) or "0"), years=OUTG)
    gline("t_flpr", "　其中營業現金流本金加回（11 家）", "US$B", lambda y: "=" + ("+".join(f"{YC[y]}{GPR[p]['fl_pr']}" for p in LPS) or "0"), years=OUTG)
    gline("t_ocfmiss", "　營業現金流無模型值的家數", "家", lambda y: "=" + "+".join(f'({YC[y]}{GPR[p]["ocf"]}="")' for p in GPL), years=OUTG, fmt="0")
    gline("t_ext", "已觀測外部融資（2024–2025）", "US$B", lambda y: "=" + "+".join(f"N({YC[y]}{GPR[p]['ext']})" for p in GPL if "ext" in GPR[p]), years=[2024, 2025])
    gline("t_bb", "備忘：可削減緩衝（買回＋股利）", "US$B", lambda y: SUM11("bb", y), years=OUTG)
    gline("t_cash", "期初現金（11 家合計）", "US$B", lambda y: SUM11("cash", y), years=[2026], fill=KEY,
          note="Microsoft 為 2026-06-30、Oracle 為 2026-11-30（模型最早餘額）；其餘 2025-12-31")
    gline("t_comm", "備忘：已簽未起租租賃＋表外合資承諾（存量；市場內移轉，不作來源）", "US$B", lambda y: "=" + "+".join(f"N({YC[y]}{GPR[p]['lnc']})+N({YC[y]}{GPR[p]['jvx']})" for p in GPL if "lnc" in GPR[p]),
          years=[2026], fill=KEY, note="備忘：不作來源")
    gline("t_ext26", "備忘：2026 年已觀測外部融資（不計入來源）", "US$B", lambda y: "=" + "+".join(f"N({YC[y]}{GPR[p]['ext26']})" for p in GPL if "ext26" in GPR[p]), years=[2026])
    gline("t_bbcum", "備忘：2026–2030 累計可削減緩衝", "US$B", lambda y: f"=SUM({YC[2026]}{GROW['t_bb']}:{YC[2030]}{GROW['t_bb']})", years=[2026])
    gline("t_ocfmiss2630", "營業現金流無模型值格數（11 家 × 2026–2030；判讀用）", "格", lambda y: f"=SUM({YC[2026]}{GROW['t_ocfmiss']}:{YC[2030]}{GROW['t_ocfmiss']})", years=[2026], fmt="0")

    # 情景縮放用的 11 家組成合計（模型值替代格：c0＝模型值、c1＝c2＝0）
    SEVEN = set(XR)
    def tsum(k, grp):
        ps = [p for p in GPL if (grp == "all") or ((p in SEVEN) == (grp == "7"))]
        def f(y):
            t = []
            for p in ps:
                rw = GPR[p]
                if f"c{k}" not in rw: continue
                fb = f'{YC[y]}{rw["ai_fb"]}<>""'
                t.append(f'IF({fb},{YC[y]}{rw["cai"]},{YC[y]}{rw["c0"]})' if k == 0 else f'IF({fb},0,{YC[y]}{rw["c" + str(k)]})')
            return "=" + ("+".join(t) if t else "0")
        return f
    for grp in ("7", "o"):
        for k in (0, 1, 2):
            gline(f"t_c{k}_{grp}", f"　組成 {k}（{'七家' if grp == '7' else '其他四家'}；模型值替代計入組成 0）", "US$B", tsum(k, grp), years=OUTG)
    gline("t_mc7", "　並列讀法：七家 AI 資本支出（2027–2030 個股模型；其前＝主讀法）", "US$B", lambda y: "=" + "+".join(f"N({YC[y]}{GPR[p]['ai_mc']})" for p in GPL if p in SEVEN), years=OUTG)
    gline("t_m1", "敏感度 M1：11 家 AI 資本支出（每 GW 改用市場平均；模型值替代不變）", "US$B",
          lambda y: "=" + "+".join(f'IF({YC[y]}{GPR[p]["ai_fb"]}<>"",{YC[y]}{GPR[p]["cai"]},{YC[y]}{GPR[p]["m0"]}+{YC[y]}{GPR[p]["m1"]}+{YC[y]}{GPR[p]["m2"]})' for p in GPL if "m0" in GPR[p]), years=OUTG)
    gline("t_aichk", "　檢查：組成合計 − 11 家 AI 資本支出（須＝0）", "US$B",
          lambda y: f"=" + "+".join(f"{YC[y]}{GROW[f't_c{k}_{g}']}" for k in (0, 1, 2) for g in ("7", "o")) + f"-{G('t_ai', y)}", years=OUTG, fmt="0.000000")

    # ---- D. 11 家代表玩家：需求 × 延遲情景（Andy 2026-10-31 12:58：收支只算 11 家；中國與其他只留需求與下游） ----
    gsec("D. 11 家代表玩家（本專案覆蓋，不含中國）當一間公司：基準（公告時程＋已確認延遲；v0.2 起需求 B、C 與延遲 D1、D2 已刪）。情景比例 r 恆＝1（保留列以維持 *_A_D0_* 舊名）")
    GA.cell(r, 1, "市場其餘 AI 資本支出（參考；不納入收支，只供需求與下游）：基準＝市場上線年 GW × 每 GW − 11 家上線年並列（v0.3.5：兩者同為上線年口徑）")
    MREST = r; r += 1
    GMK = {}
    for s in SCEN:
        for D in DLY:
            GA.cell(r, 1, "基準（公告時程＋已確認延遲）").font = BOLD; r += 1
            k0 = f"{s}{D}"
            GMK[k0] = {}
            M = GMK[k0]
            def ml(k, lab, unit, fy, years=OUTG, fmt="0.0", fill=None):
                M[k] = gline(f"m{k0}_{k}", "　" + lab, unit, fy, years=years, fmt=fmt, fill=fill)
            ml("add", "市場年新增 IT GW（Deploy 主路徑，淨；參考）", "GW", lambda y: f"=Deploy!{YC[y]}{DR['na' + s + D]}", years=YEARS, fmt="0.000")
            ml("r", "情景比例 r（v0.2 起恆＝1；保留列以維持舊名 WIF_Gap_Ratio_A_D0）", "x",
               lambda y: f"=IF(Deploy!{YC[y]}{DR['naAD0']}<=0,1,Deploy!{YC[y]}{DR['na' + s + D]}/Deploy!{YC[y]}{DR['naAD0']})", years=YEARS, fmt="0.000")
            ml("rflag", "　r 保護旗標（基準市場年新增 ≤ 0）", "—", lambda y: f'=IF(Deploy!{YC[y]}{DR["naAD0"]}<=0,"r＝1（基準年新增 ≤ 0）","")', years=OUTG, fmt="General")
            def mkt(y):
                c = YC[y]; t = [f"{c}{M['add']}*({G('pit', y)}+{GW0}*{G('pfac', y)})"]
                for k_, w_ in ((1, GW1), (2, GW2)):
                    if y + k_ in YC: t.append(f"{w_}*{YC[y + k_]}{M['add']}*{G('pfac', y + k_)}")
                return "=" + "+".join(t)
            ml("mkt", "參考：全市場 AI 資料中心建置成本（不納入收支）", "US$B", mkt)
            RR = lambda y, k=0: f"{YC[y + k]}{M['r']}"
            def own(y, mc=False):
                f7 = (f"{RR(y)}*{G('t_mc7', y)}" if (mc and y >= 2027) else
                      f"({RR(y)}*{G('t_c0_7', y)}+{RR(y, 1)}*{G('t_c1_7', y)}+{RR(y, 2)}*{G('t_c2_7', y)})")
                fo = f"({RR(y)}*{G('t_c0_o', y)}+{RR(y, 1)}*{G('t_c1_o', y)}+{RR(y, 2)}*{G('t_c2_o', y)})"
                return f"={f7}+{fo}"
            ml("nai", "需要②：11 家非 AI 資本支出（不隨情景）", "US$B", lambda y: f"={G('t_nai', y)}")
            ml("ocf", "來源①：11 家營業現金流（不扣買回股利；不隨情景）", "US$B", lambda y: f"={G('t_ocf', y)}")
            ml("ext", "來源②：已觀測外部融資（只 2024–2025）", "US$B", lambda y: (f"={G('t_ext', y)}" if y <= 2025 else "=0"))
            ml("finl", "來源③：推得融資租賃（承租方融資租賃廠房；2026 起；2024–2025 已含在來源②）", "US$B", lambda y: (f"={G('t_flcap', y)}" if y >= 2026 else "=0"))
            miss = G("t_ocfmiss2630", 2026)
            c26 = YC[2026]
            for vx, vlab in (("", "主讀法：GW × 每 GW"), ("_mc", "並列讀法：七家 AI 資本支出依個股模型基準（2027–2030，× r）")):
                GA.cell(r, 1, f"　【{vlab}】").font = BOLD; r += 1
                ml("own" + vx, "需要①：11 家 AI 資料中心資本支出（含模型值替代；× r）", "US$B", lambda y, vx=vx: own(y, mc=bool(vx)), fill=KEY)
                ml("need" + vx, "需要合計（①＋②）", "US$B", lambda y, vx=vx: f"={YC[y]}{M['own' + vx]}+{YC[y]}{M['nai']}")
                ml("short" + vx, "尚需新融資＝需要 − 來源", "US$B", lambda y, vx=vx: f"={YC[y]}{M['need' + vx]}-{YC[y]}{M['ocf']}-{YC[y]}{M['ext']}-{YC[y]}{M['finl']}", fill=KEY)
                ml("cum" + vx, "累計尚需新融資（2026 起）", "US$B", lambda y, vx=vx: f"=SUM(${c26}{M['short' + vx]}:{YC[y]}{M['short' + vx]})", years=range(2026, 2031))
                ml("cumun" + vx, "累計仍未安排＝累計尚需 − 期初現金", "US$B", lambda y, vx=vx: f"={YC[y]}{M['cum' + vx]}-{G('t_cash', 2026)}", years=range(2026, 2031), fill=KEY)
                ml("cummemo" + vx, "備忘：再扣已簽未起租租賃與表外合資承諾（承諾是市場內移轉，不作來源）", "US$B",
                   lambda y, vx=vx: f"={YC[y]}{M['cumun' + vx]}-{G('t_comm', 2026)}", years=range(2026, 2031))
                ml("fcf" + vx, "自由現金流＝營業現金流 − 需要", "US$B", lambda y, vx=vx: f"={YC[y]}{M['ocf']}-{YC[y]}{M['need' + vx]}")
                ml("gr" + vx, "缺口占資本支出", "%", lambda y, vx=vx: f'=IF({YC[y]}{M["need" + vx]}<=0,"",({YC[y]}{M["need" + vx]}-{YC[y]}{M["ocf"]})/{YC[y]}{M["need" + vx]})', fmt="0%")
                GA.cell(r, 1, "　判讀（11 家）" + ("（並列讀法）" if vx else "")); GA.cell(r, 2, f"m{k0}_v{vx}")
                GA.cell(r, 4, verdict(M["fcf" + vx], M["gr" + vx], miss)); M["v" + vx] = r; GROW[f"m{k0}_v{vx}"] = r; r += 1
            ml("share", "參考：11 家 GW 推算部分占全市場 AI 資料中心建置成本（不含模型值替代）", "%",
               lambda y: f'=IF({YC[y]}{M["mkt"]}<=0,"",({YC[y]}{M["own"]}-{RR(y)}*{G("t_fb", y)})/{YC[y]}{M["mkt"]})', fmt="0%")
            r += 1
    for y in OUTG:
        GA.cell(MREST, YEARS.index(y) + 4, f"={YC[y]}{GMK['AD0']['mkt']}-{G('t_ai_on', y)}").number_format = "0.0"   # v0.3.5：市場（上線年 GW）− 11 家上線年並列，同口徑
        SP.cell(SP_LESSOR, YEARS.index(y) + 4, f"=Gap!{YC[y]}{GROW['t_lessor']}").number_format = "0.0"
    # 敏感度 M1（每 GW 改用市場平均；A／D0、B／D1、C／D2）
    gsec("E. 敏感度 M1：11 家每 GW 成本改用市場平均（主讀法用玩家自有每 GW；基準）")
    for k0 in ("AD0",):
        M = GMK[k0]
        def ml1(k, lab, fy, years=OUTG, fmt="0.0"):
            M[k] = gline(f"m{k0}_{k}", "　" + lab, "US$B", fy, years=years, fmt=fmt)
        # 以 M1 與主讀法的差額（A／D0 基準）× r 近似：差額不拆組成（M1 列已含廠房提前）
        ml1("own_m1", "11 家 AI 資本支出（M1）", lambda y, M=M: f"={YC[y]}{M['own']}+{YC[y]}{M['r']}*({G('t_m1', y)}-{G('t_ai', y)})")
        ml1("short_m1", "尚需新融資（M1）", lambda y, M=M: f"={YC[y]}{M['own_m1']}+{YC[y]}{M['nai']}-{YC[y]}{M['ocf']}-{YC[y]}{M['ext']}-{YC[y]}{M['finl']}")
        ml1("cumun_m1", "累計仍未安排（M1）", lambda y, M=M: f"=SUM(${YC[2026]}{M['short_m1']}:{YC[y]}{M['short_m1']})-{G('t_cash', 2026)}", years=range(2026, 2031))
        ml1("fcf_m1", "自由現金流（M1）", lambda y, M=M: f"=-{YC[y]}{M['short_m1']}-{YC[y]}{M['ext']}-{YC[y]}{M['finl']}")
        ml1("gr_m1", "缺口占資本支出（M1）", lambda y, M=M: f'=IF(({YC[y]}{M["own_m1"]}+{YC[y]}{M["nai"]})<=0,"",({YC[y]}{M["own_m1"]}+{YC[y]}{M["nai"]}-{YC[y]}{M["ocf"]})/({YC[y]}{M["own_m1"]}+{YC[y]}{M["nai"]}))', fmt="0%")
        GA.cell(r, 1, "　判讀（M1）"); GA.cell(r, 2, f"m{k0}_v_m1")
        GA.cell(r, 4, verdict(M["fcf_m1"], M["gr_m1"], G("t_ocfmiss2630", 2026))); M["v_m1"] = r; r += 1
    GA_LAST = r
    GA.column_dimensions["A"].width = 58; GA.column_dimensions["B"].width = 14; GA.column_dimensions["N"].width = 60
    for y in YEARS: GA.column_dimensions[YC[y]].width = 10

    # ================= Delay：延遲逐站追蹤（v0.1.8；工作單 20261102 E11、E12） =================
    DL["A1"] = ("Delay — 延遲逐站追蹤（v0.1.8）：基準＝公告上線時點＋已確認延遲（In T2 M 欄）。『已確認延遲』門檻（E12；判斷題，交 Andy，預設如下）：公司本身揭露，或兩家以上獨立可信媒體報導且公司未否認，"
                "並經未參與代理開原文核對（evidence_raw/D_review_20261102.md）；公司否認者只列追蹤『報導、公司否認』，M＝0。")
    DL["A2"] = ("逐家：公告上線 GW＝T2 有效納入＝1 且公告上線年 ≥ 2026 的 IT GW；已延遲 GW＝其中 M＞0；平均延遲月＝已延遲站以 IT GW 加權（無已延遲站＝0）；延遲占比＝已延遲 ÷ 公告。"
                "11 家＝Gap 頁代表玩家（OpenAI 列＝OpenAI／Stargate 自建營運者）；其餘＝其他新雲、主權 AI、中國、其他")
    hdr(DL, 4, ["玩家", "鍵", "公告上線 GW（IT）", "已延遲 GW（IT）", "平均延遲月", "延遲占比", "已延遲站數"])
    r = 5; DLR = {}
    PPr = lambda col: f"Pipeline!${col}${CR0}:${col}${CR1}"
    REST = [q for q in PK if q not in GP]
    def dcond(keys):
        return "(" + "+".join(f'({PPr("C")}="{q}")' for q in keys) + f')*({PPr("O")}=1)*ISNUMBER({PPr("H")})*({PPr("H")}>=2026)'
    for key, lab, keys in [(q, GPN[q], [q]) for q in GP] + [("Rest", "其餘（其他新雲、主權 AI、中國、其他）", REST), ("Mkt", "全市場", PK)]:
        cnd = dcond(keys)
        DL.cell(r, 1, lab); DL.cell(r, 2, key)
        DL.cell(r, 3, f"=SUMPRODUCT({PPr('L')},{cnd})").number_format = "0.000"
        DL.cell(r, 4, f"=SUMPRODUCT({PPr('L')},{cnd}*({PPr('J')}>0))").number_format = "0.000"
        DL.cell(r, 5, f"=IF(D{r}=0,0,SUMPRODUCT({PPr('L')},{PPr('J')},{cnd}*({PPr('J')}>0))/D{r})").number_format = "0.0"
        DL.cell(r, 6, f"=IF(C{r}=0,0,D{r}/C{r})").number_format = "0.0%"
        DL.cell(r, 7, f"=SUMPRODUCT({cnd}*({PPr('J')}>0))").number_format = "0"
        if key in ("Rest", "Mkt"):
            for j in range(1, 8): DL.cell(r, j).font = BOLD
        DLR[key] = r; r += 1
    r += 1
    DL.cell(r, 1, "明細：T2 有延遲證據或已確認延遲的園區（建置時列出 In T2 P 欄非空或 M＞0 者；值以公式讀 In）").font = BOLD; r += 1
    hdr(DL, r, ["園區鍵", "園區", "營運者", "MW", "公告上線（年-月）", "已確認延遲月（M）", "基準上線時點（小數年）", "證據 ID", "確認等級／追蹤狀態"]); r += 1
    DLD0 = r
    for k, ir in CAMP:
        if not (numv(IN.cell(ir, 13).value) > 0 or IN.cell(ir, 16).value not in (None, "")): continue
        prow_ = [k, f"=In!B{ir}", f"=In!H{ir}", f"=In!J{ir}", f'=In!K{ir}&"-"&TEXT(In!L{ir},"00")', f"=N(In!M{ir})",
                 f"=INDEX(Pipeline!$M${CR0}:$M${CR1},MATCH(\"{k}\",Pipeline!$A${CR0}:$A${CR1},0))", f'=IF(In!P{ir}="","",In!P{ir})', f'=IF(In!Q{ir}="","",In!Q{ir})']
        for j, v in enumerate(prow_, 1):
            c = DL.cell(r, j, v)
            if j > 1: c.font = GREEN
        DL.cell(r, 7).number_format = "0.000"; r += 1
    if r == DLD0:
        DL.cell(r, 1, "（無）"); r += 1
    r += 1
    DL.cell(r, 1, "追蹤：延遲候選中無對應 T2 列者（只列，不入基準；判定見 evidence_raw/D_review_20261102.md）").font = BOLD; r += 1
    hdr(DL, r, ["證據 ID", "範圍", "內容", "狀態"]); r += 1
    for row_ in DELAY_TRACK:
        for j, v in enumerate(row_, 1): DL.cell(r, j, v).alignment = WRAP
        r += 1
    DL_LAST = r
    for col, w in zip("ABCDEFGHI", (18, 40, 14, 12, 14, 14, 14, 12, 50)): DL.column_dimensions[col].width = w

    # ================= Interface：WIF_ =================
    IF["A3"] = "下游取用 2027 年後數值前看覆蓋率（WIF_Coverage_<yyyy>）"; IF["A3"].font = Font(bold=True, color="C00000")
    IF["A1"] = ("Interface — 下游唯一連結點（WIF_ 具名範圍；經 wattonomics/tools/export_snapshot.py 匯成快照）。每格一個名稱：<前綴>_<yyyy>，2024–2032。"
                "單位一律 IT GW（＝TK GW，IT 關鍵電力）；設施電力＝× IF_FacilityGW")
    IF["A2"] = f"版本：瓦帳 {a.version}（{a.date}）；Tokenomics {src['version']}；Siliconomics {ssrc['version']}（只讀基準名稱 *_Base 與 R7 內容、逐買方份額、可支撐上線 GW）"
    hdr(IF, 4, ["名稱前綴", "項目", "單位"] + [str(y) for y in OUTY] + ["來源位置"])
    r = 5; GIF = []
    def irow(prefix, lab, sheet, row):
        nonlocal r
        IF.cell(r, 1, prefix); IF.cell(r, 2, lab); IF.cell(r, 3, "GW")
        for j, y in enumerate(OUTY):
            c = IF.cell(r, 4 + j, f"={sheet}!{YC[y]}{row}"); c.font = GREEN; c.number_format = "0.000"
            nm_ = f"{prefix}_{y}"
            name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_)
        IF.cell(r, 13, f"{sheet}!{YC[2024]}{row}:{YC[2032]}{row}")
        r += 1
    IF.cell(r, 1, "下游取用 2027 年後數值前看覆蓋率（WIF_Coverage_<yyyy>）").font = Font(bold=True, color="C00000"); r += 1
    IF.cell(r, 1, "0. 覆蓋率（有證據支撐的年新增 ÷ 主路徑年新增）").font = BOLD; r += 1
    IF.cell(r, 1, "WIF_Coverage"); IF.cell(r, 2, "覆蓋率（A、D0；< 0.5 時 Checks WARN）"); IF.cell(r, 3, "比")
    for j, y in enumerate(OUTY):
        c = IF.cell(r, 4 + j, f"=Deploy!{YC[y]}{DR['cov']}"); c.font = GREEN; c.number_format = "0.00"
        name(wb, f"WIF_Coverage_{y}", f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(f"WIF_Coverage_{y}")
    IF.cell(r, 13, f"Deploy!{YC[2024]}{DR['cov']}:{YC[2032]}{DR['cov']}"); IFCOV = r; r += 1
    IF.cell(r, 1, "WIF_Coverage_Power"); IF.cell(r, 2, "覆蓋率（含電力證據路徑；只作參考，Checks 不以此判定）"); IF.cell(r, 3, "比")
    for j, y in enumerate(OUTY):
        c = IF.cell(r, 4 + j, f"=Deploy!{YC[y]}{DR['covp']}"); c.font = GREEN; c.number_format = "0.00"
        name(wb, f"WIF_Coverage_Power_{y}", f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(f"WIF_Coverage_Power_{y}")
    IF.cell(r, 13, f"Deploy!{YC[2024]}{DR['covp']}:{YC[2032]}{DR['covp']}"); r += 1
    IF.cell(r, 1, "A0. 市場總 GW（主路徑；基準；v0.2 新名稱，無情境字樣）").font = BOLD; r += 1
    for k_, lab_, dk in (("YE", "年底上線", "yeAD0"), ("Avg", "年平均", "avgAD0"), ("Add", "年新增（毛額，未扣汰換）", "naAD0")):
        irow(f"WIF_MktGW_{k_}", f"{lab_}（主路徑；{BASE_LAB}）", "Deploy", DR[dk])
    if RETIRE:
        irow("WIF_MktGW_Retire", f"汰換 IT GW（主路徑；壽命 life_ret；v0.2 V7；v0.2.1 W2 新納入存量攤到 6 個年份）", "Deploy", DR["ret"])
        irow("WIF_MktGW_AddNet", f"年新增 IT GW 淨額＝毛額 − 汰換（主路徑；v0.2 V7）", "Deploy", DR["net"])
        irow("WIF_MktGW_YENet", "年底在役 IT GW（淨額＝年底上線累計 − 累計汰換；v0.5.0）", "Deploy", DR["ye_net"])
    for sfx, nsfx, vlab in (("", "", "主路徑"), ("_SO", "_SiteOnly", "SiteOnly：只有 甲")):
        IF.cell(r, 1, f"A{nsfx}. 市場總 GW（{vlab}；基準；舊名 *_A_D0_*：A_D0 為舊名，v0.3 刪）").font = BOLD; r += 1
        s, D = "A", "D0"
        irow(f"WIF_MktGW_YE_{s}_{D}{nsfx}", f"年底上線（{vlab}；{BASE_LAB}；舊名）", "Deploy", DR[f"ye{s}{D}{sfx}"])
        irow(f"WIF_MktGW_Avg_{s}_{D}{nsfx}", f"年平均（{vlab}；{BASE_LAB}；舊名）", "Deploy", DR[f"avg{s}{D}{sfx}"])
        irow(f"WIF_MktGW_Add_{s}_{D}{nsfx}", f"年新增（毛額，未扣汰換；{vlab}；{BASE_LAB}；舊名）", "Deploy", DR[f"na{s}{D}{sfx}"])
        if not sfx:   # v0.4.0：政治與融資折減的區間（只隨 In S16 低／高欄；Assumed）
            irow("WIF_MktGW_AddPolLo", "年新增區間低端（主路徑；折減比例取高值；v0.4.0）", "Deploy", DR["addpollo"])
            irow("WIF_MktGW_AddPolHi", "年新增區間高端（主路徑；折減比例取低值；v0.4.0）", "Deploy", DR["addpolhi"])
            irow("WIF_MktGW_AddNoPol", "對照：完全不扣政治與融資折減的年新增 IT GW（v0.5.0）", "Deploy", DR["addnopol"])
            irow("WIF_MktGW_AddPolOld", "對照：v0.4.0 的四個折減比例全扣的年新增 IT GW（v0.5.0）", "Deploy", DR["addpolold"])
            for p_ in OWNMW:
                irow(f"WIF_PlayerGW_AddCapex_{p_}", f"對照：{PN[p_]} 由資本支出推得的年新增 IT GW（上線年；不進基準；v0.5.0）", "CapexGW", XR[p_]["on"])
            irow("WIF_AntDirectTPU_Add", "Anthropic 直接採購 TPU 的年新增 IT GW（折減前；已含在市場 GW；沒有站點證據；v0.5.1）", "CapexGW", AT["dir"])
            irow("WIF_AntDirectTPU_AddHi", "　同上：高值（低值＝0；Assumed；v0.5.1）", "CapexGW", AT["hi"])
            irow("WIF_MktGW_AddExCN", "年新增 IT GW，不含中國（主路徑；毛額；v0.5.0）", "Deploy", DR["addxcn"])
            irow("WIF_MktGW_YEExCN", "年底上線 IT GW，不含中國（主路徑；毛額；v0.5.0）", "Deploy", DR["yexcn"])
    IF.cell(r, 1, "C. 玩家年底上線 IT GW（主路徑：五家 2026 起＝甲2 上線年累加、Oracle、CoreWeave＝個股模型容量、xAI 2026 起＝模型資本支出推得、其他 2026 起隨市場；營運者口徑；空白＝未知）").font = BOLD; r += 1
    for p in PK:
        if p in XR:
            irow(f"WIF_PlayerGW_YE_{p}", PN[p] + "（主路徑）", "CapexGW", XR[p]["ye"])
        elif p in XRX:
            irow(f"WIF_PlayerGW_YE_{p}", PN[p] + "（主路徑；v0.1.8）", "CapexGW", XRX[p]["ye"])
        elif p in XRO:
            irow(f"WIF_PlayerGW_YE_{p}", PN[p] + "（主路徑；v0.4.0 起扣政治與融資折減）" + ("；v0.5.1 起含直接採購 TPU" if p == "ant" else ""), "CapexGW", XRO[p]["ye"])
        else:
            irow(f"WIF_PlayerGW_YE_{p}", PN[p], "Players", PR[p]["tk"])
    IF.cell(r, 1, "C_SiteOnly. 玩家年底上線 IT GW（只有 甲）").font = BOLD; r += 1
    for p in PK:
        irow(f"WIF_PlayerGW_YE_{p}_SiteOnly", PN[p] + "（SiteOnly）", "Players", PR[p]["tk"])
    def irowU(prefix, lab, sheet, row, unit):
        nonlocal r
        irow(prefix, lab, sheet, row); IF.cell(r - 1, 3, unit)
    IF.cell(r, 1, "D. Spend：年 × 項目市場金額（US$B；主路徑 A、D0 年新增 × 每 GW 內容；上線年口徑）").font = BOLD; r += 1
    for k, rr_ in SPR.items():
        if k == "sil": continue
        irowU(f"WIF_Spend_{k}", str(SP.cell(rr_, 1).value).strip("　"), "Spend", rr_, "US$B")
    IF.cell(r, 1, "E. Facility：每 IT GW 廠房拆分（US$B／IT GW）與市場量").font = BOLD; r += 1
    for k in ("dist", "gen", "ups", "cool", "bldg", "labor", "prof", "net", "land", "resid", "self_unit"):
        irowU(f"WIF_Facility_{k}", str(FC.cell(FCR[k], 1).value).strip("　"), "Facility", FCR[k], "$B/IT GW")
    for k in ("q_gen", "q_self"):
        irowU(f"WIF_Facility_mkt_{k}", str(FC.cell(FMK[k], 1).value).strip("　"), "Facility", FMK[k], "GW")
    IF.cell(r, 1, "F. Funding：資金來源（每家 × 期間；欄位見 Funding 頁；名稱 WIF_Funding_<玩家>_<期間>_<項目>，期間＝2024／2025／2026）").font = BOLD; r += 1
    hdr(IF, r, ["名稱", "玩家", "期間", "值", "項目", "", "", "", "", "", "", "", "來源位置"]); r += 1
    FUNDN = []
    for (pk, b), fr in FDR.items():
        for k, cl in (("capex", RC["den"]), ("int_pct", RC["p_int"]), ("lease_pct", RC["p_fl"]), ("equity_pct", RC["p_eq"]), ("debt_pct", RC["p_debt"]),
                      ("other_pct", RC["p_res"]), ("gross_ext", RC["g_ext"]), ("gross_ext_pct", RC["g_extr"]), ("gross_ocf_pct", RC["g_ocfr"]),
                      ("gross_debt_pct", RC["g_debtr"]), ("gross_equity_pct", RC["g_eqr"]), ("gross_lease_jv_pct", RC["g_flr"]), ("ocf", FCOL["ocf"]), ("fcf", FCOL["fcf"]), ("lnc", FCOL["lnc"]), ("debt_raised", None), ("equity_raised", FCOL["eq"])):
            nm_ = f"WIF_Funding_{pk}_{b}_{k}"
            IF.cell(r, 1, nm_); IF.cell(r, 2, PN[pk]); IF.cell(r, 3, int(b)); IF.cell(r, 5, k)
            if cl is None:
                f = f"=N(Funding!{FCOL['bond']}{fr})+N(Funding!{FCOL['term']}{fr})+N(Funding!{FCOL['gpu']}{fr})+N(Funding!{FCOL['pc']}{fr})"
            else:
                f = f'=IF(Funding!{cl}{fr}="","",Funding!{cl}{fr})'
            c = IF.cell(r, 4, f); c.font = GREEN; c.number_format = "0%" if k.endswith("_pct") else "0.0"
            IF.cell(r, 13, f"Funding!{cl or FCOL['bond']}{fr}")
            name(wb, nm_, f"Interface!$D${r}"); GIF.append(nm_); FUNDN.append(nm_); r += 1
    # ---- G. Gap：資金缺口（v0.1.7；年份 2024–2030；欄 D–J） ----
    IF.cell(r, 1, "G. Gap：資金缺口（US$B；曆年 2024–2030 置於 D–J 欄；名稱 <前綴>_<yyyy>；營業現金流固定為個股模型基準，不隨需求情景變；覆蓋率 < 0.35 的年份屬情景）").font = BOLD; r += 1
    hdr(IF, r, ["名稱前綴", "項目", "單位"] + [str(y) for y in OUTG] + ["", "", "來源位置"]); r += 1
    GAPN = []

    def grow_if(prefix, lab, row, unit="US$B", years=OUTG, fmt="0.0"):
        nonlocal r
        IF.cell(r, 1, prefix); IF.cell(r, 2, lab); IF.cell(r, 3, unit)
        for y in years:
            j = OUTG.index(y)
            c = IF.cell(r, 4 + j, f'=IF(Gap!{YC[y]}{row}="","",Gap!{YC[y]}{row})'); c.font = GREEN; c.number_format = fmt
            nm_ = f"{prefix}_{y}"; name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_); GAPN.append(nm_)
        IF.cell(r, 13, f"Gap!{YC[years[0]]}{row}:{YC[years[-1]]}{row}"); r += 1

    def gscalar_if(nm_, lab, ref, unit="US$B", fmt="0.0"):
        nonlocal r
        IF.cell(r, 1, nm_); IF.cell(r, 2, lab); IF.cell(r, 3, unit)
        c = IF.cell(r, 4, f'=IF({ref}="","",{ref})'); c.font = GREEN; c.number_format = fmt
        name(wb, nm_, f"Interface!$D${r}"); GIF.append(nm_); GAPN.append(nm_); IF.cell(r, 13, ref); r += 1
    grow_if("WIF_Gap_PerGW", "每 IT GW 建置成本（IT＋廠房；市場）", GROW["pgw"], "$B/IT GW", fmt="0.00")
    for k, lab, _ in GITEMS + GFAC:
        grow_if(f"WIF_Gap_Item_{k}", f"每 IT GW 項目：{lab}", GROW["i_" + k], "$B/IT GW", fmt="0.00")
    grow_if("WIF_Gap_NonAI", "11 家非 AI 資本支出", GROW["t_nai"])
    grow_if("WIF_Gap_OCF", "11 家營業現金流（不扣買回股利）", GROW["t_ocf"])
    grow_if("WIF_Gap_ExtObs", "已觀測外部融資（Funding 總額口徑）", GROW["t_ext"], years=[2024, 2025])
    grow_if("WIF_Gap_Buyback", "備忘：11 家買回＋股利（可削減緩衝）", GROW["t_bb"])
    grow_if("WIF_Gap_OCFMissing", "11 家營業現金流無模型值家數", GROW["t_ocfmiss"], "家", fmt="0")
    gscalar_if("WIF_Gap_OpenCash", "期初現金（11 家；只進累計）", f"Gap!{YC[2026]}{GROW['t_cash']}")
    grow_if("WIF_Gap_NonAIFallbackCells", "非 AI 以 Y2 × (1−AI 占比) 替代格數", GROW["t_naifbn"], "格", fmt="0")
    grow_if("WIF_Gap_NonAIZeroCells", "非 AI 無模型值以 0 計格數", GROW["t_nai0n"], "格", fmt="0")
    grow_if("WIF_Gap_FallbackCells", "模型值替代格數（無 GW 證據）", GROW["t_fbn"], "格", fmt="0")
    grow_if("WIF_Gap_Fallback", "模型值替代金額（無 GW 證據；11 家）", GROW["t_fb"])
    gscalar_if("WIF_Gap_Committed", "備忘：已簽未起租租賃＋表外合資承諾（存量；市場內移轉，不作來源）", f"Gap!{YC[2026]}{GROW['t_comm']}")
    gscalar_if("WIF_Gap_ExtObs2026Memo", "備忘：2026 年已觀測外部融資（不計入來源）", f"Gap!{YC[2026]}{GROW['t_ext26']}")
    gscalar_if("WIF_Gap_BufferCum", "備忘：2026–2030 累計可削減緩衝（買回＋股利）", f"Gap!{YC[2026]}{GROW['t_bbcum']}")
    for s in SCEN:
        for D in DLY:
            k0 = f"{s}{D}"; M = GMK[k0]
            BSg = "（基準；A_D0 為舊名，v0.3 刪）"
            grow_if(f"WIF_Gap_MktAdd_{s}_{D}", f"市場年新增 IT GW（參考；{s}／{D}）" + BSg, M["add"], "GW", fmt="0.000")
            grow_if(f"WIF_Gap_Ratio_{s}_{D}", f"情景比例 r（11 家年新增 GW 縮放；{s}／{D}）" + BSg, M["r"], "x", fmt="0.000")
            grow_if(f"WIF_Gap_Share11_{s}_{D}", f"參考：11 家 GW 推算部分占全市場 AI 資料中心建置成本（{s}／{D}）" + BSg, M["share"], "比", fmt="0.000")
            for vx, nx, vl in (("", "", "主讀法"), ("_mc", "_ModelCapex", "七家依個股模型資本支出")):
                grow_if(f"WIF_Gap_Need{nx}_{s}_{D}", f"需要合計（11 家；{vl}；{s}／{D}）" + BSg, M["need" + vx])
                grow_if(f"WIF_Gap_NeedOwn{nx}_{s}_{D}", f"需要①：11 家 AI 資本支出（{vl}；{s}／{D}）" + BSg, M["own" + vx])
                grow_if(f"WIF_Gap_Short{nx}_{s}_{D}", f"尚需新融資（{vl}；{s}／{D}）" + BSg, M["short" + vx])
                grow_if(f"WIF_Gap_CumNeed{nx}_{s}_{D}", f"累計尚需新融資（2026 起；{vl}；{s}／{D}）" + BSg, M["cum" + vx], years=list(range(2026, 2031)))
                grow_if(f"WIF_Gap_CumUnarranged{nx}_{s}_{D}", f"累計仍未安排＝累計尚需 − 期初現金（{vl}；{s}／{D}）" + BSg, M["cumun" + vx], years=list(range(2026, 2031)))
                grow_if(f"WIF_Gap_CumUnarranged{nx}_MemoInclCommitted_{s}_{D}", f"備忘：再扣承諾（{vl}；{s}／{D}）" + BSg, M["cummemo" + vx], years=list(range(2026, 2031)))
                gscalar_if(f"WIF_Gap_Verdict{nx}_{s}_{D}", f"判讀（11 家代表玩家；{vl}；{s}／{D}）" + BSg, f"Gap!D{M['v' + vx]}", "文字", fmt="General")
    grow_if("WIF_Gap_MktRestMemo", "參考：市場其餘 AI 資本支出（基準；不納入收支，只供需求與下游；含出租方廠房）", MREST)
    grow_if("WIF_Gap_LessorFacility", "出租方廠房資本支出（Oracle、CoreWeave、Nebius 營業租賃部分；v0.2 V1、V1b；不入 11 家收支）", GROW["t_lessor"])
    grow_if("WIF_Gap_FinLeaseSrc", "來源③：推得融資租賃（承租方融資租賃廠房；2026 起；v0.2 V1b）", GMK["AD0"]["finl"])
    grow_if("WIF_Gap_FinLeasePrincipalAddback", "營業現金流本金加回（融資租賃；直線 ÷ lease_term；v0.2 V1b）", GROW["t_flpr"])
    grow_if("WIF_Gap_Add11", "11 家年新增 IT GW（擁有者口徑；基準；＝Σ逐家 AddGW；v0.1.8）", GROW["t_add"], "GW", fmt="0.000")
    for k0 in ("AD0",):
        M = GMK[k0]; s_, D_ = k0[0], k0[1:]
        BSg = "（基準；A_D0 為舊名，v0.3 刪）"
        grow_if(f"WIF_Gap_CumUnarranged_M1_{s_}_{D_}", f"敏感度 M1：累計仍未安排（每 GW 用市場平均；{s_}／{D_}）" + BSg, M["cumun_m1"], years=list(range(2026, 2031)))
        gscalar_if(f"WIF_Gap_Verdict_M1_{s_}_{D_}", f"敏感度 M1：判讀（{s_}／{D_}）" + BSg, f"Gap!D{M['v_m1']}", "文字", fmt="General")
    for p in GP:
        rows = GPR[p]
        for k, lab, unit, fmt in (("OCF", "營業現金流", "US$B", "0.0"), ("CapexAI", "AI 資料中心資本支出", "US$B", "0.0"), ("CapexNonAI", "非 AI 資本支出（無模型值以 0 計）", "US$B", "0.0"),
                                  ("Gap", "缺口（正＝需外部資金）", "US$B", "0.0"), ("SelfFund", "自籌比", "x", "0.00"), ("Buyback", "買回＋股利（備忘）", "US$B", "0.0"),
                                  ("CapexAIModel", "對照：個股模型 AI 資本支出", "US$B", "0.0"), ("CapexAIGW", "AI 資本支出 GW 推算部分", "US$B", "0.0"), ("CapexAIMC", "並列讀法 AI 資本支出", "US$B", "0.0"),
                                  ("AddGW", "年新增 IT GW（上線年；擁有者口徑；v0.1.8）", "GW", "0.000"),
                                  ("AddGWPay", "年新增 IT GW（付款年；Gap 主讀法；v0.3.5）", "GW", "0.000"), ("CapexAIOnline", "並列讀法：AI 資本支出（上線年 GW 推算；v0.3.4 以前主讀法）", "US$B", "0.0"),
                                  ("CapexAIPayGW", "並列讀法 A：AI 資本支出（付款年 GW × 每 GW）", "US$B", "0.0")):
            if k in ("AddGW", "AddGWPay") and "add" not in rows: continue
            row = rows[{"OCF": "ocf", "CapexAI": "ai", "CapexNonAI": "nai", "Gap": "gap", "SelfFund": "self", "Buyback": "bb", "CapexAIModel": "cai", "CapexAIGW": "ai_gw", "CapexAIMC": "ai_mc", "AddGW": "add", "AddGWPay": "addpay", "CapexAIOnline": "ai_on", "CapexAIPayGW": "ai_a"}[k]]
            IF.cell(r, 1, f"WIF_Gap_Player_{p}_<yyyy>_{k}"); IF.cell(r, 2, f"{GPN[p]} {lab}"); IF.cell(r, 3, unit)
            for y in OUTG:
                j = OUTG.index(y)
                c = IF.cell(r, 4 + j, f'=IF(Gap!{YC[y]}{row}="","",Gap!{YC[y]}{row})'); c.font = GREEN; c.number_format = fmt
                nm_ = f"WIF_Gap_Player_{p}_{y}_{k}"; name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_); GAPN.append(nm_)
            IF.cell(r, 13, f"Gap!{YC[2024]}{row}:{YC[2030]}{row}"); r += 1
        gscalar_if(f"WIF_Gap_PlayerCash_{p}", f"{GPN[p]} 期初現金", f"Gap!{YC[2026]}{rows['cash']}")
        if "lnc" in rows:
            gscalar_if(f"WIF_Gap_PlayerCommitted_{p}", f"{GPN[p]} 已簽未起租＋表外合資承諾", f"Gap!{YC[2026]}{rows['lnc']}+Gap!{YC[2026]}{rows['jvx']}")
        gscalar_if(f"WIF_Gap_PlayerVerdict_{p}", f"{GPN[p]} 判讀（2026–2030）", f"Gap!D{rows['verdict']}", "文字", fmt="General")
    # ---- H. Delay：延遲逐站追蹤（v0.1.8；純量） ----
    IF.cell(r, 1, "H. Delay：延遲逐站追蹤（v0.1.8；基準＝公告＋已確認延遲；名稱 WIF_Delay_<玩家|Rest|Mkt>_<AnnGW|DelayedGW|AvgMo|Share>）").font = BOLD; r += 1
    DELN = []
    for key, rr_ in DLR.items():
        for k, col, unit, fmt in (("AnnGW", "C", "GW", "0.000"), ("DelayedGW", "D", "GW", "0.000"), ("AvgMo", "E", "月", "0.0"), ("Share", "F", "比", "0.000")):
            nm_ = f"WIF_Delay_{key}_{k}"
            IF.cell(r, 1, nm_); IF.cell(r, 2, f"{DL.cell(rr_, 1).value}：{ {'AnnGW': '公告上線 IT GW（2026 起）', 'DelayedGW': '已確認延遲 IT GW', 'AvgMo': '平均延遲月（IT GW 加權）', 'Share': '延遲占比'}[k]}"); IF.cell(r, 3, unit)
            c = IF.cell(r, 4, f"=Delay!{col}{rr_}"); c.font = GREEN; c.number_format = fmt
            name(wb, nm_, f"Interface!$D${r}"); GIF.append(nm_); DELN.append(nm_); IF.cell(r, 13, f"Delay!{col}{rr_}"); r += 1
    # ---- I. NVIDIA 資料中心營收對帳點（v0.1.9；工作單 20261102 F6；2025–2027；只並列、不校準） ----
    IF.cell(r, 1, "I. NVIDIA 資料中心營收對帳點（v0.1.9；Compare F2；基準；只並列、不校準；名稱 WIF_Recon_NV_<項>_<yyyy>，2025–2027）").font = BOLD; r += 1
    RECN = []
    for k, key, lab, unit, fmt in (("ShipGW", "w2", "出貨年 GW（上線年反推，lag_on、inv_on）", "GW", "0.000"), ("NVGW", "w4", "NVIDIA 出貨 GW", "GW", "0.000"),
                                   ("ContentPerGW", "w5", "每 IT GW NVIDIA 內容（世代加權；VR200 未拆分）", "US$B/GW", "0.00"),
                                   ("ImpliedRev", "w6", "隱含 NVIDIA 資料中心營收", "US$B", "0.0"), ("ActualRev", "w7", "NVIDIA 資料中心營收實績／指引（基準）", "US$B", "0.0"),
                                   ("Ratio", "w8", "比值＝隱含 ÷ 實績／指引", "比", "0.000"), ("ReqContent", "w9", "要對上實績／指引所需的每 IT GW NVIDIA 內容", "US$B/GW", "0.00")):
        IF.cell(r, 1, f"WIF_Recon_NV_{k}_<yyyy>"); IF.cell(r, 2, lab); IF.cell(r, 3, unit)
        for y in RY:
            j = OUTY.index(y)
            c = IF.cell(r, 4 + j, f"=Compare!{YC[y]}{NVR[key]}"); c.font = GREEN; c.number_format = fmt
            nm_ = f"WIF_Recon_NV_{k}_{y}"; name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_); RECN.append(nm_)
        IF.cell(r, 13, f"Compare!{YC[2025]}{NVR[key]}:{YC[2027]}{NVR[key]}"); r += 1
    if NV_V4:
        for k, key, y, lab, unit, fmt in (("Calib", "wcal", 2026, "2026 校準係數 λ（v0.2 V4）", "x", "0.000"), ("ReqGrowth", "wreqg", 2027, "所需每 GW 內容成長 2027÷2026（v0.2 V4）", "x", "0.000"),
                                          ("ContentGrowth", "wcg", 2027, "模型每 GW 內容成長 2027÷2026", "x", "0.000"), ("CalibRatio", "wcalr", 2027, "校準後 2027 比值（成長比較）", "比", "0.000")):
            IF.cell(r, 1, f"WIF_Recon_NV_{k}_{y}"); IF.cell(r, 2, lab); IF.cell(r, 3, unit)
            j = OUTY.index(y); c = IF.cell(r, 4 + j, f"=Compare!{YC[y]}{NVR[key]}"); c.font = GREEN; c.number_format = fmt
            nm_ = f"WIF_Recon_NV_{k}_{y}"; name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_); RECN.append(nm_)
            IF.cell(r, 13, f"Compare!{YC[y]}{NVR[key]}"); r += 1
    for k, key, lab, unit, fmt in (("ContentMemoCB26", "w5cb26", "（備忘）每 IT GW NVIDIA 內容：VR200 用 chip_bridge（2026 HBM 價）", "US$B/GW", "0.00"),
                                   ("RatioMemoCB26", "w8cb26", "（備忘）比值：chip_bridge VR200（2026 HBM 價）", "比", "0.000"),
                                   ("ContentMemoCB27", "w5cb27", "（備忘）每 IT GW NVIDIA 內容：VR200 用 chip_bridge（2027 HBM 價、NVIDIA 吸收）", "US$B/GW", "0.00"),
                                   ("RatioMemoCB27", "w8cb27", "（備忘）比值：chip_bridge VR200（2027 HBM 價、NVIDIA 吸收）", "比", "0.000")):
        IF.cell(r, 1, f"WIF_Recon_NV_{k}_<yyyy>"); IF.cell(r, 2, lab + "（獨立核對 R2；只作備忘）"); IF.cell(r, 3, unit)
        for y in RY:
            j = OUTY.index(y)
            c = IF.cell(r, 4 + j, f"=Compare!{YC[y]}{NVR[key]}"); c.font = GREEN; c.number_format = fmt
            nm_ = f"WIF_Recon_NV_{k}_{y}"; name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_); RECN.append(nm_)
        IF.cell(r, 13, f"Compare!{YC[2025]}{NVR[key]}:{YC[2027]}{NVR[key]}"); r += 1
    # ---- J. 三層基準協調（v0.3.1 Z4）：證據比例（規則 v1.1 口徑；舊 WIF_Coverage_* 保留不改義） ----
    IF.cell(r, 1, "J. 三層基準協調（v0.3.1；Compare H2）：WIF_Evidence_<yyyy>＝（站點證據＋七家已公布資本支出實績支撐的年新增；逐家去重）÷（主路徑年新增＋④〔實績下限讀法〕＋W2）；0–1").font = BOLD; r += 1
    EVN = []
    IF.cell(r, 1, "WIF_Evidence"); IF.cell(r, 2, "證據比例（規則 v1.1 全市場分母；協調狀態門檻 50%）"); IF.cell(r, 3, "比")
    for y in (2026, 2027, 2028, 2029, 2030):
        j = OUTY.index(y)
        c = IF.cell(r, 4 + j, f"=Compare!{YC[y]}{NVR['ev']}"); c.font = GREEN; c.number_format = "0.000"
        nm_ = f"WIF_Evidence_{y}"; name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_); EVN.append(nm_)
    IF.cell(r, 13, f"Compare!{YC[2026]}{NVR['ev']}:{YC[2030]}{NVR['ev']}"); r += 1
    EVLH = {}
    for k_, key_, lab_ in (("Lo", "evlo", "證據比例 低（v0.3.6：只計站點證據 SiteOnly，不計七家已公布資本支出實績支撐）"),
                           ("Hi", "evlit", "證據比例 高（v0.3.6：工作單字面讀法，站點＋七家實績支撐全額相加、不去重；上限 1）"),
                           ("ExCN", "evxcn", "證據比例，不含中國（v0.5.0：分子、分母都不含中國）"),
                           ("Num", "evnum", "有證據支撐的年新增（分子；不含中國；v0.5.0）"), ("Uncov", "evg4w", "比例分母在主路徑之外另加的未涵蓋買方年新增（估計；v0.5.0）")):
        IF.cell(r, 1, f"WIF_Evidence_{k_}"); IF.cell(r, 2, lab_); IF.cell(r, 3, "GW" if k_ in ("Uncov", "Num") else "比")
        for y in (2026, 2027, 2028, 2029, 2030):
            j = OUTY.index(y)
            c = IF.cell(r, 4 + j, f"=Compare!{YC[y]}{NVR[key_]}"); c.font = GREEN; c.number_format = "0.000"
            nm_ = f"WIF_Evidence_{k_}_{y}"; name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_); EVLH.setdefault(k_, []).append(nm_)
        IF.cell(r, 13, f"Compare!{YC[2026]}{NVR[key_]}:{YC[2030]}{NVR[key_]}"); r += 1
    # ---- K. 七家以外買方路徑（v0.3.2 W-1；Compare I 節）：新名稱，不改既有名稱 ----
    IF.cell(r, 1, "K. 七家以外買方路徑（v0.3.2 W-1；Compare I 節）：新雲（其他新雲，不含 CoreWeave、Nebius）、主權年新增 IT GW（基準），及低／高（未揭露客戶比例 0／100% 與 Sens 列）；2026–2029").font = BOLD; r += 1
    for k_, lab_, key_ in (("W1_NeoAdd", "新雲年新增 IT GW（基準）", "w1n_add"), ("W1_SovAdd", "主權年新增 IT GW（基準）", "w1s_add"),
                           ("W1_Lo", "七家以外年新增（新雲＋主權）低＝只有證據（r1 X6）", "w1_lo"), ("W1_Hi", "七家以外年新增 高＝原區間高（MAX（證據, Assumed 高）；r1 X6）", "w1_hi"),
                           ("W1_NeoAsm", "新雲年新增中的 Assumed 部分（X6；不計證據）", "w1n_asm"), ("W1_SovAsm", "主權年新增中的 Assumed 部分（X6；不計證據）", "w1s_asm")):
        IF.cell(r, 1, k_); IF.cell(r, 2, lab_); IF.cell(r, 3, "GW")
        for y in (2026, 2027, 2028, 2029):
            j = OUTY.index(y); c = IF.cell(r, 4 + j, f"=Compare!{YC[y]}{NVR[key_]}"); c.font = GREEN; c.number_format = "0.000"
            nm_ = f"WIF_{k_}_{y}"; name(wb, nm_, f"Interface!${get_column_letter(4 + j)}${r}"); GIF.append(nm_)
        IF.cell(r, 13, f"Compare!{YC[2026]}{NVR[key_]}:{YC[2029]}{NVR[key_]}"); r += 1
    IF_LAST = r
    IF.column_dimensions["A"].width = 30; IF.column_dimensions["B"].width = 44; IF.column_dimensions["M"].width = 22

    # ================= Checks =================
    CK["A1"] = "Checks — 恆等式與治理（ERROR 計入 WGOV_Errors，須為 0；WARN 計入 WGOV_Warn，列為待補）"
    hdr(CK, 3, ["ID", "項目", "本庫值", "參照值", "差", "判讀", "性質", "說明"])
    r = 4
    maxr = {"In": IN_LAST + 2, "TK_In": TK_LAST + 2, "SIL_In": 60, "Players": PL_LAST + 2, "Matrix": MX_LAST + 2, "Pipeline": PP_LAST + 2,
            "Deploy": DP_LAST + 2, "C0": C0_LAST + 2, "C1": C1_LAST + 2, "Compare": CP_LAST + 2, "Interface": IF_LAST + 2}
    maxr['CapexGW'] = CX_LAST + 2
    maxr.update({'Funding': FD_LAST + 2, 'FundRaw': FR1 + 2, 'Facility': FC_LAST + 2, 'SegIn': SGSUM + 2, 'Spend': SP_LAST + 2, 'Gap': GA_LAST + 2, 'Delay': DL_LAST + 2})
    for sh, mr in maxr.items():
        CK.cell(r, 1, f"E-{sh}"); CK.cell(r, 2, f"{sh} 頁錯誤格數")
        CK.cell(r, 3, f"=SUMPRODUCT(ISERROR({sh}!A1:AT{mr})*1)")
        CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "結構"); r += 1
    for y in (2025, 2026, 2027):
        m = MXR[y]
        CK.cell(r, 1, f"K1-{y}a"); CK.cell(r, 2, f"Matrix {y}：Σ|列和 − Players|")
        CK.cell(r, 3, f"=SUMPRODUCT(ABS(Matrix!{L(SUMC)}{m['r0']}:{L(SUMC)}{m['r1']}-Matrix!{L(PLC)}{m['r0']}:{L(PLC)}{m['r1']}))")
        CK.cell(r, 6, f'=IF(C{r}<1E-9,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
        CK.cell(r, 1, f"K1-{y}b"); CK.cell(r, 2, f"Matrix {y}：欄和合計（含未分配）＝總量＝Players 市場合計")
        CK.cell(r, 3, f"=SUM(Matrix!C{m['sum']}:{L(UNC)}{m['sum']})"); CK.cell(r, 4, f"=Players!{YC[y]}{TOT['ye']}")
        CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, f'=IF(ABS(E{r})<1E-9,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    for y in YEARS:
        CK.cell(r, 1, f"K2-{y}"); CK.cell(r, 2, f"Pipeline 基準 {y} 年底＝Players 市場合計（容差 0.01 GW）")
        CK.cell(r, 3, f"=Pipeline!{YC[y]}{PA['yeD0']}"); CK.cell(r, 4, f"=Players!{YC[y]}{TOT['ye']}")
        CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, f'=IF(ABS(E{r})<=0.01,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    for y in YEARS:
        CK.cell(r, 1, f"K4-{y}"); CK.cell(r, 2, f"{y} 世代占比合計＝1")
        CK.cell(r, 3, f"=Players!{YC[y]}{MIXSUM}"); CK.cell(r, 4, 1)
        CK.cell(r, 6, f'=IF(ABS(C{r}-1)<1E-9,"OK","ERROR")'); CK.cell(r, 7, "驗證"); r += 1
    for y in OUTY:
        CK.cell(r, 1, f"K5-{y}"); CK.cell(r, 2, f"{y} 殘差＋園區＝Players 年新增")
        CK.cell(r, 3, f"=Pipeline!{YC[y]}{AGG['addchk']}"); CK.cell(r, 4, f"=Players!{YC[y]}{TOT['add']}")
        CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, f'=IF(ABS(E{r})<1E-9,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    for k, lo, hi in (("lag_bldg", 0, 24), ("tolband", 0, 1),
                      ("k_chip2it", 1, 3), ("g_lt", -0.2, 0.5)):
        for suf in ("", "_lo", "_hi"):
            nm_ = k + suf
            CK.cell(r, 1, f"K6-{nm_}"); CK.cell(r, 2, f"{nm_} 在 {lo}–{hi}")
            CK.cell(r, 3, f"={nm_}"); CK.cell(r, 4, f"{lo}–{hi}")
            CK.cell(r, 6, f'=IF(AND(C{r}>={lo},C{r}<={hi}),"OK","ERROR")'); CK.cell(r, 7, "驗證"); r += 1
    CK.cell(r, 1, "K7"); CK.cell(r, 2, "未分園區殘差 < 0 的格數（園區合計超過玩家路徑）")
    CK.cell(r, 3, f"=COUNTIF(Pipeline!E{RES[PK[0]]}:M{RES[PK[-1]]},\"<-1E-9\")")
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證"); r += 1
    CK.cell(r, 1, "K8"); CK.cell(r, 2, "IF_FacilityGW 由 Tokenomics 快照提供（0＝快照未含，直接讀活頁簿 SRC_GL_006）")
    CK.cell(r, 3, 1 if HAS_FACGW else 0)
    CK.cell(r, 6, '=IF(C%d=1,"OK","WARN")' % r); CK.cell(r, 7, "治理（TK）")
    CK.cell(r, 8, "Requests R5：請 TK 快照加入 IF_FacilityGW；值相同（1.2，1.1–1.3）"); r += 1
    for y in (2025, 2026, 2027):
        m = MXR[y]
        CK.cell(r, 1, f"K10-{y}"); CK.cell(r, 2, f"Matrix {y}：未分配欄 ≥ 0（分配不超過營運者年底 GW）")
        CK.cell(r, 3, f'=COUNTIF(Matrix!{L(UNC)}{m["r0"]}:{L(UNC)}{m["r1"]},"<-1E-9")')
        CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "驗證"); r += 1
    for nm_, p, y in (("rng25_neo", "neo", 2025), ("rng25_cn", "cn", 2025), ("rng26_cn", "cn", 2026),
                      ("ovr25_googl", "googl", 2025), ("ovr25_amzn", "amzn", 2025)):
        CK.cell(r, 1, f"K11-{nm_}"); CK.cell(r, 2, f"{nm_} 基準＝Players {p} {y} 年底（區間列與基準一致；設施 ÷ IF_FacilityGW）")
        div = f"/Players!{YC[y]}${FACR}" if p in ("cn", "oth") else ""
        CK.cell(r, 3, f"={nm_}/1000{div}"); CK.cell(r, 4, f"=Players!{YC[y]}{PR[p]['tk']}")
        CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, f'=IF(ABS(E{r})<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    for y in OUTY:
        CK.cell(r, 1, f"K12-{y}"); CK.cell(r, 2, f"{y} 市場合計 低 ≤ 基準 ≤ 高")
        CK.cell(r, 3, f"=Players!{YC[y]}{TOT['ye']}"); CK.cell(r, 4, f'=TEXT(Players!{YC[y]}{TOT["lo"]},"0.0")&"–"&TEXT(Players!{YC[y]}{TOT["hi"]},"0.0")')
        CK.cell(r, 6, f'=IF(AND(Players!{YC[y]}{TOT["lo"]}<=C{r}+1E-9,C{r}<=Players!{YC[y]}{TOT["hi"]}+1E-9),"OK","ERROR")'); CK.cell(r, 7, "驗證"); r += 1
    CK.cell(r, 1, "K13"); CK.cell(r, 2, "T2 納入＝1 的園區，引用的證據列在 DB_Evidence 判『錯誤』或『無法核對』的數")
    bad_inc = 0
    evv = {e["id"]: e["verdict"] for e in (json.load(open(EVID, encoding="utf-8")) if os.path.exists(EVID) else [])}
    import re as _re2
    for k, ir in CAMP:
        if str(IN.cell(ir, 14).value) != "1": continue
        ids = _re2.findall(r"[ABD]#\d+", str(IN.cell(ir, 7).value))
        if any(evv.get(i) in ("錯誤", "無法核對") for i in ids[:1]): bad_inc += 1
    CK.cell(r, 3, bad_inc); CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "治理（證據）")
    CK.cell(r, 8, "只檢查說明欄第一個引用（主要依據）"); r += 1
    CK.cell(r, 1, "K14"); CK.cell(r, 2, "DB_Evidence 列數（evidence_raw 全部列）")
    CK.cell(r, 3, len(evv)); CK.cell(r, 6, f'=IF(C{r}>0,"OK","WARN")'); CK.cell(r, 7, "治理（證據）"); r += 1
    CK.cell(r, 1, "K15"); CK.cell(r, 2, "覆蓋率（WIF_Coverage）< 0.5 的年數（2024–2032）")
    CK.cell(r, 3, f'=COUNTIF(Interface!D{IFCOV}:L{IFCOV},"<0.5")'); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "治理（覆蓋）")
    CK.cell(r, 8, "WARN＝該年主路徑新增多半無站點證據（甲2 或收斂規則推得）；下游取用前看覆蓋率"); r += 1
    for y in (2024, 2025):
        CK.cell(r, 1, f"K16-{y}"); CK.cell(r, 2, f"{y}：主路徑＝SiteOnly（2025 以前只用 甲；v0.1.8 起 2026 主路徑改甲2）")
        CK.cell(r, 3, f"=Deploy!{YC[y]}{DR['yeAD0']}"); CK.cell(r, 4, f"=Deploy!{YC[y]}{DR['yeAD0_SO']}")
        CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, f'=IF(ABS(E{r})<1E-9,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    CK.cell(r, 1, "K17"); CK.cell(r, 2, "甲2 年新增 < 0 的格數（七家 × 年）")
    CK.cell(r, 3, "=" + "+".join(f'COUNTIF(CapexGW!D{XR[p]["gw"]}:M{XR[p]["gw"]},"<0")' for p in XR))
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "驗證"); r += 1
    CK.cell(r, 1, "K17b"); CK.cell(r, 2, "主路徑年新增（上線年）< 0 的格數（七家、xAI、其他 × 2026–2032；v0.1.8）")
    CK.cell(r, 3, "=" + "+".join(f'COUNTIF(CapexGW!{YC[2026]}{R_["main"]}:M{R_["main"]},"<0")' for R_ in list(XR.values()) + list(XRX.values())))
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證"); r += 1
    for y in YEARS:
        CK.cell(r, 1, f"K20-{y}"); CK.cell(r, 2, f"{y} Facility 拆分合計＝TK IF_CapexFacility（世代加權）")
        CK.cell(r, 3, f"=Facility!{YC[y]}{FCR['sum']}"); CK.cell(r, 4, f"=Facility!{YC[y]}{FTK}")
        CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, f'=IF(ABS(E{r})<1E-9,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    CK.cell(r, 1, "K21"); CK.cell(r, 2, "Facility『其他／未拆』殘差在 −0.5～＋0.5 $B／IT GW（2026；大於表示拆分與 TK 不一致）")
    CK.cell(r, 3, f"=Facility!{YC[2026]}{FCR['resid']}"); CK.cell(r, 6, f'=IF(ABS(C{r})<=0.5,"OK","WARN")'); CK.cell(r, 7, "驗證"); r += 1
    CK.cell(r, 1, "K22"); CK.cell(r, 2, "SegIn 次產業比例合計＝100%（AI半導體 v0.2.3 GB300 對照欄）")
    CK.cell(r, 3, f"=SegIn!C{SGSUM}"); CK.cell(r, 4, 1); CK.cell(r, 6, f'=IF(ABS(C{r}-1)<0.001,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    for y in YEARS:
        CK.cell(r, 1, f"K23-{y}"); CK.cell(r, 2, f"{y} Spend IT 設備小計＝年新增 IT GW × 每 IT GW IT capex")
        CK.cell(r, 3, f"=Spend!{YC[y]}{SPR['it_sum']}"); CK.cell(r, 4, f"=Spend!{YC[y]}{SADD}*Spend!{YC[y]}{SIT}")
        CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, f'=IF(ABS(E{r})<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    CK.cell(r, 1, "K24"); CK.cell(r, 2, "Funding：各列內部＋租賃＋股權＋債＋其餘＝分母；其餘 ≥ 0（支付順序）")
    CK.cell(r, 3, "=" + "+".join(f'(ABS(N(Funding!{RC["s_int"]}{fr})+N(Funding!{RC["s_fl"]}{fr})+N(Funding!{RC["s_eq"]}{fr})+N(Funding!{RC["s_debt"]}{fr})+N(Funding!{RC["s_res"]}{fr})-N(Funding!{RC["den"]}{fr}))>1E-9)+(N(Funding!{RC["s_res"]}{fr})<-1E-9)' for fr in FDR.values()))
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "恆等式"); r += 1
    n_unver = sum(1 for e in fund["funding"] if e["use"] and e["verdict"] in ("無法核對", "未抽查"))
    CK.cell(r, 1, "K25"); CK.cell(r, 2, "FundRaw 採用＝1 但 G 段判『無法核對』或『未抽查』的列數（建置時）")
    CK.cell(r, 3, n_unver); CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "治理（證據）"); r += 1
    CK.cell(r, 1, "K26"); CK.cell(r, 2, "Anthropic 2026 Funding：洽談中 SPV 36 未進股權／債（洽談中欄＝36、債來源不含）")
    fr = FDR.get(("ant", "2026"))
    CK.cell(r, 3, f"=N(Funding!{FCOL['talks']}{fr})" if fr else 0); CK.cell(r, 4, f"=N(Funding!{FCOL['gpu']}{fr})" if fr else 0)
    CK.cell(r, 6, f'=IF(AND(C{r}=36,D{r}=35),"OK","ERROR")'); CK.cell(r, 7, "驗證（G 段 F191）"); r += 1
    for pk, b, need in (("googl", "2025", 64.564), ("meta", "2025", 30 + 27.3)):
        fr = FDR.get((pk, b))
        CK.cell(r, 1, f"K28-{pk}{b}"); CK.cell(r, 2, f"Funding 總額口徑 {pk} {b} 外部資金 ≥ {need}（GOOGL 發債 F#43；META 發債 F#98＋Hyperion F#101）")
        CK.cell(r, 3, f"=Funding!{RC['g_ext']}{fr}"); CK.cell(r, 4, need)
        CK.cell(r, 6, f'=IF(C{r}>=D{r}-1E-6,"OK","ERROR")'); CK.cell(r, 7, "驗證（核對要求）"); r += 1
    CK.cell(r, 1, "K27"); CK.cell(r, 2, "循環融資表列數＝17（F.md 第三節）")
    CK.cell(r, 3, CIRC1 - CIRC0 + 1); CK.cell(r, 6, f'=IF(C{r}=17,"OK","ERROR")'); CK.cell(r, 7, "結構"); r += 1
    # ---- Gap（v0.1.7）G-K1–G-K8 ----
    for y in YEARS:
        CK.cell(r, 1, f"G-K1-{y}"); CK.cell(r, 2, f"{y} Gap 每 GW 建置成本項目合計＝每 GW 建置成本")
        CK.cell(r, 3, f"=Gap!{YC[y]}{GROW['isum']}"); CK.cell(r, 4, f"=Gap!{YC[y]}{GROW['pgw']}")
        CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, f'=IF(ABS(E{r})<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap）"); r += 1
    k2 = []; k2p = {}
    for p in sorted(XR) + ["xai"]:
        R_ = XR.get(p) or XRX[p]; k2 = k2p.setdefault(p, [])
        for y in [y for y in YEARS if y >= 2026]:
            c = YC[y]; g_ = f"CapexGW!{c}{R_['gw']}"
            k2.append(f'IF({g_}="",0,ABS(CapexGW!{c}{R_["fund"]}/(CapexGW!{c}{R_["pit"]}+CapexGW!{c}{R_.get("pfo", R_["pfac"])})-{g_}))'
                      f'+ABS(Gap!{c}{GPR[p]["add"]}-CapexGW!{c}{R_["main"]})+ABS(Gap!{c}{GPR[p]["pit"]}+Gap!{c}{GPR[p]["pfac"]}-CapexGW!{c}{R_["pit"]}-CapexGW!{c}{R_.get("pfo", R_["pfac"])})')
    CK.cell(r, 1, "G-K2"); CK.cell(r, 2, "同源一致：CapexGW 資金 ÷ 每 GW 成本＝甲2 付款年 GW；Gap 玩家年新增＝CapexGW 主路徑（上線年）、每 GW＝CapexGW（七家與 xAI、2026 起；v0.1.8）")
    # Excel 相容（2026-11-25）：單一公式上限 8,192 字元，整段相加（約 8,600 字元）會被 Excel 開檔時移除。
    # 改成每家一格小計（J 欄起，一家一欄），C 欄加總；數值不變
    for i_, p in enumerate(k2p):
        CK.cell(r, 10 + i_, "=" + "+".join(k2p[p]))
    CK.cell(r, 3, f"=SUM({get_column_letter(10)}{r}:{get_column_letter(9 + len(k2p))}{r})")
    CK.cell(r, 8, "逐家小計在本列 J 欄起（一家一欄；Excel 單一公式上限 8,192 字元）")
    CK.cell(r, 6, f'=IF(C{r}<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap）"); r += 1
    M0 = GMK["AD0"]
    CK.cell(r, 1, "G-K3"); CK.cell(r, 2, "A／D0：情景比例 r＝1（2024–2032）；11 家 AI 需要（× r）＝玩家層加總（未縮放）；組成合計＝11 家 AI 資本支出")
    CK.cell(r, 3, "=" + "+".join(f"ABS(Gap!{YC[y]}{M0['r']}-1)" for y in YEARS) + "+" +
            "+".join(f"ABS(Gap!{YC[y]}{M0['own']}-(" + "+".join(f"Gap!{YC[y]}{GPR[p]['ai']}" for p in GPL) + f"))+ABS(Gap!{YC[y]}{GROW['t_aichk']})" for y in OUTG))
    CK.cell(r, 6, f'=IF(C{r}<1E-9,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap）"); r += 1
    CK.cell(r, 1, "G-K3b"); CK.cell(r, 2, "A／D0 並列讀法：11 家 AI 需要＝玩家層並列讀法加總（未縮放）")
    CK.cell(r, 3, "=" + "+".join(f"ABS(Gap!{YC[y]}{M0['own_mc']}-(" + "+".join(f"Gap!{YC[y]}{GPR[p]['ai_mc']}" for p in GPL) + "))" for y in OUTG))
    CK.cell(r, 6, f'=IF(C{r}<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap）"); r += 1
    k4 = []
    for k0, M in GMK.items():
        for vx in ("", "_mc"):
            for y in OUTG:
                c = YC[y]
                k4.append(f"ABS(Gap!{c}{M['short' + vx]}-(Gap!{c}{M['own' + vx]}+Gap!{c}{M['nai']}-Gap!{c}{M['ocf']}-Gap!{c}{M['ext']}-Gap!{c}{M['finl']}))")
            for y in range(2026, 2031):
                c = YC[y]; cs = "+".join(f"Gap!{YC[z]}{M['short' + vx]}" for z in range(2026, y + 1))
                k4.append(f"ABS(Gap!{c}{M['cumun' + vx]}-({cs}-Gap!{YC[2026]}{GROW['t_cash']}))")
    CK.cell(r, 1, "G-K4"); CK.cell(r, 2, "每情景、兩讀法：尚需新融資＝11 家需要 − 來源；累計仍未安排＝逐年加總 − 期初現金（承諾不作來源）")
    CK.cell(r, 3, "=" + "+".join(k4)); CK.cell(r, 6, f'=IF(C{r}<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap）"); r += 1
    CK.cell(r, 1, "G-K4b"); CK.cell(r, 2, "承諾（已簽未起租＋表外合資）不進任何尚需、仍未安排、判讀公式（只在備忘列；建置時公式文字檢查）")
    nbad4 = 0
    for k0, M in GMK.items():
        for kk in M:
            if kk.startswith("cummemo"): continue
            f = str(GA.cell(M[kk], 4 + OUTG.index(2026) + 1).value) + str(GA.cell(M[kk], 4).value)
            if f"{YC[2026]}{GROW['t_comm']}" in f.replace("$", ""): nbad4 += 1
    CK.cell(r, 3, nbad4); CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "規格（Gap）"); r += 1
    import re as _re3
    nbad5 = 0
    for p, (rg, rsf, rbb, rbbf) in GAPREF.items():
        for y in OUTG:
            for rr_ in (rg, rsf, GPR[p]["need"]):
                f = str(GA.cell(rr_, YEARS.index(y) + 4).value)
                refs = {int(x) for x in _re3.findall(r"(?<![A-Za-z!])[A-M]\$?(\d+)", f)}
                if refs & {rbb, rbbf}: nbad5 += 1
    for k0, M in GMK.items():
        for y in OUTG:
            f = str(GA.cell(M["short"], YEARS.index(y) + 4).value) + str(GA.cell(M["short_mc"], YEARS.index(y) + 4).value)
            if str(GROW["t_bb"]) in {x for x in _re3.findall(r"(?<![A-Za-z!])[A-M]\$?(\d+)", f)}: nbad5 += 1
    CK.cell(r, 1, "G-K5"); CK.cell(r, 2, "缺口、自籌比、尚需新融資的公式不引用買回＋股利列（建置時公式文字檢查；Andy 2026-10-31 04:20：不扣買回與股利）")
    CK.cell(r, 3, nbad5); CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "規格（Gap）"); r += 1
    CK.cell(r, 1, "G-K6a"); CK.cell(r, 2, "情景比例 r 保護旗標格數（A／D0 市場年新增 ≤ 0 時 r＝1）")
    CK.cell(r, 3, "=" + "+".join(f'COUNTIF(Gap!{YC[2024]}{M["rflag"]}:{YC[2030]}{M["rflag"]},"r＝1*")' for M in GMK.values()))
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（Gap）"); r += 1
    CK.cell(r, 1, "G-K6b"); CK.cell(r, 2, "11 家營業現金流『無模型值』的公司 × 年數（2024–2030）")
    CK.cell(r, 3, f"=SUM(Gap!{YC[2024]}{GROW['t_ocfmiss']}:{YC[2030]}{GROW['t_ocfmiss']})")
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（Gap）"); r += 1
    k7 = []
    for p in sorted(XR):
        for y in (2024, 2025, 2026):
            c = YC[y]; x_ = f"Gap!{c}{GPR[p]['capx']}"; a_ = f"Gap!{c}{GPR[p]['ai_a' if (HISTB_ON and y <= 2025) else 'ai']}"   # v0.3.9 H1：歷史年主讀法已＝實績，改拿並列讀法 A（GW 推算）比
            k7.append(f'IF(OR({x_}="",N({x_})=0),0,ABS({a_}/{x_}-1)>tolband)')
    CK.cell(r, 1, "G-K7"); CK.cell(r, 2, "Gap 七家 AI 資本支出（新增 GW × 每 GW）÷ CapexGW 曆年 AI 資本支出（v0.1.8 起 In Y9 優先、缺年 Y2；× AI 占比）超出 tolband 的家 × 年數（2024–2026；只警告；2026 起 GW 為上線年，與付款年資本支出有時差）")
    CK.cell(r, 3, "=" + "+".join(f"({x})" for x in k7)); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（Gap）")
    CK.cell(r, 8, "2024–2025 年新增多為『新納入存量』（不計資本支出），推算值偏低；見報告"); r += 1
    CK.cell(r, 1, "G-K9"); CK.cell(r, 2, "模型值替代格數（11 家 × 2024–2030：營業現金流有計、GW 推算 AI 資本支出為 0，改用個股模型 AI 資本支出；OpenAI、Anthropic 容量由他方擁有，不替代）")
    CK.cell(r, 3, f"=SUM(Gap!{YC[2024]}{GROW['t_fbn']}:{YC[2030]}{GROW['t_fbn']})"); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（Gap）"); r += 1
    CK.cell(r, 1, "G-K10"); CK.cell(r, 2, "非 AI 資本支出以 CapexGW 資本支出（v0.1.8 起 In Y9 優先、缺年 Y2）× (1−AI 占比) 替代的格數（七家 × 2024–2030；模型無拆分）")
    CK.cell(r, 3, f"=SUM(Gap!{YC[2024]}{GROW['t_naifbn']}:{YC[2030]}{GROW['t_naifbn']})"); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（Gap）")
    CK.cell(r, 8, "另：非 AI 無模型值、以 0 計的格數見 Gap 頁 t_nai0n"); r += 1
    CK.cell(r, 1, "G-K8"); CK.cell(r, 2, "市場層 A／D0 IT 部分（年新增 × 每 GW IT）＝Spend IT 設備小計（2024–2032；同一組儲存格）")
    CK.cell(r, 3, "=" + "+".join(f"ABS(MAX(0,Gap!{YC[y]}{M0['add']})*Gap!{YC[y]}{GROW['pit']}-Spend!{YC[y]}{SPR['it_sum']})" for y in OUTY))
    CK.cell(r, 6, f'=IF(C{r}<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap）"); r += 1
    CK.cell(r, 1, "G-K11"); CK.cell(r, 2, "Σ逐家 AddGW＝Add11（WIF_Gap_Player_<p>_<yyyy>_AddGW 加總＝WIF_Gap_Add11_<yyyy>；2024–2030；容差 0.001 GW；工作單 E4）")
    CK.cell(r, 3, "=" + "+".join(f"ABS(WIF_Gap_Add11_{y}-(" + "+".join(f"WIF_Gap_Player_{p}_{y}_AddGW" for p in GPL if "add" in GPR[p]) + "))" for y in OUTG))
    CK.cell(r, 6, f'=IF(C{r}<=0.001,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap）"); r += 1
    # v0.3.5 ①（主控決定採選項 B）：七家＋xAI 主讀法 − 上線年並列 須逐年等於 付款年 AI 資本支出 − 上線年並列（報告 20261115_v0.3.4 §2 差額的七家＋xAI 部分）
    _pay = lambda y: f"Gap!{YC[y]}{GROW['t_ai_payon']}"; _cap = lambda y: f"Gap!{YC[y]}{GROW['t_ai_capxon8']}"; _cap9 = lambda y: f"Gap!{YC[y]}{GROW['t_ai_capxon']}"
    CK.cell(r, 1, "G-K12"); CK.cell(r, 2, "Gap 主讀法付款年金額（v0.3.5 ①，選項 B）：Σ11（主讀法 − 上線年並列）− Σ（七家＋xAI 付款年 AI 資本支出 − 上線年並列）的絕對值合計（2026–2030，B 生效年；須 < 0.001；2024–2025 主讀法為 A，次年、後年廠房提前款按付款年 GW）；H 欄另列報告 §2 九家差額（含 WhiteFiber，WhiteFiber 主讀法仍為 GW 推算）")
    CK.cell(r, 3, "=" + "+".join(f"ABS({_pay(y)}-{_cap(y)})" for y in range(2026, 2031)))
    CK.cell(r, 6, f'=IF(C{r}<0.001,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap 付款年）")
    CK.cell(r, 8, "=" + '&"／"&'.join(f'TEXT({_pay(y)},"0.0")&" vs 報告九家 "&TEXT({_cap9(y)},"0.0")' for y in (2026, 2027, 2028))); r += 1
    # v0.3.5 核對 High 1：B 年 AI＋非 AI＝公司資本支出合計
    _ids = []
    for q in GPL:
        if q in XR: _ids += [f"ABS(Gap!{YC[y]}{GPR[q]['ai']}+Gap!{YC[y]}{GPR[q]['nai']}-CapexGW!{YC[y]}{XR[q]['cy']})" for y in range(2026, 2031)]
    _ids += [f"ABS(Gap!{YC[y]}{GPR['xai']['ai']}+Gap!{YC[y]}{GPR['xai']['nai']}-N(Gap!{YC[y]}{GPR['xai']['cap']}))" for y in range(2026, 2031)]
    CK.cell(r, 1, "G-K13"); CK.cell(r, 2, "Gap B 年（2026–2030）七家：AI＋非 AI − CapexGW 曆年資本支出（In Y9 合計曆年化）；xAI：AI＋非 AI − 個股模型資本支出合計；逐家逐年絕對差合計（須 < 0.001）")
    CK.cell(r, 3, "=" + "+".join(_ids)); CK.cell(r, 6, f'=IF(C{r}<0.001,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Gap 付款年）"); r += 1
    # v0.2 V3（工作單 20261104；2027 診斷建議 5、Oracle 診斷建議 4）：園區年底存量 vs 甲2 年底存量（不用年新增，避免整站完工月放大）
    ck_ = []
    for p in CAPP:
        for y in (2026, 2027, 2028):
            ck_.append(f"(N(Players!{YC[y]}{PR[p]['tk']})>CapexGW!{YC[y]}{XR[p]['ye']}*(1+tolband))")
    CK.cell(r, 1, "C-K1"); CK.cell(r, 2, "七家 2026–2028：園區（Players，SiteOnly）年底 IT GW 高於 甲2 主路徑年底 ×（1＋tolband）的家 × 年數（v0.2 V3：比年底存量；WARN）")
    CK.cell(r, 3, "=" + "+".join(ck_)); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（園區 vs 資本支出）")
    CK.cell(r, 8, f'="Oracle 2028 年底：園區 "&TEXT(Players!{YC[2028]}{PR["orcl"]["tk"]},"0.00")&" vs 甲2 "&TEXT(CapexGW!{YC[2028]}{XR["orcl"]["ye"]},"0.00")&" GW"'); r += 1
    if RETIRE:
        CK.cell(r, 1, "R-K1"); CK.cell(r, 2, "汰換：世代別合計＝汰換；淨額＝毛額 − 汰換；汰換 ≥ 0（2024–2032；v0.2 V7）")
        CK.cell(r, 3, f"=SUMPRODUCT(ABS(Deploy!E{DR['retchk']}:M{DR['retchk']}))+SUMPRODUCT(ABS(Deploy!E{DR['net']}:M{DR['net']}-Deploy!E{DR['naAD0']}:M{DR['naAD0']}+Deploy!E{DR['ret']}:M{DR['ret']}))+COUNTIF(Deploy!E{DR['ret']}:M{DR['ret']},\"<0\")")
        CK.cell(r, 6, f'=IF(C{r}<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式（汰換）"); r += 1
    if NNV_RES:
        CK.cell(r, 1, "W1-K1"); CK.cell(r, 2, "NVIDIA 對帳點：非 NVIDIA 殘差占比 < 0（設為 0）的年數（2025–2027；v0.2.1 W1）")
        CK.cell(r, 3, f'=COUNTIF(Compare!E{NVR["wresraw"]}:G{NVR["wresraw"]},"<0")'); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（W1）"); r += 1
        CK.cell(r, 1, "W1-K2"); CK.cell(r, 2, "NVIDIA 對帳點：各年有效非 NVIDIA 占比 (3)＝市場 GW 占比（殘差未觸下限的年份；容差 1E-6）")
        CK.cell(r, 3, "=" + "+".join(f'IF(Compare!{YC[y]}{NVR["wresraw"]}<0,0,ABS(Compare!{YC[y]}{NVR["w3"]}-Compare!{YC[y]}{NVR["wgmkt"]}))' for y in RY))
        CK.cell(r, 6, f'=IF(C{r}<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式（W1）"); r += 1
    if RETIRE and RET_SPREAD:
        CK.cell(r, 1, "R-K2"); CK.cell(r, 2, "汰換總量守恆：Σ 2024–2032 汰換（壽命 life_ret）＝ Σ 年份量 × 已到期 ＋ 新納入存量攤提已到期部分（v0.2.1 W2；以全期加總核對：Σ_t ret_t ≤ Σ 新增＋存量）")
        CK.cell(r, 3, f"=SUM(Deploy!D{DR['ret']}:M{DR['ret']})-SUM(Deploy!D{DR['vint']}:M{DR['vint']})-SUM(Deploy!D{DR['stk']}:M{DR['stk']})")
        CK.cell(r, 6, f'=IF(C{r}<=1E-9,"OK","ERROR")'); CK.cell(r, 7, "驗證（W2）"); r += 1
    CK.cell(r, 1, "X4-K1"); CK.cell(r, 2, "供給上限（主）：Wattonomics 毛額年新增 ≤ SIF_CapOnlineGW_Base 的違反年數（2026–2029；v0.3 Y4；只檢查、不截斷）")
    CK.cell(r, 3, f'=COUNTIF(Compare!{YC[2026]}{NVR["conh"]}:{YC[2029]}{NVR["conh"]},"<0")'); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（供給上限）")
    CK.cell(r, 8, f'="headroom 2026–29："&TEXT(Compare!{YC[2026]}{NVR["conhp"]},"0%")&"／"&TEXT(Compare!{YC[2027]}{NVR["conhp"]},"0%")&"／"&TEXT(Compare!{YC[2028]}{NVR["conhp"]},"0%")&"／"&TEXT(Compare!{YC[2029]}{NVR["conhp"]},"0%")'); r += 1
    CK.cell(r, 1, "X4-K2"); CK.cell(r, 2, "供給上限（第二口徑）：Wattonomics 出貨年 GW（成本等值）≤ SIF_CapGW_Base 的違反年數（2026–2029；v0.2.2 X4）")
    CK.cell(r, 3, f'=COUNTIF(Compare!{YC[2026]}{NVR["caphead"]}:{YC[2029]}{NVR["caphead"]},"<0")'); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（供給上限）")
    CK.cell(r, 8, f'="headroom 2026–29："&TEXT(Compare!{YC[2026]}{NVR["capheadp"]},"0%")&"／"&TEXT(Compare!{YC[2027]}{NVR["capheadp"]},"0%")&"／"&TEXT(Compare!{YC[2028]}{NVR["capheadp"]},"0%")&"／"&TEXT(Compare!{YC[2029]}{NVR["capheadp"]},"0%")'); r += 1
    CK.cell(r, 1, "D-K1"); CK.cell(r, 2, "Delay：全市場＝11 家＋其餘（公告上線 GW 與已延遲 GW）")
    CK.cell(r, 3, f"=ABS(Delay!C{DLR['Mkt']}-SUM(Delay!C{DLR[GP[0]]}:C{DLR['Rest']}))+ABS(Delay!D{DLR['Mkt']}-SUM(Delay!D{DLR[GP[0]]}:D{DLR['Rest']}))")
    CK.cell(r, 6, f'=IF(C{r}<1E-9,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Delay）"); r += 1
    a0_, a1_ = CAMP[0][1], CAMP[-1][1]
    CK.cell(r, 1, "D-K2"); CK.cell(r, 2, "T2 已確認延遲月 M＞0 的列須有延遲證據 ID（P 欄）且確認等級（Q 欄）含『屬實』（E12、E13：未參與代理核對屬實才入基準）")
    CK.cell(r, 3, f'=SUMPRODUCT(ISNUMBER(In!M{a0_}:M{a1_})*(In!M{a0_}:M{a1_}>0)*(((In!P{a0_}:P{a1_}="")+ISERROR(SEARCH("屬實",In!Q{a0_}:Q{a1_})))>0))')
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "治理（延遲證據）"); r += 1
    CK.cell(r, 1, "D-K3"); CK.cell(r, 2, "Pipeline 基準時點：asof 後且 M＞0 的園區，基準時點＝公告＋M／12（其餘＝公告）")
    CK.cell(r, 3, f"=SUMPRODUCT(ABS(Pipeline!M{CR0}:M{CR1}-Pipeline!K{CR0}:K{CR1}-(Pipeline!K{CR0}:K{CR1}>asof)*Pipeline!J{CR0}:J{CR1}/12))")
    CK.cell(r, 6, f'=IF(C{r}<1E-6,"OK","ERROR")'); CK.cell(r, 7, "恆等式（Delay）"); r += 1
    a0, a1 = 5, IN_LAST
    CK.cell(r, 1, "G1"); CK.cell(r, 2, "In 頁輸入列缺標記")
    CK.cell(r, 3, f'=SUMPRODUCT((In!S{a0}:S{a1}<>"")*(In!E{a0}:E{a1}=""))'); CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "治理"); r += 1
    CK.cell(r, 1, "G2"); CK.cell(r, 2, "In 頁輸入列缺來源 ID")
    CK.cell(r, 3, f'=SUMPRODUCT((In!S{a0}:S{a1}<>"")*(In!F{a0}:F{a1}=""))'); CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "治理"); r += 1
    CK.cell(r, 1, "G3"); CK.cell(r, 2, "純量列標記含 Assumed／Analogy 但未給低／高")
    CK.cell(r, 3, f'=SUMPRODUCT((In!S{a0}:S{a1}=1)*((ISNUMBER(SEARCH("Assumed",In!E{a0}:E{a1}))+ISNUMBER(SEARCH("Analogy",In!E{a0}:E{a1})))>0)*(((In!H{a0}:H{a1}="")+(In!J{a0}:J{a1}=""))>0))')
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "治理"); r += 1
    CK.cell(r, 1, "G3b"); CK.cell(r, 2, "年度／分攤列標記含 Assumed 或 Analogy（年度列無低／高欄，v0.2 補區間列）")
    CK.cell(r, 3, f'=SUMPRODUCT((In!S{a0}:S{a1}>1)*((ISNUMBER(SEARCH("Assumed",In!E{a0}:E{a1}))+ISNUMBER(SEARCH("Analogy",In!E{a0}:E{a1})))>0))')
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "治理"); r += 1
    keys = list(INROW)
    CK.cell(r, 1, "G4"); CK.cell(r, 2, "In 頁鍵重複（建置時檢查）"); CK.cell(r, 3, len(keys) - len(set(keys)))
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "治理"); r += 1
    CK.cell(r, 1, "G5"); CK.cell(r, 2, "標『待證據』的輸入列數")
    CK.cell(r, 3, f'=COUNTIF(In!E{a0}:E{a1},"待證據")'); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "治理")
    CK.cell(r, 8, "evidence_raw 複核後入 In，逐步歸零"); r += 1
    CK.cell(r, 1, "G6"); CK.cell(r, 2, "延遲參數仍為佔位值（說明含【佔位】）")
    CK.cell(r, 3, f'=COUNTIF(In!G{a0}:G{a1},"*【佔位】*")'); CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "治理"); r += 1
    # v0.3.1 Z7：證據比例存在且 0–1
    CK.cell(r, 1, "E-K1"); CK.cell(r, 2, "WIF_Evidence_2026–2030（規則 v1.1 證據比例）非數值或不在 0–1 的年數（v0.3.1 Z4）")
    CK.cell(r, 3, "=" + "+".join(f"IF(ISNUMBER({n_}),IF(AND({n_}>=0,{n_}<=1),0,1),1)" for n_ in EVN)); CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "恆等式（協調）")
    CK.cell(r, 8, "=" + '&"／"&'.join(f'TEXT({n_},"0.00")' for n_ in EVN)); r += 1
    CK.cell(r, 1, "E-K2"); CK.cell(r, 2, "WIF_Evidence 區間：低 ≤ 基準 ≤ 高 不成立的年數（2026–2030；v0.3.6 檢核清單 A 節第 3 項）")
    CK.cell(r, 3, "=" + "+".join(f"IF(AND({lo_}<={b_}+1E-9,{b_}<={hi_}+1E-9),0,1)" for lo_, b_, hi_ in zip(EVLH["Lo"], EVN, EVLH["Hi"])))
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","ERROR")'); CK.cell(r, 7, "恆等式（協調）")
    CK.cell(r, 8, "=" + '&"／"&'.join(f'TEXT({lo_},"0.00")&"–"&TEXT({hi_},"0.00")' for lo_, hi_ in zip(EVLH["Lo"], EVLH["Hi"]))); r += 1
    # v0.3.2 W-1：未揭露客戶 × w1_und 的 T2 列 MW 須與 S13 參數一致；X2 去重（基準內 neo、sov 營運者列不得有七家使用者）
    W1UK = ["cp_neo_iren27", "cp_neo_bp1", "cp_w1u_crusoe27", "cp_w1u_crusoe28", "cp_w1u_crusoe29"]
    CK.cell(r, 1, "E-W1"); CK.cell(r, 2, "W-1 未揭露客戶 × w1_und 的 T2 列 MW 合計 − w1_und ×（IREN Lab＋Beacon Point＋Crusoe 6 GW × 0.66 − 已公開七家 2,114）（MW；須 |差| < 1）")
    CK.cell(r, 3, "=" + "+".join(f'SUMIFS(Pipeline!$E${CR0}:$E${CR1},Pipeline!$A${CR0}:$A${CR1},"{k_}")' for k_ in W1UK) + "-w1_und*(w1_iren_lab+w1_bp1+w1_crusoe_gross*w1_it_ratio-w1_crusoe_ded)")
    CK.cell(r, 6, f'=IF(ABS(C{r})<1,"OK","ERROR")'); CK.cell(r, 7, "恆等式（W-1）"); r += 1
    CK.cell(r, 1, "E-W2"); CK.cell(r, 2, "X2 去重：納入＝1 且營運者為 neo、sov、使用者屬七家（msft、googl、amzn、meta、orcl、xai、oai）的 T2 列數（預設須 0；納入改 1 即還原去重）")
    X2_LESSOR = ["cp_w1d_nscale_tx", "cp_w1d_nscale_narvik", "cp_neo_sines"]   # v0.3.5 ④（Andy 2026-11-15 19:15 照預設）：Nscale→Microsoft 記在出租方（查無 Microsoft 融資租賃證據），不計入本檢查
    CK.cell(r, 2, "X2 去重：納入＝1 且營運者為 neo、sov、使用者屬七家（msft、googl、amzn、meta、orcl、xai、oai）的 T2 列數，扣除 v0.3.5 記在出租方的 Nscale→Microsoft 三列（預設須 0）")
    CK.cell(r, 3, "=" + "+".join(f'COUNTIFS(Pipeline!$C${CR0}:$C${CR1},"{o_}",Pipeline!$D${CR0}:$D${CR1},"{u_}",Pipeline!$O${CR0}:$O${CR1},1)' for o_ in ("neo", "sov") for u_ in ("msft", "googl", "amzn", "meta", "orcl", "xai", "oai"))
                 + "-(" + "+".join(f'COUNTIFS(Pipeline!$A${CR0}:$A${CR1},"{k_}",Pipeline!$O${CR0}:$O${CR1},1)' for k_ in X2_LESSOR) + ")")
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "治理（W-1）"); r += 1
    # v0.3.6（檢核清單 A 節第 2 項；協調規則 v1.4.3 C0）：已公布實績年份的 NVIDIA 對帳點帶外＝WARN（2026 含 Q3 指引與 Q4 假設，不是純實績，留 N-K1）
    CK.cell(r, 1, "N-K0"); CK.cell(r, 2, "NVIDIA 資料中心營收對帳點：已公布實績年份（2025；2026 Q3 指引、Q4 假設未公布，不屬純實績、不在本項）隱含 ÷ 實績 超出 ±tolband 的年數（WARN）")
    CK.cell(r, 3, "=IF(ABS(WIF_Recon_NV_Ratio_2025-1)>tolband,1,0)"); CK.cell(r, 4, 0); CK.cell(r, 5, f"=C{r}-D{r}")
    CK.cell(r, 6, f'=IF(C{r}=0,"OK","WARN")'); CK.cell(r, 7, "驗證（C0 實績對帳）")
    CK.cell(r, 8, '="依協調規則 v1.4.3 C0：實績年份帶外須開對帳單。2025 比值 "&TEXT(WIF_Recon_NV_Ratio_2025,"0.000")&"（隱含 "&TEXT(WIF_Recon_NV_ImpliedRev_2025,"0.0")&" vs 實績 "&TEXT(WIF_Recon_NV_ActualRev_2025,"0.0")&"）；2026 Q1–Q2 實績無法與 Q3–Q4 分開（對帳點以曆年計），未列"'); r += 1
    # v0.1.9（工作單 20261102 F6）：INFO 類，不計入 WGOV_Errors／WGOV_Warn
    CK.cell(r, 1, "N-K1"); CK.cell(r, 2, "NVIDIA 資料中心營收對帳點 2026：隱含 ÷ 實績／指引 是否在 ±tolband 內（INFO；只並列、不校準，不影響 ERROR／WARN）")
    CK.cell(r, 3, "=WIF_Recon_NV_Ratio_2026"); CK.cell(r, 4, 1); CK.cell(r, 5, f"=C{r}-D{r}"); CK.cell(r, 6, "INFO"); CK.cell(r, 7, "資訊（對帳點）")
    CK.cell(r, 8, f'=IF(ABS(E{r})<=tolband,"帶內（一致）","帶外（待診斷）")&"；2025＝"&TEXT(WIF_Recon_NV_Ratio_2025,"0.000")&"、2027＝"&TEXT(WIF_Recon_NV_Ratio_2027,"0.000")'); r += 1
    r += 1
    CK.cell(r, 1, "WGOV_Errors").font = BOLD; c = CK.cell(r, 3, f'=COUNTIF(F4:F{r - 2},"ERROR")'); c.fill = KEY
    name(wb, "WGOV_Errors", f"Checks!$C${r}"); r += 1
    CK.cell(r, 1, "WGOV_Warn").font = BOLD; c = CK.cell(r, 3, f'=COUNTIF(F4:F{r - 3},"WARN")'); c.fill = KEY
    name(wb, "WGOV_Warn", f"Checks!$C${r}")
    for col, w in zip("ABCDEFGH", (12, 70, 12, 12, 10, 8, 12, 60)):
        CK.column_dimensions[col].width = w

    # ================= Decisions、DB_Evidence、Sources、Requests =================
    DC["A1"] = "Decisions — 決策登錄（GL01-01 起）。判斷類由 Andy 決定；工程細節依預設執行者標『預設、可撤回』"
    hdr(DC, 3, ["決策 ID", "類別", "項目", "決議", "日期", "依據", "狀態"])
    decisions = list(seed["decisions"]) + [
        {"id": "GL01-11", "cat": "工程", "item": "Rubin Ultra 占比", "decision": "Units 顆數 ÷ TK 每 GW GPU 數換成 GW 占比（RU ÷（VR200＋RU））；2027 起 Blackwell 不計", "date": "2026-10-28", "quote": "工作單第 2 節", "status": "預設、可撤回"},
        {"id": "GL01-12", "cat": "待決", "item": "延遲參數 D1／D2、g_lt、lag_bldg、2023–25 NonNV 比例", "decision": "佔位值（In S1、S2；Y6 nnv_mkt）；待 B_delay.csv 與 Andy 判斷", "date": "2026-10-28", "quote": "chat 端建置指示", "status": "預設、可撤回"},
        # v0.1.7 Gap 頁（工作單 20261031 §1 判斷題 G1–G6 與建置判斷）
        {"id": "GL01-25", "cat": "判斷", "item": "G1 成本口徑", "decision": "主口徑＝資本支出（現金；新增 GW × 每 GW，廠房提前 lag_bldg）；年化持有成本只作對照列——TK 快照未含持有成本名稱，本版列『待 TK』（Requests R6），不自行估算", "date": "2026-10-31", "quote": "規劃書 §5 Q1；Andy 10:22「每座 data center 要花多少錢」", "status": "預設、可撤回"},
        {"id": "GL01-26", "cat": "判斷", "item": "G2 非 AI 資本支出", "decision": "計入『需要』但獨立成一層（11 家非 AI 資本支出）；來源＝個股模型非 AI 列；模型沒拆或該年沒有（Alphabet、Meta、Oracle FY2026，CoreWeave、Nebius、WhiteFiber、OpenAI、Anthropic 全期）標無模型值、以 0 計", "date": "2026-10-31", "quote": "工作單 §1 G2", "status": "預設、可撤回"},
        {"id": "GL01-27", "cat": "判斷", "item": "G3 判讀門檻", "decision": "2026–2030：2030 年自由現金流 < 0，或缺口占資本支出 > 30% 連 3 年＝OpenAI 型；否則 Anthropic 型（標轉正年）；營業現金流有缺＝未定（資料不足）。市場層出兩讀：含市場其餘／只看 11 家", "date": "2026-10-31", "quote": "規劃書 §5 Q4；工作單 §1 G3", "status": "預設、可撤回"},
        {"id": "GL01-28", "cat": "判斷", "item": "G4 前瞻年份已到位資金", "decision": "2024–2025 用 Funding 已觀測外部融資（總額口徑；Microsoft、Oracle 財年按月數換曆年）；2026 起年度來源只有營業現金流；累計仍未安排＝累計尚需 − 期初現金（Funding cash_level 2025-12-31 優先，否則個股模型；Microsoft 2026-06、Oracle 2026-08 為模型最早餘額）。已簽未起租租賃與表外合資承諾是市場內移轉（出租方資本支出已在『需要』），不作資金來源，只列備忘（chat 端 2026-10-31 更正）。2026 年已觀測融資只列備忘", "date": "2026-10-31", "quote": "工作單 §1 G4；chat 端 2026-10-31 更正", "status": "預設、可撤回"},
        {"id": "GL01-29", "cat": "判斷", "item": "G5 營業現金流不隨需求情景", "decision": "是；來源固定為個股模型基準情境（B）", "date": "2026-10-31", "quote": "工作單 §1 G5", "status": "預設、可撤回"},
        {"id": "GL01-30", "cat": "判斷", "item": "G6 年份", "decision": "2024–2030；覆蓋率 < 0.35 的年份標『情景』（以公式判斷；工作單寫 2028 起，但 v0.1.6 覆蓋率 2028＝0.71，實際為 2029–2030）；個股模型沒有的年份標無模型值、不外推；2024–2025 營業現金流模型沒有時改用 Funding 全年觀測（期間標籤 CY／FY），仍沒有則無模型值", "date": "2026-10-31", "quote": "規劃書 §2、§4、§6", "status": "預設、可撤回"},
        {"id": "GL01-31", "cat": "工程", "item": "OpenAI／Stargate 自建 GW 的擁有者", "decision": "Players 的 oai（Stargate 自建，SoftBank、SB Energy 營運）依規劃書 §3.3 視為 SPV 擁有，歸『市場其餘』，不計 OpenAI 資本支出；OpenAI 營業現金流＝模型自由現金流＋模型自有資本支出（算力現金成本內含）", "date": "2026-10-31", "quote": "規劃書 §3.3（表外合資與 SPV）", "status": "預設、可撤回"},
        {"id": "GL01-32", "cat": "工程", "item": "無 CFO 列的模型", "decision": "CoreWeave、Nebius、WhiteFiber：營業現金流＝營運缺口＋CapEx＋JV 出資＋overlay（WhiteFiber 另加回股利）＝營運來源 − 租金 − 利息（− 現金稅）；Anthropic：F07＋F03；OpenAI：F06＋Cost 自有資本支出", "date": "2026-10-31", "quote": "工作單 §2e（逐家人工確認列位）", "status": "預設、可撤回"},
        {"id": "GL01-34", "cat": "工程", "item": "無 GW 證據時的模型值替代", "decision": "11 家中營業現金流有計、但 GW 推算 AI 資本支出為 0 的年份（本版：SpaceX／xAI 2028–2030、WhiteFiber 2028–2030），改用個股模型 AI 資本支出並計為擁有者需要，市場合計同額加上（不從市場其餘扣）；OpenAI（SPV 容量在市場其餘）、Anthropic（容量在其他新雲與 Amazon）不替代；Checks G-K9 WARN 計格數", "date": "2026-10-31", "quote": "chat 端 2026-10-31 決定", "status": "預設、可撤回"},
        {"id": "GL01-35", "cat": "工程", "item": "並列讀法：七家依個股模型資本支出", "decision": "主讀法維持 GW × 每 GW（Andy 規格）；另列七家 2027–2030 AI 資本支出改用個股模型基準情境 B 的 AI 資本支出（市場其餘不變），重算 9 情景尚需、累計與判讀（名稱 *_ModelCapex）。In Y2 本版不改（v0.1.8 處理）", "date": "2026-10-31", "quote": "chat 端 2026-10-31 決定", "status": "預設、可撤回"},
        {"id": "GL01-36", "cat": "工程", "item": "非 AI 資本支出缺值替代", "decision": "七家（CapexGW 玩家）模型無非 AI 拆分的年份，改用 CapexGW 曆年資本支出（In Y2，財年按月數換曆年）×（1 − 該家 AI 占比），標『以 CapexGW 資本支出 × (1−AI 占比) 替代（模型無拆分）』；無 Y2 資本支出者仍以 0 計並列出；Checks G-K10 WARN", "date": "2026-10-31", "quote": "chat 端 2026-10-31 決定（對稱性）", "status": "預設、可撤回"},
        {"id": "GL01-37", "cat": "判斷", "item": "收支範圍：11 家代表玩家", "decision": "收支（需要、來源、尚需、累計、判讀）只算 11 家代表玩家（本專案覆蓋，不含中國）；中國與其他廠商的需求保留在全市場 GW、Spend 與下游（Siliconomics、個股），不納入收支，Gap 頁只留一列參考；智譜移出 Gap", "date": "2026-10-31", "quote": "Andy 12:58「主要玩家其實就是不要放…中國公司」「就拿我們那十一家當做代表來計算就好了」「還是要保留中國還有其他廠商，因為他們的需求會影響到我們下游」", "status": "已定（Andy）"},
        {"id": "GL01-38", "cat": "判斷", "item": "11 家需要量隨情景變動", "decision": "11 家各年新增 GW（含廠房提前年份、模型值替代格）× r(s,D,y)＝市場年新增（情景）÷ 市場年新增（A／D0）；A／D0 市場年新增 ≤ 0 時 r＝1；營業現金流與非 AI 不變；並列讀法七家模型 AI 資本支出同樣 × r。[Assumed]", "date": "2026-10-31", "quote": "chat 端預設（Andy 可撤回）", "status": "預設、可撤回"},
        {"id": "GL01-33", "cat": "工程", "item": "Gap 每 GW 成本", "decision": "市場：IT＝Spend 頁同式（市場 NonNV × spend_nnv_hold）；廠房＝CapexGW 同式套市場 NonNV（NVIDIA 世代加權 IF_CapexFacility 與 VR200 × spend_nnv_hold），項目依 Facility 拆分比例。玩家：CapexGW（七家）或 C1 同式（其餘）。市場其餘＝市場合計 − 11 家（含每 GW 成本差）", "date": "2026-10-31", "quote": "工作單 §2a", "status": "預設、可撤回"},
    ]
    # ---- v0.1.8（工作單 20261102_Wattonomics_v0.1.8_基準化與上游更新.md）----
    WO18 = "工作單 20261102 v0.1.8"
    decisions += [
        {"id": "GL01-39", "cat": "判斷", "item": "三層只給基準", "decision": "Tokenomics、Wattonomics、Siliconomics 只提供基準版數據；情境只留在下游個股。Wattonomics 基準＝需求 A × 延遲『D0＋已確認延遲』；需求 B、C 與延遲 D1、D2 公式保留、標〔停用，v0.2 刪〕，不進任何收支或頁面",
         "date": "2026-11-02", "quote": "Andy 11-02 15:58「Tokenomics(1GW單位基準)，Wattonomics(tokoenomics的全市場版)及Siliconomics(Wattonomics的零部件版)都只要提供基準版的數據就好。情境只留在下游取用的個股。」", "status": "已定（Andy）"},
        {"id": "GL01-40", "cat": "判斷", "item": "地位鏈與對帳方向", "decision": "地位鏈 Tokenomics → Wattonomics → Siliconomics → 覆蓋個股；對帳反向（個股 → Siliconomics → Wattonomics → Tokenomics），只對基準情境加總；差很大時先用自己的數字，上游趕快更新後再對帳",
         "date": "2026-11-02", "quote": "Andy 11-02 16:22「3-nomics與個股的地位鏈應該是Tokenomics->Wattonomics->Siliconomics->覆蓋個股；對帳的時候則反過來」", "status": "已定（Andy）"},
        {"id": "GL01-41", "cat": "工程", "item": "基準延遲口徑（E1）", "decision": "Pipeline 的 D0 時點改為『公告上線年月＋T2 已確認延遲月（M 欄）』（asof 後才平移），Players 園區延伸與觀測後園區同用此時點；標籤改『基準（公告＋已確認延遲）』。D1 對已知延遲園區不再另延（已停用）", "date": "2026-11-02", "quote": WO18 + " E1", "status": "執行"},
        {"id": "GL01-42", "cat": "工程", "item": "名稱不加別名（E2）", "decision": "不新增 _Base_ 別名：*_A_D0_* 即基準名稱；_B_、_C_、_D1、_D2、WIF_ShippedNotOnline_*、Gap 頁非 A／D0 衍生名稱在 Interface 說明欄標〔停用，v0.2 刪〕，數值照算", "date": "2026-11-02", "quote": WO18 + " E2（下游無人取用情境，11-02 掃描）", "status": "執行"},
        {"id": "GL01-43", "cat": "工程", "item": "收支只用基準（E3）", "decision": "Gap 頁 A／B／C × D0–D2 區塊保留但非 A／D0 標停用；『11 家當一間公司』主表、判讀、累計與互動頁只讀 A／D0", "date": "2026-11-02", "quote": WO18 + " E3；Andy 15:58", "status": "執行"},
        {"id": "GL01-44", "cat": "工程", "item": "逐家新增 GW（E4）", "decision": "新名稱 WIF_Gap_Player_<p>_<yyyy>_AddGW（擁有者口徑年新增 IT GW，即 Gap 計 AI 資本支出所用）與 WIF_Gap_Add11_<yyyy>（＝Σ11 家）；Checks G-K11 核 Σ逐家＝Add11（0.001 GW）", "date": "2026-11-02", "quote": "Andy 11-02 15:13：逐家表要有『新增 GW』欄，合計與逐年數字一致", "status": "執行"},
        {"id": "GL01-45", "cat": "工程", "item": "甲2 付款年 → 上線年（E6）", "decision": "In S7 新增 Wattonomics 自有參數 lag_on（4.5 個月；3–6；Assumed）、inv_on（0.10；0.05–0.20；Assumed）；上線年＝(1−lag)·GW_t＋lag·GW_t−1 − inv·(GW_t − GW_t−1)（與 tools/r4_attrib.py d2 同式）；撤回 GL01-08『IT 付款年＝上線年』", "date": "2026-11-02", "quote": "R4 歸因 r1 Independent Analysis 第 1 點；" + WO18 + " E6", "status": "執行"},
        {"id": "GL01-46", "cat": "工程", "item": "CapexGW 改讀 In Y9（E7）", "decision": "七家資本支出改讀 In Y9（個股模型基準），Y9 缺年份（Microsoft、Oracle FY2025、CoreWeave、Nebius FY2024–2025、FY2031–2032 等）用 In Y2，CapexGW 標『Y2（代入）』；In Y2 保留作 C1／Compare 對照。Y9 以 import_gap_models.py 重取（Anthropic v0.1.7：自建＝0）", "date": "2026-11-02", "quote": "R4 歸因 r1 第 3 項；" + WO18 + " E7", "status": "執行"},
        {"id": "GL01-47", "cat": "工程", "item": "xAI 主路徑（E8）", "decision": "有 SpaceX 模型 AI 資本支出的年份（2026 起），xAI 年新增＝模型 AI 資本支出（廠房提前、缺值代入同 GL01-23 改）÷ xAI 每 GW 成本（Gap 頁同式），同 E6 平移；2026 年 Y9 無 2025 → 不平移、持平（R4 d4）。Anthropic 自建維持 0；OpenAI／Stargate 維持 GL01-31。SiteOnly 不變", "date": "2026-11-02", "quote": "R4 歸因 r1 第 4 項；" + WO18 + " E8", "status": "執行"},
        {"id": "GL01-48", "cat": "判斷", "item": "其他（企業、學研）2026 起隨市場（E9）", "decision": "2026 起年底 GW 年增率＝市場（不含『其他』）主路徑年底 GW 年增率 × oth_gmult（基準 1；低 0＝持平；高 1.5）[Analogy]；只進主路徑（SiteOnly 仍持平）", "date": "2026-11-02", "quote": "R4 歸因 r1 第 5 項（方法另議）；" + WO18 + " E9", "status": "預設、可撤回"},
        {"id": "GL01-49", "cat": "工程", "item": "年新增為毛額（E10）", "decision": "Deploy、Pipeline、Interface 年新增標籤註明『毛額，未扣汰換（汰換列 v0.2）』", "date": "2026-11-02", "quote": "R4 歸因 r1 第 6 項", "status": "執行"},
        {"id": "GL01-50", "cat": "工程", "item": "延遲逐站追蹤（E11）", "decision": "新頁 Delay：逐家（11 家＋其餘＋全市場）公告上線 GW、已延遲 GW、平均延遲月（IT GW 加權）、延遲占比；明細列 T2 有延遲證據或 M＞0 的園區；新名稱 WIF_Delay_*；In T2 新增 P 欄（延遲證據 ID）、Q 欄（確認等級／追蹤狀態）", "date": "2026-11-02", "quote": WO18 + " E11", "status": "執行"},
        {"id": "GL01-51", "cat": "判斷", "item": "『已確認延遲』門檻（E12）", "decision": "寫入基準（T2 M 欄）的條件：公司本身揭露，或兩家以上獨立可信媒體報導且公司未否認；公司否認者只列追蹤『報導、公司否認』，M＝0。每筆須經未參與代理開原文核對（evidence_raw/D_review_20261102.md）", "date": "2026-11-02", "quote": WO18 + " E12（判斷題，交 Andy；預設如上）", "status": "預設、可撤回"},
        {"id": "GL01-52", "cat": "工程", "item": "延遲回填結果（E13）", "decision": "候選 D#16、D#19、D#21、D#24 與 wattonomics-monitor 11-02 清單（無延期或取消消息）。建置端無法另派未參與代理開原文核對，本版 0 筆寫入 M 欄；D#21（Stargate UAE 第一期）、D#24（Fairwater Wisconsin 一期）在 T2 P／Q 欄標追蹤，D#16、D#19 列 Delay 頁追蹤表。待 chat 端派未參與代理核對後再寫入", "date": "2026-11-02", "quote": WO18 + " E13、第 2 節步驟 2", "status": "預設、可撤回"},
        {"id": "GL01-53", "cat": "工程", "item": "覆蓋率自 2026 起計算", "decision": "WIF_Coverage_<yyyy>：2026 年主路徑改為甲2 後不再恆等於 SiteOnly，覆蓋率改自 2026 起以公式計算（原 2026 以前＝1）；Checks K16 只核 2024–2025", "date": "2026-11-02", "quote": "建置端工程決定（v0.1.8 build 報告）", "status": "預設、可撤回"},
        {"id": "GL01-54", "cat": "工程", "item": "Y9 重取與模型路徑覆寫", "decision": "build.py 新增 --refresh-y9：In Y9（g* 鍵）改讀 builder/seed/gap_models_v0.1.8.json，其餘 In 仍讀 --base。import_gap_models.py 新增 MODEL_OVERRIDE（markets/invest_map/data/models_extract.json 仍指 Anthropic v0_1_6，dist 已只剩 v0_1_7；Wattonomics 不改 markets/ 檔）", "date": "2026-11-02", "quote": "建置端工程決定（v0.1.8 build 報告）", "status": "執行"},
    ]
    # ---- v0.1.9（工作單 20261102_Wattonomics_v0.1.9_NVIDIA對帳點與小修.md）----
    WO19 = "工作單 20261102 v0.1.9"
    Q1622 = "Andy 11-02 16:22「若對帳時差很大……則先用自己的數字，在較上游趕快更新後彼此對帳。」"
    decisions += [
        {"id": "GL01-55", "cat": "工程", "item": "NVIDIA 資料中心營收對帳點（F4）", "decision": "Compare 新節 F：2025–2027 逐年 (1) 上線年新增 → (2) 出貨年 → (3) 非 NVIDIA 占比 → (4) NVIDIA 出貨 GW → (5) 每 GW NVIDIA 內容 → (6) 隱含營收 → (7) 實績／指引 → (8) 比值與 tolband 判定 → (9) 反解所需每 GW 內容；另列 Siliconomics R4 橋接 r1 欄（Siliconomics r1 淨額（已扣汰換）；Wattonomics 毛額）。只並列、不校準，基準數值不動；帶外標『待診斷』，各層先用自己的數字", "date": "2026-11-02", "quote": Q1622 + "；" + WO19 + " F4", "status": "執行"},
        {"id": "GL01-56", "cat": "工程", "item": "每 IT GW NVIDIA 內容（F5）", "decision": "追 Siliconomics R4 橋接 nvc_gb_tk 20.84：＝TK IF_GPUsPerGW GB300 487,008 × Siliconomics nv_content 42.8 千美元（每顆 NVIDIA 內容，GB300；markets/chip_bridge v0.2 由 TK v19.0 GB300 機架 $4.3M 推得），不是工作單預期的『TK 機架數 × 機架價 × TK NVIDIA 占比』——TK 快照沒有 NVIDIA 占比。改寫成機架價 × 占比（占比＝72 × nv_content ÷ GB300 機架價＝0.717）。GB300＝20.84（同 Siliconomics）；H100、GB200 以同占比 × TK 各自機架價（Analogy）；VR200、Rubin Ultra 用 GB300 值〔Assumed；VR200 未拆分：TK 無權威分世代值〕；markets/chip_bridge v0.2.2 Bridge 第 44 列（AI半導體產品，非 TK）已有 VR200 拆分 23.47（2026 HBM 價）／21.85（2027 HBM 價、NVIDIA 吸收），GB300 20.85≈20.84，列為備忘（Compare F 備忘列、WIF_Recon_NV_*Memo*；2026-11-02 依獨立核對 R2 修訂），Requests R7 請 Tokenomics 採用權威分世代值；沿用占比的 VR200 值（24.39）只列備忘", "date": "2026-11-02", "quote": WO19 + " F5", "status": "預設、可撤回"},
        {"id": "GL01-57", "cat": "工程", "item": "出貨年反推公式", "decision": "出貨_t＝(1−L)·上線_t＋L·上線_t+1＋inv·(上線_t+1 − 上線_t)（L＝lag_on ÷ 12、inv＝inv_on）：甲2 平移的同參數鏡像，非遞迴近似（精確反函數為遞迴、係數 −0.905 交錯，對起始值敏感），與 Siliconomics 改讀設計同式。非 NVIDIA 占比取出貨年 t（Siliconomics Units 為出貨年）；世代組合沿用 Players 年 t 新增 GW 占比（近似）", "date": "2026-11-02", "quote": WO19 + " F4(2)（建置端工程決定）", "status": "預設、可撤回"},
        {"id": "GL01-58", "cat": "工程", "item": "對帳點名稱與 Checks（F6）", "decision": "新增 WIF_Recon_NV_<ShipGW|NVGW|ContentPerGW|ImpliedRev|ActualRev|Ratio|ReqContent>_<2025–2027>（21 名）；Checks N-K1（INFO，不計入 ERROR／WARN）：2026 比值是否在 ±tolband 內", "date": "2026-11-02", "quote": WO19 + " F6", "status": "執行"},
        {"id": "GL01-59", "cat": "判斷", "item": "NVIDIA FY2028 指引的用途（F7）", "decision": "AI半導體 11-02 送件（NVIDIA FY27 Q2 法說 2026-08-26，CFO 指引 FY2028 年增約 70%）登錄為 SRC_GL_333、DB_Evidence N#1，標 Interested-party；判定『只作對帳點，不入基準』。CY2027 資料中心營收＝FY2027 共識 396／403／410 ×（1＋70%）× 資料中心占比 92.5%＝約 623／634／645", "date": "2026-11-02", "quote": Q1622 + "；" + WO19 + " F7", "status": "執行"},
        {"id": "GL01-60", "cat": "工程", "item": "Siliconomics 並列欄讀 r1（F4）", "decision": "依工作單讀 siliconomics/docs/reports/r4_bridge/20261031_..._r1.xlsx Bridge b8（淨額，已扣汰換），寫入 In S8 sil_r1_on（之後以 In 為準）；r2（毛額，與 Wattonomics v0.1.8 主路徑同為毛額）只在說明欄列值。2025 r1 無上線值（出貨由 NVIDIA 營收反推，循環），不列", "date": "2026-11-02", "quote": WO19 + " F4（建置端工程決定）", "status": "預設、可撤回"},
        {"id": "GL01-61", "cat": "工程", "item": "核對意見 D1–D3（F1–F3）", "decision": "D1：GL01-19 刪去『最早年之前取最早值』，改寫為實際規則（缺 t−2 用 t−1、兩者皆缺用 t；不往前回填）。D2：export_explorer 資本支出說明改『In Y9 優先、缺年 In Y2』，capex_gw 紀錄加 basis『付款年』；cap_g_ext 純量不再誤列為 capex_model 紀錄。D3：Pipeline 延遲情景 D1、D2 輔助矩陣標題加〔停用，v0.2 刪〕。D4（匯出仍含停用資料）併入 v0.2", "date": "2026-11-02", "quote": "v0.1.8 獨立核對 D1–D3；" + WO19 + " F1–F3", "status": "執行"},
    ]
    # ---- v0.2（工作單 20261104_Wattonomics_v0.2.md；含 V1b 追加）----
    WO2 = "工作單 20261104 v0.2"
    Q0806 = "Andy 11-04 08:06「要，這才是Oracle真正付出的資本開支，其他的改租賃->營業現金流降低這條線」"
    decisions += [
        {"id": "GL01-62", "cat": "判斷", "item": "融資租賃走資本支出線（V1b）", "decision": "承租玩家（Oracle、CoreWeave、Nebius）的承租廠房中，融資租賃部分算承租方資本支出（會計擁有者），營業租賃部分歸出租方列。甲2 每 GW 成本與 Gap AI 需要＝IT＋（1 − 承租比例 ×（1 − 融資租賃占比））× 廠房；融資租賃廠房金額為資金來源③（同 Funding『新增融資租賃』類，2026 起；2024–2025 已在已觀測外部融資內）。營業現金流一致性：個股模型把未起租租金全列營業，融資租賃部分加回本金＝Σ（2026 起融資租賃廠房上線年金額）÷ lease_term（直線法，Assumed 15–20 年），利息留在營業現金流。本金加回的基數是本庫推得的融資租賃廠房（承租 GW × 全額廠房 × 承租比例 × 融資租賃占比），不是 Oracle 2,880 億未起租租約。出租方列只含營業租賃部分",
         "date": "2026-11-04", "quote": "Andy 11-04 08:21：融資租賃「處理上應該就要走資本開支那條線」；chat 端 V1b 追加", "status": "已定（Andy）"},
        {"id": "GL01-63", "cat": "工程", "item": "承租比例與融資租賃占比（V1、V1b）", "decision": "In S9：lease_orcl 1.0（0.8–1.0）、lease_crwv 0.85（0.75–1.0；個股模型 leases.facts.share）、lease_nbis 0.25（0.10–0.30；個股模型）；finl_orcl 0.21（0–0.40；FY27Q1 9.185 ÷ 43.806）、finl_crwv 0.013（0–0.10）、finl_nbis 0（0–0.10）。出租方廠房＝承租 GW × 營業租賃占比 × 全額廠房（廠房提前 lag_bldg），只入 Spend 備忘與 Gap 市場其餘參考（Spend 合計不變：市場層本來就以全額計），不入 11 家收支。C1 頁承租玩家廠房同乘自付比", "date": "2026-11-04", "quote": WO2 + " V1、V1b", "status": "預設、可撤回"},
        {"id": "GL01-64", "cat": "工程", "item": "Oracle AI 占比（V2）", "decision": "CapexGW Oracle 財年 AI 占比＝In Y9 個股模型 AI 資本支出 ÷ 資本支出合計（FY2027 0.946、FY2028 0.939、FY2029 0.851）；模型無拆分的財年（FY2026 以前、外推年）用 ai_sh；曆年化改為財年 AI 資本支出依財年結束月拆分；Gap 非 AI 替代改為曆年資本支出 − 曆年 AI 資本支出；AI 占比敏感度列仍以 ai_sh 低／高比例縮放（近似）", "date": "2026-11-04", "quote": WO2 + " V2；Oracle 診斷建議 2", "status": "執行"},
        {"id": "GL01-65", "cat": "工程", "item": "Oracle 2028 園區分期與 Shackelford 規模（V3）", "decision": "Shackelford：Epoch（2026-07 更新）全站 1,400 MW IT、10 棟逐棟上線（2027 年 3 棟 420、2028 年 7 棟 980），與 Vantage 1.4 GW 一致 → 改值（原 2.0 GW 設施）。Jupiter、Port Washington、Saline 其餘：查無棟別 MW → 18 個月等量分期（終點＝公告完工 2028-12），2027 年 6／18 拆成新列 *_p27（2027-12）。Epoch 對 Port Washington（902 IT）、Saline（988 IT）、Jupiter（1,750 IT）的規模只記在說明，未改值。Checks C-K1：七家 2026–2028 園區年底存量 > 甲2 年底 ×（1＋tolband）→ WARN", "date": "2026-11-04", "quote": WO2 + " V3；Oracle 診斷建議 3–5", "status": "執行"},
        {"id": "GL01-66", "cat": "工程", "item": "NVIDIA 對帳點方法（V4）", "decision": "出貨年 GW：七家與 xAI 直接用 CapexGW 付款年 GW，其餘逐家以上線年鏡像式反推；NVIDIA 出貨 GW 逐家＝出貨 ×（1 − 該家非 NVIDIA 占比），中國 NVIDIA 占比 0（2025–2027 一致；NVIDIA 指引不含中國）；新增 2026 校準係數 λ、所需內容成長（2027÷2026）、模型內容成長與校準後比值，判定以成長比較；營收口徑內容（GB300 24.88、VR200 26.13，不含 scale-out）與黃仁勳每 GW（晶片口徑 ÷ k_chip2it）只列備忘。Siliconomics r1 欄（F3）方法不變（無逐家值）", "date": "2026-11-04", "quote": "Andy 11-04 07:47「同意，我也認為是口徑(GW，老黃說的應該是晶片口徑)，照我們自己的算法就好。」；" + WO2 + " V4；2027 診斷「現在可做」1–4", "status": "執行"},
        {"id": "GL01-67", "cat": "判斷", "item": "刪除停用情境（V5）", "decision": "需求 B、C 與延遲 D1、D2 的 In 參數（S2）、Pipeline 欄位與矩陣、Deploy 列、Gap 區塊（含 A／D1 分配、M1 非基準）、Checks（K3、K6 延遲參數、K9、K18、K19、G-K3c）、WIF_ 名稱（含 WIF_ShippedNotOnline_*、WIF_Gap_PlayerCumGap_A_D1_*）與 explorer 紀錄全部刪除。保留三列名（Deploy『年新增 IT GW（毛額…）』『年底上線 IT GW』、Compare『瓦帳 年新增 IT GW（淨；SiteOnly）』；B 欄改『基準』）。*_A_D0_* 名稱保留（A_D0 為舊名，v0.3 刪），另新增 WIF_MktGW_<YE|Avg|Add>_<yyyy>。In T2 O 欄（已確保電力）只作資訊。Andy 11-04 07:44 的意思：拿掉「需求 A」字樣，基準就稱「基準」（不是另設情境）", "date": "2026-11-04", "quote": "Andy 11-02 15:58（三層只給基準）；11-04 07:44「Wattonomics網頁上，'基準：需求 A・公告時程＋已確認延遲':這個'基準:需求A'實在看不習慣。因為看到需求A，就會覺得還有B、C、...，而A通常不會是基準情境。」→ 拿掉「需求 A」字樣，基準就稱「基準」；" + WO2 + " V5", "status": "已定（Andy）"},
        {"id": "GL01-68", "cat": "判斷", "item": "K4 乙：SiteOnly 2030–2032（V6）", "decision": "SiteOnly 2030–2032 年新增改直接加總站點證據（Pipeline 基準），不再用前年 × g；主路徑 2030–32 仍用 g 收斂規則。覆蓋率 2030–2032 因此＝站點證據 ÷ 主路徑", "date": "2026-11-04", "quote": "Andy 11-02 18:36（K4 乙）；" + WO2 + " V6", "status": "已定（Andy）"},
        {"id": "GL01-69", "cat": "工程", "item": "汰換列（V7）", "decision": "Deploy 主路徑新增汰換 IT GW＝t − life_ret 年的裝機量（年新增毛額＋新納入存量；2023 年底存量視為 2023 年裝機），世代別依該年 Players 世代組合與非 NVIDIA 占比；淨新增＝毛額 − 汰換。既有毛額列不改值、列名不變；淨額列名刻意不用『年新增 IT GW（淨，不含新納入存量）』，避免 Siliconomics r4_bridge 自動改讀淨額（讀淨額或毛額由 AI半導體 決定）。WIF_MktGW_Retire_<yyyy>、WIF_MktGW_AddNet_<yyyy>", "date": "2026-11-04", "quote": WO2 + " V7", "status": "預設、可撤回"},
        {"id": "GL01-70", "cat": "工程", "item": "Tokenomics 快照 v21.9（V8）", "decision": "Tokenomics master 最新為 v21.9（20261103，commit 7276259）；以 tools/tokenomics/import_tokenomics.py 抽取到 wattonomics/data/tokenomics_snapshot_v21.9.json（名稱清單＝Siliconomics 清單＋IF_FacilityGW；Siliconomics 仍為 v21.7，不改其檔）。與 v21.7 只差 IF_NonNV_Out_TPU、IF_NonNV_Out_Trn（本庫未用），WIF_ 數值 0 變動；IF_FacilityGW 已在快照（Checks K8 改 OK，Requests R5 結案）", "date": "2026-11-04", "quote": WO2 + " V8", "status": "執行"},
    ]
    WO21 = "工作單 20261104 v0.2.1"
    Q1252 = "Andy 11-04 12:52「我現在人在外面……所有需要我決定的，就先依你的建議去處理，然後你就依照還要做的事情的優先順序繼續做下去。」"
    decisions += [
        {"id": "GL01-71", "cat": "判斷", "item": "非 NVIDIA 占比殘差法（W1）", "decision": "NVIDIA 對帳點（Compare F2a）：有逐家值的玩家維持（In S5 覆寫：Google 0.753、Amazon 0.67、CoreWeave、Nebius、WhiteFiber、xAI 0；中國＝1），其餘玩家共用殘差＝（市場非 NVIDIA GW 占比 × Σ 出貨 GW − Σ 逐家值玩家非 NVIDIA 出貨 GW）÷ 其餘玩家出貨 GW；殘差 < 0 時＝0 並 WARN（W1-K1）。市場 0.27 原為 $ 占比（Siliconomics Units × 每顆 IT capex），先換成 GW 占比＝(s ÷ c_nn) ÷ (s ÷ c_nn ＋ (1 − s) ÷ c_nv)，c_nn＝spend_nnv_hold × VR200 IT capex、c_nv＝NVIDIA 世代加權 IT capex。只用於對帳點；Players 與 CapexGW 的每 GW 成本仍用逐家值或市場 $ 占比（基準 GW 不變）。AI半導體 若提供逐買方份額，改讀其數字", "date": "2026-11-04", "quote": Q1252 + "；" + WO21 + " W1", "status": "預設、可撤回"},
        {"id": "GL01-72", "cat": "判斷", "item": "汰換年份攤提（W2）", "decision": "新納入存量（2023 年底存量 0.63、2024 年 3.96、2025 年 10.08〔含中國 8.33〕）平均攤到認列年與前 5 年共 6 個年份，汰換於認列年 − 5 ＋ 壽命 … 認列年 ＋ 壽命 各 1／6（2025 年者 2026–2031 各 1.68）；站點證據與 In 無年份資料。年新增毛額不受影響；2031–32『暫定』標註移除。2032 淨新增仍為負（2026 年裝機 19.69 到期，而 2032 毛額依 g_lt 收斂為 18.25；18.25 是 g_lt 收斂假設造成，不是證據）。已知限制：2023、2024 存量也攤到前 5 年，使汰換偏早（實際年份可能更分散或更晚）。世代別用實際年份組合，早於 2023 歸 H100（v0.2.1 獨立核對第 3 項）", "date": "2026-11-04", "quote": Q1252 + "；" + WO21 + " W2", "status": "預設、可撤回"},
        {"id": "GL01-73", "cat": "判斷", "item": "Oracle 三園區改 Epoch IT 容量（W3）", "decision": "Port Washington 902、Saline 988（含第 1 棟 1／3）、Jupiter 1,750 MW IT（Epoch，[Analogy]：第三方以衛星與許可推估）；上線年月與 18 個月等量分期沿用（Epoch 無棟別 MW）；原公告值保留在 In 說明作區間另一端。只改 SiteOnly 與覆蓋率，主路徑（甲2）不變", "date": "2026-11-04", "quote": Q1252 + "；" + WO21 + " W3", "status": "預設、可撤回"},
        {"id": "GL01-74", "cat": "工程", "item": "Anthropic 取數 v0.1.8（W4）", "decision": "tools/import_gap_models.py MODEL_OVERRIDE 改 anthropic/dist/20261103_Anthropic收支模型_v0_1_8.xlsx；新增 --only（只重取指定玩家，其餘沿用前一種子）→ builder/seed/gap_models_v0.2.1.json；build.py 新增 --refresh-y9-only ant。營業現金流 2026–2030＝7.034／−42.289／−49.563／−5.631／42.833（F07＋F03，F03 皆 0）", "date": "2026-11-04", "quote": WO21 + " W4", "status": "執行"},
    ]
    WO22 = "工作單 20261104 v0.2.2"
    decisions += [
        {"id": "GL01-75", "cat": "工程", "item": "Siliconomics 讀 v0.13 *_Base（X1）", "decision": "SIL_In 改讀 Siliconomics v0.13 基準名稱：SIF_UnitsCoef_Base、SIF_DeployGW_Base、SIF_AIITCapex_Base（Compare、Spend 同步），不再讀 A／B／C；另讀 Cap 頁 SIF_CapGW_Base、SIF_CapHead_Base、SIF_CoWoSUtil_Base、SIF_HBMUtil_Base。check.py：SL 頁不得有 A／B／C 名稱", "date": "2026-11-04", "quote": "Andy 11-04 14:10「AI 半導體的請求，先處理」；AI半導體 11-03 回執第 4 節", "status": "執行"},
        {"id": "GL01-76", "cat": "工程", "item": "Deploy 不乘 Siliconomics 顆數係數（X2）", "decision": "Deploy 2028–29 年新增原乘 SIF_UnitsCoef_A（＝1，數值無作用），改為不乘；也不改乘 SIF_UnitsCoef_Base（0.8／0.85）：Wattonomics 在地位鏈上游，不以下游的顆數係數縮放自己的基準，該係數屬 Siliconomics 自己的基準。市場年新增、毛額、R4 不變", "date": "2026-11-04", "quote": "Andy 11-02 16:22「3-nomics與個股的地位鏈應該是Tokenomics->Wattonomics->Siliconomics->覆蓋個股；對帳的時候則反過來」", "status": "執行"},
        {"id": "GL01-77", "cat": "工程", "item": "Compare F3 改讀 Siliconomics 出貨年（X3）", "decision": "F3 Siliconomics 側：出貨年 GW＝SIF_DeployGW_Base（不再由 r1 上線值往返換算）；NVIDIA 成本等值 GW＝部署 GW ×（1 − Siliconomics $ 占比 nnv_mkt）；內容與 Wattonomics 側同（TK GB300），另列 AI半導體 回執口徑（chip_bridge）備忘比值", "date": "2026-11-04", "quote": "AI半導體 11-03 回執第 2 節「建議 Wattonomics Compare 頁的 Siliconomics 側改讀本庫出貨年值」", "status": "執行"},
        {"id": "GL01-78", "cat": "判斷", "item": "供給上限檢查（X4）", "decision": "Compare G 節：Wattonomics 出貨年 GW（市場上線年新增鏡像反推）× 成本等值係數（Wattonomics 每 IT GW IT capex ÷ SIF_ITCapexPerGW）對 SIF_CapGW_Base，逐年 headroom；Checks X4-K1 超過時 WARN。只檢查、預設不截斷基準（目前錨點在上限內）", "date": "2026-11-04", "quote": "Andy 11-04 三層校準原則第 2 條「基準 GW＝需求側錨點，但不得超過供給產能」（工作方式卡 v1.8 第 8 節）", "status": "預設、可撤回"},
    ]
    WO3 = "工作單 20261105 v0.3"
    WO31 = "工作單 20261114 v0.3.1"
    WO32 = "工作單 20261114 v0.3.2"
    QA32 = "Andy 2026-11-14 10:53「其他的照預設進行」「我授權你合併之後的 PR」；chat 端補充 1–8（2026-11-14）"
    QA31 = "Andy 2026-11-14 10:12「本串接著做／其他照建議或預設」；10:35「請盡可能地平行處理」"
    QA = "Andy 11-04 12:52「所有需要我決定的，就先依你的建議去處理」；11-05 08:11「請繼續」"
    decisions += [
        {"id": "GL01-79", "cat": "工程", "item": "讀取來源換新（Y1）", "decision": "Siliconomics 讀 v0.13.1（CURRENT_SNAPSHOT）；Tokenomics 讀 v21.10（master 9e91447；wattonomics/data/tokenomics_snapshot_v21.10.json）。v21.10 只改 IF_NonNV_Out_TPU、IF_NonNV_Out_Trn（FP8 對齊），本庫不讀，每 GW 成本與 GW 不變", "date": "2026-11-05", "quote": WO3 + " Y1", "status": "執行"},
        {"id": "GL01-80", "cat": "判斷", "item": "逐買方 NVIDIA 份額換 GW 份額（Y3）", "decision": "NVIDIA 對帳點逐家 NVIDIA GW＝出貨 GW × s ÷（s ＋（1 − s）÷ c）（工作單原寫「×c」，方向反了，已改正（獨立核對 2026-11-05 確認）：NVIDIA GW＝s$／c_NV、非 NVIDIA GW＝(1−s)$／c_NN，GW 份額＝s ÷（s＋(1−s)·c_NV／c_NN）；依推導改為 ÷ c）；s＝SIF_nvsh_<買方>_<yy>（加速器採購金額中 NVIDIA 占比），c＝TK_NonNV_Hold_<平台> × VR200 IT capex ÷ NVIDIA 世代加權 IT capex（每 GW 加速器成本比，以 IT capex 近似）。買方對應：googl→goog、amzn、msft、meta、orcl、xai、oai、CoreWeave／Nebius／WhiteFiber／其他新雲→neo、cn、sov／其他→sov、Anthropic 自建→anth（經 Google 雲租用的 TPU 已在 Google）。oai、anth 無 2025 值 → 沿用 2026。取代 In S5 覆寫、中國 1 與 W1 殘差法（只在對帳點；Players／CapexGW 每 GW 成本仍用 In S5 與市場 $ 占比，GW 不變）。敏感度：s 直接當 GW 份額；並列金額口徑加權占比對照由上而下 82%／80%、四大雲占比對照 Hyperscale 54.7%", "date": "2026-11-05", "quote": QA + "；AI半導體 11-04 回執第 3 節；" + WO3 + " Y3", "status": "預設、可撤回"},
        {"id": "GL01-81", "cat": "工程", "item": "R7 分世代內容（Y2）", "decision": "Compare F1／(5) 改讀 SIF_NVContentGW_{H100,GB200,GB300,VR200_26,VR200,RU}（含低、高），依 Players 各年世代組合加權；VR200 2026 年用 VR200_26（2026 HBM 價），2027 起用 VR200（2027 HBM 價）。取代佔位值（VR200、Rubin Ultra＝GB300）", "date": "2026-11-05", "quote": "AI半導體 11-04 回執第 2 節；" + WO3 + " Y2", "status": "執行"},
        {"id": "GL01-82", "cat": "判斷", "item": "供給上限主檢查改可支撐上線 GW（Y4）", "decision": "主檢查：Deploy 毛額年新增 ≤ SIF_CapOnlineGW_Base（X4-K1）；原成本等值比較保留作第二口徑（X4-K2）。只檢查、不截斷", "date": "2026-11-05", "quote": QA + "；" + WO3 + " Y4", "status": "預設、可撤回"},
        {"id": "GL01-83", "cat": "判斷", "item": "W1 殘差法不套到每 GW 成本", "decision": "v0.2.1 待判斷 C1（是否把殘差法套到 CapexGW 每 GW 成本）：Y3 改讀逐買方份額後已不需要，殘差法在對帳點也已停用；每 GW 成本口徑維持 In S5 與市場 $ 占比。汰換權重與 C2–C4 排 v0.4", "date": "2026-11-05", "quote": QA + "；" + WO3 + " 不做", "status": "預設、可撤回"},
        {"id": "GL01-84", "cat": "判斷", "item": "④ 覆蓋缺口兩讀法並列、不入基準（Z2）", "decision": "Compare H1：④（七家以外買方未入）原值 1.84／4.81／8.28 與實績下限讀法 0.06／3.03／7.36（(a) 七家多花改 10-Q 實績外推下限 0.06〔0–0.92〕）兩欄並列；另列扣 Oracle 重疊 0.77 讀法（4.04／2.26）；每項寫證據等級與升級觀察點；CoreWeave 項標『未取得』（不是 0），Z1 證據到後補。④ 不入基準；證據比例分母用實績下限讀法基準", "date": "2026-11-14", "quote": QA31 + "；" + WO31 + " Z2", "status": "預設、可撤回"},
        {"id": "GL01-85", "cat": "判斷", "item": "Compare 依協調規則 v1.1 逐年列協調狀態（Z3）", "decision": "Compare H3：狀態（甲／乙／丙）只看證據比例，門檻 coord_thr 50%（首次判定；67% 對照）；Siliconomics 證據比例暫讀 In sil_ev（AI半導體 橋接表 scov），Siliconomics 下一版自量後改讀其快照；覆蓋未補齊（coord_cov_done＝0，v0.3.2 前）時，丙與 Wattonomics 有證據的乙標『對帳中』、基準維持現值。H4 並列（＋④＋W2）調整後比值兩讀法：工作單『W1＋W2』依 Siliconomics r4_bridge p5 讀為 ④＋W2（待判斷）。SIL_In 讀 Siliconomics v0.18", "date": "2026-11-14", "quote": QA31 + "；" + WO31 + " Z3；docs/plan/三層基準協調規則.md v1.1 C3、C6", "status": "預設、可撤回"},
        {"id": "GL01-86", "cat": "判斷", "item": "證據比例改規則 v1.1 口徑（Z4）", "decision": "新名稱 WIF_Evidence_<2026–2030>＝MIN(1,（站點證據年新增 SiteOnly ＋ 七家實績支撐超出該家站點證據的部分）÷（主路徑年新增＋④ 實績下限讀法基準＋W2））。七家實績支撐：付款年比例＝ev_actyr 之前 1、當年 Q1–Q3 實績（In act26_<p>，與 Y9 同口徑）÷ 曆年路徑資本支出、之後 0，× 甲2 付款年 GW，經 lag_on、inv_on 轉上線年（同主路徑）。去重：逐家取站點證據與資本支出實績的較大者（chat 端 2026-11-14 定案：工作單字面相加會把同一批 GW 算兩次，不符規則「證據比例」的意思；字面讀法只列對照）。CoreWeave、Nebius 用 Z1 已核對 Q1–Q3 實績（z1_act_on＝1；CoreWeave 採現金口徑 23.558，公司口徑 Q1 未核對不入）；Microsoft、Oracle 以季度實績對齊曆年（Oracle 差 1 個月）。2030 ④、W2 延續 2029（gap_carry30＝1；chat 端 11-14 同意）。2027 證據比例接近 50% 門檻：於 NVIDIA FY27Q3（11-19）後與 2026Q4 財報季結束（2027-02 底）重判，套緩衝區。舊 WIF_Coverage_* 保留不改義", "date": "2026-11-14", "quote": QA31 + "；" + WO31 + " Z4；規則 v1.1 C3 分母與已知限制；chat 端 11-14 核對後指示（去重定案）", "status": "已定（chat 端，去重）"},
        {"id": "GL01-87", "cat": "判斷", "item": "NVIDIA 對帳每 GW 營收改區間、指引只作參照（W-3）", "decision": "Compare F (5) 改稱每 IT GW NVIDIA 營收（R7 營收口徑，Siliconomics v0.18 決策 S44），VR200 低 19.67／基準 26.13／高 29.30；2027 欄（FY2027 共識 × FY2028 指引年增）只作參照列，(8) 判定與 (13) 校準後比值標『參照（不判定）』，不作校準目標；2026 實績校準（λ）保留", "date": "2026-11-14", "quote": QA31 + "；" + WO31 + " Z3（W-3）", "status": "預設、可撤回"},
        {"id": "GL01-88", "cat": "工程", "item": "五家資本支出與 Siliconomics 顆數並排（W-4）", "decision": "Compare H5：Microsoft、Alphabet、Amazon、Meta、Oracle 的曆年資本支出、AI 資本支出、甲2 付款年 GW，與 Siliconomics 逐買方 NVIDIA 金額份額（至 2027）、自研加速器顆數（TPU、Trainium；Maia、MTIA 只有『其他 ASIC』合計）、S33 係數與原始顆數讀數並排；只並列", "date": "2026-11-14", "quote": WO31 + " Z3（W-4）", "status": "執行"},
        {"id": "GL01-89", "cat": "查核", "item": "五家個股模型 2028–29 資本支出推法（Z5）", "decision": "查 import_gap_models.py 現行指向的個股模型（Y9 取數版的 dist 檔已不在 repo，淺層 clone 取不到歷史，改查同家現行版）：Microsoft＝在役 AI MW 每年新增 pace（反解使 FY2027 資本支出＝公司指引下限）逐年延續 × 每 MW 成本；Alphabet＝pace（反解使 FY2026＝指引中點 200）2027–28 延續、2029 起收斂到 g × 期初 MW；Amazon＝對外 MW 每年新增 pace_A 3,733（公司『2027 年底容量為 2025 年兩倍』與 MS 推估，Interested-party）延續；Meta＝FY2027 由資本支出指引反解 MW，FY2028＝FY2027 × a28（Assumed 1.0，0.8–1.2），2029 起收斂；Oracle＝已連網 MW＝MIN（已簽站點容量 cap_A 8,778 MW，前期＋pace 3,333），FY2028 起觸頂。五家都不是『只向共識收斂』，In Y9 標記不改；四家為指引反解後的步調延續、Meta 2028 為 Assumed 倍數，皆非 C3 證據（2027 起實績＝0 與此一致）", "date": "2026-11-14", "quote": WO31 + " Z5", "status": "查核結果"},
        {"id": "GL01-90", "cat": "工程", "item": "SIL_In 改讀 Siliconomics v0.18（Z6、Z3）", "decision": "SIL_In 隨 siliconomics/data/CURRENT_SNAPSHOT 讀 v0.18：*_Base（DeployGW、AIITCapex、UnitsCoef）、Cap（CapGW、CapHead、CoWoSUtil、HBMUtil、CapOnlineGW）、R7 每 GW NVIDIA 營收（營收口徑）、逐買方份額。另仍讀平台顆數 SIF_UnitsPlat_*、每顆 IT capex SIF_it_*、SIF_vr26、SIF_nv_content、SIF_ITCapexPerGW：只用於比例與單價（世代組合、非 NVIDIA 占比），係數同乘不影響比例；改讀會改變基準 GW，本版不做（待判斷）。2028–29 診斷與 W-2 原檔未入 repo，待 Andy 電腦上線後由 chat 端放", "date": "2026-11-14", "quote": WO31 + " Z6", "status": "執行"},
        {"id": "GL01-91", "cat": "判斷", "item": "財報季證據（Z1）", "decision": "證據 evidence_raw/Z1_earnings_20261114.md（58 列）經未參與代理核對（Z1_earnings_20261114_verify.md：屬實 51、小誤 1〔A1-13 IREN 資本支出 5,146 → 5,226 已更正〕、部分子項無法核對 6、錯誤 0）。入基準：IREN Childress Horizon 2–4 延至 2027-01（公司自揭，Microsoft 要求網路設計變更），寫入 T2 cp_neo_iren M＝1；延遲量是 3 × 50 MW，不是 0.3 GW 計畫規模（r2 擴為 H2–4 150 MW 並扣 mw_neo 2026，見 GL01-92）。只追蹤：Nebius 新澤西剩餘批次延至 2Q27、共置站點部分延至 1H27（量未揭露，不新增 T2 列）；Microsoft 第三方容量移至 FY27H2（EQ#5，二手一致）；CoreWeave 無延遲。證據比例：z1_act_on＝1（CoreWeave 現金 23.558、Nebius 現金 15.431）；A2-11、B5、B8、B12、B13–B14 未核對子項不入分子", "date": "2026-11-14", "quote": WO31 + " Z1；chat 端 11-14 核對後指示", "status": "已核對、已入"},
        {"id": "GL01-92", "cat": "判斷", "item": "IREN 延遲不得增加總量（v0.3.1 r2）", "decision": "r1 只在 T2 cp_neo_iren（H3–4 100 MW）寫 M＝1，但 neo 2026 年底是 In mw_neo 輸入（A.md 2026E 1.3 GW，含 IREN 0.3 目標＝Horizon 1–4），Players 以輸入為準，延遲的 100 MW 沒有從 2026 移出、反而在 2027 再加一次（年底 +0.1 GW）。r2：已確認延遲只移動時點、不增加總量——mw_neo 2026 由 1,300 改 1,150（扣 Horizon 2–4 共 3 × 50 MW IT）；T2 cp_neo_iren 擴為 H2–4（150 MW IT，M＝1，2027-01 上線）；T1 al_neo_msft 2026 由 0.2 改 0.05（2026 年底只有 H1）。原值逐字保留在各列說明欄。驗收：2027 年起年底 GW 與 v0.3 相差 < 0.001", "date": "2026-11-14", "quote": "chat 端 11-14 決定（依據：已確認延遲只能移動時點，不能增加總量）；Andy 10:53 授權判斷照預設", "status": "已定（chat 端）"},
        {"id": "GL01-93", "cat": "判斷", "item": "W-1 七家以外買方路徑：三條線與基準取法（X1、X7）", "decision": "新雲（其他新雲，不含 CoreWeave、Nebius：兩家留在甲2 資本支出路徑，只作容量交叉檢核）與主權的主路徑改由 In T2 納入列推得（取代 mw_neo 2026 輸入 1,150 與 HUMAIN 等目標列）；OEM（Dell、HPE、Supermicro、Lenovo）AI 伺服器營收與在手訂單只作交叉檢核（Compare I 節線 3，不入基準）。入基準：實績與已簽約（等級 1、2）、已確認站點（等級 3，只撐到上線年）；計畫、目標、MOU、指引、媒體標題只入 Sens（Compare I 節 Sens(a)）。2028–29：只有實績與已簽約撐住的部分入基準，其餘 [Assumed]＋區間。證據來源 evidence_raw/20261114_W1/（68 列；未參與代理核對：屬實 40、小誤 12、錯誤 0、無法核對 16，逐列『可入基準／只入 Sens』以核對檔為準，小誤用更正值）", "date": "2026-11-14", "quote": QA32 + "；" + WO32 + " X1、X7", "status": "預設、可撤回"},
        {"id": "GL01-94", "cat": "判斷", "item": "W-1 與七家去重（X2）", "decision": "先扣已公開的對七家合約（納入＝0：IREN→Microsoft H1–H4 200 MW、Nscale→Microsoft Sines 200／Texas 240／Narvik 230、Applied Digital PF2 200／Delta Forge 2 210〔未具名 investment-grade hyperscaler 視為七家〕、Cipher→AWS 300、Stargate UAE 200〔使用者 OpenAI〕、Cerebras 750〔OpenAI〕；改回 1 即還原）。其餘未揭露客戶部分基準取 50%（In w1_und，區間 0–100%）：IREN『Leading Frontier AI Lab』0.3 GW×50%＝150 MW（2027）、Hut 8 Beacon Point 352×50%＝176 MW（2028）、Crusoe（見 GL01-95）。Assumed 部分入主路徑但不算證據（Compare H2 自證據比例分子 1 扣除）。Checks E-W1（參數與 T2 MW 一致）、E-W2（基準內無七家使用者列）", "date": "2026-11-14", "quote": QA32 + "；" + WO32 + " X2", "status": "預設、可撤回"},
        {"id": "GL01-95", "cat": "判斷", "item": "Crusoe 口徑換算與去重（補充 1、X5）", "decision": "Crusoe 6 GW gross 已簽約、1 GW gross 運轉（原文明寫 gross，W1#32）：以 Galaxy 0.66（526 MW IT ÷ 800 MW，W1#30）換 IT＝3,960 MW；Abilene 為 OpenAI 站點全額扣除（824）；其餘依 X2 扣已公開七家合約（Microsoft Abilene 鄰近 672、Google Goodnight 618；共扣 2,114），其餘 1,846 MW 未揭露客戶 × 50%＝923 MW；分期 2027–2029 各 1/3 為 [Assumed]（來源未分年）。已運轉的 1 GW gross（0.66 IT）幾乎全是 Abilene，2026 增量 0。0.66 為單一公司比例（Analogy）", "date": "2026-11-14", "quote": QA32 + "；補充 1、X5", "status": "預設、可撤回"},
        {"id": "GL01-96", "cat": "判斷", "item": "Anthropic 經 Fluidstack 租用算七家以外（X3、X4、補充 5）", "decision": "TeraWulf（Kentucky 401 MW IT＝cp_neo_twf1／twf2；Lake Mariner 168）、Cipher Barber Lake 207、Hut 8 River Bend 245 MW IT 算 Anthropic（七家以外），營運者列在 neo；T1 al_neo_ant 2027 由 0.2 改 0.575 GW。Google 擔保只是信用支持（TeraWulf 專案融資尚未完成）。出租方與承租方同一批 MW 只算一次：Applied Digital PF1 400 MW、Galaxy Helios 526 MW 租給 CoreWeave 者以最終使用者（CoreWeave，甲2 路徑）計，不入 neo。T1 al_neo_msft 2026–2027 改 0（X2 去重）", "date": "2026-11-14", "quote": QA32 + "；" + WO32 + " X3、X4；補充 5", "status": "預設、可撤回"},
        {"id": "GL01-97", "cat": "判斷", "item": "主權線：只有已簽約站點入基準（X1(2)、補充 2、4）", "decision": "Stargate UAE 使用者為 OpenAI（七家）→ 全額扣除、不入主權（尚未上線：Epoch 2026-07 0 MW，200 MW 預估 2026-12）；Reliance 120 MW（公司 2026 年底指引、尚未投運）、KDDI 48 MW（只有媒體標題）只入 Sens；HUMAIN（framework agreement／目標）、南韓、EU Gigafactory、Together×HUMAIN 皆計畫 → Sens。Mistral／MGX 法國 96 MW（2028-03，I 段確認的公司公告站點，使用者非七家）維持納入＝1（等級 3），是否算『已簽約』待 Andy 判斷。主權基準 2026–2027 為 0、2028 起 0.096 GW；主權的一般成長在『其他』玩家（隨市場）", "date": "2026-11-14", "quote": QA32 + "；" + WO32 + " X1(2)；補充 2、4", "status": "預設、可撤回"},
        {"id": "GL01-98", "cat": "判斷", "item": "取代 ④ 的 (b3)、(b4)；W2 不動（X7）", "decision": "④ 的 (b3) 主權 AI、(b4) 其他新雲與 Anthropic 夥伴低／基準／高由 0／0.65／2.71、0／0.8／2 改 0／0／0（已入主路徑，原值逐字保留在 In 說明欄）；④ 合計 實績下限讀法基準 3.03→1.58、原值讀法 4.81→3.36；證據比例分母隨之變動。W2（2029 年增歸零的揭露，Assumed 0–1.95）維持：新路徑 2029 只有 Crusoe 分期，站點與已簽約仍在 2029 年結束。『NVIDIA 稱約占一半』查無直接引語（W1#67），只作參照列（Compare I 節線 3 說明）。Siliconomics baseline_bridge In cov4 需同步（該檔在 siliconomics/，本代理不寫）", "date": "2026-11-14", "quote": QA32 + "；" + WO32 + " X7；補充 6", "status": "預設、可撤回"},
        {"id": "GL01-99", "cat": "判斷", "item": "覆蓋視為補齊、協調狀態重算（補充 7）", "decision": "coord_cov_done 0→1（規則 v1.1：覆蓋視為補齊）：逐年協調標示不再標『對帳中（待覆蓋補齊）』，改為『乙（Wattonomics 有證據）：Wattonomics 為準』或『丙：上游約束（Wattonomics 換算值）』。基準的實際改動在 Siliconomics 下一次升版（C6）。首次判定門檻 50%；2028 證據比例 0.530 離緩衝區進入線 55% 還差 0.02，第二次判定起可能由乙退為丙", "date": "2026-11-14", "quote": QA32 + "；補充 7；規則 v1.1 C3、C6", "status": "預設、可撤回"},
        {"id": "GL01-100", "cat": "工程", "item": "2026 年底 neo 由輸入改為推得（X7 工程）", "decision": "In mw_neo 2026（1,150，v0.3.1 r2 前 1,300；A.md 其他新雲最佳估計 Assumed）清空，改由 2025 年底存量 500 ＋ T2 納入列（2026＝cp_w1_lmar26 TeraWulf Lake Mariner 102 MW 已產生收入）推得＝602 MW；2024、2025 存量不動。cp_w1_lmar26 取 102 MW 全額為 2026 增量（上限）：2025 年底存量可能已含 CB-1–3，增量未揭露。T2 新增 cp_w1_*／cp_w1u_*／cp_w1s_*／cp_w1d_*（來源 SRC_GL_349（v0.3.5 由 346 改號））；既有 cpx_neo_hut8 由 B#35（未抽查、不入）改為 W1#31 核對屬實、納入 1、上線 2028-06 [Assumed]", "date": "2026-11-14", "quote": WO32 + " X7", "status": "執行"},
        {"id": "GL01-101", "cat": "判斷", "item": "X6：七家以外每條線 Assumed 點值入基準＋區間（r1 第 1 項）", "decision": "新雲、主權 2027–2029（2030 依 gap_carry30）每年基準年新增＝MAX（有證據撐住的年增量 E, 原 ④ Assumed 年增：主權 g4_b3＝0.65〔0–2.71〕、新雲 g4_b4＝0.80〔0–2.00〕）；E＝T2 納入列年新增 − X2 未揭露客戶 × w1_und 列；證據比 Assumed 大時用證據；證據部分（含已入基準的 Anthropic 夥伴 TeraWulf、Hut 8 等）先算，Assumed 只補差額（不與 b4 重複）。補差額寫入 Players 年底 GW（Compare I 節 X6 列）；Assumed 部分入基準、不入證據比例分子、留在分母（④ 合計移除 b3、b4 避免分母重複）；低＝只有證據、高＝原區間高。2026 不補（g4_y0＝2027）。v0.3.2 首版把 g4_b3、g4_b4 歸 0（『主權基準＝0』）與規則 v1.1『覆蓋缺口不得當需求不足』衝突，r1 撤回", "date": "2026-11-14", "quote": "chat 端 r1（Andy 11:26『沒有證據時先靠該層非證據的估計，證據到哪就到哪』；規則 v1.1）", "status": "已定（chat 端）"},
        {"id": "GL01-102", "cat": "判斷", "item": "mw_neo 2025 年底 500 MW 與 Lake Mariner 重複查核（r1 第 3 項）", "decision": "TeraWulf Q4／FY2025 新聞稿（2026-02-26）：『39 critical IT MW HPC capacity online』（CB1 16 MW、CB2A 已運轉）＝2025 年底已運轉量，已含在 mw_neo 2025（其他新雲合計，含 TeraWulf）→ cp_w1_lmar26 由 102 改 63 MW（2026 增量＝102 − 39；原值保留於 T2 說明欄），與 2026 年清空 mw_neo 2026 的理由一致（2026 年底＝2025 存量＋2026 增量）。假設：A.md 的 500 含 TeraWulf 已運轉量 [Assumed]", "date": "2026-11-14", "quote": "chat 端 r1 第 3 項", "status": "已定（chat 端）"},
        {"id": "GL01-103", "cat": "判斷", "item": "Mistral 96 MW 移 Sens（r1 第 4 項）", "decision": "cpx_sov_mis 為 v0.1.2 起既有站點列（S#153、S#154：Bpifrance 新聞稿『2028 初營運 96 MW、可擴至 200 MW』，屬實＝公司公告）；沒有已簽約客戶合約或這 96 MW 的融資文件（Mistral 自建自用；2026-03 的 8.3 億美元債務融資對應約 44 MW、巴黎近郊首期，未入 T2）→ 納入 1→0，進 Compare I 節 Sens(a)。主權 E＝0", "date": "2026-11-14", "quote": "chat 端 r1 第 4 項", "status": "已定（chat 端）"},
        {"id": "GL01-104", "cat": "判斷", "item": "CoreWeave 2026 年底至少 1.7 GW（r1 第 5 項）", "decision": "CoreWeave 2026Q3 在役 >1.7 GW（IT；CFO critical IT load；已獨立核對）高於資本支出路徑 2026 年底 1.498 → 新增 In w1_crwv_q3（1,700 MW，Verified），CapexGW crwv 2026 年新增＝MAX（資本支出路徑, 本值 − 2025 年底）；2027 年起沿用路徑年新增（年底整體 +0.2 GW）。Compare I2 節列 CoreWeave、Nebius 容量交叉檢核；Nebius Q3 未揭露在役 MW → 不調整。X2：CoreWeave、Nebius 不在 neo，各自是玩家（營運者計一次）；對 OpenAI、Meta、Microsoft 合約占比列示量級，不自買方扣（理由與待判斷見 Compare I2 節）", "date": "2026-11-14", "quote": "chat 端 r1 第 5 項", "status": "已定（chat 端）；去重理由待判斷"},
        {"id": "GL01-105", "cat": "判斷", "item": "Lake Mariner、Barber Lake、Abernathy 原文核對（r1 第 6 項）", "decision": "（1）Lake Mariner：TeraWulf Q4／FY2025 新聞稿 CB3 42、CB4 168（原預計 2026Q3 通電）、CB5 168（2026Q4）MW；Fluidstack 租約 380 MW。cp_neo_lmar 168＝CB-5（等級 2）保留；新增 cp_w1_lmar_cb4 168 MW（2027-01 [Assumed]，Q3 新聞稿仍列建設中）。（2）Barber Lake：Cipher 新聞稿 168 MW 關鍵 IT（最多 244 MW gross）、10 年約 3B、Fluidstack、預計 2026-09 交付；原文沒有 39 MW → cp_neo_barber 207→168，39 MW 另有 Cipher 2025-11-20 新聞稿（additional 39 MW critical IT、2027-01 交付、Fluidstack）→ r2 新列 cp_w1s_barber39 納入（X3 Anthropic）。（3）Abernathy：TeraWulf 新聞稿（2025-10-28）168 MW 關鍵 IT、25 年約 9.5B、2026 下半年交付、Fluidstack 合資；X3 算 Anthropic（七家以外）→ 新列 cp_w1_abern 168 MW（2026-12）入基準", "date": "2026-11-14", "quote": "chat 端 r1 第 6 項", "status": "已定（chat 端）；時點待判斷"},
        {"id": "GL01-106", "cat": "判斷", "item": "協調緩衝區寫進公式（r1 第 7 項）", "decision": "Compare H3 新增 In 輸入：prev_ev_w_／prev_ev_s_（上次判定〔v0.3.1〕該層該年是否有證據；Wattonomics 1／0／1／0／0、Siliconomics 0／0／0／0／0）、coord_enter 55%、coord_buf_on。本次有證據＝上次有 → ≥ 45%（coord_thr 低）仍有；上次無 → ≥ 55% 才有。狀態甲乙丙由兩層旗標推得。coord_buf_on＝0 回首次判定 50%", "date": "2026-11-14", "quote": "chat 端 r1 第 7 項；規則 v1.1 C3", "status": "已定（chat 端）"},
        {"id": "GL01-107", "cat": "判斷", "item": "r2：Compare I2 節補建、Barber Lake 39 MW 納入、W2 不計分母、主權 2026 Assumed、Siliconomics 證據比例改參照", "decision": "（1）Compare I2 節（CoreWeave、Nebius 容量交叉檢核與 X2 去重可見性）補建：r1 程式誤刪該節，8 個 xc_ 輸入名稱無公式引用，r2 補回並由 I2 節公式引用。（2）cp_w1s_barber39：Cipher 2025-11-20 新聞稿原文（additional 39 MW critical IT、56 MW gross、Fluidstack、約 830M、2027-01 交付）→ 納入 1、2027-01、X3 算 Anthropic。（3）W2（w2gap 各 1.12）自證據比例分母移除（In w2_in_den＝0；改 1 還原）：2029–2030 X6 已補新雲、主權 Assumed 年增，再加 W2 重複；W2 本就未入主路徑基準，無重複入基準。（4）主權 2026：規則 C0 第 7 點不得歸零 → 以 KDDI 堺 48 MW（已營運，僅媒體標題）＋Reliance 120 MW（年底投運指引）＝0.168 GW Assumed 點值入基準、區間 0–0.168、不入證據分子、進分母（Compare I 節 x6s 列，由 T2 cp_w1s_kddi、cp_w1s_reliance 的 MW 連結）。（5）Compare 協調狀態列的 Siliconomics 證據比例（sil_ev_*）已過時，改標『參照；Siliconomics 權威狀態見其 Coord 頁（規則 v1.3 待定）』，數值不追；上游不讀下游", "date": "2026-11-14", "quote": "chat 端 r2（獨立核對 r1：7 項符合、2 項不符）", "status": "已定（chat 端）"},
        {"id": "GL01-108", "cat": "判斷", "item": "xai 2025 年底上線 GW 改讀公司揭露 0.8（對帳單 20261115 SpaceX／xAI）", "decision": "In mw_xai 2025（J113）空白 → 800 MW（SpaceX 424B4 Nameplate Compute Draw 2025-12-31；Interested-party：公司自訂 KPI、法定文件揭露的期末值；口徑 IT〔GPU × all-in 功耗，不含設施負載〕；SRC_GL_346）；C113 未說明 → IT（數值不變：Players 只對『設施』換算）。Players 已知值優先序 Y1 輸入 > Y0 晶片換算，xai 2025 年底 0.5698（Epoch chip_xai 308 MW × k_chip2it 1.85，旗標 5）→ 0.8（旗標 1）；低／高列不再用 k 區間（0.5082／0.64064 → 0.8）。chip_xai 308 MW 保留作對照。理由：三層基準協調規則 C0 第 3 點與 C5（個股有實績、層沒有 → 層下次升版吸收）；兩側皆 IT，口徑差無法解釋（需 k＝2.60 > Epoch 設施係數 2.5）；殘差歸於範圍（Epoch 308 MW 可能未含 Colossus II 已安裝 GPU）或 Epoch 資料時點。2024 年底公司揭露 0.3 GW 本版不入（xai 2025 仍為第一個已知年、新納入存量，不計年新增；避免改動 2025 年新增口徑），列待辦", "date": "2026-11-15", "quote": "對帳單 20261115（R 線開立；Andy 11-15 08:46 授權盡早處理）", "status": "已定（chat 端；待未參與代理核對）"},
        {"id": "GL01-109", "cat": "工程", "item": "新雲三家 In Y9 改讀新版個股模型 Thesis／CF 頁（v0.3.4）", "decision": "tools/import_gap_models.py 的 crwv、nbis、wyfi 設定原讀「各期收支」頁，CoreWeave v5.0、Nebius v0.6、WhiteFiber v0.4 起已無此頁（20261115 對帳單結案後排入）。改讀：資本支出（gcapai、gcap）＝Thesis 情境 B「資本支出合計（公司口徑；Q4 起模型）」（Nebius、CoreWeave 第 66 列，WhiteFiber 第 70 列；FY2026＝9M 實績＋Q4 模型）；營業現金流（gocf）＝CF 情境 B 第 47 列「營運現金流」（舊為營運缺口＋CapEx＋JV＋overlay 組合）；期初現金（gcash）：新版模型無 2025-12-31 期初現金列（模型無此列；CF 第 51 列為 2026-09-30，與其他 8 家口徑不同、且 Gap 頁 2026 需求為全年），沿用 v0.3.3 值（舊版模型 2025-12-31），2026-09-30 值只列說明作對照（判斷題，預設不改）；非 AI、買回＋股利：模型無此列。年份範圍同舊設定 FY2026–2030。兩頁各自核對情境 B 區塊標題與表頭（extra），不符即停。build.py --refresh-y9-only crwv,nbis,wyfi；其他 8 家 Y9 不動（Meta、Oracle 現行模型列位已變、Anthropic 覆寫路徑已不存在，另案）。依三層基準協調規則 C5 屬既有設計（層讀 S1 個股資本支出路徑），不是因對帳單改值", "date": "2026-11-15", "quote": "R 線對帳單兩張結案（2026-11-15）排入 v0.3.4 (a)", "status": "執行"},
        {"id": "GL01-110", "cat": "判斷", "item": "Gap 主讀法改付款年實際花費（①；選項 B）", "decision": "七家與 xAI 2026 起 Gap AI 資本支出＝CapexGW 曆年（付款年）AI 資本支出金額（組成 1、2 的廠房提前款在 B 年記 0，不重複）；2024–2025 與 WhiteFiber、OpenAI、Anthropic＝GW 推算（2024–2025 次年、後年廠房提前款按付款年 GW）。並列欄：選項 A 付款年 GW × 每 GW（a0–a2、ai_a；CapexAIPayGW）與上線年回推（o0–o2、ai_on；CapexAIOnline）；AddGWPay。初版採 A，Checks 顯示只補回報告差額 75%／49%／10%（CapexGW 的 GW 換算用前兩年廠房款、Gap 又前瞻加廠房），主控決定改 B（落實 Andy 同意的原意：需要端反映付款年實際花費）；G-K12 核對七家＋xAI（主讀法 − 上線年）＝（付款年資本支出 − 上線年）。市場其餘參考列改為市場上線年推算 − 11 家上線年並列。B 年七家非 AI＝CapexGW 曆年資本支出 − AI（AI＋非 AI＝公司合計；Checks G-K13）。AddGW（上線年）名稱不變", "date": "2026-11-15", "quote": "Andy 2026-11-15 19:15「合并并发布。照预设」（報告 docs/verify/20261115_v0.3.4_Gap回推低估與Microsoft檢查.md §6 判斷題照預設）", "status": "執行"},
        {"id": "GL01-111", "cat": "判斷", "item": "OpenAI、Anthropic 營業現金流不加回自有資本支出（②）", "decision": "import_gap_models.py：gocf_oai＝F06、gocf_ant＝F07（舊：加回 Cost 頁自有資本支出／F03）。Gap 對兩家 AI 資本支出為 0（容量由 SPV／出租方擁有），加回會使缺口少算自有資本支出；缺口＝−自由現金流。Anthropic F03 2026–2030 皆 0", "date": "2026-11-15", "quote": "Andy 2026-11-15 19:15「合并并发布。照预设」（報告 docs/verify/20261115_v0.3.4_Gap回推低估與Microsoft檢查.md §6 判斷題照預設）", "status": "執行"},
        {"id": "GL01-112", "cat": "工程", "item": "CoreWeave、Nebius、WhiteFiber 2025-12-31 期初現金觀測（③）", "decision": "F_funding.csv 新增 F#276–278（公司 Q4／FY2025 財報新聞稿資產負債表）：CoreWeave 3.161（現金 3.127＋有價證券 0.034）、Nebius 3.6781、WhiteFiber 0.1144；Gap cash_obs 自動優先採用（CoreWeave、Nebius）；WhiteFiber 不在 Funding 玩家表，仍讀 In gcash_wyfi（同值）", "date": "2026-11-15", "quote": "Andy 2026-11-15 19:15「合并并发布。照预设」（報告 docs/verify/20261115_v0.3.4_Gap回推低估與Microsoft檢查.md §6 判斷題照預設）", "status": "執行"},
        {"id": "GL01-113", "cat": "判斷", "item": "X2 去重：Nscale→Microsoft 記在出租方、IREN 維持不納入（④）", "decision": "Microsoft 10-Q 未列出租方、未揭露 neocloud 合約分類；財務長原話只說第三方容量交付延遲。IREN：The Information（2026-11-04，未具名消息，經 cloudnews.tech 2026-11-08 轉述）指 Microsoft 當季資本支出缺口與 IREN 延遲有關；配合『融資租賃起租時才計入資本支出』的會計規則（該文作者解釋），推論 IREN 合約可能是 Microsoft 融資租賃、已在甲2 路徑內 → 維持納入 0（推論，未經公司證實）。Nscale Texas 240（2026-12，自 2026Q3 分期）、Narvik 230（2027-12）、Sines 增量 200（2027-09）：無直接證據 → 納入 0→1，記在出租方 neo；同一會計處理可能也適用於 Nscale（一致性風險）。Sens(b) 移除三列；Checks E-W2 排除三列", "date": "2026-11-15", "quote": "Andy 2026-11-15 19:15「合并并发布。照预设」", "status": "執行"},
        {"id": "GL01-114", "cat": "判斷", "item": "Microsoft 列承租玩家（⑤）", "decision": "LEASEP 加 msft；lease_msft 基準 0（推不出可信值）、高 1.0 只入 Sens；finl_msft 0.721（0.443–0.844；10-Q／10-K 租賃附註）。CapexGW 新敏感度列 s_leasehi（承租比例高、融資租賃占比低）", "date": "2026-11-15", "quote": "Andy 2026-11-15 19:15「合并并发布。照预设」（報告 docs/verify/20261115_v0.3.4_Gap回推低估與Microsoft檢查.md §6 判斷題照預設）", "status": "執行"},
        {"id": "GL01-115", "cat": "工程", "item": "11 家 In Y9 全部重取（⑥）", "decision": "import_gap_models.py：Meta v0.2.1 CF 情境 B 移到第 53 列（OCF 61、AI 62、非 AI 63、合計 64、股利 67–68、回購 76、現金 E73）；Oracle v0.5.2 表頭第 17 列、情境 B 第 55 列（OCF 62、AI 63、非 AI 64、合計 65、股利 67、現金 D70）；MODEL_OVERRIDE 清空（Anthropic 讀 models_extract 的 v0_2_2）；build.py --refresh-y9", "date": "2026-11-15", "quote": "Andy 2026-11-15 19:15「合并并发布。照预设」（報告 docs/verify/20261115_v0.3.4_Gap回推低估與Microsoft檢查.md §6 判斷題照預設）", "status": "執行"},
        {"id": "GL01-116", "cat": "判斷", "item": "CoreWeave 2026 資本支出維持應計（⑦）", "decision": "GW 路徑與 Gap 維持公司口徑（應計）37.736；Gap 頁加備忘列「現金口徑差額」＝37.736 − 30.644（In capcash26_crwv，CF!D48）＝7.09，不進缺口", "date": "2026-11-15", "quote": "Andy 2026-11-15 19:15「合并并发布。照预设」（報告 docs/verify/20261115_v0.3.4_Gap回推低估與Microsoft檢查.md §6 判斷題照預設）", "status": "執行"},
    ]
    # ---- v0.3.6（檢核清單 A 節修補；Andy 2026-11-16 22:22「我同意你的建议，然后去把它解决」）----
    QA36 = "Andy 2026-11-16 22:22「我同意你的建议，然后去把它解决」（檢核清單 A 節）"
    decisions += [
        {"id": "GL01-117", "cat": "工程", "item": "上游換讀：Siliconomics v0.19、Tokenomics v22.0", "decision": "SIL_In 改讀 siliconomics/data/CURRENT_SNAPSHOT（v0.19；不再以 --sil-snapshot 固定 v0.18）；TK_In 改讀 wattonomics/data/tokenomics_snapshot_v22.0.json（Tokenomics main 79f6b30，tools/tokenomics/import_tokenomics.py；本庫讀的 23 個名稱與 v21.10 逐值相同）。Siliconomics v0.19 只改 2029 年 *_Base（DeployGW 51.12→42.70 等），本庫只用於 Compare／Checks 並列，既有 WIF_ 名稱 0 變動、基準 GW 不變", "date": "2026-11-16", "quote": QA36, "status": "執行"},
        {"id": "GL01-118", "cat": "判斷", "item": "NVIDIA 對帳點 2025 實績年依 C0 判讀（Checks N-K0）", "decision": "新增 Checks N-K0：已公布實績年份（2025）隱含 ÷ 實績超出 ±tolband 為 WARN（不是 INFO），說明欄寫「依協調規則 v1.4.3 C0：實績年份帶外須開對帳單」；2026 對帳點以曆年計、含 Q3 指引與 Q4 假設，Q1–Q2 純實績無法分開，不列入。Compare F (8) 說明改為「2025 為實績年，依 C0 判讀；水準受非 NVIDIA 占比口徑影響，已開對帳單（Drive 02-AI供應鏈/對帳/）」。基準不因此改值（只並列、不校準）", "date": "2026-11-16", "quote": QA36, "status": "執行"},
        {"id": "GL01-119", "cat": "判斷", "item": "證據比例給區間 WIF_Evidence_Lo／Hi", "decision": "Compare H2 新增兩列、Interface J 節新增 WIF_Evidence_Lo_<yyyy>、WIF_Evidence_Hi_<yyyy>（2026–2030）：低＝只計站點證據（SiteOnly 分子 1 − W-1 假設部分；不計七家已公布資本支出實績支撐），基準＝現行 WIF_Evidence（逐家取站點與實績較大者），高＝工作單字面讀法（站點＋七家實績支撐全額相加、不去重），上限 1；三者同分母。Checks E-K2：低 ≤ 基準 ≤ 高（ERROR）", "date": "2026-11-16", "quote": QA36, "status": "預設、可撤回"},
        {"id": "GL01-120", "cat": "判斷", "item": "Compare H3 改為參考；Siliconomics 權威狀態改讀 baseline_status.json", "decision": "依協調規則 v1.4.3，逐年協調狀態的唯一權威是 Siliconomics siliconomics/data/baseline_status.json。H3 新增第一列「Siliconomics 權威狀態」＝In S14 sil_bs_lab_<y>（建置時由 json years.<年>.status／label 寫入，Derived，SRC_GL_351）；csil 改讀 In S14 sil_bs_ev_<y>（json siliconomics.evidence_share 低／基準／高），取代過時的 In sil_ev_*（0.44／0／0／0／0，標停用）；cpw、cps、cfw、cfs、cst、cst67、clead、ctag 改標「Wattonomics 側自評（參考，不作判定）」，cst 取消關鍵輸出底色。Wattonomics 不以自身公式判定逐年狀態", "date": "2026-11-16", "quote": QA36 + "；docs/plan/三層基準協調規則.md v1.4.3", "status": "執行"},
        {"id": "GL01-121", "cat": "工程", "item": "Sources 小項", "decision": "（1）SRC_GL_349 重複：Sources 頁第 46 列（campus_v0.3.2_add.json 種子來源）與第 74 列（v0.3.5 改號說明列）同 ID 同路徑，刪第 46 列；（2）SRC_GL_317／319／320 改指現行 WhiteFiber v0.4.2、OpenAI v0_6_6、Anthropic v0_2_3：import_gap_models.py --only oai,ant,wyfi 重取，In Y9 值與 v0.3.5 種子逐值相同（只換檔名與 commit），以 --refresh-y9-only oai,ant,wyfi 寫入；（3）SRC_GL_070（mw_wyfi、nnv_wyfi、fye_wyfi）原寫 whitefiber/company.json（已移 legacy_v02/），改指 whitefiber/legacy_v02/company.json（數值的實際出處）；現行 v0.4.2 In mw_ye26／mwB_27 為 14.5／35 MW（mw_wyfi 14.574／16.548），本版不改值，列下版待辦", "date": "2026-11-16", "quote": QA36, "status": "執行"},
        {"id": "GL01-122", "cat": "工程", "item": "「AI 投資地圖」改稱「AI 算力地圖」", "decision": "wattonomics/ 內中文顯示文字改「AI 算力地圖」（英文 AI Compute Investment Map、repo 路徑 markets/invest_map 與網址不變）；歷史敘述（explorer/README.md 規劃列）保留原名加註一次", "date": "2026-11-16", "quote": "Andy 2026-11-16 22:06（AI 投資地圖改稱 AI 算力地圖）", "status": "執行"},
    ]
    # ---- v0.3.7（第二波拆 #650 PR 甲：只含 C4a；草稿 PR、待 Andy 確認；C4b 另案 v0.3.8）----
    QB37 = "工作單 20261118 三層對帳 watt PR 乙 C4a（第二波由 #650 拆出為 PR 甲；PR 草稿、未合併；待 Andy 確認）"
    decisions += [
        {"id": "GL01-123", "cat": "判斷", "item": "C4a：2028–29 證據比例區間改走分母 ④ 軸 [Assumed]", "decision": "2027 區間來自分子計法（低＝只計站點；高＝站點＋七家實績全額；基準＝逐家取大者）。2028–29 七家實績支撐 evact＝0，分子軸塌縮（低＝基準＝高＝51.8%、20.8%），故該法不適用。改為只在 2028–29 以分母 ④ 實績下限讀法的低／高（H1 G、I 欄：0.06／5.91 GW）當區間端點：低＝基準分子 ÷（主路徑＋④ 高＋W2）、高＝字面讀法分子 ÷（主路徑＋④ 低＋W2）。[Assumed]：端點依據只有 H1 ④ 兩讀法自身的低／高，沒有外部觀察。2026–27、2030 不動；基準 WIF_Evidence 不動", "date": "2026-11-18", "quote": QB37, "status": "預設、可撤回（待 Andy 判斷）"},
    ]
    # ---- v0.3.8（上游換讀 Siliconomics v0.22；Andy 2026-11-19 15:04）----
    QB38 = "Andy 2026-11-19 13:43「其他照預設。」（全程整理第 2 節 D2：Wattonomics 升版改讀 Siliconomics v0.21，先出影響分析再合併）；影響分析 docs/reports/20261118_三層對帳/watt-v038-impact/；Andy 2026-11-19 15:04「按預設繼續進行。」"
    decisions += [
        {"id": "GL01-124", "cat": "工程", "item": "上游換讀：Siliconomics v0.22（原釘 v0.19）", "decision": "SIL_In 改讀 siliconomics/data/CURRENT_SNAPSHOT（v0.22；不再以 --sil-snapshot 固定 v0.19）。Siliconomics v0.21 把 2027 年 NVIDIA 顆數改為自建估計、每 GW NVIDIA 內容（SIF_NVContentGW_*）改 NVIDIA 認列營收口徑；v0.22 只是讀回本版換算值後 2028、2029 年基準依連續法變動，本庫讀的名稱對 v0.21 與 v0.22 算出的 WIF_ 逐值相同。本版沒有改任何 In 頁輸入與公式；既有 WIF_ 名稱 510 個改值、0 個新增或刪除：年新增 IT GW 2027 25.50→25.68、2028 29.31→29.47（世代組合與每 GW 成本比例隨 Siliconomics 顆數組合變動，其餘年份不變）；證據比例 2027 0.472→0.469、2028 0.518→0.515（2028 低值 0.4542→0.4522）；NVIDIA 資料中心營收對帳點（隱含 ÷ 實績或指引）2025 0.826→1.017、2026 0.939→0.998、2027 0.645→0.834，Checks N-K0 由 WARN 轉 OK（原因是每 GW 內容口徑校準，不是本庫 GW 被驗證）；Gap 逐年缺口變動 0.01% 以內。原定佔用 v0.3.8 的 C4b（xAI 前一年存量，草稿 PR #658）改排 v0.3.9", "date": "2026-11-19", "quote": QB38, "status": "執行"},
    ]
    # ---- v0.4.0（2029、2030 年新增 GW 下修；Andy 2026-12-16 選「改基準點值」）----
    decisions += [
        {"id": "GL01-127", "cat": "判斷", "item": "2029、2030 年主路徑年新增 IT GW 扣「政治與融資折減」（2028 年不動、2031–32 年不動）",
         "decision": "In S16 新增四個折減比例（Assumed；低／基準／高）：四大雲端 2029＝10%（−5%～20%）、2030＝5%（−10%～15%）；靠融資的買方（Oracle、OpenAI、xAI、CoreWeave、Nebius、WhiteFiber、其他新雲、主權、Anthropic）2029＝15%（0～40%）、2030＝15%（0～40%）。CapexGW 逐家：主路徑年新增＝折減前 − 折減前 × 比例（只作用 2029、2030 年）；中國與「其他」（企業、學研）不折減。Deploy：2029 年經主路徑調整進市場；2030 年＝未折減鏈（前年年底 × g）− 折減合計；g 與 2031–32 年走未折減鏈，數值不變。SiteOnly（只有站點證據）不折減。Gap 頁付款年資本支出金額仍讀個股模型，不隨 GW 折減（已知限制：2029–30 年資金需要未同步下修；只有融資租賃本金加回隨上線 GW 小幅下降，缺口相關名稱變動在 0.1 US$B 以內）。證據比例與覆蓋率 2029、2030 年上升只因分母變小，不是有新證據。區間輸出：Deploy 頁尾與 WIF_MktGW_AddPolLo／AddPolHi（折減取高／取低時的年新增）。",
         "date": "2026-12-16", "quote": "Andy 2026-12-16 決定卡選「改基準點值」：「2028 年維持 29.5，2029 年改約 26.5、2030 年改約 28 GW，並標明區間；下游個股 2029 年營收會跟著降。」",
         "status": "折減幅度為 Assumed，區間寬；2029、2030 年站點證據比例只有約兩成，其餘靠資本支出年增 10% 外推。待追蹤：德州議會會期（至 2027-05-31）、ERCOT 併網新時程、每季動工、大廠 2027-01 資本支出指引、新雲債券殖利率；任一明顯轉向即重估。對帳單與報告見 SRC_GL_353"},
    ]
    # ---- v0.4.1（Oracle 個股模型 v0.6.1 寫回值換新；機械同步）----
    decisions += [
        {"id": "GL01-128", "cat": "工程", "item": "In Y9 Oracle 六列改讀 Oracle 個股模型 v0.6.1（原 v0.5.2）",
         "decision": "tools/import_gap_models.py --only orcl（MODEL_OVERRIDE 指 oracle/dist/20261219_Oracle個股模型_v0.6.1.xlsx；列位與 v0.5.2 相同，期初現金標籤改 Q2 末）→ builder/seed/gap_models_v0.4.1.json；寫入 data/inputs/in.csv 的 gocf_orcl、gcapai_orcl、gnai_orcl、gcap_orcl、gbb_orcl、gcash_orcl（標記 Derived 不變，說明加「Oracle v0.6.1 寫回」）。其餘 In 輸入與公式不變；Siliconomics 固定讀 v0.22（與 v0.4.0 相同，單層改值）",
         "date": "2026-12-19", "quote": "Oracle v0.6.1（FY27 Q2 滾入）報告：Coord F1 反向讀取核對 0.863，寫回值過期", "status": "執行（上游值換新，不是判斷類）"},
    ]
    # ---- v0.4.2（Oracle 個股模型 v0.7.0 寫回值換新；機械同步）----
    decisions += [
        {"id": "GL01-129", "cat": "工程", "item": "In Y9 Oracle 五列改讀 Oracle 個股模型 v0.7.0（原 v0.6.1）",
         "decision": "tools/import_gap_models.py --only orcl（models_extract.json 已指 oracle/dist/20261225_Oracle個股模型_v0.7.0.xlsx，MODEL_OVERRIDE 清空；列位與 v0.6.1 相同）→ builder/seed/gap_models_v0.4.2.json；寫入 data/inputs/in.csv 的 gocf_orcl、gcapai_orcl、gnai_orcl、gcap_orcl（gbb_orcl、gcash_orcl 重取後同值，只改出處）。變動大的原因在 Oracle 模型：v0.7.0 把客戶自備硬體從 FY2028 起的資本支出扣除、非 AI 資本支出率改用公司自己的數據（資本支出合計 FY2028 86.46→71.55、FY2029 38.07→14.56）。其餘 In 輸入與公式不變；Siliconomics 固定讀 v0.22（與 v0.4.0、v0.4.1 相同，單層改值）",
         "date": "2026-12-25", "quote": "Oracle v0.7.0：Coord 頁反向讀取核對 137.41，寫回值過期", "status": "執行（上游值換新，不是判斷類）"},
    ]
    # ---- v0.5.0（2026-12-26 總檢查：Andy「這五個 nomics……從很底層的 CSV 加計算程式，一直到閱讀頁，都要維持合理跟一致性」）----
    Q50 = "Andy 2026-12-26 21:23「所有的这些设定……重要的这些参数，是不是都是合理的……从很底层的 CSV 加计算程式，一直到这个展现出来的阅读页，都要维持这样一个合理跟一致性」；各項為 Claude 端依上下游串裁定執行的可還原預設，Andy 尚未逐項確認"
    for id_, cat_, item_, dec_ in (
        ("GL01-130", "工程", "In Y9 11 家全部改讀現行個股模型", "import_gap_models.py 全部重取 → builder/seed/gap_models_v0.5.0.json；除 Oracle 外原為 11 月中旬版本。"),
        ("GL01-131", "判斷", "AI 占比改用各公司自己的數字", "七家讀各自模型的 AI ÷ 資本支出合計；沒有拆分的年份沿用該公司下一個有拆分的年份。原來六家借用 85%（Amazon 68%）。"),
        ("GL01-132", "判斷", "Oracle、CoreWeave 主路徑改用個股模型容量路徑", "In Y9 gmw_<p>（財年末 MW，換成曆年底）。理由：市場 GW 不論設備由誰出錢；Oracle 有客戶自備硬體不在資本支出內。2026–2028 年資本支出推得 4.8 GW、個股模型容量 7.4 GW，差 2.6 GW。〔v0.5.1 更正：原寫「客戶自備硬體只能解釋不到一半，其餘尚未拆解」；拆解結果與「公司容量」的實際揭露範圍見 GL01-140。〕資本支出推得的 GW 留作對照（WIF_PlayerGW_AddCapex_<p>_<年>）。最強反證：Epoch 逐站核實的具名站點只有 515 MW、媒體報導 Project Jupiter 已發不可抗力通知（Oracle 稱仍如期），見報告。"),
        ("GL01-133", "判斷", "2030 年新增改由各玩家加總", "原為前年年底 × 收斂中的年增率（Assumed）；七家模型都有 2030 年資本支出，沒有理由用外推。2031–32 仍收斂到 g_lt。"),
        ("GL01-134", "判斷", "折減：前提更正、2030 年四大雲端改 0%、加總開關", "12-16 選定折減時的說法「其餘靠資本支出年增 10% 外推」是錯的：cap_g_ext 設 0 時 2026–2030 年新增完全不變。2029 年折減保留；2030 年四大雲端資本支出推得的新增本來就低於 2029 年，再扣 5% 等於重複，改 0%；靠融資的買方不變。pol_on＝0 可全部關閉；三種做法並列於 WIF_MktGW_Add／AddNoPol／AddPolOld。GL01-127 的理由欄以本列為準。"),
        ("GL01-135", "判斷", "站點輸入更正", "Oracle 已連網 2,543 → 2,885（交付量是 IT 電力，不該除以 1.2）；Oracle 2025 年底 1,203（晶片換算）→ 1,535（公司交付進度）；CoreWeave 2030 年 8,000（公司目標）→ 4,600（已簽約）；Nebius 2026 年底 900（已連接目標）→ 550（模型，Assumed）。"),
        ("GL01-136", "判斷", "中國不再計入證據，另出不含中國的市場 GW", "中國為 Rystad 單一來源總量推估，沒有逐站點證據，自 WIF_Evidence 分子扣除（分母不變）；同時扣除據報導已發不可抗力通知的 Project Jupiter（Oracle 稱仍如期）、CoreWeave 2027 年起由已簽約總量內插的部分，以及七家、SpaceX／xAI、OpenAI 站點量超出其主路徑新增的部分；新增 WIF_MktGW_AddExCN、WIF_MktGW_YEExCN、WIF_Evidence_ExCN。2027 年起中國路徑標 Assumed。"),
        ("GL01-137", "工程", "年底在役淨額與 NVIDIA 對帳點", "新增 WIF_MktGW_YENet（年底累計 − 累計汰換）；NVIDIA CY2026 錨點 375.46 → 393.144（三季實績加第四季指引）、FY2028 指引年增 70% → 75%。Siliconomics 快照 v0.22 → v0.25，只作對照。"),
        ("GL01-138", "工程", "模型商使用算力對照", "Matrix 加列 OpenAI、Anthropic 個股模型供給 GW（年平均）；矩陣只列可指認的站點與合約，其餘留在「未分配」。")):
        decisions.append({"id": id_, "cat": cat_, "item": item_, "decision": dec_, "date": "2026-12-26", "quote": Q50, "status": "預設、可還原"})
    # ---- v0.3.9（C4b：xAI 前一年存量；原草稿 #658 以 v0.3.8 為底重做；草稿 PR、待 Andy 確認）----
    Q51 = "上下游串 2026-12-26 22:49 請本層補列漏算的買方；Oracle 拆解為 Andy 2026-12-26 22:48「請將這個差額給拆解清楚」。GL01-139 為 Claude 端可還原預設，Andy 尚未確認"
    for id_, cat_, item_, dec_ in (
        ("GL01-139", "判斷", "新增買方：Anthropic 直接採購的 TPU", "Broadcom 供貨、由另設公司買下後出租的 TPU，晶片不在雲端業者帳上，v0.5.0 沒有列；機房部分可能有一部分已算在 Alphabet，外部資料分不開。基準年新增 IT GW：2026＝0、2027＝0.97、2028＝0.80、2029–30＝0（模型假設 3.5 GW 在 2028 年底前全部上線，之後沒有查到新合約），低值全為 0，高值 0.21／1.57／2.05／0.9／0.9。算法：Broadcom 累計 1／4／4.5 GW（Interested-party）÷1.2 換成 IT，按付款到上線的時差排到上線年，再扣掉已列在其他新雲的 Anthropic 站點與新雲假設值。沒有站點名稱，不算證據（進證據比例的分母、不進分子）；不帶動「其他」隨市場成長的部分；照靠融資的買方折減。最強反證：Meridian Arc 430 MW 等 Fluidstack 新站點可能就是其中一部分，但本來就沒列入，不重複；Alphabet 的資本支出若已含部分替 Anthropic 蓋的機房，基準會多算，所以低值取 0。"),
        ("GL01-140", "判斷", "Oracle 2026–28 年 7.4 對 4.8 GW 拆解", "7.41 GW 是個股模型的容量路徑，不是公司公布的數字：公司揭露到 2026 年 8 月的約 1.35 GW，加上「上半年交付超過上一財年全年」的說法至少約 1.7 GW，約占四分之一；其餘是模型依公司交付速度與部署計畫推估（每財年 3.4 GW、上限 9.0 GW）。差 2.59 GW 分五項（tools/oracle_gap.py）：租來的廠房成本不由 Oracle 付 +0.44；Oracle 自己的機種組合較便宜 +0.28（0.12–0.50）；FY2028 客戶自備硬體 24.8（十億美元）+0.64；FY2028 設備預付款可能沒有入帳，上限 33.0（十億美元）+1.03；其餘（主要是付款到上線的時點）+0.20（−0.13–0.40）。最大一項是 Oracle 個股模型的可能缺口，由另一串修正。下檔：公司 2026-12-14 法說稱威斯康辛（0.90 GW）仍在爭取最後的許可、新墨西哥（1.75 GW）仍待空污許可與天然氣管線核准；兩站都延到 2028 年以後，7.4 會降到約 4.8 GW。"),
        ("GL01-141", "判斷", "NVIDIA 2027 年差距的說明更正", "v0.5.0 寫「差距大半來自 NVIDIA 占出貨 GW 由 64% 降到 55%」說得太肯定。占比若維持不降，差距會縮到約 6%，但占比沒有獨立證據：本層的逐買方份額取自 Siliconomics（SIF_nvsh），兩層都約 55% 是同一來源，不能互相印證，也不能解釋兩層之間的差距。可能的原因並列四種：占比沒降那麼多、總 GW 偏低、每 GW 內容偏低、公司說法偏樂觀。拆帳見閱讀頁表 2。"),
    ):
        decisions.append({"id": id_, "cat": cat_, "item": item_, "decision": dec_, "date": "2026-12-26", "quote": Q51, "status": "執行（可還原預設）"})
    # ---- v0.5.2（Oracle 個股模型 v0.7.1 寫回值換新；機械同步）----
    decisions += [
        {"id": "GL01-142", "cat": "工程", "item": "In Y9 Oracle 改讀 Oracle 個股模型 v0.7.1（原 v0.7.0）",
         "decision": "tools/import_gap_models.py --only orcl → builder/seed/gap_models_v0.5.2.json。FY2028 資本支出合計 71.55 → 94.90、AI 63.28 → 86.64（十億美元），營業現金流 FY2028 73.82 → 79.84、FY2029–32 各少 1.0–1.2；FY2027 與 FY2029 以後的資本支出、已連網容量不變。原因：舊版假設 FY2028 有 35% 設備款已在 FY2027 付掉，但 FY2027 的資本支出裝不下；新版用設備總帳，漏記約 23（推估，區間 0–48，隨已入帳未連網設備的取值而定）。只影響 Oracle 的資金缺口與由資本支出推得的對照 GW；主路徑用已連網容量，市場 GW 不變。GL01-140 的拆解隨之改為四項，「設備預付款漏記」一項消失。另修 Compare 頁「AI 占比低／高、lag_bldg 低／高」四列：原本把 Oracle、CoreWeave 的資本支出推算也算進差額，但這兩家主路徑用容量，現在排除（只供對照，不影響基準與閱讀頁）。",
         "date": "2026-12-26", "quote": "上下游串 2026-12-26 23:33：Oracle v0.7.1 已併入整合分支，請升 v0.5.2 換寫回值", "status": "執行（上游值換新，不是判斷類）"},
    ]
    # ---- v0.5.3（OpenAI、Anthropic 兩份大合約改基準）----
    decisions += [
        {"id": "GL01-143", "cat": "判斷", "item": "In Y9 OpenAI、Anthropic 改讀新版個股模型（SpaceX 月費、Oracle 交付速度）",
         "decision": "tools/import_gap_models.py --only oai,ant → builder/seed/gap_models_v0.5.3.json。OpenAI v0.6.10：付給 Oracle 的錢與電力照交付速度，2027 年營業現金流 −116.0 → −82.4。Anthropic v0.3.2：付給 SpaceX 的月費 12.5 → 31 億美元，營業現金流 2026–2029 年 10.3／−17.5／−16.3／39.5 → 6.8／−32.4／−29.9／21.3（十億美元）。只影響資金缺口與模型商使用算力對照；市場 GW 不變。",
         "date": "2026-12-28", "quote": "Andy 2026-12-28 決定卡「要不要改兩份大合約的基準，並重建 Nomics？」選「兩份都改」", "status": "執行"},
    ]
    QB39 = "工作單 20261118 三層對帳 watt PR 乙 C4b（原草稿 PR #658，版號原為 v0.3.8）；Andy 2026-11-19 18:11「把这些依序做完」（#658 以新版為底重做成 v0.3.9；Gap 頁修法 Andy 19:16 選定改讀實績、19:29 決定合併）"
    decisions += [
        {"id": "GL01-126", "cat": "判斷", "item": "Gap 頁歷史年（2024–2025）AI 資本支出改讀實績（H1）",
         "decision": "七家 2024–2025 有 CapexGW 曆年 AI 資本支出（公告資本支出 × AI 占比）者，Gap 主讀法改讀該值；xAI 讀 SpaceX 424B4 分部資本支出 AI（In S15 acthist_xai_2024＝5.633、acthist_xai_2025＝12.727；現金口徑）；H1b：xAI 同兩年非 AI 資本支出讀同表 Space＋Connectivity（acthist_nai_xai_2024＝5.530、acthist_nai_xai_2025＝8.010；Andy 2026-11-19 19:29「要补上」），使需要合計與營業現金流同為全公司口徑。無實績的家 × 年（CoreWeave 2024–25、Nebius 2024、Oracle 2024、WhiteFiber）仍為 GW 推算。原主讀法（年新增 GW × 每 GW、廠房提前一到兩年）保留為並列讀法 A。部署 GW、年底 GW、2026 年起各列不變。採現金口徑的理由：本頁以資本支出對營業現金流算缺口；2026 年起 xAI 讀的 SpaceX 模型列也是現金（CF「資本支出：SI（現金）」）。",
         "date": "2026-11-19", "quote": "Andy 2026-11-19 19:16「要去查，而且其他的，就按照你的建议去做」；19:29「要合并，要补上，要开，要另外开一题」", "status": "已核對（未參與代理；報告第 7、8 節）；Andy 19:29 決定合併；理由：GW 推算的歷史年對 xAI 為實績的 3.8 倍／3.0 倍（v0.3.9 補入 2024 年底存量後）：廠房提前付（w1＝w2＝0.5）比「廠房當年付」兩年合計多計 28.4（提前付毛額 38.5，其中替 2026–27 年新增 GW 預付 35.4；扣掉 2024–25 年自身 0.8 GW 的廠房 10.1）；xAI 以既有廠房改建、數月上線。其他家歷史年 GW 推算對 CapexGW 值在 0.44–1.47 倍。 報告 docs/verify/20261119_v0.3.9_build.md §6"},
        {"id": "GL01-125", "cat": "判斷", "item": "C4b：xAI 2024 年底存量 0.3 GW 入 In（新納入存量改為年新增）", "decision": "In mw_xai 2023＝0、2024＝300 MW（SpaceX 424B4 Nameplate Compute Draw：2023＝0、2024＝0.3 GW；mag/extract/docs/2026Q3/text/spacex_424B4.txt；spacex/data/spacex_facts_v02.json seg.si.kpi.gw.fy2024；Interested-party：公司自訂 KPI、法定文件揭露）。xAI 2025 年新增由『新納入存量 0.8（不計年新增）』變為 0.5；2024 年新增 0.3。部署與市場 GW 只動 2024–2025。連帶 Gap 頁 xAI 2024–25 年 AI 資本支出（GW 推算口徑）上升，高於 424B4 揭露的實際值（2024 5.633、2025 12.727）；Gap 歷史年是否改讀實績的修法選項待 Andy，本版照 GW 推算、未自行決定。內容與原草稿 #658（v0.3.8，疊在 v0.3.7、Siliconomics 釘 v0.19）相同，改以 v0.3.8（讀 Siliconomics v0.22）為底", "date": "2026-11-19", "quote": QB39, "status": "草稿（待 Andy）"},
    ]
    for d in decisions:
        if d["id"] == "GL01-21":
            d.update(cat="判斷", decision="承租玩家只算 IT＋自付廠房：Oracle、CoreWeave、Nebius 的甲2 與 Gap 每 GW 成本＝IT＋（1 − 承租比例 ×（1 − 融資租賃占比））× 廠房（GL01-62、GL01-63）；房東出資的廠房（營業租賃部分）改列『出租方』（市場其餘），每 GW 仍只在擁有者計一次。營業現金流不另扣租金（個股模型已扣，Oracle CF!55）；融資租賃本金償還屬籌資活動，不在營業現金流。【2026-11-04 Andy 決定；原為待決『一律 ÷ IF_CapexTotal』】",
                     date="2026-11-04", quote=Q0806, status="已定（Andy）")
        elif d["id"] == "GL01-12":
            d.update(decision=d["decision"] + "。【2026-11-04 v0.2】D1／D2 參數已刪除（GL01-67）", status="部分撤回（2026-11-04）")
        elif d["id"] in ("GL01-42", "GL01-43"):
            d.update(decision=d["decision"] + "。【2026-11-04 v0.2】停用情境已刪（GL01-67）；另新增無情境字樣別名 WIF_MktGW_<YE|Avg|Add>_<yyyy>", status="已改（2026-11-04）")
        elif d["id"] == "GL01-07":
            d.update(decision=d["decision"] + "。【2026-11-04 v0.2】SiteOnly 2030–32 改直接加總站點證據（K4 乙，GL01-68）；需求 B、C 已刪", status="已改（2026-11-04）")
        elif d["id"] == "GL01-38":
            d.update(decision=d["decision"] + "。【2026-11-04 v0.2】只剩基準，r 恆＝1", status="已改（2026-11-04）")
    for d in decisions:
        if d["id"] == "GL01-08":
            d.update(decision=d["decision"] + "。【2026-11-02 部分撤回】甲2 的『IT 付款年＝上線年』撤回，改以 lag_on、inv_on 平移到上線年（GL01-45）；C1 頁仍按上線年入帳", status="部分撤回（2026-11-02）")
        elif d["id"] == "GL01-19":
            # v0.1.9 F1（核對意見 D1）：刪去「最早年之前取最早值」，改寫為 v0.1.8 實際規則
            d["decision"] = d["decision"].replace("缺值：最早年之前取最早值；", "缺值：缺 t−2 用 t−1、兩者皆缺用 t，不往前回填〔2026-11-02 v0.1.9 改寫，與 v0.1.8 公式一致〕；")
            assert "最早年之前取最早值" not in d["decision"]
            d.update(decision=d["decision"] +"。【2026-11-02 改】主路徑 2026 起七家一律甲2 上線年（含 Meta、CoreWeave 2027），讀 In Y9（GL01-46、GL01-45）", status="已改（2026-11-02）")
        elif d["id"] == "GL01-23":
            d.update(decision=d["decision"] + "。【2026-11-02 撤回】不再跳過：t−1、t−2 資本支出缺值時，缺 t−2 用 t−1，兩者皆缺用當年；CapexGW 標『代入』（R4 r1：跳過整年的偏差遠大於代入誤差）", status="撤回（2026-11-02）")
    r = 4; DEC_ROW = {}
    for d in decisions:
        DEC_ROW[d["id"]] = r
        for j, k in enumerate(("id", "cat", "item", "decision", "date", "quote", "status"), 1):
            c = DC.cell(r, j, d.get(k)); c.alignment = WRAP
        if "預設" in str(d.get("status")):
            for j in range(1, 8): DC.cell(r, j).fill = PEND
        r += 1
    for col, w in zip("ABCDEFG", (9, 8, 24, 80, 12, 34, 14)):
        DC.column_dimensions[col].width = w
    EV["A1"] = "DB_Evidence — 證據登錄（wattonomics/evidence_raw/*.csv 經 chat 端複核後整理入本頁；含不採納者）"
    EV["A2"] = ("由 tools/import_evidence.py 自 evidence_raw 產生；C 段判定以 C_review.md 為準。只有『屬實』與『小誤（已更正）』可入 In；"
                "『錯誤』『無法核對』『未抽查』只列於此（T2 納入＝0 或只作說明）。對應鍵＝In 頁說明欄引用本列的鍵")
    hdr(EV, 3, ["ID", "玩家／範圍", "主張（摘要）", "值", "口徑", "as_of", "標記（原檔）", "C 段判定", "C 段說明／更正", "對應 In 鍵", "採用", "網址"])
    import re as _re
    notes = {k: str(IN.cell(rr, 7).value or "") + " " + str(IN.cell(rr, 2).value or "") for k, rr in INROW.items()}
    ev = json.load(open(EVID, encoding="utf-8")) if os.path.exists(EVID) else []
    r = 4
    for e in ev:
        pat = _re.compile(_re.escape(e["id"]) + r"(?!\d)")
        used = [k for k, nt in notes.items() if pat.search(nt)]
        inc = [k for k in used if not (INKIND.get(k) == 4 and str(IN.cell(INROW[k], 14).value) != "1")]
        vals = (e["id"], e["player"], e["claim"], e["value"], e["basis"], e["as_of"], e["tag"], e["verdict"], e["cnote"], "、".join(used),
                ("採用" if inc else "引用（未入值）") if used else "—", e["url"])
        for j, v in enumerate(vals, 1):
            EV.cell(r, j, v)
        if e["verdict"] in ("錯誤", "無法核對"):
            for j in range(1, 13): EV.cell(r, j).fill = PEND
        if inc and e["verdict"] in ("錯誤", "無法核對", "未抽查"):
            EV.cell(r, 11, "引用（見 In 說明：值另有 repo 來源，或為更正／排除註記）")
        r += 1
    # v0.1.9（工作單 20261102 F7）：AI半導體 11-02 送件（交流 已處理/20261102_AI半導體-to-算力收支_回執_R4歸因與2027證據送件.md 第 3 節）
    for vals in (("N#1", "NVIDIA", "FY27 Q2 法說（2026-08-26）CFO：FY2028（約 CY2027）營收預期年增約 70%（供給受限下的預估）；以 FY2027 共識 396–410 × 1.7 × 資料中心占比 92.5% → CY2027 資料中心約 6,200–6,450 億美元",
                  "+70%（FY2028）；約 620–645 $B（資料中心 CY2027，Derived）", "—", "2026-08-26", "Interested-party（公司指引）", "只作對帳點，不入基準",
                  "chat 端 11-02 回執第 2 節：Wattonomics 不以此校準；原文（法說逐字稿）待人工複核（nvidia/README.md：二手摘要）", "nv_fy28_g、nv_fy27_tot、nv_dc_sh", "對帳點（Compare F）", "SRC_GL_333"),):
        for j, v in enumerate(vals, 1):
            EV.cell(r, j, v)
        r += 1
    EV_LAST = r - 1
    for col, w in zip("ABCDEFGHIJKL", (7, 18, 50, 16, 9, 11, 22, 12, 40, 24, 14, 40)):
        EV.column_dimensions[col].width = w
    SR["A1"] = "Sources — 來源 ID（In 頁 F 欄）"
    hdr(SR, 3, ["來源 ID", "路徑", "說明"])
    r = 4
    SRC_FIX = {   # v0.3.6 小項：舊路徑改指 repo 內實際檔案
        "SRC_GL_070": ("whitefiber/legacy_v02/company.json（scenarios.mwPath、calendar、fleet；v0.3.6 前記為 whitefiber/company.json，該檔已移 legacy_v02/）",
                       "WhiteFiber 舊版（v0.2）個股模型 company.json：In mw_wyfi 2025–2027（5.5／14.574／16.548 MW）、nnv_wyfi、fye_wyfi 取自此檔。現行個股模型 whitefiber/dist/20261115_WhiteFiber個股模型_v0.4.2.xlsx In 頁 mw_ye25／mw_ye26／mwB_27 為 5.5／14.5／35 MW（2026 −0.074、2027 +18.45 MW），本版未改值（基準 GW 不動；列下版待辦）"),
    }
    for s in seed["sources"]:
        if s["id"] == "SRC_GL_349": continue   # v0.3.6 小項：campus_v0.3.2_add.json 的 SRC_GL_349 與下方 v0.3.5 改號說明列重複，只留下方一列
        pth_, dsc_ = SRC_FIX.get(s["id"], (s["path"], s["desc"]))
        SR.cell(r, 1, s["id"]); SR.cell(r, 2, pth_); SR.cell(r, 3, dsc_); r += 1
    for p in GP:   # v0.1.7 Gap 頁個股模型（In Y9）
        g = GSEED["players"].get(p, {})
        SR.cell(r, 1, GSRC[p]); SR.cell(r, 2, g.get("file", ""))
        SR.cell(r, 3, f"{GPN[p]} 個股模型（main commit {g.get('commit', '')}；{g.get('family', '')}；基準情境）— Gap 頁 In Y9 取數（tools/import_gap_models.py，逐家人工確認列位）"); r += 1
    SR.cell(r, 1, "SRC_GL_330"); SR.cell(r, 2, "wattonomics/docs/verify/20261031_R4_Wattonomics側歸因_r1.md；wattonomics/docs/workorders/20261102_Wattonomics_v0.1.8_基準化與上游更新.md")
    SR.cell(r, 3, "R4 對帳 Wattonomics 側歸因 r1（d2 上線延遲與庫存、d5 其他隨市場）與 v0.1.8 工作單（E6、E9）"); r += 1
    for sid, path_, desc in (   # v0.1.9（工作單 20261102 F4、F7）
            ("SRC_GL_331", "siliconomics/docs/reports/r4_bridge/20261031_R4對帳橋接_Siliconomics側_r1.xlsx（Bridge b8、In nvc_gb_tk）；siliconomics/data/siliconomics_snapshot_v0.11.json（SIF_nv_content）",
             "Siliconomics 側 R4 橋接 r1：推得淨新增上線 IT GW 與 NVIDIA 每 GW 內容推導（nvc_gb_tk＝TK IF_GPUsPerGW GB300 × nv_content）"),
            ("SRC_GL_332", "nvidia/build_nvidia.py（Q 頁，8-K 季報）；nvidia/README.md（FY2027 錨點：Q1、Q2 實績＋Q3 指引中點＋Q4 假設）",
             "NVIDIA 資料中心營收 CY2025（FY26 四季實績）與 CY2026 錨點 375.46"),
            ("SRC_GL_335", "wattonomics/docs/verify/20261104_Oracle園區與資本支出差異診斷.md（第六節 Andy 11-04 08:06 決定）；wattonomics/evidence_raw/E_oracle_20261104.md（E#5、E#10）；chat 端 11-04 V1b 追加（FY27Q1 融資／營業租賃負債 9.185／34.621）",
             "v0.2 V1、V1b：Oracle 承租比例、融資租賃占比、租期（Interested-party／Derived／Assumed）"),
            ("SRC_GL_336", "coreweave/company.json（leases.facts.share、finLeaseLiab、opLeaseLiab、defaults.sites）；nebius/company.json（同上）；datacenterdynamics.com『CoreWeave surpasses 1GW…self-builds』；convergedigest.com『Nebius targets 4 GW』",
             "v0.2 V1、V1b：CoreWeave、Nebius 承租比例與融資租賃占比（個股模型；網路查證為 Interested-party 轉述）"),
            ("SRC_GL_338", "wattonomics/docs/verify/20261103_2027時差來源診斷.md（營收口徑每 IT GW NVIDIA 內容 VR200 26.13、GB300 24.88；2026 校準）",
             "v0.2 V4：NVIDIA 對帳點方法修正（付款年 GW、逐家非 NVIDIA 占比、中國 0、2026 校準、所需內容成長）"),
            ("SRC_GL_339", "wattonomics/docs/workorders/20261104_Wattonomics_v0.2.md（V7：壽命 6 年〔TK 折舊年限〕，Assumed 5–7）", "v0.2 V7：汰換年限"),
            ("SRC_GL_340", "wattonomics/docs/verify/20261103_2027時差來源診斷.md（橋接表 A 組 (a)、(b1)–(b4) 全市場 GW 欄；立場推導低／基準／高）", "v0.3.1 Z2：④ 覆蓋缺口原值與各項"),
            ("SRC_GL_341", "算力收支 W-2（2026-11-05，未入 repo）；結果記於 siliconomics/tools/baseline_bridge.py In cov4（0.06／3.03／7.36）", "v0.3.1 Z2：④ 實績下限讀法（七家多花 10-Q 實績外推下限 0.06，0–0.92）"),
            ("SRC_GL_342", "七家 2026 Q1–Q3 已公布資本支出：FundRaw F#240（Alphabet）、F#248（Amazon）、F#94（Meta）、F#148（CoreWeave H1）、F#162（Nebius H1）；microsoft/data/microsoft_facts_20261008.json capexFL.fy26q3／q4＋F#231；oracle/data/oracle_facts_20261007.json cf.capex.fy26q3／q4／fy27q1", "v0.3.1 Z4：證據比例的七家實績部分"),
            ("SRC_GL_343", "docs/plan/三層基準協調規則.md v1.1（C3 證據定義、分母、門檻、緩衝區、已知限制）；siliconomics/tools/baseline_bridge.py In（thr、cov_done、scov）", "v0.3.1 Z3、Z4：協調狀態與證據比例口徑"),
            ("SRC_GL_345", "wattonomics/evidence_raw/Z1_earnings_20261114.md（查證代理 2026-11-14；IREN Q1 FY27、CoreWeave 2026Q3、Nebius 2026Q3、Microsoft 第三方容量、七家資本支出實績；待未參與代理核對）", "v0.3.1 Z1：財報季證據（待核對）"),
            ("SRC_GL_344", "算力收支 11-05 回執第 2 節（W2；Siliconomics baseline_bridge In cov2）", "v0.3.1 Z3：W2 新雲、主權站點清單結束後年增歸零"),
            ("SRC_GL_346", "mag/extract/docs/2026Q3/spacex_424B4.pdf（text/spacex_424B4.txt）：Summary 分部營運資料表 AI 段「Nameplate compute draw (in gigawatts)」2025-12-31＝0.8；MD&A Key Business Metrics 定義（GPU 安裝數 × 各自 all-in 功耗，不含冷卻、配電損失、照明、保全與設施負載）；spacex/data/spacex_facts_v02.json seg.si.kpi.gw.fy2025；對帳單 Drive 02-AI供應鏈/對帳/20261115_對帳單_SpaceX_xAI2025年底算力實績對Wattonomics.md",
             "v0.3.3：SpaceX（含 xAI）424B4 名目算力 2025 年底 0.8 GW（IT 口徑；Interested-party：公司自訂 KPI、法定文件揭露的期末值）。mw_xai 2026 年底目標 >2 GW 仍為 B#46（SRC_GL_201）"),
            ("SRC_GL_347", "Microsoft Form 10-Q（2026-09-30；sec.gov/Archives/edgar/data/0000789019/000119312526436133/msft-20260930.htm）Note 12 Leases（本代理經 WebFetch 讀 sec.gov 原文：FY27Q1 新增使用權資產、2026-09-30 租賃負債、未起租）；FY2026 各季新增使用權資產取自 fourweekmba 轉述 10-Q（二手、未核原文）；Microsoft FY27Q1 法說（2026-10-28；財務長：some third-party capacity deliveries we expected in Q1 were delayed）",
             "v0.3.5 ⑤：Microsoft 租賃附註（新增使用權資產 營業 6.523／融資 5.192〔FY27Q1，原文〕、4.555／24.608〔FY2026，二手〕；負債 營業 27.477、融資 70.973〔原文〕；未起租 364.6〔原文〕）。④：10-Q 未列出租方、未揭露 neocloud 合約的會計分類"),
            ("SRC_GL_348", "IREN 對 Microsoft：The Block 2026-08-17（Horizon 1 50 MW 交付）；cloudnews.tech 2026-11-08（轉述 The Information 2026-11-04 未具名消息：Microsoft 當季資本支出比計畫少約 50 億、與 IREN Childress 延遲有關；『融資租賃起租時才入資本支出』為該文作者解釋，非財務長原話）；Microsoft FY27Q1 法說財務長原話只有第三方容量交付延遲",
             "v0.3.5 ④：IREN 為 Microsoft 融資租賃是推論（未經公司證實）；報告 docs/verify/20261115_v0.3.5_build.md §4"),
            ("SRC_GL_349", "wattonomics/evidence_raw/20261114_W1/W1_evidence.md／W1_evidence.csv（查證代理 2026-11-14，68 列）；W1_verify.md（未參與代理獨立核對：屬實 40、小誤 12、錯誤 0、無法核對 16）",
             "v0.3.2 W-1 證據（v0.3.5 由 SRC_GL_346 改號：原與 v0.3.3 SpaceX 424B4 撞號）"),
            ("SRC_GL_350", "Nscale 對 Microsoft：Nscale 新聞稿 2025-10-15（約 20 萬顆 GB300；Texas 約 104,000 顆、約 240 MW 園區、自 2026Q3 分期；Sines〔Start Campus〕約 12,600 顆、自 2026Q1；Loughton 自 2027Q1）；Nscale 新聞稿 2026-04-14（Narvik 230 MW 園區、2027 交付；W1#38）；AI Weekly 2026-11-05（Microsoft 退出 Loughton、放棄一項可使 Texas 容量合約加倍以上的選擇權）",
             "v0.3.5 ④：Nscale→Microsoft 記在出租方。Sines 合約（2026Q1 起、約 12,600 顆）與模型所取 Epoch 2027-09 增量 200 MW（Analogy，J#28）是不同來源，分開記"),
            ("SRC_GL_354", "Broadcom 8-K（2026-04-06）；Broadcom 2026-03 財報會議（經轉載頁）；融資載具 350 億美元（2026-06）與 630 億美元（2026-10-26）的公開報導；Epoch AI 資料中心清單",
             "v0.5.1：Anthropic 直接採購 TPU（In S19）。逐字稿原文未能直接開啟，1 GW 與 3 GW 兩個數字來自轉載；晶片不是 Google 的資產（Alphabet 只提供擔保）"),
            ("SRC_GL_353", "wattonomics/docs/reports/20261216_新增GW是否下修_2028至2030年_v1.0.html（研究報告；外部來源 S1–S31 列於報告末）；對帳單另存專案 Drive（不公開）",
             "v0.4.0：2029、2030 年政治與融資折減比例的出處。方向有證據（2026-11 期中選舉後各州暫停與併網審查、ERCOT 2026-12-10 稽核、Cleanview 每季動工、Bloomberg Intelligence 下修新雲支出、CoreWeave 債券殖利率）；幅度無實證基礎（Assumed），只給區間"),
            ("SRC_GL_352", "mag/extract/docs/2026Q3/spacex_424B4.pdf（text/spacex_424B4.txt）：MD&A 分部資本支出表 AI 2023／2024／2025＝463／5,633／12,727 US$M；合計 4,415／11,163／20,737＝現金流量表 PP&E 購置（S-1/A No.2 F-9，sec.gov/Archives/edgar/data/1181412/000162828026040364；經 WebFetch 摘要讀取，未逐字核對）",
             "v0.3.9 H1：xAI 歷史年 AI 資本支出實績（現金口徑；Verified：法定文件）。年底已入帳未付款 PP&E（全公司）505／2,481／7,088，不在本口徑內"),
            ("SRC_GL_351", f"{BS_DESC}；years.<年>.label／status、years.<年>.siliconomics.evidence_share",
             "v0.3.6：逐年協調狀態的唯一權威（docs/plan/三層基準協調規則.md v1.4.3）；In S14 sil_bs_lab_*、sil_bs_ev_* 由建置程式自 json 寫入（Derived），Compare H3 第一列讀之"),
            ("SRC_GL_334", "markets/chip_bridge/dist/20261027_晶片內容橋接表_v0.2.2.xlsx（Bridge 第 7、44 列）",
             "AI半導體 晶片內容橋接表 v0.2.2：NVIDIA 合計 ÷ IT capex × IT capex＝每 IT GW NVIDIA 內容（GB300 20.85、VR200 23.47／21.85）；只作備忘（獨立核對 R2）"),
            ("SRC_GL_333", "交流 已處理/20261102_AI半導體-to-算力收支_回執_R4歸因與2027證據送件.md 第 3 節；siliconomics/docs/reports/r4_bridge/20261102_R4對帳橋接_Siliconomics側_r2.md「2027 年新證據」",
             "AI半導體 11-02 證據送件：NVIDIA FY27 Q2 法說（2026-08-26）CFO 指引 FY2028 營收年增約 70%；FY2027 共識 3,960–4,100 億美元；資料中心占比 92.5%（Interested-party；只作對帳點）")):
        SR.cell(r, 1, sid); SR.cell(r, 2, path_); SR.cell(r, 3, desc); r += 1
    for col, w in zip("ABC", (14, 70, 80)): SR.column_dimensions[col].width = w
    RQ["A1"] = "Requests — 需要 TK 或 Siliconomics 權威改值或新增名稱的請求（本庫不改其檔案；工作單第 4 節停止條件）"
    hdr(RQ, 3, ["ID", "對象", "請求", "原因", "狀態"])
    reqs = [("R1", "Tokenomics", "確認每 GW 口徑", "已裁定（2026-10-28）：TK Interface 每 GW＝IT 關鍵電力；IF_FacilityGW 第 8 列＝每 IT GW 對應設施電力 1.2（1.1–1.3）；瓦帳主口徑改 IT GW、g_ITtoFac＝1", "已裁定"),
            ("R2", "Siliconomics", "Deploy 頁標籤", "撤回（規劃書 r1：IT 電力標籤正確）", "撤回"),
            ("R3", "Tokenomics", "NonNV 每 GW 顆數與每顆功率的 IF_ 名稱（v0.2 C2）", "規劃書第 5 節", "v0.2"),
            ("R4", "瓦帳 v0.2（C2）", "晶片合約對帳：OpenAI–AMD 6 GW（晶片功耗）、Broadcom 10 GW、NVIDIA Vera Rubin 5 GW；Anthropic–AMD 2 GW、Google／Broadcom TPU 3.5（Anthropic 稱 5）GW", "B_summary 第 0 節第 2 點：晶片合約與機房合約是同一批容量的兩面，不入 C0", "v0.2"),
            ("R5", "Tokenomics", "快照（tokenomics_snapshot）加入 IF_FacilityGW", "v21.7 快照未含；v0.2 起 Wattonomics 自抽 v21.9 快照已含 IF_FacilityGW（具名範圍 Interface!C8:Q8）", "結案（2026-11-04）"),
            ("R6", "Tokenomics", "快照加入年化持有成本（AL_HoldGen 或 IF_HoldGen，世代別）", "v0.1.7 Gap 頁 G1 對照列需要（年化持有成本 × 年平均 GW）；v21.7 快照未含，本版不列數值", "待 TK"),
            ("R7", "AI半導體", "提供權威的「每 IT GW NVIDIA 內容（分世代：H100、GB200、GB300、VR200、Rubin Ultra）」——以 NVIDIA 營收口徑、含 scale-out 中 NVIDIA 份額（可參考 markets/chip_bridge v0.2.2 Bridge 第 44 列與 2027 診斷營收口徑 GB300 24.88、VR200 26.13）",
             "v0.2 收件人由 Tokenomics 改為 AI半導體（工作單 20261104 V4）。Compare F 節 2026 校準係數與所需內容成長：Wattonomics VR200、Rubin Ultra 暫用 GB300 值〔Assumed〕；2027 所需內容成長見 WIF_Recon_NV_ReqGrowth_2027；"
             "另請 AI半導體 決定 R4 比較讀 Deploy 淨額（毛額 − 汰換，v0.2 新列）或毛額", "待 TK")]
    r = 4
    for q in reqs:
        for j, v in enumerate(q, 1): RQ.cell(r, j, v).alignment = WRAP
        r += 1
    for col, w in zip("ABCDE", (6, 14, 60, 70, 14)): RQ.column_dimensions[col].width = w

    # ================= README =================
    lines = [
        (f"瓦帳 {a.version} — 全市場 AI 資料中心 GW 唯一基準事實（{a.date}）", True),
        ("命題：市場總 GW 要與主要玩家 GW 對得上，再與資本支出、GPU／ASIC 顆數、記憶體、電廠與發電機組、電源散熱、AI 算力地圖個股逐環對得上。v0.2 起只給基準（公告時程＋已確認延遲），情境留給下游個股。", False),
        ("驅動 → 推導：In（Epoch 晶片功耗、玩家年底 MW、觀測、園區管線與已確認延遲、世代組合、使用者分配、承租比例）＋ TK_In（每 GW 係數、IF_FacilityGW）＋ SIL_In（顆數、顆數係數）→ Players（玩家 × 年 IT GW）→ Matrix（營運者 × 使用者）→ Pipeline（上線事件；基準時點）→ CapexGW（甲2）→ Deploy（市場 GW、汰換）→ C0／C1／Compare（對帳）→ Interface（WIF_）→ Checks（WGOV_Errors＝0）。", False),
        ("單位（規劃書 r1）：主口徑 IT GW＝TK GW（IT 關鍵電力）；設施電力＝IT × TK IF_FacilityGW（1.2）。公司標設施者 ÷ IF_FacilityGW；口徑未說明者基準取 IT 讀法，Players 另列設施讀法；Epoch 晶片功耗 × k_chip2it。", False),
        ("頁面：README｜In 輸入｜TK_In、SIL_In 鏡像（綠字）｜Players 玩家 × 年｜Matrix 營運者 × 使用者｜Pipeline 園區管線 × 延遲｜Delay 延遲逐站追蹤（v0.1.8）｜Deploy 市場總 GW 需求 × 延遲｜C0 由下而上 vs 第三方｜C1 資本支出對帳｜Compare 與 Siliconomics 成本等值 GW｜Funding、FundRaw 資金來源｜Gap 資金缺口（v0.1.7）｜Facility、SegIn、Spend｜Interface WIF_｜Checks｜Decisions｜DB_Evidence｜Sources｜Requests。", False),
        ("v0.1 範圍：C0、C1、延遲管線（D0–D2）、WIF_ 輸出；C2–C7 自 v0.2 起。第 2 階段：填入 evidence_raw 證據（只用 C 段判屬實或已更正的列；DB_Evidence 頁列全部證據與判定），延遲參數依 B_delay 校準。", False),
        ("第 3 階段：新增 CapexGW 頁（甲2：資本支出推得 GW；MSFT、GOOGL、AMZN、META、ORCL、CRWV、NBIS 2027 起進主路徑）；Interface 另出 _SiteOnly（只有 甲）；WIF_Coverage_<yyyy>。下游取用 2027 年後數值前看覆蓋率。", True),
        ("v0.1.1（改名 Wattonomics／瓦帳）：新增 Funding（玩家 × 年資金來源、循環融資 17 條）、FundRaw（F 段證據＋G 段判定）、Facility（每 IT GW 廠房拆分與市場層、自建發電）、SegIn（AI半導體 次產業比例鏡像）、Spend（年 × 項目市場金額）；C1 加廣義口徑（資本支出＋尚未起租變化）；Interface 增 WIF_Funding_*、WIF_Spend_*、WIF_Facility_*。", True),
        ("v0.1.2：套用 H 段（API 旗標人工複核）更正——證據檔 79 筆、In 輸入 19 格（cp_msft_abl 改 336＋336 MW-IT、xfmr_gva 2.1／2.67／3.15、fac_gen_px 低 0.5），FundRaw F#31、F#199、F#222 改不採用（採購或投資存量，非融資）；"
         "園區候選（S 段 409 列，site_pipeline）經 API 回查與 I 段未參與代理開原文抽查後合併：新增 17 列（計入 13 列）、更正既有 20 列（Fairwater 拆分、Ports Pike 首批 800 MW 至 2031、Humain 1.7 GW 提前到 2027、Milam 308＋445、Jupiter 已知延遲刪除）、3 列改計入（Stargate UAE、Colossus 2、Mistral 96 MW）。Hyperion 5 GW、SoftBank 苫小牧依判斷題預設不入。", True),
        ("v0.1.3：第二輪美國以外園區候選（T 段 345 列，site_pipeline 分區 Batch）經 API 回查與 I2 段未參與代理開原文抽查後合併：新增 10 列（計入 5：Nebius Beit Shemesh、Google Kronstorf、DataVita DV1 擴建、Meta Sturgeon 250＋720 設施）；Humain 兩列加註風險（只有公司目標支持）；主權玩家名稱更新。", True),
        ("v0.1.4：Q3 財報 F#255–257（AWS backlog、Amazon 2027 資本支出未量化指引、Meta 9-30 債務與現金）。", True),
        ("v0.1.5：補 2027 覆蓋率（J 段）：Epoch 站點時間線逐頁、公司與電力公司文件、AI半導體 2026-10-30 送件，經未參與代理開原文複核（30 列可用、1 列無法核對）後合併——新增 T2 27 列（Google Fort Wayne、Cedar Rapids、Storey、Columbus、Lincoln、Goodnight；AWS New Albany、Ridgeland B5、Berwick、Black Pearl DH4；Meta Montgomery、Cheyenne、Bowling Green；Oracle Saline 第 1 棟、Red Oak；Nebius Mäntsälä；Nscale Sines、Lake Mariner；2028：Van Buren、Kozani），改既有 6 列（Shackelford 依 Epoch 時程前移、Saline 1,383→922、Lordstown 納入、Nebius PA 260／Lappeenranta 70 納入）。WIF_Coverage_2027 0.377→0.526；只動 2027 年以後的上線量，2026 年底不變。", True),
        ("v0.1.6：K 段 2028H2–2032 證據（未參與代理複核：屬實 26、小誤 9）——新增 T2 33 列：站點 10 列（Microsoft Pecos 2,000、Catawba 720 IT、Rome 422、Aragón 150；Google Visakhapatnam 1,000；CoreWeave Helios III 132）、電力證據路徑 10 列（納入＝2：NIPSCO–Amazon 確定 1,200、Georgia Power–OpenAI 確定 2,200；只進 WIF_Coverage_Power，不入 Players）、未核准合約 13 列（納入＝0）。新名稱 WIF_Coverage_Power_<yyyy>。2026 年以前 0 變動，2027 年主路徑與 SiteOnly 不變。", True),
        ("v0.1.7：新增 Gap 頁（資金缺口；Andy 2026-10-31 規格）：需要的錢＝新增 IT GW × 每 IT GW 建置成本（TK IF_CapexTotal；IT 與 Spend 同式、廠房與 CapexGW 同式；廠房提前 lag_bldg），每 GW 只在擁有者計一次；"
         "錢從哪來＝11 家全公司營業現金流（個股模型基準情境，不扣買回股利）＋已觀測外部融資（2024–2025）；『整個市場當一間公司』逐情境（原需求 × 延遲情境，已停用）列需要三層（11 家 AI、市場其餘、11 家非 AI）、來源兩層、尚需新融資與累計仍未安排；In 新節 Y9（個股模型基準值）；"
         "Interface 新增 WIF_Gap_*；既有 WIF_ 名稱 0 變動。判斷題 G1–G6 見 Decisions GL01-25 至 GL01-33。", True),
        ("v0.1.8（2026-11-02）：基準化與上游更新——三層只給基準（Andy 11-02 15:58）：基準＝需求 A × 延遲『D0＋已確認延遲』（T2 M 欄），B、C、D1、D2 標〔停用，v0.2 刪〕；"
         "主路徑 2026 起七家一律甲2，改讀 In Y9（個股模型基準；缺年 Y2 代入），付款年經 lag_on、inv_on 轉上線年，t−1、t−2 缺值代入；xAI 2026 起以 SpaceX 模型 AI 資本支出推得；『其他（企業、學研）』2026 起隨市場成長；"
         "Y9 重取（Anthropic v0.1.7 自建＝0）；新頁 Delay（延遲逐站追蹤，WIF_Delay_*）；新名稱 WIF_Gap_Player_<p>_<yyyy>_AddGW、WIF_Gap_Add11_<yyyy>；年新增標『毛額，未扣汰換』。"
         "Decisions GL01-39 至 GL01-54；GL01-08 部分撤回、GL01-19 改、GL01-23 撤回。報告 docs/verify/20261102_v0.1.8_build.md。", True),
        ("v0.1.9（2026-11-02）：NVIDIA 資料中心營收對帳點與小修（工作單 20261102_Wattonomics_v0.1.9_NVIDIA對帳點與小修.md）——Compare 新節 F（2025–2027：上線年 → 出貨年 → NVIDIA 出貨 GW × 每 GW NVIDIA 內容＝隱含營收，對 NVIDIA 實績／指引；另列 Siliconomics R4 橋接 r1 欄（r1 淨額、Wattonomics 毛額）；只並列、不校準）；"
         "In 頁尾新節 S8（NVIDIA 營收與指引、Siliconomics r1 上線值）；SIL_In 加 nv_content；新名稱 WIF_Recon_NV_*（21 名＋備忘 12 名）；Checks N-K1（INFO）；Requests R7（每 IT GW NVIDIA 內容分世代）；"
         "核對意見 D1–D3 修正（GL01-19 文字、匯出說明、Pipeline 停用標題）。基準數值不變（既有 WIF_ 變動 0）。Decisions GL01-55 至 GL01-61。報告 docs/verify/20261102_v0.1.9_build.md。", True),
        ("v0.2（2026-11-04）：承租玩家只算 IT＋對帳點修正＋刪停用情境＋K4 乙＋汰換列（工作單 20261104_Wattonomics_v0.2.md；含 V1b）——V1／V1b Oracle、CoreWeave、Nebius 的甲2 與 Gap 每 GW 成本＝IT＋（1 − 承租 ×（1 − 融資租賃占比））× 廠房，出租方廠房另列、融資租賃為來源③並加回本金（Andy 11-04 08:06、08:21）；"
         "V2 Oracle AI 占比讀個股模型拆分；V3 Oracle 2028 園區分期、Shackelford 依 Epoch 1,400 MW IT；V4 NVIDIA 對帳點改付款年 GW、逐家非 NVIDIA 占比（中國 0）、2026 校準與所需內容成長；V5 需求 B、C 與延遲 D1、D2 全部刪除（新別名 WIF_MktGW_<YE|Avg|Add>_<yyyy>）；"
         "V6 SiteOnly 2030–32 直接加總站點證據；V7 汰換列（壽命 6 年）與淨新增；V8 Tokenomics 快照 v21.9。Decisions GL01-62 至 GL01-70，GL01-21 改為 Andy 決定。報告 docs/verify/20261104_v0.2_build.md。", True),
        ("v0.2.1（2026-11-04）：W1 NVIDIA 對帳點非 NVIDIA 占比改殘差法（$ 占比換 GW 占比；逐家值維持）；W2 新納入存量汰換攤到 6 個年份（移除暫定）；W3 Oracle Port Washington、Saline、Jupiter 改 Epoch IT 容量（902／988／1,750）；W4 Anthropic 取數 v0.1.8；W5 TK 快照已是 v21.9。基準 GW 不變。Decisions GL01-71 至 GL01-74。報告 docs/verify/20261104_v0.2.1_build.md。", True),
        ("v0.2.2（2026-11-04）：X1 Siliconomics 改讀 v0.13 基準名稱 *_Base；X2 Deploy 不再乘 Siliconomics 顆數係數（原 A＝1）；X3 Compare F3 改讀 Siliconomics 出貨年；X4 Compare G 節供給上限與 Checks X4-K1。基準 GW 不變。Decisions GL01-75 至 GL01-78。報告 docs/verify/20261104_v0.2.2_build.md。", True),
        ("v0.3（2026-11-05）：Y1 Siliconomics v0.13.1、Tokenomics v21.10；Y2 NVIDIA 內容改讀 R7 分世代值；Y3 非 NVIDIA 占比改讀逐買方 NVIDIA 份額（金額換 GW）；Y4 供給上限主檢查改可支撐上線 GW；基準 GW 不變。Decisions GL01-79 至 GL01-83。報告 docs/verify/20261105_v0.3_build.md。", True),
        ("v0.3.2（2026-11-14）：W-1 七家以外買方路徑（工作單 20261114_Wattonomics_v0.3.2.md）——新雲（其他新雲，不含 CoreWeave、Nebius）與主權的主路徑改由 In T2 納入列推得，取代 mw_neo 2026 輸入與 HUMAIN 等目標列；先扣已公開對七家合約（納入＝0）、未揭露客戶 × 50%（w1_und，0–100%）；Anthropic 經 Fluidstack 租用算七家以外；Crusoe gross × 0.66 換 IT；OEM 只作交叉檢核；④ 的 (b3)(b4) 移入主路徑（r1 X6：Assumed 點值補差額，基準＝MAX（證據, Assumed））；證據比例分子扣 Assumed 部分；coord_cov_done＝1；r1：CoreWeave 2026 年底至少 1.7 GW、Mistral 移 Sens、Lake Mariner／Barber Lake／Abernathy 原文核對、協調緩衝區進公式（Decisions GL01-101 至 106）。新增 Compare I 節、Interface K 節（WIF_W1_*）、Checks E-W1／E-W2、Decisions GL01-93 至 GL01-100。報告 docs/verify/20261114_v0.3.2_build.md。", True),
        ("v0.3.3（2026-11-15）：對帳單 20261115 SpaceX／xAI——In mw_xai 2025 年底改讀 SpaceX 424B4 名目算力 0.8 GW（IT；原 Epoch 308 MW × k_chip2it 1.85＝0.5698）；C113 改 IT；Sources SRC_GL_346；Decisions GL01-108。只改 Wattonomics 一層。", False),
        ("v0.3.4（2026-11-15）：工程修正——In Y9 新雲三家（crwv、nbis、wyfi）改讀新版個股模型 Thesis 資本支出合計（公司口徑）與 CF 營運現金流，期初現金沿用舊值（模型無此列）（舊「各期收支」頁已不存在）；gcap_nbis FY2026–2030 26.046／27.597／29.149／29.149／37.692 → 24.185／31.989／32.962／33.338／31.459。Siliconomics 固定 v0.18（同 v0.3.3）、Tokenomics v21.10 不變。Decisions GL01-109。報告 docs/verify/20261115_v0.3.4_Gap回推低估與Microsoft檢查.md。", False),
        ("v0.3.5（2026-11-15）：Andy 2026-11-15 19:15「照預設」——① Gap 主讀法改付款年 AI 資本支出金額（選項 B；選項 A 與上線年回推並列；市場其餘改上線年口徑）；② OpenAI、Anthropic 營業現金流不加回自有資本支出；③ CoreWeave、Nebius、WhiteFiber 2025-12-31 期初現金觀測（FundRaw F#276–278）；④ Nscale→Microsoft 記在出租方、IREN 維持不納入（Microsoft 融資租賃）；⑤ Microsoft 列承租玩家（基準 0、Sens）；⑥ 11 家 In Y9 全部重取（Meta、Oracle 列位、Anthropic v0_2_2）；⑦ CoreWeave 現金口徑差額備忘。Siliconomics 固定 v0.18、Tokenomics v21.10。Decisions GL01-110 至 GL01-116。報告 docs/verify/20261115_v0.3.5_build.md。", False),
        ("v0.3.6（2026-11-16）：檢核清單 A 節修補（Andy 2026-11-16 22:22「我同意你的建议，然后去把它解决」）——Siliconomics 改讀 v0.19、Tokenomics v22.0（本庫讀的名稱逐值相同）；Checks N-K0（NVIDIA 對帳點 2025 實績年帶外 WARN，依規則 v1.4.3 C0 開對帳單）；WIF_Evidence_Lo／Hi（低＝只計站點、高＝字面相加，上限 1）與 Checks E-K2；Compare H3 改為參考、權威狀態改讀 Siliconomics baseline_status.json（In S14）；Sources SRC_GL_349 重複列刪除、SRC_GL_317／319／320／070 改指現行檔；「AI 投資地圖」改稱「AI 算力地圖」。既有 WIF_ 0 變動、基準 GW 不變。Decisions GL01-117 至 GL01-122。報告 docs/verify/20261116_v0.3.6_build.md。", False),
        ("v0.3.7（2026-11-18）：由 #650 拆出的 PR 甲（草稿、待 Andy 確認；Wattonomics 單層，Siliconomics 快照仍釘 v0.19）——只含 C4a：2028–29 證據比例區間改走分母 ④ 軸 [Assumed]（Compare H2 evden_lo、evden_hi）；部署與市場 GW、Gap、Spend 不變。C4b（xAI 前一年存量）會連動 Gap 頁，另案 v0.3.8。Decisions GL01-123。報告 docs/verify/20261118_v0.3.7_build.md。", False),
        ("v0.3.8（2026-11-19）：上游換讀 Siliconomics v0.22（原釘 v0.19；Andy 2026-11-19 13:43「其他照預設。」、15:04「按預設繼續進行。」）——沒有改任何輸入與公式；Siliconomics v0.21 的 2027 年自建顆數與每 GW NVIDIA 內容（認列營收口徑）讀入後，既有 WIF_ 510 個改值：年新增 IT GW 2027 +0.7%、2028 +0.5%；證據比例 2027–28 各降約 0.003；NVIDIA 對帳點 2025 0.826→1.017（N-K0 轉 OK）、2026 0.998、2027 0.834。Decisions GL01-124。報告 docs/verify/20261119_v0.3.8_build.md；影響分析 docs/reports/20261118_三層對帳/watt-v038-impact/。", False),
        ("v0.3.9（2026-11-19；Andy 19:29 決定合併）：C4b——In mw_xai 2023＝0、2024＝300 MW（SpaceX 424B4），xAI 2025 新納入存量 0.8 → 年新增 0.5（2024 年新增 0.3）；部署與市場 GW 只動 2024–2025；H1——Gap 頁 2024–2025 AI 資本支出主讀法改讀實績（七家讀 CapexGW 曆年 AI 資本支出；xAI 讀 424B4 現金口徑 5.633／12.727，非 AI 讀同表 Space＋Connectivity 5.530／8.010，In S15；GW 推算保留為並列讀法 A；Andy 2026-11-19 19:16）。原草稿 #658（v0.3.8）以新版為底重做。Decisions GL01-125、GL01-126。報告 docs/verify/20261119_v0.3.9_build.md。", False),
        ("v0.4.0（2026-12-16；Andy 決定卡選「改基準點值」）：2029、2030 年主路徑年新增 IT GW 扣「政治與融資折減」（In S16 四個比例，Assumed，附低／高）；2028 年以前與 2031–32 年不動；SiteOnly、中國、「其他」不折減；Gap 頁資本支出金額不隨 GW 折減（已知限制）。基準只改 Wattonomics 一層（協調橋接、狀態檔與直接讀本快照的個股同輪重建）。Decisions GL01-127；Sources SRC_GL_353。", False),
        ("v0.5.0（2026-12-26；五個 Nomics 總檢查）：11 家公司輸入全部換現行個股模型；AI 占比用各公司自己的數字；Oracle、CoreWeave 改用個股模型容量；2030 年由玩家加總；2030 年四大雲端折減改 0% 並加總開關；中國、有不可抗力報導的站點、內插的合約量與超出主路徑的站點量移出證據比例分子，並另出不含中國的 GW；新增年底在役淨額；NVIDIA 對帳點滾入第三季；OpenAI 2026 融資剔除尚未簽約的 NVIDIA 擔保 105；Siliconomics 對照改 v0.25。Decisions GL01-130 至 GL01-138。敏感度 data/gw_sensitivity_v0.5.0.csv。", False),
        ("v0.5.1（2026-12-26）：新增買方「Anthropic 直接採購 TPU」（Broadcom 供貨、另設公司持有；2027 年 +0.97、2028 年 +0.80 GW，區間見 In S19），取代恆為 0 的「Anthropic 自建」列；證據比例分母隨之變大、分子不變；NVIDIA 對帳點的 NVIDIA GW 不因此改變。同時換讀 Siliconomics v0.26（只動 NVIDIA 占比與每 GW 內容；市場年新增 2026–2030 年各 +0.09／+0.10／−0.02／−0.10／−0.10 GW）。Oracle 7.4 對 4.8 GW 拆解寫入 GL01-140；更正 NVIDIA 占比的說明（GL01-141）。其他輸入未動。Decisions GL01-139 至 GL01-141。敏感度 data/gw_sensitivity_v0.5.1.csv。", False),
        ("v0.5.2（2026-12-26）：Oracle 個股模型 v0.7.0 → v0.7.1 寫回值換新：FY2028 資本支出合計 71.55 → 94.90、AI 63.28 → 86.64（十億美元），營業現金流 FY2028 起跟著變。這一項只動 Oracle 的資金缺口與 11 家合計，不動市場 GW。同時換讀 Siliconomics v0.26 定案值（2027 年基準 27.8 GW）：晶片世代組合改變每 GW 成本，市場年新增 2026–2030 年各 0／+0.02／−0.03／−0.09／−0.10 GW。Oracle 7.4 對資本支出推得值的拆解重算。Compare 頁四列敏感度排除 Oracle、CoreWeave。Decisions GL01-142。", True),
        ("v0.5.3（2026-12-28；Andy 選「兩份都改」）：換讀 OpenAI v0.6.10（付 Oracle 照交付速度）與 Anthropic v0.3.2（付 SpaceX 每月 31 億美元）。只動兩家的資金缺口、11 家合計與使用算力對照；市場 GW 不變。Decisions GL01-143。", True),
        ("v0.3.1（2026-11-14）：三層基準協調規則 v1.1 落地（工作單 20261114_Wattonomics_v0.3.1.md）——Z2 Compare H1 ④ 覆蓋缺口兩讀法（原值 4.81、實績下限 3.03；扣 Oracle 重疊另列；不入基準）；Z3 SIL_In 讀 Siliconomics v0.18、H3 逐年協調狀態（門檻 50%、對帳中）、H4 ④＋W2 調整後比值、F 節 NVIDIA 每 GW 營收區間與指引只作參照（W-3）、H5 五家資本支出與 Siliconomics 顆數並排（W-4）；Z4 新名稱 WIF_Evidence_2026–2030（規則 v1.1 全市場分母；舊 WIF_Coverage 保留）；Checks E-K1。Z1 財報季證據經未參與代理核對：IREN Childress H2–4 延至 2027-01 入基準（T2 擴為 150 MW、M＝1；mw_neo 2026 扣 150、總量不增），Nebius 延遲只追蹤；CoreWeave、Nebius Q1–Q3 實績入證據比例。Decisions GL01-84 至 GL01-92。報告 docs/verify/20261114_v0.3.1_build.md。", True),
        ("顏色：藍字＝輸入；黑字＝公式；綠字＝跨頁或外部鏡像；淡黃底＝關鍵輸出；亮黃底＝待證據或預設待決。", False),
        ("Excel 優先：要改輸入，直接改 In 頁藍字；builder 重建時讀回（--base）。公式頁不要手改。下游只讀 Interface 的 WIF_ 名稱（經快照）。", False),
        ("版本命名：YYYYMMDD_Wattonomics_vX.Y.xlsx；model/CURRENT 記錄現行檔名；data/CURRENT_SNAPSHOT 指向現行快照。", False),
    ]
    for i, (t, b) in enumerate(lines, 1):
        c = RD.cell(i, 1, t); c.alignment = WRAP
        if b: c.font = Font(bold=True, size=13)
    RD.column_dimensions["A"].width = 150

    # v0.2 V5（Andy 11-04 07:44）：Excel 文字不寫「需求 A」→「基準（公告時程＋已確認延遲）」（只改非公式文字；FundRaw、DB_Evidence 為證據原文不改）
    import re as _re9
    NOA = 0
    for ws_ in wb.worksheets:
        if ws_.title in ("FundRaw", "DB_Evidence"): continue
        for row_ in ws_.iter_rows():
            for c_ in row_:
                v_ = c_.value
                if ws_.title == "Decisions" and c_.column == 6: continue   # 依據欄保留 Andy 原話
                # 獨立核對（2026-11-04）建議 5：清理現行標籤中的「情景」（Decisions 停用項目的歷史說明除外）
                if isinstance(v_, str) and "情景" in v_ and (ws_.title != "Decisions" or c_.row == DEC_ROW.get("GL01-30")):
                    for a_, b_ in (("情景比例 r", "縮放比例 r"), ("不隨需求情景變", "不隨假設變"), ("不隨情景", "不隨假設"), ("屬情景", "屬推算"),
                                   ("每情景、", "基準、"), ("情景係數", "假設係數"), ("標『情景』", "標『推算』"), ("情景（覆蓋率", "推算（覆蓋率"), ("情景：", "假設："), ("情景", "推算")):
                        v_ = v_.replace(a_, b_)
                    c_.value = v_
                if isinstance(v_, str) and not v_.startswith("=") and "需求 A" in v_:
                    v_ = _re9.sub(r"基準＝需求 A ?× ?(延遲)?[『「]?D0＋已確認延遲[』」]?", "基準＝公告時程＋已確認延遲", v_)
                    v_ = _re9.sub(r"需求 A ?× ?(延遲)?[『「]?D0＋已確認延遲[』」]?", "基準（公告時程＋已確認延遲）", v_)
                    v_ = v_.replace("需求 A、D0", "基準").replace("需求 A", "基準")
                    c_.value = v_; NOA += 1
    wb.save(a.out)
    print(f"寫出 {a.out}：頁面 {len(wb.sheetnames)}、In 鍵 {len(INROW)}、GIF 名稱 {len(GIF)}、具名範圍 {len(wb.defined_names)}")


if __name__ == "__main__":
    main()
