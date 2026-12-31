#!/usr/bin/env python3
"""產生 Anthropic 收支模型 Excel（v0.1；分段 A2→A4）。

用法：python3 builder/build.py --tk-dir <Tokenomics checkout> [--tk-source snapshot|snapshot-baseline|xlsx] --oai-xlsx <OpenAI v0.6 xlsx> --out model/YYYYMMDD_Anthropic_v0.1.xlsx [--date YYYY-MM-DD]
  輸入只讀 data/inputs/*.csv（2026-12-19 起；不再讀前一版 xlsx，原 --base／Excel 優先已移除）。
輸出經 LibreOffice 重算後才寫到 --out（內含快取值；engine 仍會強制重算）。紀錄檔寫到 build_out/（build_summary.json）。

分段設計：共用頁（README、SRC_ANT、TK_Link、OAI_Link、Inputs、Checks、_Defaults）由本檔產生；各段的計算頁由同目錄的模組產生，
依序載入存在者：a2.py（Demand、Revenue）、a3.py（Compute、Cost）、a4.py（Funding、Reverse）。每個模組提供
  build(ctx)   → 建立該段的工作表（ctx.wb）並把列位置存入 ctx.P[模組名]
  checks(ctx)  → 回傳該段的檢查列 [(穩定鍵, 檢查項, 公式, 期望, 種類, 說明)]；種類 eq／tol／warn／info
Python 只產生結構（公式文字）；參數一律來自 data/inputs/*.csv 或 Tokenomics 快照（CLAUDE.md 第 1 節）。
"""
from __future__ import annotations

import argparse
import shutil
import datetime as dt
import importlib
import json
import re
import sys
import tempfile
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))
import preserve  # noqa: E402
sys.path.append(str(ROOT.parent / "tools" / "textdb"))
import rows_csv  # noqa: E402
import source_rules  # noqa: E402
from common import F_BOLD, F_CALC, F_IN, F_NOTE, e6_violations, header, lo_recalc, nm, put, title  # noqa: E402
from oai_link import read_oai  # noqa: E402
from tk_link import NONNV_STATUS, PENDING_NOTE, V17_NAMES, V19B_NAMES, read_nonnv, read_snapshot  # noqa: E402

VERSION = "v0.3.3"
STAGE = "v0.3.3"
REGISTRY_PATH = HERE / "id_registry.json"
# 輸入表（2026-12-19 起由 CSV 擁有；原 data/anthropic_src.yaml、anthropic_inputs.yaml 搬家而來，格式見 tools/textdb/rows_csv.py）
SRC_CSV = ROOT / "data" / "inputs" / "src.csv"
SRC_NF_CSV = ROOT / "data" / "inputs" / "src_not_found.csv"
INP_CSV = ROOT / "data" / "inputs" / "inp.csv"
STAGE_MODULES = ("a2", "a3", "a4", "a5", "a6", "a7", "a8", "a9", "a10", "a11", "a12", "a13")
CALC_SHEETS = ("Demand", "Revenue", "RevEst", "Compute", "Cost", "Funding", "Reverse")      # E6 掃描與 OAI_Link 隔離的對象
SRC_COLS = ["SRC_ID", "key", "分組", "項目", "值", "低", "高", "單位", "期間", "日期（序列值）", "口徑", "來源", "網址", "文件日期", "擷取日", "標記",
            "利害方與誘因", "來源等級", "立場", "立場說明", "一手／二手", "處理狀態", "備註",
            "缺值（公式）", "缺出處（公式）", "區間順序異常（公式）", "Derived 未處理（公式）", "四欄標註"]
INP_COLS = ["INP_ID", "參數", "索引", "單位", "值", "低", "高", "標記", "依據", "區間理由", "用途／備註",
            "區間順序異常（公式）", "Analogy／Assumed 缺區間（公式）", "key"]
SRC_FIRST, INP_FIRST, TK_FIRST, TK_VCOL0 = 5, 5, 10, 10
EXCEL_EPOCH = dt.date(1899, 12, 30)

# 規格與輸入表規則（原 yaml 檔頭）：標記 Derived 的 SRC 列改為公式（由其他 SRC 列推得）；公式中的常數改引用 SRC 新列或 Inputs 定義常數。
# 值為公式樣板：{SRC:key} 代 SRC 具名範圍、{INP:key} 代 Inputs 具名範圍；None＝保留報導值（報導者自行計算後公布的數字，視同觀測值）。
DERIVED = {
    "rev_2024_recognized_derived": "={SRC:rev_2025_recognized_b}/(1+{SRC:rev_2025_growth_reported})",
    "rev_2026_h1_derived": "={SRC:rev_2026_q1}+{SRC:rev_2026_q2}",
    "rev_partner_fee_2025": None,
    "rev_partner_fee_rate_2025": "={SRC:rev_partner_fee_2025}/({SRC:rev_2025_recognized_b}*{SRC:rev_mix_2025_cloud_partner_share})",
    "price_event_opus45_cut": "={SRC:price_opus45_in}/{SRC:price_opus4_in}-1",
    "cmp_spacex_total_b": "={SRC:cmp_spacex_monthly_fee}*{INP:spacex_term_months}",
    "cmp_spend_2025_derived_inference": "={SRC:cmp_spend_2025_actual_prospectus}-{SRC:cmp_spend_2025_training_proj}",
    "cmp_gw_target_nyt_2027": "={SRC:cmp_gw_target_nyt}*{SRC:cmp_gw_2027_vs_2026_multiple_nyt}",
    "cost_noncompute_opex_2025": "={SRC:cost_opex_2025}-{SRC:cost_compute_2025}",
    "cost_compute_to_rev_2025": "={SRC:cost_compute_2025}/{SRC:rev_2025_recognized}",
    "cost_employee_q1_2026_derived": "={SRC:cost_charity_match_q1_2026}/{SRC:cost_charity_match_share_employee_exp_q1_2026}",
    "strat_amzn_funded_cum_2026h1": "={SRC:strat_amzn_notes_cum_2025}+{SRC:strat_amzn_2026_series_g}+{SRC:strat_amzn_2026_series_h}",
    # v0.1.1（工作單 20261021 U4）：Q3 隱含算力支出＝Q3 營收 ÷ 每 $1 算力支出的營收；前三季＝上半年 ＋ Q3 隱含
    "cmp_s1_spend_2026_q3_derived": "={SRC:rev_2026_q3}/{SRC:rev_per_compute_2026_q3}",
    "cmp_s1_spend_2026_9m_derived": "={SRC:cmp_s1_spend_2026_h1}+{SRC:cmp_s1_spend_2026_q3_derived}",
    # v0.2.0（初步招股說明書）：2026-09-30 Run-Rate Revenue＝10-31 值 − 增加額
    "pros_rr_0930": "={SRC:pros_rr_1031}-{SRC:pros_rr_incr}",
    # px1120：DDOG 同業倍數換算到 2026-11-20 收盤（EV 無市值可用，以倍數 × 價格比近似）
    "peer_ddog_evfs": "={SRC:peer_ddog_evfs_old}*{SRC:px_ddog_1120}/{SRC:px_ddog_1030}",
    "peer_pltr_evfs": "={SRC:peer_pltr_evfs_old}*{SRC:px_pltr_1120}/{SRC:px_pltr_1106}",
    "peer_crwd_evfs": "={SRC:peer_crwd_evfs_old}*{SRC:px_crwd_1120}/{SRC:px_crwd_1106}",
    "peer_net_evfs": "={SRC:peer_net_evfs_old}*{SRC:px_net_1120}/{SRC:px_net_1106}",
    "peer_snow_evfs": "={SRC:peer_snow_evfs_old}*{SRC:px_snow_1120}/{SRC:px_snow_1106}",
}


def blank(v):
    return None if v == "" else v


def s(v):
    """輸入表的日期／整數期間一律轉文字寫入。"""
    if v is None:
        return None
    return v.isoformat() if isinstance(v, (dt.date, dt.datetime)) else str(v)


def serial(period):
    """期間為完整日期（YYYY-MM-DD）者轉 Excel 日期序列值（表示法轉換，非參數）；否則 None。"""
    t = s(period)
    if t and re.fullmatch(r"\d{4}-\d{2}-\d{2}", t):
        return (dt.date.fromisoformat(t) - EXCEL_EPOCH).days
    return None


# ═════════════════════ 資料與穩定 ID ═════════════════════
class Data:
    """SRC_ANT 與 Inputs 的資料列，以 key 取 ID 與列號。"""

    def __init__(self):
        reg = json.loads(REGISTRY_PATH.read_text(encoding="utf-8")) if REGISTRY_PATH.exists() else {}
        self.reg = reg
        for k in ("SRC", "INP", "CHK"):
            reg.setdefault(k, {})
        self.src_rows = rows_csv.load(SRC_CSV)
        self.not_found = rows_csv.load(SRC_NF_CSV, sparse=("note",))
        for r in self.src_rows:                       # SRC_ANT id 由 A1 發出、寫在輸入表；registry 只核對不改號
            old = reg["SRC"].get(r["key"])
            if old and old != r["id"]:
                sys.exit(f"SRC_ANT 穩定 ID 衝突：{r['key']} registry {old} ≠ 輸入表 {r['id']}")
            if r["id"] in set(reg["SRC"].values()) - {old}:
                sys.exit(f"SRC_ANT ID 重複使用：{r['id']}")
            reg["SRC"][r["key"]] = r["id"]
        self.inp_rows = rows_csv.load(INP_CSV)
        keys = [r["key"] for r in self.inp_rows]
        if len(keys) != len(set(keys)):
            sys.exit("Inputs key 重複")
        nxt = max([int(v[4:]) for v in reg["INP"].values()] + [int(x[4:]) for x in reg.get("retired_INP", [])] + [0]) + 1
        for r in self.inp_rows:
            if r["key"] not in reg["INP"]:
                reg["INP"][r["key"]] = f"INP_{nxt:03d}"
                nxt += 1
            r["id"] = reg["INP"][r["key"]]
        for k in [k for k in reg["INP"] if k not in set(keys)]:        # 被移除的 Inputs：號碼退役不重用
            reg.setdefault("retired_INP", []).append(reg["INP"].pop(k))
        self._src = {r["key"]: r for r in self.src_rows}
        self._inp = {r["key"]: r for r in self.inp_rows}
        self._src_row = {r["key"]: SRC_FIRST + i for i, r in enumerate(self.src_rows)}
        self._inp_row = {r["key"]: INP_FIRST + i for i, r in enumerate(self.inp_rows)}
        for k in DERIVED:
            if k not in self._src:
                sys.exit(f"DERIVED 指到不存在的 SRC key：{k}")
        for r in self.src_rows:
            if r["tag"] == "Derived" and r["key"] not in DERIVED:
                sys.exit(f"Derived 列未處理：{r['id']} {r['key']}")

    def save_registry(self):
        REGISTRY_PATH.write_text(json.dumps(self.reg, ensure_ascii=False, indent=0), encoding="utf-8")

    # 取 ID／列號
    def S(self, key):
        return self._src[key]["id"]

    def I(self, key):
        return self._inp[key]["id"]

    def src(self, key):
        return self._src[key]

    def inp(self, key):
        return self._inp[key]

    def src_row(self, key):
        return self._src_row[key]

    def inp_row(self, key):
        return self._inp_row[key]

    def has_inp(self, key):
        return key in self._inp

    def fill(self, tpl):
        """公式樣板：{SRC:key}、{INP:key} 代具名範圍。"""
        return re.sub(r"\{(SRC|INP):([A-Za-z0-9_]+)\}", lambda m: self.S(m.group(2)) if m.group(1) == "SRC" else self.I(m.group(2)), tpl)


class Ctx:
    def __init__(self, wb, D, snap, oai, date):
        self.wb, self.D, self.snap, self.oai, self.date = wb, D, snap, oai, date
        self.P = {}
        self.scan = {}


# ═════════════════════ 共用頁 ═════════════════════
def sheet_readme(ctx, summary):
    ws = ctx.wb.active
    ws.title = "README"
    title(ws, f"Anthropic 收支模型 {VERSION}（{STAGE}；{ctx.date}）",
          "命題（與 OpenAI v0.6 同一句）：Anthropic 每 VR 等值 GW 的年營收能否覆蓋每 GW 年全成本；若不能，缺口要多少外部資金、由誰以什麼條件提供。FY2025–FY2030，曆年制，2025 為實際校準年。")
    sn, oa = ctx.snap, ctx.oai
    lines = [
        ("本版範圍", f"{STAGE}：SRC_ANT、TK_Link（含 NonNV 讀表）、OAI_Link、Inputs、Demand（需求與 token 量）、Revenue（訂閱方案別、API 層級別、通路分成、淨額、容量上限）、Compute（加速器族、逐合約供給 GW、η、推論與研發 GW、容量上限、VR 等值）、"
                    "Cost（逐合約實付、自建資本支出、供應商持有成本、非算力成本、股權報酬、命題表；A4 補逐家對帳與敏感度）、Bridge（逐層對照，唯讀）、EtaDiag（η 診斷，唯讀）、Funding（命題 2）、Reverse（管理層目標反解，只作對照）、Checks。"),
        ("v0.1.5 更新", "Tokenomics 快照 v19.1 → v21.2（master 45ce1ca；TK 計價倍數 AL_SpendBasis 0.85 → 1.8）：TK_Link 以同一份名稱清單重讀，127 個值中 10 個變動（L1_TokLedger_2026Q2、L1_GapSpendBasis／Product／Unexplained 各含低／高），"
                        "只進對照列（Cost 第二十一節 token 帳未閉合倍數、Bridge、EtaDiag 第六、七節、Checks 資訊列）；公式、η 與全部命題輸出不變。"),
        ("v0.1.3 A 段更新", "採納外部驗收報告（v0.1.2）：①TK 快照改 v19.0（103 個值與 v18.0 相同）；②U2 新法（Inputs u2_method）：Nscale、Lambda 供給 GW 取揭露 MW（460／350），付款路徑不變（『最高 86』按 MW 比例分攤的年付款，Cost 第二十二節；隱含每 GW 年付款對照列）；"
                            "③資金三層（Funding 第十節：①營運自由現金流自給、②加已到位股權＝基準、③再加條件式）；④持續擴張情境（Cost 第二十三節、Funding 第十一節；只作情境，基準不追加）；"
                            "⑤HTML 結論改條件式。新列皆附加在頁尾，既有列編號不變。"),
        ("v0.1.3 B 段更新", "①Bridge 頁（Cost 之後；唯讀）：需求 → token → GW → 成本逐層對照（公式來源、單位、2025–2030、2030 敏感度包絡、標記），最後一節與 Tokenomics 同口徑量對照；②EtaDiag 頁（唯讀）：η（2025）拆成計價口徑 × 利用率 × 工作負載組合 × 未解釋殘差（只作診斷，η 的值不變），並列 TK L1_Gap*（OpenAI 口徑，Analogy）；"
                            "③TK_Link 尾端新增 23 個對照名稱（IF_UtilActual、L1_TokGW_PaidCap_VR200、B4_MixPaid、L1_Gap* 各含低／高）；④公開 S-1 或經審計資料出現時的替換程序見 CLAUDE.md 第 8 節。兩頁不被任何計算頁引用（Checks e1_iso）。"),
        ("v0.1.2 更新", "Tokenomics 快照 v5.26 → v18.0（master 868e2cc）：TK_Link 以同一份名稱清單重讀；公式不變。η（2025 校準）吸收 IF_TokGW_* 的整體上升；"
                        "TK 值變動的名稱逐一在報告「語意核對」列出；Cost 第二十節、Checks 尾端加 L1_RevGW_PQ_VR200 對照列（只對照，不回饋計算）。"),
        ("v0.1.1 更新", "依 WSJ 轉述的草擬 S-1（2026-10-20）與 Q3 投資人簡報（2026-10-14）：新增 SRC_ANT_380–409；U1 2026 營收基準＝上半年實際＋Q3 實際＋Q4（Q3 持平）；U2 Nscale＋Lambda 兩約合計錨定『最高 86』；"
                        "U3 逐家與三口徑承諾對照；U4 2026 算力支出對照（不校準）；U5 D22 加 Q3 11%；U6 談判中 $150B 情境（Cost 第十九節、Funding S8）；U7 上半年非現金費用列示。Inputs 回歸開關 u1_switch、u2_switch＝0 可還原 v0.1。"),
        ("Compute", "加速器族 × 世代（NVIDIA Hopper／GB200／GB300／VR200；TPU v6e／v7；Trainium2／3；AMD MI455X）每 GW 年產能＝TK IF_TokGW_* ×（NonNV 產出比）；供給 GW 只由算力合約加總（D10 r1；機房租約只列對照）；"
                    "η＝2025 token 換算推論 GW ÷ 2025 推論支出換算 GW（D8）；研發 GW＝供給 ×（1 − 閒置）− 推論（D12）；容量上限 2025、2026 固定 1；VR 等值＝各族 Sol 產能比。"),
        ("Cost", "算力成本（現金）＝逐合約實付＋自建資本支出（D10、D11）；供應商持有成本＝GW × TK IF_HoldEcon × 持有比、雲端毛利；非算力成本 2025＝說明書營業費用 − 算力 − 平台抽成（D13、D5 r1），之後人數 × 每人成本；"
                 "股權報酬單列；命題表：每 VR 等值 GW 營收淨額、算力、非算力、全成本（含／不含股權報酬）、差額、覆蓋率。"),
        ("Funding", "自由現金流＝營收淨額（截頂後）− 算力成本（現金）− 非算力成本（不含股權報酬）；來源順序（D16 r1）：2025 年底現金 → 2026 已交割股權（v0.1.7.1 起依正式 S-1：Series G 30.2、Series G-2 15.0〔Amazon 5、Google 10〕、Series H 65.2＝110.4；v0.1.7 為 100）→ 外部資金（補足至最低現金＝次年非算力 6 個月，D17）；"
                    "條件式（Amazon 15、Google 20〔v0.1.7.1 起依正式 S-1；v0.1.7 為 30〕、NVIDIA 10、AMD 5）與 IPO 約 100 只列情境；或有負債只列示；情境 S1–S7（IPO、條件式、逐家錨定招股書、機房租金、D22、合併）；回流對照（D18）。"),
        ("Reverse", "管理層營收目標（2026 18、2027 55、2028 70、2029 148；2030 無目標取正向）→ 只靠 API／只靠訂閱／兩線等比例的所需倍數 → 反向資金（同一支出）；只被 Checks 引用（D19）。"),
        ("輸入與計算", "藍字＝輸入（由輸入表 data/inputs/*.csv 擁有；本活頁簿是成品，改輸入一律改 CSV）；黑字＝公式；綠字＝跨頁連結。builder 只產生結構（data/inputs/*.csv → SRC_ANT／Inputs；Tokenomics → TK_Link；OpenAI → OAI_Link），重算由 repo 內程式執行（tools/textdb）。"),
        ("SRC_ANT", f"{summary['src']} 列：公司財務原始數據（A1 蒐集 376 列＋A2 新增 3 列供 Derived 列公式化＋v0.1.1 新增 30 列〔草擬 S-1 經 WSJ 轉述、Q3 投資人簡報〕＋v0.1.6 新增 55 列〔正式公開 S-1〕＋v0.1.7 新增 7 列＋v0.1.7.1 新增 16 列〔SRC_ANT_472–487，正式 S-1 原文：各輪融資、條件式額度、信用額度條款、受限現金〕＋v0.1.8 新增 34 列〔SRC_ANT_488–521，S-1/A 第 1 號修訂：Q3 實績、承諾總額與付款表、9-30 現金〕；v0.1.7.1 起 S-1 二手轉載 46 列經 chat 端瀏覽器核對原文改 Verified）。標記 Derived 的 14 列：13 列改為公式、1 列（Reuters 自行計算後公布的通路費）保留報導值。"),
        ("TK_Link", f"Tokenomics {sn['version']}（{sn['file']}），Tokenomics 提交 {sn['sha'][:7]}；{summary['tk_ok']} 個具名範圍（OpenAI v0.6 同一組 63 名＋A2 新增任務 token 5 名＋v0.1.2 新增 v18.0 對照名稱 14 個，只對照）＋ 讀表（非具名）{summary['tk_nnv']} 格：NonNV 18 格（規格 D6）與 PUE 3 格（A3；Tokenomics Inputs 頁）。"),
        ("OAI_Link", f"OpenAI 命題輸出快照（{oa['file']}；SHA-256 {oa['sha256'][:12]}…；v0.1.7 起為 OpenAI v0.6.4，v0.1.6 以前為 v0.6）；只被 Checks 引用（規格 D20）。"),
        ("Inputs", f"{summary['inp']} 列：假設（值、低、高、標記、依據、區間理由）；定義常數（年度、天數、單位換算）也在此（E6：公式不含常數）。"),
        ("Demand", "個人方案（Free／Pro／Max 5x／Max 20x）人數、企業席位（Team 標準／Premium、Enterprise）、任務類別（對話、程式代理、其他代理）× 每任務 token × 層級組合；API：2025 由 API 營收 ÷ 有效單價倒推、2026 由半校準總額倒推、2027 起任務成長 × 每任務 token 成長 × 價格彈性；輸出 DEM_Tok_*（層級 × 付費／免費）。"),
        ("Revenue", "API 牌價（價格事件依公告日天數加權）、有效單價（快取、批次、議價折扣）、訂閱方案別、API 層級別、其他、廣告（＝0，D3）、總額、雲端通路平台抽成（D5 r1）、淨額、個人 vs 企業；2025 校準（D14）、2026 半校準（D15 r2，v0.1.1）、容量上限係數（＝Compute CMP_CapFactor；2025、2026 固定 1）。"),
        ("Checks", "C01 起；ERR 格數＝CHK_Errors（必須 0）；WARN 格數＝CHK_Warnings（只提示）。"),
        ("v0.1.6 更新", "正式公開 S-1（2026-10-26，SEC EDGAR）納入：SRC_ANT_410–464（55 列；年度與上半年直接讀自 S-1 標 Verified、期中註明未經查核；季度、Note 8 營收成本、承諾三段、逐家金額、集中度經二手轉載標 Interested-party）；"
                        "W2 2026 半校準的上半年實際改讀正式 S-1 16.286（Inputs s1f_switch；0＝草擬版 16.3）；W3 Cost 第二十四節：算力與基礎設施費用、營收成本、η_2026H1 診斷與 B 情境、承諾三段對照（只對照，不回饋基準；Checks f1_iso）。草擬版舊列值不改，只在備註註明對應的正式列。"),
        ("v0.1.7 更新", "正式 S-1 全面套用（工作單 20261031 v0.1.7；每項皆有 Inputs 開關，0＝v0.1.6 口徑）：W1 逐家合約改讀正式 S-1，S-1 承諾三段（321.4＋265.6＋245＝832）扣除模型逐家合約總額的未歸屬餘額以通用合約價換 GW、2027–2033 平均攤提（s1f_commit_switch）；"
                        "W2 自建資本支出改 GW 法＝自建 GW 增量（Wattonomics v0.1.7：0）× TK 每 GW 建置成本，Fluidstack $50B 不再另計（own_capex_method）；W3 2025 校準改正式 4.585／7.326，η 重校（s1f_cal25_switch）；"
                        "W4 2026 非算力成本以正式 S-1 季度營業損益回推（s1f_d22_switch）；W5 TK_Link 改 Tokenomics v21.7、OAI_Link 改 OpenAI v0.6.4；W6 Amazon 2026 實際投入 10.0 核對（Funding 第十二節）。新列：Compute 第十六節、Cost 第二十五節、Funding 第十二節。"),
        ("v0.1.7.1 更新", "正式 S-1 原文落地（工作單 20261102 v0.1.7.1；chat 端 2026-11-02 以瀏覽器核對 SEC 原文）：V1 46 列二手轉載改 Verified（SRC_ANT_427–431 改原文精度；只對照）；"
                          "V2 已到位融資更正：Google 2026 Q2 Series G-2 約 10.0 與 Series H 分開（Note 4、9、10），googl_upfront_switch 0→1；Series G／H 改原文 30.2／65.2（s1f_round_switch）→ 2026 已到位 100 → 110.4（對 S-1 特別股發行收入 110.432）；"
                          "V3 條件式 Google 30 → 20（s1f_cond_switch；只動情境）；V4 A&R 循環額度 15.0 與最低流動性 5.0（只對照）。新列：SRC_ANT_472–487、Inputs 尾端 3 列、Funding 第十三節尾 1 列與第十四節。"),
        ("v0.1.8 更新", "S-1/A 第 1 號修訂（2026-11-02 申報，accession 0001628280-26-068676；工作單 20261102 v0.1.8；chat 端 2026-11-03 以瀏覽器直讀原文）：每項皆有 Inputs 開關，全關＝v0.1.7.1。"
                        "R5a 2026 Q3 實績（營收 16.956、算力 9.863、營業損益 −0.567、股權報酬 1.070、非現金捐贈 1.960）：營收基準 Q3 改實績、W4 下半年非算力改 Q3 實際 4.630／季、股權報酬代理下半年改 Q3 實際（s1a_q3_switch）；"
                        "R5b 承諾：W1(b) 三段 832 → 871.4（表內 320.0＋未起租 451.2＋9-30 後 100.2）、Google 114.5 → 121.3（s1a_commit_switch）；R5c 未歸屬餘額付款期改依 S-1/A 結構合成（s1a_unalloc_switch）；"
                        "R5d 附條件 213.8 基準計入、扣除讀法並列（s1a_cond_deduct_switch）；R4 SpaceXAI S-1 路徑並列（s1f_spacex_fee_switch，基準 0）；R5e 9-30 現金對照；R5f Q3 無新股權。"
                        "新列：SRC_ANT_488–521、Inputs 尾端 11 列、Cost 第二十六節、Funding 第十五節。"),
        ("v0.1.9 更新", "Tokenomics 快照 v21.7 → v21.10（master eded8e6；工作單 20261104 v0.1.9）：TK_Link 以同一份名稱清單重讀，公式不變。"
                        "進計算的是 NonNV 產出比（v21.9 改原生精度、v21.10 改 FP8 對齊作基準、原生精度降為低端）：TPU v7 低／基準／高 0.6／0.8／1.1 → 0.35／0.66／0.84、Trainium3 0.3／0.5／0.8 → 0.14／0.28／0.50；η 重校（2025 推論支出校準）。"
                        "v21.8 高成本情境 IT 折舊 4 → 5 年只動 IF_HoldEcon、IF_FullCost*、IF_TrainCost* 的高成本欄（本模型只進高成本敏感度列與對照列）。持有比不變，合約付款不變。"),
        ("v0.2.0 更新", "初步招股說明書（Preliminary Prospectus，2026-11-10；價格區間 $70–78）滾入＋估值頁（工作單 20261111 v0.2.0）：新增 SRC_ANT_522–592（發行條件、股數、pro forma、Run-Rate Revenue、承諾、同業與 rf 市場資料）；"
                        "每項皆有 Inputs 開關，全關＝v0.1.9（逐位）：B1 IPO＋私募淨額進基準（p_ipo_base_switch；淨募資 84.6 − RSU 代扣稅款 3.8，依 ipo_px 連動）、B2 條件式改讀（Google 10、NVIDIA 併入私募、AMD 2.5）、"
                        "C1 9-30 後新簽 105.7、C2 Microsoft 47.2、C3 附條件 186.2、C4 Lambda 34.9 扣除讀法（基準照計）、D1 2026Q4 營收＝81 ÷ 4、E1 RSU 修改 14.2、E2 2027–2028 股權報酬攤銷下限。"
                        "新頁 Val（DCF〔FCFF〕50%＋調整後 Comparable 50%；情境 A／B／C；評等）；新列：Cost 第二十七節、Funding 第十六節。"),
        ("v0.2.1 更新", "個股 HTML 版面規格 v1.3 試作：新頁 PL（標準損益表，GAAP；歷史 2023–2025 與 2026 前九月取 S-1/A，2026–2030 取本模型基準情境；只列示，不被任何計算頁引用）；"
                        "新增 SRC_ANT_594–621（S-1/A 損益表）、Inputs pl_cash_yield、pl_q4_oth_other。其餘工作表數值與 v0.2.0 逐格相同（目標價、評等不變）。"),
        ("v0.2.3 更新", "Wattonomics 改讀 v0.3.5（Coord 頁隨 wattonomics/data/CURRENT_SNAPSHOT）：Coord B 節營業現金流對照（本模型 FND_FCF＝Funding F07 vs Wattonomics gocf_ant）差 0（v0.2.2 時 Wattonomics 匯入停在 v0.1.8，差 3 至 13）。"
                        "其餘工作表數值與 v0.2.2 逐格相同（目標價、評等不變）。"),
        ("v0.2.4 更新", "現價與同業報價改 2026-11-20 收盤（工作單 px1120）：新增 Inputs mkt_px＝88.91（ANT 2026-11-20 收盤，Verified），Val 現價、上檔空間、評等、反向 DCF 讀它；"
                        "ipo_px 維持 74（初步招股說明書區間 70–78 中點），淨募資、私募股數、選擇權庫藏股、pro forma 現金照舊讀 ipo_px，數值與 v0.2.3 相同（淨募資 80.8）；實際 IPO 價 83 與加碼發行屬正式招股書滾入，不在本版。"
                        "同業 EV／遠期營收五家（DDOG、PLTR、CRWD、NET、SNOW）換到 11-20 收盤（倍數 × 11-20 收盤 ÷ 原報價日收盤；EV 無市值可用，以倍數 × 價格比近似，Derived；新增 SRC_ANT_622–636）。"
                        "加權目標價 82.71 → 83.84、上檔空間 ＋11.8% → −5.7%、評等中立不變（公式重算）；共識、rf、β、ERP、營運假設、情境權重不變；Sens 與 Val 情境快照已重跑；Coord 維持讀 Wattonomics v0.3.5 快照。"),
        ("v0.3.3 更新", "同業法時點改成和其他模型一致（Andy 2026-12-31 選定）：倍數改乘目標時點（現價日＋12 個月）起算 12 個月的營收，淨現金也推到目標時點；原本乘評價日起算 12 個月的營收，比目標時點早約一年。"
                        "新增 Inputs val_ntm_fwd_switch（1；設 0 可回到 v0.3.2）。營收、成本、現金流折現不變。詳見 docs/reports/20261231_v0.3.3.md。"),
        ("v0.3.2 更新", "SpaceX 算力合約改依 S-1/A（Andy 2026-12-28 選定）：2026-12 起每月 31 億美元、到 2029 年總額 1,205 億（原本每月 12.5 億、總額 450 億；Inputs s1f_spacex_fee_switch 0 → 1）。"
                        "供給 GW 改用這份合約自己的每 GW 年付款 31.1（新增 Inputs spacex_gw_price）換算，2027 年約 1.2 GW，與原本 1.25 GW 相近；不再把漲價讀成電力變大。設 0 可回到 v0.3.1。詳見 docs/reports/20261228_v0.3.2.md。"),
        ("v0.3.1 更新", "同業倍數改用一致算法（Andy 2026-12-24 選定）：每家同業用自己的 EV ÷ 自由現金流，取中位數後乘 Anthropic FY2030 自由現金流率，取代「營收倍數中位數 × 調整係數」（倍數與利益率可能來自不同公司）。"
                        "Inputs val_comp_method 0 → 1；其餘輸入與公式不變；設 0 可回到 v0.3.0。敏感度的「Comparable 不調整」與「同業倍數」兩案改寫成對新基準。詳見 docs/reports/20261225_v0.3.1.md。"),
        ("v0.3.0 更新", "2027–2030 營收重新估計（Andy 2026-12-24 同意）：不再沿用 OpenAI 模型的 API 任務數成長率，改在新頁 RevEst 用三種方法（每月淨增、客戶拆解、歷史同類公司）各自估計，2027–2028 取中位數，2029–2030 依每月淨增法的年增率延伸；"
                        "API 營收、token、任務數成為結果。成本隨營收放大：算力不低於營收總額的 50%（低情境 60%、高情境 45%；不足部分列未簽約補足，並計入供給 GW）、非算力費用與股權報酬各設占營收下限。"
                        "IPO 改用最終招股說明書與 8-K：定價 83、公司淨募資 104.8＋超額配售 12.2、發行後 13,366.6M 股、滾存票據 1,547.7M 股。2026 年訂閱營收改依招股說明書前九月實際 6.936 推估（全年約 11.2，原 4.5；總額不變）。"
                        "估值情境 A、C 改為營收估計的高、低情境；敏感度新增營收與成本類案例（三個情境都重算）；新增同業倍數一致口徑的開關 val_comp_method（預設 0＝原方法）。開關 rev_est_switch、cost_scale_switch、ipo_final_switch 設 0 可回到舊做法。詳見 docs/reports/20261224_v0.3.0.md。"),
        ("v0.2.6 更新", f"Tokenomics 來源由 v21.10 活頁簿（master eded8e6）改為文字資料庫名稱快照（{sn['file']}；版本字串 {sn['version']}）：TK_Link 的 109 個具名範圍與 21 格讀表（NonNV、PUE）全部由快照供值，名稱清單與列位不變；"
                        "公式邏輯、SRC_ANT、Inputs、OAI_Link（仍為 OpenAI v0.6.4）不變。變動只在 TK 值與其連動的公式結果（兩段：v21.10 → v22.6、v22.6 → 文字資料庫現行值）；逐名與輸出變動與歸因見 docs/reports/20261213_v0.2.6.md。"),
        ("v0.2.5 更新", "評價股數補計 Amazon 滾存可轉換票據（Gemini G-A01 第 20 批 A01-anthropic-01；2026-12-07）：S-1/A 第 2 號修訂第 25 頁股數表 Additional Adjustments 列 Rollover notes 1,563,617,444 股（Amazon 不豁免 12% 持股上限，IPO 時只轉 276.83M 股，其餘改發無息滾存票據、每季在上限內轉換；第 63–64、172 頁）。"
                        "依個股 DCF 標準規格 v1.1.3 第 3a 節（現價 88.91 ÷ 較高轉換價 5.0478＝17.6 倍 ≥ 3 倍）視為已轉換：股數計入（Inputs val_roll_switch＝1；0＝v0.2.4 口徑），帳面公允價值 110.873 不列債務、只對照。"
                        "同表另 3 項小額增發（收購增發 1.41M、收購保留 1.59M、9-30 後捐贈配對已發行 27.99M）一併計入。新增 SRC_ANT_637–642。評價股數 16.418 → 18.013 十億股；DCF 54.36 → 49.55、調整後 Comparable 113.33 → 103.30；"
                        "加權目標價 83.84 → 76.42、上檔空間 −5.7% → −14.0%、評等中立不變（公式重算）。Sens 新增『滾存票據不計』案（83.69）。另更正 Inputs pl_q4_oth_other 說明（原誤述可轉債於 IPO 時轉換）與 Coord 標題版號。"
                        "營運、資金、Tokenomics（v21.10）與 OpenAI 對照快照不變；實際 IPO 定價 83 與加碼發行（正式招股書 424B4）仍未滾入。"),
        ("v0.2.2 更新", "版面 v1.3 收尾＋三層協調（工作單 20261114 第二批 13 家）：新頁 Coord（讀取層級〔同源，不判定〕；C0（實績）：S-1/A 營收、資本支出 vs Tokenomics 每 GW 營收 × Wattonomics 配置 GW；層級之間〔參考〕）；"
                        "只列示，不被任何計算頁引用；新增 Checks 2 列。其餘工作表數值與 v0.2.1 逐格相同（目標價、評等不變）。"),
        ("層級對應", "Haiku→低層（Tokenomics Luna）、Sonnet→中層（Sol）、Opus→頂層（Astra）；具名範圍沿用 OpenAI 的 Top／Mid／Low。"),
        ("標記", "Verified／Interested-party／Analogy／Assumed／Derived／Decision（Analogy、Assumed 一律附區間）。"),
        ("分層", "公司財務原始數據→SRC_ANT；AI 技術與算力→TK_Link（取自 Tokenomics）；假設→Inputs；OpenAI 對照→OAI_Link（不進計算）。"),
    ]
    for i, (a, b) in enumerate(lines):
        put(ws, f"A{4 + i}", a, F_BOLD)
        put(ws, f"B{4 + i}", b, F_CALC, wrap=True)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 130


def sheet_src(ctx, final):
    D, wb = ctx.D, ctx.wb
    ws = wb.create_sheet("SRC_ANT")
    title(ws, "SRC_ANT — 第 0 層 Source：Anthropic 公司財務原始數據（營收、價格、用戶、合約、成本、融資、管理層目標）",
          "只存已取得的原始訊息（非計算、非假設）。藍字＝原始值，由本活頁簿擁有。標記 Derived 的列：值欄改為公式（由其他 SRC_ANT 列推得），處理狀態欄說明；AI 技術與算力原始數據不在此登錄（取自 TK_Link）。",
          "來源等級（1 一手／2 二手已讀或轉載／未評）、立場、立場說明、一手／二手：依 builder/source_rules.py 的機械規則由 CC 初評（AB 欄）；利害方與誘因欄為 A1 逐列登錄。")
    header(ws, 4, SRC_COLS)
    for i, r in enumerate(D.src_rows):
        n = SRC_FIRST + i
        cl = source_rules.classify(r)
        if r["key"] in DERIVED:
            status = "Derived→公式" if DERIVED[r["key"]] else "Derived→保留報導值（報導者計算後公布）"
        else:
            status = "觀測"
        vals = [r["id"], r["key"], r["group"], r["metric"], None, None, None, r["unit"], s(r["period"]), serial(r["period"]), r.get("basis"),
                r["source"], r["url"], s(r["doc_date"]), s(r["retrieved"]), r["tag"], r.get("party"), cl["grade"], cl["stance"], cl["why"], cl["hand"],
                status, r.get("note")]
        for c, v in enumerate(vals, start=1):
            ws.cell(row=n, column=c, value=v).font = F_CALC
        for col in "EFG":
            v = final[("SRC_ANT", r["id"], col)]
            put(ws, f"{col}{n}", v, F_IN if isinstance(v, (int, float)) else None)
        put(ws, f"X{n}", f'=IF(AND(COUNT($E{n}:$G{n})=0,LEFT($H{n},2)<>"定性",LEFT($H{n},2)<>"文字",LEFT($H{n},2)<>"日期"),1,0)')
        put(ws, f"Y{n}", f'=IF(OR($L{n}="",$M{n}=""),1,0)')
        put(ws, f"Z{n}", f'=IF(AND(ISNUMBER($E{n}),ISNUMBER($F{n})),IF($F{n}>$E{n},1,0),0)+IF(AND(ISNUMBER($E{n}),ISNUMBER($G{n})),IF($E{n}>$G{n},1,0),0)'
                         f'+IF(AND(ISNUMBER($F{n}),ISNUMBER($G{n})),IF($F{n}>$G{n},1,0),0)')
        put(ws, f"AA{n}", f'=IF(AND($P{n}="Derived",$V{n}="觀測"),1,0)')
        put(ws, f"AB{n}", "CC 初評", F_NOTE)
        if final[("SRC_ANT", r["id"], "E")] is not None:
            nm(wb, r["id"], f"SRC_ANT!$E${n}")
        if final[("SRC_ANT", r["id"], "F")] is not None:
            nm(wb, r["id"] + "_Lo", f"SRC_ANT!$F${n}")
        if final[("SRC_ANT", r["id"], "G")] is not None:
            nm(wb, r["id"] + "_Hi", f"SRC_ANT!$G${n}")
        if vals[9] is not None:
            nm(wb, r["id"] + "_Date", f"SRC_ANT!$J${n}")
            ws[f"J{n}"].number_format = "yyyy-mm-dd"
    for col, w in zip(["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "L", "M", "Q", "T", "V", "W"],
                      (13, 26, 5, 40, 9, 8, 8, 14, 14, 11, 50, 30, 30, 30, 16, 60)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "E5"


def sheet_tk(ctx):
    wb, snap, date = ctx.wb, ctx.snap, ctx.date
    ws = wb.create_sheet("TK_Link")
    title(ws, "TK_Link — Tokenomics 快照（第 0 層連結；不用 Excel 外部連結）",
          "每列一個 Tokenomics 名稱。值（藍字）由 builder 從 Tokenomics 來源讀出寫入（v0.2.6 起為文字資料庫名稱快照 data/results/names_snapshot.json；v0.2.5 以前讀 model/CURRENT 活頁簿）；本模型公式只引用 TK_ 具名範圍。前 63 名與 OpenAI v0.6 相同，其後 5 名為 A2 新增（任務別每次嘗試 token）；再其後 14 名為 v0.1.2 新增（Tokenomics v18.0 的 L1_RevGW_PQ_VR200 等對照名稱，只對照、不回饋計算）；再其後 23 名為 v0.1.3 B 新增（IF_UtilActual、L1_TokGW_PaidCap_VR200、B4_MixPaid、L1_Gap*，只供 EtaDiag 對照）；"
          "其後為 NonNV 表（Tokenomics 未設具名範圍，以列標籤＋欄標題讀表；狀態「讀表（非具名）」，列入 Tokenomics 缺口：建議 Tokenomics 把 NonNV 比例列進 Interface）。",
          "Interface 向量名稱為 15 欄＝5 世代（Hopper、GB200、GB300、VR200、Rubin Ultra）× 3 成本情境（低、基準、高）；NonNV 比例皆相對 VR200（同層級、同 SLO）。")
    meta = [("Tokenomics 檔案", snap["file"], "TK_File"), ("Tokenomics 版本", snap["version"], "TK_Version"),
            ("Tokenomics 提交 SHA（checkout HEAD）", snap["sha"], "TK_Commit"), ("讀取日期", date, "TK_ReadDate")]
    for i, (lab, v, name) in enumerate(meta):
        put(ws, f"A{3 + i}", lab, F_BOLD)
        put(ws, f"B{3 + i}", v, F_CALC)
        nm(wb, name, f"TK_Link!$B${3 + i}")
    put(ws, "C3", f"檔案 SHA-256：{snap['sha256']}", F_CALC)       # v0.1.2：記錄 Tokenomics 來源檔（活頁簿或名稱快照）的 SHA-256
    L = openpyxl.utils.get_column_letter
    put(ws, "I7", "世代", F_BOLD)
    put(ws, "I8", "成本情境", F_BOLD)
    for k in range(15):
        put(ws, f"{L(TK_VCOL0 + k)}7", snap["hdr_gen"][k], F_CALC)
        put(ws, f"{L(TK_VCOL0 + k)}8", snap["hdr_cost"][k], F_CALC)
    nm(wb, "TK_HdrGen", "TK_Link!$J$7:$X$7")
    nm(wb, "TK_HdrCost", "TK_Link!$J$8:$X$8")
    header(ws, 9, ["Tokenomics 名稱", "本模型名稱", "說明", "單位", "欄數", "狀態", "Tokenomics 版本", "提交 SHA", "讀取日期"] + [f"值{k + 1}" for k in range(15)])
    r = TK_FIRST
    tail_names = V19B_NAMES + V17_NAMES                                     # v0.1.3 B、v0.1.7 新增名稱放在 NonNV 之後（新列一律加在尾端）
    main_rows = [x for x in snap["rows"] if x["name"] not in tail_names]
    tail_rows = sorted((x for x in snap["rows"] if x["name"] in tail_names), key=lambda x: tail_names.index(x["name"]))
    for row in main_rows + snap.get("nonnv", []) + tail_rows:
        n = len(row["values"])
        our = row.get("our", "TK_" + row["name"])
        vals = [row["name"], our, row["label"], row["unit"], n, row.get("status", "OK"), snap["version"], snap["sha"][:7], date]
        for c, v in enumerate(vals, start=1):
            put(ws, f"{L(c)}{r}", v, F_CALC)
        for k, v in enumerate(row["values"]):
            put(ws, f"{L(TK_VCOL0 + k)}{r}", v, F_IN)
        nm(wb, our, f"TK_Link!$J${r}" + (f":${L(TK_VCOL0 + n - 1)}${r}" if n > 1 else ""))
        r += 1
    for row in snap["pending"]:
        vals = [row["name"], "（Tokenomics 現行版無此名稱；無具名範圍）", "Tokenomics 缺口：見報告", "", 0, row["status"], snap["version"], snap["sha"][:7], date]
        for c, v in enumerate(vals, start=1):
            put(ws, f"{L(c)}{r}", v, F_CALC)
        r += 1
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 50
    ws.freeze_panes = "D10"


def sheet_oai(ctx):
    wb, oa = ctx.wb, ctx.oai
    ws = wb.create_sheet("OAI_Link")
    ov = re.search(r"_(v[\d.]+)\.xlsx$", oa["file"])
    ov = ov.group(1) if ov else "v0.6"
    title(ws, f"OAI_Link — OpenAI {ov} 命題輸出快照（規格 D20；只作並排對照）",
          f"值由 builder 從 OpenAI {ov} 活頁簿的快取值讀出寫入（藍字）。本頁只被 Checks（與 A5 的 HTML）引用，任何計算頁不得引用（Checks 列 builder 掃描結果；tests 每次重驗）。",
          "OpenAI 的 2025 為其實際校準年。v0.1.7 起快照改 OpenAI v0.6.4（其 TK_Link 為 Tokenomics v21.7；v0.1.7–v0.1.8 與本模型同一版，v0.1.9 起本模型為 v21.10，v0.2.6 起為文字資料庫名稱快照，並排時 TPU／Trainium 產出比口徑不同）；v0.1.6 以前為 OpenAI v0.6（Tokenomics v5.26），並排時差異有一部分來自 Tokenomics 版本。")
    meta = [("OpenAI 檔案", oa["file"], "OAI_File"), ("檔案 SHA-256", oa["sha256"], "OAI_SHA256"), ("git 提交（建置時）", oa["commit"], "OAI_Commit"),
            ("讀取日期", ctx.date, "OAI_ReadDate")]
    for i, (lab, v, name) in enumerate(meta):
        put(ws, f"A{4 + i}", lab, F_BOLD)
        put(ws, f"B{4 + i}", v, F_CALC)
        nm(wb, name, f"OAI_Link!$B${4 + i}")
    header(ws, 9, ["OpenAI 名稱", "本模型名稱", "說明", "2025", "2026", "2027", "2028", "2029", "2030", "單位", "OpenAI 位置"])
    for i, row in enumerate(oa["rows"]):
        n = 10 + i
        for c, v in enumerate([row["name"], "OAI_" + row["name"], row["label"]], start=1):
            ws.cell(row=n, column=c, value=v).font = F_CALC
        for k, v in enumerate(row["values"]):
            put(ws, f"{'DEFGHI'[k]}{n}", v, F_IN)
        put(ws, f"J{n}", row["unit"], F_CALC)
        put(ws, f"K{n}", row["ref"], F_NOTE)
        nm(wb, "OAI_" + row["name"], f"OAI_Link!$D${n}:$I${n}")
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 34


def sheet_inputs(ctx, final):
    D, wb = ctx.D, ctx.wb
    ws = wb.create_sheet("Inputs")
    title(ws, "Inputs — 假設輸入（藍字）：值、低、高、標記、依據、區間理由",
          "長表格式：一列一個（參數 × 索引）。Analogy／Assumed 一律附區間（M 欄檢查）；Decision 為定義常數或開關（低＝高＝值）。來源 data/inputs/inp.csv；ID 由 builder/id_registry.json 固定。",
          "引用 OpenAI v0.6 同類參數作 Analogy 者，依據欄寫明「OpenAI v0.6 INP_nnn」與差異。")
    header(ws, 4, INP_COLS)
    for i, r in enumerate(D.inp_rows):
        n = INP_FIRST + i
        vals = [r["id"], r["name"], s(r.get("index")) or "—", r["unit"], None, None, None, r["tag"], r.get("basis"), r.get("range_why"), r.get("note")]
        for c, v in enumerate(vals, start=1):
            ws.cell(row=n, column=c, value=v).font = F_CALC
        for col in "EFG":
            v = final[("Inputs", r["id"], col)]
            put(ws, f"{col}{n}", v, F_IN)
        put(ws, f"L{n}", f"=IF(AND(ISNUMBER($E{n}),ISNUMBER($F{n}),ISNUMBER($G{n})),IF(AND($F{n}<=$E{n},$E{n}<=$G{n}),0,1),0)")
        put(ws, f"M{n}", f'=IF(AND(OR($H{n}="Analogy",$H{n}="Assumed"),OR(NOT(ISNUMBER($F{n})),NOT(ISNUMBER($G{n})))),1,0)')
        put(ws, f"N{n}", r["key"], F_NOTE)
        nm(wb, r["id"], f"Inputs!$E${n}")
    for col, w in zip("ABCDEFGHIJKN", (10, 44, 12, 12, 10, 9, 9, 13, 60, 40, 40, 30)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "E5"


def base_checks(ctx, n_src, n_inp):
    snap = ctx.snap
    tbl = [r["our"] for r in snap.get("nonnv", [])]
    nnv = [x for x in tbl if x.startswith("TK_NNV_")]
    fams = sorted({x.split("_")[2] for x in nnv})
    order = "+".join(f"(TK_NNV_{f}_{a}Lo>TK_NNV_{f}_{a})+(TK_NNV_{f}_{a}>TK_NNV_{f}_{a}Hi)" for f in fams for a in ("Out", "Hold"))
    rows = [
        ("src_rows", "SRC_ANT 列數", "=SUMPRODUCT(--(LEN(SRC_ANT!$A$5:$A$800)>0))", n_src, "eq", "A1 376 列＋A2 新增 3 列（SRC_ANT_377–379）＋v0.1.1 新增 30 列（SRC_ANT_380–409）＋v0.1.6 新增 55 列（SRC_ANT_410–464，正式 S-1）＋v0.1.7 新增 7 列（465–471）＋v0.1.7.1 新增 16 列（472–487）＋v0.1.8 新增 34 列（488–521，S-1/A）＋v0.2.0 新增 71 列（522–592，初步招股說明書與市場資料；593 為融資租賃現值）＋v0.2.1 新增 28 列（594–621，S-1/A 損益表，PL 頁用）"),
        ("src_missing", "SRC_ANT 缺值列數", "=SUM(SRC_ANT!$X$5:$X$800)", 0, "eq", "值、低、高皆空且非定性／文字／日期列"),
        ("src_nosource", "SRC_ANT 缺出處或網址列數", "=SUM(SRC_ANT!$Y$5:$Y$800)", 0, "eq", ""),
        ("src_order", "SRC_ANT 區間順序異常列數", "=SUM(SRC_ANT!$Z$5:$Z$800)", 0, "eq", "低 ≤ 值 ≤ 高"),
        ("src_derived", "SRC_ANT 標記 Derived 但未處理（仍為觀測）列數", "=SUM(SRC_ANT!$AA$5:$AA$800)", 0, "eq", "規則（原 yaml 檔頭）：Derived 列改公式或移入 Inputs"),
        ("inp_rows", "Inputs 列數", "=SUMPRODUCT(--(LEN(Inputs!$A$5:$A$600)>0))", n_inp, "eq", ""),
        ("inp_order", "Inputs 區間順序異常列數", "=SUM(Inputs!$L$5:$L$600)", 0, "eq", "低 ≤ 值 ≤ 高（有三值者）"),
        ("inp_norange", "Inputs Analogy／Assumed 缺區間列數", "=SUM(Inputs!$M$5:$M$600)", 0, "eq", "共同規則第 4 節：Analogy／Assumed 一律給區間"),
        ("tk_ok", "TK_Link 具名範圍已取值名稱數", '=COUNTIF(TK_Link!$F$10:$F$200,"OK")', len(snap["rows"]), "eq", "OpenAI v0.6 同一組 63 名＋A2 新增 5 名（IF_HdrTask、IF_TaskLen、IF_TaskTok*）＋v0.1.2 新增 14 名（L1_RevGW_PQ_VR200 系列等對照名稱）＋v0.1.3 B 新增 23 名（IF_UtilActual、B4_MixPaid、L1_Gap* 等，只對照）"),
        ("tk_nnv", "TK_Link 讀表（非具名）格數：NonNV 18＋PUE 3", f'=COUNTIF(TK_Link!$F$10:$F$200,"{NONNV_STATUS}")', len(tbl), "eq",
         "TPU v7、Trainium3、AMD MI455X × 6 值（規格 D6、D6 r1）；A3 加 Tokenomics Inputs 頁 PUE（低／基準／高）"),
        ("tk_pending", "TK_Link 待 Tokenomics 提供名稱數", f'=COUNTIF(TK_Link!$F$10:$F$200,"{PENDING_NOTE}")', len(snap["pending"]), "eq", ""),
        ("tk_err", "TK_Link 錯誤值格數", "=SUMPRODUCT(--ISERROR(TK_Link!$J$10:$X$200))", 0, "eq", ""),
        ("tk_nnv_order", "TK NonNV 產出比、持有比 低 ≤ 基準 ≤ 高 違反數", "=" + order if order else "=0", 0, "eq", "Tokenomics 快照被改寫時轉 ERR"),
        ("tk_pue_order", "TK PUE 低 ≤ 基準 ≤ 高 違反數", "=(TK_PUE_Lo>TK_PUE)+(TK_PUE>TK_PUE_Hi)", 0, "eq", "A3：PUE 取自 Tokenomics Inputs 頁（非具名）"),
        ("tk_version", "TK 快照：Tokenomics 版本", "=TK_Version", None, "info", "check_tk_snapshot 結果見報告"),
        ("tk_commit", "TK 快照：Tokenomics 提交（checkout HEAD）", "=TK_Commit", None, "info", ""),
        ("oai_isolated", "OAI_Link 被計算頁引用的公式格數（builder 掃描）", ctx.scan["oai_refs"], 0, "eq",
         "規格 D20：只被 Checks 引用；本列為 builder 建置時掃描結果，tests/parity/test_builder.py 每次重驗"),
        ("oai_sha", "OAI_Link：OpenAI 活頁簿 SHA-256", "=OAI_SHA256", None, "info", ""),
        ("e6", "E6：計算頁公式含常數的格數（builder 掃描）", ctx.scan["e6"], 0, "eq",
         "Demand、Revenue（A3 起含 Compute、Cost…）；本列為建置時掃描結果，tests 每次重驗"),
    ]
    return rows


def sheet_checks(ctx, rows):
    wb, reg = ctx.wb, ctx.D.reg
    ws = wb.create_sheet("Checks")
    title(ws, f"Checks — {STAGE} 檢查（公式；結果 ERR 的格數＝CHK_Errors，必須為 0；WARN 只提示）",
          "OK／ERR：比對期望值；WARN：超過門檻只提示（門檻在 Inputs）；INFO：只列示。編號（C##）由 builder/id_registry.json 固定：新檢查取下一個號碼，退役號碼不重用。")
    header(ws, 4, ["編號", "檢查項", "值（公式）", "期望", "結果", "說明"])
    known = reg["CHK"]
    nxt = max([int(v[1:]) for v in known.values()] + [int(x[1:]) for x in reg.get("retired_CHK", [])] + [0]) + 1
    for r_ in rows:
        if r_[0] not in known:
            known[r_[0]] = f"C{nxt:02d}"
            nxt += 1
    keys = {r_[0] for r_ in rows}
    for k in [k for k in known if k not in keys]:
        reg.setdefault("retired_CHK", []).append(known.pop(k))
    rows = sorted(rows, key=lambda r_: int(known[r_[0]][1:]))
    for i, (key, lab, f, exp, kind, note) in enumerate(rows):
        n = 5 + i
        put(ws, f"A{n}", known[key], F_CALC)
        put(ws, f"B{n}", lab, F_CALC)
        put(ws, f"C{n}", f, F_CALC)
        if kind == "warn":
            put(ws, f"D{n}", f"={exp}", F_CALC)
            put(ws, f"E{n}", f'=IF(ISNUMBER(C{n}),IF(ABS(C{n})>D{n},"WARN","OK"),"ERR")')
        else:
            if exp is not None:
                put(ws, f"D{n}", exp, F_CALC)
            if kind == "eq":
                put(ws, f"E{n}", f'=IF(C{n}=D{n},"OK","ERR")')
            elif kind == "tol":
                put(ws, f"E{n}", f'=IF(ISNUMBER(C{n}),IF(ABS(C{n}-D{n})<0.000000001,"OK","ERR"),"ERR")')
            else:
                put(ws, f"E{n}", "INFO")
        put(ws, f"F{n}", note, F_NOTE)
    last = 4 + len(rows)
    put(ws, f"A{last + 2}", "CHK_Errors", F_BOLD)
    put(ws, f"C{last + 2}", f'=COUNTIF($E$5:$E${last},"ERR")')
    nm(wb, "CHK_Errors", f"Checks!$C${last + 2}")
    put(ws, f"A{last + 3}", "CHK_Warnings", F_BOLD)
    put(ws, f"C{last + 3}", f'=COUNTIF($E$5:$E${last},"WARN")')
    nm(wb, "CHK_Warnings", f"Checks!$C${last + 3}")
    ws.column_dimensions["B"].width = 60
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["F"].width = 80
    return {known[r_[0]]: r_[0] for r_ in rows}


def scan(wb):
    """E6 與 OAI_Link 隔離：建置時掃描（tests 另行重驗）。"""
    e6, oai = [], []
    for ws in wb.worksheets:
        if ws.title in CALC_SHEETS:
            e6 += e6_violations(ws)
        if ws.title in ("OAI_Link", "Checks"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and ("OAI_" in c.value or "OAI_Link!" in c.value):
                    oai.append(f"{ws.title}!{c.coordinate}")
    rvs = []                                          # D19：Reverse 只被 Checks 引用（不回饋基準）
    for ws in wb.worksheets:
        if ws.title in ("Reverse", "Checks"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and ("Reverse!" in c.value or "RVS_" in c.value):
                    rvs.append(f"{ws.title}!{c.coordinate}")
    brg = []                                          # v0.1.3 B：Bridge、EtaDiag 唯讀，不被計算頁引用（Checks 除外）
    for ws in wb.worksheets:
        if ws.title in ("Bridge", "EtaDiag", "Checks"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and re.search(r"\b(Bridge|EtaDiag)!|\bETA_", c.value):
                    brg.append(f"{ws.title}!{c.coordinate}")
    return dict(e6=len(e6), e6_cells=e6, oai_refs=len(oai), oai_cells=oai, rvs_refs=len(rvs), rvs_cells=rvs, bridge_refs=len(brg), bridge_cells=brg)


def weekly_px(wb):
    """每週換價（../tools/weekly_px/README.md；2026-12-21 接入）：現價 mkt_px 與五家同業收盤換成 markets/prices/closes_latest.csv 的最新收盤。
    輸入表保留 2026-11-20 錨點；換價清單 px_inputs.json。最新收盤與錨點相同時什麼都不動。發行價 ipo_px 不隨市價變動。"""
    sys.path.insert(0, str(ROOT.parent / "tools" / "weekly_px"))
    import hook  # noqa: E402
    log = hook.apply(wb, "anthropic")
    # SRC_ANT 換過價的列，日期序列值（J 欄）跟著期間（I 欄）
    ws = wb["SRC_ANT"]
    for x in log:
        if x[0] == "SRC_ANT" and x[2] == "date" and x[1].startswith("I"):
            ws["J" + x[1][1:]].value = dt.datetime.fromisoformat(x[3])
    return log


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tk-dir", required=True, type=Path)
    ap.add_argument("--tk-source", choices=("snapshot", "snapshot-baseline", "xlsx"), default="snapshot",
                    help="TK_Link 來源：snapshot＝Tokenomics 文字資料庫名稱快照（現行；預設）；snapshot-baseline＝v22.6 基線快照；xlsx＝舊做法（讀 model/CURRENT 活頁簿）")
    ap.add_argument("--oai-xlsx", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--date", default=dt.date.today().isoformat())
    ap.add_argument("--oai-commit", default="", help="OAI_Link 記錄的提交（每週換價沿用現行成品的值；空白＝目前 HEAD）")
    ap.add_argument("--no-lo", action="store_true", help="略過 LibreOffice 重算（輸出無快取值；僅供除錯）")
    a = ap.parse_args()
    D = Data()
    snap = read_snapshot(a.tk_dir, source=a.tk_source)
    snap["nonnv"] = read_nonnv(a.tk_dir, source=a.tk_source)
    oai = read_oai(a.oai_xlsx)
    if a.oai_commit:
        oai["commit"] = a.oai_commit
    outdir = ROOT / "build_out"
    outdir.mkdir(parents=True, exist_ok=True)
    a.out.parent.mkdir(parents=True, exist_ok=True)

    defaults = {}
    for r in D.src_rows:
        f = DERIVED.get(r["key"])
        defaults[("SRC_ANT", r["id"], "E")] = D.fill(f) if f else blank(r["value"])
        defaults[("SRC_ANT", r["id"], "F")] = None if f else blank(r["lo"])
        defaults[("SRC_ANT", r["id"], "G")] = None if f else blank(r["hi"])
    for r in D.inp_rows:
        for col, k in zip("EFG", ("value", "lo", "hi")):
            defaults[("Inputs", r["id"], col)] = blank(r.get(k))
    # 2026-12-19 起不再讀前一版 xlsx（原 --base／Excel 優先）：輸入只由 data/inputs/*.csv 決定
    final = dict(defaults)

    wb = openpyxl.Workbook()
    ctx = Ctx(wb, D, snap, oai, a.date)
    summary = dict(src=len(D.src_rows), inp=len(D.inp_rows), tk_ok=len(snap["rows"]), tk_nnv=len(snap["nonnv"]), tk_pending=len(snap["pending"]))
    sheet_readme(ctx, summary)
    sheet_src(ctx, final)
    sheet_tk(ctx)
    sheet_oai(ctx)
    sheet_inputs(ctx, final)
    mods = [importlib.import_module(m) for m in STAGE_MODULES if (HERE / f"{m}.py").exists()]
    for m in mods:
        m.build(ctx)
    left = [f"{ws.title}!{c.coordinate}" for ws in wb.worksheets for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=") and "«" in c.value]
    if left:
        sys.exit(f"未解析的列鍵記號（«…»）{len(left)} 格：{left[:10]}")
    ctx.scan = scan(wb)
    rows = base_checks(ctx, len(D.src_rows), len(D.inp_rows))
    for m in mods:
        rows += m.checks(ctx)
    ids = sheet_checks(ctx, rows)
    preserve.write_defaults(wb, final)
    D.save_registry()
    weekly_px(wb)
    raw = Path(tempfile.mkdtemp()) / a.out.name
    wb.save(raw)
    if a.no_lo:
        raw.replace(a.out)
    else:
        shutil.move(str(lo_recalc(raw, Path(tempfile.mkdtemp()))), str(a.out))  # 跨磁碟可用（/tmp 可能與工作目錄不同磁碟）
    json.dump(dict(summary, stage=STAGE, modules=[m.__name__ for m in mods], tk_file=snap["file"], tk_sha=snap["sha"], oai_file=oai["file"],
                   oai_sha256=oai["sha256"], oai_commit=oai["commit"], scan={k: v for k, v in ctx.scan.items()}, checks=ids),
              open(outdir / "build_summary.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("saved", a.out, summary, "E6", ctx.scan["e6"], "OAI refs", ctx.scan["oai_refs"])


if __name__ == "__main__":
    main()
