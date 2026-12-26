"""AI 算力地圖（2026-11-16 前稱 AI 投資地圖）— 產生資料活頁簿 dist/<日期>_AI算力地圖_資料_v<版本>.xlsx（事實與判斷的權威位置）。

讀：
  data/tokenomics_snapshot_v*.json   Tokenomics 官方取數快照（每 GW 金額；取版號最新一份）
  data/models_extract.json           各公司模型估值欄位（extract_models.py 產生，附來源儲存格）
  data/universe_ai_semis_v*.csv      AI半導體 候選母體（取版號最新一份）
  data/prices.csv                    最近收盤價
  data/inputs/judgement.csv          判斷輸入與說明文字的唯一一處（inputs_csv.py）
  upstream.py                        每 GW 設備拆分、設備與廠房占比、說明文字用到的份額：每次重建直接讀上游成品現行版
寫：一本活頁簿；黃底＝判斷輸入（檢視用；要改請改 CSV），其餘為抄錄值或公式。

用法：python3 markets/invest_map/build_xlsx.py [--inputs <CSV>]
之後：LibreOffice 重算（build_html.py 會自動做），再產生網站。
"""
import csv
import glob
import json
import os
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import inputs_csv      # noqa: E402
import upstream as UP  # noqa: E402

VERSION = "v0.6.101"
DATE = "20261226"
OUT = os.path.join(HERE, "dist", f"{DATE}_AI算力地圖_資料_{VERSION}.xlsx")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="1F3A5F")
HFONT = Font(color="FFFFFF", bold=True)
BLUE = Font(color="0000CC")
WRAP = Alignment(wrap_text=True, vertical="top")


def load(name):
    with open(os.path.join(HERE, "data", name), encoding="utf-8") as f:
        return json.load(f)


def latest(pattern):
    return UP.newest("markets/invest_map/data/" + pattern)     # 依版號排序（v0.10 在 v0.9 之後）


TK = load(os.path.basename(latest("tokenomics_snapshot_v*.json")))
MX = load("models_extract.json")


def tkv(name, gen=None, case="基準"):
    it = TK["items"][name]
    if gen:
        return it["values"][gen][case], it["cells"][gen][case]
    return it["values"], it["cell"]


def tkr(name, side):
    it = TK["items"][name]
    return it["range"][side], it["range"]["cells"][side]


COMPANY_META = {
    # 代號：(公司, 掛牌, 幣別, 模型資料夾)
    "NVDA": ("NVIDIA", "美", "USD", "nvidia"), "AVGO": ("Broadcom", "美", "USD", "avgo"),
    "CBRS": ("Cerebras", "美", "USD", "cbrs"),
    "000660": ("SK 海力士", "韓", "KRW", "skhynix"), "005930": ("三星電子", "韓", "KRW", "samsung"),
    "MU": ("美光", "美", "USD", "micron"), "2330": ("台積電", "台", "TWD", "tsmc"),
    "ANET": ("Arista", "美", "USD", "arista"), "300308": ("中際旭創", "中", "CNY", "innolight"),
    "2308": ("台達電", "台", "TWD", "delta"), "2382": ("廣達", "台", "TWD", "quanta"),
    "4062": ("Ibiden", "日", "JPY", "ibiden"), "6857": ("Advantest", "日", "JPY", "advantest"),
    "6146": ("Disco", "日", "JPY", "disco"),
    "MSFT": ("Microsoft", "美", "USD", "microsoft"), "AMZN": ("Amazon", "美", "USD", "amazon"),
    "GOOGL": ("Alphabet", "美", "USD", "alphabet"), "ORCL": ("Oracle", "美", "USD", "oracle"),
    "META": ("Meta", "美", "USD", "meta"), "SPCX": ("SpaceX", "美", "USD", "spacex"),
    "CRWV": ("CoreWeave", "美", "USD", "coreweave"), "NBIS": ("Nebius", "美", "USD", "nebius"),
    "WYFI": ("WhiteFiber", "美", "USD", "whitefiber"),
    "00100": ("MiniMax", "港", "HKD", "minimax"), "02513": ("智譜", "港", "HKD", "zhipu"),
    "OpenAI": ("OpenAI", "未上市", "USD", "openai"), "Anthropic": ("Anthropic", "美", "USD", "anthropic"),
}

# 其餘個股的公司名、掛牌、次產業取自候選母體
CCY_BY_LISTING = {"美": "USD", "台": "TWD", "日": "JPY", "韓": "KRW", "中": "CNY", "荷": "EUR", "港": "HKD", "瑞士": "CHF"}  # 瑞士：2026-11-17 ABB


# 不在候選母體內（算力買賣方）的公司 → 次產業
SEG_OF = {"AMZN": "AI 雲端平台", "MSFT": "AI 雲端平台", "GOOGL": "AI 雲端平台", "ORCL": "AI 雲端平台", "SPCX": "AI 雲端平台",
          "META": "AI 模型商", "OpenAI": "AI 模型商", "Anthropic": "AI 模型商", "00100": "AI 模型商", "02513": "AI 模型商",
          "CRWV": "Neocloud（GPU 租賃）", "NBIS": "Neocloud（GPU 租賃）", "WYFI": "Neocloud（GPU 租賃）"}


def _add_semis():
    import extract_models
    with open(latest("universe_ai_semis_v*.csv"), encoding="utf-8") as f:
        uni = {r["代號"]: r for r in csv.DictReader(f)}
    for tk in COMPANY_META:
        if tk in uni:
            SEG_OF[tk] = uni[tk]["次產業"]
    for tk, folder in extract_models.SEMIS_V2:
        u = uni[tk]
        if tk in COMPANY_META:
            continue
        COMPANY_META[tk] = (u["公司"], u["掛牌"], CCY_BY_LISTING[u["掛牌"]], folder)
        SEG_OF[tk] = u["次產業"]


_add_semis()
_UF = latest("universe_ai_semis_v*.csv")
with open(_UF, encoding="utf-8") as _f:
    _u = list(csv.DictReader(_f))
UNI_VER, UNI_N, UNI_SEG = re.search(r"_(v[\d.]+)\.csv$", _UF).group(1), len(_u), len({r["次產業"] for r in _u})


def text_vars(p, sh, x, eq, fac, refs):
    """說明文字可用的名稱 → 上游現值（refs.csv 的鍵另外併入）。"""
    v = x["VR200"]
    n = UP.S
    pwliq = (UP.yr4("SIF_PwrMkt_Base") + UP.yr4("SIF_LiqMkt_Base")) / eq["it"]
    d28 = refs["hbm_skh28"] - refs["hbm_ss28"]
    e = sorted(eq["share"].values())
    out = dict(refs)
    out.update(m_hbm=v["hbm"], m_lp=v["lpddr"], m_nand=v["nand"], mem_lo=x["mem_lo"], abf=p["abf_base"], abf_lo=p["abf_lo"], abf_hi=p["abf_hi"],
               pcb=v["pcb"], pwliq=pwliq, eq_ai=eq["ai_usd"]["基準"], eq_it=eq["it"], eq_sh=eq["ai"]["基準"], eq_lo=eq["ai"]["低"], eq_hi=eq["ai"]["高"],
               eq_all=eq["share"]["B"], eq_all_lo=e[0], eq_all_hi=e[-1], ant_q3x=refs["ant_q3"] * 10, oa_rrx=MX["OpenAI"]["pxq"]["rev_c3"]["value"] * 10,
               **{"f_" + k: fac[k] for k in ("dist", "ups", "cool", "gen", "pc")}, f_share=fac["pc"] / fac["tot"], f_it=fac["pc"] / v["it"],
               oa_rr=MX["OpenAI"]["pxq"]["rev_c3"]["value"], ant_rr=refs["ant_q3"] * 4, spcx_fcf=MX["SPCX"]["cash"]["values"][0][1],
               hbm_tie="與三星相近" if abs(d28) <= 0.03 else (f"仍領先三星 {d28:.0%}" if d28 > 0 else f"落後三星 {-d28:.0%}"))
    return out


def spacex_text(p, chain, fcf):
    """SpaceX 歸類說明：資金來源依五年自由現金流正負換句；「改歸 GPU 租賃會差幾分」由權重與兩個環節的分數算出。"""
    irr = {i: p[f"s_irr{i}"] for i in (1, 2, 3)}
    a, b = (chain[k] for k in ("AI 雲端平台", "Neocloud（GPU 租賃）"))
    d = p["w_irr"] * (irr[int(a["不可替代性（1–3）"])] - irr[int(b["不可替代性（1–3）"])]) / 2 + p["w_vc"] * (int(a["分量分規則"]) - int(b["分量分規則"]))
    fund = (f"擴產靠上市募資與舉債，衛星網路現金流不足以支應（五年自由現金流估 −${-fcf:.0f}B）。" if fcf < 0
            else f"五年自由現金流估 +${fcf:.0f}B，擴產可由自有現金流支應。")
    return {"spcx_fund": fund, "spcx_alt": f"若歸為 GPU 租賃，地位分數會{'低' if d > 0 else '高'} {abs(d):.1f} 分。"}


def published_ledger():
    """已發布的 Tokenomics 名稱快照裡的 token 帳倍數；只用來在方法頁說明與採用值的差別。"""
    d = json.load(open(UP.newest("tools/nomics_pages/data/tokenomics_names_snapshot_v*.json"), encoding="utf-8"))
    return float(d["items"]["L1_TokLedger_2026Q2"]["values"])


def hdr(ws, cols, widths):
    for j, (c, w) in enumerate(zip(cols, widths), 1):
        cell = ws.cell(1, j, c)
        cell.fill, cell.font, cell.alignment = HDR, HFONT, WRAP
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B2"


def src(d):
    if d is None:
        return ""
    if d.get("cell"):
        return f"{d['file']} {d['cell']}"
    return d.get("source", "")


def main():
    import argparse
    ap = argparse.ArgumentParser(description="產生 AI 算力地圖資料活頁簿")
    ap.add_argument("--inputs", default=os.path.join(HERE, "data", "inputs", "judgement.csv"),
                    help="判斷輸入表 CSV（預設 data/inputs/judgement.csv）")
    a = ap.parse_args()
    J = inputs_csv.load(a.inputs)
    PV = {k: d["值"] for k, d in J["參數"].items()}
    for tk, d in J["地位"].items():      # 公司層級覆寫次產業（候選母體檔不動）
        if "地圖次產業" in d:
            SEG_OF[tk] = d["地圖次產業"]
    miss = sorted(set(COMPANY_META) ^ set(J["地位"]))
    if miss:
        raise SystemExit(f"公司清單與輸入表「地位」不一致：{miss}")
    print("判斷輸入：", os.path.relpath(a.inputs), {k: len(v) for k, v in J.items()})
    SH, SX = UP.shares((PV["abf_lo"], PV["abf_base"], PV["abf_hi"]))
    EQ, FAC, REFS = UP.equipment(), UP.facility(), UP.refs()
    TV = text_vars(PV, SH, SX, EQ, FAC, REFS)
    TV.update(spacex_text(PV, J["價值鏈"], TV["spcx_fcf"]))
    wb = openpyxl.Workbook()

    # ============ README
    ws = wb.active
    ws.title = "README"
    lines = [
        f"AI 算力地圖 資料活頁簿 {VERSION}（{DATE}）",
        "用途：AI 算力地圖網站（markets/invest_map/dist/index.html）的唯一數字來源。網站只呈現本活頁簿重算後的值。",
        "三個視角：(1) 供應鏈地圖＝「價值鏈」頁＋Tokenomics 每 GW 金額；(2) 產業地位＝「地位」頁；(3) 可投資性＝「估值」頁。",
        "黃底＝判斷輸入（檢視用；要改請改 data/inputs/judgement.csv 後重建）。藍字＝自各模型或上游抄錄的值，旁欄註明來源儲存格。其餘為公式。",
        f"Tokenomics：{TK['source']['file']}（commit {TK['source']['commit'][:7]}；擷取 {TK['source']['extractedAt']}）",
        f"上游：{os.path.basename(UP.BRIDGE)}、{os.path.basename(UP.EQUIP)}、Siliconomics {UP.SIL['source']['version']}、Wattonomics {UP.WAT['source']['version']}。",
        "公司模型：company-models 各公司 dist/*.xlsx（extract_models.py 抽數）。",
        f"候選母體 {UNI_VER}：{UNI_N} 家、{UNI_SEG} 個次產業，另加算力買賣方 {len(COMPANY_META) - UNI_N} 家，共 {len(COMPANY_META)} 家。",
        "收支關卡：算力買賣方看五年自由現金流合計是否為負；其他公司看 A、B、C 三情境各年淨利（記憶體三家為自由現金流）是否有任一年為負。不通過表示有虧損年或現金缺口；"
        "評價為買進以上（或未估值）者最終分級改為「收支不足」，評價為中立以下者維持原評價。",
        "可投資性：中心價＝最新一份個股模型的加權目標價（DCF 與同業倍數各半）；中心空間＝中心價 ÷ 最新收盤 − 1，依五級規則（>+50% 強力買進、+25～+50% 買進、−25～+25% 中立、−50～−25% 放空、<−50% 強力放空）。"
        "悲觀情境空間＝C 情境 DCF 每股價值 ÷ 最新收盤 − 1，只用 DCF。",
        "本活頁簿是研究整理，不是投資建議；各模型的方法與假設見各自 README 與 Val／摘要頁。",
    ]
    for i, t in enumerate(lines, 1):
        ws.cell(i, 1, t).alignment = WRAP
    ws.column_dimensions["A"].width = 140

    # ============ 參數
    wp = wb.create_sheet("參數")
    hdr(wp, ["名稱", "值", "說明"], [16, 10, 50])
    for i, (k, d) in enumerate(J["參數"].items(), 2):
        wp.cell(i, 1, k)
        wp.cell(i, 2, d["值"]).fill = YELLOW
        wp.cell(i, 3, d["note"])
        wb.defined_names[k] = openpyxl.workbook.defined_name.DefinedName(k, attr_text=f"參數!$B${i}")

    # ============ Tokenomics 每 GW
    wt = wb.create_sheet("每GW")
    hdr(wt, ["項目", "世代", "低", "基準", "高", "單位", "Tokenomics 名稱", "來源儲存格（基準）"],
        [34, 12, 10, 10, 10, 14, 26, 40])
    r = 2
    for name, label in (("IF_CapexIT", "每 GW 資本支出：IT 設備"), ("IF_CapexFacility", "每 GW 資本支出：設施（電力、機房、冷卻）"),
                        ("IF_CapexTotal", "每 GW 資本支出：合計"), ("IF_HoldEcon", "每 GW 年經濟持有成本")):
        for gen in ("GB300 NVL72", "VR200 NVL72"):
            it = TK["items"][name]
            vals = it["values"][gen]
            wt.cell(r, 1, label)
            wt.cell(r, 2, gen.split()[0])
            for j, case in enumerate(("低成本", "基準", "高成本"), 3):
                c = wt.cell(r, j, vals[case])
                c.font = BLUE
            wt.cell(r, 6, it["unit"] if name != "IF_HoldEcon" else "$B/GW/年")
            wt.cell(r, 7, name)
            wt.cell(r, 8, it["cells"][gen]["基準"])
            if name == "IF_HoldEcon" and gen.startswith("VR200"):
                r_hold = r
            r += 1
    # v0.6.22（Andy 2026-11-03）：回本比值＝2027 VR200 每 GW 年營收 ÷ 年持有成本；營收以 OpenAI 2026 Q2 實收校準。
    # 不再列 2025 機隊比值與「實際 L ÷ 所需 L」（讀者不知道 L 的定義；2025 已過時）。
    # 校準：模型 P×Q 用 TK 推出的 token 量，約為實收對應量的 1.87 倍（token 帳 GW 路線）→ 改以實收營收 ÷ 上線 GW
    #       乘上 VR200 相對機隊的每 GW 付費產能倍數；再以牌價年變化率 g 推到 2027。
    OX = MX["OpenAI"]["pxq"]
    def put(label, gen, vals, unit, name, src, fmt=None):
        nonlocal_r = put.r
        wt.cell(nonlocal_r, 1, label)
        wt.cell(nonlocal_r, 2, gen)
        for j, x in zip((3, 4, 5), vals):
            if x is None:
                continue
            c = wt.cell(nonlocal_r, j, x)
            if not (isinstance(x, str) and x.startswith("=")):
                c.font = BLUE
        wt.cell(nonlocal_r, 6, unit)
        wt.cell(nonlocal_r, 7, name)
        wt.cell(nonlocal_r, 8, src)
        put.r += 1
        return nonlocal_r
    put.r = r
    TOK, TOK_SRC = PV["tok_ledger"], "參數 tok_ledger（修正後的值，上游更新待發布）"
    if "L1_TokLedger_2026Q2" in TK["items"] and tkv("L1_TokLedger_2026Q2")[0] <= PV["tok_ledger_max"]:
        TOK, TOK_SRC = tkv("L1_TokLedger_2026Q2")[0], "Tokenomics 快照 L1_TokLedger_2026Q2"
    v, cell = tkv("L1_RevGW_PQ_VR200")
    r_pq = put("VR200 每 GW 營收 P×Q：模型值（校準前；m＝2026 Q2、2026 牌價）", "VR200",
               (tkr("L1_RevGW_PQ_VR200", "低")[0], v, tkr("L1_RevGW_PQ_VR200", "高")[0]), "$B/GW/年",
               "L1_RevGW_PQ_VR200", cell + "（低／高＝利用率 0.30／0.65）")
    r_rev = put("OpenAI 2026 Q2 年化營收", "機隊", (None, OX["rev"]["value"], None), "$B",
                "OpenAI 模型", f'{OX["rev"]["file"]} {OX["rev"]["cell"]}')
    g = OX["gw"]
    r_gw = put("OpenAI 2026 Q2 平均上線 GW（低／基準／高）", "機隊", tuple(x["value"] for x in g), "GW",
               "OpenAI 模型", f'{g[0]["file"]} {g[0]["cell"]}／{g[1]["cell"]}／{g[2]["cell"]}（Fairwater 分配 0.4／0.65／0.9）')
    r_rgw = put("實收每上線 GW 年營收", "機隊", tuple(f"=$D${r_rev}/{c}{r_gw}" for c in "CDE"), "$B/GW/年",
                "[Derived]", "＝年化營收 ÷ 平均上線 GW（C 欄 GW 低 → 每 GW 營收高）")
    r_cf = put("機隊每 GW 付費產能（世代加權、含生產折減）", "機隊", (None, OX["cap_fleet"]["value"], None), "M tok/GW/年",
               "OpenAI 模型", f'{OX["cap_fleet"]["file"]} {OX["cap_fleet"]["cell"]}（世代組合 V1：Hopper 35%、GB200 27.5%、GB300 27.5%、VR200 5%、其他 5%）')
    r_cv = put("VR200 每 GW 付費產能", "VR200", (None, OX["cap_vr200"]["value"], None), "M tok/GW/年",
               "OpenAI 模型（TK 快照）", f'{OX["cap_vr200"]["file"]} {OX["cap_vr200"]["cell"]}')
    r_dv = put("VR200 生產折減（採用）", "VR200", (None, OX["derate_vr200"]["value"], None), "倍",
               "OpenAI 模型", f'{OX["derate_vr200"]["file"]} {OX["derate_vr200"]["cell"]}')
    r_mult = put("VR200 ÷ 機隊 每 GW 有效產能倍數", "VR200", (None, f"=D{r_cv}*D{r_dv}/D{r_cf}", None), "倍",
                 "[Derived]", "VR200 產能 × 折減 ÷ 機隊加權產能")
    r_cal26 = put("VR200 每 GW 營收：2026 Q2 實收校準", "VR200", tuple(f"={c}{r_rgw}*$D${r_mult}" for c in "CDE"), "$B/GW/年",
                  "[Derived]", "＝實收每上線 GW 年營收 × 產能倍數（假設每 token 實收單價各世代相同）")
    r_k = put("校準係數：模型值 ÷ 實收校準值", "VR200", (None, f"=D{r_pq}/D{r_cal26}", None), "倍",
              "[Derived]", "模型 token 量約為實收對應量的倍數")
    r_px = put("牌價係數：2026 Q2 → 2027（(1+g)^年數）", "—",
               ("=(1+px_g_lo)^px_dt", "=(1+px_g)^px_dt", "=(1+px_g_hi)^px_dt"), "倍",
               "參數 px_g／px_g_lo／px_g_hi／px_dt", "g 抄錄 Tokenomics v22.0 Cap_In!C226:E226（−9%／−20%／+5%；以壽命期價格係數回算核對）")
    r_rev27 = put("VR200 每 GW 年營收：2027 預估（校準後）", "VR200",
                  (f"=$D${r_cal26}*C{r_px}", f"=$D${r_cal26}*D{r_px}", f"=$D${r_cal26}*E{r_px}"), "$B/GW/年",
                  "[Derived]", "＝2026 Q2 校準值 × 牌價係數（低／高只動 g）")
    r_ratio = put("每 GW 年營收 ÷ 年持有成本：2027 VR200", "VR200",
                  (f"=C{r_rev27}/$D${r_hold}", f"=D{r_rev27}/$D${r_hold}", f"=E{r_rev27}/$D${r_hold}"), "倍",
                  "[Derived]", "持有成本＝IF_HoldEcon VR200 基準（年金化，WACC 10%）；低／高只動 g")
    v, cell = tkv("L1_LTotalDisc")
    r_l = put("壽命期價格係數（折現；6 年）", "—",
              (tkr("L1_LTotalDisc", "低")[0], v, tkr("L1_LTotalDisc", "高")[0]), "倍", "L1_LTotalDisc", cell)
    r_life = put("每 GW 年營收 ÷ 年持有成本：VR200 6 年壽命期平均", "VR200",
                 (None, f"=D{r_rev27}*D{r_l}/D{r_hold}", None), "倍",
                 "[Derived]", "＝2027 預估 × 壽命期價格係數 ÷ 持有成本（以 2027 為第一年，與頁首口徑一致；TK L1_RevGW_PQ_VR200_Life 同算法、起點為 2026 牌價）")
    # 首年營收區間：同一個規格上限 r_pq，除以兩本 token 帳（OpenAI 模型 r_k＝上緣；Tokenomics＝下緣），再乘牌價係數
    r_tok = put("規格推得的 token 量 ÷ 實收對應量：Tokenomics 帳", "VR200", (None, TOK, None), "倍", "L1_TokLedger_2026Q2", TOK_SRC)
    r_rng = put("VR200 每 GW 年營收：2027 首年區間", "VR200", (f"=D{r_pq}/D{r_tok}*D{r_px}", None, f"=D{r_pq}/D{r_k}*D{r_px}"), "$B/GW/年",
                "[Derived]", "＝規格上限 ÷ token 帳倍數 × 牌價係數；低＝Tokenomics 帳、高＝OpenAI 模型帳")
    r_fy = put("首年營收 ÷ 年持有成本：區間", "VR200", (f"=C{r_rng}/$D${r_hold}", None, f"=E{r_rng}/$D${r_hold}"), "倍", "[Derived]", "")
    put("壽命期平均營收 ÷ 年持有成本：區間", "VR200", (f"=C{r_fy}*$D${r_l}", None, f"=E{r_fy}*$D${r_l}"), "倍", "[Derived]", "＝首年倍數 × 壽命期價格係數（L1_LTotalDisc）")
    # VR200 對 GB300 的產能倍數（回本是否成立的關鍵條件）
    put("VR200 ÷ GB300 每 GW 有效產能倍數", "VR200",
        (None, f"=D{r_cv}*D{r_dv}/({OX['cap_gb300']['value']}*{OX['derate_gb300']['value']})", None), "倍", "[Derived]",
        f"{OX['cap_gb300']['file']} {OX['cap_gb300']['cell']}、{OX['derate_gb300']['cell']}")
    r_mgb = put.r - 1
    # 壓力測試：首年營收上下緣都算，不只算上緣
    put("首年營收 ÷ 年持有成本：產能只等於 GB300", "VR200", (f"=C{r_fy}/$D${r_mgb}", None, f"=E{r_fy}/$D${r_mgb}"), "倍", "[Derived]", "＝首年倍數 ÷ VR200 對 GB300 的產能倍數")
    put("首年營收 ÷ 年持有成本：持有成本在高端", "VR200", (f"=C{r_rng}/$E${r_hold}", None, f"=E{r_rng}/$E${r_hold}"), "倍", "[Derived]", "＝首年營收 ÷ 高成本情境的年持有成本")
    # 單因子敏感度（敏感度先於基準）
    rs = put.r + 1
    wt.cell(rs, 1, "單因子敏感度：2027 VR200 每 GW 年營收 ÷ 年持有成本（一次只動一個輸入）").font = openpyxl.styles.Font(bold=True)
    wt.cell(rs, 3, "低端")
    wt.cell(rs, 4, "基準")
    wt.cell(rs, 5, "高端")
    put.r = rs + 1
    sens = []
    sens.append(put("token 帳改用 Tokenomics", "敏感度", (f"=C{r_fy}", f"=D{r_ratio}", None), "倍", "L1_TokLedger_2026Q2", TOK_SRC))
    sens.append(put("牌價年變化率 g（−20%／−9%／+5%）", "敏感度", (f"=C{r_ratio}", f"=D{r_ratio}", f"=E{r_ratio}"), "倍", "[Derived]", "Tokenomics Cap_In!C226:E226"))
    lo_h = TK["items"]["IF_HoldEcon"]["values"]["VR200 NVL72"]["高成本"]
    hi_h = TK["items"]["IF_HoldEcon"]["values"]["VR200 NVL72"]["低成本"]
    sens.append(put("VR200 持有成本（高成本／基準／低成本）", "敏感度",
                    (f"=D{r_rev27}/{lo_h}", f"=D{r_ratio}", f"=D{r_rev27}/{hi_h}"), "倍", "IF_HoldEcon VR200",
                    f"高成本 {lo_h:.2f}／低成本 {hi_h:.2f}（$B/GW/年）"))
    sens.append(put("OpenAI 2026 Q2 平均上線 GW（2.35／2.26／2.17）", "敏感度",
                    (f"=E{r_cal26}*D{r_px}/$D${r_hold}", f"=D{r_ratio}", f"=C{r_cal26}*D{r_px}/$D${r_hold}"), "倍",
                    "OpenAI 模型 PxQ!F46:H46", "GW 高 → 每 GW 實收營收低"))
    cg, dg = OX["cap_gb300"], OX["derate_gb300"]
    sens.append(put("VR200 每 GW 產能（只等於 GB300／TK 規格）", "敏感度",
                    (f"=$D${r_rgw}*{cg['value']}*{dg['value']}/$D${r_cf}*D{r_px}/$D${r_hold}", f"=D{r_ratio}", None), "倍",
                    "OpenAI 模型（TK 快照）", f"{cg['file']} {cg['cell']}、{dg['cell']}：GB300 產能 × 折減；VR200 產能來自 TK 規格（NVIDIA 公布值推得，出貨前未經實測）"))
    rc, gc, ch = OX["rev_c3"], OX["gw_c3"], OX["cap_fleet_handoff"]
    sens.append(put("校準營收改用 9 月底 run-rate（口徑三：50 ÷ 4.6 GW）", "敏感度",
                    (f"={rc['value']}/{gc['value']}*$D${r_mult}*D{r_px}/$D${r_hold}", f"=D{r_ratio}", None), "倍",
                    "OpenAI 模型", f"{rc['file']} {rc['cell']}、{gc['cell']}（Assumed 年底 GW）"))
    sens.append(put("機隊世代組合改用交接檔（Hopper 25%、GB200 45%、GB300 25%、VR200 5%）", "敏感度",
                    (f"=$D${r_rgw}*D{r_cv}*D{r_dv}/{ch['value']}*D{r_px}/$D${r_hold}", f"=D{r_ratio}", None), "倍",
                    "OpenAI 模型 4.1 節", f"{ch['file']} {ch['cell']}"))
    r_sens_min = put("敏感度區間（上列各情境的最小／最大）", "敏感度",
                     (f"=MIN(C{sens[0]}:E{sens[-1]})", f"=D{r_ratio}", f"=MAX(C{sens[0]}:E{sens[-1]})"), "倍",
                     "[Derived]", "由首年上緣起算")
    put("敏感度區間：由首年下緣起算", "敏感度", (f"=MIN(C{sens[1]}:E{sens[-1]})*C{r_fy}/D{r_ratio}", None, f"=MAX(C{sens[1]}:E{sens[-1]})*C{r_fy}/D{r_ratio}"), "倍",
        "[Derived]", "上列各情境（token 帳除外）的比例套到首年下緣")
    r = put.r
    TK_ROWS = r

    # ============ 價值鏈
    wv = wb.create_sheet("價值鏈")
    hdr(wv, ["層級", "次產業", "卡片說明", "占 IT 比例（VR200）", "每 GW 金額（VR200，$B）", "占 IT 比例（GB300）", "每 GW 金額（GB300，$B）",
             "級距用比例", "不可替代性（1–3）", "分量分規則", "價值鏈分量分", "依據"], [14, 22, 40, 10, 12, 10, 12, 10, 12, 10, 12, 70])
    GRADE = {**SH["VR200"], "電源與散熱": TV["pwliq"], "設備與材料": EQ["ai"]["基準"], "機房電力與冷卻": TV["f_it"]}
    SEGROW = {}
    for i, (name, d) in enumerate(J["價值鏈"].items(), 2):
        SEGROW[name] = i
        wv.cell(i, 1, d["label"])
        wv.cell(i, 2, name)
        wv.cell(i, 3, UP.render(d["卡片說明"], TV)).alignment = WRAP
        if name in SH["VR200"]:
            for c, gen, row in ((4, "VR200", 3), (6, "GB300", 2)):     # 每GW 頁第 2、3 列＝IF_CapexIT GB300、VR200
                wv.cell(i, c, SH[gen][name]).font = BLUE
                wv.cell(i, c + 1, f"={get_column_letter(c)}{i}*每GW!$D${row}")
        if name in GRADE:
            wv.cell(i, 8, GRADE[name]).font = BLUE
        wv.cell(i, 9, d["不可替代性（1–3）"]).fill = YELLOW
        rule = d["分量分規則"]
        wv.cell(i, 10, rule if rule == "依占比" else int(rule)).fill = YELLOW
        if rule == "依占比" and name not in GRADE:
            raise SystemExit(f"{name} 沒有占比，不能用「依占比」")
        wv.cell(i, 11, f'=IF(J{i}="依占比",IF(H{i}>=0.2,100,IF(H{i}>=0.1,75,IF(H{i}>=0.05,50,25))),J{i})')
        wv.cell(i, 12, UP.render(d["依據"], TV)).alignment = WRAP

    # ============ 上游（說明文字用到的上游數字與敏感度，供網頁條件判斷）
    wx = wb.create_sheet("上游")
    hdr(wx, ["名稱", "值", "說明"], [18, 14, 80])
    XV = [("sh_mem_lo", TV["mem_lo"], "VR200 記憶體占 IT 設備：NAND 取低值（每架金額依橋接表 In 頁 nand 低值，少掉的部分回到伺服器組裝殘差）"),
          ("sh_nand", TV["m_nand"], "VR200 機架內 NAND 占 IT 設備（Assumed）"), ("sh_hbm", TV["m_hbm"], "VR200 HBM 占 IT 設備"),
          ("nand_lo", SX["nand_lo"], "機架內 NAND 每架金額 低（US$M）"), ("nand_base", SX["nand_base"], "同上 基準"), ("nand_hi", SX["nand_hi"], "同上 高"),
          ("mem_vc_lo", UP.grade(TV["mem_lo"]), "NAND 取低值時記憶體的價值鏈分量分"),
          ("abf_lo", PV["abf_lo"], "ABF 占 IT 低"), ("abf_base", PV["abf_base"], "基準"), ("abf_hi", PV["abf_hi"], "高"),
          ("pcb", TV["pcb"], "VR200 高速 PCB 占 IT"), ("pwliq", TV["pwliq"], "AI 電源＋液冷 ÷ AI IT 資本支出（2027）"),
          ("eq_lo", TV["eq_lo"], "設備占比（直接服務 AI 的部分）AI 歸屬比例取低值"), ("eq_base", TV["eq_sh"], "同上 基準"), ("eq_hi", TV["eq_hi"], "同上 高值"),
          ("eq_all", TV["eq_all"], "設備占比（先進邏輯、DRAM、先進封裝產線全部算入）情境 B"), ("eq_all_lo", TV["eq_all_lo"], "同上 三情境最低"), ("eq_all_hi", TV["eq_all_hi"], "同上 三情境最高"),
          ("tok_src", TOK_SRC, "Tokenomics token 帳的來源（快照或參數）"), ("tok_pub", published_ledger(), "已發布的 Tokenomics 快照所列 token 帳倍數（只供說明）"),
          ("oa_rr", TV["oa_rr"], "OpenAI 2026 年 9 月底年化營收（US$B）"), ("ant_rr", TV["ant_rr"], "Anthropic 2026 年第三季營收 × 4（US$B；總額認列）"),
          ("oa_gw_rev", OX["rev"]["value"] / OX["gw"][1]["value"], "OpenAI 2026 Q2 每上線 GW 年化實收（US$B）"),
          ("fac_share", TV["f_share"], "機房電力與冷卻占廠房"), ("gb_mult", OX["cap_gb300"]["value"] * OX["derate_gb300"]["value"] / OX["cap_fleet"]["value"], "GB300 每 GW 有效產能 ÷ OpenAI 機隊平均"),
          ("fleet_ratio", OX["ratio_fleet"]["value"], f'OpenAI 機隊口徑：每 GW 年營收 ÷ 年持有成本（{OX["ratio_fleet"]["cell"]}）'),
          ("fleet_hold", OX["hold_fleet"]["value"], f'OpenAI 機隊每 GW 年持有成本（US$B；{OX["hold_fleet"]["cell"]}）'),
          ("uni_n", UNI_N, "候選母體家數"), ("uni_seg", UNI_SEG, "候選母體次產業數")]
    XV += [(k, v, "說明文字用（data/inputs/refs.csv）") for k, v in REFS.items()]
    for i, r_ in enumerate(XV, 2):
        for j, v in enumerate(r_, 1):
            wx.cell(i, j, v)
        if not isinstance(r_[1], str):
            wx.cell(i, 2).font = BLUE

    # ============ 地位
    wl = wb.create_sheet("地位")
    hdr(wl, ["代號", "公司", "層級", "次產業", "公司重要性（1–3）", "市場位置（1–4）", "子市場", "地位依據", "標記", "來源", "檢查日期",
             "次產業不可替代性", "價值鏈分量分", "不可替代性分", "市場位置分", "地位分數", "排名"],
        [9, 12, 14, 20, 10, 10, 18, 56, 8, 40, 11, 10, 10, 10, 10, 10, 7])
    n = len(COMPANY_META)
    BASIS = {}
    for i, tk in enumerate(COMPANY_META, 2):
        d = J["地位"][tk]
        segrow = SEGROW[SEG_OF[tk]]
        BASIS[tk] = UP.render(d["地位依據"], TV)
        for j, v in ((1, tk), (2, COMPANY_META[tk][0]), (3, f"=價值鏈!A{segrow}"), (4, SEG_OF[tk]), (5, d["公司重要性（1–3）"]), (6, d["市場位置（1–4）"]),
                     (7, d["子市場"]), (8, BASIS[tk]), (9, d["標記"]), (10, d["來源"]), (11, d["檢查日期"]),
                     (12, f"=價值鏈!I{segrow}"), (13, d.get("價值鏈分量例外", f"=價值鏈!K{segrow}")),
                     (14, f"=(CHOOSE(L{i},s_irr1,s_irr2,s_irr3)+CHOOSE(E{i},s_irr1,s_irr2,s_irr3))/2"),
                     (15, f"=CHOOSE(F{i},s_pos1,s_pos2,s_pos3,s_pos4)"), (16, f"=w_irr*N{i}+w_pos*O{i}+w_vc*M{i}"),
                     (17, f"=RANK(P{i},$P$2:$P${n + 1},0)")):
            wl.cell(i, j, v)
        wl.cell(i, 5).fill = wl.cell(i, 6).fill = YELLOW
        wl.cell(i, 8).alignment = WRAP

    # ============ 價格
    wpz = wb.create_sheet("價格")
    hdr(wpz, ["代號", "幣別", "模型內現價", "模型價日期", "模型價來源", "最新外部收盤", "收盤來源", "採用價"],
        [9, 7, 12, 12, 52, 12, 52, 12])
    prices = {}
    pfile = os.path.join(HERE, "data", "prices.csv")
    if os.path.exists(pfile):
        with open(pfile, encoding="utf-8") as f:
            for row in csv.DictReader(f):
                prices[row["ticker"]] = row
    PRICE_ROW = {}
    with open(os.path.join(UP.ROOT, "markets", "prices", "closes_latest.csv"), encoding="utf-8") as f:
        USDCNY = next(float(x["close"]) for x in csv.DictReader(f) if x["symbol"] == "CNY=X")
    for i, tk in enumerate(COMPANY_META, 2):
        m = MX[tk]
        PRICE_ROW[tk] = i
        wpz.cell(i, 1, tk)
        wpz.cell(i, 2, COMPANY_META[tk][2])
        mp, mdate, msrc = None, "", ""
        if "model_px" in m:
            mp, mdate, msrc = m["model_px"]["value"], m["model_px"]["date"], src(m["model_px"])
        elif "price" in m and isinstance(m["price"], dict):
            mp, msrc = m["price"]["value"], src(m["price"])
            mdate = m.get("price_date", "")
        if mp is not None:
            wpz.cell(i, 3, mp).font = BLUE
        wpz.cell(i, 4, mdate)
        wpz.cell(i, 5, msrc)
        if tk in prices and prices[tk]["close"]:
            wpz.cell(i, 6, float(prices[tk]["close"])).font = BLUE
            wpz.cell(i, 7, f"{prices[tk]['date']}｜{prices[tk]['source']}")
        if m.get("unlisted"):
            wpz.cell(i, 8, "未上市")
        else:
            # v0.6.20（Andy 2026-11-01 11:35）：一律用最新收盤（像研究報告發布後股價變動，上檔空間＝最新一份報告的目標價 ÷ 最新價 − 1）；
            # 取不到最新收盤者退回模型現價。取代 v0.5（10-25 18:14）「半導體用模型現價」。
            wpz.cell(i, 8, f"=IF(ISNUMBER(F{i}),F{i},C{i})")

    # ============ 估值
    we = wb.create_sheet("估值")
    cols = ["代號", "公司", "層級", "次產業", "方法", "中心候選 1", "中心候選 1 來源", "中心候選 2", "中心候選 2 來源",
            "悲觀情境候選 1", "悲觀情境候選 1 來源", "悲觀情境候選 2", "悲觀情境候選 2 來源", "採用價", "中心價", "悲觀情境價",
            "中心空間", "悲觀情境空間", "分級", "對照口徑空間", "對照口徑", "現價 ÷ 模型 FY2028 EPS（A／B／C）", "註記",
            "輔助 1", "輔助 2", "模型價日以來漲跌", "價格變動旗標",
            "收支口徑", "收支列（模型）", "收支序列", "期間合計", "最小值", "收支來源", "收支關卡", "最終分級",
            "上檔空間級距", "投資建議與上檔空間依據",
            "DCF 目標價", "同業目標價（進加權）", "同業目標價（未調整）", "DCF 空間", "同業空間", "同業倍數調整", "兩種方法", "不調整時評等",
            "離評等門檻", "倍數碰上下限", "兩讀數評等", "共識目標價", "悲觀 DCF 無資訊", "最低一年", "最低一年年度", "五年合計（US$B）"]
    hdr(we, cols, [9, 12, 14, 18, 24, 12, 40, 12, 40, 12, 40, 12, 40, 11, 11, 11, 9, 9, 8, 10, 30, 22, 60, 10, 10, 10, 18, 9, 30, 46, 10, 10, 44, 14, 12, 12, 60] + [12] * 16)
    REC = 'IF(Q{i}>0.5,"強力買進",IF(Q{i}>0.25,"買進",IF(Q{i}>=-0.25,"中立",IF(Q{i}>=-0.5,"放空","強力放空"))))'
    TIER6 = ('IF(Q{i}>0.5,"大於 50%",IF(Q{i}>0.25,"25%–50%",IF(Q{i}>=0,"0%–25%",'
             'IF(Q{i}>=-0.25,"0%～−25%",IF(Q{i}>=-0.5,"−25%～−50%","小於 −50%")))))')

    def put(i, j, d, fmt_src=True):
        if d is None:
            return
        if isinstance(d, dict):
            we.cell(i, j, d["value"]).font = BLUE
            we.cell(i, j + 1, src(d))
        else:  # (公式, 說明)
            we.cell(i, j, d[0])
            we.cell(i, j + 1, d[1])

    for i, tk in enumerate(COMPANY_META, 2):
        m = MX[tk]
        seg = SEG_OF[tk]
        segrow = SEGROW[seg]
        prow = PRICE_ROW[tk]
        we.cell(i, 1, tk)
        we.cell(i, 2, COMPANY_META[tk][0])
        we.cell(i, 3, f"=價值鏈!A{segrow}")
        we.cell(i, 4, seg)
        we.cell(i, 14, f"=價格!H{prow}")
        method, c1, c2, b1, b2, alt, altlbl, note = "", None, None, None, None, None, "", ""
        if m.get("v2"):
            # 估值 v2（地圖 v0.4，2026-10-25）：中心＝模型「目標價（DCF 與 Comparable 加權）」；
            # 下檔＝C 情境 DCF 價值（推到 12 個月後，即價格帶下緣）。對照欄＝模型內的舊法規則值情境加權價（參考）。
            method = "加權目標價（DCF 50%＋分部加總 50%）" if m.get("seg_model") else "加權目標價（DCF 50%＋Comparable 50%）"
            c1 = m["tp"]
            b1 = m["dcf_C"]
            if "old_rule" in m:
                alt = (f"={m['old_rule']['value']}/N{i}-1", )
                altlbl = f"舊法：規則值情境加權價（參考，{m['old_rule']['cell']}）"
            if m.get("ipo"):   # v0.6.39 Anthropic：尚未掛牌，現價＝IPO 價格區間中點；無市場共識
                note = (f"2026-11-19 掛牌（代號 ANT，IPO 價 83）；模型現價仍為掛牌前 IPO 價格區間中點，上檔空間以最新收盤計；DCF 目標價 {m['tp_dcf']['value']:,.1f}（{m['tp_dcf']['cell']}）；"
                        f"Comparable 目標價（調整後，進加權）{m['tp_comp']['value']:,.1f}（{m['tp_comp']['cell']}）；"
                        f"市場主流 Comparable（未調整）{m['tp_comp_main']['value']:,.1f}（{m['tp_comp_main']['cell']}）；"
                        f"價格帶 C～A 情境 DCF {m['dcf_C']['value']:,.1f}～{m['dcf_A']['value']:,.1f}")
            else:
                # 外部稽核優化 W3-1（2026-11-23）：tp_comp 是未調整的市場主流同業法、不進加權；進加權的是相對倍數調整後（tp_comp_adj，規則 X30）。
                # 兩者並列並標明，讀者才不會拿 DCF 與未調整值平均去對加權目標價。沒有調整後列的模型 Comparable 直接進加權，照實標示。
                if "tp_comp_adj" in m:
                    un = m.get("tp_comp_main", m["tp_comp"])     # Anthropic：tp_comp 已是調整後，未調整值在 tp_comp_main
                    comp_txt = (f"Comparable 目標價（未調整，不進加權）{un['value']:,.1f}（{un['cell']}）、"
                                + ("調整後（進加權）" if "tp_comp_main" in m else "相對倍數調整後（進加權）")     # Anthropic 的調整是 FCF 利益率比例，不是相對倍數
                                + f"{m['tp_comp_adj']['value']:,.1f}（{m['tp_comp_adj']['cell']}）；")
                elif m.get("seg_model"):
                    comp_txt = f"Comparable 目標價（＝分部加總，直接進加權；本模型無相對倍數調整）{m['tp_comp']['value']:,.1f}（{m['tp_comp']['cell']}）；"
                else:
                    comp_txt = f"Comparable 目標價（直接進加權；本模型未做相對倍數調整）{m['tp_comp']['value']:,.1f}（{m['tp_comp']['cell']}）；"
                # 外部稽核優化 W3-8(c)（2026-11-23）：DCF 目標價為 0（每股價值被 MAX(0,…) 截斷，規則 X13）時，加權目標價只剩 Comparable 支撐
                leg_txt = "Comparable 單腿：DCF 每股價值被 MAX(0,…) 截為 0（有限責任），加權目標價只剩 Comparable 支撐；" if (abs(m['tp_dcf']['value']) < 1e-12 and m['tp']['value'] > 0) else ""
                # 外部稽核優化 W3-3（2026-11-23，J2）：Coord 頁 C4 兩讀數評等不同時加一句（並列是三層基準協調規則的要求，不是缺陷）；評等為模型日價
                c4 = m.get("coord")
                c4_txt = (f"；兩讀數評等不同（對帳中，三層基準協調規則 C4；模型日價）：現行基準讀數 {c4['rec_cur']['value']}（目標價 {c4['tp_cur']['value']:,.1f}）、"
                          f"另一側讀數 {c4['rec_alt']['value']}（目標價 {c4['tp_alt']['value']:,.1f}，{c4['tp_alt']['cell']}）" if (c4 and c4["differ"]) else "")
                note = (leg_txt + f"DCF 目標價 {m['tp_dcf']['value']:,.1f}（{m['tp_dcf']['cell']}）；"
                        + comp_txt
                        + (f"市場共識目標價 {m['tp_cons']['value']:,.1f}（{m['tp_cons']['cell']}，外部、僅供對照）；" if "tp_cons" in m else "")
                        + f"價格帶 C～A 情境 DCF {m['dcf_C']['value']:,.1f}～{m['dcf_A']['value']:,.1f}" + c4_txt)
        elif m.get("unlisted"):
            method = "未上市"
            note = "未上市：不評估可投資性；收支關卡結果只作參考。"
        # v0.6.43：MiniMax（00100）、智譜（02513）改讀 Val 頁目標價（extract_models.py 給 v2），走上面的估值 v2 分支；
        # 舊的「反向檢驗：折現價值 ÷ 市值」與「未估值（反向模式）」分支移除。
        we.cell(i, 5, method)
        put(i, 6, c1)
        put(i, 8, c2)
        put(i, 10, b1)
        put(i, 12, b2)
        if c1 is not None:
            we.cell(i, 15, f"=MIN(F{i},H{i})")
            we.cell(i, 16, f"=MIN(J{i},L{i})")
            we.cell(i, 18, f"=P{i}/N{i}-1")          # 悲觀情境空間（v0.5.1 前稱「下檔空間」）：模型無此欄，自算（C 情境 DCF ÷ 最新收盤 − 1；v0.6.20 起）
            if m.get("v2"):
                # v0.6.20（Andy 2026-11-01 11:35）：目標價引用模型；上檔空間、投資建議、級距一律以最新收盤重算（同一五級規則）。
                # 模型日的上檔空間與投資建議只留在依據欄供對照。
                we.cell(i, 17, f"=O{i}/N{i}-1")
                we.cell(i, 19, "=" + REC.format(i=i))
                we.cell(i, 36, "=" + TIER6.format(i=i))
                ref = [f"模型日上檔空間 {m['up']['value']:+.1%}（{src(m['up'])}）"]
                if "rec" in m:
                    ref.append(f"模型日投資建議 {m['rec']['value']}（{src(m['rec'])}）")
                we.cell(i, 37, f"上檔空間＝模型加權目標價 {src(m['tp'])} ÷ 最新收盤 − 1，依五級規則自算；對照："
                               + "、".join(ref)).alignment = WRAP
            elif "rating" in m:                       # 雲端、neocloud、MAG
                # v0.5.1（Andy 2026-10-26）：「賣出」與放空易混，取消；模型未更新前，以模型加權目標價 ÷ 最近收盤價自算上檔空間，
                # 依本地圖五級規則評等。模型自身評等（以模型日價計）只留在依據欄供對照，網站不顯示。
                we.cell(i, 17, f"=O{i}/N{i}-1")
                we.cell(i, 19, "=" + REC.format(i=i))
                we.cell(i, 36, "=" + TIER6.format(i=i))
                we.cell(i, 37, f"上檔空間＝模型加權目標價 {src(m['target'])} ÷ 外部收盤價 − 1，依本地圖五級規則自算"
                               "（模型自身評等以模型日價計、級距不同，不採用；原值見模型摘要頁）")
            else:                                     # 其他無評等模型（v0.6.43 起無公司走此分支）：依同一固定規則自算
                we.cell(i, 17, f"=O{i}/N{i}-1")
                we.cell(i, 19, "=" + REC.format(i=i))
                we.cell(i, 36, "=" + TIER6.format(i=i))
                we.cell(i, 37, "模型無評等；依 AI半導體 固定規則自算")
        else:
            we.cell(i, 19, "未上市" if m.get("unlisted") else "未估值")
        if alt:
            we.cell(i, 20, alt[0])
            we.cell(i, 21, altlbl)
        pe = m.get("pe_fy28")
        if pe:
            we.cell(i, 22, " ／ ".join(f"{x['value']:.1f}" for x in pe))
        we.cell(i, 23, note).alignment = WRAP
        # v0.6.19（2026-11-01 Andy「近期很多個股公布財報、股價反應很大」）：偏離檢查一律用最新外部收盤（價格!F）對模型價；
        # 採用價（分級分母）規則不變——估值 v2 模型仍用模型現價（Andy 2026-10-25 18:14），其旗標文字註明「分級仍用模型價」。
        we.cell(i, 26, f'=IF(AND(ISNUMBER(價格!C{prow}),ISNUMBER(價格!F{prow})),價格!F{prow}/價格!C{prow}-1,'
                       f'IF(ISNUMBER(價格!C{prow}),價格!H{prow}/價格!C{prow}-1,""))')
        we.cell(i, 27, f'=IF(Z{i}="","",IF(ABS(Z{i})>0.2,"模型尚未反映期間變化",""))')
        # 兩種估值方法是否同向（門檻 leg_t；由活頁簿公式判定）
        if m.get("v2"):
            adj = m.get("tp_comp_adj") or m["tp_comp"]
            un = m.get("tp_comp_main") or m["tp_comp"]
            if abs(m["tp"]["value"] - (m["tp_dcf"]["value"] + adj["value"]) / 2) > 1e-6 * abs(m["tp"]["value"]):
                raise SystemExit(f"{tk} 目標價不是兩種方法各半，頁面說明需改寫")
            for c, v in ((38, m["tp_dcf"]["value"]), (39, adj["value"]), (40, un["value"])):
                we.cell(i, c, v).font = BLUE
            we.cell(i, 41, f"=AL{i}/N{i}-1")
            we.cell(i, 42, f"=AM{i}/N{i}-1")
            we.cell(i, 43, f'=IF(AN{i}>0,AM{i}/AN{i},"")')
            we.cell(i, 44, f'=IF(OR(AND(AO{i}>leg_t,AP{i}>leg_t),AND(AO{i}<-leg_t,AP{i}<-leg_t)),"同向",'
                           f'IF(OR(AND(AO{i}>leg_t,AP{i}<-leg_t),AND(AO{i}<-leg_t,AP{i}>leg_t)),"方向相反",'
                           f'IF(AND(ABS(AO{i})<=leg_t,ABS(AP{i})<=leg_t),"同向（皆近現價）",IF(S{i}="中立",IF(ABS(AO{i})>leg_t,"現金流折現"&IF(AO{i}>0,"偏多","偏空")&"、同業近現價","同業"&IF(AP{i}>0,"偏多","偏空")&"、現金流折現近現價"),'
                           f'IF(ABS(AO{i})>leg_t,"只靠現金流折現","只靠同業")))))')
            u_ = f"((AL{i}+AN{i})/2/N{i}-1)"
            we.cell(i, 45, "=" + REC.format(i=i).replace(f"Q{i}", u_))
            we.cell(i, 46, f"=MIN(ABS(Q{i}-0.5),ABS(Q{i}-0.25),ABS(Q{i}+0.25),ABS(Q{i}+0.5))")
            we.cell(i, 47, f'=IF(AQ{i}="","",IF(ABS(AQ{i}-2)<0.001,"上限",IF(ABS(AQ{i}-0.5)<0.001,"下限","")))')
            if (m.get("coord") or {}).get("differ"):
                we.cell(i, 48, f'{m["coord"]["rec_cur"]["value"]}／{m["coord"]["rec_alt"]["value"]}')
            if "tp_cons" in m:
                we.cell(i, 49, m["tp_cons"]["value"]).font = BLUE
            if abs(m["dcf_A"]["value"] - m["dcf_C"]["value"]) < 1e-9 and m["dcf_C"]["value"] > 0:
                we.cell(i, 50, "是")
        # 收支關卡：入不敷出者不得列為可投資
        cash = m["cash"]
        vals = [v for _, v, _ in cash["values"]]
        cells = [c for _, _, c in cash["values"]]
        we.cell(i, 28, cash["basis"])
        we.cell(i, 29, cash["label"])
        if cash["basis"] == "現金流":
            we.cell(i, 30, "、".join(f"{y} {v:,.1f}" for y, v, _ in cash["values"]))
        else:
            we.cell(i, 30, f"{len(vals)} 個情境年度淨利（不含實績），{'皆為正' if min(vals) > 0 else '其中有負值'}")
        we.cell(i, 31, sum(vals)).font = BLUE
        we.cell(i, 32, min(vals)).font = BLUE
        k_ = min(range(len(vals)), key=vals.__getitem__)
        buyer = SEG_OF[tk] in ("AI 雲端平台", "Neocloud（GPU 租賃）", "AI 模型商")
        if buyer:      # 算力買賣方：五年合計統一換算為 US$B
            fx = {"US$B": 1, "$B": 1, "US$M": 1e-3, "$M": 1e-3, "RMB 億": 0.1 / USDCNY}[cash["unit"]]
            we.cell(i, 53, f"=AE{i}*{fx!r}")
        else:
            we.cell(i, 51, vals[k_]).font = BLUE
            we.cell(i, 52, f"{cash['values'][k_][0]}｜{cash['unit']}")
        we.cell(i, 33, f"[Derived] {cash['file']} {cells[0]}…{cells[-1]}")
        if tk in ("MSFT", "GOOGL", "AMZN", "ORCL", "META"):
            we.cell(i, 34, f'=IF(AE{i}<-gate_tol,"不通過",IF(AE{i}<0,"通過（容忍帶內，接近 0）","通過（現金流）"))')
        else:
            we.cell(i, 34, f'=IF(AB{i}="淨利",IF(AF{i}>0,"通過（淨利）","不通過"),IF(AE{i}<0,"不通過","通過（現金流）"))')
        # v0.5.1（Andy 2026-10-26）：收支不足只壓過「買進以上」（與未估值）；放空、強力放空、中立維持原評價——現金流缺口加重放空理由
        we.cell(i, 35, f'=IF(S{i}="未上市","未上市",IF(AND(AH{i}="不通過",OR(S{i}="強力買進",S{i}="買進",S{i}="未估值")),"收支不足",S{i}))')

    # ============ 地圖節點（全部候選＋算力層）
    wm = wb.create_sheet("地圖節點")
    hdr(wm, ["次產業", "次產業內優先序", "公司", "代號", "掛牌", "角色", "供應鏈重要性（1–3）", "市場地位", "標記",
             "研究狀態"], [14, 8, 16, 10, 6, 40, 10, 50, 10, 30])
    r = 2
    with open(latest("universe_ai_semis_v*.csv"), encoding="utf-8") as f:
        for row in csv.DictReader(f):
            tk = row["代號"]
            status = "有模型" if tk in COMPANY_META else row["本專案狀態"]
            vals = [SEG_OF.get(tk, row["次產業"]), row["次產業內優先序"], row["公司"], tk, row["掛牌"], row["在 AI 供應鏈的角色"],
                    row["供應鏈重要性（1 高–3 低）"], BASIS.get(tk, row["市場地位"]), J["地位"][tk]["標記"] if tk in BASIS else row["標記"], status]
            for j, v in enumerate(vals, 1):
                wm.cell(r, j, v)
            r += 1
    for tk, seg in SEG_OF.items():
        if seg in ("AI 雲端平台", "Neocloud（GPU 租賃）", "AI 模型商"):
            vals = [seg, "", COMPANY_META[tk][0], tk, COMPANY_META[tk][1], "", J["地位"][tk]["公司重要性（1–3）"], BASIS[tk], J["地位"][tk]["標記"], "有模型"]
            for j, v in enumerate(vals, 1):
                wm.cell(r, j, v)
            r += 1

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)
    # W2-6（2026-11-20）：openpyxl 寫出的公式格沒有快取值；以 LibreOffice 重算後原地存回，成品開檔即有值（tools/xlsx_recalc.py）
    sys.path.insert(0, os.path.join(HERE, "..", "..", "tools"))
    import xlsx_recalc
    xlsx_recalc.recalc_inplace(OUT)
    print("寫出", OUT)


if __name__ == "__main__":
    main()
