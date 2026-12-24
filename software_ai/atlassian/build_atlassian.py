#!/usr/bin/env python3
"""Atlassian（TEAM）個股模型 v0.2 建置腳本（AI 軟體應用 Project；第三批；「開發工具與 DevOps（DEV）」次產業第一個樣板；原型 S：席位＋用量混合）。

用法（由 make_v01.sh 呼叫；敏感度與反解由 sens_atlassian.py 呼叫本檔）：
  python3 build_atlassian.py <輸出 raw.xlsx> [--sens data/sens_v02_20261224.json] [--kreq data/kreq_v02.json] [--set 鍵=值 ...]
公開 repo：只含公司與市場事實，不含任何個人情境。本版未做先驗。
會計年度 7 月 1 日至 6 月 30 日（FY2026＝2025-07-01 至 2026-06-30）。評價日 2026-09-30（FY2027 第 1 季 10-Q 資產負債表日；DCF 標準規格 3a）；FY2027 剩餘三季為 stub（全年 FCFF 減第 1 季實績）。
"""
import datetime as dt
import hashlib
import json
import os
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L_
from openpyxl.workbook.defined_name import DefinedName

import team_inputs as HI
from team_inputs import D, HCOLS, HIST, HLAB, HSUF, INP, SCN_ROWS, SEC

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "data")
VERSION = "v0.2"
BUILD_DATE = "2026-12-24"
FILE_DATE = "20261224"
YEARS = list(range(2024, 2033))                            # PL、Thesis：FY2024–FY2032
YC = {y: L_(3 + i) for i, y in enumerate(range(2024, 2038))}   # C..P；FY2026＝E、FY2027＝F、FY2032＝K、FY2037＝P
FC = list(range(2027, 2033))
EXT = list(range(2033, 2038))
SC = ["A", "B", "C"]
SCN_NAME = {"A": "情境 A（席位取代慢、AI 用量放量）", "B": "情境 B（基準）", "C": "情境 C（席位取代快、AI 用量慢）"}
BLUE, BOLD = Font(color="0000FF"), Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")

# ───────── 列號對照（模組層級；gen_html_json.py 匯入）─────────
P_KEYS = ["title", "yr", "cloud", "dc", "mkt", "rev", "g", "chk", "core", "airev", "chk2", "cogs", "gp", "gm", "opx", "ebit", "ebitm", "oth", "pt", "tax", "ni", "nim", "eps", "nig",
          "sh", "she", "ngcogs", "ngopx", "ngop", "ngopm", "sbc", "sbcp", "adj", "restr", "ngeps", "inf"]
P_OFF = {k: i for i, k in enumerate(P_KEYS)}
C_KEYS = ["title", "yr", "rev", "gr", "ebit", "tax", "nopat", "da", "cx", "wc", "sbcab", "fcff", "int", "fcf", "bb", "cash", "t", "cf", "df", "pv", "sbcp", "sbcamt", "cxr", "fn",
          "spv", "n33", "tv", "tvdf", "tvpv", "ev", "evf", "nc", "eq", "shv", "ps0", "ps0f", "ps1", "ps1f", "tvsh", "gate", "mincash", "sbcpv", "c37", "w37", "tvck", "m32", "tebit", "q1c", "q1f"]
C_OFF = {k: i for i, k in enumerate(C_KEYS)}
T_KEYS = ["title", "yr", "n", "g0", "e", "core0", "core", "loss", "tg", "tasks", "price", "aiRev", "cloud", "dcg", "dc", "mkt", "rev", "gr", "cpt", "pcost", "emb", "inc", "net", "npc", "brk",
          "share", "chk"]
T_OFF = {k: i for i, k in enumerate(T_KEYS)}
PW, CW, TW = len(P_KEYS) + 2, len(C_KEYS) + 2, len(T_KEYS) + 2
PB = {s: {k: 5 + i * PW + v for k, v in P_OFF.items()} for i, s in enumerate(SC)}
CB = {s: {k: 5 + i * CW + v for k, v in C_OFF.items()} for i, s in enumerate(SC)}
TB = {s: {k: 14 + i * TW + v for k, v in T_OFF.items()} for i, s in enumerate(SC)}
# 標準損益表（情境 B；HTML 用）放在 PL 頁最後
SIS0 = 5 + 3 * PW + 1
SIS = {k: SIS0 + i for i, k in enumerate(["title", "yr", "rev", "g", "cogs", "gp", "gm", "opx", "ebit", "ebitm", "oth", "pt", "tax", "ni", "nim", "eps", "nig", "ngeps", "ngop", "ngopm"])}
Q4 = {}   # 本模型無 Q4E 頁（評價日＝FY2026 年底）；保留名稱供 gen_html_json 匯入


def f_(ws, cell, v, fmt=None, bold=False, blue=False, fill=None, wrap=False):
    c = ws[cell]
    c.value = v
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = BOLD
    if blue:
        c.font = BLUE
    if fill:
        c.fill = fill
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def addname(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def tf(*parts):
    out = []
    for p in parts:
        if isinstance(p, str):
            for i in range(0, len(p), 200):
                out.append('"' + p[i:i + 200].replace('"', '""') + '"')
        elif p[1] is None:
            out.append(p[0])
        else:
            out.append(f'({p[0]})' if p[1] == "@" else f'TEXT({p[0]},"{p[1]}")')   # 文字式不經 TEXT：LibreOffice 會把「4.3%」之類的字串轉回數字
    return "=" + "&".join(out)


def tier_f(cell):
    return f'IF({cell}>0.5,"強力買進",IF({cell}>0.25,"買進",IF({cell}>=-0.25,"中立",IF({cell}>=-0.5,"放空","強力放空"))))'


def parse_ov(argv):
    ov = {}
    for i, a in enumerate(argv):
        if a == "--set":
            k, v = argv[i + 1].split("=", 1)
            try:
                ov[k] = float(v)
            except ValueError:
                ov[k] = dt.datetime.fromisoformat(v)      # 日期（還原舊輸入的核對用）
    return ov


M_ADJ_G = -0.08254   # 暫值：FY2027 non-GAAP 營業利益率對齊指引 25.5% 所需的 m_adj（由基準讀數反解，見 README）
EXTRA_CASES = [   # (標籤, 設定文字, 方向, [(鍵, 值)...], 鍵欄文字)
    ("token 價格與任務售價聯動（價格 2 倍）", "tk_pscale＝2；link_pass＝1（成本與售價同步）", "高", [("tk_pscale", 2.0), ("link_pass", 1.0)], "tk_pscale+link_pass"),
    ("token 價格與任務售價聯動（價格 0.5 倍）", "tk_pscale＝0.5；link_pass＝1（成本與售價同步）", "低", [("tk_pscale", 0.5), ("link_pass", 1.0)], "tk_pscale+link_pass"),
    ("同業 P/S＝資料庫最近一季中位（工作單 G7 對照案）", f"ps_peer＝{HI.PP['db_last_quarter']['median']:.2f}（僅 {HI.PP['db_last_quarter']['n_peers']} 家同業有該季資料；基準 {HI.PP['peer_median_ps']:.2f}）", "低", [("ps_peer", HI.PP["db_last_quarter"]["median"])], "ps_peer+db"),
    ("相對倍數取 P/S 單讀數：relmult_hist 的 ps_only（工作單 G5.1）", f"rel_mult＝ps_only {HI.RM['sens']['ps_only']:.3f}（基準見 In 頁）", "高", [("rel_mult", HI.RM["sens"]["ps_only"])], "rel_mult+ps_only"),
    ("相對倍數取前瞻 PSG 單讀數", "rel_mult＝rm_psg（前瞻成長比；見 In 頁）", "低", [("rel_mult", "=rm_psg")], "rel_mult+psg_only"),
    ("舊法對照：係數用過去 12 個月成長比（v0.1）", f"rel_mult＝{HI.RM['geo_base']:.3f}", "高", [("rel_mult", HI.RM["geo_base"])], "rel_mult+ttm"),
    ("不利組合：利益率取公司指引、股票薪酬取第 1 季實測、係數 0.95", "m_adj＝−8.25 個百分點；sbc_p＝20.1%；rel_mult＝0.95（同業與 TEAM 成長相同時約 1.03，再低一些）", "低", [("m_adj", M_ADJ_G), ("sbc_p", 356.487 / 1772.150), ("rel_mult", 0.95)], "m_adj+sbc_p+rel_mult+bad"),
    ("AI 取代席位全部設為零", "repl_A／B／C＝0", "高", [("repl_A", 0.0), ("repl_B", 0.0), ("repl_C", 0.0)], "repl_all+zero"),
    ("RevDCF 對照案：不設延伸期且不收斂（回到無 G13 口徑）", "ext_on＝0；sbc_conv＝0", "低", [("ext_on", 0.0), ("sbc_conv", 0.0)], "ext_on+sbc_conv+off"),
    ("G13 讀數：SBC 不收斂且延伸期資本支出不走 c37（兩項同時撤回）", "sbc_conv＝0；ext_cx＝0", "低", [("sbc_conv", 0.0), ("ext_cx", 0.0)], "sbc_conv+ext_cx+off"),
    ("相對倍數 1.00（同業中位，不加溢價；M3 診斷）", "rel_mult＝1.00（基準見 In 頁；近兩季歷史 0.75／0.77）", "低", [("rel_mult", 1.0)], "rel_mult+1.00"),
    ("RSU 預期沒收率 10%（v0.1 基準；基準現為 0%）", "forfeit＝10%（FY2026 實測 16.6% 為高案）", "高", [("forfeit", 0.10)], "forfeit+10pct"),
    ("G3 關卡 4 合併案：FY2027 non-GAAP 營業利益率對齊指引 25.5%＋SBC 占比取 Q1 實測水準", f"m_adj＝{M_ADJ_G:.4f}；sbc_p＝Q1 FY2027 實測 20.1%（兩者同時；m_adj 依指引反解，輸入變動時要重算）", "低", [("m_adj", M_ADJ_G), ("sbc_p", 356.487 / 1772.150)], "m_adj+sbc_p+g3"),
]
SIDE_NOTE = {"rel_mult": "（歷史低／高）", "tk_pscale": "（上界：只動成本一邊，售價不連動；聯動案另列）", "route": "（路由到便宜模型：全部走 Luna）", "link_pass": "（價格傳導到售價）"}


def case_jobs():
    """敏感度案例清單：[(key, side, label, setting, [(k, v)])]，供 敏感度程式 使用"""
    out = []
    for it in INP:
        if it[0] == SEC:
            continue
        key, lab, unit, lo, base, hi = it[:6]
        for side, val in (("低", lo), ("高", hi)):
            if val is None:
                continue
            if not isinstance(base, (str, D)) and abs(val - base) < 1e-12:
                continue
            if isinstance(base, D):
                continue
            fm = (lambda x: f"{x:.1%}" if unit == "%" else f"{x:g}")
            bs = "公式" if isinstance(base, str) else fm(base)
            out.append((key, side, f"{lab.split('（')[0]}：{side}{SIDE_NOTE.get(key, '') if side == '高' or key in ('route', 'rel_mult') else ''}",
                        f"低／基準／高＝{fm(lo) if lo is not None else '—'}／{bs}／{fm(hi) if hi is not None else '—'}", [(key, val)]))
    for lab, st, side, sets, kc in EXTRA_CASES:
        out.append((kc, side, lab, st, sets))
    return out


def build(out, ov=None, sens=None, kreq=None):
    ov = ov or {}
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    names = ["README", "In", "Hist", "Thesis", "PL", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]
    W = {n: wb.create_sheet(n) for n in names}
    keyrow = {}
    # ───────── In ─────────
    In = W["In"]
    f_(In, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見本頁最後一節「情境驅動對照」）。金額 US$M；每股 US$；股數百萬股。標記：Verified／Interested-party／Analogy／Assumed／Derived；Interested-party 列須有來源誘因。")
    f_(In, "A2", "事實總帳：data/facts_atlassian.csv（逐列出處）與 data/research_atlassian.md；Tokenomics v22.5 快照 data/tokenomics_snapshot_v22.5.json。會計年度 7 月 1 日至 6 月 30 日；評價日 2026-09-30。本版未做先驗。")
    for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列）"], 1):
        f_(In, f"{L_(j)}3", h, bold=True, fill=HDR)
    r = 4
    for it in INP:
        if it[0] == SEC:
            f_(In, f"A{r}", it[1], bold=True)
            r += 1
            continue
        key, lab, unit, lo, base, hi, tag, src, note, inc = it
        if key in ov:
            base = ov[key]
        keyrow[key] = r
        f_(In, f"A{r}", key)
        f_(In, f"B{r}", lab)
        f_(In, f"C{r}", unit)
        if lo is not None:
            f_(In, f"D{r}", lo, blue=True)
        f_(In, f"E{r}", base, blue=not (isinstance(base, str) and base.startswith("=")))
        if hi is not None:
            f_(In, f"F{r}", hi, blue=True)
        f_(In, f"G{r}", tag)
        f_(In, f"H{r}", src)
        if note:
            f_(In, f"I{r}", note)
        if inc:
            f_(In, f"J{r}", inc)
        if isinstance(base, D):
            In[f"E{r}"].number_format = "yyyy-mm-dd"
        elif unit == "%":
            for c in "DEF":
                In[f"{c}{r}"].number_format = "0.0%"
        addname(wb, key, f"In!$E${r}")
        r += 1
    r += 1
    f_(In, f"A{r}", "J. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", bold=True)
    r += 1
    for j, h in enumerate(["鍵", "項目", "單位", "情境 A（取代慢、放量）", "情境 B（基準）", "情境 C（取代快、慢）", "標記", "說明"], 1):
        f_(In, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    SCN_HDR = r
    r += 1
    SCNROW = {}
    for k, lab, unit, ks in SCN_ROWS:
        f_(In, f"A{r}", k)
        f_(In, f"B{r}", lab)
        f_(In, f"C{r}", unit)
        for c, kk in zip("DEF", ks):
            f_(In, f"{c}{r}", f"=E{keyrow[kk]}", "0.0%" if unit == "%" else None)
        f_(In, f"G{r}", "Derived")
        f_(In, f"H{r}", "引用 In 頁 " + "／".join(ks) + "；說明見上方各列")
        SCNROW[k] = r
        r += 1
    In.column_dimensions["B"].width = 62
    In.column_dimensions["H"].width = 60
    In.column_dimensions["I"].width = 50
    # ───────── Hist ─────────
    H = W["Hist"]
    f_(H, "A1", "Hist — 歷史財務（US$M；股數百萬股；會計年度 7 月至 6 月；來源：10-K FY2026、10-Q FY2027 第 1 季與各季 8-K 新聞稿，逐列出處見 data/facts_atlassian.csv；「未找到」＝本版未取得）。公式只引用本頁。", bold=True)
    for j, h in enumerate(["項目", "鍵"] + HLAB + ["標記", "來源", "說明／來源誘因"], 1):
        f_(H, f"{L_(j)}2", h, bold=True, fill=HDR)
    hr = {k: 3 + i for i, (k, *_r) in enumerate(HIST)}
    for key, lab, vals, tag in HIST:
        rr = hr[key]
        f_(H, f"A{rr}", lab)
        f_(H, f"B{rr}", key)
        for c, sf, v in zip(HCOLS, HSUF, vals):
            if v == "sum":
                f_(H, f"{c}{rr}", f"=H{rr}+G{rr}", "#,##0.000")
            elif v == "rem":
                f_(H, f"{c}{rr}", f"=E{rr}-F{rr}", "#,##0.000")
            elif isinstance(v, str):
                f_(H, f"{c}{rr}", v.format(r=rr, **hr), "#,##0.000")
            elif v is None:
                f_(H, f"{c}{rr}", "未找到")
            else:
                f_(H, f"{c}{rr}", v, "#,##0.000" if abs(v) < 1e5 else "#,##0", blue=True)
            if v is not None or c == "I":
                addname(wb, f"h_{key}_{sf}", f"Hist!${c}${rr}")
        f_(H, f"M{rr}", tag)
        f_(H, f"N{rr}", "10-K FY2026／10-Q FY2027 第 1 季／各季 8-K 新聞稿（facts_atlassian.csv）")
        if tag == "Interested-party":
            f_(H, f"O{rr}", "來源誘因：公司自訂 non-GAAP 或 KPI（RPO、客戶數）口徑，傾向呈現成長與獲利改善；定義可變更")
        elif key == "nwc":
            f_(H, f"O{rr}", "＝營業現金流 − 淨利 − 折舊攤銷 − 股票薪酬（現金流量表；差額法）。本版取得的現金流量表營運資金逐項正負號不一致，故不逐項加總；含重組現金支出與其他非現金項。只有全年欄")
        elif key == "sbc":
            f_(H, f"O{rr}", "第 2–4 季為 8-K 現金流量表累計值相減；Q4 FY2026＝全年減前三季")
    rr = 3 + len(HIST) + 1
    f_(H, f"A{rr}", "核對：Cloud＋Data Center＋Server＋Marketplace 與其他 − 營收合計（應為 0）", bold=True)
    for c in HCOLS:
        f_(H, f"{c}{rr}", f"=SUM({c}{hr['cloud']}:{c}{hr['mkt']})-{c}{hr['rev']}", "0.000")
    f_(H, f"A{rr + 1}", "核對：非 GAAP 營業利益 − GAAP 營業利益 − SBC − 重組（FY2024／FY2025 應等於購入無形資產攤銷）", bold=True)
    for c in "CDE":
        f_(H, f"{c}{rr + 1}", f"={c}{hr['ngoi']}-{c}{hr['oi']}-{c}{hr['sbc']}-{c}{hr['rstr']}", "0.000")
    addname(wb, "cogs_adj_sh", f"Hist!$C${rr + 3}")
    f_(H, f"A{rr + 3}", "GAAP 營業成本與非 GAAP 營業成本之差 ÷ 非 GAAP 調節合計（FY2026；成本內含的 SBC 與購入無形資產攤銷占調節比）")
    f_(H, f"C{rr + 3}", "=(h_cogs_26-h_ngcogs_26)/(h_ngoi_26-h_oi_26)", "0.0%")
    H.column_dimensions["A"].width = 52
    # ───────── Thesis ─────────
    T = W["Thesis"]
    f_(T, "A1", "Thesis — 命題模組（原型 S：席位＋用量混合）：Cloud 營收＝核心（無侵蝕路徑 ×（1＋年增 − 席位被 AI 取代侵蝕））＋AI 額度用量營收（計價任務數 × 每任務單價）；Data Center 依公告時程退場；Marketplace 另列。AI 淨效果＝用量營收 − 席位取代損失 − 增量推論成本。US$M；任務數為百萬次。", bold=True)
    f_(T, "A2", "推論成本：每任務 token 取 Tokenomics 工作負載（公司未揭露 token，標 Analogy）× 市場價（組合價）÷ 成功率；內嵌（未計價）AI 成本另計，兩者只扣增量（基期已含在 FY2026 成本率）。價格年降標「待 AI供應鏈 登錄」。FY2027 起為預測（FY2027 第 1 季已實現，見 Hist 頁；Recon 第 1 節對照）。")
    f_(T, "A4", "有效 token 價格與每任務成本（US$；所有情境共用）", bold=True)
    pr = {"pf": 5, "pc": 6, "po": 7, "cost0": 8}
    for k, lab, fm, nf in [("pf", "有效新鮮輸入價（US$／百萬 token；組合價，route＝1 時全 Luna）", "=IF(route=1,tkp_fL,mix_L*tkp_fL+mix_T*tkp_fT+mix_S*tkp_fS)", "0.0000"),
                           ("pc", "有效快取輸入價", "=IF(route=1,tkp_cL,mix_L*tkp_cL+mix_T*tkp_cT+mix_S*tkp_cS)", "0.0000"),
                           ("po", "有效輸出價", "=IF(route=1,tkp_oL,mix_L*tkp_oL+mix_T*tkp_oT+mix_S*tkp_oS)", "0.0000"),
                           ("cost0", "每解決任務推論成本（現行價格；US$）＝倍數×(新鮮×價＋快取×價＋輸出×價)÷10^6 × 價格倍數 ÷ 成功率",
                            "=ctx_m*(tok_fresh*C5+tok_cache*C6+tok_dec*C7)/1000000*tk_pscale/succ", "0.00000")]:
        f_(T, f"A{pr[k]}", lab)
        f_(T, f"C{pr[k]}", fm, nf)
    addname(wb, "tk_cost0", "Thesis!$C$8")
    f_(T, "A9", "對照：每計價任務售價（US$）／推論成本占售價比")
    f_(T, "C9", "=price_0", "0.00")
    f_(T, "D9", "=C8/price_0", "0.0%")
    f_(T, "A10", "推論成本是否吃掉單價：現行價格下每任務推論成本占售價比（右）；損益兩平單價見各情境區塊「損益兩平每任務單價」")
    f_(T, "A11", "內嵌（未計價）AI 成本：FY2026 占營收 ＝ In 頁 emb_pct；使用量年增 emb_g；token 價格年變動 pd_tok（待 AI供應鏈 登錄）")
    for s in SC:
        R = TB[s]
        f_(T, f"A{R['title']}", f"{SCN_NAME[s]}：命題模組", bold=True)
        labels = {"yr": "年度", "n": "年數（自 FY2026 起）", "g0": "Cloud 核心營收年增（不含席位取代與 AI 額度；FY2028→FY2032 線性收斂）",
                  "e": "席位被 AI 取代的年侵蝕＝取代率 × 席位占比（FY2028 起）", "core0": "Cloud 核心營收：無侵蝕路徑（US$M）", "core": "Cloud 核心營收：含侵蝕（US$M）",
                  "loss": "AI 侵蝕：席位被取代的營收損失（US$M，累積）", "tg": "計價任務數年增（FY2028 起線性減速）", "tasks": "計價任務數（百萬次）",
                  "price": "每任務單價（US$）", "aiRev": "AI 額度用量營收：按任務計價（US$M；已含於 Cloud 營收）", "cloud": "Cloud 營收（US$M）＝核心＋按任務計價",
                  "dcg": "Data Center 營收年增（依 2028 年 3 月停止擴增、2029 年 3 月終止維護的公告時程）", "dc": "Data Center 營收（US$M）", "mkt": "Marketplace 與其他營收（US$M）",
                  "rev": "營收合計（US$M）", "gr": "營收年增率",
                  "cpt": "每任務推論成本（US$，含價格年變動）", "pcost": "按任務計價的推論成本（US$M）",
                  "emb": "內嵌（未計價）AI 推論成本（US$M）", "inc": "增量推論成本（US$M）＝按任務成本 ＋ (內嵌 − 基期成本率已含部分)",
                  "net": "AI 淨效果（US$M）＝按任務營收 − 席位取代損失 − 增量推論成本", "npc": "AI 淨效果占無侵蝕核心營收比",
                  "brk": "損益兩平每任務單價（US$；使 AI 淨效果＝0）",
                  "share": "推論成本（按任務＋內嵌）占非 GAAP 營業成本比", "chk": "檢查：營收 − (核心＋按任務計價＋Data Center＋Marketplace)"}
        for k, lab in labels.items():
            f_(T, f"A{R[k]}", lab)
        for y in range(2026, 2033):
            c, pc = YC[y], YC[y - 1]
            n = f"{c}{R['n']}"
            f_(T, f"{c}{R['yr']}", f"FY{y}{'A' if y == 2026 else 'E'}", bold=True)
            f_(T, f"{c}{R['n']}", y - 2026)
            if y == 2026:
                f_(T, f"{c}{R['core0']}", "=h_cloud_26", "#,##0.0")
                f_(T, f"{c}{R['core']}", f"={c}{R['core0']}", "#,##0.0")
                f_(T, f"{c}{R['loss']}", 0, "#,##0.0")
                f_(T, f"{c}{R['tasks']}", 0, "#,##0.0")
                f_(T, f"{c}{R['price']}", "=price_0", "0.000")
                f_(T, f"{c}{R['dc']}", "=h_dc_26", "#,##0.0")
                f_(T, f"{c}{R['mkt']}", "=h_mkt_26", "#,##0.0")
                f_(T, f"{c}{R['gr']}", f"={c}{R['rev']}/h_rev_25-1", "0.0%")
                f_(T, f"{c}{R['pcost']}", 0, "#,##0.00")
            else:
                f_(T, f"{c}{R['g0']}", f"=IF({n}=1,g_cl_27,g_up_28+(g_up_32-g_up_28)*({n}-2)/4)", "0.0%")
                f_(T, f"{c}{R['e']}", 0 if y == 2027 else f"=repl_{s}*seat_sh", "0.00%")
                f_(T, f"{c}{R['core0']}", f"={pc}{R['core0']}*(1+{c}{R['g0']})", "#,##0.0")
                f_(T, f"{c}{R['core']}", f"={pc}{R['core']}*(1+{c}{R['g0']}-{c}{R['e']})", "#,##0.0")
                f_(T, f"{c}{R['loss']}", f"={c}{R['core0']}-{c}{R['core']}", "#,##0.0")
                if y == 2027:
                    f_(T, f"{c}{R['tasks']}", "=ai_rev_27/price_0", "#,##0.0")
                    f_(T, f"{c}{R['price']}", "=price_0*tk_pscale^link_pass", "0.000")
                else:
                    f_(T, f"{c}{R['tg']}", f"=MAX(0,tg_{s}*(1-tg_fade*({n}-2)))", "0.0%")
                    f_(T, f"{c}{R['tasks']}", f"={pc}{R['tasks']}*(1+{c}{R['tg']})", "#,##0.0")
                    f_(T, f"{c}{R['price']}", f"=price_0*(1+dp_{s})^({n}-1)*tk_pscale^link_pass", "0.000")
                dcg = {2027: "dc_27", 2028: "dc_28", 2029: "dc_29", 2030: "dc_30", 2031: "dc_tail", 2032: "dc_tail"}[y]
                f_(T, f"{c}{R['dcg']}", f"={dcg}", "0.0%")
                f_(T, f"{c}{R['dc']}", f"={pc}{R['dc']}*(1+{c}{R['dcg']})", "#,##0.0")
                f_(T, f"{c}{R['mkt']}", f"={pc}{R['mkt']}*(1+{'g_mk_27' if y == 2027 else 'g_mk'})", "#,##0.0")
                f_(T, f"{c}{R['gr']}", f"={c}{R['rev']}/{pc}{R['rev']}-1", "0.0%")
            f_(T, f"{c}{R['aiRev']}", f"={c}{R['tasks']}*{c}{R['price']}", "#,##0.0")
            f_(T, f"{c}{R['cloud']}", f"={c}{R['core']}+{c}{R['aiRev']}", "#,##0.0")
            f_(T, f"{c}{R['rev']}", f"={c}{R['cloud']}+{c}{R['dc']}+{c}{R['mkt']}", "#,##0.0")
            if y >= 2027:
                f_(T, f"{c}{R['cpt']}", f"=tk_cost0*(1+pd_tok)^{n}", "0.00000")
                f_(T, f"{c}{R['pcost']}", f"={c}{R['tasks']}*{c}{R['cpt']}", "#,##0.00")
                f_(T, f"{c}{R['emb']}", f"=emb_pct*$E{R['rev']}*((1+emb_g)*(1+pd_tok))^{n}*tk_pscale", "#,##0.0")
                f_(T, f"{c}{R['inc']}", f"={c}{R['pcost']}+({c}{R['emb']}-emb_pct*{c}{R['rev']})", "#,##0.0")
                f_(T, f"{c}{R['net']}", f"={c}{R['aiRev']}-{c}{R['loss']}-{c}{R['inc']}", "#,##0.0")
                f_(T, f"{c}{R['npc']}", f"={c}{R['net']}/{c}{R['core0']}", "0.0%")
                f_(T, f"{c}{R['brk']}", f"=IFERROR(({c}{R['loss']}+{c}{R['inc']})/{c}{R['tasks']},\"n/m\")", "0.00")
                f_(T, f"{c}{R['share']}", f"=({c}{R['pcost']}+{c}{R['emb']})/PL!{c}{PB[s]['ngcogs']}", "0.0%")
            f_(T, f"{c}{R['chk']}", f"={c}{R['rev']}-({c}{R['core']}+{c}{R['aiRev']}+{c}{R['dc']}+{c}{R['mkt']})", "0.000")
    T.column_dimensions["A"].width = 70
    # ───────── PL ─────────
    P = W["PL"]
    f_(P, "A1", "PL — 損益（GAAP 為主；Non-GAAP 為公司自訂口徑，另列；US$M；EPS US$）。官方報告分部：單一應報導分部；營收線＝Cloud、Data Center、Server（FY2024 止）、Marketplace 與其他（segments.json）。", bold=True)
    P["A2"] = "FY2024A–FY2026A 為實績（Hist 頁）；FY2027E 起為模型（三情境 A／B／C 並列；成本率以 FY2026 與近四季為錨點）。會計年度＝7 月至 6 月。最下方為標準損益表（情境 B）。"
    cf = W["CF"]
    f_(cf, "A1", "CF — 現金流與 DCF（FCFF＝NOPAT＋折舊攤銷 − 資本支出＋營運資金流入；股票薪酬不加回，加回只作敏感度）。US$M；DCF 折現到評價日 2026-09-30（FY2027 第 1 季末；期中慣例）；FY2027 欄為剩餘三季 stub（全年 FCFF − 第 1 季實績 FCFF，見 q1f 列），折現期間＝剩餘三季中點（0.375 年）；FY2033–FY2037 為延伸期（G13b）。", bold=True)
    f_(cf, "A2", "FY2026 欄為實績（自由現金流＝營業現金流 − 資本支出）。收支關卡＝FY2027–FY2031 自由現金流減股利（Atlassian 無股利）。")
    f_(cf, "A3", "收支關卡：FY2027–FY2031 自由現金流減股利合計（US$M；A／B／C 三情境；正值＝通過）")
    for s, c in zip(SC, "BCD"):
        f_(cf, f"{c}3", f"=C{CB[s]['gate']}", "#,##0")
    f_(cf, "A4", "預測期最低年末現金與投資（US$M；A／B／C）")
    for s, c in zip(SC, "BCD"):
        f_(cf, f"{c}4", f"=C{CB[s]['mincash']}", "#,##0")
    for s in SC:
        R, B_, C_ = PB[s], TB[s], CB[s]
        f_(P, f"A{R['title']}", f"{SCN_NAME[s]}：損益表（GAAP；US$M；EPS 為 US$）", bold=True)
        pl_labels = {"yr": "年度", "cloud": "Cloud", "dc": "Data Center（FY2024 含 Server）", "mkt": "Marketplace 與其他", "rev": "營收", "g": "營收年增率", "chk": "檢查：營收線合計 − 營收合計（實績對 Hist；預測對 Thesis）",
                     "core": "Cloud 核心營收（命題子列；含席位侵蝕）", "airev": "AI 額度用量營收（命題子列；按任務計價）", "chk2": "檢查：命題子列（核心＋AI 用量）− Cloud 營收",
                     "cogs": "營業成本（GAAP）", "gp": "毛利（GAAP）", "gm": "毛利率（GAAP）", "opx": "營業費用（GAAP，含重組）", "ebit": "營業利益（GAAP）",
                     "ebitm": "營業利益率（GAAP）", "oth": "其他收入（淨利息與其他）", "pt": "稅前利益", "tax": "所得稅", "ni": "稅後淨利（GAAP）", "nim": "淨利率（GAAP）",
                     "eps": "EPS（GAAP 稀釋，US$）", "nig": "淨利年增率", "sh": "稀釋股數（百萬股；年平均）", "she": "期末稀釋股數（百萬股；EPS 口徑）",
                     "ngcogs": "非 GAAP 營業成本（含增量 AI 推論）", "ngopx": "非 GAAP 營業費用", "ngop": "非 GAAP 營業利益（公司口徑）", "ngopm": "非 GAAP 營業利益率",
                     "sbc": "股票薪酬（現金流量表口徑，不含雇主薪資稅）", "sbcp": "股票薪酬占營收（G13 量測列）", "adj": "非 GAAP 調節其他項（購入無形資產攤銷等）", "restr": "重組費用", "ngeps": "非 GAAP 稀釋 EPS（US$）",
                     "inf": "增量 AI 推論成本（已含於非 GAAP 營業成本）"}
        for k, lab in pl_labels.items():
            f_(P, f"A{R[k]}", lab)
        for y in YEARS:
            c = YC[y]
            pc = YC[y - 1] if y > 2024 else None
            f_(P, f"{c}{R['yr']}", f"FY{y}{'A' if y <= 2026 else 'E'}", bold=True)
            hs = {2024: "24", 2025: "25", 2026: "26"}.get(y)
            if hs:
                H_ = lambda k: f"h_{k}_{hs}"
                f_(P, f"{c}{R['cloud']}", f"={H_('cloud')}", "#,##0.0")
                f_(P, f"{c}{R['dc']}", f"={H_('dc')}+{H_('srv')}", "#,##0.0")
                f_(P, f"{c}{R['mkt']}", f"={H_('mkt')}", "#,##0.0")
                f_(P, f"{c}{R['cogs']}", f"={H_('cogs')}", "#,##0.0")
                f_(P, f"{c}{R['ebit']}", f"={H_('oi')}", "#,##0.0")
                f_(P, f"{c}{R['opx']}", f"={c}{R['gp']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['gp']}", f"={c}{R['rev']}-{c}{R['cogs']}", "#,##0.0")
                f_(P, f"{c}{R['pt']}", f"={H_('pt')}", "#,##0.0")
                f_(P, f"{c}{R['oth']}", f"={c}{R['pt']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['tax']}", f"={H_('tx')}", "#,##0.0")
                f_(P, f"{c}{R['ni']}", f"={H_('ni')}", "#,##0.0")
                f_(P, f"{c}{R['sh']}", f"={H_('dsh')}", "#,##0.0")
                f_(P, f"{c}{R['eps']}", f"={H_('ni')}/{H_('dsh')}", "0.00")
                f_(P, f"{c}{R['sbc']}", f"={H_('sbc')}", "#,##0.0")
                f_(P, f"{c}{R['ngop']}", f"={H_('ngoi')}", "#,##0.0")
                f_(P, f"{c}{R['ngcogs']}", f"={H_('ngcogs')}", "#,##0.0")
                f_(P, f"{c}{R['ngopx']}", f"={c}{R['rev']}-{c}{R['ngcogs']}-{c}{R['ngop']}", "#,##0.0")
                f_(P, f"{c}{R['restr']}", f"={H_('rstr')}", "#,##0.0")
                f_(P, f"{c}{R['adj']}", f"={c}{R['ngop']}-{c}{R['ebit']}-{c}{R['sbc']}-{c}{R['restr']}", "#,##0.0")
                f_(P, f"{c}{R['ngeps']}", f"={H_('ngeps')}", "0.00")
                f_(P, f"{c}{R['she']}", "=sh_eps0" if y == 2026 else "未找到", "#,##0.0")
                f_(P, f"{c}{R['core']}", "n/a")
                f_(P, f"{c}{R['airev']}", "n/a")
                f_(P, f"{c}{R['chk2']}", "n/a")
                f_(P, f"{c}{R['inf']}", "n/a")
                f_(P, f"{c}{R['chk']}", f"={c}{R['cloud']}+{c}{R['dc']}+{c}{R['mkt']}-{H_('rev')}", "0.000")
            else:
                f_(P, f"{c}{R['cloud']}", f"=Thesis!{c}{B_['cloud']}", "#,##0.0")
                f_(P, f"{c}{R['dc']}", f"=Thesis!{c}{B_['dc']}", "#,##0.0")
                f_(P, f"{c}{R['mkt']}", f"=Thesis!{c}{B_['mkt']}", "#,##0.0")
                f_(P, f"{c}{R['core']}", f"=Thesis!{c}{B_['core']}", "#,##0.0")
                f_(P, f"{c}{R['airev']}", f"=Thesis!{c}{B_['aiRev']}", "#,##0.0")
                f_(P, f"{c}{R['chk2']}", f"={c}{R['core']}+{c}{R['airev']}-{c}{R['cloud']}", "0.000")
                f_(P, f"{c}{R['inf']}", f"=Thesis!{c}{B_['inc']}", "#,##0.0")
                f_(P, f"{c}{R['ngcogs']}", f"=ng_cogs*{c}{R['rev']}+{c}{R['inf']}", "#,##0.0")
                f_(P, f"{c}{R['ngop']}", f"=h_ngoi_ltm+inc_m*({c}{R['rev']}-h_rev_ltm)+m_adj*{c}{R['rev']}-{c}{R['inf']}", "#,##0.0")
                f_(P, f"{c}{R['ngopx']}", f"={c}{R['rev']}-{c}{R['ngcogs']}-{c}{R['ngop']}", "#,##0.0")
                f_(P, f"{c}{R['sbc']}", f"=IF(sbc_old=1,h_sbc_ltm+sbc_inc*({c}{R['rev']}-h_rev_ltm),sbc_p*{c}{R['rev']})", "#,##0.0")
                f_(P, f"{c}{R['adj']}", f"=am_{y - 2000}+oadj_pct*{c}{R['rev']}", "#,##0.0")
                f_(P, f"{c}{R['restr']}", 0, "#,##0.0")
                f_(P, f"{c}{R['ebit']}", f"={c}{R['ngop']}-{c}{R['sbc']}-{c}{R['adj']}", "#,##0.0")
                f_(P, f"{c}{R['cogs']}", f"={c}{R['ngcogs']}+cogs_adj_sh*({c}{R['sbc']}+{c}{R['adj']})", "#,##0.0")
                f_(P, f"{c}{R['gp']}", f"={c}{R['rev']}-{c}{R['cogs']}", "#,##0.0")
                f_(P, f"{c}{R['opx']}", f"={c}{R['gp']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['oth']}", f"=int_y*CF!{pc}{C_['cash']}-kd_pre*debt_0", "#,##0.0")
                f_(P, f"{c}{R['pt']}", f"={c}{R['ebit']}+{c}{R['oth']}", "#,##0.0")
                f_(P, f"{c}{R['tax']}", f"=MAX(0,{c}{R['pt']})*tax", "#,##0.0")
                f_(P, f"{c}{R['ni']}", f"={c}{R['pt']}-{c}{R['tax']}", "#,##0.0")
                n_ = y - 2026
                f_(P, f"{c}{R['she']}", f"={pc}{R['she']}+({c}{R['sbc']}-CF!{c}{C_['bb']})/(px*(1+ke)^({n_}-0.5))", "#,##0.00")
                f_(P, f"{c}{R['sh']}", f"=AVERAGE({pc}{R['she']},{c}{R['she']})", "#,##0.00")
                f_(P, f"{c}{R['eps']}", f"={c}{R['ni']}/{c}{R['sh']}", "0.00")
                f_(P, f"{c}{R['ngeps']}", f"=({c}{R['ngop']}+{c}{R['oth']})*(1-tax)/{c}{R['sh']}", "0.00")
                f_(P, f"{c}{R['chk']}", f"={c}{R['cloud']}+{c}{R['dc']}+{c}{R['mkt']}-{c}{R['rev']}", "0.000")
            f_(P, f"{c}{R['rev']}", f"={c}{R['cloud']}+{c}{R['dc']}+{c}{R['mkt']}", "#,##0.0")
            if y > 2024:
                f_(P, f"{c}{R['g']}", f"={c}{R['rev']}/{pc}{R['rev']}-1", "0.0%")
                f_(P, f"{c}{R['nig']}", f'=IF({pc}{R["ni"]}<=0,"n/m",{c}{R["ni"]}/{pc}{R["ni"]}-1)', "0.0%")
            else:
                f_(P, f"{c}{R['g']}", "n/m")
                f_(P, f"{c}{R['nig']}", "n/m")
            f_(P, f"{c}{R['gm']}", f"={c}{R['gp']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['ebitm']}", f"={c}{R['ebit']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['nim']}", f"={c}{R['ni']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['ngopm']}", f"={c}{R['ngop']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['sbcp']}", f"={c}{R['sbc']}/{c}{R['rev']}", "0.0%")
        # ── CF 區塊 ──
        f_(cf, f"A{C_['title']}", f"{SCN_NAME[s]}：現金流與 DCF（US$M；FY2033–FY2037 為延伸期）", bold=True)
        cl = {"yr": "年度", "rev": "營收", "gr": "營收年增率（FY2033 起線性收斂到永續成長率）", "ebit": "營業利益（GAAP；延伸期見 sbcp 與 m32 列說明）", "tax": "稅率", "nopat": "NOPAT＝EBIT ×（1 − 稅率）（EBIT 為負時不課稅，無稅盾）",
              "da": "＋折舊與攤銷（含購入無形資產攤銷）", "cx": "− 資本支出", "wc": "＋營運資金流入（遞延營收等）", "sbcab": "＋股票薪酬加回（預設 0）", "fcff": "＝無槓桿自由現金流（FCFF；SBC 費用化）",
              "int": "稅後其他收入（現金收益）", "fcf": "自由現金流（現金口徑近似）＝FCFF＋非現金 SBC＋稅後其他收入", "bb": "回購", "cash": "年末現金與投資",
              "t": "折現時點（自評價日，年；期中）", "cf": "DCF 現金流", "df": "折現因子", "pv": "現值",
              "sbcp": "SBC（現金流量表口徑，不含雇主薪資稅）占營收（FY2033–FY2037 向 In 頁 sbc_term 線性收斂；G13、G14）", "sbcamt": "SBC 金額（US$M）",
              "cxr": "資本支出占營收（延伸期由 FY2032 比率線性走到 c37）", "fn": "FCFF ÷ NOPAT（NOPAT 為正時；c37 規則下 FY2037 ＝ 1 − g ÷ RONIC）",
              "spv": "明確期與延伸期現值合計（ext_on＝0 時只含明確期）", "n33": "終年 NOPAT × (1＋g)（終值用 NOPAT；虧損年不認稅盾）", "tv": "終值", "tvdf": "終值折現因子（折現年數＝評價日到最後一個預測年度年底）", "tvpv": "終值現值",
              "ev": "企業價值 EV（原始讀數）", "evf": "加權用企業價值（ev_floor＝1 時 MAX(0, EV)；G9-1）", "nc": "＋淨現金（現金＋策略性投資 − 債務本金 − 營業租賃〔基準 0〕）", "eq": "股權價值（原始）",
              "shv": "評價股數（百萬股；含 RSU 扣預期沒收與選擇權）", "ps0": "每股價值（評價日，US$；原始）", "ps0f": "加權用每股價值（評價日，US$；以加權用 EV 計）",
              "ps1": "每股價值（目標時點，US$；原始）", "ps1f": "加權用每股價值（目標時點，US$；進 Val 頁 DCF 目標價）", "tvsh": "終值占 EV",
              "gate": "收支關卡：FY2027–FY2031 自由現金流減股利合計（US$M）", "mincash": "預測期最低年末現金與投資（US$M）",
              "sbcpv": "對照：SBC 稅後現值（明確期與延伸期；不含終值；每股，US$，目標時點；CrowdStrike 慣例）",
              "c37": "c37＝FY2037 資本支出目標占營收＝d37＋w37＋(g÷RONIC)×MAX(0,NOPAT37)÷營收37", "w37": "w37＝FY2037 營運資金淨流入 ÷ 營收37",
              "tvck": "終值一致性：FY2037 FCFF ÷ NOPAT − (1 − g ÷ RONIC)（ext_on＝1、ext_cx＝1 且 NOPAT 為正時應為 0）", "m32": "m32＝FY2032（非 GAAP 營業利益 − SBC）÷ 營收（延伸期 EBIT 率起點）",
              "tebit": "終值前最後一年 EBIT（ext_on＝1 為 FY2037，否則 FY2032）",
              "q1c": "FY2027 第 1 季實績現金口徑自由現金流＝營業現金流 − 資本支出（10-Q 現金流量表；US$M）",
              "q1f": "FY2027 第 1 季實績 FCFF（SBC 費用化口徑）＝q1c − (1 − sbc_ab)×SBC −（利息收入 − 利息費用）×(1 − 稅率)；DCF 的 FY2027 欄＝全年 FCFF − 本格（剩餘三季 stub）"}
        for k, lab in cl.items():
            f_(cf, f"A{C_[k]}", lab)
        for y in range(2026, 2038):
            c = YC[y]
            pc = YC[y - 1] if y > 2026 else None
            f_(cf, f"{c}{C_['yr']}", f"FY{y}{'A' if y == 2026 else 'E'}", bold=True)
            if y == 2026:
                f_(cf, f"{c}{C_['rev']}", f"=PL!{c}{R['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['fcf']}", "=h_cfo_26-h_ppe_26", "#,##0.0")
                f_(cf, f"{c}{C_['cash']}", "=h_cashinv_26", "#,##0.0")
                continue
            k_ = y - 2032
            if y <= 2032:
                f_(cf, f"{c}{C_['rev']}", f"=PL!{c}{R['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['gr']}", f"=PL!{c}{R['g']}", "0.0%")
                f_(cf, f"{c}{C_['ebit']}", f"=PL!{c}{R['ebit']}", "#,##0.0")
                f_(cf, f"{c}{C_['da']}", f"=dep_pct*{c}{C_['rev']}+am_{y - 2000}", "#,##0.0")
                f_(cf, f"{c}{C_['cx']}", f"=cx_pct*{c}{C_['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['sbcab']}", f"=sbc_ab*PL!{c}{R['sbc']}", "#,##0.0")
                f_(cf, f"{c}{C_['sbcp']}", f"=PL!{c}{R['sbcp']}", "0.0%")
                f_(cf, f"{c}{C_['sbcamt']}", f"=PL!{c}{R['sbc']}-h_sbc_q127" if y == 2027 else f"=PL!{c}{R['sbc']}", "#,##0.0")
                f_(cf, f"{c}{C_['cxr']}", f"={c}{C_['cx']}/{c}{C_['rev']}", "0.00%")
            else:
                f_(cf, f"{c}{C_['gr']}", f"=$K{C_['gr']}+(g_tv-$K{C_['gr']})*{k_}/5", "0.0%")
                f_(cf, f"{c}{C_['rev']}", f"={pc}{C_['rev']}*(1+{c}{C_['gr']})", "#,##0.0")
                f_(cf, f"{c}{C_['sbcp']}", f"=$K{C_['sbcp']}-sbc_conv*($K{C_['sbcp']}-sbc_term)*{k_}/5", "0.0%")
                f_(cf, f"{c}{C_['sbcamt']}", f"={c}{C_['sbcp']}*{c}{C_['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['ebit']}", f"=($C{C_['m32']}+(1-sbc_cash)*($K{C_['sbcp']}-{c}{C_['sbcp']}))*{c}{C_['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['da']}", f"=dep_pct*{c}{C_['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['cxr']}", f"=$K{C_['cxr']}+(IF(ext_cx=1,$C{C_['c37']},$K{C_['cxr']})-$K{C_['cxr']})*{k_}/5", "0.00%")
                f_(cf, f"{c}{C_['cx']}", f"={c}{C_['cxr']}*{c}{C_['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['sbcab']}", f"=sbc_ab*{c}{C_['sbcamt']}", "#,##0.0")
            f_(cf, f"{c}{C_['tax']}", "=tax", "0.0%")
            f_(cf, f"{c}{C_['nopat']}", f"=IF({c}{C_['ebit']}>0,{c}{C_['ebit']}*(1-{c}{C_['tax']}),{c}{C_['ebit']})", "#,##0.0")
            f_(cf, f"{c}{C_['wc']}", f"=nwc_k*({c}{C_['rev']}-{pc}{C_['rev']})", "#,##0.0")
            f_(cf, f"{c}{C_['fcff']}", f"={c}{C_['nopat']}+{c}{C_['da']}-{c}{C_['cx']}+{c}{C_['wc']}+{c}{C_['sbcab']}", "#,##0.0")
            f_(cf, f"{c}{C_['fn']}", f'=IF({c}{C_["nopat"]}>0,{c}{C_["fcff"]}/{c}{C_["nopat"]},"N/M")', "0.000")
            if y <= 2032:
                f_(cf, f"{c}{C_['int']}", f"=PL!{c}{R['oth']}*(1-IF(PL!{c}{R['pt']}>0,tax,0))", "#,##0.0")
                f_(cf, f"{c}{C_['fcf']}", f"={c}{C_['fcff']}+(1-sbc_ab)*PL!{c}{R['sbc']}+{c}{C_['int']}", "#,##0.0")
                f_(cf, f"{c}{C_['bb']}", f"=bb_pct*{c}{C_['fcf']}", "#,##0.0")
                if y == 2027:   # 評價日 2026-09-30：期初現金為 9-30 實績，只加剩餘三季現金流（全年 − 第 1 季實績）
                    f_(cf, f"{c}{C_['cash']}", f"=cash_0+({c}{C_['fcf']}-$C{C_['q1c']})*(1-bb_pct)", "#,##0.0")
                else:
                    f_(cf, f"{c}{C_['cash']}", f"={pc}{C_['cash']}+{c}{C_['fcf']}-{c}{C_['bb']}", "#,##0.0")
            if y == 2027:
                f_(cf, f"{c}{C_['t']}", "=((DATE(2027,6,30)-val_date)/365)/2", "0.000")
                f_(cf, f"{c}{C_['cf']}", f"={c}{C_['fcff']}-$C{C_['q1f']}", "#,##0.0")
            else:
                f_(cf, f"{c}{C_['t']}", f"=(DATE(2026,6,30)-val_date)/365+mid+{y - 2027}", "0.000")
                f_(cf, f"{c}{C_['cf']}", f"={c}{C_['fcff']}", "#,##0.0")
            f_(cf, f"{c}{C_['df']}", f"=1/(1+wacc)^{c}{C_['t']}", "0.0000")
            f_(cf, f"{c}{C_['pv']}", f"={c}{C_['cf']}*{c}{C_['df']}", "#,##0.0")
        X = lambda k: f"C{C_[k]}"
        f_(cf, X("m32"), f"=(PL!K{R['ngop']}-PL!K{R['sbc']})/PL!K{R['rev']}", "0.0%")
        f_(cf, X("w37"), f"=P{C_['wc']}/P{C_['rev']}", "0.00%")
        f_(cf, X("c37"), f"=P{C_['da']}/P{C_['rev']}+{X('w37')}+(g_tv/ronic)*MAX(0,P{C_['nopat']})/P{C_['rev']}", "0.00%")
        f_(cf, X("tvck"), f'=IF(AND(ext_on=1,P{C_["nopat"]}>0),P{C_["fcff"]}/P{C_["nopat"]}-(1-g_tv/ronic),"n/a")', "0.0000")
        f_(cf, X("tebit"), f"=IF(ext_on=1,P{C_['ebit']},K{C_['ebit']})", "#,##0.0")
        f_(cf, X("q1c"), "=h_cfo_q127-h_ppe_q127", "#,##0.0")
        f_(cf, X("q1f"), f"={X('q1c')}-(1-sbc_ab)*h_sbc_q127-(h_iinc_q127-h_iexp_q127)*(1-tax)", "#,##0.0")
        f_(cf, X("spv"), f"=SUM(F{C_['pv']}:K{C_['pv']})+ext_on*SUM(L{C_['pv']}:P{C_['pv']})", "#,##0.0")
        f_(cf, X("n33"), f"=IF({X('tebit')}>0,{X('tebit')}*(1-tax),{X('tebit')})*(1+g_tv)", "#,##0.0")
        f_(cf, X("tv"), f"=IF(tv_alt=1,IF(ext_on=1,P{C_['fcff']},K{C_['fcff']})*(1+g_tv)/(wacc-g_tv),{X('n33')}*(1-g_tv/ronic)/(wacc-g_tv))", "#,##0.0")
        f_(cf, X("tvdf"), "=1/(1+wacc)^((DATE(2026,6,30)-val_date)/365+IF(ext_on=1,11,6))", "0.0000")
        f_(cf, X("tvpv"), f"={X('tv')}*{X('tvdf')}", "#,##0.0")
        f_(cf, X("ev"), f"={X('spv')}+{X('tvpv')}", "#,##0.0")
        f_(cf, X("evf"), f"=IF(ev_floor=1,MAX(0,{X('ev')}),{X('ev')})", "#,##0.0")
        f_(cf, X("nc"), "=cash_0+strat_inv-debt_0-lease_op", "#,##0.0")
        f_(cf, X("eq"), f"={X('ev')}+{X('nc')}", "#,##0.0")
        f_(cf, X("shv"), "=sh_val", "0.000")
        f_(cf, X("ps0"), f"={X('eq')}/{X('shv')}", "0.00")
        f_(cf, X("ps0f"), f"=MAX(0,({X('evf')}+{X('nc')})/{X('shv')})", "0.00")
        f_(cf, X("ps1"), f"={X('ps0')}*(1+ke)^t_tgt", "0.00")
        f_(cf, X("ps1f"), f"={X('ps0f')}*(1+ke)^t_tgt", "0.00")
        f_(cf, X("tvsh"), f"={X('tvpv')}/{X('ev')}", "0.0%")
        f_(cf, X("gate"), f"=SUM(F{C_['fcf']}:J{C_['fcf']})", "#,##0.0")
        f_(cf, X("mincash"), f"=MIN(F{C_['cash']}:K{C_['cash']})", "#,##0.0")
        f_(cf, X("sbcpv"), f"=((SUMPRODUCT(F{C_['sbcamt']}:K{C_['sbcamt']},F{C_['df']}:K{C_['df']})+ext_on*SUMPRODUCT(L{C_['sbcamt']}:P{C_['sbcamt']},L{C_['df']}:P{C_['df']}))*(1-tax))/{X('shv')}*(1+ke)^t_tgt", "0.00")
    cf.column_dimensions["A"].width = 62
    P.column_dimensions["A"].width = 58
    # 標準損益表（情境 B；HTML 用）
    S0 = SIS
    f_(P, f"A{S0['title']}", "標準損益表（情境 B 基準；GAAP；US$M；EPS US$；FY2024A–FY2026A 實績、FY2027E 起預測）。GAAP 為主，Non-GAAP 為公司自訂口徑（排除股票薪酬、購入無形資產攤銷、重組等），列於最後兩列。", bold=True)
    rb = PB["B"]
    sis_map = [("rev", "營收", "rev", "#,##0.0"), ("g", "營收年增率", "g", "0.0%"), ("cogs", "營業成本", "cogs", "#,##0.0"), ("gp", "毛利", "gp", "#,##0.0"),
               ("gm", "毛利率", "gm", "0.0%"), ("opx", "營業費用", "opx", "#,##0.0"), ("ebit", "營業利益", "ebit", "#,##0.0"), ("ebitm", "營業利益率", "ebitm", "0.0%"),
               ("oth", "其他收入", "oth", "#,##0.0"), ("pt", "稅前利益", "pt", "#,##0.0"), ("tax", "所得稅", "tax", "#,##0.0"), ("ni", "淨利", "ni", "#,##0.0"),
               ("nim", "淨利率", "nim", "0.0%"), ("eps", "EPS（GAAP 稀釋，US$）", "eps", "0.00"), ("nig", "淨利年增率", "nig", "0.0%"),
               ("ngeps", "非 GAAP EPS（公司口徑，US$）", "ngeps", "0.00"), ("ngop", "非 GAAP 營業利益（公司口徑）", "ngop", "#,##0.0"), ("ngopm", "非 GAAP 營業利益率", "ngopm", "0.0%")]
    f_(P, f"A{S0['yr']}", "年度")
    for y in YEARS:
        c = YC[y]
        f_(P, f"{c}{S0['yr']}", f"=PL!{c}{rb['yr']}", bold=True)
    for k, lab, src, nf in sis_map:
        f_(P, f"A{S0[k]}", lab)
        for y in YEARS:
            c = YC[y]
            f_(P, f"{c}{S0[k]}", f"={c}{rb[src]}", nf)
    # ───────── Val ─────────
    assert PB["B"]["rev"] == 48, "In 頁 g_rest27、g_cy_co 直接引用 PL 第 48 列（情境 B 營收）；列號改了要同步"
    V = W["Val"]
    VKEYS = ["tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "updcf", "tier", "rec_val", "gatev", "gatechk", "rec", "per", "gate_all", "tvsh2", "bdist", "uattr", "dep", "scen", "perel",
             "gap", "gap_sbc", "gap_time", "gap_lev", "gap_mult", "ab_ps0", "ab_tp", "ab_up", "pe_now", "san_dcf", "san_ev", "san_rec", "san_g", "san_m27", "san_diag",
             "tc_ebit", "tc_ord", "tc_flag", "fn_row", "sbc_last"]
    VR = {k: 6 + i for i, k in enumerate(VKEYS)}
    vw0 = VR["sbc_last"] + 3
    vw = {k: vw0 + 1 + i for i, k in enumerate(["rf", "beta", "erp", "ke", "kd", "tax", "mc", "wd", "wacc", "g", "ronic", "sh_basic", "rsu", "opt", "sh_val"])}
    VR["wacc_hdr"] = vw0
    d0 = vw["sh_val"] + 3
    VR["dcf_hdr"] = d0
    dsum_keys = ["spv", "tvpv", "ev", "nc", "eq", "shv", "ps0", "ps1", "tvsh"]
    VR["dsum0"] = d0 + 2
    c0 = VR["dsum0"] + len(dsum_keys) + 2
    VR["cmp_hdr"] = c0
    cmp_keys = ["r1", "r2", "wt", "ttm", "ps", "shs", "cmpps", "e1", "e2", "w1", "ntm"]
    VR["cmp0"] = c0 + 2
    p0 = VR["cmp0"] + len(cmp_keys) + 2
    VR["peer_hdr"] = p0
    VR["peer0"] = p0 + 2
    f_(V, "A1", tf("Val — 目標價（股價基準日＋12 個月＝", ("tp_date", "yyyy-mm-dd"), "）＝DCF ", ("w_dcf", "0%"), "＋Comparable ", ("1-w_dcf", "0%"), "（情境 A／B／C 依權重加權）"))
    f_(V, "A2", "DCF：FCFF（NOPAT＋折舊攤銷 − 資本支出＋營運資金流入；股票薪酬不加回）以 WACC 折現到評價日 2026-09-30（期中慣例；FY2027 只計剩餘三季 stub）；FY2033–FY2037 為延伸期（G13b）；終值＝NOPAT(終年 × (1＋g)) ×(1 − g ÷ RONIC)÷(WACC − g)，視為最後一個預測年度（FY2037）年底的價值，折現年數＝評價日到該年底（10.75 年；ext_on＝0 時為 FY2032 年底、5.75 年），再以 ke 推到目標時點。")
    f_(V, "A3", tf(f"Comparable 主腿：同業中位 P/S（{HI.PP_N} 家，價格日 {HI.PPD}；最舊同業資料日 ", ("ps_peer_date", "yyyy-mm-dd"), f"，逾期 {HI.PP['n_stale']} 家，見 Recon 第 4 節）× 相對倍數係數（P/S 與 PSG 兩讀數幾何平均）× TEAM 目標時點 TTM 營收 ÷ 流通股數（市值口徑：同業與自身 P/S 的市值都用流通股，所以除以流通股，不除以含未歸屬股票的股數；無少數股權）。主腿用 P/S 是為了與 P/S／PSG 相對值同口徑（工作單 G6）；單一分部，不做分部加總。"))
    f_(V, "A4", "結論", bold=True)
    for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"], 1):
        f_(V, f"{L_(j)}5", h, bold=True, fill=HDR)

    def vr(k, label, fb=None, nf=None, fc=None, fd=None, fe=None, nfc=None, nfd=None):
        r_ = VR[k]
        f_(V, f"A{r_}", label)
        if fb is not None:
            f_(V, f"B{r_}", fb, nf)
        if fc is not None:
            f_(V, f"C{r_}", fc, nfc or nf)
        if fd is not None:
            f_(V, f"D{r_}", fd, nfd or nf)
        if fe is not None:
            f_(V, f"E{r_}", fe)
    cmpr = {k: VR["cmp0"] + i for i, k in enumerate(cmp_keys)}
    vr("tpdcf", "DCF 目標價（情境加權）", "=" + "+".join(f"tp_w{s}*CF!C{CB[s]['ps1f']}" for s in SC), "0.00", fe="情境權重 25／50／25；每股價值以企業價值下限 0 計（G9-1，三情境 EV 皆為正時不起作用）")
    vr("tpcomp", "Comparable 目標價（同業 P/S 中位數法；情境加權）", "=" + "+".join(f"tp_w{s}*{c}{cmpr['cmpps']}" for s, c in zip(SC, "BCD")), "0.00")
    vr("tp", "目標價（DCF 與 Comparable 加權）", f"=w_dcf*B{VR['tpdcf']}+(1-w_dcf)*B{VR['tpcomp']}", "0.00", fe=tf("DCF 權重 ", ("w_dcf", "0%"), "、Comparable ", ("1-w_dcf", "0%")))
    vr("px", "現價", "=px", "0.00", fe=tf("股價基準日 ", ("px_date", "yyyy-mm-dd"), "（共用現價檔，來源見 In 頁）"))
    vr("cons", "賣方平均目標價（只作對照）", "=c_tp", "0.00", fe="StockAnalysis 頁面標示 2026-12-06，34 位；Interested-party，只作對照")
    vr("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", "+0.0%;-0.0%")
    vr("upc", "上檔空間：Comparable 目標價", f"=B{VR['tpcomp']}/px-1", "+0.0%;-0.0%")
    vr("updcf", "上檔空間：DCF 目標價", f"=B{VR['tpdcf']}/px-1", "+0.0%;-0.0%")
    vr("tier", "上檔空間級距", "=" + tier_f(f"B{VR['up']}"))
    vr("rec_val", "估值評等（依加權目標價上檔空間；五級）", "=" + tier_f(f"B{VR['up']}"), fe="五級固定規則（原則第 24 條）：> +25% 買進、> +50% 強力買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空")
    vr("gatev", "入不敷出判定用：收支關卡（情境 B；FY2027–FY2031 自由現金流減股利合計，US$M）", f"=CF!C{CB['B']['gate']}", "#,##0", fe="＝CF 頁收支關卡（情境 B）；負值＝入不敷出")
    vr("gatechk", "收支關卡判定", f'=IF(B{VR["gatev"]}>=0,"通過（FY2027–FY2031 自由現金流減股利合計為正）","不通過（資金缺口，不得買進）")', fe="先看收支再看估值（原則第 63 條）；合計 ≥ 0 為通過")
    vr("rec", "投資建議", f'=IF(AND(B{VR["gatev"]}<0,OR(B{VR["rec_val"]}="買進",B{VR["rec_val"]}="強力買進")),"收支不足",B{VR["rec_val"]})', fe="收支關卡未過時不得為買進（原則第 63 條）")
    vr("per", "期間：折現期間（評價日起）／持有期間（股價基準日起）（年）", "=t_tgt", "0.00", "=t_hold", fe=tf("評價日 ", ("val_date", "yyyy-mm-dd"), " → 目標時點 ", ("tp_date", "yyyy-mm-dd"), "；上檔空間不是年化報酬"))
    vr("gate_all", "收支關卡：FY2027–FY2031 自由現金流減股利合計（US$M；情境 A／B／C）", f"=CF!C{CB['A']['gate']}", "#,##0", f"=CF!C{CB['B']['gate']}", f"=CF!C{CB['C']['gate']}")
    vr("tvsh2", "DCF 終值占 EV（情境 A／B／C；超過約 80% 標示）", f"=CF!C{CB['A']['tvsh']}", "0.0%", f"=CF!C{CB['B']['tvsh']}", f"=CF!C{CB['C']['tvsh']}",
       fe=f'=IF(MAX(B{VR["tvsh2"]}:D{VR["tvsh2"]})>0.8,"超過 80%：估值對永續成長與 WACC 高度敏感","未超過 80%")')
    vr("bdist", "距最近評等界線（百分點；上檔空間 − 界線）／最近界線", f"=MIN(ABS(B{VR['up']}-0.5),ABS(B{VR['up']}-0.25),ABS(B{VR['up']}+0.25),ABS(B{VR['up']}+0.5))*100", "0.0",
       f'=IF(ABS(B{VR["up"]}-0.5)=B{VR["bdist"]}/100,"+50%",IF(ABS(B{VR["up"]}-0.25)=B{VR["bdist"]}/100,"+25%",IF(ABS(B{VR["up"]}+0.25)=B{VR["bdist"]}/100,"−25%","−50%")))',
       fe=f'=IF(B{VR["bdist"]}<5,"距評等界線不足 5 個百分點：評等對輸入微小變動敏感，翻轉條件見 Recon 與 Sens","距評等界線 5 個百分點以上")')
    vr("uattr", "上檔空間三段歸因：DCF 貢獻／未調整 Comparable 貢獻（係數＝1）／相對倍數調整", f"=w_dcf*B{VR['updcf']}", "+0.0%;-0.0%", f"=(1-w_dcf)*((B{VR['tpcomp']}/rel_mult)/px-1)",
       f"=B{VR['up']}-B{VR['uattr']}-C{VR['uattr']}", fe="相對倍數係數取 相對倍數歷史讀數的幾何平均基準（Derived，P/S 與 PSG 兩讀數幾何平均），第三項即其貢獻；Sens 有 P/S 單讀數、PSG 單讀數、舊法、歷史低、歷史高五案")
    vr("dep", "加權目標價中 DCF／Comparable 各占的美元", f"=w_dcf*B{VR['tpdcf']}", "0.00", f"=(1-w_dcf)*B{VR['tpcomp']}")
    vr("scen", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$；情境 A／B／C）",
       f"=w_dcf*CF!C{CB['A']['ps1f']}+(1-w_dcf)*B{cmpr['cmpps']}", "0.00", f"=w_dcf*CF!C{CB['B']['ps1f']}+(1-w_dcf)*C{cmpr['cmpps']}", f"=w_dcf*CF!C{CB['C']['ps1f']}+(1-w_dcf)*D{cmpr['cmpps']}",
       fe=f'=IF(ABS(tp_wA*B{VR["scen"]}+tp_wB*C{VR["scen"]}+tp_wC*D{VR["scen"]}-B{VR["tp"]})<0.005,"依情境權重加權後與加權目標價一致","與加權目標價不一致")')
    vr("perel", "現行相對倍數：TEAM 現價日 P/S ÷ 同業中位數／隱含重估（係數 ÷ 現行 − 1）", "=rel_ps_own", "0.00", "=rel_mult/B" + str(VR["perel"]) + "-1", nfc="+0.0%;-0.0%",
       fe=tf("TEAM 現價日 P/S 對同業中位數 ", ("rel_ps_own", "0.00"), " 倍；相對倍數係數基準 ", ("rel_mult", "0.00"), "（P/S 讀數 ", ("rm_ps", "0.00"), "、PSG 讀數 ", ("rm_psg", "0.00"), "，幾何平均，Derived）"))
    vr("gap", "DCF 與 Comparable 落差（每股，US$；Comparable − DCF，情境加權）", f"=B{VR['tpcomp']}-B{VR['tpdcf']}", "+0.00;-0.00", fe="以下四列公式分解（工作單 G2.8）")
    sbcw = "(" + "+".join(f"tp_w{s}*CF!C{CB[s]['sbcpv']}" for s in SC) + ")"
    vr("gap_sbc", "落差分解 1：股票薪酬（＝DCF 加回版 − DCF 標準版；DCF 費用化、Comparable 的 P/S 主腿不扣；SBC 稅後現值每股，明確期與延伸期，不含終值）", f"={sbcw}", "+0.00;-0.00",
       fe="股票薪酬項＝加回版 DCF 目標價 − 標準 DCF 目標價（工作單 G12 第 3 條；CrowdStrike 慣例：延伸期內的 SBC 加回，終值不加回）；P/S 主腿為股權口徑，不扣股票薪酬")
    vr("gap_time", "落差分解 2：時點（DCF 以 ke 推到目標時點；Comparable 直接用目標時點 TTM 營收）", "=0", "+0.00;-0.00", fe="兩法同為目標時點價，無時點落差；DCF 評價日價格另列於彙總表")
    vr("gap_lev", "落差分解 3：槓桿（DCF 於 EV 之上加淨現金；P/S 主腿為股權口徑，不加淨現金）", "=0", "+0.00;-0.00", fe="DCF 由 EV 加淨現金（現金 1,120.5＋策略性投資 192.7 − 債務本金 1,000）得股權價值；Comparable 主腿以股權倍數直接得股權價值，不再加淨現金；兩法終點同為股權價值，故槓桿項不另產生落差（0）（工作單 G12 第 3 條）")
    vr("gap_mult", "落差分解 4：倍數與成長（剩餘）＝落差 − 股票薪酬 − 時點 − 槓桿", f"=B{VR['gap']}-B{VR['gap_sbc']}-B{VR['gap_time']}-B{VR['gap_lev']}", "+0.00;-0.00",
       fe=tf("剩餘項：同業 P/S 中位數乘相對倍數係數所隱含的成長與利潤率，高於本模型以 WACC 折現的 FCFF 所隱含者。其中相對倍數由現行值 ", ("rel_ps_own", "0.00"), " 回到歷史基準 ", ("rel_mult", "0.00"), " 所隱含的重估（單獨點名）約 US$", (f"B{VR['tpcomp']}*(1-rel_ps_own/rel_mult)", "0.00"), "（Comparable 目標價 ×（1 − 現行值 ÷ 係數））"))
    ps0w = "(" + "+".join(f"tp_w{s}*CF!C{CB[s]['ps0f']}" for s in SC) + ")"
    vr("ab_ps0", "對照：DCF（股票薪酬加回）每股價值，評價日（US$；情境加權；不進加權目標價）", f"={ps0w}+B{VR['gap_sbc']}/(1+ke)^t_tgt", "0.00",
       fe=tf("費用化讀數 ", (f"{ps0w}", "0.00"), " ＋ 股票薪酬稅後現值（明確期與延伸期）折到評價日 ", (f"B{VR['gap_sbc']}/(1+ke)^t_tgt", "0.00"), "；股數不變（不計入 SBC 對股數的稀釋）"))
    vr("ab_tp", "對照：DCF（股票薪酬加回）目標價（US$；情境加權；不進加權目標價）", f"=B{VR['tpdcf']}+B{VR['gap_sbc']}", "0.00",
       fe=tf("DCF 目標價 ", (f"B{VR['tpdcf']}", "0.00"), " ＋ 股票薪酬稅後現值 ", (f"B{VR['gap_sbc']}", "0.00"), "（工作單 G5.3：只作對照，加權目標價仍用費用化的 DCF）"))
    vr("ab_up", "對照：DCF（股票薪酬加回）目標價相對現價", f"=B{VR['ab_tp']}/px-1", "+0.0%;-0.0%",
       fe=tf("費用化 DCF 相對現價 ", (f"B{VR['updcf']}", "+0.0%;-0.0%"), "；加回後與 Comparable ", (f"B{VR['tpcomp']}", "0.00"), " 差 ", (f"B{VR['tpcomp']}-B{VR['ab_tp']}", "0.00"), " 美元"))
    vr("pe_now", "現價隱含 P/E：現價 ÷ 本模型 NTM 非 GAAP EPS（目標時點，情境 B）", f"=px/C{cmpr['ntm']}", "0.0", fe="只作對照；EPS 用年平均稀釋股數，DCF 用含全數 RSU 的評價股數")
    vr("san_dcf", "合理性關卡 1（G3.3）：DCF 目標價 ÷ 現價（<25% 或 >4 倍須診斷）", f"=B{VR['tpdcf']}/px", "0.00", f'=IF(OR(B{VR["san_dcf"]}<0.25,B{VR["san_dcf"]}>4),"觸發","通過")')
    vr("san_ev", "合理性關卡 2：企業價值（情境 B，US$M；為負須診斷）", f"=CF!C{CB['B']['ev']}", "#,##0", f'=IF(B{VR["san_ev"]}<=0,"觸發","通過")')
    vr("san_rec", "合理性關卡 3：估值評等（強力買進或強力放空須診斷）", f"=B{VR['rec_val']}", "@", f'=IF(OR(B{VR["san_rec"]}="強力放空",B{VR["san_rec"]}="強力買進"),"觸發","通過")')
    vr("san_g", "合理性關卡 4：FY2027 營收與非 GAAP 營業利益率對公司指引（Interested-party，只作對照）的最大相對差距（>10% 須診斷）",
       f"=MAX(ABS(PL!F{PB['B']['rev']}/(h_rev_26*(1+g_rev_g27))-1),ABS(PL!F{PB['B']['ngopm']}/g_ngm27-1))", "0.0%", f'=IF(B{VR["san_g"]}>0.1,"觸發","通過")')
    vr("san_m27", "對照：FY2027 GAAP 營業利益率（模型，情境 B）對公司指引約 5.0% 的相對差距（指引為 Interested-party，不入關卡）", f"=PL!F{PB['B']['ebitm']}/g_gm27-1", "+0.0%;-0.0%")
    vr("san_diag", "診斷結論",
       f'=IF(COUNTIF(C{VR["san_dcf"]}:C{VR["san_rec"]},"觸發")+IF(C{VR["san_g"]}="觸發",1,0)=0,"四項關卡皆通過：DCF 目標價為現價的 "&TEXT(B{VR["san_dcf"]},"0%")&"，EV 為正，評等 "&B{VR["rec_val"]}&"，FY2027 對指引最大差距 "&TEXT(B{VR["san_g"]},"0.0%")&"；DCF 與 Comparable 差距主因為股票薪酬費用化（SBC 稅後現值每股 US$"&TEXT(B{VR["gap_sbc"]},"0")&"）與倍數相對係數（"&TEXT(rel_mult,"0.00")&"）；股票薪酬加回的 DCF 目標價 US$"&TEXT(B{VR["ab_tp"]},"0")&" 只作對照；加權目標價距評等界線 "&TEXT(B{VR["bdist"]},"0")&" 個百分點","關卡觸發項已診斷（非公式錯誤）：FY2027 營收模型 "&TEXT(PL!F{PB["B"]["rev"]},"#,##0")&" 對指引隱含 "&TEXT(h_rev_26*(1+g_rev_g27),"#,##0")&"（"&TEXT(PL!F{PB["B"]["rev"]}/(h_rev_26*(1+g_rev_g27))-1,"+0.0%;-0.0%")&"）；非 GAAP 營業利益率模型 "&TEXT(PL!F{PB["B"]["ngopm"]},"0.0%")&" 對指引 "&TEXT(g_ngm27,"0.0%")&"，近四季實績 "&TEXT(h_ngoi_ltm/h_rev_ltm,"0.0%")&"；指引歷來低於實績（FY2027 第 1 季指引 28.5% 對實績 32.5%），模型基準取近四季水準與指引之間（m_adj，Assumed），差距屬假設分歧；SBC 側：FY2027 第 1 季 SBC 實測占營收 "&TEXT(h_sbc_q127/h_rev_q127,"0.0%")&"（去年同季 "&TEXT(h_sbc_q126/h_rev_q126,"0.0%")&"），指引隱含約 19%（審核人推算），模型 FY2027 "&TEXT(PL!F{PB["B"]["sbcp"]},"0.0%")&"、FY2032 "&TEXT(PL!K{PB["B"]["sbcp"]},"0.0%")&"（高估約 4 個百分點）；利益率高估與 SBC 高估在 FY2027 GAAP 營業利益率上大致相抵，但延伸期 EBIT 率＝FY2032（non-GAAP 營業利益 − SBC）÷ 營收（m32）加上 SBC 收斂的部分，non-GAAP 利益率高估會帶進 FY2037 與終值，SBC 占比高估只影響明確期；Sens 有 m_adj 低值（指引水準）案與兩者合併案（m_adj 對齊指引 25.5%＋sbc_p 取 Q1 實測）；DCF 目標價為現價的 "&TEXT(B{VR["san_dcf"]},"0%")&"，評等 "&B{VR["rec_val"]}&"，EV 為正")')
    vr("tc_ebit", "終值假設自洽檢查 1（DCF 標準規格 v1.1.4）：終值前最後一年 EBIT（US$M；情境 A／B／C；為負＝終值假設不自洽）", f"=CF!C{CB['A']['tebit']}", "#,##0", f"=CF!C{CB['B']['tebit']}", f"=CF!C{CB['C']['tebit']}",
       fe=f'=IF(MIN(B{VR["tc_ebit"]}:D{VR["tc_ebit"]})<0,"有情境終值前 EBIT 為負","三情境終值前 EBIT 皆為正")')
    vr("tc_ord", "終值假設自洽檢查 2：情境企業價值（US$M；情境 A／B／C；A ≥ B ≥ C 為排序一致）", f"=CF!C{CB['A']['ev']}", "#,##0", f"=CF!C{CB['B']['ev']}", f"=CF!C{CB['C']['ev']}",
       fe=f'=IF(AND(B{VR["tc_ord"]}>=C{VR["tc_ord"]},C{VR["tc_ord"]}>=D{VR["tc_ord"]}),"排序一致（A ≥ B ≥ C）","排序不一致（倒掛）")')
    vr("tc_flag", "終值假設不自洽判定（任一情境終值前 EBIT 為負，或情境 EV 排序不一致）", f'=IF(OR(MIN(B{VR["tc_ebit"]}:D{VR["tc_ebit"]})<0,NOT(AND(B{VR["tc_ord"]}>=C{VR["tc_ord"]},C{VR["tc_ord"]}>=D{VR["tc_ord"]}))),"終值假設不自洽","終值假設自洽")', "@",
       fe="DCF 標準規格 v1.1.4 第 4 節；不自洽時須在報告顯著標示並診斷")
    vr("fn_row", "延伸期終點檢查：FY2037 FCFF ÷ NOPAT（情境 A／B／C；ext_cx＝1 時應等於 1 − g ÷ RONIC）", f"=CF!P{CB['A']['fn']}", "0.000", f"=CF!P{CB['B']['fn']}", f"=CF!P{CB['C']['fn']}",
       fe=tf("1 − g ÷ RONIC ＝ ", ("1-g_tv/ronic", "0.000"), "；", (f'IF(ext_on=0,"ext_on＝0，不適用",IF(MAX(ABS(CF!C{CB["A"]["tvck"]}),ABS(CF!C{CB["B"]["tvck"]}),ABS(CF!C{CB["C"]["tvck"]}))<0.0005,"三情境與終值隱含再投資率一致（差 < 0.0005）","與終值隱含再投資率不一致"))', "@")), nfd="0.000")
    vr("sbc_last", "G13 量測：最後一個明確年度（FY2032）SBC 占營收（現金流量表口徑；情境 A／B／C；超過 15% 即適用 G13）", f"=CF!K{CB['A']['sbcp']}", "0.0%", f"=CF!K{CB['B']['sbcp']}", f"=CF!K{CB['C']['sbcp']}",
       fe=f'=IF(MAX(B{VR["sbc_last"]}:D{VR["sbc_last"]})>0.15,"高於 15%：G13 適用（sbc_conv＝1，終點 FY2037 收斂到 sbc_term）","未高於 15%：G13 不適用")')
    # WACC 區
    f_(V, f"A{vw0}", "折現率與資本結構（個股 DCF 標準規格第 2 節）", bold=True)
    rows_w = [("rf", "無風險利率 rf", "=rf", "0.00%"), ("beta", "β（Blume 調整後兩來源平均）", "=beta", "0.000"), ("erp", "股權風險溢酬 ERP", "=erp", "0.00%"),
              ("ke", "股權成本 ke＝rf＋β × ERP", "=rf+beta*erp", "0.00%"), ("kd", "稅後債務成本＝稅前票面（本金加權）×(1 − 稅率)", "=kd_pre*(1-tax)", "0.00%"), ("tax", "稅率", "=tax", "0.0%"),
              ("mc", "股權市值（現價 × 評價股數，US$M）", f"=px*B{vw['sh_val']}", "#,##0"), ("wd", "債務權重 D÷(D＋E)", f"=debt_0/(debt_0+B{vw['mc']})", "0.00%"),
              ("wacc", "WACC（含敏感度調整）", f"=(1-B{vw['wd']})*B{vw['ke']}+B{vw['wd']}*B{vw['kd']}+wacc_adj", "0.00%"), ("g", "永續成長率 g", "=g_tv", "0.0%"),
              ("ronic", "永續期 RONIC＝WACC＋差", f"=B{vw['wacc']}+ronic_sp", "0.00%"),
              ("sh_basic", "評價股數：流通股（10-Q 封面 2026-10-30 股數，百萬股；含 RSA）", "=sh_basic", "0.000"),
              ("rsu", "評價股數：未歸屬 RSU（全為時間型；扣預期沒收）", "=rsu_dil*(1-forfeit)", "0.000"),
              ("opt", "評價股數：選擇權庫藏股法淨增股數", "=opt_dil", "0.000"),
              ("sh_val", "評價股數合計（百萬股；sh_alt＝1 時改用最近一期稀釋加權股數）", f"=IF(sh_alt=1,sh_wd,B{vw['sh_basic']}+B{vw['rsu']}+B{vw['opt']})", "0.000")]
    for k, lab, fm, nf in rows_w:
        f_(V, f"A{vw[k]}", lab)
        f_(V, f"B{vw[k]}", fm, nf)
    addname(wb, "ke", f"Val!$B${vw['ke']}")
    addname(wb, "wacc", f"Val!$B${vw['wacc']}")
    addname(wb, "ronic", f"Val!$B${vw['ronic']}")
    addname(wb, "sh_val", f"Val!$B${vw['sh_val']}")
    # DCF 彙總
    f_(V, f"A{d0}", "DCF 彙總（三情境）", bold=True)
    for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"], 1):
        f_(V, f"{L_(j)}{d0 + 1}", h, bold=True, fill=HDR)
    dsum = {"spv": ("明確期與延伸期現值合計（US$M）", "#,##0"), "tvpv": ("終值現值（US$M）", "#,##0"), "ev": ("企業價值 EV（US$M）", "#,##0"), "nc": ("淨現金（US$M）", "#,##0"),
            "eq": ("股權價值（US$M）", "#,##0"), "shv": ("評價股數（百萬股）", "0.000"), "ps0": ("每股價值：評價日（US$）", "0.00"), "ps1": ("每股價值：目標時點（US$）", "0.00"),
            "tvsh": ("終值占 EV", "0.0%")}
    for i, k in enumerate(dsum_keys):
        rr = VR["dsum0"] + i
        VR["dsum_" + k] = rr
        f_(V, f"A{rr}", dsum[k][0])
        for c, s in zip("BCD", SC):
            f_(V, f"{c}{rr}", f"=CF!C{CB[s][k]}", dsum[k][1])
    # Comparable 表
    f_(V, f"A{c0}", "Comparable 主腿（情境 A／B／C；同業中位 P/S × 相對倍數係數 × 目標時點 TTM 營收 ÷ 流通股數）；其後為 EPS 對照列（不進加權目標價）", bold=True)
    for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"], 1):
        f_(V, f"{L_(j)}{c0 + 1}", h, bold=True, fill=HDR)
    clab = {"r1": ("FY2027E 營收（US$M）", "#,##0.0"), "r2": ("FY2028E 營收（US$M）", "#,##0.0"), "wt": ("FY2027 權重＝((2027-06-30) − (目標時點 − 365 天)) ÷ 365", "0.000"),
            "ttm": ("目標時點 TTM 營收（US$M；日期加權）", "#,##0.0"), "ps": ("採用 P/S（同業中位 P/S × 相對倍數係數）", "0.00"), "shs": ("流通股數（百萬股；P/S 的市值口徑；DCF 另用含未歸屬股票的評價股數）", "0.000"),
            "cmpps": ("主腿每股價值（目標時點，US$）", "0.00"), "e1": ("FY2028E 非 GAAP EPS（US$）", "0.00"), "e2": ("FY2029E 非 GAAP EPS（US$）", "0.00"),
            "w1": ("FY2028 權重＝(2028-06-30 − 目標時點) ÷ 365", "0.000"), "ntm": ("目標時點 NTM 非 GAAP EPS（US$）", "0.00")}
    for i, k in enumerate(cmp_keys):
        f_(V, f"A{cmpr[k]}", clab[k][0])
    for k, r_ in cmpr.items():
        VR["c_" + k] = r_
    for c, s in zip("BCD", SC):
        f_(V, f"{c}{cmpr['e1']}", f"=PL!G{PB[s]['ngeps']}", "0.00")
        f_(V, f"{c}{cmpr['e2']}", f"=PL!H{PB[s]['ngeps']}", "0.00")
        f_(V, f"{c}{cmpr['w1']}", "=(DATE(2028,6,30)-tp_date)/365", "0.000")
        f_(V, f"{c}{cmpr['ntm']}", f"={c}{cmpr['w1']}*{c}{cmpr['e1']}+(1-{c}{cmpr['w1']})*{c}{cmpr['e2']}", "0.00")
        f_(V, f"{c}{cmpr['r1']}", f"=PL!F{PB[s]['rev']}", "#,##0.0")
        f_(V, f"{c}{cmpr['r2']}", f"=PL!G{PB[s]['rev']}", "#,##0.0")
        f_(V, f"{c}{cmpr['wt']}", "=(DATE(2027,6,30)-(tp_date-365))/365", "0.000")
        f_(V, f"{c}{cmpr['ttm']}", f"={c}{cmpr['wt']}*{c}{cmpr['r1']}+(1-{c}{cmpr['wt']})*{c}{cmpr['r2']}", "#,##0.0")
        f_(V, f"{c}{cmpr['ps']}", "=ps_peer*rel_mult", "0.00")
        # 規格第 5 節第 1 條（v0.2）：同業與自身 P/S 的市值＝收盤×流通股，乘回營收後要除以流通股；sh_val 含全部未歸屬 RSU，只給 DCF
        f_(V, f"{c}{cmpr['shs']}", "=sh_basic", "0.000")
        f_(V, f"{c}{cmpr['cmpps']}", f"={c}{cmpr['ps']}*{c}{cmpr['ttm']}/{c}{cmpr['shs']}", "0.00")
    # 同業表
    f_(V, f"A{p0}", f"同業 P/S（市值÷最新 TTM 營收；共用同業現價檔，價格日 {HI.PPD}；會計準則未逐家核）", bold=True)
    for j, h in enumerate(["同業", "P/S（倍）"], 1):
        f_(V, f"{L_(j)}{p0 + 1}", h, bold=True, fill=HDR)
    peers = [it for it in INP if it[0].startswith("psp_")]
    for i, it in enumerate(peers):
        f_(V, f"A{VR['peer0'] + i}", it[1].split("：")[1])
        f_(V, f"B{VR['peer0'] + i}", f"={it[0]}", "0.00")
    VR["peer_med"] = VR["peer0"] + len(peers)
    VR["peer_n"] = len(peers)
    f_(V, f"A{VR['peer_med']}", "中位數")
    f_(V, f"B{VR['peer_med']}", "=ps_peer", "0.00")
    f_(V, f"A{VR['peer_med'] + 1}", "TEAM 現價日 P/S（對照，不進中位數）")
    f_(V, f"B{VR['peer_med'] + 1}", "=team_ps_own", "0.00")
    VR["peer_hubs"] = VR["peer_med"] + 1
    V.column_dimensions["A"].width = 76
    V.column_dimensions["E"].width = 90
    for c in "BCD":
        V.column_dimensions[c].width = 14
    # ───────── RevDCF ─────────
    RVA = revdcf(wb, W["RevDCF"], VR, vw, kreq)
    # ───────── Recon ─────────
    RCA = recon(wb, W["Recon"], VR, kreq, keyrow)
    # ───────── README ─────────
    inhash = hashlib.sha256(json.dumps([[str(x) for x in it] for it in INP] + [sorted((k, str(v)) for k, v in ov.items())] + [VERSION, hashlib.sha256(open(os.path.abspath(__file__), "rb").read() + open(os.path.join(HERE, "team_inputs.py"), "rb").read()).hexdigest()], ensure_ascii=False).encode()).hexdigest()[:10]
    build_id = f"atlassian-{VERSION}-{inhash}"
    SENS = sens_sheet(wb, W["Sens"], sens, build_id, inhash)
    readme(wb, W["README"], build_id, VR, RVA, RCA, vw, SENS)
    sources(W["Sources"])
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    wb.save(out)
    json.dump({"VR": VR, "vw": vw, "RVA": RVA, "RCA": RCA, "SENS": {k: v for k, v in SENS.items() if k != "rows"}, "PB": PB, "CB": CB, "TB": TB, "SIS": SIS, "Q4": Q4, "SCN": SCNROW, "SCN_HDR": SCN_HDR, "keyrow": keyrow,
               "build_id": build_id}, open(os.environ.get("ROWMAP", out + ".rowmap.json"), "w"), ensure_ascii=False)
    return build_id


# ═════════════════════════════════════════════════════════════════════════════
def revdcf(wb, RV, VR, vw, kreq):
    CBB = CB["B"]
    kr = kreq or {}
    f_(RV, "A1", "RevDCF — 反向 DCF：現價隱含什麼（一次只動一個驅動、其餘維持基準，反解到「現價」）。A 節為公式；B 節的反解值為整本活頁簿重算（LibreOffice 割線法）的建置快照，因延伸期與 SBC 收斂使封閉解不再成立（G13）。本頁只讀 In、CF、Val 頁，無任何頁引用本頁，不影響目標價", bold=True)
    f_(RV, "A2", "讀法：A 節以情境 B 路徑比較『支持現價所需的企業價值』與模型企業價值（與目標價同一時點口徑：評價日每股價值 ×（1＋股權成本）^年數）；B 節反解增量營業利益率與折現率（整本重算快照，目標＝加權目標價等於現價）。現價低於模型值時，「現價隱含」是把模型往下調到現價所需的幅度。")
    A = {}
    r = 4
    f_(RV, f"A{r}", "A. DCF（情境 B 路徑）：支持現價所需的企業價值", bold=True)
    r += 1
    for j, h in enumerate(["項目", "值", "說明"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1

    def kv(key, label, f, fmt, note=""):
        nonlocal r
        f_(RV, f"A{r}", label)
        f_(RV, f"B{r}", f, fmt)
        if note:
            f_(RV, f"C{r}", note)
        A[key] = r
        r += 1
    kv("px", "現價（美元）", "=px", "0.00")
    kv("v0", "支持現價所需的評價日每股價值（美元）", "=px/(1+ke)^t_tgt", "0.00", "＝現價 ÷（1＋股權成本）^目標時點年數")
    kv("sh", "評價股數（百萬股）", "=sh_val", "0.000")
    kv("oth", "淨現金（US$M；含策略性投資）", f"=CF!C{CBB['nc']}", "#,##0.0")
    kv("evr", "支持現價所需的企業價值 EV（US$M）", f"=B{A['v0']}*B{A['sh']}-B{A['oth']}", "#,##0.0")
    kv("ev", "模型企業價值 EV（情境 B）", f"=CF!C{CBB['ev']}", "#,##0.0")
    kv("evx", "現價所需 EV 為模型的倍數", f"=B{A['evr']}/B{A['ev']}", "0.00")
    kv("v_b", "模型：情境 B 評價日每股價值（美元）", f"=(B{A['ev']}+B{A['oth']})/B{A['sh']}", "0.00")
    r += 1
    f_(RV, f"A{r}", "B. 整本重算反解（建置快照；一次只動一個輸入，使加權目標價＝現價）", bold=True)
    r += 1
    for j, h in enumerate(["項目", "現價隱含", "模型基準", "說明"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1

    def kv2(key, label, a, b, fmt, note=""):
        nonlocal r
        f_(RV, f"A{r}", label)
        if a is not None:
            f_(RV, f"B{r}", a, fmt)
        if b is not None:
            f_(RV, f"C{r}", b, fmt)
        if note:
            f_(RV, f"D{r}", note)
        A[key] = r
        r += 1
    kv2("m1", "增量非 GAAP 營業利益率（inc_m；營收每增 1 美元的營業利益增量）", kr.get("required"), kr.get("base"), "0.0%", "整本重算快照（割線法）；超過 100% 表示單靠此變數無解")
    kv2("m27", "對應的 FY2027 非 GAAP 營業利益率", kr.get("margin27"), f"=PL!F{PB['B']['ngopm']}", "0.0%", "快照值對模型值（情境 B）")
    kv2("w1", "折現率（WACC；以 wacc_adj 調整）", f"=wacc+{kr['wacc_adj']}" if kr.get("wacc_adj") is not None else None, "=wacc", "0.00%", "整本重算快照；wacc_adj＝加到 WACC 的百分點")
    kv2("w_adj", "對應的 wacc_adj", kr.get("wacc_adj"), 0, "0.00%", "負值＝折現率須下降多少才能支持現價")
    kv2("w_flag", "判讀", ("區間內有解" if kr.get("wacc_adj") is not None and abs(kr.get("wacc_tp", 0) - kr.get("px", 0)) < 0.05 else "未收斂或無解（見 Recon 第 3 節）"), None, "@")
    r += 1
    f_(RV, f"A{r}", "C. Comparable（同業 P/S）：支持現價所需的倍數", bold=True)
    r += 1
    for j, h in enumerate(["項目", "現價隱含", "模型", "差距（現價隱含 ÷ 模型 − 1）"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1

    def cmp_(key, label, fi, fm, fmt):
        nonlocal r
        f_(RV, f"A{r}", label)
        f_(RV, f"B{r}", fi, fmt)
        f_(RV, f"C{r}", fm, fmt)
        f_(RV, f"D{r}", f"=B{r}/C{r}-1", "+0.0%;-0.0%")
        A[key] = r
        r += 1
    cmp_("sps", "情境 B 每股價值（目標時點；Comparable 主腿 P/S，美元）", "=px", f"=Val!C{VR['c_cmpps']}", "0.00")
    cmp_("spe", "隱含 P/S（現價 ÷ 目標時點每股 TTM 營收；倍）", f"=px/(Val!$C${VR['c_ttm']}/Val!$C${VR['c_shs']})", "=ps_peer*rel_mult", "0.00")
    cmp_("scmp", "加權（DCF 不變）：支持現價所需的 Comparable 每股價值（情境加權；美元）", f"=(px-w_dcf*Val!$B${VR['tpdcf']})/(1-w_dcf)", f"=Val!$B${VR['tpcomp']}", "0.00")
    r += 1
    f_(RV, f"A{r}", "D. 摘要（HTML 用；公式帶數字）", bold=True)
    r += 1
    f_(RV, f"A{r}", tf("現金流折現法：情境 B 的企業價值 ", (f"B{A['ev']}", "#,##0"), " 百萬美元，每股價值 ", (f"B{A['v_b']}", "0.00"), " 美元（評價日）；現價 ", ("px", "0.00"),
                      " 美元相當於企業價值為模型的 ", (f"B{A['evx']}", "0.00"), " 倍。整本重算快照：增量營業利益率須由 ", (f"C{A['m1']}", "0.0%"), " 變為 ", (f"B{A['m1']}", "0.0%"), "（FY2027 非 GAAP 營業利益率 ",
                      (f"B{A['m27']}", "0.0%"), "），或折現率調整 ", (f"B{A['w_adj']}", "+0.00%;-0.00%"), "（兩者各自單獨成立時）。"))
    A["sum_dcf"] = r
    r += 1
    f_(RV, f"A{r}", tf("同業倍數法：現價 ", ("px", "0.00"), " 美元相當於目標時點每股 TTM 營收的 ", (f"B{A['spe']}", "0.00"), " 倍 P/S，模型採用 ", (f"C{A['spe']}", "0.00"),
                      " 倍；現價的 P/S 比模型採用值", ("IF(B" + str(A['spe']) + "<C" + str(A['spe']) + ",\"低\",\"高\")", "@"), (f"ABS(D{A['spe']})", "0%"), "。"))
    A["sum_cmp"] = r
    RV.column_dimensions["A"].width = 76
    for c in "BCDEFGH":
        RV.column_dimensions[c].width = 14
    return A


def recon(wb, RC, VR, kreq, keyrow):
    PBB, TBB = PB["B"], TB["B"]
    A = {}
    f_(RC, "A1", "Recon — 對帳：公司指引、賣方共識與模型（情境 B）。指引與共識為 Interested-party，只在本頁對照，不進基準（原則第 10 節第 59 條）。口徑：營收＝GAAP 合併營收；非 GAAP 為公司自訂口徑。", bold=True)
    r = 3

    def sec(title, heads):
        nonlocal r
        f_(RC, f"A{r}", title, bold=True)
        r += 1
        for j, h in enumerate(heads, 1):
            f_(RC, f"{L_(j)}{r}", h, bold=True, fill=HDR)
        r += 1

    def row(key, label, vals, fmts, note=""):
        nonlocal r
        f_(RC, f"A{r}", label)
        for j, (v, nf) in enumerate(zip(vals, fmts)):
            if v is not None:
                f_(RC, f"{L_(2 + j)}{r}", v, nf)
        if note:
            f_(RC, f"{L_(2 + len(vals))}{r}", note)
        A[key] = r
        r += 1
    sec("1. 公司指引對帳（2026-11-05 指引；Interested-party，只作對照）", ["項目", "模型（情境 B）", "指引或共識", "差距（模型相對對照）", "說明"])
    for key, lab, fm, ref, nf, note in [
        ("fy27rev", "FY2027 營收（US$M）：模型 vs 指引（FY2026 營收 ×（1＋13.75%））", f"=PL!F{PBB['rev']}", "=h_rev_26*(1+g_rev_g27)", "#,##0.0", "指引總營收年增約 13.75%（Q4 FY2026 新聞稿為約 13.0%）；公司指引歷來低於實績（FY2027 第 1 季指引 1,705–1,715 對實績 1,772.15）"),
        ("fy27cl", "FY2027 Cloud 營收（US$M）", f"=PL!F{PBB['cloud']}", "=h_cloud_26*(1+g_cl_g27)", "#,##0.0", "指引 Cloud 年增約 26%（含 DX、Browser Company 併購與 Data Center 遷移貢獻）"),
        ("fy27dc", "FY2027 Data Center 營收（US$M）", f"=PL!F{PBB['dc']}", "=h_dc_26*(1+g_dc_g27)", "#,##0.0", "指引約 −16%；第 1 季優於指引約 33 百萬美元，公司稱為 ASC 606 提前認列（Interested-party）"),
        ("fy27mk", "FY2027 Marketplace 與其他營收（US$M）", f"=PL!F{PBB['mkt']}", "=h_mkt_26*(1+g_mk_g27)", "#,##0.0", "指引約 15%"),
        ("fy27ngm", "FY2027 非 GAAP 營業利益率", f"=PL!F{PBB['ngopm']}", "=g_ngm27", "0.0%", "指引約 25.5%；FY2027 第 1 季實績 32.5%、第 2 季指引約 26%；模型取近四季水準與指引之間（m_adj 基準 −4 個百分點，Assumed）"),
        ("fy27gm", "FY2027 GAAP 營業利益率", f"=PL!F{PBB['ebitm']}", "=g_gm27", "0.0%", "指引約 5.0%"),
        ("q1rev", "FY2027 第 1 季營收（US$M）：實績 vs 前次指引中點", "=h_rev_q127", "=g_q1_rev", "#,##0.0", "實績對前次指引（Q4 FY2026 新聞稿 1,705–1,715）：指引偏低的證據，只有一季"),
        ("c_rev", "FY2027 營收（US$M）：模型 vs 賣方共識", f"=PL!F{PBB['rev']}", "=c_rev27", "#,##0.0", "StockAnalysis 預測頁（頁面日 2026-11-19，32 位）；只作對照"),
        ("tpc", "目標價（US$）：模型加權 vs 賣方平均", f"=Val!B{VR['tp']}", "=c_tp", "0.00", "StockAnalysis 34 位（頁面標示 2026-12-06）；只作對照")]:
        f_(RC, f"A{r}", lab)
        f_(RC, f"B{r}", fm, nf)
        f_(RC, f"C{r}", ref, nf)
        f_(RC, f"D{r}", f"=B{r}/C{r}-1", "+0.0%;-0.0%")
        if key in ("fy27ngm", "fy27gm"):
            f_(RC, f"E{r}", tf(("IF(D" + str(r) + ">0,\"高於\",\"低於\")", "@"), "對照 ", (f"ABS(B{r}-C{r})*100", "0.00"), " 個百分點（相對差距 ", (f"D{r}*100", "+0.0;-0.0"), "%）；", note))
        else:
            f_(RC, f"E{r}", tf(("IF(D" + str(r) + ">0,\"高於\",\"低於\")", "@"), "對照 ", (f"ABS(D{r})*100", "0.0"), "%；", note))
        A[key] = r
        r += 1
    r += 1
    sec("2. 指引差距歸因（FY2027 營收，模型 − 指引隱含，US$M）", ["項目", "數值", "說明"])
    row("gap_cl", "Cloud", [f"=B{A['fy27cl']}-C{A['fy27cl']}"], ["+#,##0.0;-#,##0.0"], "核心年增 g_cl_27 與 AI 額度用量營收 ai_rev_27 之和，對指引約 26%")
    row("gap_dc", "Data Center", [f"=B{A['fy27dc']}-C{A['fy27dc']}"], ["+#,##0.0;-#,##0.0"], "dc_27 基準 −10% 對指引約 −16%")
    row("gap_mk", "Marketplace 與其他", [f"=B{A['fy27mk']}-C{A['fy27mk']}"], ["+#,##0.0;-#,##0.0"], "g_mk_27 與指引同為 15%")
    row("gap_tot", "合計（與上表 FY2027 營收差一致）", [f"=B{A['gap_cl']}+B{A['gap_dc']}+B{A['gap_mk']}"], ["+#,##0.0;-#,##0.0"], "各線指引加總與總營收指引的四捨五入差在 1 以內")
    row("q1_m", "FY2027 第 1 季實績非 GAAP 營業利益率／前次第 1 季指引", ["=h_ngoi_q127/h_rev_q127", "=g_q1_ngm"], ["0.0%", "0.0%"], "指引低於實績約 4 個百分點（單一季，無法驗證是否為慣例）")
    r += 1
    sec("3. 反解：支持現價所需的主導變數（整本重算；快照）", ["項目", "數值", "說明"])
    kr = kreq or {}
    row("k_key", "主導變數：增量非 GAAP 營業利益率（inc_m；基準＝FY2024→FY2026 實測斜率）", [kr.get("base", None)], ["0.0%"], "營收每增 1 美元的營業利益增量；建置時整本重算快照")
    row("k_req", "反解值：使加權目標價＝現價所需的增量利益率", [kr.get("required", None)], ["0.0%"], "割線法，LibreOffice 整本重算；超過 100% 表示單靠此變數無解")
    row("k_m", "反解值對應的 FY2027 非 GAAP 營業利益率", [kr.get("margin27", None)], ["0.0%"], "對照：FY2027 指引約 25.5%、第 1 季實績 32.5%")
    row("k_tp", "核對：反解值代入後的加權目標價（US$）", [kr.get("tp", None)], ["0.00"], "應≈現價")
    row("k_dn", "評等翻轉（中立→放空）：加權目標價上檔空間觸及 −25% 所需的增量利益率", [kr.get("flip_m25", None)], ["0.0%"], "整本重算快照")
    row("k_up", "評等翻轉（中立→買進）：上檔空間觸及 +25% 所需的增量利益率", [kr.get("flip_p25", None)], ["0.0%"], "整本重算快照")
    r += 1
    sec("4. 資料日期核對（相對股價基準日；超過 2 個交易日標逾期；工作單 G2.10）", ["項目", "資料日", "與股價基準日相差（交易日）", "狀態"])
    for key, lab, dn in [("d_rf", "無風險利率", "rf_date"), ("d_ps", "同業 P/S（主腿；最舊同業資料日）", "ps_peer_date"), ("d_cons", "賣方共識（目標價頁）", "c_date"), ("d_cons2", "賣方共識（FY2027 營收與 EPS 預測頁）", "c_rev_date"), ("d_px", "現價", "px_date")]:
        f_(RC, f"A{r}", lab)
        f_(RC, f"B{r}", f"={dn}", "yyyy-mm-dd")
        f_(RC, f"C{r}", f"=NETWORKDAYS(MIN(B{r},px_date),MAX(B{r},px_date))-1", "0")
        f_(RC, f"D{r}", f'=IF(C{r}>2,"逾期","未逾期")')
        A[key] = r
        r += 1
    f_(RC, f"A{r}", "β 兩來源（StockAnalysis 2026-12-06 頁、Yahoo 2026-10-23 快取頁）日期未對齊，標未核（承重區間見 In 頁 beta）；賣方 FY2027 營收與 EPS 預測頁為 2026-11-19，已逾期（只作對照，不進模型）。")
    r += 2
    sec("5. 同業可比性（工作單 G2.6；倍數分母期間、會計準則、租賃處理）", ["同業", "P/S（倍）", "會計準則／租賃處理", "備註"])
    _pd = f"價格日 {HI.PPD}"
    ps_rows = [("Monday.com（MNDY）", "psp_mndy", "會計準則與租賃處理未逐家核（G2.6 待核）", _pd), ("Zoom（ZM）", "psp_zm", "會計準則與租賃處理未逐家核（G2.6 待核）", _pd),
               ("DocuSign（DOCU）", "psp_docu", "會計準則與租賃處理未逐家核（G2.6 待核）", _pd), ("HubSpot（HUBS）", "psp_hubs", "會計準則與租賃處理未逐家核（G2.6 待核）", _pd),
               ("ServiceNow（NOW）", "psp_now", "會計準則與租賃處理未逐家核（G2.6 待核）", _pd), ("Autodesk（ADSK）", "psp_adsk", "會計準則與租賃處理未逐家核（G2.6 待核）", _pd), ("Workday（WDAY）", "psp_wday", "會計準則與租賃處理未逐家核（G2.6 待核）", _pd)]
    A["peer0"] = r
    for n, k, note, note2 in ps_rows:
        f_(RC, f"A{r}", n)
        f_(RC, f"B{r}", f"={k}", "0.00")
        f_(RC, f"C{r}", note)
        f_(RC, f"D{r}", note2 + "；分母為最新 TTM 營收（共用同業現價檔；部分同業 TTM 營收落後一季，P/S 略偏高），GAAP 營收口徑")
        r += 1
    A["peer_end"] = r - 1
    row("pe_med", f"同業中位 P/S（{HI.PP_N} 家）", ["=ps_peer"], ["0.00"], "股權倍數：乘 TEAM 目標時點 TTM 營收再除以流通股數（股權口徑，無少數股權）")
    row("ps_med", "同業中位 P/S（主腿；B＝現價日中位，C＝資料庫最近一季中位，僅部分同業有該季）", ["=ps_peer", "=ps_peer_db"], ["0.00", "0.00"], f"{HI.PP_N} 家同業價格日皆為 {HI.PPD}，逾期 {HI.PP['n_stale']} 家，見第 4 節；C 為 Sens 對照案（資料庫最近一季中位）")
    row("ps_rel", "TEAM 現行 P/S 相對值（現價日）／模型相對倍數係數", ["=rel_ps_own", "=rel_mult"], ["0.00", "0.00"], f"係數取 P/S 讀數 {HI.RM['ps_reading']:.2f} 與前瞻 PSG 讀數（In 頁 rm_psg）的幾何平均；現行相對值 {HI.PP_OWN / HI.PP['peer_median_ps']:.2f}，Comparable 主腿隱含相對同業再升至係數")
    r += 1
    sec("6. AI 淨效果（情境 A／B／C，FY2032E，US$M）", ["項目", "情境 A", "情境 B", "情境 C"])
    for k, lab, key, nf in [("ai_rev", "AI 增量：按任務計價營收", "aiRev", "#,##0.0"), ("ai_loss", "AI 侵蝕：席位被取代的營收損失", "loss", "#,##0.0"), ("ai_inc", "增量推論成本", "inc", "#,##0.0"),
                            ("ai_net", "AI 淨效果", "net", "#,##0.0"), ("ai_brk", "損益兩平每任務單價（US$）", "brk", "0.00"), ("ai_price", "模型每任務單價（US$）", "price", "0.00"),
                            ("ai_npc", "AI 淨效果占無侵蝕核心營收比", "npc", "0.0%"), ("ai_share", "推論成本占非 GAAP 營業成本", "share", "0.0%")]:
        f_(RC, f"A{r}", lab)
        for c, s in zip("BCD", SC):
            f_(RC, f"{c}{r}", f"=Thesis!K{TB[s][key]}", nf)
        A[k] = r
        r += 1
    r += 1
    sec("7. DCF 讀數：股票薪酬費用化（進加權目標價）與加回（只作對照，工作單 G5.3）", ["項目", "費用化（基準）", "加回（對照）", "差額"])
    row("ab_ps", "DCF 每股價值，評價日（US$；情境加權）", [f"=Val!B{VR['ab_ps0']}-Val!B{VR['gap_sbc']}/(1+ke)^t_tgt", f"=Val!B{VR['ab_ps0']}", f"=C{r}-B{r}"], ["0.00", "0.00", "+0.00;-0.00"], "加回＝股票薪酬稅後現值（明確期與延伸期，不含終值）；股數不變")
    row("ab_tp", "DCF 目標價（US$；情境加權）", [f"=Val!B{VR['tpdcf']}", f"=Val!B{VR['ab_tp']}", f"=C{r}-B{r}"], ["0.00", "0.00", "+0.00;-0.00"], "加權目標價只用費用化讀數")
    row("ab_up", "相對現價", [f"=Val!B{VR['updcf']}", f"=Val!B{VR['ab_up']}", f"=C{r}-B{r}"], ["+0.0%;-0.0%", "+0.0%;-0.0%", "+0.0%;-0.0%"], "")
    f_(RC, f"A{r}", tf("DCF（股票薪酬加回）每股價值 ", (f"C{A['ab_ps']}", "0.00"), " 美元（評價日），目標價 ", (f"C{A['ab_tp']}", "0.00"), " 美元；費用化讀數為 ", (f"B{A['ab_ps']}", "0.00"), "、", (f"B{A['ab_tp']}", "0.00"), "。只作對照，不進加權目標價。"))
    A["ab_txt"] = r
    r += 2
    sec("8. 未找到清單", ["項目", "狀態", "出處"])
    import facts_atlassian as FH
    A["nf0"] = r
    for t in FH.NOT_FOUND:
        f_(RC, f"A{r}", t)
        f_(RC, f"B{r}", "未找到")
        r += 1
    A["nf1"] = r - 1
    r += 1
    sec("9. 分不出來清單（有數字但現有證據分不出原因或歸屬；與「未找到」分開）", ["項目", "狀態", "說明"])
    A["ind0"] = r
    for t in FH.INDISTINGUISHABLE:
        f_(RC, f"A{r}", t)
        f_(RC, f"B{r}", "分不出來")
        r += 1
    A["ind1"] = r - 1
    RC.column_dimensions["A"].width = 80
    RC.column_dimensions["E"].width = 60
    return A


def _rmd():
    ser = [x for x in HI.RM["ps_series"] if x["rel"] is not None]
    hi = [x for x in ser if x["q"] <= "2023-12-31"]
    lo = [x["rel"] for x in ser if x["q"] >= "2024-03-31"]
    lo.sort()
    med = (lo[len(lo) // 2] if len(lo) % 2 else (lo[len(lo) // 2 - 1] + lo[len(lo) // 2]) / 2)
    return {"peers": "、".join(HI.RM["peers"]), "n_hi": len(hi), "hi_min": min(x["rel"] for x in hi), "hi_max": max(x["rel"] for x in hi), "lo_med": med,
            "last2": [ser[-2]["rel"], ser[-1]["rel"]], "last2_q": f"{ser[-2]['q']}、{ser[-1]['q']}"}


RMD = _rmd()


def readme(wb, RD, build_id, VR, RVA, RCA, vw, SENS):
    TBB, PBB, CBB = TB["B"], PB["B"], CB["B"]
    sr = SENS["rows"]

    def sw(key, side, col="H"):
        return f"Sens!{col}{sr[(key, side)]}" if (key, side) in sr else "0"
    f_(RD, "A1", tf(f"Atlassian（TEAM）個股模型 {VERSION}｜build_id {build_id}｜資料截止日 ", ("data_date", "yyyy-mm-dd"), f"｜成品日 {BUILD_DATE}｜股價基準日 ", ("px_date", "yyyy-mm-dd"), "｜評價日 ", ("val_date", "yyyy-mm-dd"), "｜本版未做先驗"))
    f_(RD, "A2", tf(f"{VERSION} 要點（第三批；新次產業『開發工具與 DevOps（DEV）』的第一個樣板；沿用 ServiceNow 樣板的席位＋用量結構，並依 G13／G13b 設延伸期與股票薪酬收斂）：（1）市場輸入一律讀共用資料檔：現價 ", ("px", "0.00"), "（", ("px_date", "yyyy-mm-dd"), "）、rf ", ("rf", "0.00%"), "、同業中位 P/S ", ("ps_peer", "0.00"), f"（{HI.PPD}，{HI.PP_N} 家，逾期 {HI.PP['n_stale']} 家）、相對倍數係數 ", ("rel_mult", "0.00"),
                    f"（方法 {HI.RM_METHOD[:2]}；P/S 讀數 ", ("rm_ps", "0.00"), "、PSG 讀數 ", ("rm_psg", "0.00"), "，相差 ", ("ABS(rm_ps-rm_psg)/rm_ps", "0.0%"), "，未夾住值 ", ("rm_raw", "0.00"), "）。（2）評價日取 2026-09-30（FY2027 第 1 季 10-Q 資產負債表：現金、策略性投資、債務、未歸屬 RSU；股數取封面 2026-10-30），DCF 的 FY2027 欄為剩餘三季 stub（全年 FCFF 減第 1 季實績 FCFF）；折現期間與終值折現同步移到新評價日。（3）延伸期 FY2033–FY2037：營收年增線性收斂到永續成長率，SBC 占營收由 FY2032 的 ", (f"CF!K{CBB['sbcp']}", "0.0%"), " 向 In 頁 sbc_term（8%–15%，基準 11.5%，Analogy）收斂，終值接 FY2037 年底。（4）加權目標價 US$", (f"Val!B{VR['tp']}", "0.00"), "；拆解與評等邊界見資料夾 README.md 與 Val 頁。"))
    f_(RD, "A3", tf("命題：Cloud 靠席位成長、漲價與客戶搬遷而增加，Data Center 依公告退場；股東拿得到多少，取決於股票薪酬占營收能否由近四季的水準降到公司指引隱含的水準。AI 寫程式一方面讓每個團隊需要的席位變少，另一方面讓工單與協作量增加，Rovo 與 AI 額度按任務計價是增量，對目標價影響小於股票薪酬與相對倍數。情境 B 下 FY2032 AI 淨效果 US$M ", (f"Thesis!K{TB['B']['net']}", "#,##0"),
                    "（按任務營收 ", (f"Thesis!K{TB['B']['aiRev']}", "#,##0"), " − 席位取代損失 ", (f"Thesis!K{TB['B']['loss']}", "#,##0"), " − 增量推論成本 ", (f"Thesis!K{TB['B']['inc']}", "#,##0"), "）。"))
    f_(RD, "A4", tf("核心問題：FY2032 的 AI 淨效果在情境 A／B／C 各為 US$M ", (f"Thesis!K{TB['A']['net']}", "#,##0"), "／", (f"Thesis!K{TB['B']['net']}", "#,##0"), "／", (f"Thesis!K{TB['C']['net']}", "#,##0"),
                    "；FY2032 營收情境 B 為 US$M ", (f"PL!K{PBB['rev']}", "#,##0"), "。每任務推論成本為單價的 ", ("Thesis!D9", "0.0%"), "（毛利約六成，低於整體毛利率，不是小項）；席位取代、Data Center 退場節奏、費用率與推論成本占單價比都是主要風險。"))
    f_(RD, "A5", tf("投資建議：", (f"Val!B{VR['rec']}", "@"), "——在『Cloud 核心依年增收斂路徑、AI 取代席位的侵蝕依情境、Data Center 依公告時程退場、AI 額度用量與單價依情境、非 GAAP 利益率依歷史增量利益率延伸並下調到介於實績與指引之間、股票薪酬依規格費用化（不加回）、延伸期 SBC 向成熟同業區間收斂』的基準假設下；加權目標價 US$",
                    (f"Val!B{VR['tp']}", "0.00"), "（DCF ", (f"Val!B{VR['tpdcf']}", "0.00"), "、Comparable ", (f"Val!B{VR['tpcomp']}", "0.00"), "），上檔空間 ", (f"Val!B{VR['up']}", "+0.0%;-0.0%"),
                    "（現價 US$", ("px", "0.00"), "，", ("px_date", "yyyy-mm-dd"), "）。"))
    f_(RD, "A6", tf("重點觀察 1：評等最依賴相對倍數係數 ", ("rel_mult", "0.00"), "，它由歷史溢價與成長比換算（Derived），不是公司數據；係數低於約 ", (f"rel_mult*(2*0.75*px-Val!B{VR['tpdcf']})/Val!B{VR['tpcomp']}", "0.00"), " 變放空，高於約 ", (f"rel_mult*(2*1.25*px-Val!B{VR['tpdcf']})/Val!B{VR['tpcomp']}", "0.00"), " 變買進（其餘不變、兩法各半）。現在市場給 ", (f"Val!B{VR['perel']}", "0.00"), "。"))
    f_(RD, "A7", tf("重點觀察 2：DCF 單看 ", (f"Val!B{VR['updcf']}", "+0.0%;-0.0%"), "、同業法單看 ", (f"Val!B{VR['upc']}", "+0.0%;-0.0%"), "，兩法差 US$", (f"ABS(Val!B{VR['gap']})", "0.00"), "，其中股票薪酬占 US$", (f"Val!B{VR['gap_sbc']}", "0.00"), "；加權後距最近評等界線（", (f"Val!C{VR['bdist']}", None), "）", (f"Val!B{VR['bdist']}", "0.0"), " 個百分點。"))
    f_(RD, "A8", tf("重點觀察 3：收支關卡（FY2027–FY2031，情境 B）US$M ", (f"Val!B{VR['gatev']}", "#,##0"), "，", (f"IF(Val!B{VR['gatev']}<0,\"未通過\",\"通過\")", "@"),
                    "；DCF 終值占 EV（情境 B）", (f"Val!C{VR['tvsh2']}", "0%"), "；現價要成立，FY2028 起現金流須為模型基準的 ", (f"RevDCF!B{RVA['evx']}", "0.0"), " 倍。"))
    f_(RD, "A9", tf("指引對照（Interested-party）：FY2027 營收模型 US$M ", (f"Recon!B{RCA['fy27rev']}", "#,##0"), " 對指引隱含 ", (f"Recon!C{RCA['fy27rev']}", "#,##0"), "（", (f"Recon!D{RCA['fy27rev']}", "+0.0%;-0.0%"), "）；"
                    "FY2027 非 GAAP 營業利益率模型 ", (f"Recon!B{RCA['fy27ngm']}", "0.0%"), " 對指引 ", (f"Recon!C{RCA['fy27ngm']}", "0.0%"), "。"))
    f_(RD, "A10", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", bold=True)
    for j, h in enumerate(["頁", "輸入（In 頁鍵）", "推導量", "因果方向"], 1):
        f_(RD, f"{L_(j)}11", h, bold=True)
    mp = [("Thesis", "g_cl_27、g_up_28／g_up_32", "Cloud 核心營收（無侵蝕路徑）", "核心年增上升 → 營收上升"),
          ("Thesis", "seat_sh、repl_A／B／C", "席位被取代的侵蝕與損失", "取代率與席位占比上升 → 核心營收下降"),
          ("Thesis", "ai_rev_27、price_0、tg_A／B／C、tg_fade、dp_A／B／C；dc_27–dc_tail；g_mk_27、g_mk", "AI 額度用量營收（增量）、Data Center 退場路徑、Marketplace", "任務數、單價上升 → 增量營收上升；Data Center 退場越快 → 營收越低"),
          ("Thesis", "tok_*、ctx_m、succ、mix_*、tkp_*、route、tk_pscale、link_pass、pd_tok、emb_pct、emb_g（Tokenomics 快照）", "增量推論成本與損益兩平單價", "token 價格與用量上升 → 推論成本上升 → AI 淨效果下降"),
          ("PL", "ng_cogs、inc_m、m_adj、sbc_inc、am_*、oadj_pct、cogs_adj_sh", "毛利、營業利益、EPS（GAAP 與非 GAAP）", "增量利益率上升 → 營業利益上升；攤銷表已定"),
          ("CF", "dep_pct、cx_pct、nwc_k、tax、int_y、bb_pct；ext_on、sbc_term、sbc_conv、sbc_cash、ext_cx", "FCFF、收支關卡、延伸期與終值", "資本支出上升 → FCFF 下降；SBC 收斂 → 終值期利益率上升"),
          ("Val", "rf、beta、erp、g_tv、ronic_sp、psp_*、rel_mult、w_dcf、strat_inv、debt_0、股數（sh_basic、rsu_dil、forfeit、opt_dil）", "DCF、Comparable、加權目標價、投資建議", "WACC 上升 → DCF 下降；同業 P/S 與係數上升 → Comparable 上升")]
    for i, rw in enumerate(mp):
        for j, v in enumerate(rw):
            f_(RD, f"{L_(j + 1)}{12 + i}", v)
    f_(RD, "A20", "版本要點", bold=True)
    f_(RD, "A21", "版本沿革：v0.1（2026-12-07）：新建（工作單 G16 第三批；開發工具與 DevOps 次產業第一個樣板）。v0.2（2026-12-24）：股票薪酬占比改用公司 FY2027 指引；相對倍數的成長比兩邊改用未來 12 個月並夾在歷史範圍內；同業法改除以流通股；DocuSign 等同業滾入最新一季。")
    f_(RD, "A22", "官方分部：單一應報導分部；營收線 Cloud、Data Center、Server（FY2024 止）、Marketplace 與其他；對帳核對列為 0（PL 頁各情境區塊、Hist 頁）。")
    f_(RD, "A23", "推論成本讀 Tokenomics v22.5 快照（data/tokenomics_snapshot_v22.5.json）；不自行估 token 價格；價格年降標「待 AI供應鏈 登錄」。")
    f_(RD, "A24", "研究包：data/research_atlassian.md、facts_atlassian.csv、segments.json。")
    f_(RD, "A25", "模型狀態（README、Sens、HTML 三處 build_id 相同；Sens 頁比對輸入指紋）", bold=True)
    f_(RD, "A26", f'="build_id "&Sens!D{SENS["bid"]}&"；模型狀態 "&Sens!D{SENS["status"]}&"（Sens 與 Recon 反解為建置快照：只在 Excel 改 In 頁而未重跑 make_v01.sh 時顯示 STALE）"')
    f_(RD, "A28", "市場資料日期、失效條件與可證偽指標", bold=True)
    f_(RD, "A29", tf("市場資料日期：現價 ", ("px_date", "yyyy-mm-dd"), "（共用現價檔）；rf ", ("rf_date", "yyyy-mm-dd"), "；同業 P/S 價格日 ", ("ps_peer_date", "yyyy-mm-dd"), "；賣方目標價頁 ", ("c_date", "yyyy-mm-dd"), "、FY2027 預測頁 ", ("c_rev_date", "yyyy-mm-dd"), "（只作對照，後者已逾期）；公司最近實績為 FY2027 第 1 季（2026-09-30；2026-11-05 公布）；逾期核對見 Recon 第 4 節。"))
    f_(RD, "A30", "下一個事件：FY2027 第 2 季財報（預計 2027 年 2 月上旬，未驗證日期；第 2 季指引營收 1,825–1,835、非 GAAP 營業利益率約 26%）；用量計價（UBP）2026 年 12 月初起強制執行，其營收貢獻屆時才可觀察。")
    f_(RD, "A31", tf("承重 Assumed 1（席位占比與取代率：seat_sh、repl_*；AI 寫程式降低每團隊席位與增加軟體產出兩方向的淨值）。可證偽指標：淨營收留存率（公司只稱『遠高於 120』，未揭露精確值，Interested-party）、Cloud ARR 逾 1 萬美元客戶數（FY2026 第 3 季 55,913）、訂閱 ARR 年增；模型 FY2028 Cloud 核心年增（情境 B）", (f"Thesis!G{TBB['g0']}", "0.0%"), "。"))
    f_(RD, "A32", tf("承重 Assumed 2（增量非 GAAP 營業利益率 inc_m 與水準調整 m_adj；全期持平於 FY2026 為 Sens 下緣）。可證偽指標：FY2027 各季非 GAAP 營業利益率（第 2 季指引約 26%）；模型 FY2027 ", (f"PL!F{PBB['ngopm']}", "0.0%"), "，FY2032 ", (f"PL!K{PBB['ngopm']}", "0.0%"), "；FY2026 斜率含第 3 季約 10% 人力縮編與重組節省，是否持續分不出來。"))
    f_(RD, "A33", tf("承重 Assumed 3（Data Center 退場路徑 dc_27–dc_tail 與 Cloud 遷移貢獻；AI 額度 ai_rev_27、price_0、ctx_m）。可證偽指標：Data Center 季營收（2028 年 3 月停止擴增、2029 年 3 月終止維護）、公司揭露 Rovo 或用量計價營收；模型 FY2032 AI 額度營收（情境 B）US$M ", (f"Thesis!K{TBB['aiRev']}", "#,##0"), "，Data Center US$M ", (f"Thesis!K{TBB['dc']}", "#,##0"), "。"))
    f_(RD, "A34", "失效條件（可觀察）：Data Center 客戶遷移到競品而非 Cloud（Cloud 成長與 Data Center 降幅脫鉤）；淨營收留存率明顯低於 120%；用量計價強制執行後 Cloud 年增減速；再有大型併購改變資本結構（已交割併購 The Browser Company、DX 已入模型）。")
    f_(RD, "A36", "風險登錄", bold=True)
    for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"], 1):
        f_(RD, f"{L_(j)}37", h, bold=True)
    risks = [("AI 寫程式降低每團隊席位（生產力提高）；與軟體產出增加使工單與協作增加兩方向", "是（seat_sh、repl_A／B／C；情境 C）", "以取代率乘席位占比的年侵蝕呈現淨值；兩方向各自大小沒有直接證據，席位數與留存率未揭露", "淨營收留存率、逾 1 萬美元客戶數、訂閱 ARR 年增"),
             ("Data Center 退場（2028 年 3 月停止擴增、2029 年 3 月終止維護）與遷移到 Cloud 的比例", "是（dc_27–dc_tail 路徑；Cloud 年增含遷移貢獻）", "逐年路徑為本專案設定；遷移貢獻占 Cloud 成長的比例只有公司說法（Interested-party）", "Data Center 季營收、Cloud 年增、遷移客戶數"),
             ("股票薪酬占營收近四季約 23%、FY2027 指引 18.9%，費用化後 GAAP 利益率低；終值期占比是否收斂", "是（DCF 不加回；sbc_term 延伸期收斂；sbc_ab、sbc_conv 敏感度）", "收斂只有 2 家同業類比，公司自身 FY2024–FY2026 占比沒有下降", "SBC 占營收、稀釋股數、回購金額"),
             ("併購整合與攤銷（The Browser Company 約 488 百萬美元、DX 約 720 百萬美元，已交割）", "是（am_* 攤銷表、oadj_pct）", "攤銷表為 10-K 預估；併購營收貢獻未揭露", "購入無形資產攤銷、第 2 季起非 GAAP 利益率"),
             ("用量計價（UBP）與 Rovo 變現不確定；AI 推論成本壓縮毛利", "是（ai_rev_27、price_0、emb_pct、emb_g、ng_cogs 高案）", "公司稱 FY2027 不假設有意義的 UBP 營收；內嵌 AI 成本占比未揭露", "毛利率、公司揭露的 AI 營收或額度")]
    for i, rw in enumerate(risks):
        for j, v in enumerate(rw):
            f_(RD, f"{L_(j + 1)}{38 + i}", v)
    f_(RD, "A44", "命題回覆", bold=True)
    f_(RD, "A45", tf("1. AI 為 Atlassian 帶來增量還是侵蝕：FY2032 情境 A／B／C 的 AI 淨效果 US$M ", (f"Thesis!K{TB['A']['net']}", "#,##0"), "／", (f"Thesis!K{TB['B']['net']}", "#,##0"), "／", (f"Thesis!K{TB['C']['net']}", "#,##0"),
                    "（按任務營收減席位取代損失與增量推論成本）；按任務計價營收在情境 A 占 FY2032 營收 ", (f"Thesis!K{TB['A']['aiRev']}/Thesis!K{TB['A']['rev']}", "0.0%"), "。"))
    f_(RD, "A46", tf("2. 推論成本是否吃掉毛利：情境 B 的 FY2032 推論成本占非 GAAP 營業成本 ", (f"Thesis!K{TB['B']['share']}", "0.0%"), "；每解決任務推論成本占單價 ", ("Thesis!D9", "0.0%"), "；損益兩平每任務單價 US$", (f"Thesis!K{TB['B']['brk']}", "0.00"), "。"))
    f_(RD, "A47", tf("3. 現價隱含什麼：企業價值須為情境 B 基準的 ", (f"RevDCF!B{RVA['evx']}", "0.0"), " 倍；或目標時點每股 TTM 營收的 P/S 為 ", (f"RevDCF!B{RVA['spe']}", "0.00"), " 倍（模型採用 ", (f"RevDCF!C{RVA['spe']}", "0.00"), "）。"))
    f_(RD, "A49", "未做先驗：本版未套用任何先驗（依工作單先跳過）；公開 repo，內容只含公司與市場事實。")
    f_(RD, "A50", "不適用：算力 MW、Tokenomics 自用 AI 讀法 2、Wattonomics（Atlassian 不自建算力，推論成本向模型商與雲端購買）。")
    f_(RD, "A51", "不適用：三層協調（Coord 頁、C0、兩讀數）：非 Siliconomics 覆蓋。")
    f_(RD, "A52", "未做：現金稅率橋（原則第 10 節第 40 條）；事件型尾端 Sens；Q 別 non-GAAP 毛利與 Q2–Q4 FY2026 資產負債表；每任務 token 公司揭露（未找到，以 Tokenomics 類比）；併購營收貢獻（未揭露）；員工雇主薪資稅另列（未調節，留在 non-GAAP 費用內）。")
    f_(RD, "A53", "後續待辦：改讀 software_ai/unit_economics 的 S 原型；補 Rovo 與 AI 額度揭露；FY2023 以前欄位；FY2027 第 2 季財報滾入（評價日再移到 2026-12-31）。")
    f_(RD, "A54", "工作單 G2 十條落實：見 data/research_atlassian.md 末節與 README.md。")
    f_(RD, "A55", "本次產業的單位經濟原型（G11 第 10 條）：席位＋用量混合（原型 S）；單位＝每席位與每任務；詳見 README.md 同名小節。")
    f_(RD, "A56", tf("席位侵蝕與按任務計價增量並存、Data Center 依公告時程退場；加權目標價 US$", (f"Val!B{VR['tp']}", "0.00"), "，現價 US$", ("px", "0.00"), "，評等", (f"Val!B{VR['rec']}", "@"), "；DCF 受股票薪酬費用化影響。"))
    f_(RD, "A57", tf("相對倍數與口徑（規格第 5 節）：係數 ", ("rel_mult", "0.00"), "＝P/S 歷史讀數 ", ("rm_ps", "0.00"), " 與前瞻 PSG 讀數 ", ("rm_psg", "0.00"), " 的幾何平均，兩讀數相差 ", ("ABS(rm_ps-rm_psg)/rm_ps", "0.0%"), "；近 20 季相對 P/S 範圍 ", ("rm_min", "0.00"), "–", ("rm_max", "0.00"), "，未夾住值 ", ("rm_raw", "0.00"), "。成長比兩邊都用未來 12 個月：TEAM ", ("g_cy_co", "0.0%"), "（本模型情境 B，與 DCF 同一條營收路徑）、同業中位 ", ("g_cy_peer", "0.0%"), f"。v0.1 用過去 12 個月（TEAM {HI.GR['company_g']:.1%} 對同業 {HI.GR['peer_median_g']:.1%}），係數 {HI.RM['geo_base']:.2f}；該成長含 DX 等併購與 Data Center 提前購買，模型自己的 FY2028、FY2029 年增只有 ", (f"PL!G{PBB['g']}", "0.0%"), "、", (f"PL!H{PBB['g']}", "0.0%"), "，兩者矛盾，故改。Comparable 主腿：同業中位 P/S ", ("ps_peer", "0.00"), f"（{HI.PP_N} 家；價格日 ", ("ps_peer_date", "yyyy-mm-dd"), f"；逾期 {HI.PP['n_stale']} 家）× 係數 × 目標時點 TTM 營收 ÷ 流通股數。TEAM 現價日 P/S 相對值 ", (f"Val!B{VR['perel']}", "0.00"), "。"
                    f"診斷：（a）同業 {RMD['peers']} 沒有開發工具公司；（b）P/S 歷史讀數主要來自 2021–2023 高溢價期（{RMD['n_hi']} 季為 {RMD['hi_min']:.2f}–{RMD['hi_max']:.2f}），2024 年起中位 {RMD['lo_med']:.2f}，最近兩季（{RMD['last2_q']}）為 {RMD['last2'][0]:.2f}、{RMD['last2'][1]:.2f}。Sens：係數 1.00 時加權目標價 ", (sw("rel_mult+1.00", "低", "D"), "0.00"), "；舊法係數時 ", (sw("rel_mult+ttm", "高", "D"), "0.00"), "；不利組合 ", (sw("m_adj+sbc_p+rel_mult+bad", "低", "D"), "0.00"), "（基準 ", (f"Val!B{VR['tp']}", "0.00"), "）。"))
    f_(RD, "A58", tf("股票薪酬加回對照（G5.3）：DCF（加回）每股價值 US$", (f"Val!B{VR['ab_ps0']}", "0.00"), "（評價日）、目標價 US$", (f"Val!B{VR['ab_tp']}", "0.00"), "，相對現價 ", (f"Val!B{VR['ab_up']}", "+0.0%;-0.0%"), "；只作對照，不進加權目標價。"))
    f_(RD, "A59", tf("G13／G13b 量測與適用：FY2024–FY2026 SBC 占營收（現金流量表口徑）", ("h_sbc_24/h_rev_24", "0.0%"), "、", ("h_sbc_25/h_rev_25", "0.0%"), "、", ("h_sbc_26/h_rev_26", "0.0%"), "；最後一個明確年度（FY2032，情境 B）", (f"CF!K{CBB['sbcp']}", "0.0%"),
                    "，高於 15% 故適用 G13：延伸期 FY2033–FY2037 向 sbc_term 收斂（區間 8%–15%，基準 11.5%，Analogy；依據只有 2 家本 repo 同業類比；公司自身 FY2024–FY2026 占比沒有下降；FY2027 第 1 季實測 ", ("h_sbc_q127/h_rev_q127", "0.0%"), "，去年同季 ", ("h_sbc_q126/h_rev_q126", "0.0%"), "，年減 ", ("(h_sbc_q127/h_rev_q127-h_sbc_q126/h_rev_q126)*100", "0.0"), " 個百分點，單季不足以判定趨勢）。起點錨定公司 FY2027 指引 sbc_p（18.9%，Interested-party；近四季 23.3% 為高案），舊錨點（FY2024→FY2026 斜率）在 Sens（sbc_old＝1）。G3 關卡 4 機制：模型 non-GAAP 利益率高於指引約 4.3 個百分點、SBC 占比已對齊指引，所以 GAAP 利益率也高於指引約 4 個百分點；v0.1 兩項偏差互相抵銷、看起來吻合。合併案（m_adj 對齊 25.5%＋sbc_p 取 Q1 實測）DCF ", (sw("m_adj+sbc_p+g3", "低"), "0.00"), "，加權 ", (sw("m_adj+sbc_p+g3", "低", "D"), "0.00"), "。DCF 目標價：收斂 ", (f"Val!B{VR['tpdcf']}", "0.00"), "；不收斂（sbc_conv＝0）", (sw("sbc_conv", "低"), "0.00"), "；撤回延伸期（ext_on＝0）", (sw("ext_on", "低"), "0.00"),
                    "；sbc_term 取 15%／8% 時 ", (sw("sbc_term", "高"), "0.00"), "／", (sw("sbc_term", "低"), "0.00"), "；SBC 降下來的部分改發 50% 現金 ", (sw("sbc_cash", "高"), "0.00"), "。隱含假設：占比下降的部分全數變成 GAAP 營業利益（sbc_cash＝0，Assumed）。"))
    f_(RD, "A60", tf("終值自洽（DCF 標準規格 v1.1.4）：", (f"Val!B{VR['tc_flag']}", "@"), "；終值前 EBIT（情境 A／B／C）US$M ", (f"Val!B{VR['tc_ebit']}", "#,##0"), "／", (f"Val!C{VR['tc_ebit']}", "#,##0"), "／", (f"Val!D{VR['tc_ebit']}", "#,##0"),
                    "；FY2037 FCFF ÷ NOPAT（情境 B）", (f"Val!C{VR['fn_row']}", "0.000"), "，等於 1 − g÷RONIC ＝ ", ("1-g_tv/ronic", "0.000"), "（c37 規則，ext_cx＝1）；ext_cx＝0（資本支出維持 FY2032 比率）時 DCF 目標價 ", (sw("ext_cx", "低"), "0.00"), "。c37 是平衡項，不是資本支出強度的預測。"))
    RD.column_dimensions["A"].width = 120


def sens_sheet(wb, S, sens, build_id, inhash):
    f_(S, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算後的加權目標價（Val 頁）與 DCF、Comparable 單法目標價；由 敏感度程式 產生。")
    f_(S, "A2", "相對基準＝案例目標價 ÷ 基準加權目標價 − 1。token 價格高案只動成本一邊（上界）；另列價格與成本聯動案與路由案（工作單 G2.2）。情境專屬列（席位取代率、任務數年增、單價變動）以 A／B／C 三情境並列為其區間，不另列案。延伸期（ext_on）、SBC 收斂（sbc_conv）、改發現金（sbc_cash）、資本支出規則（ext_cx）皆有案。")
    for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "DCF 單法目標價", "Comparable 單法目標價"], 1):
        f_(S, f"{L_(j)}3", h, bold=True, fill=HDR)
    cases = (sens or {}).get("cases", [])
    base_tp = (sens or {}).get("base", {})
    rr = 4
    case_row = {}
    for cs in cases:
        f_(S, f"A{rr}", cs["label"])
        f_(S, f"B{rr}", cs["setting"])
        f_(S, f"C{rr}", cs["side"])
        f_(S, f"D{rr}", cs["tp"], "0.00")
        f_(S, f"E{rr}", f"=D{rr}/Val!$B$8-1", "+0.0%;-0.0%")
        f_(S, f"F{rr}", cs["key"])
        f_(S, f"G{rr}", "重算值（整本重算）")
        f_(S, f"H{rr}", cs["dcf"], "0.00")
        f_(S, f"I{rr}", cs["cmp"], "0.00")
        case_row[(cs["key"], cs["side"])] = rr
        rr += 1
    rr += 1
    f_(S, f"A{rr}", "build_id")
    f_(S, f"D{rr}", build_id)
    bid = rr
    rr += 1
    f_(S, f"A{rr}", "模型狀態")
    f_(S, f"D{rr}", "CURRENT" if sens else "未跑敏感度")
    st = rr
    rr += 1
    f_(S, f"A{rr}", "註：In 頁輸入指紋（敏感度重算時的基準輸入雜湊）")
    f_(S, f"D{rr}", inhash)
    rr += 1
    f_(S, f"A{rr}", "註：基準加權目標價（敏感度重算時）／本檔 Val 頁")
    f_(S, f"D{rr}", base_tp.get("tp"), "0.00")
    f_(S, f"E{rr}", "=Val!B8", "0.00")
    f_(S, f"F{rr}", f'=IF(ABS(D{rr}-E{rr})<0.005,"一致","STALE")')
    rr += 2
    f_(S, f"A{rr}", "加權目標價相對基準（HTML 龍捲風圖用；白話標籤）", bold=True)
    t0 = rr
    rr += 1
    for j, h in enumerate(["輸入（白話）", "輸入取低值", "輸入取高值"], 1):
        f_(S, f"{L_(j)}{rr}", h, bold=True, fill=HDR)
    rr += 1
    keys_seen = []
    for cs in cases:
        if cs["key"] not in keys_seen:
            keys_seen.append(cs["key"])
    for k in keys_seen:
        lab = next(c["label"] for c in cases if c["key"] == k).split("：")[0]
        if k.startswith("tk_pscale+"):
            lab = "token 價格與任務售價聯動（0.5／2 倍）"
        f_(S, f"A{rr}", lab)
        if (k, "低") in case_row:
            f_(S, f"B{rr}", f"=E{case_row[(k, '低')]}", "+0.0%;-0.0%")
        if (k, "高") in case_row:
            f_(S, f"C{rr}", f"=E{case_row[(k, '高')]}", "+0.0%;-0.0%")
        rr += 1
    S.column_dimensions["A"].width = 60
    return {"bid": bid, "status": st, "t0": t0, "first": 4, "last": 3 + len(cases), "rows": case_row}


def sources(SR):
    f_(SR, "A1", "Sources — 來源（編號、文件、日期、網址、標記、用途）；逐列出處見 data/facts_atlassian.csv", bold=True)
    for j, h in enumerate(["編號", "文件", "日期", "網址", "標記", "用途"], 1):
        f_(SR, f"{L_(j)}3", h, bold=True, fill=HDR)
    import facts_atlassian as FH
    use = {"K26": "FY2024–FY2026 財報、資產負債表、股數、RSU、債務、攤銷表", "Q1Q": "10-Q：股數（封面）、回購", "Q1PR": "FY2027 第 1 季財報、指引", "Q4PR": "FY2026 第 4 季與全年財報、前次指引", "Q3PR": "FY2026 第 3 季", "Q2PR": "FY2026 第 2 季",
           "Q1PR26": "FY2026 第 1 季", "Q4PR25": "FY2025 第 4 季與全年", "TRANS": "FY2027 第 1 季電話會議（AI、用量計價、留存率；Interested-party）",
           "SAS": "β、賣方目標價與共識（對照）", "YHB": "β 第二來源", "RELJ": "相對倍數係數", "PSJ": "同業 P/S", "TKS": "每任務 token、token 市場價、成功率（Analogy）"}
    for i, (k, (url, doc)) in enumerate(FH.SRC.items()):
        tag = "Verified" if k in ("K26", "Q1Q", "Q1PR", "Q4PR", "Q3PR", "Q2PR", "Q1PR26", "Q4PR25") else "Derived" if k in ("RELJ", "PSJ", "TKS") else "Interested-party" if k in ("SAS", "TRANS") else "Analogy"
        for j, v in enumerate([f"S{i + 1:02d}", doc, "", url, tag, use.get(k, "")]):
            f_(SR, f"{L_(j + 1)}{4 + i}", v)
    n = 4 + len(FH.SRC)
    for k_, (doc_, dt_, ref_, use_) in enumerate([
            (f"現價：software_ai/data/px/closes_{HI.PXD}.csv（TEAM）", HI.PXC["date"], "software_ai/data/tools/px.py 讀取；" + str(HI.PXC["source"]), "現價（In 頁 px）"),
            (f"無風險利率：software_ai/data/market_params_{HI.PXD}.json（rf.US）", HI.PXR["date"], str(HI.PXR["source"])[:120], "rf（In 頁 rf）")], 1):
        for j_, v_ in enumerate([f"S{len(FH.SRC) + k_:02d}", doc_, dt_, ref_, "Verified", use_]):
            f_(SR, f"{L_(j_ + 1)}{n + k_ - 1}", v_)
    SR.column_dimensions["B"].width = 60
    SR.column_dimensions["D"].width = 90


def main():
    argv = sys.argv[1:]
    out = argv[0]
    sens = json.load(open(argv[argv.index("--sens") + 1], encoding="utf-8")) if "--sens" in argv and os.path.exists(argv[argv.index("--sens") + 1]) else None
    kreq = json.load(open(argv[argv.index("--kreq") + 1], encoding="utf-8")) if "--kreq" in argv and os.path.exists(argv[argv.index("--kreq") + 1]) else None
    bid = build(out, ov=parse_ov(argv), sens=sens, kreq=kreq)
    print(bid)


if __name__ == "__main__":
    main()
