#!/usr/bin/env python3
"""ADP（Automatic Data Processing）個股模型建置腳本（AI 軟體應用 Project；「人資、薪酬與招聘平台」次產業；原型：按受薪人數計價＋客戶資金利息；模板：workday/，結構沿用 veeva/）。

用法（由 make_v01.sh 呼叫；敏感度與反解由 sens_adp.py 呼叫本檔）：
  python3 build_adp.py <輸出 raw.xlsx> [--sens data/sens_v01.json] [--kreq data/kreq_v01.json] [--set 鍵=值 ...]
公開 repo：只含公司與市場事實，不含非公開情境。本版未做先驗。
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

import adp_inputs as HI
from adp_inputs import D, HCOLS, HIST, HLAB, HSUF, INP, SCN_ROWS, SEC

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "data")
VERSION = "v0.2"
FILE_DATE = os.environ.get("VDATE", "20261224")
BUILD_DATE = f"{FILE_DATE[:4]}-{FILE_DATE[4:6]}-{FILE_DATE[6:]}"
YEARS = list(range(2024, 2034))
YC = {y: L_(3 + i) for i, y in enumerate(YEARS)}          # C..L；FY2027E＝F
FC = list(range(2028, 2034))
SC = ["A", "B", "C"]
SCN_NAME = {"A": "情境 A（AI 少減白領、利率維持高檔）", "B": "情境 B（基準）", "C": "情境 C（AI 多減白領、降息）"}
BLUE, BOLD = Font(color="0000FF"), Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
STUB = "Q2Q4E"

# ───────── 列號對照（模組層級；gen_html_json.py 匯入）─────────
_PK = ["title", "yr", "core", "fhc", "peo", "rev", "g", "chk", "peox", "pass", "coreai", "airev", "chk2", "es", "peoseg", "segoth", "chk3",
       "crev", "cebit", "cfni", "cogs", "gp", "gm", "opx", "ebit", "ebitm", "oth", "pt", "tax", "ni", "nim", "eps", "nig", "sh", "she",
       "ngop", "ngopm", "sbc", "adj", "ngeps", "inf"]
P_OFF = {k: i for i, k in enumerate(_PK)}
_CK = ["title", "yr", "rev", "gr", "ebit", "tax", "nopat", "da", "cx", "wc", "sbcab", "fcff", "int", "fcf", "div", "fcfd", "bb", "cash", "t", "cf", "df", "pv",
       "spv", "n33", "tv", "tvdf", "tvpv", "ev", "nc", "eq", "shv", "ps0", "ps1", "tvsh", "gate", "mincash", "sbcpv"]
C_OFF = {k: i for i, k in enumerate(_CK)}
_TK = ["title", "yr", "n", "ppc", "gx", "gcore", "core0", "core", "lcore", "gw", "wse0", "wse", "rpw", "peox0", "peox", "lpeo", "pass",
       "bgr", "bal0", "bal", "rr", "yld", "fhc0", "fhc", "lfhc", "cext", "aiRev", "tasks", "price", "cpt", "pcost", "emb", "inc", "loss", "net", "npc", "brk",
       "rev", "gr", "share", "chk"]
T_OFF = {k: i for i, k in enumerate(_TK)}
PSTEP, CSTEP, TSTEP = len(_PK) + 2, len(_CK) + 2, len(_TK) + 2
PB = {s: {k: 5 + i * PSTEP + v for k, v in P_OFF.items()} for i, s in enumerate(SC)}
CB = {s: {k: 6 + i * CSTEP + v for k, v in C_OFF.items()} for i, s in enumerate(SC)}
TB = {s: {k: 14 + i * TSTEP + v for k, v in T_OFF.items()} for i, s in enumerate(SC)}
# 標準損益表（情境 B；HTML 用）放在 PL 頁最後
SIS0 = 5 + 3 * PSTEP + 1
SIS = {k: SIS0 + i for i, k in enumerate(["title", "yr", "rev", "g", "cogs", "gp", "gm", "opx", "ebit", "ebitm", "oth", "pt", "tax", "ni", "nim", "eps", "nig", "ngeps", "ngop", "ngopm"])}

# Q2–Q4 FY2027 頁列號（變數名沿用模板的 Q4）
Q4 = {k: 5 + i for i, k in enumerate(["core", "peox", "pass", "peo", "fhc", "rev", "crev", "cmarg", "cebit", "cext", "cfni", "ngop", "one", "ebit", "sbc", "oth", "pt", "tax", "ni",
                                      "da", "cx", "nwc", "nopat", "fcff", "fcf", "div", "bb", "cash", "ngeps", "eps"])}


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




def _iv(k):
    return next(it[4] for it in HI.INP if it[0] == k)


_PFG = sorted(_iv(k) for k in ("pfg_payx", "pfg_payc", "pfg_wday", "pfg_intu"))
RM_PG = (_PFG[1] + _PFG[2]) / 2
CG_AVG = (_iv("cg_27") + _iv("cg_28")) / 2
REL_FWD = (HI.RM["sens"]["ps_only"] * HI.RM["psg_stats"]["median"] * CG_AVG / RM_PG) ** 0.5     # 與 In 頁 rel_fwd 同式

def _payroll():
    """只用薪資同業 Paychex、Paycom：兩家現價 P/S 平均，與 ADP 對兩家平均的歷史相對 P/S 中位（歷史相對倍數庫逐季）。"""
    import csv as _c
    f = lambda t: {r["季末日（對齊日曆季末）"]: float(r["PS"]) for r in _c.DictReader(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", "relmult_hist", t + ".csv"), encoding="utf-8-sig")) if r["PS"]}
    a, b, c = f("ADP"), f("PAYX"), f("PAYC")
    v = sorted(a[q] / ((b[q] + c[q]) / 2) for q in a if q in b and q in c)
    return (_iv("psp_payx") + _iv("psp_payc")) / 2, (v[(len(v) - 1) // 2] + v[len(v) // 2]) / 2, len(v)


PAY_PS, PAY_REL, PAY_N = _payroll()
TV98 = _iv("g_tv") / (1 - 0.98) - 0.0888   # 終值 FCFF÷NOPAT＝98%（＝明確期最後一年）時 RONIC 要比 WACC 高多少（WACC 8.88%）

EXTRA_CASES = [   # (標籤, 設定文字, 方向, [(鍵, 值)...], 鍵欄文字)
    ("token 價格與 AI 計價售價聯動（價格 2 倍）", "tk_pscale＝2；link_pass＝1（成本與售價同步）", "高", [("tk_pscale", 2.0), ("link_pass", 1.0)], "tk_pscale+link_pass"),
    ("token 價格與 AI 計價售價聯動（價格 0.5 倍）", "tk_pscale＝0.5；link_pass＝1（成本與售價同步）", "低", [("tk_pscale", 0.5), ("link_pass", 1.0)], "tk_pscale+link_pass"),
    ("同業 P/S＝資料庫最近一季中位（對照案）", f"ps_peer＝{HI.PP['db_last_quarter']['median']:.2f}（僅 {HI.PP['db_last_quarter']['n_peers']} 家同業有該季資料；基準 {HI.PP['peer_median_ps']:.2f}）", "高", [("ps_peer", HI.PP["db_last_quarter"]["median"])], "ps_peer+db"),
    ("相對倍數取 P/S 單讀數：relmult_hist 的 ps_only", f"rel_mult＝ps_only {HI.RM['sens']['ps_only']:.3f}", "低", [("rel_mult", HI.RM["sens"]["ps_only"])], "rel_mult+ps_only"),
    ("相對倍數改用過去四季（TTM）成長比：歷史相對倍數檔的 geo_base（v0.1.1 的做法）", f"rel_mult＝geo_base {HI.RM['geo_base']:.3f}（TTM 成長比受 Paychex 併購 Paycor 扭曲）", "低", [("rel_mult", HI.RM["geo_base"])], "rel_mult+ttm"),
    ("相對倍數改用賣方共識成長比：rel_fwd（ADP 賣方共識 FY2027／FY2028 平均 ÷ 同業中位前瞻）", f"rel_mult＝rel_fwd {REL_FWD:.3f}（ADP 共識 {CG_AVG:.2%} ÷ 同業 {RM_PG:.2%}）", "高", [("rel_mult", REL_FWD)], "rel_mult+rel_fwd"),
    ("不套相對倍數（係數＝1，ADP 與同業中位同倍數；診斷案）", "rel_mult＝1", "高", [("rel_mult", 1.0)], "rel_mult+one"),
    ("相對倍數＝現行相對值（溢價維持現價水準；診斷案）", f"rel_mult＝{HI.PP_OWN / HI.PP['peer_median_ps']:.3f}", "高", [("rel_mult", HI.PP_OWN / HI.PP["peer_median_ps"])], "rel_mult+now"),
    ("同業只用薪資公司 Paychex、Paycom（兩家平均，係數取 ADP 對兩家的歷史中位）", f"ps_peer＝{PAY_PS:.2f}；rel_mult＝{PAY_REL:.3f}（近 {PAY_N} 季中位；只用 P/S 讀數）", "高", [("ps_peer", PAY_PS), ("rel_mult", PAY_REL)], "ps_peer+rel_mult+payroll"),
    ("終值每年只需再投資 2%（與明確期最後一年相同；基準再投資 34%）", f"ronic_sp＝{TV98:.2f}（終值 FCFF÷NOPAT 約 98%）", "高", [("ronic_sp", TV98)], "ronic_sp+asset_light"),
    ("白領職務減少率加倍（三情境同動）", "repl_A／B／C＝0.6%／2%／4%（基準 0.3%／1%／2%）", "低", [("repl_A", 0.006), ("repl_B", 0.02), ("repl_C", 0.04)], "repl_ABC+x2"),
    ("白領職務不因 AI 減少（三情境同動）", "repl_A／B／C＝0", "高", [("repl_A", 0.0), ("repl_B", 0.0), ("repl_C", 0.0)], "repl_ABC+zero"),
    ("白領職務每年減少 5%（三情境同動；壓力案）", "repl_A／B／C＝5%", "低", [("repl_A", 0.05), ("repl_B", 0.05), ("repl_C", 0.05)], "repl_ABC+5pct"),
    ("再投資利率再降 100bp（三情境同動）", "rr_A／B／C＝4.0%／3.25%／2.25%（基準 5.0%／4.25%／3.25%）", "低", [("rr_A", 0.04), ("rr_B", 0.0325), ("rr_C", 0.0225)], "rr_ABC-100bp"),
    ("再投資利率維持 5%（三情境同動）", "rr_A／B／C＝5%", "高", [("rr_A", 0.05), ("rr_B", 0.05), ("rr_C", 0.05)], "rr_ABC+hold"),
    ("情境 B 再投資利率＝5.0%（只動 B；約等於 10 年期公債）", "rr_B＝5.0%（基準 4.25%）", "高", [("rr_B", 0.05)], "rr_B+5.0"),
    ("情境 B 再投資利率＝5.3%（只動 B；公司揭露的新買入混合殖利率）", "rr_B＝5.3%（基準 4.25%）", "高", [("rr_B", 0.053)], "rr_B+5.3"),
    ("模型組合偏便宜（三列同動）", "mix_L／mix_T／mix_S＝40%／50%／10%（基準 20%／60%／20%）", "低", [("mix_L", 0.4), ("mix_T", 0.5), ("mix_S", 0.1)], "mix_L+mix_T+mix_S+cheap"),
    ("模型組合偏貴（三列同動）", "mix_L／mix_T／mix_S＝10%／60%／30%（基準 20%／60%／20%）", "高", [("mix_L", 0.1), ("mix_T", 0.6), ("mix_S", 0.3)], "mix_L+mix_T+mix_S+dear"),
    ("情境權重偏 C（A／B／C＝10%／40%／50%）", "tp_wA＝0.10、tp_wB＝0.40、tp_wC＝0.50", "低", [("tp_wA", 0.10), ("tp_wB", 0.40), ("tp_wC", 0.50)], "tp_w+C"),
]
SIDE_NOTE = {"rel_mult": "（歷史低／高）", "tk_pscale": "（上界：只動成本一邊，售價不連動；聯動案另列）", "route": "（路由到便宜模型：全部走 Luna）", "link_pass": "（價格傳導到售價）"}
SENS_SKIP = {"c_tp", "c_rev27", "c_eps27", "g_revg27", "g_mexp27", "g_fhc27", "g_epsg27", "pfg_payx", "pfg_payc", "pfg_wday", "pfg_intu", "cg_27", "cg_28", "mix_L", "mix_T", "mix_S"}


def case_jobs():
    """敏感度案例清單：[(key, side, label, setting, [(k, v)])]，供 敏感度程式 使用"""
    out = []
    for it in INP:
        if it[0] == SEC:
            continue
        key, lab, unit, lo, base, hi = it[:6]
        if key in SENS_SKIP:
            continue
        for side, val in (("低", lo), ("高", hi)):
            if val is None:
                continue
            if not isinstance(base, (str, D)) and not isinstance(val, str) and abs(val - base) < 1e-12:
                continue
            if isinstance(base, D):
                continue
            fm = (lambda x: "公式（" + x.lstrip("=") + "）" if isinstance(x, str) else (f"{x:.1%}" if unit == "%" else f"{x:g}"))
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
    names = ["README", "In", "Hist", STUB, "Thesis", "PL", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]
    W = {n: wb.create_sheet(n) for n in names}
    keyrow = {}
    REVB = PB["B"]["rev"]
    # ───────── In ─────────
    In = W["In"]
    f_(In, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見本頁最後一節「情境驅動對照」）。金額 US$M；每股 US$；股數百萬股。標記：Verified／Interested-party／Analogy／Assumed／Derived；Interested-party 列須有來源誘因。")
    f_(In, "A2", "事實總帳：data/facts_adp.csv（逐列出處）；輸入值由 data/inputs/in.csv 擁有；Tokenomics v22.5 快照 data/tokenomics_snapshot_v22.5.json。本版未做先驗。")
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
        if isinstance(base, str):
            base = base.replace("{REVB}", str(REVB)).replace("{GB}", str(PB["B"]["g"]))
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
    f_(In, f"A{r}", "F. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", bold=True)
    r += 1
    for j, h in enumerate(["鍵", "項目", "單位", "情境 A（少減白領、利率高）", "情境 B（基準）", "情境 C（多減白領、降息）", "標記", "說明"], 1):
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
    f_(H, "A1", "Hist — 歷史財務（US$M；股數百萬股、每股 US$；會計年度截止 6 月 30 日；來源：Q4／FY2026、Q4／FY2025 與 Q1 FY2027 新聞稿、10-K FY2026、10-Q Q1 FY2027，逐列出處見 data/facts_adp.csv；Q2–Q4 FY2026＝FY2026 − Q1 FY2026）。公式只引用本頁。", bold=True)
    for j, h in enumerate(["項目", "鍵"] + HLAB + ["標記", "來源", "說明／來源誘因"], 1):
        f_(H, f"{L_(j)}2", h, bold=True, fill=HDR)
    hr = {k: 3 + i for i, (k, *_r) in enumerate(HIST)}
    for key, lab, vals, tag, tmpl in HIST:
        rr = hr[key]
        f_(H, f"A{rr}", lab)
        f_(H, f"B{rr}", key)
        for c, sf, v in zip(HCOLS, HSUF, vals):
            nf = "0.0%" if key in ("yld", "ppc") else "#,##0.0"
            if v == "sum":
                f_(H, f"{c}{rr}", f"=H{rr}+G{rr}", nf)
            elif v == "d":
                f_(H, f"{c}{rr}", f"=E{rr}-F{rr}", nf)
            elif v == "T":
                f_(H, f"{c}{rr}", tmpl.format(c=c, **hr), nf)
            elif v is None:
                f_(H, f"{c}{rr}", "未找到" if c not in ("H", "I") else "n/a")
            else:
                f_(H, f"{c}{rr}", v, nf if key not in ("eps", "ngeps") else "0.00", blue=True)
            if v is not None:
                addname(wb, f"h_{key}_{sf}", f"Hist!${c}${rr}")
        f_(H, f"K{rr}", tag)
        f_(H, f"L{rr}", "10-K FY2026／10-K FY2025／各季新聞稿與 10-Q（facts_adp.csv）")
        if tag == "Interested-party":
            f_(H, f"M{rr}", "來源誘因：公司自訂調整後口徑或 KPI（調整後 EBIT、客戶資金策略、每客戶受薪人數、WSE），傾向呈現成長與獲利改善；定義可變更")
        elif key == "nwc":
            f_(H, f"M{rr}", "＝營業現金流 − 淨利、折舊攤銷、SBC、遞延所得稅（現金流量表恆等式）；Q4 FY2026 單季現金流量表未取（未找到）")
        elif key == "cext":
            f_(H, f"M{rr}", "＝公司資金延伸給客戶資金的利息收入 − 客戶資金短期融資利息費用（新聞稿『client fund extended investment strategy』調節表）")
    rr = 3 + len(HIST) + 1
    f_(H, f"A{rr}", "核對：雇主服務核心＋客戶資金利息＋PEO − 營收合計（應為 0）", bold=True)
    for c in HCOLS:
        f_(H, f"{c}{rr}", f"=IFERROR({c}{hr['core']}+{c}{hr['fhc']}+{c}{hr['peo']}-{c}{hr['rev']},\"n/a\")", "0.000")
    f_(H, f"A{rr + 1}", "核對：雇主服務＋PEO＋其他與沖銷 − 營收合計（分部；應為 0）", bold=True)
    for c in HCOLS:
        f_(H, f"{c}{rr + 1}", f"=IFERROR({c}{hr['seg_es']}+{c}{hr['seg_peo']}+{c}{hr['seg_oth']}-{c}{hr['rev']},\"n/a\")", "0.000")
    H.column_dimensions["A"].width = 56
    # ───────── Q2Q4E ─────────
    Q = W[STUB]
    f_(Q, "A1", "Q2Q4E — Q2–Q4 FY2027 預測（US$M；三季合計；三情境相同）。年增率為 Assumed（區間見 In 頁）：雇主服務核心、PEO（不含代收付）、福利代收付；客戶資金利息＝FY2026 平均餘額 ×（1＋q_bal）× 平均收益率 q_yld − Q1 實績；核心利益率＝近四季 ＋ q_mexp。公司指引只在 Recon 對照。", bold=True)
    f_(Q, "A2", "FY2027E＝Q1 FY2027 實績（Hist）＋本頁；本頁的自由現金流為 DCF 的第一期（折現期中點＝距評價日 0.375 年）。")
    for j, h in enumerate(["項目", "Q2–Q4 FY2027E", "說明"], 1):
        f_(Q, f"{L_(j)}4", h, bold=True, fill=HDR)
    q = Q4

    def qrow(k, lab, fm, nf="#,##0.0", note=""):
        f_(Q, f"A{q[k]}", lab)
        f_(Q, f"B{q[k]}", fm, nf)
        if note:
            f_(Q, f"C{q[k]}", note)
    B_ = lambda k: f"B{q[k]}"
    qrow("core", "雇主服務核心營收", "=h_core_s26*(1+q_esx)", note="Q2–Q4 FY2026 實績 × (1＋年增)")
    qrow("peox", "PEO 營收（不含代收付）", "=h_peox_s26*(1+q_peox)")
    qrow("pass", "PEO 福利代收付", "=h_pass_s26*(1+q_pass)")
    qrow("peo", "PEO 營收（含代收付）", f"={B_('peox')}+{B_('pass')}")
    qrow("fhc", "客戶資金利息", "=h_bal_26*(1+q_bal)*q_yld*1000-h_fhc_q127", note="FY2027 全年＝平均餘額（US$B）× 收益率 × 1000；減 Q1 實績")
    qrow("rev", "營收合計", f"={B_('core')}+{B_('fhc')}+{B_('peo')}")
    qrow("crev", "核心營收（營收 − 客戶資金利息 − 代收付）", f"={B_('rev')}-{B_('fhc')}-{B_('pass')}")
    qrow("cmarg", "核心調整後 EBIT 利益率", "=h_coreebit_ltm/h_corerev_ltm+q_mexp", "0.00%")
    qrow("cebit", "核心調整後 EBIT", f"={B_('crev')}*{B_('cmarg')}")
    qrow("cext", "客戶資金延伸策略淨額", "=q_cext")
    qrow("cfni", "客戶資金策略淨效果（利息＋延伸淨額）", f"={B_('fhc')}+{B_('cext')}")
    qrow("ngop", "調整後 EBIT（公司口徑；含股票薪酬費用）", f"={B_('cebit')}+{B_('cfni')}")
    qrow("one", "一次性項目", "=q_one")
    qrow("ebit", "營業利益（GAAP 推導）", f"={B_('ngop')}-{B_('one')}")
    qrow("sbc", "股票薪酬（已含於上列費用；現金流加回用）", f"=sbc_pct*{B_('rev')}")
    qrow("oth", "其他利息淨額（公司自有資金利息收入 − 公司債利息）", "=(int_y*(cash_0-acq_cash)-kd_pre*debt_0)*3/4", note="三季")
    qrow("pt", "稅前利益", f"={B_('ebit')}+{B_('oth')}")
    qrow("tax", "所得稅", f"=MAX(0,{B_('pt')})*tax")
    qrow("ni", "稅後淨利（GAAP）", f"={B_('pt')}-{B_('tax')}")
    qrow("da", "折舊與攤銷", f"=dep_pct*{B_('rev')}")
    qrow("cx", "資本支出＋無形資產增加", f"=cx_pct*{B_('rev')}")
    qrow("nwc", "營運資金流入（Q2–Q4 季節性回補）", f"=nwc_sr*{B_('rev')}", note="Q1 為現金淡季（Q1 FY2027 −777.0），Q2–Q4 回補")
    qrow("nopat", "NOPAT", f"=IF({B_('ebit')}>0,{B_('ebit')}*(1-tax),{B_('ebit')})")
    qrow("fcff", "FCFF（SBC 費用化；sbc_ab＝1 時加回）", f"={B_('nopat')}+{B_('da')}-{B_('cx')}+{B_('nwc')}+sbc_ab*{B_('sbc')}", note="第一期 DCF 現金流")
    qrow("fcf", "自由現金流（現金口徑近似）", f"={B_('fcff')}+(1-sbc_ab)*{B_('sbc')}+{B_('oth')}*(1-IF({B_('pt')}>0,tax,0))")
    qrow("div", "股利（2026-10 發 1.70；2027-01、2027-04 各發 1.90）", "=(dps_q2+2*dps_new)*sh_basic")
    qrow("bb", "回購", "=bb_s")
    qrow("cash", "期末公司自有現金與投資（2027-06-30）", f"=cash_0-acq_cash+{B_('fcf')}-{B_('div')}-{B_('bb')}")
    qrow("ngeps", "調整後 EPS（US$）", f"=({B_('ngop')}+{B_('oth')})*(1-tax)/sh_eps0", "0.00")
    qrow("eps", "GAAP EPS（US$）", f"={B_('ni')}/sh_eps0", "0.00")
    Q.column_dimensions["A"].width = 50
    Q.column_dimensions["C"].width = 60
    # ───────── Thesis ─────────
    T = W["Thesis"]
    f_(T, "A1", "Thesis — 命題模組：雇主服務核心營收＝上年 ×（1＋非人數成長 gx＋按人數計價占比 × 每客戶受薪人數成長）；每客戶受薪人數成長＝基礎值 − AI 白領減少率 × 白領比例；PEO＝WSE ×每 WSE 營收（WSE 同受 AI 侵蝕）；客戶資金利息＝平均餘額 × 收益率，收益率每年向情境再投資利率收斂（roll）。AI 淨效果＝AI 計價營收 − 人數侵蝕的營收損失 − 增量推論成本。", bold=True)
    f_(T, "A2", "推論成本：每任務 token 取 Tokenomics 工作負載（公司未揭露 token，標 Analogy）× 市場價（組合價）÷ 成功率；任務數＝AI 計價營收 ÷ 每任務等效售價；內嵌（未計價）AI 成本另計，兩者只扣增量（基期已含在近四季成本率）。價格年降標「待 AI供應鏈 登錄」。")
    f_(T, "A4", "有效 token 價格與每任務成本（US$；所有情境共用）", bold=True)
    pr = {"pf": 5, "pc": 6, "po": 7, "cost0": 8}
    for k, lab, fm, nf in [("pf", "有效新鮮輸入價（US$／百萬 token；組合價，route＝1 時全 Luna）", "=IF(route=1,tkp_fL,mix_L*tkp_fL+mix_T*tkp_fT+mix_S*tkp_fS)", "0.0000"),
                           ("pc", "有效快取輸入價", "=IF(route=1,tkp_cL,mix_L*tkp_cL+mix_T*tkp_cT+mix_S*tkp_cS)", "0.0000"),
                           ("po", "有效輸出價", "=IF(route=1,tkp_oL,mix_L*tkp_oL+mix_T*tkp_oT+mix_S*tkp_oS)", "0.0000"),
                           ("cost0", "每解決任務推論成本（FY2027 價格；US$）＝倍數×(新鮮×價＋快取×價＋輸出×價)÷10^6 × 價格倍數 ÷ 成功率",
                            "=ctx_m*(tok_fresh*C5+tok_cache*C6+tok_dec*C7)/1000000*tk_pscale/succ", "0.00000")]:
        f_(T, f"A{pr[k]}", lab)
        f_(T, f"C{pr[k]}", fm, nf)
    addname(wb, "tk_cost0", "Thesis!$C$8")
    f_(T, "A9", "對照：每任務等效售價（US$）／推論成本占售價比")
    f_(T, "C9", "=price_0", "0.00")
    f_(T, "D9", "=C8/price_0", "0.0%")
    f_(T, "A10", "AI 對 ADP 的兩個方向：增量＝AI 計價營收（ADP Assist、代理）；侵蝕＝AI 減少白領人數 → 每客戶受薪人數、WSE、客戶資金餘額成長變慢（按人數計價）。")
    f_(T, "A11", "內嵌（未計價）AI 成本：FY2027 占營收 ＝ In 頁 emb_pct；使用量年增 emb_g；token 價格年變動 pd_tok（待 AI供應鏈 登錄）")
    for s in SC:
        R = TB[s]
        f_(T, f"A{R['title']}", f"{SCN_NAME[s]}：命題模組", bold=True)
        labels = {"yr": "年度", "n": "年數（自 FY2027 起）", "ppc": "每客戶受薪人數年增＝基礎值 ppc0 − AI 白領減少率 × 白領比例",
                  "gx": "雇主服務核心的非人數成長（新客戶、價格、加購；FY2028→FY2033 線性收斂）", "gcore": "雇主服務核心營收年增（不含 AI 計價）＝gx＋按人數占比 × 每客戶受薪人數年增",
                  "core0": "雇主服務核心營收：無 AI 侵蝕路徑（US$M；不含 AI 計價）", "core": "雇主服務核心營收：含 AI 侵蝕（US$M；不含 AI 計價）", "lcore": "AI 侵蝕：雇主服務核心營收損失（US$M，累積）",
                  "gw": "PEO 共同雇用員工（WSE）年增＝基礎值 − AI 白領減少率 × 白領比例", "wse0": "WSE：無侵蝕路徑（千人）", "wse": "WSE：含侵蝕（千人）", "rpw": "每 WSE 營收（不含代收付；US$）",
                  "peox0": "PEO 營收（不含代收付）：無侵蝕路徑（US$M）", "peox": "PEO 營收（不含代收付）：含侵蝕（US$M）", "lpeo": "AI 侵蝕：PEO 營收損失（US$M，累積；不含零毛利代收付）",
                  "pass": "PEO 福利代收付（零毛利；US$M）", "bgr": "客戶資金平均餘額年增＝非人數成長＋每客戶受薪人數年增", "bal0": "客戶資金平均餘額：無侵蝕路徑（US$B）", "bal": "客戶資金平均餘額：含侵蝕（US$B）",
                  "rr": "長期再投資利率（情境）", "yld": "客戶資金平均收益率＝上年＋roll ×（再投資利率 − 上年）", "fhc0": "客戶資金利息：無侵蝕路徑（US$M）", "fhc": "客戶資金利息（US$M）＝餘額 × 收益率 × 1000",
                  "lfhc": "AI 侵蝕：客戶資金利息損失（US$M，累積）", "cext": "客戶資金延伸策略淨額（US$M；只進調整後 EBIT，不進營收）",
                  "aiRev": "AI 計價營收（US$M；含在雇主服務核心營收列內）", "tasks": "AI 任務數（百萬次）＝AI 計價營收 ÷ 每任務等效售價", "price": "每任務等效售價（US$）",
                  "cpt": "每任務推論成本（US$，含價格年變動）", "pcost": "AI 任務的推論成本（US$M）", "emb": "內嵌（未計價）AI 推論成本（US$M）",
                  "inc": "增量推論成本（US$M）＝(任務成本 − FY2027) ＋ (內嵌 − 基期成本率已含部分)", "loss": "AI 侵蝕合計（雇主服務＋PEO＋客戶資金利息；US$M，累積）",
                  "net": "AI 淨效果（US$M）＝AI 計價營收 − AI 侵蝕合計 − 增量推論成本", "npc": "AI 淨效果占無侵蝕營收（不含代收付）比", "brk": "損益兩平每任務售價（US$；使 AI 淨效果＝0）",
                  "rev": "營收合計（US$M）", "gr": "營收年增率", "share": "推論成本（任務＋內嵌）占營業成本比", "chk": "檢查：營收 − (核心＋AI 計價＋客戶資金利息＋PEO 不含代收付＋代收付)"}
        for k, lab in labels.items():
            f_(T, f"A{R[k]}", lab)
        for y in range(2026, 2034):
            c, pc = YC[y], YC[y - 1]
            n = f"{c}{R['n']}"
            X = lambda k: f"{c}{R[k]}"
            P_ = lambda k: f"{pc}{R[k]}"
            if y == 2026:
                f_(T, X("yr"), "FY2026A", bold=True)
                for k, fm in (("core", "=h_core_26"), ("core0", "=h_core_26"), ("wse", "=h_wse_26"), ("wse0", "=h_wse_26"), ("peox", "=h_peox_26"), ("peox0", "=h_peox_26"), ("pass", "=h_pass_26"),
                              ("bal", "=h_bal_26"), ("bal0", "=h_bal_26"), ("yld", "=h_yld_26"), ("fhc", "=h_fhc_26"), ("rev", "=h_rev_26")):
                    f_(T, X(k), fm, "0.00%" if k == "yld" else "#,##0.0")
                f_(T, X("rpw"), f"={X('peox')}/{X('wse')}*1000", "#,##0")
                continue
            f_(T, X("yr"), f"FY{y}E", bold=True)
            f_(T, X("n"), y - 2027)
            if y == 2027:
                f_(T, X("aiRev"), "=ai_rev_27", "#,##0.0")
                f_(T, X("core"), f"=h_core_q127+{STUB}!B{Q4['core']}-{X('aiRev')}", "#,##0.0")
                f_(T, X("core0"), f"={X('core')}", "#,##0.0")
                f_(T, X("gcore"), f"={X('core')}/(h_core_26-ai_rev_27)-1", "0.0%")
                f_(T, X("wse0"), "=h_wse_26*(1+g_wse0)", "#,##0.0")
                f_(T, X("wse"), f"={X('wse0')}", "#,##0.0")
                f_(T, X("gw"), "=g_wse0", "0.00%")
                f_(T, X("peox"), f"=h_peox_q127+{STUB}!B{Q4['peox']}", "#,##0.0")
                f_(T, X("peox0"), f"={X('peox')}", "#,##0.0")
                f_(T, X("pass"), f"=h_pass_q127+{STUB}!B{Q4['pass']}", "#,##0.0")
                f_(T, X("bgr"), "=q_bal", "0.00%")
                f_(T, X("bal"), "=h_bal_26*(1+q_bal)", "#,##0.00")
                f_(T, X("bal0"), f"={X('bal')}", "#,##0.00")
                f_(T, X("yld"), "=q_yld", "0.00%")
                f_(T, X("fhc"), f"=h_fhc_q127+{STUB}!B{Q4['fhc']}", "#,##0.0")
                f_(T, X("fhc0"), f"={X('fhc')}", "#,##0.0")
                f_(T, X("cext"), f"=h_cext_q127+{STUB}!B{Q4['cext']}", "#,##0.0")
                f_(T, X("price"), "=price_0", "0.000")
                for k in ("lcore", "lpeo", "lfhc"):
                    f_(T, X(k), 0, "#,##0.0")
            else:
                f_(T, X("ppc"), f"=ppc0-repl_{s}*wc_sh", "0.00%")
                f_(T, X("gx"), f"=gx_28+(gx_33-gx_28)*({n}-1)/5", "0.00%")
                f_(T, X("gcore"), f"={X('gx')}+emp_sh*{X('ppc')}", "0.00%")
                f_(T, X("core0"), f"={P_('core0')}*(1+{X('gx')}+emp_sh*ppc0)", "#,##0.0")
                f_(T, X("core"), f"={P_('core')}*(1+{X('gcore')})", "#,##0.0")
                f_(T, X("gw"), f"=g_wse0-repl_{s}*wc_sh", "0.00%")
                f_(T, X("wse0"), f"={P_('wse0')}*(1+g_wse0)", "#,##0.0")
                f_(T, X("wse"), f"={P_('wse')}*(1+{X('gw')})", "#,##0.0")
                f_(T, X("peox0"), f"={P_('peox0')}*(1+g_wse0)*(1+g_rpw)", "#,##0.0")
                f_(T, X("peox"), f"={P_('peox')}*(1+{X('gw')})*(1+g_rpw)", "#,##0.0")
                f_(T, X("pass"), f"={P_('pass')}*(1+{X('gw')})*(1+g_ppw)", "#,##0.0")
                f_(T, X("bgr"), f"=g_balx+{X('ppc')}", "0.00%")
                f_(T, X("bal0"), f"={P_('bal0')}*(1+g_balx+ppc0)", "#,##0.00")
                f_(T, X("bal"), f"={P_('bal')}*(1+{X('bgr')})", "#,##0.00")
                f_(T, X("rr"), f"=rr_{s}", "0.00%")
                f_(T, X("yld"), f"={P_('yld')}+roll*({X('rr')}-{P_('yld')})", "0.00%")
                f_(T, X("fhc"), f"={X('bal')}*{X('yld')}*1000", "#,##0.0")
                f_(T, X("fhc0"), f"={X('bal0')}*{X('yld')}*1000", "#,##0.0")
                f_(T, X("cext"), "=cext_y", "#,##0.0")
                f_(T, X("aiRev"), f"=ai_rev_27*(1+ai_g)^{n}*tk_pscale^link_pass", "#,##0.0")
                f_(T, X("price"), "=price_0*tk_pscale^link_pass", "0.000")
                f_(T, X("lcore"), f"={X('core0')}-{X('core')}", "#,##0.0")
                f_(T, X("lpeo"), f"={X('peox0')}-{X('peox')}", "#,##0.0")
                f_(T, X("lfhc"), f"={X('fhc0')}-{X('fhc')}", "#,##0.0")
            f_(T, X("rpw"), f"={X('peox')}/{X('wse')}*1000", "#,##0")
            f_(T, X("rev"), f"={X('core')}+{X('aiRev')}+{X('fhc')}+{X('peox')}+{X('pass')}", "#,##0.0")
            f_(T, X("gr"), f"={X('rev')}/{P_('rev')}-1", "0.0%")
            f_(T, X("loss"), f"={X('lcore')}+{X('lpeo')}+{X('lfhc')}", "#,##0.0")
            f_(T, X("tasks"), f"={X('aiRev')}/{X('price')}", "#,##0.0")
            f_(T, X("cpt"), f"=tk_cost0*(1+pd_tok)^{n}", "0.00000")
            f_(T, X("pcost"), f"={X('tasks')}*{X('cpt')}", "#,##0.00")
            f_(T, X("emb"), f"=emb_pct*$F{R['rev']}*((1+emb_g)*(1+pd_tok))^{n}*IF({n}>0,tk_pscale,1)", "#,##0.0")
            f_(T, X("inc"), f"=({X('pcost')}-$F{R['pcost']})+({X('emb')}-emb_pct*{X('rev')})", "#,##0.0")
            f_(T, X("net"), f"={X('aiRev')}-{X('loss')}-{X('inc')}", "#,##0.0")
            f_(T, X("npc"), f"={X('net')}/({X('core0')}+{X('peox0')}+{X('fhc0')})", "0.0%")
            f_(T, X("brk"), f"=IFERROR(({X('loss')}+{X('inc')})/{X('tasks')},\"n/m\")", "0.00")
            f_(T, X("chk"), f"={X('rev')}-({X('core')}+{X('aiRev')}+{X('fhc')}+{X('peox')}+{X('pass')})", "0.000")
            f_(T, X("share"), f"=({X('pcost')}+{X('emb')})/PL!{c}{PB[s]['cogs']}", "0.0%")
    T.column_dimensions["A"].width = 72
    # ───────── PL ─────────
    P = W["PL"]
    f_(P, "A1", "PL — 損益（GAAP 為主；調整後 EBIT／EPS 為公司自訂口徑，另列；US$M；EPS US$）。官方報告分部：雇主服務（Employer Services）與 PEO 服務（segments.json）；營收線＝雇主服務核心、客戶資金利息、PEO。會計年度截止 6 月 30 日（FY2027＝2026-07 至 2027-06）。", bold=True)
    f_(P, "A2", "FY2024A–FY2026A 為實績（Hist 頁）；FY2027E＝Q1 實績＋Q2Q4E；FY2028E 起為模型（三情境 A／B／C 並列；核心調整後 EBIT 依增量利益率延伸，客戶資金利息與延伸淨額全額進調整後 EBIT）。最下方為標準損益表（情境 B）。")
    cf = W["CF"]
    f_(cf, "A1", "CF — 現金流與 DCF（FCFF＝NOPAT＋折舊攤銷 − 資本支出與無形資產增加＋營運資金流入；股票薪酬不加回，加回只作敏感度）。US$M；DCF 折現到評價日 2026-09-30（期中慣例），FY2027 欄為 Q2–Q4 FY2027 三季（第一期）。", bold=True)
    f_(cf, "A2", "FY2027 欄的自由現金流與股利為全年（Q1 實績＋Q2Q4E）；DCF 現金流只用 Q2Q4E。收支關卡＝FY2027–FY2031 自由現金流減股利（FY2026 已是實績，關卡從 FY2027 起算）。客戶資金（44,733.3）與客戶資金義務（46,039.6）不進淨現金：其收益已在營收內。")
    f_(cf, "A3", "收支關卡：FY2027–FY2031 自由現金流減股利合計（US$M；A／B／C 三情境；正值＝通過）")
    for s, c in zip(SC, "BCD"):
        f_(cf, f"{c}3", f"=C{CB[s]['gate']}", "#,##0")
    f_(cf, "A4", "預測期最低年末公司自有現金與投資（US$M；A／B／C）")
    for s, c in zip(SC, "BCD"):
        f_(cf, f"{c}4", f"=C{CB[s]['mincash']}", "#,##0")
    for s in SC:
        R, B_, C_ = PB[s], TB[s], CB[s]
        f_(P, f"A{R['title']}", f"{SCN_NAME[s]}：損益表（GAAP；US$M；EPS 為 US$）", bold=True)
        pl_labels = {"yr": "年度", "core": "雇主服務核心營收（含 AI 計價）", "fhc": "客戶資金利息", "peo": "PEO 營收（含福利代收付）", "rev": "營收", "g": "營收年增率",
                     "chk": "檢查：雇主服務核心＋客戶資金利息＋PEO − 營收合計", "peox": "PEO 營收：不含代收付（命題子列）", "pass": "PEO 營收：福利代收付（零毛利）",
                     "coreai": "雇主服務核心：不含 AI 計價（命題子列）", "airev": "雇主服務核心：AI 計價營收（命題子列）", "chk2": "檢查：命題子列（不含 AI＋AI 計價）− 雇主服務核心；PEO 子列 − PEO",
                     "es": "雇主服務（Employer Services）", "peoseg": "PEO 服務（PEO Services）", "segoth": "其他與沖銷（Other；預測期 0）",
                     "chk3": "檢查：兩分部＋其他與沖銷 − 營收合計", "crev": "核心營收（營收 − 客戶資金利息 − 代收付）", "cebit": "核心調整後 EBIT（調整後 EBIT − 客戶資金策略淨效果）",
                     "cfni": "客戶資金策略淨效果（客戶資金利息＋延伸淨額）", "cogs": "營業成本（GAAP；含代收付）", "gp": "毛利（GAAP）", "gm": "毛利率（GAAP）",
                     "opx": "營業費用（GAAP，含一次性項目）", "ebit": "營業利益（GAAP 推導：調整後 EBIT − 一次性項目）", "ebitm": "營業利益率（GAAP）", "oth": "其他（公司資金利息收入 − 公司債利息與其他）",
                     "pt": "稅前利益", "tax": "所得稅", "ni": "稅後淨利（GAAP）", "nim": "淨利率（GAAP）", "eps": "EPS（GAAP 稀釋，US$）", "nig": "淨利年增率",
                     "sh": "稀釋股數（百萬股；年平均）", "she": "期末稀釋股數（百萬股；EPS 口徑）", "ngop": "調整後 EBIT（公司口徑）", "ngopm": "調整後 EBIT 利益率",
                     "sbc": "股票薪酬（已含於費用；現金流量表口徑）", "adj": "一次性項目（重組、資產出售等）", "ngeps": "調整後稀釋 EPS（US$）", "inf": "增量 AI 推論成本（已含於營業成本）"}
        for k, lab in pl_labels.items():
            f_(P, f"A{R[k]}", lab)
        for y in YEARS:
            c = YC[y]
            pc = YC[y - 1] if y > 2024 else None
            X = lambda k: f"{c}{R[k]}"
            f_(P, X("yr"), f"FY{y}{'A' if y <= 2026 else 'E'}", bold=True)
            hs = {2024: "24", 2025: "25", 2026: "26"}.get(y)
            if y <= 2026:
                H_ = lambda k: f"=h_{k}_{hs}"
                for k, hk, nf in (("core", "core", "#,##0.0"), ("fhc", "fhc", "#,##0.0"), ("peo", "peo", "#,##0.0"), ("peox", "peox", "#,##0.0"), ("pass", "pass", "#,##0.0"),
                                  ("es", "seg_es", "#,##0.0"), ("peoseg", "seg_peo", "#,##0.0"), ("segoth", "seg_oth", "#,##0.0"), ("crev", "corerev", "#,##0.0"),
                                  ("cebit", "coreebit", "#,##0.0"), ("cfni", "cfni", "#,##0.0"), ("cogs", "cogs", "#,##0.0"), ("ebit", "oi", "#,##0.0"), ("pt", "pt", "#,##0.0"),
                                  ("tax", "tx", "#,##0.0"), ("ni", "ni", "#,##0.0"), ("sh", "dsh", "#,##0.0"), ("eps", "eps", "0.00"), ("sbc", "sbc", "#,##0.0"),
                                  ("ngop", "ngoi", "#,##0.0"), ("adj", "one", "#,##0.0"), ("ngeps", "ngeps", "0.00")):
                    f_(P, X(k), H_(hk), nf)
                for k in ("coreai", "airev", "inf", "she"):
                    f_(P, X(k), "未找到" if k in ("airev", "she") else "n/a")
                f_(P, X("chk2"), f"={X('peox')}+{X('pass')}-{X('peo')}", "0.000")
                f_(P, X("rev"), f"={X('core')}+{X('fhc')}+{X('peo')}", "#,##0.0")
                f_(P, X("chk"), f"={X('core')}+{X('fhc')}+{X('peo')}-h_rev_{hs}", "0.000")
                f_(P, X("oth"), f"={X('pt')}-{X('ebit')}", "#,##0.0")
            else:
                f_(P, X("coreai"), f"=Thesis!{c}{B_['core']}", "#,##0.0")
                f_(P, X("airev"), f"=Thesis!{c}{B_['aiRev']}", "#,##0.0")
                f_(P, X("core"), f"={X('coreai')}+{X('airev')}", "#,##0.0")
                f_(P, X("fhc"), f"=Thesis!{c}{B_['fhc']}", "#,##0.0")
                f_(P, X("peox"), f"=Thesis!{c}{B_['peox']}", "#,##0.0")
                f_(P, X("pass"), f"=Thesis!{c}{B_['pass']}", "#,##0.0")
                f_(P, X("peo"), f"={X('peox')}+{X('pass')}", "#,##0.0")
                f_(P, X("rev"), f"={X('core')}+{X('fhc')}+{X('peo')}", "#,##0.0")
                f_(P, X("chk"), f"={X('core')}+{X('fhc')}+{X('peo')}-Thesis!{c}{B_['rev']}", "0.000")
                f_(P, X("chk2"), f"=({X('coreai')}+{X('airev')}-{X('core')})+({X('peox')}+{X('pass')}-{X('peo')})", "0.000")
                f_(P, X("es"), f"={X('core')}+{X('fhc')}*(1-peo_ish)", "#,##0.0")
                f_(P, X("peoseg"), f"={X('peo')}+{X('fhc')}*peo_ish", "#,##0.0")
                f_(P, X("segoth"), 0, "#,##0.0")
                f_(P, X("crev"), f"={X('rev')}-{X('fhc')}-{X('pass')}", "#,##0.0")
                f_(P, X("cfni"), f"={X('fhc')}+Thesis!{c}{B_['cext']}", "#,##0.0")
                if y == 2027:
                    f_(P, X("cebit"), f"=h_coreebit_q127+{STUB}!B{Q4['cebit']}", "#,##0.0")
                    f_(P, X("inf"), 0, "#,##0.0")
                    f_(P, X("adj"), f"=h_one_q127+{STUB}!B{Q4['one']}", "#,##0.0")
                    f_(P, X("sbc"), f"=h_sbc_q127+{STUB}!B{Q4['sbc']}", "#,##0.0")
                    f_(P, X("oth"), f"=(h_pt_q127-h_oi_q127)+{STUB}!B{Q4['oth']}", "#,##0.0")
                    f_(P, X("tax"), f"=h_tx_q127+{STUB}!B{Q4['tax']}", "#,##0.0")
                    f_(P, X("she"), "=sh_eps0", "#,##0.0")
                    f_(P, X("sh"), "=(h_dsh_q127+3*sh_eps0)/4", "#,##0.0")
                    f_(P, X("eps"), f"=h_eps_q127+{STUB}!B{Q4['eps']}", "0.00")
                    f_(P, X("ngeps"), f"=h_ngeps_q127+{STUB}!B{Q4['ngeps']}", "0.00")
                else:
                    n_ = f"Thesis!{c}{B_['n']}"
                    f_(P, X("cebit"), f"={pc}{R['cebit']}+inc_m*({X('crev')}-{pc}{R['crev']})", "#,##0.0")
                    f_(P, X("inf"), f"=Thesis!{c}{B_['inc']}", "#,##0.0")
                    f_(P, X("adj"), f"=one_pct*{X('rev')}", "#,##0.0")
                    f_(P, X("sbc"), f"=sbc_pct*{X('rev')}", "#,##0.0")
                    f_(P, X("oth"), f"=int_y*CF!{pc}{C_['cash']}-kd_pre*debt_0", "#,##0.0")
                    f_(P, X("tax"), f"=MAX(0,{X('pt')})*tax", "#,##0.0")
                    f_(P, X("she"), f"={pc}{R['she']}+({X('sbc')}-CF!{c}{C_['bb']})/(px*(1+ke)^({n_}-0.5))", "#,##0.00")
                    f_(P, X("sh"), f"=AVERAGE({pc}{R['she']},{X('she')})", "#,##0.00")
                    f_(P, X("eps"), f"={X('ni')}/{X('sh')}", "0.00")
                    f_(P, X("ngeps"), f"=({X('ngop')}+{X('oth')})*(1-tax)/{X('sh')}", "0.00")
                f_(P, X("ngop"), f"={X('cebit')}+{X('cfni')}-{X('inf')}", "#,##0.0")
                f_(P, X("ebit"), f"={X('ngop')}-{X('adj')}", "#,##0.0")
                f_(P, X("cogs"), f"={X('pass')}+ngc*({X('rev')}-{X('pass')})+{X('inf')}", "#,##0.0")
                f_(P, X("pt"), f"={X('ebit')}+{X('oth')}", "#,##0.0")
                f_(P, X("ni"), f"={X('pt')}-{X('tax')}", "#,##0.0")
            f_(P, X("chk3"), f"={X('es')}+{X('peoseg')}+{X('segoth')}-{X('rev')}", "0.000")
            f_(P, X("gp"), f"={X('rev')}-{X('cogs')}", "#,##0.0")
            f_(P, X("opx"), f"={X('gp')}-{X('ebit')}", "#,##0.0")
            if y > 2024:
                f_(P, X("g"), f"={X('rev')}/{pc}{R['rev']}-1", "0.0%")
                f_(P, X("nig"), f'=IF({pc}{R["ni"]}<=0,"n/m",{X("ni")}/{pc}{R["ni"]}-1)', "0.0%")
            else:
                f_(P, X("g"), "n/m")
                f_(P, X("nig"), "n/m")
            f_(P, X("gm"), f"={X('gp')}/{X('rev')}", "0.0%")
            f_(P, X("ebitm"), f"={X('ebit')}/{X('rev')}", "0.0%")
            f_(P, X("nim"), f"={X('ni')}/{X('rev')}", "0.0%")
            f_(P, X("ngopm"), f"={X('ngop')}/{X('rev')}", "0.0%")
        # ── CF 區塊 ──
        f_(cf, f"A{C_['title']}", f"{SCN_NAME[s]}：現金流與 DCF（US$M）", bold=True)
        cl = {"yr": "年度", "rev": "營收（全年）", "gr": "營收年增率", "ebit": "營業利益（GAAP 推導）", "tax": "稅率", "nopat": "NOPAT＝EBIT ×（1 − 稅率）（EBIT 為負時不課稅）", "da": "＋折舊與攤銷",
              "cx": "− 資本支出＋無形資產增加", "wc": "＋營運資金流入", "sbcab": "＋股票薪酬加回（預設 0）", "fcff": "＝無槓桿自由現金流（FCFF；SBC 費用化）",
              "int": "稅後其他利息淨額", "fcf": "自由現金流（現金口徑近似）＝FCFF＋非現金 SBC＋稅後其他利息淨額", "div": "股利（FY2028 起＝上年 ×（1＋每股股利年增）；回購使股數下降的節省不計，保守）", "fcfd": "自由現金流減股利", "bb": "回購", "cash": "年末公司自有現金與投資",
              "t": "折現時點（自評價日，年；期中）", "cf": "DCF 現金流（FY2027 欄＝Q2–Q4 FY2027 三季）", "df": "折現因子", "pv": "現值",
              "spv": "明確期現值合計", "n33": "FY2033 NOPAT × (1＋g)（即 FY2034 NOPAT）", "tv": "終值", "tvdf": "終值折現因子", "tvpv": "終值現值", "ev": "企業價值 EV",
              "nc": "＋淨現金（公司自有現金與投資＋策略性投資 − 併購現金 − 債務本金；負值＝淨債務）", "eq": "股權價值", "shv": "評價股數（百萬股；含 RSU 扣預期沒收與選擇權）", "ps0": "每股價值（評價日，US$）",
              "ps1": "每股價值（目標時點，除息後，US$）＝評價日每股價值 ×（1＋ke）^年數 − 期間股利", "tvsh": "終值占 EV", "gate": "收支關卡：FY2027–FY2031 自由現金流減股利合計（US$M）", "mincash": "預測期最低年末公司自有現金與投資（US$M）",
              "sbcpv": "對照：SBC 稅後現值（含終值；每股，US$，目標時點）"}
        for k, lab in cl.items():
            f_(cf, f"A{C_[k]}", lab)
        for y in range(2027, 2034):
            c = YC[y]
            pc = YC[y - 1] if y > 2027 else None
            X = lambda k: f"{c}{C_[k]}"
            f_(cf, X("yr"), f"FY{y}{'（Q2–Q4 三季）' if y == 2027 else 'E'}", bold=True)
            f_(cf, X("rev"), f"=PL!{c}{R['rev']}", "#,##0.0")
            f_(cf, X("gr"), f"=PL!{c}{R['g']}", "0.0%")
            f_(cf, X("tax"), "=tax", "0.0%")
            if y == 2027:
                for k, qk in (("ebit", "ebit"), ("nopat", "nopat"), ("da", "da"), ("cx", "cx"), ("wc", "nwc"), ("fcff", "fcff")):
                    f_(cf, X(k), f"={STUB}!B{Q4[qk]}", "#,##0.0")
                f_(cf, X("sbcab"), f"=sbc_ab*{STUB}!B{Q4['sbc']}", "#,##0.0")
                f_(cf, X("int"), f"={STUB}!B{Q4['oth']}*(1-IF({STUB}!B{Q4['pt']}>0,tax,0))", "#,##0.0")
                f_(cf, X("fcf"), f"=h_fcf_q127+{STUB}!B{Q4['fcf']}", "#,##0.0")
                f_(cf, X("div"), f"=h_div_q127+{STUB}!B{Q4['div']}", "#,##0.0")
                f_(cf, X("bb"), f"=h_bb_q127+{STUB}!B{Q4['bb']}", "#,##0.0")
                f_(cf, X("cash"), f"={STUB}!B{Q4['cash']}", "#,##0.0")
                f_(cf, X("t"), "=((DATE(2027,6,30)-val_date)/365)/2", "0.000")
            else:
                f_(cf, X("ebit"), f"=PL!{c}{R['ebit']}", "#,##0.0")
                f_(cf, X("nopat"), f"=IF({X('ebit')}>0,{X('ebit')}*(1-{X('tax')}),{X('ebit')})", "#,##0.0")
                f_(cf, X("da"), f"=dep_pct*{X('rev')}", "#,##0.0")
                f_(cf, X("cx"), f"=cx_pct*{X('rev')}", "#,##0.0")
                f_(cf, X("wc"), f"=nwc_k*({X('rev')}-{pc}{C_['rev']})", "#,##0.0")
                f_(cf, X("sbcab"), f"=sbc_ab*PL!{c}{R['sbc']}", "#,##0.0")
                f_(cf, X("fcff"), f"={X('nopat')}+{X('da')}-{X('cx')}+{X('wc')}+{X('sbcab')}", "#,##0.0")
                f_(cf, X("int"), f"=PL!{c}{R['oth']}*(1-IF(PL!{c}{R['pt']}>0,tax,0))", "#,##0.0")
                f_(cf, X("fcf"), f"={X('fcff')}+(1-sbc_ab)*PL!{c}{R['sbc']}+{X('int')}", "#,##0.0")
                f_(cf, X("div"), f"={pc}{C_['div']}*(1+div_g)", "#,##0.0")
                f_(cf, X("bb"), f"=bb_pct*MAX(0,{X('fcfd')})", "#,##0.0")
                f_(cf, X("cash"), f"={pc}{C_['cash']}+{X('fcf')}-{X('div')}-{X('bb')}", "#,##0.0")
                f_(cf, X("t"), f"=(DATE(2027,6,30)-val_date)/365+mid+{y - 2028}", "0.000")
            f_(cf, X("fcfd"), f"={X('fcf')}-{X('div')}", "#,##0.0")
            f_(cf, X("cf"), f"={X('fcff')}", "#,##0.0")
            f_(cf, X("df"), f"=1/(1+wacc)^{X('t')}", "0.0000")
            f_(cf, X("pv"), f"={X('cf')}*{X('df')}", "#,##0.0")
        X = lambda k: f"C{C_[k]}"
        f_(cf, X("spv"), f"=SUM(F{C_['pv']}:L{C_['pv']})", "#,##0.0")
        f_(cf, X("n33"), f"=L{C_['nopat']}*(1+g_tv)", "#,##0.0")
        f_(cf, X("tv"), f"=IF(tv_alt=1,L{C_['fcff']}*(1+g_tv)/(wacc-g_tv),{X('n33')}*(1-g_tv/ronic)/(wacc-g_tv))", "#,##0.0")
        f_(cf, X("tvdf"), "=1/(1+wacc)^((DATE(2027,6,30)-val_date)/365+6)", "0.0000")
        f_(cf, X("tvpv"), f"={X('tv')}*{X('tvdf')}", "#,##0.0")
        f_(cf, X("ev"), f"={X('spv')}+{X('tvpv')}", "#,##0.0")
        f_(cf, X("nc"), "=cash_0-acq_cash+strat_inv-debt_0", "#,##0.0")
        f_(cf, X("eq"), f"={X('ev')}+{X('nc')}", "#,##0.0")
        f_(cf, X("shv"), "=sh_val", "0.000")
        f_(cf, X("ps0"), f"={X('eq')}/{X('shv')}", "0.00")
        f_(cf, X("ps1"), f"={X('ps0')}*(1+ke)^t_tgt-div_int", "0.00")     # 目標價為除息後：扣掉評價日到目標時點之間發放的股利（v0.2）
        f_(cf, X("tvsh"), f"={X('tvpv')}/{X('ev')}", "0.0%")
        f_(cf, X("gate"), f"=SUM(F{C_['fcfd']}:J{C_['fcfd']})", "#,##0.0")
        f_(cf, X("mincash"), f"=MIN(F{C_['cash']}:L{C_['cash']})", "#,##0.0")
        f_(cf, X("sbcpv"), f"=((SUMPRODUCT(PL!G{R['sbc']}:L{R['sbc']},G{C_['df']}:L{C_['df']})+{STUB}!B{Q4['sbc']}*F{C_['df']})*(1-tax)"
                           f"+PL!L{R['sbc']}*(1+g_tv)*(1-tax)*(1-g_tv/ronic)/(wacc-g_tv)*{X('tvdf')})/{X('shv')}*(1+ke)^t_tgt", "0.00")
    cf.column_dimensions["A"].width = 64
    P.column_dimensions["A"].width = 60
    # 標準損益表（情境 B；HTML 用）
    S0 = SIS
    f_(P, f"A{S0['title']}", "標準損益表（情境 B 基準；GAAP；US$M；EPS US$；FY2024A–FY2026A 實績、FY2027E 起預測）。GAAP 為主；調整後 EBIT 與調整後 EPS 為公司自訂口徑（排除一次性項目，不排除股票薪酬），列於最後三列。", bold=True)
    rb = PB["B"]
    sis_map = [("rev", "營收", "rev", "#,##0.0"), ("g", "營收年增率", "g", "0.0%"), ("cogs", "營業成本", "cogs", "#,##0.0"), ("gp", "毛利", "gp", "#,##0.0"),
               ("gm", "毛利率", "gm", "0.0%"), ("opx", "營業費用", "opx", "#,##0.0"), ("ebit", "營業利益", "ebit", "#,##0.0"), ("ebitm", "營業利益率", "ebitm", "0.0%"),
               ("oth", "其他收入", "oth", "#,##0.0"), ("pt", "稅前利益", "pt", "#,##0.0"), ("tax", "所得稅", "tax", "#,##0.0"), ("ni", "淨利", "ni", "#,##0.0"),
               ("nim", "淨利率", "nim", "0.0%"), ("eps", "EPS（GAAP 稀釋，US$）", "eps", "0.00"), ("nig", "淨利年增率", "nig", "0.0%"),
               ("ngeps", "調整後 EPS（公司口徑，US$）", "ngeps", "0.00"), ("ngop", "調整後 EBIT（公司口徑）", "ngop", "#,##0.0"), ("ngopm", "調整後 EBIT 利益率", "ngopm", "0.0%")]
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
    V = W["Val"]
    VKEYS = ["tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "updcf", "tier", "rec_val", "gatev", "gatechk", "rec", "per", "gate_all", "tvsh2", "bdist", "uattr", "dep", "scen", "perel",
             "gap", "gap_sbc", "gap_time", "gap_lev", "gap_mult", "ab_ps0", "ab_tp", "ab_up", "pe_now", "san_dcf", "san_ev", "san_rec", "san_g", "san_m27", "san_diag",
             "tc_ebit", "tc_ord", "tc_flag", "tc_fcff", "g13_sbc", "g13_flag", "x_pe", "x_ev"]
    VR = {k: 6 + i for i, k in enumerate(VKEYS)}
    vw0 = VR["x_ev"] + 3
    vw = {k: vw0 + 1 + i for i, k in enumerate(["rf", "beta", "erp", "ke", "kd", "tax", "mc", "wd", "wacc", "g", "ronic", "sh_basic", "rsu", "opt", "sh_val"])}
    VR["wacc_hdr"] = vw0
    d0 = vw["sh_val"] + 3
    VR["dcf_hdr"] = d0
    dsum_keys = ["spv", "tvpv", "ev", "nc", "eq", "shv", "ps0", "ps1", "tvsh"]
    VR["dsum0"] = d0 + 2
    c0 = VR["dsum0"] + len(dsum_keys) + 2
    VR["cmp_hdr"] = c0
    cmp_keys = ["rev26", "rev27", "wt", "ttm", "ps", "shs", "cmpps", "eps27", "eps28", "w27", "ntm"]
    VR["cmp0"] = c0 + 2
    p0 = VR["cmp0"] + len(cmp_keys) + 2
    VR["peer_hdr"] = p0
    VR["peer0"] = p0 + 2
    f_(V, "A1", tf("Val — 目標價（股價基準日＋12 個月＝", ("tp_date", "yyyy-mm-dd"), "）＝DCF ", ("w_dcf", "0%"), "＋Comparable ", ("1-w_dcf", "0%"), "（情境 A／B／C 依權重加權）"))
    f_(V, "A2", "DCF：FCFF（NOPAT＋折舊攤銷 − 資本支出＋營運資金流入；股票薪酬不加回）以 WACC 折現到評價日（期中慣例），終值＝NOPAT(FY2034) ×(1 − g ÷ RONIC)÷(WACC − g)，視為 FY2033 年底的價值（折現年數＝評價日到 FY2033 年底；明確期各年期中折現），再以 ke 推到目標時點，並扣掉期間股利（目標價為除息後）。")
    f_(V, "A3", tf(f"Comparable 主腿：同業中位 P/S（{HI.PP_N} 家，價格日 {HI.PPD}；最舊同業資料日 ", ("ps_peer_date", "yyyy-mm-dd"), f"，逾期 {HI.PP['n_stale']} 家，見 Recon 第 4 節）× 相對倍數係數（P/S 歷史讀數與未來 12 個月 PSG 讀數的幾何平均，夾在 ADP 自身歷史最低～最高）× ADP 目標時點 TTM 營收（FY2027／FY2028 依日數加權）÷ 基本股數（股權口徑，無少數股權）。主腿用 P/S 是為了與 P/S／PSG 相對值同口徑；兩個分部（雇主服務、PEO）同用一個倍數、不做分部加總（PEO 福利代收付零毛利使 ADP 的 P/S 偏低，此口徑差由相對倍數的歷史值吸收）。"))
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
    vr("tpdcf", "DCF 目標價（情境加權）", "=" + "+".join(f"tp_w{s}*CF!C{CB[s]['ps1']}" for s in SC), "0.00", fe="情境權重 25／50／25")
    vr("tpcomp", "Comparable 目標價（同業 P/S 中位數法；情境加權）", "=" + "+".join(f"tp_w{s}*{c}{cmpr['cmpps']}" for s, c in zip(SC, "BCD")), "0.00")
    vr("tp", "目標價（DCF 與 Comparable 加權）", f"=w_dcf*B{VR['tpdcf']}+(1-w_dcf)*B{VR['tpcomp']}", "0.00", fe=tf("DCF 權重 ", ("w_dcf", "0%"), "、Comparable ", ("1-w_dcf", "0%")))
    vr("px", "現價", "=px", "0.00", fe=tf("股價基準日 ", ("px_date", "yyyy-mm-dd"), "（共用現價檔，來源見 In 頁）"))
    vr("cons", "賣方平均目標價（只作對照）", "=c_tp", "0.00", fe="StockAnalysis 2026-12-19 預估頁，20 位；Interested-party，只作對照")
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
       f"=B{VR['up']}-B{VR['uattr']}-C{VR['uattr']}", fe="相對倍數係數取 P/S 歷史讀數與未來 12 個月 PSG 讀數的幾何平均（Derived），第三項即其貢獻；Sens 有 P/S 單讀數、TTM 成長比、賣方共識、歷史低、歷史高與係數＝1 各案")
    vr("dep", "加權目標價中 DCF／Comparable 各占的美元", f"=w_dcf*B{VR['tpdcf']}", "0.00", f"=(1-w_dcf)*B{VR['tpcomp']}")
    vr("scen", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$；情境 A／B／C）",
       f"=w_dcf*CF!C{CB['A']['ps1']}+(1-w_dcf)*B{cmpr['cmpps']}", "0.00", f"=w_dcf*CF!C{CB['B']['ps1']}+(1-w_dcf)*C{cmpr['cmpps']}", f"=w_dcf*CF!C{CB['C']['ps1']}+(1-w_dcf)*D{cmpr['cmpps']}",
       fe=f'=IF(ABS(tp_wA*B{VR["scen"]}+tp_wB*C{VR["scen"]}+tp_wC*D{VR["scen"]}-B{VR["tp"]})<0.005,"依情境權重加權後與加權目標價一致","與加權目標價不一致")')
    vr("perel", "現行相對倍數：ADP 現價日 P/S ÷ 同業中位數／隱含重估（係數 ÷ 現行 − 1）", "=rel_ps_now", "0.00", "=rel_mult/B" + str(VR["perel"]) + "-1", nfc="+0.0%;-0.0%",
       fe=tf("ADP 現價日 P/S 對同業中位數 ", ("rel_ps_now", "0.00"), " 倍；相對倍數係數基準 ", ("rel_mult", "0.00"), "（P/S 讀數 ", ("rm_ps", "0.00"), "、未來 12 個月 PSG 讀數 ", ("rm_psgn", "0.00"), "，幾何平均後夾在自身歷史區間，Derived）"))
    vr("gap", "DCF 與 Comparable 落差（每股，US$；Comparable − DCF，情境加權）", f"=B{VR['tpcomp']}-B{VR['tpdcf']}", "+0.00;-0.00", fe="以下四列公式分解（工作單 G2.8）")
    sbcw = "(" + "+".join(f"tp_w{s}*CF!C{CB[s]['sbcpv']}" for s in SC) + ")"
    vr("gap_sbc", "落差分解 1：股票薪酬（＝DCF 加回版 − DCF 標準版；DCF 費用化、Comparable 的 P/S 主腿不扣；SBC 稅後現值每股）", f"={sbcw}", "+0.00;-0.00",
       fe="股票薪酬項＝加回版 DCF 目標價 − 標準 DCF 目標價（工作單 G12 第 3 條）；P/S 主腿為股權口徑，不扣股票薪酬")
    vr("gap_time", "落差分解 2：時點（DCF 扣掉期間股利；Comparable 直接用目標時點 TTM 營收，倍數本身已是除息後價格）", "=div_int", "+0.00;-0.00", fe="DCF 由評價日滾到目標時點，要扣期間股利；Comparable 不扣")
    vr("gap_lev", "落差分解 3：槓桿與股數（DCF 用稀釋股數；P/S 主腿為股權口徑、用基本股數）", f"=B{VR['tpcomp']}*(1-sh_basic/sh_val)", "+0.00;-0.00", fe="DCF 由 EV 加淨現金（公司自有現金與投資 − 債務本金；ADP 為淨債務）得股權價值；Comparable 主腿以股權倍數直接得股權價值，不再加淨現金；兩法終點同為股權價值，槓桿不產生落差；本列只剩兩法股數口徑的差")
    vr("gap_mult", "落差分解 4：倍數與成長（剩餘）＝落差 − 股票薪酬 − 時點 − 槓桿", f"=B{VR['gap']}-B{VR['gap_sbc']}-B{VR['gap_time']}-B{VR['gap_lev']}", "+0.00;-0.00",
       fe=tf("剩餘項：同業 P/S 中位數乘相對倍數係數所隱含的成長與利潤率，高於本模型以 WACC 折現的 FCFF 所隱含者。其中相對倍數由現行值 ", ("rel_ps_now", "0.00"), " 回到歷史基準 ", ("rel_mult", "0.00"), " 所隱含的重估（單獨點名）約 US$", (f"B{VR['tpcomp']}*(1-rel_ps_now/rel_mult)", "0.00"), "（Comparable 目標價 ×（1 − 現行值 ÷ 係數））"))
    ps0w = "(" + "+".join(f"tp_w{s}*CF!C{CB[s]['ps0']}" for s in SC) + ")"
    vr("ab_ps0", "對照：DCF（股票薪酬加回）每股價值，評價日（US$；情境加權；不進加權目標價）", f"={ps0w}+B{VR['gap_sbc']}/(1+ke)^t_tgt", "0.00",
       fe=tf("費用化讀數 ", (f"{ps0w}", "0.00"), " ＋ 股票薪酬稅後現值（含終值）折到評價日 ", (f"B{VR['gap_sbc']}/(1+ke)^t_tgt", "0.00"), "；股數不變（不計入 SBC 對股數的稀釋）"))
    vr("ab_tp", "對照：DCF（股票薪酬加回）目標價（US$；情境加權；不進加權目標價）", f"=B{VR['tpdcf']}+B{VR['gap_sbc']}", "0.00",
       fe=tf("DCF 目標價 ", (f"B{VR['tpdcf']}", "0.00"), " ＋ 股票薪酬稅後現值 ", (f"B{VR['gap_sbc']}", "0.00"), "（工作單 G5.3：只作對照，加權目標價仍用費用化的 DCF）"))
    vr("ab_up", "對照：DCF（股票薪酬加回）目標價相對現價", f"=B{VR['ab_tp']}/px-1", "+0.0%;-0.0%",
       fe=tf("費用化 DCF 相對現價 ", (f"B{VR['updcf']}", "+0.0%;-0.0%"), "；加回後仍與 Comparable ", (f"B{VR['tpcomp']}", "0.00"), " 差 ", (f"B{VR['tpcomp']}-B{VR['ab_tp']}", "0.00"), " 美元"))
    vr("pe_now", "隱含 P/E（÷ 本模型 NTM 調整後 EPS，目標時點，情境 B）：現價／加權目標價", f"=px/C{cmpr['ntm']}", "0.0", f"=B{VR['tp']}/C{cmpr['ntm']}", fe="只作對照；EPS 用 Q2–Q4 稀釋加權股數，DCF 用含全數 RSU 的評價股數")
    vr("san_dcf", "合理性關卡 1（G3.3）：DCF 目標價 ÷ 現價（<25% 或 >4 倍須診斷）", f"=B{VR['tpdcf']}/px", "0.00", f'=IF(OR(B{VR["san_dcf"]}<0.25,B{VR["san_dcf"]}>4),"觸發","通過")')
    vr("san_ev", "合理性關卡 2：企業價值（情境 B，US$M；為負須診斷）", f"=CF!C{CB['B']['ev']}", "#,##0", f'=IF(B{VR["san_ev"]}<=0,"觸發","通過")')
    vr("san_rec", "合理性關卡 3：估值評等（強力買進或強力放空須診斷）", f"=B{VR['rec_val']}", "@", f'=IF(OR(B{VR["san_rec"]}="強力放空",B{VR["san_rec"]}="強力買進"),"觸發","通過")')
    vr("san_g", "合理性關卡 4：FY2027 總營收與調整後 EBIT 利益率對公司指引（Interested-party，只作對照）的最大差距（>10% 須診斷）", f"=MAX(ABS(PL!F{PB['B']['rev']}/g_rev27-1),ABS(PL!F{PB['B']['ngopm']}/g_ngm27-1))", "0.0%", f'=IF(B{VR["san_g"]}>0.1,"觸發","通過")')
    vr("san_m27", "對照：FY2027 自由現金流率（模型，情境 B）對近四季實績自由現金流率的差距（公司未提供 FY2027 自由現金流指引；不入關卡）", f"=(CF!F{CB['B']['fcf']}/PL!F{PB['B']['rev']})/g_fcfm27-1", "+0.0%;-0.0%")
    vr("san_diag", "診斷結論", f'=IF(COUNTIF(C{VR["san_dcf"]}:C{VR["san_rec"]},"觸發")+IF(C{VR["san_g"]}="觸發",1,0)=0,"四項關卡皆通過：DCF 目標價為現價的 "&TEXT(B{VR["san_dcf"]},"0%")&"，EV 為正，評等 "&B{VR["rec_val"]}&"，FY2027 對指引最大差距 "&TEXT(B{VR["san_g"]},"0.0%")&"；股票薪酬（SBC 稅後現值每股 US$"&TEXT(B{VR["gap_sbc"]},"0")&"，加回後 DCF 目標價 US$"&TEXT(B{VR["ab_tp"]},"0")&"，相對現價 "&TEXT(B{VR["ab_up"]},"+0%;-0%")&"，只作對照）；Comparable 目標價 US$"&TEXT(B{VR["tpcomp"]},"0")&" "&IF(B{VR["tpcomp"]}<B{VR["tpdcf"]},"低於","高於")&" DCF（相對倍數係數 "&TEXT(rel_mult,"0.00")&"，現行相對值 "&TEXT(rel_ps_now,"0.00")&"）；加權目標價距評等界線 "&TEXT(B{VR["bdist"]},"0")&" 個百分點","有關卡觸發：須先診斷輸入或口徑再發布（見 README）")')
    tcols = "BCD"
    vr("tc_ebit", "終值假設自洽檢查 1（DCF 標準規格 v1.1.4）：終值前最後一年（FY2033）EBIT（US$M；情境 A／B／C；為負＝終值假設不自洽）", f"=CF!L{CB['A']['ebit']}", "#,##0", f"=CF!L{CB['B']['ebit']}", f"=CF!L{CB['C']['ebit']}")
    vr("tc_ord", "終值假設自洽檢查 2：情境企業價值 EV（US$M；情境 A／B／C；排序須為 A ≥ B ≥ C）", f"=CF!C{CB['A']['ev']}", "#,##0", f"=CF!C{CB['B']['ev']}", f"=CF!C{CB['C']['ev']}")
    vr("tc_flag", "終值假設是否自洽（任一情境終值前 EBIT 為負，或情境 EV 排序不一致，顯示「終值假設不自洽」；只標示，不擋建置）",
       f'=IF(OR(MIN(B{VR["tc_ebit"]}:D{VR["tc_ebit"]})<0,NOT(AND(B{VR["tc_ord"]}>=C{VR["tc_ord"]},C{VR["tc_ord"]}>=D{VR["tc_ord"]}))),"終值假設不自洽：該情境 DCF 不作估值依據","終值假設自洽")', "@",
       fe="DCF 標準規格 v1.1.4 第 4 節；不自洽時成品與 HTML 估值章須標示並診斷")
    vr("tc_fcff", "終值前最後一年 FCFF ÷ NOPAT（情境 A／B／C；對照永續價值隱含的再投資：1 − g ÷ RONIC）", f"=CF!L{CB['A']['fcff']}/CF!L{CB['A']['nopat']}", "0.0%", f"=CF!L{CB['B']['fcff']}/CF!L{CB['B']['nopat']}", f"=CF!L{CB['C']['fcff']}/CF!L{CB['C']['nopat']}",
       fe=tf("永續價值公式隱含 FCFF÷NOPAT＝1 − g ÷ RONIC＝", ("1-g_tv/ronic", "0.0%"), "；本模型無延伸期，終值直接接 FY2033 年底，兩者的落差（FY2033 實際 FCFF 占 NOPAT 較高或較低）為明確期最後一年與永續期再投資水準的差，只標示"))
    vr("g13_sbc", "G13 量測：明確期最後一年（FY2033）股票薪酬占營收（現金流量表口徑，不含雇主薪資稅；情境 A／B／C）", f"=PL!L{PB['A']['sbc']}/PL!L{PB['A']['rev']}", "0.0%", f"=PL!L{PB['B']['sbc']}/PL!L{PB['B']['rev']}", f"=PL!L{PB['C']['sbc']}/PL!L{PB['C']['rev']}",
       fe=tf("近四季 ", ("h_sbc_ltm/h_rev_ltm", "0.0%"), "；FY2024／FY2025／FY2026 為 ", ("h_sbc_24/h_rev_24", "0.0%"), "／", ("h_sbc_25/h_rev_25", "0.0%"), "／", ("h_sbc_26/h_rev_26", "0.0%"), "（逐年下降）；工作單 G16 第 3 節第 1 條：高於 15% 才做延伸期收斂"))
    vr("g13_flag", "G13 是否適用（情境 B 明確期最後一年股票薪酬占營收 > 15%）", f'=IF(C{VR["g13_sbc"]}>0.15,"適用（須做延伸期）","不適用（情境 B 低於或等於 15%）")', "@",
       fe="ADP 股票薪酬約占營收 1.1%（近四季），遠低於 15%；且 ADP 調整後 EBIT 已含股票薪酬費用")
    wq = f"C{cmpr['wt']}"
    for k_, lab_, fb_ in (("x_pe", "對照：同業 GAAP 本益比中位 × 目標時點 TTM 的 GAAP EPS（情境 B；每股；取代 P/S 一腿後的加權目標價；評等）", f"=pe_peer*({wq}*PL!F{PB['B']['eps']}+(1-{wq})*PL!G{PB['B']['eps']})"),
                          ("x_ev", "對照：同業 GAAP EV／EBIT 中位 × 目標時點 TTM 的 GAAP 營業利益（情境 B；每股；取代 P/S 一腿後的加權目標價；評等）", f"=(eveb_peer*({wq}*PL!F{PB['B']['ebit']}+(1-{wq})*PL!G{PB['B']['ebit']})+cash_0-acq_cash+strat_inv-debt_0)/sh_basic")):
        vr(k_, lab_, fb_, "0.00", f"=w_dcf*B{VR['tpdcf']}+(1-w_dcf)*B{VR[k_]}", f"={tier_f('(C' + str(VR[k_]) + '/px-1)')}", nfd="@", fe="只作對照，不進目標價：同業的利潤率差異大，盈餘倍數受股票薪酬與併購攤銷影響，但能看出 P/S 一腿是否把 ADP 壓得太低")
    # WACC 區
    f_(V, f"A{vw0}", "折現率與資本結構（個股 DCF 標準規格第 2 節）", bold=True)
    rows_w = [("rf", "無風險利率 rf", "=rf", "0.00%"), ("beta", "β（Blume 調整；單一來源 StockAnalysis）", "=beta", "0.000"), ("erp", "股權風險溢酬 ERP", "=erp", "0.00%"),
              ("ke", "股權成本 ke＝rf＋β × ERP", "=rf+beta*erp", "0.00%"), ("kd", "稅後債務成本＝稅前票面（本金加權）×(1 − 稅率)", "=kd_pre*(1-tax)", "0.00%"), ("tax", "稅率", "=tax", "0.0%"),
              ("mc", "股權市值（現價 × 評價股數，US$M）", f"=px*B{vw['sh_val']}", "#,##0"), ("wd", "債務權重 D÷(D＋E)", f"=debt_0/(debt_0+B{vw['mc']})", "0.00%"),
              ("wacc", "WACC（含敏感度調整）", f"=(1-B{vw['wd']})*B{vw['ke']}+B{vw['wd']}*B{vw['kd']}+wacc_adj", "0.00%"), ("g", "永續成長率 g", "=g_tv", "0.0%"),
              ("ronic", "永續期 RONIC＝WACC＋差", f"=B{vw['wacc']}+ronic_sp", "0.00%"),
              ("sh_basic", "評價股數：流通股（10-Q 封面：2026-10-27，百萬股）", "=sh_basic", "0.000"),
              ("rsu", "評價股數：未歸屬時間型 RSU＋PSU（PSU 基準 0；扣預期沒收）", "=(rsu_dil+prsu)*(1-forfeit)", "0.000"),
              ("opt", "評價股數：選擇權庫藏股法淨增股數", "=opt_dil", "0.000"),
              ("sh_val", "評價股數合計（百萬股；股數口徑切換為 1 時改用最近一期稀釋加權股數）", f"=IF(sh_alt=1,sh_wd,B{vw['sh_basic']}+B{vw['rsu']}+B{vw['opt']})", "0.000")]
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
    dsum = {"spv": ("明確期現值合計（US$M）", "#,##0"), "tvpv": ("終值現值（US$M）", "#,##0"), "ev": ("企業價值 EV（US$M）", "#,##0"), "nc": ("淨現金（US$M）", "#,##0"),
            "eq": ("股權價值（US$M）", "#,##0"), "shv": ("評價股數（百萬股）", "0.000"), "ps0": ("每股價值：評價日（US$）", "0.00"), "ps1": ("每股價值：目標時點（US$）", "0.00"),
            "tvsh": ("終值占 EV", "0.0%")}
    for i, k in enumerate(dsum_keys):
        rr = VR["dsum0"] + i
        VR["dsum_" + k] = rr
        f_(V, f"A{rr}", dsum[k][0])
        for c, s in zip("BCD", SC):
            f_(V, f"{c}{rr}", f"=CF!C{CB[s][k]}", dsum[k][1])
    # Comparable 表
    f_(V, f"A{c0}", "Comparable 主腿（情境 A／B／C；同業中位 P/S × 相對倍數係數 × 目標時點 TTM 營收 ÷ 基本股數）；其後為 EPS 對照列（不進加權目標價）", bold=True)
    for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"], 1):
        f_(V, f"{L_(j)}{c0 + 1}", h, bold=True, fill=HDR)
    clab0 = {"rev26": ("FY2027E 營收（US$M）", "#,##0.0"), "rev27": ("FY2028E 營收（US$M）", "#,##0.0"), "wt": ("FY2027 權重＝((2027-06-30) − (目標時點 − 365 天)) ÷ 365", "0.000"),
             "ttm": ("目標時點 TTM 營收（US$M；日期加權）", "#,##0.0"), "ps": ("採用 P/S（同業中位 P/S × 相對倍數係數）", "0.00"), "shs": ("基本股數（百萬股；10-Q 封面流通股，與同業市值同口徑）", "0.000"),
             "cmpps": ("主腿每股價值（目標時點，US$）", "0.00")}
    clab = {"eps27": ("FY2028E 調整後 EPS（US$）", "0.00"), "eps28": ("FY2029E 調整後 EPS（US$）", "0.00"),
            "w27": ("FY2028 權重＝(2028-06-30 − 目標時點) ÷ 365", "0.000"), "ntm": ("目標時點 NTM 調整後 EPS（US$）", "0.00"),
            }
    clab.update(clab0)
    for i, k in enumerate(cmp_keys):
        f_(V, f"A{cmpr[k]}", clab[k][0])
    for k, r_ in cmpr.items():
        VR["c_" + k] = r_
    for c, s in zip("BCD", SC):
        f_(V, f"{c}{cmpr['eps27']}", f"=PL!G{PB[s]['ngeps']}", "0.00")
        f_(V, f"{c}{cmpr['eps28']}", f"=PL!H{PB[s]['ngeps']}", "0.00")
        f_(V, f"{c}{cmpr['w27']}", "=(DATE(2028,6,30)-tp_date)/365", "0.000")
        f_(V, f"{c}{cmpr['ntm']}", f"={c}{cmpr['w27']}*{c}{cmpr['eps27']}+(1-{c}{cmpr['w27']})*{c}{cmpr['eps28']}", "0.00")
        f_(V, f"{c}{cmpr['rev26']}", f"=PL!F{PB[s]['rev']}", "#,##0.0")
        f_(V, f"{c}{cmpr['rev27']}", f"=PL!G{PB[s]['rev']}", "#,##0.0")
        f_(V, f"{c}{cmpr['wt']}", "=(DATE(2027,6,30)-(tp_date-365))/365", "0.000")
        f_(V, f"{c}{cmpr['ttm']}", f"={c}{cmpr['wt']}*{c}{cmpr['rev26']}+(1-{c}{cmpr['wt']})*{c}{cmpr['rev27']}", "#,##0.0")
        f_(V, f"{c}{cmpr['ps']}", "=ps_peer*rel_mult", "0.00")
        f_(V, f"{c}{cmpr['shs']}", "=sh_basic", "0.000")     # 同業 P/S 以基本股數算市值，還原每股也用基本股數（v0.2）
        f_(V, f"{c}{cmpr['cmpps']}", f"={c}{cmpr['ps']}*{c}{cmpr['ttm']}/{c}{cmpr['shs']}", "0.00")
    # 同業表
    f_(V, f"A{p0}", f"同業 P/S（市值÷最新 TTM 營收；共用同業現價檔，價格日 {HI.PPD}；四家皆為美國 GAAP 申報人；Paychex 5 月底、Workday 1 月底、Intuit 7 月底年度，Paycom 曆年）", bold=True)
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
    f_(V, f"A{VR['peer_med'] + 1}", "ADP 現價日 P/S（對照，不進中位數）")
    f_(V, f"B{VR['peer_med'] + 1}", "=adp_ps_now", "0.00")
    VR["peer_hubs"] = VR["peer_med"] + 1
    V.column_dimensions["A"].width = 76
    V.column_dimensions["E"].width = 90
    for c in "BCD":
        V.column_dimensions[c].width = 14
    # ───────── RevDCF ─────────
    RV = W["RevDCF"]
    RVA = revdcf(wb, RV, VR, vw)
    # ───────── Recon ─────────
    RCA = recon(wb, W["Recon"], VR, kreq, keyrow)
    # ───────── README ─────────
    inhash = hashlib.sha256(json.dumps([[str(x) for x in it] for it in INP] + [sorted((k, str(v)) for k, v in ov.items())] + [VERSION, hashlib.sha256(open(os.path.abspath(__file__), "rb").read() + open(os.path.join(HERE, "adp_inputs.py"), "rb").read()).hexdigest()], ensure_ascii=False).encode()).hexdigest()[:10]
    build_id = f"adp-{VERSION}-{inhash}"
    SENS = sens_sheet(wb, W["Sens"], sens, build_id, inhash)
    readme(wb, W["README"], build_id, VR, RVA, RCA, vw, SENS)
    # ───────── Sources ─────────
    sources(W["Sources"])
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    wb.save(out)
    json.dump({"VR": VR, "vw": vw, "RVA": RVA, "RCA": RCA, "SENS": SENS, "PB": PB, "CB": CB, "TB": TB, "SIS": SIS, "Q4": Q4, "SCN": SCNROW, "SCN_HDR": SCN_HDR, "keyrow": keyrow,
               "build_id": build_id}, open(os.environ.get("ROWMAP", out + ".rowmap.json"), "w"), ensure_ascii=False)
    return build_id




# ═════════════════════════════════════════════════════════════════════════════
def revdcf(wb, RV, VR, vw):
    CBB = CB["B"]
    f_(RV, "A1", "RevDCF — 反向 DCF：現價隱含什麼（一次只動一個驅動、其餘維持基準，反解到「現價」；全部為 Excel 公式，封閉解＋二分法）。本頁只讀 In、CF、Val 頁，無任何頁引用本頁，不影響目標價", bold=True)
    f_(RV, "A2", "讀法：以情境 B 路徑反解「情境 B 的 DCF 每股價值推到目標時點＝現價」（與目標價同一時點口徑：評價日每股價值 ×（1＋股權成本）^年數）。營業利益率與營收規模兩項只動 FY2029 起的營業利益（Q2–Q4 FY2027 與 FY2028 為錨點；折舊、資本支出、營運資金不變）；現價低於模型值時，「現價隱含」是把模型往下調到現價所需的幅度。")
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
    kv("v0", "支持現價所需的評價日每股價值（美元）", "=(px+div_int)/(1+ke)^t_tgt", "0.00", "＝（現價＋期間股利）÷（1＋股權成本）^目標時點年數")
    kv("sh", "評價股數（百萬股）", "=sh_val", "0.000")
    kv("oth", "淨現金（US$M；含策略性投資）", "=cash_0-acq_cash+strat_inv-debt_0", "#,##0.0")
    kv("evr", "支持現價所需的企業價值 EV（US$M）", f"=B{A['v0']}*B{A['sh']}-B{A['oth']}", "#,##0.0")
    kv("ev", "模型企業價值 EV（情境 B）", f"=CF!C{CBB['ev']}", "#,##0.0")
    kv("evx", "現價所需 EV 為模型的倍數", f"=B{A['evr']}/B{A['ev']}", "0.00")
    kv("v_b", "模型：情境 B 評價日每股價值（美元）", f"=(B{A['ev']}+B{A['oth']})/B{A['sh']}", "0.00")
    r += 1
    yh = r
    for j, h in enumerate(["項目（情境 B）", "Q2–Q4 FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032", "FY2033"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1
    Y = {}
    cols = ["F", "G", "H", "I", "J", "K", "L"]

    def yr(key, label, fn, fmt):
        nonlocal r
        f_(RV, f"A{r}", label)
        for i, vc in enumerate(cols):
            f_(RV, f"{L_(2 + i)}{r}", fn(vc, L_(2 + i)), fmt)
        Y[key] = r
        r += 1
    yr("rev", "營收（US$M；FY2027 欄為 Q2–Q4 三季）", lambda vc, c: f"=CF!{vc}{CBB['rev']}" if vc != "F" else f"=Q2Q4E!B{Q4['rev']}", "#,##0.0")
    yr("ebit", "營業利益 EBIT（US$M；財報口徑）", lambda vc, c: f"=CF!{vc}{CBB['ebit']}", "#,##0.0")
    yr("m", "營業利益率", lambda vc, c: f"={c}{Y['ebit']}/{c}{Y['rev']}", "0.0%")
    yr("df", "折現因子", lambda vc, c: f"=CF!{vc}{CBB['df']}", "0.0000")
    yr("tvf", "終值係數（只在 FY2033：(1＋g)(1 − g ÷ RONIC) ÷ (WACC − g) ×終值折現因子；tv_alt＝1 時 (1＋g) ÷ (WACC − g)）",
       lambda vc, c: ("=IF(tv_alt=1,(1+g_tv)/(wacc-g_tv),(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv))*CF!C" + str(CBB["tvdf"])) if vc == "L" else "=0", "0.0000")
    yr("k", "每 1 美元營業利益對 EV 的貢獻（Q2–Q4 FY2027 與 FY2028 為錨點不動，記 0）", lambda vc, c: "=0" if vc in ("F", "G") else f"=(1-tax)*({c}{Y['df']}+{c}{Y['tvf']})", "0.0000")
    r += 1
    f_(RV, f"A{r}", "(a) 現價隱含的預測期營業利益率（FY2029–FY2033 統一一個營業利益率；營收、折舊、資本支出、營運資金不變）", bold=True)
    r += 1
    kv("S", "營收 × 貢獻係數合計（US$M）", f"=SUMPRODUCT(B{Y['rev']}:H{Y['rev']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("E0", "與 FY2029 起營業利益無關的 EV（US$M）", f"=B{A['ev']}-SUMPRODUCT(B{Y['ebit']}:H{Y['ebit']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("m0", "模型：基準的等效營業利益率（FY2029–FY2033，以同一係數加權）", f"=(B{A['ev']}-B{A['E0']})/B{A['S']}", "0.0%", "終值年（FY2033）權重大")
    kv("m1", "現價隱含的營業利益率（GAAP，SBC 費用化）", f"=(B{A['evr']}-B{A['E0']})/B{A['S']}", "0.0%")
    kv("m_chk", "判讀", f'=IF(B{A["m1"]}>1,"超過 100%：單靠營業利益率無法支持現價",IF(B{A["m1"]}<0,"低於 0：現價低於任何正營業利益率的價值",IF(B{A["m1"]}>MAX(D{Y["m"]}:H{Y["m"]}),"高於模型預測期任一年","在模型預測期範圍內")))', "@")
    r += 1
    f_(RV, f"A{r}", "(b) 現價隱含的營收規模（FY2029–FY2033 營收與營業利益等比例調整；營業利益率不變，折舊、資本支出、營運資金不變）", bold=True)
    r += 1
    kv("EB", "FY2029–FY2033 營業利益 × 貢獻係數合計（US$M；調整一倍所改變的 EV）", f"=SUMPRODUCT(B{Y['ebit']}:H{Y['ebit']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("s1", "現價隱含的營收倍數（模型＝1）", f"=1+(B{A['evr']}-B{A['ev']})/B{A['EB']}", "0.00")
    kv("rv1", "現價隱含的 FY2029 營收（US$M）", f"=B{A['s1']}*D{Y['rev']}", "#,##0.0")
    kv("rv0", "模型：FY2029 營收（情境 B；US$M）", f"=D{Y['rev']}", "#,##0.0")
    kv("g1", "現價隱含的 FY2029 營收年增率", f"=B{A['rv1']}/C{Y['rev']}-1", "0.0%")
    kv("g0", "模型：FY2029 營收年增率（情境 B）", f"=D{Y['rev']}/C{Y['rev']}-1", "0.0%")
    r += 1
    f_(RV, f"A{r}", "(c) 現價隱含的 WACC（各年現金流不變；永續期 RONIC＝WACC＋超額報酬差；二分法 40 次）", bold=True)
    r += 1
    for j, h in enumerate(["次", "下界", "上界", "中點", "中點的評價日每股價值（美元）"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1
    cfr, tr, nor, ffr = CBB["cf"], CBB["t"], CBB["nopat"], CBB["fcff"]
    tvdf_t = f"(DATE(2027,6,30)-val_date)/365+6"

    def ev_at(w):
        cf = f"CF!$F${cfr}:$L${cfr}"
        tvc = (f"IF(tv_alt=1,CF!$L${ffr}*(1+g_tv)/({w}-g_tv),CF!$L${nor}*(1+g_tv)*(1-g_tv/({w}+ronic_sp))/({w}-g_tv))")
        return f"SUMPRODUCT({cf},1/(1+{w})^CF!$F${tr}:$L${tr})+{tvc}/(1+{w})^({tvdf_t})"
    b0 = r
    for i in range(40):
        f_(RV, f"A{r}", i + 1)
        if i == 0:
            f_(RV, f"B{r}", "=g_tv+0.005")
            f_(RV, f"C{r}", "=0.4")
        else:
            f_(RV, f"B{r}", f"=IF(E{r - 1}>$B${A['v0']},D{r - 1},B{r - 1})")
            f_(RV, f"C{r}", f"=IF(E{r - 1}>$B${A['v0']},C{r - 1},D{r - 1})")
        f_(RV, f"D{r}", f"=(B{r}+C{r})/2")
        f_(RV, f"E{r}", f"=({ev_at(f'D{r}')}+$B${A['oth']})/$B${A['sh']}", "0.00")
        for c in "BCD":
            RV[f"{c}{r}"].number_format = "0.0000%"
        r += 1
    kv("w1", "現價隱含的 WACC", f"=D{r - 1}", "0.00%", "搜尋區間：永續成長率＋0.5 個百分點～40%")
    kv("w0", "模型 WACC", "=wacc", "0.00%")
    kv("w_chk", "核對：以模型 WACC 代入同一公式的 EV − 情境 B EV（應為 0）", f"={ev_at('wacc')}-B{A['ev']}", "0.000000")
    kv("w_res", "核對：隱含 WACC 下的評價日每股價值 − 支持現價所需值（美元；在區間內有解時應接近 0）", f"=E{b0 + 39}-B{A['v0']}", "0.000000")
    kv("w_flag", "判讀", f'=IF(ABS(B{r - 1})<0.5,"區間內有解","無解：即使折現率降到搜尋下界，每股價值仍低於支持現價所需值")', "@")
    r += 1
    f_(RV, f"A{r}", "B. Comparable（同業 P/S）：支持現價所需的倍數", bold=True)
    r += 1
    for j, h in enumerate(["項目", "現價隱含", "模型", "差距（現價隱含 ÷ 模型 − 1）"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1
    cmpb = VR["cmp0"]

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
    f_(RV, f"A{r}", "C. 摘要（HTML 用；公式帶數字）", bold=True)
    r += 1
    f_(RV, f"A{r}", tf("現金流折現法：情境 B 的企業價值 ", (f"B{A['ev']}", "#,##0"), " 百萬美元，每股價值 ", (f"B{A['v_b']}", "0.00"), " 美元（評價日）；現價 ", ("px", "0.00"),
                      " 美元相當於企業價值為模型的 ", (f"B{A['evx']}", "0.00"), " 倍。單靠一個因素達成時，需要：折現率 ", (f"IF(ABS(B{A['w_res']})<0.5,TEXT(B{A['w1']},\"0.0%\"),\"無解（下界 \"&TEXT(B{A['w1']},\"0.0%\")&\" 仍不足）\")", "@"), "（模型 ", (f"B{A['w0']}", "0.0%"),
                      "）；或 FY2029–FY2033 營收與營業利益為模型的 ", (f"B{A['s1']}", "0.00"), " 倍（FY2029 營收 ", (f"B{A['rv1']}", "#,##0"), " 百萬美元，模型 ", (f"B{A['rv0']}", "#,##0"),
                      "）；或預測期營業利益率 ", (f"B{A['m1']}", "0%"), "（模型等效約 ", (f"B{A['m0']}", "0%"), "，終值年權重大）。"))
    A["sum_dcf"] = r
    r += 1
    f_(RV, f"A{r}", tf("同業倍數法：現價 ", ("px", "0.00"), " 美元相當於目標時點每股 TTM 營收的 ", (f"B{A['spe']}", "0.00"), " 倍 P/S，模型採用 ", (f"C{A['spe']}", "0.00"),
                      " 倍；現價的 P/S 比模型採用值", ("IF(B" + str(A['spe']) + "<C" + str(A['spe']) + ",\"低\",\"高\")", "@"), (f"ABS(D{A['spe']})", "0%"), "。"))
    A["sum_cmp"] = r
    RV.column_dimensions["A"].width = 76
    for c in "BCDEFGH":
        RV.column_dimensions[c].width = 14
    A["yh"] = yh
    A["b0"] = b0
    A.update({f"y_{k}": v for k, v in Y.items()})
    return A



def recon(wb, RC, VR, kreq, keyrow):
    PBB, TBB = PB["B"], TB["B"]
    A = {}
    f_(RC, "A1", "Recon — 對帳：公司指引、賣方共識與模型（情境 B）。指引與共識為 Interested-party，只在本頁對照，不進基準（原則第 10 節第 59 條）。口徑：營收＝GAAP 合併營收（含 PEO 福利代收付）；調整後 EBIT／EPS 為公司自訂口徑。", bold=True)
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
    sec("1. 公司指引與共識對帳（FY2027 指引 2026-10-28；Interested-party，只作對照）", ["項目", "模型（情境 B）", "指引或共識", "差距（模型相對對照）", "說明"])
    for key, lab, fm, ref, nf, note in [
        ("fy27rev", "FY2027 營收（US$M）：模型 vs 指引（約 +6%）", f"=PL!F{PBB['rev']}", "=g_rev27", "#,##0.0", "指引只給年增約 6%（FY2026 × 1.06）"),
        ("fy27ngm", "FY2027 調整後 EBIT 利益率：模型 vs 指引（FY2026 26.8% ＋ 70–90bp 中點）", f"=PL!F{PBB['ngopm']}", "=g_ngm27", "0.0%", "模型基準：Q2–Q4 核心利益率持平於近四季，落在指引上緣附近"),
        ("fy27fhc", "FY2027 客戶資金利息（US$M）：模型 vs 指引中點", f"=PL!F{PBB['fhc']}", "=g_fhc27", "#,##0.0", "指引 15.9–16.1 億；模型＝FY2026 平均餘額 ×（1＋餘額年增假設）× 收益率假設"),
        ("fy27eps", "FY2027 調整後 EPS（US$）：模型 vs 指引中點（+10–12%）", f"=PL!F{PBB['ngeps']}", "=h_ngeps_26*(1+g_epsg27)", "0.00", "FY2026 調整後 EPS 11.12"),
        ("fy27crev", "FY2027 營收（US$M）：模型 vs 賣方共識", f"=PL!F{PBB['rev']}", "=c_rev27", "#,##0.0", "StockAnalysis 共識 23.28B"),
        ("fy27ceps", "FY2027 EPS（US$）：模型調整後 vs 賣方共識", f"=PL!F{PBB['ngeps']}", "=c_eps27", "0.00", "共識口徑應為調整後 EPS（未核）"),
        ("fy27fcf", "FY2027 自由現金流率（模型）對近四季實績（營業現金流 − 資本支出 − 無形資產增加）÷ 營收", f"=CF!F{CB['B']['fcf']}/PL!F{PBB['rev']}", "=g_fcfm27", "0.0%", "公司未提供 FY2027 自由現金流指引（未找到）"),
        ("tpc", "目標價（US$）：模型加權 vs 賣方平均", f"=Val!B{VR['tp']}", "=c_tp", "0.00", "StockAnalysis 20 位（2026-12-19 頁面）；只作對照")]:
        f_(RC, f"A{r}", lab)
        f_(RC, f"B{r}", fm, nf)
        f_(RC, f"C{r}", ref, nf)
        f_(RC, f"D{r}", f"=B{r}/C{r}-1", "+0.0%;-0.0%")
        if nf == "0.0%":
            f_(RC, f"E{r}", tf(("IF(D" + str(r) + ">0,\"高於\",\"低於\")", "@"), "對照 ", (f"ABS(B{r}-C{r})*100", "0.00"), " 個百分點；", note))
        else:
            f_(RC, f"E{r}", tf(("IF(D" + str(r) + ">0,\"高於\",\"低於\")", "@"), "對照 ", (f"ABS(D{r})*100", "0.0"), "%；", note))
        A[key] = r
        r += 1
    r += 1
    sec("2. 客戶資金利息的利率敏感度（情境 B 對照）", ["項目", "數值", "說明"])
    row("fhc_sh", "FY2027 客戶資金利息占營收（情境 B）", [f"=PL!F{PBB['fhc']}/PL!F{PBB['rev']}"], ["0.0%"], "客戶資金利息近乎全額進利益（無對應成本）")
    row("fhc_ebit", "FY2027 客戶資金策略淨效果占調整後 EBIT（情境 B）", [f"=PL!F{PBB['cfni']}/PL!F{PBB['ngop']}"], ["0.0%"], "降息直接壓縮這一塊")
    row("fhc_33", "FY2033 客戶資金利息（US$M；情境 A／B／C）", [f"=PL!L{PB['A']['fhc']}", f"=PL!L{PB['B']['fhc']}", f"=PL!L{PB['C']['fhc']}"], ["#,##0", "#,##0", "#,##0"], "")
    row("yld_33", "FY2033 客戶資金收益率（情境 A／B／C）", [f"=Thesis!L{TB['A']['yld']}", f"=Thesis!L{TB['B']['yld']}", f"=Thesis!L{TB['C']['yld']}"], ["0.00%", "0.00%", "0.00%"], "")
    row("m27", "模型 FY2028 調整後 EBIT 利益率（情境 B）／FY2027 指引", [f"=PL!G{PBB['ngopm']}", "=g_ngm27"], ["0.0%", "0.0%"], "FY2028 指引未公布（預計 2027-07）；模型以增量利益率延伸")
    r += 1
    sec("3. 反解：支持現價所需的主導變數（整本重算；快照）", ["項目", "數值", "說明"])
    kr = kreq or {}
    row("k_key", "主導變數：增量核心調整後 EBIT 利益率（基準＝FY2024–FY2026 斜率）", [kr.get("base", None)], ["0.0%"], "核心營收每增 1 美元的核心調整後 EBIT 增量；建置時整本重算快照")
    row("k_req", "反解值：使加權目標價＝現價所需的增量利益率", [kr.get("required", None)], ["0.0%"], "割線法，LibreOffice 整本重算；超過 100% 表示單靠此變數無解")
    row("k_m", "反解值對應的 FY2028 調整後 EBIT 利益率", [kr.get("margin27", None)], ["0.0%"], "對照：FY2027 指引約 27.6%")
    row("k_tp", "核對：反解值代入後的加權目標價（US$）", [kr.get("tp", None)], ["0.00"], "應≈現價")
    row("k_dn", "評等翻轉（放空／中立界線）：上檔空間觸及 −25% 所需的增量利益率", [kr.get("flip_m25", None)], ["0.0%"], "整本重算快照")
    row("k_up", "評等翻轉（中立→買進）：上檔空間觸及 +25% 所需的增量利益率", [kr.get("flip_p25", None)], ["0.0%"], "整本重算快照")
    r += 1
    sec("4. 資料日期核對（相對股價基準日；超過 2 個交易日標逾期）", ["項目", "資料日", "與股價基準日相差（交易日）", "狀態"])
    for key, lab, dn in [("d_rf", "無風險利率", "rf_date"), ("d_ps", "同業 P/S（主腿；最舊同業資料日）", "ps_peer_date"), ("d_cons", "賣方共識", "c_date"), ("d_px", "現價", "px_date")]:
        f_(RC, f"A{r}", lab)
        f_(RC, f"B{r}", f"={dn}", "yyyy-mm-dd")
        f_(RC, f"C{r}", f"=NETWORKDAYS(MIN(B{r},px_date),MAX(B{r},px_date))-1", "0")
        f_(RC, f"D{r}", f'=IF(C{r}>2,"逾期","未逾期")')
        A[key] = r
        r += 1
    f_(RC, f"A{r}", "β 只有 StockAnalysis 一個來源（2026-12-05 頁面；Yahoo 顯示「--」）；同業前瞻營收年增為 StockAnalysis 預估頁 2026-12-21 擷取值。")
    r += 2
    sec("5. 同業可比性（倍數分母期間、會計準則、租賃處理）", ["同業", "P/S（倍）", "會計準則／租賃處理", "備註"])
    _pd = f"價格日 {HI.PPD}"
    ps_rows = [("Paychex", "psp_payx", "美國 GAAP", _pd + "；中小企業薪資與 PEO；5 月底年度；含 Paycor"), ("Paycom", "psp_payc", "美國 GAAP", _pd + "；薪資與人資 SaaS；曆年"),
               ("Workday", "psp_wday", "美國 GAAP", _pd + "；大型企業人資與財務雲；1 月底年度"), ("Intuit", "psp_intu", "美國 GAAP", _pd + "；中小企業財務與薪資軟體；7 月底年度")]
    A["peer0"] = r
    for n, k, note, note2 in ps_rows:
        f_(RC, f"A{r}", n)
        f_(RC, f"B{r}", f"={k}", "0.00")
        f_(RC, f"C{r}", note)
        f_(RC, f"D{r}", note2 + "；分母為最新 TTM 營收（共用同業現價檔），GAAP 營收口徑")
        r += 1
    A["peer_end"] = r - 1
    row("pe_med", f"同業中位 P/S（{HI.PP_N} 家）", ["=ps_peer"], ["0.00"], "股權倍數：乘 ADP 目標時點 TTM 營收再除以基本股數")
    row("ps_med", f"同業中位 P/S（主腿；B＝現價日中位，C＝資料庫最近一季中位，僅 {HI.PP['db_last_quarter']['n_peers']} 家同業有該季）", ["=ps_peer", "=ps_peer_db"], ["0.00", "0.00"], f"{HI.PP_N} 家同業價格日 {HI.PPD}（逾期 {HI.PP['n_stale']} 家：{HI.PP_STALE}）；C 為 Sens 對照案")
    row("ps_rel", "ADP 現行 P/S 相對值（現價日）／模型相對倍數係數", ["=rel_ps_now", "=rel_mult"], ["0.00", "0.00"], "現行相對值高於近 18 季最高（1.03）；相對值上升主要因同業 P/S 中位由約 9 倍跌到 4.3 倍，ADP 自身 P/S 多在 5–6 倍（2026 年曾跌到 3.8–4.6 倍，跌幅遠小於同業）（見下兩列）")
    _pst = HI.RM["ps_stats"]
    row("ps_hist", f"ADP 對同業 P/S 相對值，近 {_pst['n']} 季（單看 P/S）：中位／最低／最高", [_pst["median"], _pst["min"], _pst["max"]], ["0.00", "0.00", "0.00"], f"{HI.RELJ}：ps_stats（Derived）")
    row("ps_own", "ADP 自身 P/S：係數對應值（同業中位 × 係數）／近 18 季最低／近 18 季中位", ["=ps_impl", "=adp_ps_min", "=adp_ps_med"], ["0.00", "0.00", "0.00"],
        f"{HI.RELJ}：ps_series 的 ADP 自身值（最低 {HI.ADP_PS['min_q']}，最高 {HI.ADP_PS['max']:.2f}）；係數對應的 P/S 低於自身 18 季最低時，Comparable 隱含 ADP 估值低於近 4.5 年任何一季")
    row("psg_fwd", "賣方共識版（Sens）：ADP 賣方共識 FY2027／FY2028 營收年增平均／同業中位前瞻年增／係數 rel_fwd", ["=AVERAGE(cg_27,cg_28)", "=rm_pg", "=rel_fwd"], ["0.0%", "0.0%", "0.00"],
        f"TTM 口徑（relmult_hist，主模型）：ADP {HI.GR['company_g']:.1%} 對同業 {HI.GR['peer_median_g']:.1%}（{HI.GR['quarter']}；Workday 與 Intuit 的 TTM 成長偏高）")
    r += 1
    sec("6. AI 淨效果（情境 A／B／C，FY2033E，US$M）", ["項目", "情境 A", "情境 B", "情境 C"])
    for k, lab, key, nf in [("ai_rev", "AI 增量：AI 計價營收", "aiRev", "#,##0.0"), ("ai_lcore", "AI 侵蝕：雇主服務核心營收損失（每客戶受薪人數變慢）", "lcore", "#,##0.0"),
                            ("ai_lpeo", "AI 侵蝕：PEO 營收損失（WSE 變慢）", "lpeo", "#,##0.0"), ("ai_lfhc", "AI 侵蝕：客戶資金利息損失（餘額變慢）", "lfhc", "#,##0.0"),
                            ("ai_loss", "AI 侵蝕合計", "loss", "#,##0.0"), ("ai_inc", "增量推論成本", "inc", "#,##0.0"), ("ai_net", "AI 淨效果", "net", "#,##0.0"),
                            ("ai_brk", "損益兩平每任務等效售價（US$）", "brk", "0.00"), ("ai_price", "模型每任務等效售價（US$）", "price", "0.00"),
                            ("ai_npc", "AI 淨效果占無侵蝕營收（不含代收付）比", "npc", "0.0%"), ("ai_share", "推論成本占營業成本", "share", "0.0%")]:
        f_(RC, f"A{r}", lab)
        for c, s in zip("BCD", SC):
            f_(RC, f"{c}{r}", f"=Thesis!L{TB[s][key]}", nf)
        A[k] = r
        r += 1
    r += 1
    sec("7. DCF 讀數：股票薪酬費用化（進加權目標價）與加回（只作對照）", ["項目", "費用化（基準）", "加回（對照）", "差額"])
    row("ab_ps", "DCF 每股價值，評價日（US$；情境加權）", [f"=Val!B{VR['ab_ps0']}-Val!B{VR['gap_sbc']}/(1+ke)^t_tgt", f"=Val!B{VR['ab_ps0']}", f"=C{r}-B{r}"], ["0.00", "0.00", "+0.00;-0.00"], "加回＝股票薪酬稅後現值（含終值）；股數不變")
    row("ab_tp", "DCF 目標價（US$；情境加權）", [f"=Val!B{VR['tpdcf']}", f"=Val!B{VR['ab_tp']}", f"=C{r}-B{r}"], ["0.00", "0.00", "+0.00;-0.00"], "加權目標價只用費用化讀數")
    row("ab_up", "相對現價", [f"=Val!B{VR['updcf']}", f"=Val!B{VR['ab_up']}", f"=C{r}-B{r}"], ["+0.0%;-0.0%", "+0.0%;-0.0%", "+0.0%;-0.0%"], "")
    f_(RC, f"A{r}", tf("DCF（股票薪酬加回）每股價值 ", (f"C{A['ab_ps']}", "0.00"), " 美元（評價日），目標價 ", (f"C{A['ab_tp']}", "0.00"), " 美元；費用化讀數為 ", (f"B{A['ab_ps']}", "0.00"), "、", (f"B{A['ab_tp']}", "0.00"), "。只作對照，不進加權目標價。"))
    A["ab_txt"] = r
    r += 2
    sec("8. 未找到清單", ["項目", "狀態", "出處"])
    import facts_adp as FH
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


def readme(wb, RD, build_id, VR, RVA, RCA, vw, SENS):
    TBB, PBB = TB["B"], PB["B"]
    f_(RD, "A1", tf(f"ADP（Automatic Data Processing）個股模型 {VERSION}｜build_id {build_id}｜資料截止日 ", ("data_date", "yyyy-mm-dd"), f"｜成品日 {BUILD_DATE}｜股價基準日 ", ("px_date", "yyyy-mm-dd"), "｜評價日 ", ("val_date", "yyyy-mm-dd"), "｜Tokenomics 快照 v22.5｜本版未做先驗"))
    f_(RD, "A2", tf(f"{VERSION} 要點：（1）市場輸入讀資料檔（來源見 In 頁與 Sources 頁）：現價 ", ("px", "0.00"), "（", ("px_date", "yyyy-mm-dd"), "）、rf ", ("rf", "0.00%"), "（美國財政部 2026-12-18）、同業中位 P/S ", ("ps_peer", "0.00"), f"（{HI.PPD}，{HI.PP_N} 家，逾期 {HI.PP['n_stale']} 家）、相對倍數係數 ", ("rel_mult", "0.00"), "（P/S 歷史讀數 ", ("rm_ps", "0.00"), " 與未來 12 個月 PSG 讀數 ", ("rm_psgn", "0.00"), " 的幾何平均）；DCF 目標價扣掉期間股利每股 ", ("div_int", "0.00"), "；（2）三條營收線分開推導：雇主服務核心（按受薪人數）、PEO（按 WSE）、客戶資金利息（餘額 × 收益率，收益率依情境再投資利率滾動）；（3）收支關卡含股利（FY2027–FY2031）。"))
    f_(RD, "A3", tf("命題：ADP 替企業處理薪資、扣繳與勞動法遵，流程受法規約束、客戶很少更換，所以營收穩定，但成長也慢：情境 B 營收年增由 FY2027 的 ", (f"PL!F{PBB['g']}", "0.0%"), " 降到 FY2033 的 ", (f"PL!L{PBB['g']}", "0.0%"), "，調整後 EBIT 利益率大致停在 ", (f"PL!L{PBB['ngopm']}", "0.0%"),
                    "。現價把 ADP 的 P/S 推到同業中位的 ", ("rel_ps_now", "0.00"), " 倍，高於歷史最高 ", ("rm_max", "0.00"), " 倍；我們認為這個成長速度撐不起新的溢價。AI 減少白領人數是假設，公司數據目前看不到，影響也小：FY2033 AI 淨效果 US$M ", (f"Thesis!L{TBB['net']}", "#,##0"),
                    "，占當年營收 ", (f"-Thesis!L{TBB['net']}/PL!L{PBB['rev']}", "0.0%"), "，不是評等的理由。"))
    f_(RD, "A4", tf("核心問題：每客戶受薪人數成長與降息下的客戶資金利息。情境 B 每客戶受薪人數年增 ", (f"Thesis!G{TBB['ppc']}", "0.0%"), "（基礎值 ", ("ppc0", "0.0%"), "）；FY2033 客戶資金利息 US$M ", (f"PL!L{PBB['fhc']}", "#,##0"),
                    "（FY2026 實績 ", ("h_fhc_26", "#,##0"), "）；情境 A／B／C 為 ", (f"PL!L{PB['A']['fhc']}", "#,##0"), "／", (f"PL!L{PB['B']['fhc']}", "#,##0"), "／", (f"PL!L{PB['C']['fhc']}", "#,##0"), "。"))
    f_(RD, "A5", tf("投資建議：", (f"Val!B{VR['rec']}", "@"), "——在『雇主服務核心依非人數成長與每客戶受薪人數、PEO 依 WSE、客戶資金利息依餘額與情境再投資利率、核心調整後 EBIT 依增量利益率延伸、股票薪酬費用化（不加回）』的基準假設下；加權目標價 US$",
                    (f"Val!B{VR['tp']}", "0.00"), "（DCF ", (f"Val!B{VR['tpdcf']}", "0.00"), "、Comparable ", (f"Val!B{VR['tpcomp']}", "0.00"), "），上檔空間 ", (f"Val!B{VR['up']}", "+0.0%;-0.0%"),
                    "（現價 US$", ("px", "0.00"), "，", ("px_date", "yyyy-mm-dd"), "）。"))
    f_(RD, "A6", tf("重點觀察 1：評等最依賴借用歷史折價的相對倍數係數 ", ("rel_mult", "0.00"), "（Derived），不是公司數據；係數要到 ", (f"rel_mult*(0.75*px-w_dcf*Val!B{VR['tpdcf']})/((1-w_dcf)*Val!B{VR['tpcomp']})", "0.00"), " 加權目標價才升到中立下緣，現價日實際為 ", (f"Val!B{VR['perel']}", "0.00"), "。P/S 一腿改用同業本益比時，加權目標價 US$", (f"Val!C{VR['x_pe']}", "0"), "、評等", (f"Val!D{VR['x_pe']}", "@"), "。"))
    f_(RD, "A7", tf("重點觀察 2：距評等界線 ", (f"Val!B{VR['bdist']}", "0.0"), " 個百分點（最近界線 ", (f"Val!C{VR['bdist']}", None), "）；", (f"Val!E{VR['bdist']}", "@"), "。"))
    f_(RD, "A8", tf("重點觀察 3：收支關卡（FY2027–FY2031 自由現金流減股利，情境 B）US$M ", (f"Val!B{VR['gatev']}", "#,##0"), "，", (f"IF(Val!B{VR['gatev']}<0,\"未通過\",\"通過\")", "@"),
                    "；DCF 終值占 EV（情境 B）", (f"Val!C{VR['tvsh2']}", "0%"), "；現價要成立，所需企業價值為情境 B 的 ", (f"RevDCF!B{RVA['evx']}", "0.00"), " 倍（RevDCF!B", str(RVA['evx']), "），換成 FY2029 起營收與營業利益等比例放大則為 ", (f"RevDCF!B{RVA['s1']}", "0.00"), " 倍（RevDCF!B", str(RVA['s1']), "）。"))
    f_(RD, "A9", tf("指引對照（Interested-party）：FY2027 營收模型 US$M ", (f"Recon!B{RCA['fy27rev']}", "#,##0"), " 對指引 ", (f"Recon!C{RCA['fy27rev']}", "#,##0"), "（", (f"Recon!D{RCA['fy27rev']}", "+0.0%;-0.0%"), "）；"
                    "調整後 EBIT 利益率模型 ", (f"Recon!B{RCA['fy27ngm']}", "0.0%"), " 對指引 ", (f"Recon!C{RCA['fy27ngm']}", "0.0%"), "；客戶資金利息模型 ", (f"Recon!B{RCA['fy27fhc']}", "#,##0"), " 對指引 ", (f"Recon!C{RCA['fy27fhc']}", "#,##0"), "（指引只在 Recon 對照，不進基準）。"))
    f_(RD, "A10", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", bold=True)
    for j, h in enumerate(["頁", "輸入（In 頁鍵）", "推導量", "因果方向"], 1):
        f_(RD, f"{L_(j)}11", h, bold=True)
    mp = [("Q2Q4E", "q_esx、q_peox、q_pass、q_bal、q_yld、q_mexp、q_cext、q_one、bb_s、dps_q2、dps_new", "Q2–Q4 FY2027 營收、調整後 EBIT、自由現金流、股利", "年增上升 → 營收上升"),
          ("Thesis", "gx_28／gx_33、emp_sh、ppc0、wc_sh、repl_A／B／C", "雇主服務核心營收（無侵蝕與含侵蝕路徑）", "AI 白領減少率上升 → 每客戶受薪人數成長下降 → 營收下降"),
          ("Thesis", "g_wse0、g_rpw、g_ppw", "PEO 營收（WSE × 每 WSE 營收）與代收付", "WSE 成長下降 → PEO 營收下降"),
          ("Thesis", "g_balx、roll、rr_A／B／C、cext_y", "客戶資金餘額、收益率、利息", "再投資利率下降 → 收益率下降 → 利息下降"),
          ("Thesis", "ai_rev_27、ai_g、price_0；tok_*、ctx_m、succ、mix_*、tkp_*、route、tk_pscale、link_pass、pd_tok、emb_pct、emb_g", "AI 計價營收、增量推論成本", "AI 營收上升 → 增量營收上升；token 價格上升 → 推論成本上升"),
          ("PL", "inc_m、ngc、sbc_pct、one_pct、peo_ish、int_y、kd_pre、tax", "核心調整後 EBIT、調整後 EBIT、EPS（GAAP 與調整後）", "增量利益率上升 → 調整後 EBIT 上升"),
          ("CF／Val", "dep_pct、cx_pct、nwc_k、div_g、bb_pct；rf、beta、erp、g_tv、ronic_sp、psp_*、pfg_*、rel_mult、w_dcf、cash_0、debt_0、股數", "FCFF、收支關卡、DCF、Comparable、加權目標價", "WACC 上升 → DCF 下降；同業 P/S 與係數上升 → Comparable 上升")]
    for i, rw in enumerate(mp):
        for j, v in enumerate(rw):
            f_(RD, f"{L_(j + 1)}{12 + i}", v)
    f_(RD, "A20", "版本要點", bold=True)
    f_(RD, "A21", "版本沿革：v0.2（2026-12-24）：DCF 目標價扣掉評價日到目標時點之間的股利每股 9.30 美元；相對倍數係數的成長比由過去四季改為未來 12 個月，並夾在 ADP 自身歷史區間；同業法每股改除以基本股數；ZenBusiness 改記為 2026-11-19 已完成；加列本益比與 EV／EBIT 對照、目標價隱含本益比、只用薪資同業與終值少再投資兩個敏感度案。v0.1.1（2026-12-23）：現金扣除受限現金 22.2（3,544.4 → 3,522.2）、債務計入附買回義務 198.3（5,015.2 → 5,213.5），單位百萬美元；7 列輸入補區間；預測不變。v0.1（2026-12-21）：新建（樣板 workday/，結構沿用 veeva/；市場輸入讀 2026-12-18 收盤檔與同業 P/S 檔）。數值皆為本版輸入的函數。")
    f_(RD, "A22", "官方分部：雇主服務（Employer Services）與 PEO 服務（10-K FY2026）；營收線＝雇主服務核心、客戶資金利息、PEO；分部與營收線的對帳核對列為 0（PL 頁各情境區塊、Hist 頁）。")
    f_(RD, "A23", "推論成本讀 Tokenomics v22.5 快照（data/tokenomics_snapshot_v22.5.json）；不自行估 token 價格；價格年降標「待 AI供應鏈 登錄」。")
    f_(RD, "A24", "研究包：data/facts_adp.csv、segments.json、README.md。")
    f_(RD, "A25", "模型狀態（README、Sens、HTML 三處 build_id 相同；Sens 頁比對輸入指紋）", bold=True)
    f_(RD, "A26", f'="build_id "&Sens!D{SENS["bid"]}&"；模型狀態 "&Sens!D{SENS["status"]}&"（Sens 與 Recon 反解為建置快照：只在 Excel 改 In 頁而未重跑 make_v01.sh 時顯示 STALE）"')
    f_(RD, "A28", "市場資料日期、失效條件與可證偽指標", bold=True)
    f_(RD, "A29", tf("市場資料日期：現價 ", ("px_date", "yyyy-mm-dd"), "（Yahoo Finance 日線收盤）；rf ", ("rf_date", "yyyy-mm-dd"), "（美國財政部）；同業 P/S 價格日 ", ("ps_peer_date", "yyyy-mm-dd"), "；賣方目標價 ", ("c_date", "yyyy-mm-dd"), "（只作對照）；公司指引 2026-10-28（Q1 FY2027）；逾期核對見 Recon 第 4 節。"))
    f_(RD, "A30", tf("合理性關卡診斷與終值自洽：", (f"Val!B{VR['san_diag']}", "@"), "；", (f"Val!B{VR['tc_flag']}", "@"), "。下一個事件：Q2 FY2027 財報預計 2027 年 1 月下旬。"))
    f_(RD, "A31", tf("承重 Assumed 1（AI 白領減少率 repl_A／B／C 0.3%／1%／2% × 白領比例 wc_sh 40%）。可證偽指標：美國每客戶受薪人數年增（公司 KPI；Q1 FY2027 2%）、PEO 平均 WSE 年增；模型 FY2028 每客戶受薪人數年增（情境 B）", (f"Thesis!G{TBB['ppc']}", "0.0%"), "。"))
    f_(RD, "A32", tf("承重 Assumed 2（客戶資金再投資利率 rr_A／B／C 5.0%／4.25%／3.25% 與重新定價比例 roll 30%）。可證偽指標：每季客戶資金平均收益率（Q1 FY2027 3.6%）、新買入殖利率；模型 FY2030 收益率（情境 B）", (f"Thesis!I{TBB['yld']}", "0.00%"), "。"))
    f_(RD, "A33", tf("承重 Assumed 3（增量核心調整後 EBIT 利益率 inc_m：基準＝FY2024–FY2026 斜率，低＝近四季持平、高 35%；反解值見 Recon 第 3 節）。可證偽指標：FY2028 調整後 EBIT 利益率指引；模型 FY2028 ", (f"PL!G{PBB['ngopm']}", "0.0%"), "，FY2033 ", (f"PL!L{PBB['ngopm']}", "0.0%"), "。"))
    f_(RD, "A34", '="失效條件（可觀察）：現在評等是"&Val!B'+str(VR['rec'])+'&"，會證明我們錯的是 FY2028 指引營收年增 6% 以上而且調整後 EBIT 利益率再擴張 70 個基點以上；美國每客戶受薪人數年增維持 2% 以上；同業 P/S 回升，或 ADP 對同業的 P/S 相對倍數連續幾季維持在 1 倍以上。"')
    f_(RD, "A36", "風險登錄", bold=True)
    for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"], 1):
        f_(RD, f"{L_(j)}37", h, bold=True)
    risks = [("AI 減少白領人數（按受薪人數計價）", "是（wc_sh、repl_A／B／C；情境 C）", "以減少率乘白領比例的年侵蝕，作用在每客戶受薪人數、WSE 與客戶資金餘額", "每客戶受薪人數年增、WSE 年增"),
             ("降息壓縮客戶資金利息", "是（rr_A／B／C、roll；情境 C）", "客戶資金利息近乎全額進利益；收益率依再投資利率逐年滾動", "客戶資金平均收益率、新買入殖利率"),
             ("中小企業薪資競爭（Paychex、Intuit、Gusto 等）與價格壓力", "部分（gx_28／gx_33 區間）", "以非人數成長的區間涵蓋", "雇主服務新簽約、留存率（FY2026 92.1%）"),
             ("PEO 健保成本與代收付波動", "部分（g_ppw、q_pass）", "代收付零毛利，影響營收不影響利益；健保理賠率上升會壓縮 PEO 利益（未建模）", "PEO 分部利益率"),
             ("併購（ZenBusiness，金額未揭露）", "部分（acq_cash 高案）", "2026-11-19 已完成；付出現金與營收貢獻未揭露", "Q2 FY2027 10-Q 併購附註"),
             ("相對倍數：ADP 現行 P/S 相對值高於歷史最高", "是（Comparable 用歷史相對倍數；Sens 有現行相對值案）", "現價隱含溢價維持", "同業 P/S、相對倍數")]
    for i, rw in enumerate(risks):
        for j, v in enumerate(rw):
            f_(RD, f"{L_(j + 1)}{38 + i}", v)
    f_(RD, "A44", "命題回覆", bold=True)
    f_(RD, "A45", tf("1. AI 為 ADP 帶來增量還是侵蝕：FY2033 情境 A／B／C 的 AI 淨效果 US$M ", (f"Thesis!L{TB['A']['net']}", "#,##0"), "／", (f"Thesis!L{TB['B']['net']}", "#,##0"), "／", (f"Thesis!L{TB['C']['net']}", "#,##0"),
                    "（AI 計價營收減人數侵蝕與增量推論成本）；人數侵蝕在情境 B 占 FY2033 營收 ", (f"Thesis!L{TB['B']['loss']}/Thesis!L{TB['B']['rev']}", "0.0%"), "。"))
    f_(RD, "A46", tf("2. 降息的影響：FY2033 客戶資金利息情境 A／B／C 為 US$M ", (f"PL!L{PB['A']['fhc']}", "#,##0"), "／", (f"PL!L{PB['B']['fhc']}", "#,##0"), "／", (f"PL!L{PB['C']['fhc']}", "#,##0"),
                    "；占調整後 EBIT（情境 B，FY2027）", (f"Recon!B{RCA['fhc_ebit']}", "0.0%"), "。"))
    f_(RD, "A47", tf("3. 現價隱含什麼：所需企業價值為情境 B 的 ", (f"RevDCF!B{RVA['evx']}", "0.00"), " 倍；換成 FY2029 起營收與營業利益等比例放大，須為情境 B 的 ", (f"RevDCF!B{RVA['s1']}", "0.00"), " 倍；或目標時點每股 TTM 營收的 P/S ", (f"RevDCF!B{RVA['spe']}", "0.00"), " 倍（模型採用 ", (f"RevDCF!C{RVA['spe']}", "0.00"), "）。"))
    f_(RD, "A49", "未做先驗：本版未套用任何先驗；公開 repo，內容只含公司與市場事實。")
    f_(RD, "A50", "不適用：算力 MW、Tokenomics 自用 AI 讀法 2、Wattonomics（ADP 不自建大型算力，大型語言模型由第三方提供）。")
    f_(RD, "A51", "不適用：三層協調（Coord 頁、C0、兩讀數）：非 Siliconomics 覆蓋。")
    f_(RD, "A52", "未做：PEO 分部利益率單獨建模（健保理賠率）；現金稅率橋；事件型尾端 Sens；客戶資金投資組合逐年到期表（未揭露）；AI 計價營收（未揭露）。")
    f_(RD, "A53", "後續待辦：Q2 FY2027 財報（2027-01 下旬）滾入；ZenBusiness（2026-11-19 已完成）付出現金揭露後更新 acq_cash；FY2028 指引（2027-07）校準 inc_m 與 rr_*。")
    f_(RD, "A54", "決策紀錄與整合待辦：見 README.md。")
    f_(RD, "A55", "本次產業的單位經濟原型：按受薪人數計價（PEPM）＋客戶資金利息；單位＝每客戶受薪人數、PEO 共同雇用員工（WSE）、客戶資金平均餘額 × 收益率；詳見 README.md。")
    f_(RD, "A56", tf("按人數計價的侵蝕、客戶資金利息的利率風險與 AI 計價並存；加權目標價 US$", (f"Val!B{VR['tp']}", "0.00"), "，現價 US$", ("px", "0.00"), "，評等", (f"Val!B{VR['rec']}", "@"), "。"))
    f_(RD, "A57", tf("相對倍數與口徑：係數 ", ("rel_mult", "0.00"), "（P/S 歷史讀數 ", ("rm_ps", "0.00"), " 與未來 12 個月 PSG 讀數 ", ("rm_psgn", "0.00"), " 的幾何平均，成長比兩邊同為未來 12 個月）；對應 ADP P/S ", ("ps_impl", "0.00"), " 倍，ADP 自身近 18 季最低 ", ("adp_ps_min", "0.00"), "、中位 ", ("adp_ps_med", "0.00"), "。相對值上升主要因同業 P/S 中位由約 9 倍跌到 4.3 倍，ADP 自身 P/S 多在 5–6 倍（2026 年曾跌到 3.8–4.6 倍，跌幅遠小於同業）。改用過去四季成長比的係數為 ", ("SQRT(rm_ps*rm_psg)", "0.00"), "、改用賣方共識為 ", ("rel_fwd", "0.00"), "，都列為 Sens 案。"))
    f_(RD, "A58", tf("股票薪酬加回對照：DCF（加回）每股價值 US$", (f"Val!B{VR['ab_ps0']}", "0.00"), "（評價日）、目標價 US$", (f"Val!B{VR['ab_tp']}", "0.00"), "，相對現價 ", (f"Val!B{VR['ab_up']}", "+0.0%;-0.0%"), "；只作對照，不進加權目標價。"))
    RD.column_dimensions["A"].width = 120


def sens_sheet(wb, S, sens, build_id, inhash):
    f_(S, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算後的加權目標價（Val 頁）與 DCF、Comparable 單法目標價；由 敏感度程式 產生。")
    f_(S, "A2", "相對基準＝案例目標價 ÷ 基準加權目標價 − 1。token 價格高案只動成本一邊（上界）；另列價格與成本聯動案與路由案（工作單 G2.2）。情境專屬列（業務代表減少率、Salesforce 流失、AI 採用率）以 A／B／C 三情境並列為其區間，另列三情境同動的加倍／歸零案。")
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
    return {"bid": bid, "status": st, "t0": t0, "first": 4, "last": 3 + len(cases)}




def sources(SR):
    f_(SR, "A1", "Sources — 來源（編號、文件、日期、網址、標記、用途）；逐列出處見 data/facts_adp.csv", bold=True)
    for j, h in enumerate(["編號", "文件", "日期", "網址", "標記", "用途"], 1):
        f_(SR, f"{L_(j)}3", h, bold=True, fill=HDR)
    import facts_adp as FH
    use = {"K26": "FY2024–FY2026 財報、分部、KPI、競爭", "K25": "FY2025 財報", "Q1Q": "10-Q：股數、選擇權、RSU、債務、客戶資金、回購", "Q1PR": "Q1 FY2027 財報、FY2027 指引",
           "Q4PR": "Q4／FY2026 財報、KPI、利率敏感度", "Q4PR25": "FY2025 財報", "ZEN": "ZenBusiness 收購", "DIVPR": "股利調升", "SAS": "β", "SAF": "賣方目標價與共識（對照）",
           "SAFP": "同業前瞻營收年增（PSG 分母）", "UST": "無風險利率", "RELJ": "相對倍數係數", "PSJ": "同業 P/S", "TKS": "每任務 token、token 市場價、成功率（Analogy）"}
    for i, (k, (url, doc)) in enumerate(FH.SRC.items()):
        tag = "Verified" if k in ("K26", "K25", "Q1Q", "Q1PR", "Q4PR", "Q4PR25", "ZEN", "DIVPR", "UST") else "Derived" if k in ("RELJ", "PSJ", "TKS") else "Interested-party"
        for j, v in enumerate([f"S{i + 1:02d}", doc, "", url, tag, use.get(k, "")]):
            f_(SR, f"{L_(j + 1)}{4 + i}", v)
    n = 4 + len(FH.SRC)
    for j_, v_ in enumerate([f"S{len(FH.SRC) + 1:02d}", f"現價：{HI.CLOSES}（ADP）", HI.PXC["date"], "Yahoo Finance 日線收盤（未還原股利）", "Verified", "現價（In 頁 px）"]):
        f_(SR, f"{L_(j_ + 1)}{n}", v_)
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
