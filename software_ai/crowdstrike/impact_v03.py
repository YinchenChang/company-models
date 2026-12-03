#!/usr/bin/env python3
"""CrowdStrike v0.3 影響拆解（工作單 G14 第 3 節）：每一步整本重算（LibreOffice），結果存 data/impact_v03.json，
由 build_crowdstrike.py 寫進成品 Recon 頁（44 列起）與 README 頁文字。

步驟（每步在前一步之上累加）：
  S0  前一版成品 v0.2.3（直接讀 dist/_待刪除/ 內 git 原始舊版的快取值；舊現價 2026-11-13）
  S1  ＋方法變更：股票薪酬口徑統一為現金流量表口徑（終值折現慣例量測後不需修改），其餘輸入（含期間資料）回到前一版值
  S2  ＋相對倍數 v2：本公司 geo_base 與前一版相同，不適用
  S3  ＋rf、同業 P/S、現價換到 2026-12-02（美元計價，匯率不適用）
  S4  ＋財報實績滾入 Q3 FY2027＝新版 v0.3
另列 S4 的三個對照（只改 gmsub_ng、cx_27 兩項「以最近實績為起點」的更新，量測它們各占多少）。

用法：python3 impact_v03.py   （環境變數 LO_PROFILE、TMPDIR 同 build_crowdstrike.py；先於最後一次建置執行）
S1 的還原值全部讀自前一版成品的 In 與 Q 頁，不在本檔寫死舊數字；唯一例外是 FY2026 上半年現金流量表 SBC 527.292
（Form 10-Q 截至 2026-07-31 前一年同期欄；用來把前一版期間的近四季 SBC 換算成現金流量表口徑）。
"""
import importlib.util
import json
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("build_crowdstrike", os.path.join(HERE, "build_crowdstrike.py"))
B = importlib.util.module_from_spec(spec)
spec.loader.exec_module(B)

OLD = os.path.join(HERE, "dist", "_待刪除", "20261202_CrowdStrike個股模型_v0.2.3.xlsx")
H1_FY26_SBC_CFS = 527.292       # 10-Q 截至 2026-07-31，現金流量表 SBC，六個月（2025-02-01～2025-07-31）
SCR = os.path.join(B.SCR, "impact")
os.makedirs(SCR, exist_ok=True)

wb = openpyxl.load_workbook(OLD, data_only=True)
inold = {}
for r in range(1, wb["In"].max_row + 1):
    k = wb["In"].cell(r, 1).value
    if k:
        inold[k] = wb["In"].cell(r, 5).value
V0 = wb["Val"]
S0 = {"dcf": V0["B6"].value, "cmp": V0["B7"].value, "tp": V0["B8"].value, "upside": V0["B11"].value, "rating": V0["B14"].value, "px": V0["B9"].value}

# 前一版 Q 頁四季（列 5,6,7,9..16 對應 QDATA 順序）
qrows = [5, 6, 7, 9, 10, 11, 12, 13, 14, 15, 16]
oldQ = []
for q_i, (lab, vals, tag, src, inc) in enumerate(B.QDATA):
    rr = qrows[q_i]
    olab = wb["Q"].cell(rr, 1).value
    assert olab == lab, (olab, lab)
    oldQ.append((lab, [wb["Q"].cell(rr, c).value for c in range(2, 6)], tag, src, inc))
oldQT = [wb["Q"].cell(3, c).value for c in range(2, 6)]
ttm_rev = wb["Q"]["M7"].value
ttm_tax = wb["Q"]["M12"].value
sbc_cfs_ttm = inold["h_sbc26"] if "h_sbc26" in inold else None
# FY2026 全年現金流量表 SBC 讀 Hist 頁
hist = wb["Hist"]
sbc26 = [hist.cell(r, 6).value for r in range(1, hist.max_row + 1) if hist.cell(r, 2).value == "sbc"][0]
sbc_cfs_ttm_old = sbc26 - H1_FY26_SBC_CFS + inold["h1_sbc"]
legacy = {k: inold[k] for k in ("data_date", "px_date", "px", "val_date", "sh_dil", "sh_out", "cash_0", "debt_0", "rf", "gmsub_ng", "cx_27",
                                "ps_panw", "ps_ftnt", "ps_zs", "ps_okta", "ps_s", "ps_chkp")}
legacy["ytd_fcf_co"] = inold["h1_fcf_co"]
legacy["ytd_sbc"] = inold["h1_sbc"]
legacy["sbc_27"] = sbc_cfs_ttm_old / ttm_rev
legacy["ptx_pct"] = (ttm_tax - sbc_cfs_ttm_old) / ttm_rev
legacy["ps_med"] = None   # 公式，不覆寫
legacy.pop("ps_med")
new_in = {it[0]: it for it in B.INP if it[0] != B.SEC}
market = {k: new_in[k][4] for k in ("px_date", "px", "rf", "ps_panw", "ps_ftnt", "ps_zs", "ps_okta", "ps_s", "ps_chkp")}


def run(tag, ov=None, qdata=None, qtr=None):
    p, _bid, *_ = B.build(ov=ov or {}, out=os.path.join(SCR, f"{tag}.xlsx"), qdata=qdata, qtr=qtr)
    return p


plans = [("S1", dict(legacy), oldQ, oldQT),
         ("S1z", {**legacy, "sbc_conv": 0}, oldQ, oldQT),
         ("S3", {**legacy, **market}, oldQ, oldQT),
         ("S4", {}, None, None),
         ("S4a", {"cx_27": inold["cx_27"]}, None, None),
         ("S4b", {"gmsub_ng": inold["gmsub_ng"]}, None, None),
         ("S4c", {"cx_27": inold["cx_27"], "gmsub_ng": inold["gmsub_ng"]}, None, None)]
files = [run(t, ov, qd, qt) for t, ov, qd, qt in plans]
outs = B.recalc(files, os.path.join(SCR, "rc"))
res = {}
for (t, *_), o in zip(plans, outs):
    w = openpyxl.load_workbook(o, data_only=True)["Val"]
    res[t] = {"dcf": w["B6"].value, "cmp": w["B7"].value, "tp": w["B8"].value, "upside": w["B11"].value, "rating": w["B14"].value}
# 結構等價檢查：新結構＋前一版輸入＋sbc_conv＝0 必須與前一版 Sens「sbc_conv 低」案逐一相同（口徑拆列不改明確期總額、不收斂時延伸期也不受口徑影響）
sw = wb["Sens"]
eq = None
for r in range(4, sw.max_row + 1):
    if sw.cell(r, 6).value == "sbc_conv" and sw.cell(r, 3).value == "低":
        eq = {"old_tp": sw.cell(r, 4).value, "old_dcf": sw.cell(r, 8).value, "new_tp": res["S1z"]["tp"], "new_dcf": res["S1z"]["dcf"]}
print("結構等價檢查（sbc_conv＝0）：", eq)
px_old = S0["px"]
steps = [
    {"label": "前一版成品 v0.2.3（現價 2026-11-13；rf、同業 P/S 為 2026-11-13 前後值）", **S0},
    {"label": "＋方法變更：股票薪酬口徑統一為現金流量表口徑（終值折現慣例量測後不需修改）；其餘輸入、期間資料回到前一版值", **res["S1"]},
    {"label": "＋相對倍數 v2（本公司 geo_base 與前一版相同 1.7082，不適用）", "na": True},
    {"label": "＋rf、同業 P/S、現價與匯率換到 2026-12-02（匯率不適用，美元計價）", **res["S3"]},
    {"label": "＋財報實績滾入 Q3 FY2027＝新版 v0.3", **res["S4"]},
]
sub = [
    {"label": "對照（新版，但 cx_27 取前一版值 %.1f%%）：量測 cx_27 隨最近實績更新的影響" % (inold["cx_27"] * 100), **res["S4a"]},
    {"label": "對照（新版，但 gmsub_ng 取前一版值 %.1f%%）：量測 gmsub_ng 隨最近實績更新的影響" % (inold["gmsub_ng"] * 100), **res["S4b"]},
    {"label": "對照（新版，但 cx_27 與 gmsub_ng 都取前一版值）：滾入只含 Q 頁推導、期間與資產負債表更新", **res["S4c"]},
]
out = {"generated": "2026-12-03", "old": {"px": px_old, "rf": inold["rf"], "ps_med": wb["In"].cell([r for r in range(1, wb["In"].max_row + 1) if wb["In"].cell(r, 1).value == "ps_med"][0], 5).value,
                                         "sbc_27": inold["sbc_27"], "legacy_sbc_cfs_ttm": sbc_cfs_ttm_old, "legacy_sbc_27_cfs": legacy["sbc_27"], "legacy_ptx_pct": legacy["ptx_pct"]},
       "steps": steps, "sub": sub, "equiv_check": eq}
json.dump(out, open(os.path.join(B.DATA, "impact_v03.json"), "w"), ensure_ascii=False, indent=1)
for st in steps + sub:
    print(st["label"][:60], {k: (round(v, 4) if isinstance(v, float) else v) for k, v in st.items() if k not in ("label",)})
