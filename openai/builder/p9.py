"""OpenAI v0.6.7：Revenue 第九節「對照與差距（續第六節）」R53–R61（2026 Q3 實績與 11 月底年化營收；工作單 20261212 W3）。

只列示、不被任何計算頁引用（Checks 除外）。欄位：E＝基準、F＝低、G＝高（本節自帶表頭；上方年度表頭不適用）。
低＝各輸入取低端（Q3 低、年化低、12 月月增低），高＝各取高端；Q1、Q2、11 月月增用單值。
公式不含常數：月數取 Inputs（每年月數，定義常數）；`1＋` 為恆等式。
位置：作為新的一節接在第八節之後（既有第七、八節的列位不動；第六節之後插入會使 R46–R52 位移，違反既有計算頁逐格不變）。
"""
from __future__ import annotations

from common import F_BOLD, F_CALC, F_NOTE, FILL_SEC, header, put


def build_p9(wb, R, S, I, inp_row, src_row, P2, P3, nm):
    V = P3["V"]
    ws = V.ws
    gr, ent, mg = V.rows["gross"], V.rows["entshare"], V.rows["mgmt"]
    months = I("每年月數")
    q1, q2 = S("營收：2026 Q1"), S("營收：2026 Q2")
    q3, ann, mom = S("營收：2026 Q3"), S("年化營收（run-rate）：2026 年 11 月底"), S("總營收月增率：2026-11 對 2026-10")
    ent_q3 = S("企業端占營收：2026 Q3")
    g12 = I("2026-12 月營收月增率（對 2026-11）")
    g12r = inp_row(g12)
    sr = lambda m, col: f"SRC_OAI!${col}${src_row(m)}"  # noqa: E731
    lo = lambda m: sr(m, "D")  # noqa: E731
    hi = lambda m: sr(m, "E")  # noqa: E731
    ann_m, q3_m = "年化營收（run-rate）：2026 年 11 月底", "營收：2026 Q3"

    V.r += 1
    V.section("九、對照與差距（續第六節；v0.6.7）：2026 Q3 實績與 2026-11 月底年化營收（只對照，不回饋基準；基準／低／高見 E／F／G 欄，上方年度表頭不適用）")
    hdr = V.r
    header(ws, hdr, ["編號", "項目", "單位", "", "基準", "低", "高"])
    V.r += 1
    # 先預留列號（公式互相引用）
    base = V.r
    rw = {k: base + i for i, k in enumerate(("m11", "m10", "m12", "q4", "fy26", "gap_model", "gap_mgmt", "gap_ent", "mult27"))}
    note_lo_hi = "低＝各輸入取低端（Q3 9.9、年化 49、12 月月增 0）；高＝各取高端（10.05、51、0.06）；Q1、Q2、11 月月增用單值"
    V.add("2026-11 月營收＝11 月底年化營收 ÷ 12", "$B/月",
          [None, f"={ann}/{months}", f"={lo(ann_m)}/{months}", f"={hi(ann_m)}/{months}", None, None], None,
          "SRC『年化營收（run-rate）：2026 年 11 月底』÷ 每年月數（Inputs 定義常數）", key="m11", name="REV_Act_M11", name_col="E")
    V.add("2026-10 月營收＝11 月 ÷（1＋11 月月增）", "$B/月",
          [None] + [f"={c}{rw['m11']}/(1+{mom})" for c in "EFG"] + [None, None], None, "11 月月增＝SRC『總營收月增率：2026-11 對 2026-10』（單值）", key="m10")
    V.add("2026-12 月營收＝11 月 ×（1＋12 月月增假設）", "$B/月",
          [None, f"=E{rw['m11']}*(1+{g12})", f"=F{rw['m11']}*(1+Inputs!$F${g12r})", f"=G{rw['m11']}*(1+Inputs!$G${g12r})", None, None], None,
          "12 月月增假設＝Inputs（基準 0.03／低 0／高 0.06；Assumed）", key="m12")
    V.add("2026 Q4 營收推估", "$B", [None] + [f"={c}{rw['m10']}+{c}{rw['m11']}+{c}{rw['m12']}" for c in "EFG"] + [None, None], None,
          "10、11、12 月合計", key="q4", name="REV_Act_Q4Est", name_col="E")
    V.add("FY2026 實績推估＝Q1＋Q2＋Q3＋Q4 推估", "$B",
          [None, f"={q1}+{q2}+{q3}+E{rw['q4']}", f"={q1}+{q2}+{lo(q3_m)}+F{rw['q4']}", f"={q1}+{q2}+{hi(q3_m)}+G{rw['q4']}", None, None], None,
          note_lo_hi + "；R41（舊獨立推估）改以本列為準", key="fy26", name="REV_Act_FY2026", name_col="E")
    V.add("模型總額 − FY2026 實績推估", "$B", [None, f"=E{gr}-E{rw['fy26']}", None, None, None, None], None,
          "模型 R27（2026）− R57；負值＝模型低於實績推估。只對照，不改基準", key="gap_model", name="REV_Act_GapModel", name_col="E")
    V.add("管理層目標 − FY2026 實績推估", "$B", [None, f"=E{mg}-E{rw['fy26']}", None, None, None, None], None,
          "R44（SRC 管理層目標 2026）− R57；正值＝目標高於實績推估", key="gap_mgmt", name="REV_Act_GapMgmt", name_col="E")
    V.add("企業端占比：模型 FY2026 − 揭露 2026 Q3", "比例", [None, f"=E{ent}-{ent_q3}", None, None, None, None], None,
          "R33（2026）− SRC『企業端占營收：2026 Q3』；口徑為全年對單季，只作組成對照；重校留待 Q4 實績後（待 Project 判斷）",
          key="gap_ent", name="REV_Act_GapEntShare", name_col="E")
    V.add("FY2027 模型總額 ÷ 2026-11 月底年化營收", "倍", [None, f"=F{gr}/{ann}", None, None, None, None], None,
          "R27（2027）÷ SRC 年化營收 11 月底；年化持平一年約 1.00，每月 +3% 持續一年約 1.22（對照用，不是預測）", key="mult27", name="REV_Act_FY27Mult", name_col="E")
    nm(wb, "REV_Act_FY2026_Lo", f"Revenue!$F${rw['fy26']}")      # 供 HTML 第③節引用（只讀）
    nm(wb, "REV_Act_FY2026_Hi", f"Revenue!$G${rw['fy26']}")
    assert [V.rows[k] for k in ("m11", "m10", "m12", "q4", "fy26", "gap_model", "gap_mgmt", "gap_ent", "mult27")] == [rw[k] for k in rw], "預留列號與實際列號不一致"
    return dict(rows={k: V.rows[k] for k in rw}, hdr=hdr, codes=[m[0] for m in V.meta[-9:]])


def p9_checks(P9):
    """v0.6.7 新增的檢查（編號取 registry 下一號）。"""
    r = P9["rows"]
    return [
        ("v0.6.7：FY2026 實績推估（R57）低 ≤ 基準 ≤ 高 的違反數", f"=(Revenue!$F${r['fy26']}>Revenue!$E${r['fy26']})+(Revenue!$E${r['fy26']}>Revenue!$G${r['fy26']})", 0, "eq",
         "R57 的低／基準／高欄順序"),
        ("v0.6.7：|模型總額 − FY2026 實績推估| ÷ 實績推估（R58 ÷ R57）", f"=ABS(Revenue!$E${r['gap_model']})/Revenue!$E${r['fy26']}", 0.05, "lewarn",
         "超過 5%（期望欄為上限）即 WARN：模型 FY2026 與實績推估偏離；WARN 不計入 CHK_Errors"),
    ]
