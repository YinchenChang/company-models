#!/usr/bin/env python3
"""Val 敏感度表（龍捲風；工作單 20261111 F9）：一次改一個 Inputs → LibreOffice 重算整本活頁簿 → 讀加權目標價 VAL_TP_W → 寫 data/val_sens.yaml。

情境 A／C 的營運快照（data/val_scenarios.yaml）在各案中不變：F9 各案皆為估值層參數（折現率、延伸期、股數、淨現金、倍數調整）
或只影響現金與股數的發行條件，不改營運現金流；所以各案的 A／B／C 三情境 DCF 都是活公式重算的結果。
v0.3.0 起另有 FULL 案例（營收、成本類假設）：三個情境都重算後再合成，因為這類假設會同時改變 A、C。
單邊案例（開關）：低值欄＝替代讀法、高值欄＝基準（標「基準」）。
用法：python3 tools/val_sens.py model/<現行>.xlsx
"""
from __future__ import annotations

import datetime as dt
import os
import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import openpyxl
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from val_recalc import ROOT, full_target, read_names, run_many  # noqa: E402
from val_snapshots import SCN  # noqa: E402

# key、案例名稱、低值設定、高值設定（None＝基準）、標籤
CASES = [
    ("wacc", "WACC ±1pt", {"val_wacc_adj": 0.01}, {"val_wacc_adj": -0.01}, "WACC＋1pt", "WACC−1pt"),
    ("g", "永續成長率 g 2%／4%（RONIC＝WACC 時終值與 g 無關，兩欄同基準）", {"val_g": 0.02}, {"val_g": 0.04}, "g 2%", "g 4%"),
    ("beta", "β 1.6／1.0", {"val_beta_override": 1.6}, {"val_beta_override": 1.0}, "β 1.6", "β 1.0"),
    ("erp", "ERP 6%／4%", {"val_erp": 0.06}, {"val_erp": 0.04}, "ERP 6%", "ERP 4%"),
    ("ronic", "RONIC＝WACC＋5pt", None, {"val_ronic_add": 0.05}, "基準（RONIC＝WACC）", "RONIC＝WACC＋5pt"),
    ("extg", "延伸期 2033 營收年增 5%／15%", {"ext_g33": 0.05}, {"ext_g33": 0.15}, "ext_g33 5%", "ext_g33 15%"),
    ("extm", "延伸期 EBIT 利益率加碼 +5pt／+10pt（至 2033）", {"ext_m_add": 0.05}, {"ext_m_add": 0.10}, "+5pt", "+10pt"),
    ("pbi", "首次公益發行 846.84M 股不計", None, {"val_pbi_switch": 0}, "基準（計入）", "不計"),
    ("vmo", "捐贈配對已歸屬義務 553.44M 股不計", None, {"val_vmo_switch": 0}, "基準（計入）", "不計"),
    ("roll", "Amazon 滾存可轉換票據 1,547.68M 股不計（v0.2.4 以前口徑）", None, {"val_roll_switch": 0}, "基準（計入）", "不計"),
    ("nol", "2026Q4 以前 NOL 視為無限（明確期不繳稅）", None, {"val_nol_inf_switch": 1}, "基準", "NOL 無限"),
    ("wc", "營運資金 ±5% 營收增量", {"val_wc_rate": 0.05}, {"val_wc_rate": -0.05}, "＋5%（投入）", "−5%（釋出）"),
    ("comp", "Comparable 不調整（倍數不乘 FCF 利益率比例）", None, {"val_comp_adj_switch": 0, "val_comp_method": 0}, "基準（調整）", "不調整"),
    ("oa", "超額配售不計（現金 −12.2、股數 −147M）", {"p_overallot_switch": 0}, None, "不計", "基準（計入）"),
    ("multc", "同業倍數改回 v0.3.0 算法（營收倍數中位數 × 調整係數）", None, {"val_comp_method": 0}, "基準（一致算法）", "v0.3.0 算法"),
    ("q4p", "2026Q4 EBIT 前九月代理改工作單字面（調整後營業損益 4.081）", {"val_q4_proxy_switch": 0}, None, "字面讀法", "基準（GAAP −1.260）"),
    ("sbcadd", "EBIT 照扣全部股權報酬（舊讀法：不加回 14.2 與既有獎酬攤銷）", {"val_sbc_addback_switch": 0}, None, "舊讀法", "基準（只扣未來新授）"),
    ("ntm", "NTM 營收舊讀法 0.25 × FY2026 ＋ 0.75 × FY2027", {"val_ntm_q4_switch": 0}, None, "舊讀法", "基準（2026Q4 實值＋0.75 × FY2027）"),
    ("q4avg", "2026Q4 營收：10 月取均值（(71＋81) ÷ 2 ÷ 4；情境 A／C 快照不變）", {"p_q4_avg_switch": 1}, None, "10 月均值", "基準（10-31 年化 81 ÷ 4）"),
]

OLD_REV = {"rev_est_switch": 0, "cost_scale_switch": 0}
OLD_SCN = {"A": {f"api_gn_{y}": "hi" for y in (2027, 2028, 2029, 2030)},
           "C": {**{f"api_gn_{y}": "lo" for y in (2027, 2028, 2029, 2030)}, "p_q4_rr_switch": 0}}


def _only(j):
    """RevEst：2027、2028 三個情境都只用方法 j（其後年度仍套方法一的年增率）。"""
    return lambda lab: {f"RevEst!{c}{lab['rev_' + s]}": f"={c}{lab[f'm{j}_' + s]}" for s in ("lo", "base", "hi") for c in "FG"}


def _grow(g29, g30):
    return lambda lab: {f"RevEst!{c}{lab['rev_' + s]}": f"={p}{lab['rev_' + s]}*{1 + g}" for s in ("lo", "base", "hi") for c, p, g in (("H", "G", g29), ("I", "H", g30))}


# v0.3.0：營收與成本類假設，三個情境都重算（full_target）。欄位：key、名稱、低值（overrides, 改寫格）、高值、標籤、情境 overrides（None＝現行）
FULL = [
    ("m1", "營收估計只用方法一（每月淨增）", None, ({}, _only(1)), "基準（三法中位數）", "只用方法一", None),
    ("m2", "營收估計只用方法二（客戶拆解）", ({}, _only(2)), None, "只用方法二", "基準（三法中位數）", None),
    ("m3", "營收估計只用方法三（歷史同類公司）", ({}, _only(3)), None, "只用方法三", "基準（三法中位數）", None),
    ("oldrev", "回到舊營收做法（成長率沿用 OpenAI 模型；成本不隨營收放大）", (OLD_REV, None), None, "舊做法", "基準", OLD_SCN),
    ("g2930", "2029、2030 年營收成長放慢為 20%、10%", ({}, _grow(0.20, 0.10)), None, "20%、10%", "基準（36%、26%）", None),
    ("floor", "算力成本占營收下限：三情境一律 58%／45%", ({"comp_floor": (0.58, 0.58, 0.58)}, None), ({"comp_floor": (0.45, 0.45, 0.45)}, None), "58%（Q3 實際）", "45%", None),
    ("ncr", "非算力費用占營收：低／高端", ({f"nc_ratio_{y}": "hi" for y in (2027, 2028, 2029, 2030)}, None),
     ({f"nc_ratio_{y}": "lo" for y in (2027, 2028, 2029, 2030)}, None), "費用率高端", "費用率低端", None),
    ("price", "API 牌價每年降 35%／25%（基準 15%）", ({"price_chg": "lo"}, None), ({"price_chg": -0.25}, None), "每年降 35%", "每年降 25%", None),
    ("fee", "雲端平台抽成率 30%（基準 16%）", ({"partner_fee_rate": "hi"}, None), None, "30%", "基準（16%）", None),
    ("spx", "SpaceX 合約改回每月 12.5 億美元（v0.3.1 讀法）", None, ({"s1f_spacex_fee_switch": 0}, None), "基準（S-1/A：每月 31 億）", "每月 12.5 億", None),
    ("spxgw", "SpaceX 合約每 GW 年付款 50／18.1（十億美元；只影響換算電力）", ({"spacex_gw_price": "hi"}, None), ({"spacex_gw_price": "lo"}, None), "50", "18.1", None),
]


def revest_rows(path):
    ws = openpyxl.load_workbook(path, read_only=True)["RevEst"]
    zh = {"lo": "低", "base": "基準", "hi": "高"}
    head = {"m1": "方法一 每月淨增", "m2": "方法二 客戶拆解合計", "m3": "方法三 歷史同類公司", "rev": "營收總額估計"}
    lab = {r[1].value: r[1].row for r in ws.iter_rows(min_row=7, max_col=2) if r[1].value}
    return {f"{k}_{s}": lab[f"{h}（{z}）"] for k, h in head.items() for s, z in zh.items()}


def reader(path):
    v, _ = read_names(path, ["VAL_TP_W", "VAL_Up_W", "VAL_Rating"])
    return v


def _full(a):
    model, tag, ov, scn, names, cells = a
    return tag, full_target(model, ov, scn, names, tag, cells)


def main():
    model = Path(sys.argv[1]).resolve()
    jobs = {"base": {}}
    for k, _, lo, hi, *_ in CASES:
        if lo:
            jobs[f"{k}_lo"] = lo
        if hi:
            jobs[f"{k}_hi"] = hi
    res = run_many(model, jobs, reader, workers=int(os.environ.get("VAL_WORKERS", "4")))
    base = res["base"]["VAL_TP_W"]
    cases = []
    lab, names = revest_rows(model), ["VAL_TP_W", "VAL_Up_W", "VAL_Rating"]
    todo = [(k, side, spec, scn) for k, _n, lo, hi, _l, _h, scn in FULL for side, spec in (("lo", lo), ("hi", hi)) if spec]
    todo.append(("self", "lo", ({}, None), None))         # 自我核對：不改任何假設時要等於基準
    args = [(model, f"{k}_{side}", ov, scn or {s: SCN[s]["ov"] for s in "AC"}, names, cells(lab) if cells else None) for k, side, (ov, cells), scn in todo]
    with ProcessPoolExecutor(int(os.environ.get("VAL_WORKERS", "4"))) as ex:
        full = dict(ex.map(_full, args))
    if abs(full["self_lo"]["VAL_TP_W"] - base) > 1e-6:
        sys.exit(f"三情境重算與基準不符：{full['self_lo']['VAL_TP_W']} ≠ {base}（情境快照過期，先跑 tools/val_snapshots.py）")
    res.update(full)
    for k, name, lo, hi, ll, hl, _scn in FULL:
        lo_r = res[f"{k}_lo"] if lo else res["base"]
        hi_r = res[f"{k}_hi"] if hi else res["base"]
        cases.append(dict(key=k, name=name, tp_lo=float(lo_r["VAL_TP_W"]), tp_hi=float(hi_r["VAL_TP_W"]), lo_label=ll, hi_label=hl, rating_lo=lo_r["VAL_Rating"], rating_hi=hi_r["VAL_Rating"],
                          up_lo=float(lo_r["VAL_Up_W"]), up_hi=float(hi_r["VAL_Up_W"]), three_scenarios=True))
    for k, name, lo, hi, ll, hl in CASES:
        lo_r = res[f"{k}_lo"] if lo else res["base"]
        hi_r = res[f"{k}_hi"] if hi else res["base"]
        cases.append(dict(key=k, name=name, tp_lo=float(lo_r["VAL_TP_W"]), tp_hi=float(hi_r["VAL_TP_W"]), lo_label=ll, hi_label=hl,
                          rating_lo=lo_r["VAL_Rating"], rating_hi=hi_r["VAL_Rating"], up_lo=float(lo_r["VAL_Up_W"]), up_hi=float(hi_r["VAL_Up_W"]),
                          overrides_lo={a: b for a, b in (lo or {}).items()}, overrides_hi={a: b for a, b in (hi or {}).items()}))
    out = dict(note="tools/val_sens.py 產生；LibreOffice 重算整本活頁簿後的 VAL_TP_W；勿手改", model=model.name, date=dt.date.today().isoformat(),
               base_tp=float(base), base_rating=res["base"]["VAL_Rating"], cases=cases,
               gap=["EV／NTM 毛利（毛利＝營收淨額 − 算力）：同業毛利率或 EV／毛利倍數未提供（工作單 F6 只給 EV／遠期營收與 FCF 利益率）→ 資料缺口，未計算"])
    (ROOT / "data" / "val_sens.yaml").write_text(yaml.safe_dump(out, allow_unicode=True, sort_keys=False, width=200), encoding="utf-8")
    print("base", round(base, 3), res["base"]["VAL_Rating"])
    for cs in cases:
        print(f"{cs['name']}: {cs['tp_lo']:.2f}（{cs['rating_lo']}） / {cs['tp_hi']:.2f}（{cs['rating_hi']}）")


if __name__ == "__main__":
    main()
