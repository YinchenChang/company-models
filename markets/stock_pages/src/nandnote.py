"""鎧俠、SanDisk、美光閱讀頁共用（2026-12-25）：「兩種估值方法一不一致、價格落在保守情境時」表卡。數字全部讀模型活頁簿並登錄。"""
from hwfam import *


def lines(m, tpC, how, rows=(), note=""):
    """回傳 (表卡 HTML, 各列)。tpC＝三情境權重全給保守情境的加權目標價。"""
    raw = m.calc("表2b", "不做歷史倍數調整的加權目標價", m.w_dcf * m.tp_dcf + (1 - m.w_dcf) * m.tp_craw, "權重 × 現金流折現 ＋（1 − 權重）× 未調整同業比較")
    L = [("模型：兩法各半", m.tp), ("只看現金流折現", m.tp_dcf), ("只看同業比較", m.tp_cadj)] + ([] if m.noadj else [("同業比較不做歷史倍數調整，兩法各半", raw)]) + [("價格落在保守情境（三情境權重全給保守）", tpC)] + list(rows)
    out = []
    for nm, v in L:
        u = m.calc("表2b", nm + "：對現價", v / m.px - 1, f"目標價 ÷ {m.px_cell} − 1")
        out.append((nm, v, u, rating(u)))
    d, c = out[1], out[2]; k = next(x for x in out if x[0].startswith("價格落在保守"))
    lead = (("一致" if d[3] == c[3] else "方向一致、幅度不同" if d[2] * c[2] > 0 and "中立" not in (d[3], c[3]) else "不一致") + f"：只看現金流折現是<b>{d[3]}</b>（{spct(d[2], 1)}），只看同業比較是<b>{c[3]}</b>（{spct(c[2], 1)}）。"
            f"<b>價格若落在保守情境，目標價是 {fmt(tpC, m.pd)} {m.unit}（{spct(k[2], 1)}），{k[3]}。</b>" + note + SUPPLY)
    t = card("t2b", "表 2b", "兩種估值方法一不一致？價格落在保守情境時呢？", lead,
             table(["讀法", f"目標價（{m.unit}）", "相對現價", "照評等規則"], [[n, fmt(v, m.pd), spct(u, 1), r] for n, v, u, r in out]),
             "第一列是模型採用的值；其餘是換一種讀法的結果，其他假設不變。" + how, "Val 目標價彙總；Sens「加權目標價相對基準」。")
    return t, {n: (v, u, r) for n, v, u, r in out}


SUPPLY = ("上游的已知矛盾：NAND 供需表顯示\u20602028 年以後供給明顯多於需求，基準情境的價格卻只緩步下跌。這是上游市場層還沒解決的問題，本頁沒有自行改價格；真的照供過於求走，就看保守情境那一列。")
SHORT = "上游供需表顯示 \u20602028 年以後 NAND 供過於求，基準價格卻只緩跌（未解的矛盾，見表 2b）；價格若落在保守情境，目標價是 "


def snap_C(m):
    j = m.r("Sens", "情境權重（全給保守 C")
    return m.N("表2b", "三情境權重全給保守的加權目標價（整本重算）", "Sens", f"E{j}")
