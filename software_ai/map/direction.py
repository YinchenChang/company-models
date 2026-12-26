"""AI 方向標籤：受益／侵蝕／分歧／未評。全部由資料算出，不手填標籤。

公司：兩個條件都成立才標受益或侵蝕。
  (1) 個股模型基準情境的 AI 淨效果超過營收的 ±1%（模型讀數）；
  (2) data/ai_direction.csv 的「實績方向」指向同一邊（正＝與 AI 直接相關的營收、訂單、客戶數已揭露且在成長，或公司明說成長來自 AI，而且該業務營收也在成長；
      負＝該業務營收已在減少，而且有證據指向 AI）。
  其他有模型的公司標分歧，另註明模型偏哪一邊；模型不在本圖的公司標未評。
次產業：過半數公司標同一邊、且至少兩家有模型，才標受益或侵蝕。
"""
import csv
import os

HERE = os.path.dirname(os.path.abspath(__file__))
FLAT = 0.01                     # 模型讀數在營收 ±1% 內視為看不出方向


def evidence():
    with open(os.path.join(HERE, "data", "ai_direction.csv"), encoding="utf-8-sig") as f:
        return {r["代號"]: r for r in csv.DictReader(f)}


def sign(v):
    return 1 if v > FLAT else -1 if v < -FLAT else 0


def company(base, ev):
    """base＝基準情境 AI 淨效果占營收（沒有模型為 None）；ev＝ai_direction.csv 的一列。"""
    if base is None:
        return {"label": "未評", "lean": None}
    if ev is None:
        raise SystemExit("data/ai_direction.csv 缺公司：有模型的公司都要有實績方向")
    if ev["實績方向"] not in ("正", "負", "看不出"):
        raise SystemExit(f"data/ai_direction.csv 實績方向無效：{ev}")
    m, e = sign(base), {"正": 1, "負": -1, "看不出": 0}[ev["實績方向"]]
    if m and m == e:
        return {"label": "受益" if m > 0 else "侵蝕", "lean": None}
    return {"label": "分歧", "lean": {1: "模型偏受益", -1: "模型偏侵蝕", 0: None}[m]}


def subsector(rows):
    """rows＝[(標籤, 基準值)]，只含本圖有模型的公司。"""
    n = len(rows)
    if not n:
        return {"label": "未評", "lean": None}
    for lab in ("受益", "侵蝕"):
        if n >= 2 and sum(1 for x, _ in rows if x == lab) * 2 > n:
            return {"label": lab, "lean": None}
    for s, t in ((1, "模型偏受益"), (-1, "模型偏侵蝕")):          # 過半數同號，而且至少一半超過 ±1%
        if sum(1 for _, v in rows if v * s > 0) * 2 > n and sum(1 for _, v in rows if sign(v) == s) * 2 >= n:
            return {"label": "分歧", "lean": t}
    return {"label": "分歧", "lean": None}
