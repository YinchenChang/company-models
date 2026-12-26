"""AI 方向標籤：受益／侵蝕／分歧／未評。全部由資料算出，不手填標籤。

公司：兩個條件都成立才標受益或侵蝕。
  (1) 個股模型基準情境的 AI 淨效果超過營收的 ±1%（模型讀數）；
  (2) data/ai_direction.csv 的「實績方向」指向同一邊（正＝與 AI 直接相關的營收、訂單、客戶數已揭露且在成長，或公司明說成長來自 AI，而且該業務營收也在成長；
      負＝該業務營收已在減少，而且有證據指向 AI）。
  其他有模型的公司標分歧，另註明模型偏哪一邊；模型不在本圖的公司標未評。
次產業：過半數公司標同一邊、且至少兩家有模型，才標受益或侵蝕。

頁面顯示（company_show、subsector_show）把「分歧」拆成讀者看得懂的分類；判定規則不變，只是顯示。
兩邊門檻不同：受益只要 AI 相關收入在成長、不要求金額；侵蝕要整項業務已經縮小。頁面必須講明。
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


# 頁面顯示的分類與順序（圖例、篩選、統計都照這個順序）
SHOW_CO = ["受益", "可能受益，尚未證實", "估算流失，但 AI 收入在成長", "可能流失，尚未證實", "侵蝕", "估算受益，但業務在縮小", "影響接近零", "未評"]
SHOW_SUB = ["受益", "可能受益，尚未證實", "可能流失，尚未證實", "侵蝕", "各家不一", "只有一家，無法判斷", "未評"]
CLS = {"受益": "g1", "可能受益，尚未證實": "g2", "估算流失，但 AI 收入在成長": "g3", "可能流失，尚未證實": "g4", "侵蝕": "g5", "估算受益，但業務在縮小": "g3",
       "各家不一": "g3", "影響接近零": "g0", "只有一家，無法判斷": "g0", "未評": "g0"}


def company_show(base, ev):
    """公司的顯示標籤：模型讀數（±1% 為界）× 實績方向。"""
    r = company(base, ev)
    if r["label"] != "分歧":
        return r["label"]
    m, seen = sign(base), ev["實績方向"] != "看不出"
    if not m:
        return "影響接近零"
    if m > 0:
        return "估算受益，但業務在縮小" if seen else "可能受益，尚未證實"
    return "估算流失，但 AI 收入在成長" if seen else "可能流失，尚未證實"


def subsector_show(rows):
    """次產業的顯示標籤與註記；rows 同 subsector。只有一家：實績已證實或看不出方向者無法代表整個次產業，其餘照模型方向並註明。"""
    r = subsector(rows)
    if r["label"] != "分歧":
        return r["label"], None
    one = len(rows) == 1
    if not r["lean"] or (one and rows[0][0] != "分歧"):
        return ("只有一家，無法判斷" if one else "各家不一"), None
    return ("可能受益，尚未證實" if r["lean"] == "模型偏受益" else "可能流失，尚未證實"), ("只有一家" if one else None)
