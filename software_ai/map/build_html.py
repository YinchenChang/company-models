"""AI 軟體地圖：由地位活頁簿（LibreOffice 重算後的值）＋ data/models_extract.json 產生 dist/index.html 與 dist/data.json。

網頁只呈現值、不做計算（排序、篩選除外）；數字全部由抽數檔與活頁簿帶入。
用法：
  python3 software_ai/map/build_position.py       # 產生地位活頁簿（有改地位輸入時）
  python3 software_ai/map/extract_models.py       # 抽各模型成品
  python3 software_ai/map/build_html.py           # 產生 dist/index.html、dist/data.json，並把各模型最新 HTML 複製到 dist/models/（本機預覽用，不進版控）
"""
import csv
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
SW = os.path.join(ROOT, "software_ai")
sys.path.insert(0, os.path.join(ROOT, "markets", "invest_map"))   # 公司檔案解析程式沿用 AI 算力地圖的 profiles_md.py（唯讀引用，不複製）
from profiles_md import load_all  # noqa: E402
sys.path.insert(0, HERE)
import direction  # noqa: E402  AI 影響標籤的判定規則
BUILT = "2026-12-26"          # 頁首日期集中在此維護
VERSION = "v0.2.5"

RATING_BANDS = [   # 個股模型原則第 24 條（各模型 Val 頁同文）；這是規則常數，不是模型輸出
    {"name": "強力買進", "rule": "上檔空間 > +50%"},
    {"name": "買進", "rule": "上檔空間 > +25%"},
    {"name": "中立", "rule": "上檔空間 ≥ −25%"},
    {"name": "放空", "rule": "上檔空間 ≥ −50%"},
    {"name": "強力放空", "rule": "其餘（上檔空間 < −50%）"},
    {"name": "收支不足", "rule": "基準情境的自由現金流（扣股利）合計為負，且估值原本是買進以上"},
]
DCF_NOTES = [
    "現金流折現把股票薪酬當成費用，也把未歸屬的股票與選擇權算進股數，所以算出來的現金流比公司自己公布的低很多。",
    "同業比較用的本益比、現金流倍數多半是加回股票薪酬後的數字，營收倍數則完全不反映股票薪酬。兩種方法的差距，主要來自這個口徑不同，加上倍數裡隱含的成長。",
    "「加回股票薪酬的現金流折現」只供對照，不進目標價、不影響評等；它沒有計入加回後的股數稀釋，會偏高。",
]
DCF_SPEC = [
    "現金流折現：把模型期間的自由現金流用加權平均資金成本折回現在，再加上期末之後的永續價值。",
    "同業比較：用同業的估值倍數乘上這家公司約 12 個月後的財務數字；同業少於 8 家時直接取中位數。",
    "目標價是股價基準日起約 12 個月後的價值，由上面兩種方法依各模型設定的權重加權，並涵蓋順利、基準、不如預期三種情境。上檔空間是持有期間的價差，不是年化報酬。",
    "先看收支再看估值：基準情境的自由現金流（扣股利）合計為負，原本買進以上的改列「收支不足」。各公司的期間不同，見表中游標提示。",
]


BUY, SELL = 0.25, -0.25          # 有方向的門檻，同 RATING_BANDS
EDGES = [(0.50, "強力買進", "買進"), (0.25, "買進", "中立"), (-0.25, "中立", "放空"), (-0.50, "放空", "強力放空")]
EXTRA_ARCH = {"HCM": "S", "WFL": "S", "PRD": "S", "BPO": "L"}      # 計價方式相同、但單位經濟沒有單獨試算營收池的次產業
SAME_CO = {"0700-ADS": "0700-GAM"}                                # 同一家公司、模型掛在本圖另一列
TIER3 = {"S1": "平台層", "S2": "應用層", "S3": "應用層", "S4": "平台層", "S5": "應用層"}      # 本圖五層 ↔ 頁首的三層；模型層不在本圖
SEAT_SUBS = ["DEV", "CRM", "ERP", "HCM", "WFL", "PRD"]             # 按席位（或員工、模組）收訂閱費的應用軟體
OTHER_MAPS = [("算力", "../", "AI 算力地圖"), ("實體 AI", "../physical_ai/", "實體 AI 地圖")]


def read_csv(name):
    with open(os.path.join(HERE, "data", name), encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def band(u):
    """上檔空間 → 五級（同 RATING_BANDS）。"""
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


def two_methods(m):
    """兩種估值方法（現金流折現、同業比較）各自單獨看時的方向；每次換價後重算。"""
    px, d, c = ((m.get(k) or {}).get("value") for k in ("price", "dcf", "comp"))
    if not px or d is None or c is None:
        return None
    du, cu = d / px - 1, c / px - 1
    sg = lambda u: 1 if u > BUY else -1 if u < SELL else 0
    a, b = sg(du), sg(cu)
    kind = "都是中立" if a == b == 0 else "方向相同" if a == b else "一買一空" if a * b < 0 else "只有一種有方向"
    return {"kind": kind, "dcf_up": du, "comp_up": cu, "dcf_band": band(du), "comp_band": band(cu)}


def near_edge(u):
    """離最近分級門檻不到 3 個百分點時回傳說明。"""
    e = min(EDGES, key=lambda x: abs(u - x[0]))
    gap = abs(u - e[0])
    return f"離「{e[1]}／{e[2]}」分界只差 {gap * 100:.1f} 個百分點" if gap < 0.03 else None


def confidence(m, row):
    """把握程度：人工檢查結論（data/confidence.csv）＋檢查後評等是否已改變。沒有檢查過的公司明寫未檢查。"""
    near = edge = near_edge(m["upside"]["value"]) if m.get("upside") else None   # edge：不論檢查結論有沒有過期都留，給「稍微變動就會換評等」計數
    if row is None:
        return {"level": "未做此檢查", "why": None, "date": None, "near": near, "edge": near}
    lv, why = row["把握程度"], row["翻轉點或原因"]
    old = row["檢查時評等"]
    if old != m["tier"]:                       # 換價或改版後評等變了，原檢查結論不能沿用
        g = min((abs(m["upside"]["value"] - e) for e, a, b in EDGES if {a, b} == {old, m["tier"]}), default=None)
        lv, near = "還不能判斷", None               # why 已寫離分界多近，不重複
        why = f"檢查時是{old}，換價後變成{m['tier']}" + (f"，離{old}只差 {g * 100:.1f} 個百分點" if g is not None and g < 0.03 else "") + "；檢查結論要重做"
    return {"level": lv, "why": why, "date": row["檢查日期"], "near": near, "edge": edge}


def recalc(path, tmp):
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, path], check=True, capture_output=True)
    return os.path.join(tmp, os.path.basename(path))


def book_key(p):
    m = re.search(r"_v(\d+(?:\.\d+)*)\.xlsx$", p)
    return tuple(int(x) for x in m.group(1).split(".")) if m else ()


def rows(ws):
    hdr = [c.value for c in ws[1]]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[0] is None or str(r[0]).strip() == "":
            continue
        yield dict(zip(hdr, r))


def num(x):
    return x if isinstance(x, (int, float)) and not isinstance(x, bool) else None


def short(name):
    return re.split(r"[（(]", name)[0].strip()


def pretty(path):
    """活頁簿檔名 → 頁面顯示的名稱（去掉日期、路徑與副檔名）。"""
    b = re.sub(r"\.(xlsx|json)$", "", os.path.basename(path))
    return re.sub(r"_v([\d.]+)$", r" v\1", re.sub(r"^\d{8}_", "", b))


def public(o):
    """頁面資料不帶 repo 路徑與內部工作用語：file 欄只留活頁簿名稱，文字欄去掉工作單與規則編號。"""
    if isinstance(o, dict):
        return {k: pretty(v) if k == "file" and isinstance(v, str) else public(v) for k, v in o.items()}
    if isinstance(o, list):
        return [public(v) for v in o]
    if isinstance(o, str):
        o = re.sub(r"[（(]工作單[^（）()]*([）)]|$)", "", o)
        return re.sub(r"G\d+ (?=口徑)", "", o)
    return o


def adopt_scope(ad):
    """中位數排除了哪一家：逐家拿掉後中位數相符者。"""
    import statistics
    sh, med = ad["share"], ad["median"]["value"]
    out = next((k for k in sh if abs(statistics.median([v["value"] for q, v in sh.items() if q != k]) - med) < 1e-9), None) if len(sh) == ad["n"] + 1 else None
    per = sorted(v["period"] for k, v in sh.items() if k != out)
    return {"excluded": out, "excluded_value": sh[out]["value"] if out else None, "period": [per[0], per[-1]]}


def ue_extra(ue, out, subs, ad):
    """錢流向哪裡的三年合計、席位原型的轉正條件、營收池口徑對照、省工時對照。"""
    tot = {k: {y: sum(s[k][y]["value"] for s in out["subs"]) for y in out["years"]} for k in ("incr", "eros", "inf", "net")}
    S = next(a for a in ue["archetypes"] if a["code"] == "S")
    need = {}
    for y in ("2030", "2032"):                           # 轉正條件：增量 ×（1 − 推論成本率）＝ 侵蝕
        inc, ero, inf = (S[k][y]["value"] for k in ("incrr", "erosr", "infr"))
        need[y] = ero / (1 - inf / inc)
    share = {k: {"value": v["value"], "period": v["period"]} for k, v in ad["share"].items() if k in ("Salesforce", "Adobe", "ServiceNow", "Workday")}
    for r in read_csv("disclosed_ai_share_extra.csv"):
        share[r["公司"]] = {"value": float(r["件數（百萬件，單季）"]) * float(r["單價（美元）"]) / float(r["季營收（百萬美元）"]) * 100, "period": r["期間"]}
    I = ue["inputs"]
    uc = {"ITS": "IT", "CRM": "CRM", "ADS": "AD", "DATA": "DATA", "SEC": "SEC"}
    pools = []
    for s in out["subs"]:
        m = next(x for x in subs if x["code"] == s["code"])
        k = I[f"SI_{uc[s['code']]}_pool"]
        pools.append({"code": s["code"], "name": s["name"], "map": m["pool"], "map_text": m["pooltext"], "map_scope": m["pool_scope"],
                      "ue": k["value"], "ue_cell": k["cell"], "ue_scope": re.search(r"口徑：(.*)）$", s["label"]).group(1)})
    return {"totals": tot, "seat": {"need": need, "share": share, "ad32": I["S_ad32"], "cap": I["S_cap"]}, "pools": pools,
            "auto": {"assume": I["L_a26"], "all": ad["hours_saved"]["all"], "cm": ad["hours_saved"]["cm"]},
            "adopt": {"median": ad["median"]["value"], "n": ad["n"], "hubs_risk": ad["subst_risk"].get("HUBS"), **adopt_scope(ad)}}


def make_lead(subs, models, ue):
    """導讀三點：家數、名單與比例全部由資料算出；條件改變時句子跟著變。每點（標題＋內文）不超過 130 字，check_map.py 會擋。"""
    by = {s["code"]: s for s in subs}
    SHORT = {"DATA": "資料平台", "SEC": "資安"}
    facts = {r["名稱"]: r for r in read_csv("lead_facts.csv")}

    def cnt(codes, k):                     # 情境 k（0 順利、1 基準、2 不如預期）估算為正、為負、接近零的家數（以營收 ±1% 為界）與總家數
        v = [direction.sign(models[c["tk"]]["ai_pct"][k]) for x in codes for c in by[x]["companies"] if models.get(c["tk"], {}).get("ai_pct")]
        return v.count(1), v.count(-1), v.count(0), len(v)
    win = [c for c in by if by[c]["ai"] == "受益"]
    lose = [c for c in by if by[c]["ai"] == "侵蝕"]
    nm = lambda cs: "與".join(SHORT.get(c, re.split("[：、（]", by[c]["name"])[0]) for c in cs)
    if win:
        tiers = sorted({TIER3[by[c]["layer"].split()[0]] for c in win})
        h1 = f"最可能受益的是{'、'.join(tiers)}的{nm(win)}，但主要靠模型估算；模型層拿走多少，這張圖算不出來。"
        (gp, _, _, gn), (cp, _, _, _) = cnt(win, 1), cnt(win, 2)
        small = [x["value"] for c in win for x in by[c]["ai_share"]]
        lo, hi = (round(f(small)) for f in (min, max)) if small else (None, None)
        t1 = f"{gn} 家有 {gp} 家為正，情境轉差剩 {cp} 家。" + "、".join(f"{facts[k]['公司']} {facts[k]['說明']} {facts[k]['數值']}%" for k, c in (("snow_product_growth", "DATA"), ("crwd_nnarr_growth", "SEC")) if c in win) + \
             (f"，但揭露的 AI 收入{'各' if len(small) > 1 else '只'}占約 {lo if lo == hi else f'{lo}%～{hi}'}%。" if small and hi <= 10 else "。")
    else:
        h1, t1 = "還沒有一個次產業證明留得住錢；模型層拿走多少，這張圖算不出來。", "個股模型與實績指向同一邊的公司，還沒有在任何次產業過半。"
    (sp, sg, s0, sn), (lp, lg, l0, ln) = cnt(SEAT_SUBS, 1), cnt(["ITS", "BPO", "AGY"], 1)
    sh = [v["value"] for v in ue["seat"]["share"].values()]
    h2 = "席位軟體和人力服務，" + ("模型估算會流失，但實績還沒看到 AI 造成的明顯流失。" if not lose and sg * 2 > sn and lg * 2 > ln
                          else f"{nm(lose)}的流失已見於實績。" if lose else "模型還分不出是賺是賠。")
    rest = "，其餘多數接近零" if (s0 + l0) * 2 > s0 + l0 + sp + lp else ""
    t2 = (f"流失超過營收 {direction.FLAT * 100:.0f}% 的：前者 {sg}／{sn} 家、後者 {lg}／{ln} 家{rest}。前者 AI 營收 2032 年要達原營收 {ue['seat']['need']['2032'] * 100:.0f}% 才補得回（假設），"
          f"目前 {len(sh)} 家只有 {min(sh):.1f}%～{max(sh):.1f}%。")
    c = call_stats(models)
    h3 = "買進與放空目前都還不能單獨依據。" if not c["dir_good"] else f"買進與放空裡，只有 {c['dir_good']} 家可以依據。"
    t3 = f"{c['n']} 家裡買進以上 {c['buy']} 家、放空以下 {c['sell']} 家。{c['text']}可以依據的 {c['good']} 家" + ("全部是中立。" if c["good_all_neutral"] else "見可投資性頁。")
    return [{"h": h1, "t": t1}, {"h": h2, "t": t2}, {"h": h3, "t": t3}]


def call_stats(models):
    """有方向的評等（買進以上、放空以下）查過幾家、可以依據幾家。"""
    ok = [m for m in models.values() if m["status"] == "ok"]
    n = lambda *t: [m for m in ok if m["tier"] in t]
    buy, sell = n("強力買進", "買進"), n("放空", "強力放空")
    d = buy + sell
    chk = [m for m in d if m["conf"]["level"] != "未做此檢查"]
    dg = [m for m in chk if m["conf"]["level"] == "可以依據"]
    good = [m for m in ok if m["conf"]["level"] == "可以依據"]
    un = len(d) - len(chk)
    text = f"這 {len(d)} 家查過 {len(chk)} 家，" + ("都還不能依據" if not dg else f"{len(dg)} 家可以依據") + (f"；另外 {un} 家還沒查。" if un else "。")
    return {"n": len(ok), "buy": len(buy), "sell": len(sell), "dir": len(d), "dir_checked": len(chk), "dir_good": len(dg), "dir_unchecked": un,
            "good": len(good), "good_all_neutral": bool(good) and all(m["tier"] == "中立" for m in good), "text": text}


def main():
    books = sorted(glob.glob(os.path.join(HERE, "dist", "AI軟體地圖_產業地位_v*.xlsx")), key=book_key)
    if not books:
        raise SystemExit("找不到 dist/AI軟體地圖_產業地位_v*.xlsx；先跑 build_position.py")
    src = books[-1]
    tmp = tempfile.mkdtemp()
    try:
        wb = openpyxl.load_workbook(recalc(src, tmp), data_only=True)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wb for r in ws.iter_rows() for c in r
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    if errs:
        raise SystemExit(f"地位活頁簿有錯誤值：{errs[:5]}")

    ext = json.load(open(os.path.join(HERE, "data", "models_extract.json"), encoding="utf-8"))
    params = {r[0]: r[1] for r in wb["參數"].iter_rows(min_row=2, values_only=True) if r[0]}

    # ---- 次產業、個股 ----
    sub_rows = list(rows(wb["層級與次產業"]))
    sub_rows = [r for r in sub_rows if r.get("次產業")]               # 排除合計列
    pos_rows = list(rows(wb["個股地位"]))
    position = []
    for d in pos_rows:
        position.append({"tk": str(d["代號"]), "name": d["公司"], "short": short(d["公司"]), "market": d["市場"], "apac": d["亞太掛牌"],
                         "layer": d["層級"], "sub": d["次產業代碼"], "sub_name": d["次產業"], "imp": d["公司重要性（1–3）"],
                         "posn": d["市場位置（1–4）"], "basis": d["地位依據"], "tag": d["標記"],
                         "score": num(d["地位分數"]), "rank_all": num(d["全表排名"]), "rank_sub": num(d["次產業內排名"]),
                         "map_owner": d["地圖歸屬"]})      # map_owner 只供下面判斷模型位置，不進頁面資料
    position.sort(key=lambda p: (p["rank_all"] if p["rank_all"] is not None else 9999, p["name"]))

    for p in position:                                   # 模型在哪裡：本圖／同公司另一列／其他地圖／沒有
        own = p.pop("map_owner") or ""
        if p["tk"] in ext["models"]:
            p["model_at"] = {"k": "own"}
        elif p["tk"] in SAME_CO:
            p["model_at"] = {"k": "same", "tk": SAME_CO[p["tk"]]}
        elif own.startswith("跨圖"):
            t = p["basis"] if "模型在實體 AI" in p["basis"] else own      # 地位依據寫明模型在實體 AI 地圖者優先（百度）
            o = next(o for o in reversed(OTHER_MAPS) if o[0] in t)
            p["model_at"] = {"k": "other", "href": o[1], "map": o[2]}
        else:
            p["model_at"] = {"k": "none"}
        p["basis"] = re.sub(r"；(整家公司|個股)模型在.*$", "", p["basis"])      # 模型位置另有一欄，不在依據重複

    ue = ext.get("unit_econ")
    ue_map = {}
    if ue:
        ue_map = {s["code"]: s for s in ue["subs"]}
    arch_name = {a["code"]: f'{a["code"]}｜{a["name"]}' for a in (ue["archetypes"] if ue else [])}

    answers = {r["代碼"]: r for r in read_csv("subsector_answers.csv")}
    lack = [r["代碼"] for r in sub_rows if r["代碼"] not in answers]
    if lack:
        raise SystemExit(f"data/subsector_answers.csv 缺次產業：{lack}")

    subs = []
    for r in sub_rows:
        code = r["代碼"]
        comps = sorted((p for p in position if p["sub"] == code), key=lambda p: (p["rank_sub"] if p["rank_sub"] is not None else 99, p["name"]))
        subs.append({"code": code, "layer": r["層級"], "name": r["次產業"], "question": r["關鍵問題"], "pooltext": r["營收池（文字）"],
                     "pool": num(r["營收池中值（十億美元）"]), "irr": r["不可替代性（1–3）"], "vc": r["價值鏈分量分"],
                     "pricing": r["主要定價模式"], "basis": r["依據與標記"], "n": len(comps), "n_apac": sum(1 for p in comps if str(p["apac"]).startswith("是")),
                     "n_sheet": num(r["覆蓋公司數"]), "n_apac_sheet": num(r["亞太標的數（是）"]),
                     "archetype": arch_name.get(ue_map[code]["archetype"]) if code in ue_map else arch_name.get(EXTRA_ARCH.get(code)),
                     "arch_only": code not in ue_map and code in EXTRA_ARCH,
                     "answer": answers[code]["目前答案"], "evidence": answers[code]["依據"], "answer_date": answers[code]["檢查日期"], "pool_scope": answers[code]["營收池口徑"],
                     "companies": [{"tk": p["tk"], "name": p["name"], "short": p["short"], "model_at": p["model_at"], "score": p["score"]} for p in comps]})
    layers = []
    for s in subs:
        code = s["layer"].split()[0]
        if not layers or layers[-1]["code"] != code:
            layers.append({"code": code, "title": s["layer"][len(code):].strip(), "tier3": TIER3[code], "subs": []})
        layers[-1]["subs"].append(s["code"])

    # ---- 個股模型 ----
    pos_by_tk = {}
    for p in position:                                   # 同一公司多次產業時取排名最前者
        pos_by_tk.setdefault(p["tk"], p)
    conf_rows = {r["代號"]: r for r in read_csv("confidence.csv")}
    models, order = {}, []
    os.makedirs(os.path.join(HERE, "dist", "models"), exist_ok=True)
    for f in glob.glob(os.path.join(HERE, "dist", "models", "*.html")):
        os.remove(f)
    for s in subs:
        for c in s["companies"]:
            if c["tk"] in ext["models"] and c["tk"] not in order:
                order.append(c["tk"])
    sys.path.insert(0, os.path.join(ROOT, "markets", "stock_pages"))
    from pages import reading_pages
    RP = reading_pages()
    for tk, m in ext["models"].items():
        if tk not in pos_by_tk:
            raise SystemExit(f"個股模型 {tk} 不在地位活頁簿")
        p = pos_by_tk[tk]
        rm = m.get("relmult")
        rec = {"tk": tk, "score": p["score"], "rank_all": p["rank_all"], "folder": m["folder"], "name": p["short"], "sub": p["sub"], "sub_name": p["sub_name"], "layer": p["layer"],
               "status": m["status"], "ccy": m.get("ccy")}   # 現價幣別（extract_models.price_ccy，讀模型 In 頁），不用相對倍數檔幣別
        if m["status"] == "ok":
            for k in ("price", "dcf", "comp", "tp", "upside", "rating", "rec", "scen", "sbc_dcf", "sbc_abc", "ai_net", "sbc_status"):   # sbc_status：外部稽核優化 W3-8(d)（2026-11-23）
                rec[k] = m.get(k)
            rec.update({"version": m["version"], "date": m["date"], "sbc_note": m.get("sbc_note"), "missing": m.get("missing", [])})
            rec["model_name"] = pretty(m["xlsx"])
            rec["xlsx"] = os.path.basename(m["xlsx"])   # 只給檢查程式用（tools/rating_gate），頁面顯示 model_name
            rec["rel_used"] = m["rel_used"]
            g = dict(m["gate"])
            v = (g.get("verdict") or {}).get("value")
            b = (g.get("basis") or {}).get("value")
            if v:
                g["status"] = "通過" if v.startswith("通過") else "入不敷出"
                g["derived"] = False
            elif b is not None:
                g["status"] = "通過" if b >= 0 else "入不敷出"      # 模型沒有判定文字列：依基準值正負判定（標派生）
                g["derived"] = True
            else:
                g["status"] = None
            rec["gate"] = g
            h = m.get("html")
            if h:
                shutil.copy(os.path.join(ROOT, h["file"]), os.path.join(HERE, "dist", "models", m["folder"] + ".html"))
                rec["link"] = f"models/{m['folder']}.html"
                if not m.get("html_matches"):
                    rec["html_note"] = f"網頁版為 {h['version']}（{h['date'][:4]}-{h['date'][4:6]}-{h['date'][6:]}），xlsx 已為 {m['version']}；網頁版改版後同步"
            else:
                rec["link"] = None
                rec["html_note"] = "尚無 HTML 成品"
        if m["folder"] in RP:          # 2026-12-17：有個股閱讀頁者，個股模型分頁改嵌閱讀頁（markets/stock_pages）
            rec["read"] = dict(RP[m["folder"]], url="../" + RP[m["folder"]]["page"])
        if m["status"] == "ok":
            rec["tier"] = (rec.get("rec") or {}).get("value") or "未估值"      # 分級＝模型的投資建議（已含收支關卡）
        rec["relmult"] = ({k: rm[k] for k in ("generated", "ps_reading", "psg_reading", "geo_base", "divergence", "divergence_gt_30pct", "valid_points", "gaps", "peers")} if rm else None)
        if m["status"] == "ok":
            rec["methods"] = two_methods(rec)
            rec["conf"] = confidence(rec, conf_rows.get(tk))
            if rec.get("ai_net"):
                a = rec["ai_net"]
                rec["ai_pct"] = [v / r for v, r in zip(a["values"], a["rev"]["values"])]      # AI 淨效果 ÷ 同情境、同年營收
        models[tk] = rec
    for s in subs:                                       # 每個次產業：個股模型基準情境為正、為負、接近零的家數（與標籤同一把尺：營收 ±1%）
        v = [direction.sign(models[c["tk"]]["ai_pct"][1]) for c in s["companies"] if models.get(c["tk"], {}).get("ai_pct")]
        s["b_pos"], s["b_neg"], s["b_flat"] = v.count(1), v.count(-1), v.count(0)

    # ---- AI 方向：模型基準情境 × 實績（direction.py） ----
    EV = direction.evidence()
    miss = sorted(set(models) - set(EV))
    if miss:
        raise SystemExit(f"data/ai_direction.csv 缺 {miss}")
    for p in position:
        m = models.get(p["tk"] if p["tk"] in models else SAME_CO.get(p["tk"]))
        base = m["ai_pct"][1] if m and m.get("ai_pct") else None
        r = direction.company(base, EV.get(p["tk"]))
        ev = EV.get(p["tk"]) if base is not None else None
        p.update({"ai": r["label"], "ai_lean": r["lean"], "ai_show": direction.company_show(base, EV.get(p["tk"])), "ai_note": None, "ai_scope": (ev or {}).get("讀數範圍") or None, "ai_base": base, "ai_ev": ev["實績"] if ev else None, "ai_ev_dir": ev["實績方向"] if ev else None, "ai_date": ev["檢查日期"] if ev else None})
    for s in subs:
        own = [(p["ai"], p["ai_base"]) for p in position if p["sub"] == s["code"] and p["tk"] in models]
        r = direction.subsector(own)
        show, note = direction.subsector_show(own)
        s.update({"ai": r["label"], "ai_lean": r["lean"], "ai_show": show, "ai_note": note, "ai_share": []})
        # 這個次產業裡，讀數不是該次產業本身的公司（例如電商裡的阿里巴巴雲端）
        s["scope_notes"] = [{"name": p["short"], "scope": p["ai_scope"], "sign": direction.sign(p["ai_base"])} for p in position if p["sub"] == s["code"] and p["tk"] in models and p["ai_scope"]]
    # 受益次產業的代表公司：已揭露的 AI 收入占全公司多少（卡片與導讀共用）
    LF = {r["名稱"]: r for r in read_csv("lead_facts.csv")}
    sn = ext["adoptonomics"]["share"]["Snowflake"]
    by_code = {s["code"]: s for s in subs}
    by_code["DATA"]["ai_share"] = [{"name": "Snowflake", "value": sn["value"], "period": sn["period"]}]
    by_code["SEC"]["ai_share"] = [{"name": "CrowdStrike", "value": float(LF["crwd_ai_arr"]["數值"]) / float(LF["crwd_total_arr"]["數值"]) * 100, "period": LF["crwd_ai_arr"]["期間"]}]

    # ---- 單位經濟 ----
    years = ["2026", "2030", "2032"]
    ue_out = None
    if ue:
        tk_src = json.load(open(os.path.join(SW, "unit_economics", "data", "tk_snapshot.json"), encoding="utf-8"))["source"]
        ue_out = {"file_name": os.path.basename(ue["file"]), "version": ue["version"], "date": ue["date"], "years": years,
                  "tokenomics": pretty(tk_src["file"]), "recalc_errors": ue["recalc_errors"],
                  "archetypes": [{"code": a["code"], "name": a["name"], "scope": a["scope"], "title": a["title"],
                                  **{k: a[k] for k in ("netr", "gm", "incrr", "erosr", "infr", "sens2030") if k in a}} for a in ue["archetypes"]],
                  "subs": [{"code": s["code"], "name": next((x["name"] for x in subs if x["code"] == s["code"]), s["label"]),
                            "archetype": arch_name.get(s["archetype"]), "label": s["label"],
                            **{k: s[k] for k in ("base", "pen", "incr", "eros", "inf", "net", "netsh") if k in s}} for s in ue["subs"]]}
        ue_out.update(ue_extra(ue, ue_out, subs, ext["adoptonomics"]))
        ue_out["it_total2030"] = ue["it_total2030"]
    rel0 = next((m["relmult"] for m in ext["models"].values() if m.get("relmult")), None)
    vp = (rel0 or {}).get("valid_points") or {}

    # ---- 限制與未找到 ----
    ok = [m for m in models.values() if m["status"] == "ok"]
    limits = [
        "營收池是手填的外部估計，口徑與單位經濟模型不同，只用於地位分數的分量分級，不作估值輸入。",
        "單位經濟的參數多數是假設，區間很寬；基礎成長率取自外部預測，其中 IT 服務、CRM、廣告的預測本身可能已含 AI，所以加上 AI 增量後的金額可能重複計算。淨效果占營收池的比率是同年相除，受影響較小。",
        "代理採用率、取價率是假設，沒有對應的外部實證；席位原型的方向因此標為「正負未定」。",
        "推論成本使用 Tokenomics v22.0 的價格。2026-12-26 與 v22.6 逐項比對，變動只在最高階模型的價格，五個原型的基準都沒有用到，所以不影響本頁的基準數字。",
        "公司名單、重要性、市場位置，以及 AI 影響標籤用的實績正負，都是判斷；市場份額沒有逐家查證。",
        "各家「AI 淨效果」的口徑不同（營收、毛利、營業利益等），可以看正負與大概的份量，不適合跨公司排名。",
    ]
    gaps = []
    for tk, m in models.items():
        if m["status"] != "ok":
            limits.append(f'{m["name"]}（{tk}）：{m["status"]}；估值與評等欄顯示「—」，待新版成品放入 dist/ 後重跑抽數。')
            continue
        names = {"sbc_dcf": "加回股票薪酬的現金流折現", "ai_net": "AI 淨效果（命題模組）", "scen": "情境 A／B／C 目標價", "tp": "加權目標價", "dcf": "現金流折現", "comp": "同業比較",
                 "upside": "上檔空間", "rating": "估值評等", "rec": "投資建議", "price": "現價", "gate": "收支關卡"}
        miss = [names.get(k, k) for k in m["missing"]]
        if m.get("sbc_dcf") is None and m.get("sbc_abc"):
            miss = [x for x in miss if x != "加回股票薪酬的現金流折現"] + ["股票薪酬加回的現金流折現（只有情境 A／B／C，無情境加權值，表中顯示情境 B）"]
        if miss:
            limits.append(f'{m["name"]}（{tk}，{m["version"]}）模型裡沒有：' + "、".join(miss))
        if m.get("html_note"):
            limits.append(f'{m["name"]}（{tk}）：{m["html_note"]}')
        r = m.get("relmult")
        if r and r.get("gaps"):
            gaps.append(m["name"])
        if r is None:
            limits.append(f'{m["name"]}（{tk}）：相對倍數庫沒有此公司，基準欄顯示「—」')
    if gaps:
        limits.append("歷史相對倍數的資料點不足，或同業有單季營收跳動，使用前要留意：" + "、".join(gaps) + "。")
    pdates = sorted({m["price"]["date"] for m in ok if m.get("price") and m["price"].get("date")})
    mdates = sorted({m["date"] for m in ok})
    sources = [
        {"k": "地位活頁簿", "v": pretty(src) + "（重算後讀值）"},
        {"k": "單位經濟", "v": f'{pretty(ue["file"])}（重算後讀值）' if ue else "未找到"},
        {"k": "推論成本", "v": "只讀 Tokenomics 快照，不自行估價：" + (ue_out["tokenomics"] if ue_out else "—")},
        {"k": "AI 營收占比、省工時、淨留存率", "v": pretty(ext["adoptonomics"]["file"]) + " 與其資料檔"},
        {"k": "個股模型", "v": f"{len(ok)} 家，各家最新版；版本與日期見可投資性表，游標停在數字上可看來源儲存格"},
        {"k": "把握程度", "v": f"{len(conf_rows)} 家的目標價檢查結論（{'、'.join(sorted({r['檢查日期'] for r in conf_rows.values()}))}）；兩種方法的方向每次換價後重算"},
        {"k": "相對倍數", "v": "歷史相對倍數（" + (rel0["generated"] if rel0 else "—") + " 產生）"},
    ]
    n_models_ok = len(ok)
    # ---- 公司檔案（v0.2）：software_ai/map/profiles/<代號>.md ----
    profiles = {k: v for k, v in load_all(os.path.join(HERE, "profiles")).items() if k in models}
    for k, v in profiles.items():
        if v["missing"]:
            raise SystemExit(f"公司檔案 {k} 缺章節：{v['missing']}")
    no_pf = [m["name"] for tk, m in models.items() if m["status"] == "ok" and tk not in profiles]
    if no_pf:
        limits.append("公司檔案尚未完成：" + "、".join(no_pf))
    sources.append({"k": "公司檔案", "v": f"{len(profiles)} 家，出處列在各檔案的「來源」分頁"})
    at = {k: sum(1 for p in position if p["model_at"]["k"] == k) for k in ("own", "same", "other", "none")}
    lv = {k: sum(1 for m in ok if m["conf"]["level"] == k) for k in ("可以依據", "還不能判斷", "未做此檢查")}
    cs = call_stats(models)
    conf_note = (f"{len(ok)} 家裡，檢查後可以依據的只有 {cs['good']} 家" + ("，全部是中立" if cs["good_all_neutral"] else "") +
                 f"。買進與放空共 {cs['dir']} 家：{cs['dir_checked']} 家查過" + ("、都還不能依據" if not cs["dir_good"] else f"、{cs['dir_good']} 家可以依據") +
                 (f"；{cs['dir_unchecked']} 家還沒查" if cs["dir_unchecked"] else "") + f"。檢查日 {'、'.join(sorted({r['檢查日期'] for r in conf_rows.values()}))}。")
    ld = lambda c: [x for k in c for x in next(s for s in subs if s["code"] == k)["companies"] if models.get(x["tk"], {}).get("ai_pct")]
    data = {
        "meta": {"version": VERSION, "built": BUILT, "position_book": os.path.basename(src),
                 "ue_file": os.path.basename(ue["file"]) if ue else "—", "ue_version": ue["version"] if ue else "—", "ue_date": ue["date"] if ue else "—",
                 "models_note": f"{n_models_ok}／{len(models)} 家有現行成品（版本 " + "、".join(sorted({m['version'] for m in ok})) + "）",
                 "price_dates": "、".join(pdates) or "—", "relmult_date": (rel0 or {}).get("generated", "—"), "extract_date": ext["generated"]},
        "kpis": [{"k": "覆蓋公司", "v": f'{len({p["short"] for p in position})} 家', "s": f"{len(subs)} 個次產業、{len(position)} 列（同一家公司可出現在多個次產業）"},
                 {"k": "有模型", "v": f"{len(position) - at['none']}／{len(position)} 列", "s": f"本圖 {at['own']}、其他地圖 {at['other']}、同公司 {at['same']}；其餘 {at['none']} 家未上市"},
                 {"k": "檢查後可以依據", "v": f"{lv['可以依據']} 家", "s": f"還不能判斷 {lv['還不能判斷']} 家、未做此檢查 {lv['未做此檢查']} 家"},
                 {"k": "現價日", "v": (pdates[0] if pdates[0] == pdates[-1] else f"{pdates[0][5:]} ～ {pdates[-1][5:]}") if pdates else "—", "s": (pdates[0][:4] + " 年；各公司日期不同，逐家見表") if pdates and pdates[0] != pdates[-1] else "各模型股價基準日"}],
        "lead": make_lead(subs, models, ue_out),
        "conf_note": conf_note, "conf_levels": lv,
        "layers": [dict(l, n_cov=sum(next(s for s in subs if s["code"] == c)["n"] for c in l["subs"]),
                        n_model=sum(1 for c in l["subs"] for x in next(s for s in subs if s["code"] == c)["companies"] if x["tk"] in models),
                        **{k: sum(1 for x in ld(l["subs"]) if direction.sign(models[x["tk"]]["ai_pct"][1]) == v) for k, v in (("b_pos", 1), ("b_neg", -1), ("b_flat", 0))})
                   for l in layers],
        "ai_labels": {"co": direction.SHOW_CO, "sub": direction.SHOW_SUB, "cls": direction.CLS, "flat": direction.FLAT},
        "subs": subs, "position": position, "models": models, "profiles": profiles, "model_order": order, "ue": ue_out, "params": params,
        "rating_bands": RATING_BANDS, "dcf_notes": DCF_NOTES, "dcf_spec": DCF_SPEC, "limits": limits, "sources": sources,
        "relmult_window": vp.get("window_quarters"), "relmult_min": vp.get("min_required"),
    }
    data = {k: v if k == "profiles" else public(v) for k, v in data.items()}
    tpl = open(os.path.join(HERE, "template.html"), encoding="utf-8").read()
    html = tpl.replace("/*__DATA__*/null", json.dumps(data, ensure_ascii=False))
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    with open(os.path.join(HERE, "dist", "index.html"), "w", encoding="utf-8") as f:
        f.write(html)
    with open(os.path.join(HERE, "dist", "data.json"), "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print(f"寫出 dist/index.html：{len(subs)} 次產業、{len(position)} 檔地位、{n_models_ok}／{len(models)} 個股模型有現行成品、{len(profiles)} 份公司檔案")


if __name__ == "__main__":
    main()
