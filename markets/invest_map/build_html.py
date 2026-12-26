"""AI 算力地圖（2026-11-16 前稱 AI 投資地圖）— 由資料活頁簿（LibreOffice 重算後的值）產生網站 dist/index.html。

網站只呈現活頁簿的值，不做任何計算（排序、篩選、繪圖除外）。
用法：python3 markets/invest_map/build_html.py
"""
import csv
import glob
import json
import re
import os
import shutil
import subprocess

import tempfile

import openpyxl

from profiles_md import load_all
import upstream as UP
import sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "stock_pages"))
from pages import reading_pages   # 個股閱讀頁（2026-12-17 起地圖的個股模型分頁改嵌閱讀頁）

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))


# 頁首日期（tools/weekly_px/update_map.py 每週改寫這兩行；各市場的收盤日由 data/prices.csv 自動整理，見 price_note）
BUILT = "2026-12-26"
LAST_CLOSE = "2026-12-25"
# 模型狀態註記（data/model_status.csv：代號, 狀態）——偏離旗標旁顯示：最近／下次財報與模型更新計畫
STATUS = {}
_sf = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "model_status.csv")
if os.path.exists(_sf):
    import csv as _csv
    with open(_sf, encoding="utf-8") as _f:
        STATUS = {r["ticker"]: r["status"] for r in _csv.DictReader(_f)}

# 觀察名單（markets/prices/observe_list.csv；2026-12-19 起）：列保留、標「觀察」；停止每週換價與季報滾入
OBS = {}
_of = os.path.join(ROOT, "markets", "prices", "observe_list.csv")
if os.path.exists(_of):
    import csv as _csv
    with open(_of, encoding="utf-8") as _f:
        OBS = {r["map_ticker"]: f"觀察名單（{r['since']} 起停止每週換價與季報滾入；價格停在 {r['map_close_date']} 收盤）"
               for r in _csv.DictReader(_f) if r["map"] == "AI 算力地圖"}

# 跨圖標註（data/cross_map.csv）：同一家公司也列在其他地圖；一家可對應多張圖。不影響估值與評等。
MAP_URL = {"實體 AI 地圖": "physical_ai/", "軟體 AI 地圖": "software_ai/"}
CROSS = {}
with open(os.path.join(HERE, "data", "cross_map.csv"), encoding="utf-8") as _f:
    for r in csv.DictReader(_f):
        CROSS.setdefault(r["ticker"], []).append({"map": r["另見地圖"], "seg": r["該圖次產業"], "note": r["說明"],
                                                  "url": MAP_URL[r["另見地圖"]], "asof": r["檢查日期"]})

CCY_MKT = {"USD": "美國", "TWD": "台灣", "JPY": "日本", "KRW": "韓國", "CNY": "中國", "HKD": "香港", "CHF": "瑞士", "EUR": "荷蘭"}
# 內嵌到網頁時拿掉的欄位（檔案路徑、儲存格與抽數說明；data.json 保留供其他程式讀取）
PRIVATE = ("price_src", "gsrc", "gseries", "c1src", "c2src", "b1src", "b2src", "recsrc", "note", "mfile", "pe28", "alt", "altlbl", "glabel")


def price_note(rows_, obs, name):
    """各市場最近一個交易日；個別公司落後同市場者另列（日期全部讀 prices.csv）。"""
    mk, late = {}, []
    for r in rows_:
        if r["ticker"] not in obs:
            mk.setdefault(CCY_MKT[r["currency"]], []).append(r["date"])
    by = {}
    for m, ds in mk.items():
        by.setdefault(max(ds), []).append(m)
    for r in rows_:
        if r["ticker"] not in obs and r["date"] < max(mk[CCY_MKT[r["currency"]]]):
            late.append(f"{name.get(r['ticker'], r['ticker'])} {r['date']}")
    t = "各市場最近一個交易日收盤：" + "；".join(f"{'、'.join(ms)} {d}" for d, ms in sorted(by.items(), reverse=True)) + "。"
    if late:
        t += "沿用較早收盤：" + "、".join(late) + "。"
    ob = [f"{name.get(r['ticker'], r['ticker'])} {r['date']}" for r in rows_ if r["ticker"] in obs]
    if ob:
        t += "觀察名單停止每週換價，收盤停在：" + "、".join(ob) + "。"
    return t


def pct(x, d=0):
    return f"{'+' if x >= 0 else '−'}{abs(x) * 100:.{d}f}%"


def _readings():
    import csv
    return {r["代號"]: r for r in csv.DictReader(open(os.path.join(HERE, "data", "rating_readings.csv"), encoding="utf-8-sig"))}


READ = _readings()


def rating_note(val):
    """上游改版造成的評等改變（data/rating_note.csv）；現評等已不是表上「到」的那一級就不列。"""
    T = {v["tk"]: v["vtier"] for v in val}; G = {}
    for r in csv.DictReader(open(os.path.join(HERE, "data", "rating_note.csv"), encoding="utf-8-sig")):
        if T.get(r["代號"]) == r["到"]:
            G.setdefault((r["日期"], r["原因"]), {}).setdefault((r["由"], r["到"]), []).append(r["公司"])
    return "".join(f"{d} 因 {w}而改變評等的有 {sum(map(len, g.values()))} 家：" + "；".join(f"{'、'.join(n)}（{a}→{b}）" for (a, b), n in g.items()) + "。" for (d, w), g in G.items())


def reading_txt(r, tier):
    """評等是否取決於 AI 電力部署量（data/rating_readings.csv）：較高＝由晶片出貨回推、較低＝由機房完工回推。
    地圖現評等和試算時不同（例如換價後）就不顯示，由 check_map.py 提醒重算。"""
    if r["類別"] == "沒有完整試算":
        return "AI 電力部署量改變時的評等沒有完整試算"
    if r["基準評等"] != tier:
        return ""
    alt = [f"{n}時是{r[k]}" for n, k in (("較高", "較高讀法評等"), ("較低", "較低讀法評等")) if r[k] != tier]
    return "評等取決於 AI 電力部署量：估得" + "、".join(alt) if alt else ""


def online_txt(px_dt):
    """回本數字假設的上線時點：校準點 2026 年第二季中點（2026.375）加 px_dt 年。"""
    t = 2026.375 + px_dt
    y, f = int(t), t - int(t)
    return f"{y} 年" + ("年初" if f < 0.2 else "年中" if 0.4 <= f <= 0.6 else "年底" if f > 0.85 else f"第 {int(f * 4) + 1} 季")


def make_lead(d):
    """先講結論：四點，依頁首問題的順序（錢從哪來與能否回本 → 流到哪一層 → 哪些環節守得住 → 評價注意）。
    數字與措辭都由資料決定；條件不成立時換另一種說法。每點 130 字以內（check_map.py 檢查）。"""
    V = {v["tk"]: v for v in d["valuation"]}
    G, U = d["pergw"], d["up"]
    out = []
    # 1 錢從哪裡來、能否回本
    fy, life = G["首年營收 ÷ 年持有成本：區間｜VR200"], G["壽命期平均營收 ÷ 年持有成本：區間｜VR200"]
    hc, g = G["首年營收 ÷ 年持有成本：持有成本在高端｜VR200"], d["params"]["px_g"]
    out.append(f"<b>錢最終要靠 AI 服務營收來付{'，但現在還不夠，由雲端大廠現金流與借款先墊' if d['fund']['short'] else ''}</b>。"
               f"2027 年新機器首年營收估為年持有成本的 {fy['lo']:.1f}–{fy['hi']:.1f} 倍、六年平均 {life['lo']:.1f}–{life['hi']:.1f} 倍"
               + (f"；成本偏高時首年下緣只有 {hc['lo']:.1f} 倍" if hc["lo"] < 1 <= fy["lo"] else "")
               + f"。前提：{online_txt(d['params']['px_dt'])}上線、產能全賣掉、token 每年{'只便宜' if g < 0 else '漲價'}約 {abs(g):.0%}。")
    # 2 流到哪一層
    L3 = sorted((s for s in d["segments"] if s["mid"] is not None), key=lambda s: -s["mid"])
    cx, it = G["每 GW 資本支出：合計｜VR200"]["base"], G["每 GW 資本支出：IT 設備｜VR200"]["base"]
    top = [s for s in L3 if s["name"] != "伺服器組裝"][:3]
    mem = next(s for s in L3 if s["name"] == "記憶體")
    q = U["sh_nand"] / mem["mid"]
    out.append(f"<b>建 1 GW 約 ${cx:.0f}B，IT 設備占 {it / cx:.0%}</b>，其中最大的三個環節是" + "、".join(f"{s['name']} {s['mid']:.0%}" for s in top) + "。"
               + f"記憶體有近{'半' if 0.4 <= q < 0.55 else f'{q * 10:.0f} 成'}來自機架內 NAND，用量是假設值；取低值時記憶體只占 {U['sh_mem_lo']:.0%}。")
    # 3 哪些環節守得住
    pos = sorted(d["position"], key=lambda p: p["rank"])
    best = [p for p in pos if p["rank"] == 1]
    a, b, c = U["hbm_skh26"], U["hbm_skh28"], U["hbm_ss28"]
    t = ("<b>地位分數最高的，份額領先又在大金額環節</b>：" + "、".join(f"{p['name']}（{p['sub']}）" for p in best)
         + "。近獨占的是 ASML EUV 與台積電先進製程。")
    if b < a - 0.03:
        t += f"但領先會縮小：海力士 HBM 份額估由 {a:.0%} 降到 2028 年 {b:.0%}。"
    out.append(t)
    # 4 評價注意
    n = V["NVDA"]
    good = [p for p in pos if p["rank"] <= 10 and V[p["tk"]]["tier"] != "未上市"]
    k = lambda *ts: sum(V[p["tk"]]["tier"] in ts for p in good)
    b, sh, neu, gap = k("強力買進", "買進"), k("放空", "強力放空"), k("中立"), k("收支不足")
    c = d["score_corr"]
    t = (f"<b>地位強不等於便宜</b>：前十名（含並列）可評等的 {len(good)} 家中，{b} 家買進以上、{sh} 家放空以下、{neu} 家中立{f'、{gap} 家收支不足' if gap else ''}；"
         f"全部 {c['n']} 家的地位分數與空間{'幾乎無關' if abs(c['rho']) < 0.2 else '略有關聯' if abs(c['rho']) < 0.4 else '有關聯'}（等級相關 {'−' if c['rho'] < 0 else ''}{abs(c['rho']):.2f}）。")
    lean = {"只靠同業": "主要來自同業倍數", "只靠現金流折現": "主要來自現金流折現"}.get(n["legs"], f"兩法{n['legs']}")
    x, y = (("同業法", n["cmp_u"]), ("現金流折現", n["dcf_u"]))[::1 if n["cmp_u"] > n["dcf_u"] else -1]
    t += f"NVIDIA 的「{n['tier']}」{lean}：{x[0]} {pct(x[1])}，{y[0]}{'只有 ' if n['legs'].startswith('只靠') else ' '}{pct(y[1])}。"
    out.append(t)
    return out


def payback(G):
    """回本結論的措辭（地圖頁標題）：由首年、壽命期平均，以及兩個不利條件下的首年倍數決定。"""
    fy, life, hc, gb = (G[f"{k}｜VR200"] for k in ("首年營收 ÷ 年持有成本：區間", "壽命期平均營收 ÷ 年持有成本：區間", "首年營收 ÷ 年持有成本：持有成本在高端", "首年營收 ÷ 年持有成本：產能只等於 GB300"))
    risk = [w for w, r in (("成本偏高", hc), ("新機產能沒兌現", gb)) if r["lo"] < 1]
    if fy["lo"] >= 1:
        a = "基準成本下首年收得回；" + "或".join(risk) + "就不一定" if risk else "首年收得回，成本偏高或新機產能沒兌現時也收得回"
    else:
        a = "首年收不回當年成本" if fy["hi"] < 1 else "首年能否收回當年成本還不一定"
    return a + "，六年平均" + ("在回本線上下" if life["lo"] < 1 < life["hi"] else "也收得回" if life["lo"] >= 1 else "收不回")


def funding(G, U):
    """錢從哪裡來：把兩家模型商的年化營收放在建置規模旁邊（輸入全部是上游快照與模型成品的值）。"""
    rng, have = G["VR200 每 GW 年營收：2027 首年區間｜VR200"], U["oa_rr"] + U["ant_rr"]
    need = U["ai_gw26"] * G["每 GW 年經濟持有成本｜GB300"]["base"]
    return {"cap26": U["ai_cap26"], "need26": need, "have": have, "short": have < need, "gw26": U["ai_gw26"], "gw27": U["ai_gw27"],
            "sell_lo": U["ai_gw27"] * rng["lo"], "sell_hi": U["ai_gw27"] * rng["hi"]}


def spearman(xs, ys):
    """等級相關（同分取平均名次）。"""
    def rk(v):
        return [(sum(b < a for b in v) + sum(b <= a for b in v) + 1) / 2 for a in v]
    a, b = rk(xs), rk(ys)
    m = (len(a) + 1) / 2
    return sum((p - m) * (q - m) for p, q in zip(a, b)) / (sum((p - m) ** 2 for p in a) * sum((q - m) ** 2 for q in b)) ** 0.5


BOOKREF = re.compile(r"(?:[A-Za-z0-9_]+/)*(?:dist/)?\d{8}_([^/\s]+?)_v([\d._]+)\.xlsx(?:\s+(\w+)!)?")


def public_ref(s):
    """出處改成讀者看得懂的名稱：活頁簿寫「模型名 版號「頁名」頁 儲存格」，不寫資料夾與檔名。"""
    if not isinstance(s, str):
        return s
    s = BOOKREF.sub(lambda m: f"{m.group(1)} v{m.group(2).replace('_', '.')}" + (f"「{m.group(3)}」頁 " if m.group(3) else ""), s)
    return s.replace("，markets/prices/closes_latest.csv", "")


def pick_html(folder):
    """模型成品 HTML：有新版面（檔名含「個股模型」，2026-11-11 起收支型個股）就用新版面，否則用唯一的那份。"""
    fs = sorted(glob.glob(os.path.join(ROOT, folder, "dist", "*.html")))
    new = [f for f in fs if "個股模型" in os.path.basename(f)]
    return os.path.basename((new or fs)[0])


def _book_key(path):
    """資料活頁簿排序：先日期、再版號（v0.6.50 起改名 AI算力地圖；同日新舊檔名並存時不能只靠字串排序）。"""
    import re as _re
    b = os.path.basename(path)
    m = _re.match(r"(\d{8})_.*_v([\d.]+)\.xlsx$", b)
    return (m.group(1), tuple(int(x) for x in m.group(2).split("."))) if m else (b, ())


def rec5(u):
    """五級規則（與活頁簿 REC 公式相同）。"""
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

def recalc(path):
    tmp = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, path],
                   check=True, capture_output=True)
    out = os.path.join(tmp, os.path.basename(path))
    return out, tmp


def rows(ws):
    hdr = [c.value for c in ws[1]]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[0] is None:
            continue
        yield dict(zip(hdr, r))


def num(x):
    return x if isinstance(x, (int, float)) else None


def main():
    books = sorted((f for g in ("*_AI算力地圖_資料_*.xlsx", "*_AI投資地圖_資料_*.xlsx")  # v0.6.50 起新檔名；舊檔名仍認
                    for f in glob.glob(os.path.join(HERE, "dist", g))), key=_book_key)
    src = books[-1]
    calc, tmp = recalc(src)
    wb = openpyxl.load_workbook(calc, data_only=True)
    shutil.rmtree(tmp, ignore_errors=True)

    errors = []
    for ws in wb:
        for r in ws.iter_rows(values_only=True):
            for v in r:
                if isinstance(v, str) and (v.startswith("#") or v.startswith("Err:")):
                    errors.append((ws.title, v))
    if errors:
        raise SystemExit(f"活頁簿有錯誤值：{errors[:5]}")

    snap = json.load(open(UP.newest("markets/invest_map/data/tokenomics_snapshot_v*.json"),
                          encoding="utf-8"))["source"]
    cm = subprocess.run(["git", "-C", ROOT, "rev-parse", "--short", "HEAD"], capture_output=True, text=True).stdout.strip()

    up = {r[0]: r[1] for r in wb["上游"].iter_rows(min_row=2, values_only=True) if r[0]}
    pergw = {}
    for r in wb["每GW"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            pergw[f"{r[0]}｜{r[1]}"] = {"lo": num(r[2]), "base": num(r[3]), "hi": num(r[4]), "unit": r[5],
                                         "name": r[6], "cell": public_ref(r[7])}

    segments = [{"layer": d["層級"], "name": d["次產業"], "card": d["卡片說明"],
                 "mid": num(d["占 IT 比例（VR200）"]), "usd": num(d["每 GW 金額（VR200，$B）"]),
                 "mid_gb": num(d["占 IT 比例（GB300）"]), "usd_gb": num(d["每 GW 金額（GB300，$B）"]),
                 "gshare": num(d["級距用比例"]), "rule": str(d["分量分規則"]),
                 "irr": d["不可替代性（1–3）"], "vc": d["價值鏈分量分"], "basis": d["依據"]}
                for d in rows(wb["價值鏈"])]

    position = [{"tk": str(d["代號"]), "name": d["公司"], "layer": d["層級"], "seg": d["次產業"], "sub": d["子市場"],
                 "imp": d["公司重要性（1–3）"], "posn": d["市場位置（1–4）"], "basis": d["地位依據"], "tag": d["標記"],
                 "src": d["來源"], "asof": d["檢查日期"],
                 "irr_s": d["不可替代性分"], "pos_s": d["市場位置分"], "vc_s": d["價值鏈分量分"],
                 "score": d["地位分數"], "rank": d["排名"], "obs": OBS.get(str(d["代號"]), "")} for d in rows(wb["地位"])]

    prices = {str(d["代號"]): d for d in rows(wb["價格"])}
    sources = {}
    with open(os.path.join(HERE, "data", "prices.csv"), encoding="utf-8") as f:
        for d in csv.DictReader(f):
            sources[d["ticker"]] = d

    mx = json.load(open(os.path.join(HERE, "data", "models_extract.json"), encoding="utf-8"))
    MFOLDER, MFILE = {}, {}
    for tk_, v_ in mx.items():
        folder = v_["model"].split("/")[0] if "/" in v_["model"] else None
        if folder and glob.glob(os.path.join(ROOT, folder, "dist", "*.html")):
            MFOLDER[tk_] = folder
            MFILE[tk_] = pick_html(folder)
        else:
            MFILE[tk_] = os.path.basename(v_["model"])
    valuation = []
    for d in rows(wb["估值"]):
        tk = str(d["代號"])
        p = prices[tk]
        valuation.append({
            "tk": tk, "name": d["公司"], "layer": d["層級"], "seg": d["次產業"], "method": d["方法"],
            "ccy": p["幣別"], "price": num(d["採用價"]), "price_date": sources.get(tk, {}).get("date", p["模型價日期"]),  # v0.6.20：一律用最新收盤；取不到者退回模型價與其日期
            "price_src": sources.get(tk, {}).get("source", ""), "price_n": sources.get(tk, {}).get("sources_count", ""),
            "model_px": num(p["模型內現價"]), "model_date": p["模型價日期"], "move": num(d["模型價日以來漲跌"]),
            "flag": d["價格變動旗標"] or "",
            "last": num(p["最新外部收盤"]), "last_date": sources.get(tk, {}).get("date", ""),
            "status": STATUS.get(tk, ""), "obs": OBS.get(tk, ""),
            # v0.6.20：模型日（以模型現價）的上檔空間與五級評價，供對照
            "mup": (num(d["中心價"]) / num(p["模型內現價"]) - 1) if num(d["中心價"]) and num(p["模型內現價"]) else None,
            "mtier": rec5((num(d["中心價"]) / num(p["模型內現價"]) - 1)) if num(d["中心價"]) and num(p["模型內現價"]) else "",
            "center": num(d["中心價"]), "bear": num(d["悲觀情境價"]), "cu": num(d["中心空間"]), "bu": num(d["悲觀情境空間"]),
            "tier": d["最終分級"], "vtier": d["分級"],
            "mfolder": MFOLDER.get(tk), "mfile": MFILE.get(tk, ""),
            "gate": d["收支關卡"], "gbasis": d["收支口徑"], "glabel": d["收支列（模型）"] or "", "gseries": d["收支序列"] or "",
            "gsum": num(d["期間合計"]), "gmin": num(d["最小值"]), "gsrc": d["收支來源"] or "", "alt": num(d["對照口徑空間"]), "altlbl": d["對照口徑"] or "",
            "pe28": d["現價 ÷ 模型 FY2028 EPS（A／B／C）"] or "", "note": d["註記"] or "",
            "c1src": d["中心候選 1 來源"] or "", "c2src": d["中心候選 2 來源"] or "",
            "b1src": d["悲觀情境候選 1 來源"] or "", "b2src": d["悲觀情境候選 2 來源"] or "",
            "dcf_tp": num(d["DCF 目標價"]), "cmp_tp": num(d["同業目標價（進加權）"]), "cmp_un": num(d["同業目標價（未調整）"]),
            "dcf_u": num(d["DCF 空間"]), "cmp_u": num(d["同業空間"]), "mult": num(d["同業倍數調整"]), "legs": d["兩種方法"] or "",
            "rd": reading_txt(READ[tk], d["分級"]) if tk in READ else "", "rdc": READ[tk]["類別"] if tk in READ else "",
            "tier_un": d["不調整時評等"] or "", "edge": num(d["離評等門檻"]), "cap": d["倍數碰上下限"] or "", "coord": d["兩讀數評等"] or "",
            "cons": num(d["共識目標價"]), "dcfsame": d["悲觀 DCF 無資訊"] == "是", "gb": num(d["五年合計（US$B）"]),
            "gminy": num(d["最低一年"]), "gminl": d["最低一年年度"] or "",
            "tier6": d.get("上檔空間級距") or "", "recsrc": d.get("投資建議與上檔空間依據") or "",
        })

    valuation = [{k: public_ref(x) if k not in ("mfile", "mfolder") else x for k, x in v.items()} for v in valuation]
    nodes = [{"seg": d["次產業"], "order": d["次產業內優先序"], "name": d["公司"], "tk": str(d["代號"] or ""),
              "listing": d["掛牌"], "role": d["角色"] or "", "imp": d["供應鏈重要性（1–3）"],
              "pos": d["市場地位"] or "", "tag": d["標記"] or "", "status": d["研究狀態"] or ""}
             for d in rows(wb["地圖節點"])]

    params = {r[0]: r[1] for r in wb["參數"].iter_rows(min_row=2, values_only=True) if r[0]}

    data = {
        "meta": {"version": os.path.basename(src).split("_")[-1].replace(".xlsx", ""),
                 "book": os.path.basename(src), "tk_file": snap["file"], "tk_version": snap["version"],
                 "tk_commit": snap["commit"][:7], "cm_commit": cm, "built": BUILT,
                 "price_date": price_note(list(sources.values()), OBS, {p["tk"]: p["name"] for p in position}), "last_close_date": LAST_CLOSE, "rating_note": rating_note(valuation),
                 "sil_version": UP.SIL["source"]["version"], "wat_version": UP.WAT["source"]["version"], "sw_url": MAP_URL["軟體 AI 地圖"],
                 "pages": "https://yinchenchang.github.io/company-models/",
                 "private_models": {k: pick_html(k)
                                    for k in ("openai", "anthropic") if glob.glob(os.path.join(ROOT, k, "dist", "*.html"))}},
        "pergw": pergw, "segments": segments, "position": position, "valuation": valuation,
        "nodes": nodes, "params": params, "online_txt": online_txt(params["px_dt"]),
        "cross_map": CROSS, "observe": OBS, "up": up,
        "profiles": load_all(os.path.join(HERE, "profiles")),
        "models": model_files(valuation),
    }
    sc = {p["tk"]: p["score"] for p in position}
    pr = [(sc[v["tk"]], v["cu"]) for v in valuation if v["cu"] is not None]
    data["score_corr"] = {"n": len(pr), "rho": spearman(*zip(*pr))}
    data["fund"] = funding(pergw, up)
    data["lead"] = make_lead(data)
    data["payback"] = payback(pergw)
    miss = {k: v["missing"] for k, v in data["profiles"].items() if v["missing"]}
    if miss:
        print("警告：公司檔案缺少段落", miss)
    nop = [v["tk"] for v in valuation if v["tk"] not in data["profiles"]]
    if nop:
        print("警告：尚無公司檔案", nop)
    badx = sorted(set(CROSS) - {v["tk"] for v in valuation})
    if badx:
        raise SystemExit(f"data/cross_map.csv 有地圖上不存在的代號：{badx}")
    tpl = open(os.path.join(HERE, "template.html"), encoding="utf-8").read()
    # 造訪計數器網址（Google Apps Script 網頁應用程式；counter/endpoint.txt，空白＝不計數）
    ep = os.path.join(HERE, "counter", "endpoint.txt")
    cnt = open(ep, encoding="utf-8").read().strip() if os.path.exists(ep) else ""
    if cnt and not re.match(r"^https://script\.google\.com/macros/s/[\w-]+/exec$", cnt):
        raise SystemExit(f"counter/endpoint.txt 格式不對：{cnt}")
    pub = dict(data, valuation=[{k: x for k, x in v.items() if k not in PRIVATE} for v in valuation])
    html = tpl.replace("/*__DATA__*/null", json.dumps(pub, ensure_ascii=False)).replace('/*__COUNTER__*/""', json.dumps(cnt))
    out = os.path.join(HERE, "dist", "index.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(html)
    with open(os.path.join(HERE, "dist", "data.json"), "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print("寫出", out, f"（{len(valuation)} 檔估值、{len(position)} 檔地位、{len(nodes)} 個地圖節點）")


def model_files(valuation):
    """各公司模型成品 HTML（與抽數用的 xlsx 同名）：網站「我們的模型」分頁嵌入。
    GitHub Pages 上的路徑為 models/<資料夾>/<檔名>（publish_pages.sh 複製）；本機開 dist/index.html 時改用 repo 相對路徑。"""
    ROOT = os.path.dirname(os.path.dirname(HERE))
    ext = json.load(open(os.path.join(HERE, "data", "models_extract.json"), encoding="utf-8"))
    out = {}
    RP = reading_pages()
    for v in valuation:
        m = (ext.get(v["tk"]) or {}).get("model")
        if not m:
            continue
        h = os.path.splitext(m)[0] + ".html"
        alt = h.replace("收支模型", "個股模型")      # 收支型個股新版面（2026-11-11 Andy 認可）優先
        if alt != h and os.path.exists(os.path.join(ROOT, alt)):
            h = alt
        if not os.path.exists(os.path.join(ROOT, h)):
            print("警告：找不到模型 HTML", h)
            continue
        folder, _, fn = h.split("/", 2)
        stem = fn[:-5]
        mm = re.match(r"^(\d{8})_(.+?)_(v[\d._]+)$", stem)
        date, title, ver = (mm.group(1), mm.group(2), mm.group(3).replace("_", ".")) if mm else ("", stem, "")
        out[v["tk"]] = {"folder": folder, "file": fn, "title": title,
                        "date": f"{date[:4]}-{date[4:6]}-{date[6:]}" if date else "", "ver": ver,
                        "xlsx": os.path.basename(m)}
        if folder in RP:
            out[v["tk"]]["read"] = RP[folder]
    print(f"個股閱讀頁：{sum(1 for x in out.values() if 'read' in x)} 家接上（manifest {len(RP)} 頁）")
    return out


if __name__ == "__main__":
    main()
