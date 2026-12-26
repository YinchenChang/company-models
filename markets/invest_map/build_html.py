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

SEG_MODELS = ("MSFT", "GOOGL", "AMZN", "ORCL")  # v0.6：依個股模型原則重建，現價與日期取模型
import tempfile

import openpyxl

from profiles_md import load_all
import sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "stock_pages"))
from pages import reading_pages   # 個股閱讀頁（2026-12-17 起地圖的個股模型分頁改嵌閱讀頁）

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))


# v0.6.19：頁首日期改在此集中維護（原本寫死在 data 組裝處，換版時漏改）
BUILT = "2026-12-26"
PRICE_NOTE = ("上市公司一律用 2026-12-25 收盤（Yahoo Finance；每週六自動更新，tools/weekly_px）；硬體供應鏈個股模型的現價、同業報價與目標價同步以該收盤重算（模型價與收盤同日）；算力買賣方模型的換價接入前，上檔空間仍以最新收盤計（模型目標價 ÷ 最新收盤 − 1）；例外：000660（2026-12-24）、00100（2026-12-24）、005930（2026-12-24）、02513（2026-12-24）、042700（2026-12-24）、2301（2026-12-24）、2303（2026-12-24）、2308（2026-12-24）、2317（2026-12-24）、2330（2026-12-24）、2345（2026-12-24）、2368（2026-12-24）、2382（2026-12-24）、2383（2026-12-24）、2449（2026-12-24）、2454（2026-12-24）、3017（2026-12-24）、3037（2026-12-24）、3189（2026-12-24）、3231（2026-12-24）、3324（2026-12-24）、3443（2026-12-24）、3653（2026-12-24）、3661（2026-12-24）、3702（2026-12-24）、3711（2026-12-24）、5347（2026-12-24）、6223（2026-12-24）、6274（2026-12-24）、6669（2026-12-24）、8046（2026-12-24）、8996（2026-12-24）、ABBN（2026-12-23）、ALAB（2026-12-24）、AMAT（2026-12-24）、AMD（2026-12-24）、AMKR（2026-12-24）、AMZN（2026-12-24）、ANET（2026-12-24）、APH（2026-12-24）、ARM（2026-12-24）、ASML（2026-12-24）、AVGO（2026-12-24）、Anthropic（2026-12-24）、CBRS（2026-12-24）、CLS（2026-12-24）、COHR（2026-12-24）、CRDO（2026-12-24）、CRWV（2026-12-24）、DELL（2026-12-24）、FN（2026-12-24）、GOOGL（2026-12-24）、INTC（2026-12-24）、KLAC（2026-12-24）、LITE（2026-12-24）、LRCX（2026-12-24）、META（2026-12-24）、MRVL（2026-12-24）、MSFT（2026-12-24）、MU（2026-12-24）、NBIS（2026-12-24）、NVDA（2026-12-24）、ORCL（2026-12-24）、QCOM（2026-12-24）、SMCI（2026-12-24）、SNDK（2026-12-24）、SPCX（2026-12-24）、TER（2026-12-24）、VRT（2026-12-24） 當週收盤未取得或待確認（自動隔離），沿用括號內日期的收盤；觀察名單 7729、BESI、GFS、WYFI 停止每週換價（2026-12-19 起），收盤停在列入名單當週")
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

# v0.6.52：跨圖標註（data/cross_map.csv）——重複個股主圖＝持有個股模型的專案所屬地圖；
# 本地圖為主圖、實體 AI 地圖照列者加註「另見實體 AI 地圖（跨圖）」並連到該圖（v0.6.55）。不影響估值與評等。
CROSS = {}
_cf = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "cross_map.csv")
if os.path.exists(_cf):
    with open(_cf, encoding="utf-8") as _f:
        CROSS = {r["ticker"]: {"map": r["另見地圖"], "row": r["實體AI列代號"], "seg": r["實體AI次產業"],
                               "rule": r["地圖歸屬原文"], "note": r["說明"], "src": r["來源"],
                               "url": "physical_ai/", "status": ""}  # v0.6.55：實體 AI 地圖 v0.1 在 gh-pages physical_ai/（v0.2 起；physical/ 為轉址頁），標籤連過去（該頁無個股錨點，連頁首）
                 for r in csv.DictReader(_f)}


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

    snap = json.load(open(sorted(glob.glob(os.path.join(HERE, "data", "tokenomics_snapshot_v*.json")))[-1],
                          encoding="utf-8"))["source"]
    cm = subprocess.run(["git", "-C", ROOT, "rev-parse", "--short", "HEAD"], capture_output=True, text=True).stdout.strip()

    pergw = {}
    for r in wb["每GW"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            pergw[f"{r[0]}｜{r[1]}"] = {"lo": num(r[2]), "base": num(r[3]), "hi": num(r[4]), "unit": r[5],
                                         "name": r[6], "cell": r[7]}

    segments = [{"layer": d["層級"], "name": d["次產業"], "share": d["占 AI IT 資本支出"],
                 "mid": num(d["比例中值"]), "usd": num(d["每 GW 金額（GB300，$B）"]),
                 "irr": d["不可替代性（1–3）"], "vc": d["價值鏈分量分"], "basis": d["依據"]}
                for d in rows(wb["價值鏈"])]

    position = [{"tk": str(d["代號"]), "name": d["公司"], "layer": d["層級"], "seg": d["次產業"],
                 "imp": d["公司重要性（1–3）"], "posn": d["市場位置（1–4）"], "basis": d["地位依據"], "tag": d["標記"],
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
            "tier6": d.get("上檔空間級距") or "", "recsrc": d.get("投資建議與上檔空間依據") or "",
        })

    nodes = [{"seg": d["次產業"], "order": d["次產業內優先序"], "name": d["公司"], "tk": str(d["代號"] or ""),
              "listing": d["掛牌"], "role": d["角色"] or "", "imp": d["供應鏈重要性（1–3）"],
              "pos": d["市場地位"] or "", "tag": d["標記"] or "", "status": d["研究狀態"] or ""}
             for d in rows(wb["地圖節點"])]

    params = {r[0]: r[1] for r in wb["參數"].iter_rows(min_row=2, values_only=True) if r[0]}

    data = {
        "meta": {"version": os.path.basename(src).split("_")[-1].replace(".xlsx", ""),
                 "book": os.path.basename(src), "tk_file": snap["file"], "tk_version": snap["version"],
                 "tk_commit": snap["commit"][:7], "cm_commit": cm, "built": BUILT,
                 "price_date": PRICE_NOTE, "last_close_date": LAST_CLOSE,
                 "pages": "https://yinchenchang.github.io/company-models/",
                 "private_models": {k: pick_html(k)
                                    for k in ("openai", "anthropic") if glob.glob(os.path.join(ROOT, k, "dist", "*.html"))}},
        "pergw": pergw, "segments": segments, "position": position, "valuation": valuation,
        "nodes": nodes, "params": params,
        "cross_map": CROSS, "observe": OBS,
        "profiles": load_all(os.path.join(HERE, "profiles")),
        "models": model_files(valuation),
    }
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
    html = tpl.replace("/*__DATA__*/null", json.dumps(data, ensure_ascii=False)).replace('/*__COUNTER__*/""', json.dumps(cnt))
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
