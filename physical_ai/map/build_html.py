"""實體 AI 地圖 — 由資料活頁簿（LibreOffice 重算後的值）產生 dist/index.html（資料內嵌、可單檔開啟）與 dist/data.json。
網站只呈現活頁簿的值，不做計算（排序、篩選、繪圖除外）。
用法：python3 physical_ai/map/build_html.py
"""
import glob, json, os, re, shutil, subprocess, tempfile
import openpyxl
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import judge

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "markets", "invest_map"))   # 公司檔案解析程式三張地圖共用同一份（唯讀引用，不複製）
from profiles_md import load_all, public_text  # noqa: E402
CSS = os.path.join(ROOT, "markets", "invest_map", "template.html")   # 版面樣式沿用 AI 算力地圖（同一套 CSS 變數與元件）
BUILT = "2026-12-26"
CLOSE_DATE = "2026-12-25"
ALIAS = {"TSLA-EV": "TSLA", "300124-M": "300124", "1810-EV": "1810"}   # 同一公司多列：讀同一份模型（v0.7 起含匯川伺服列、小米汽車列）
PKEY = {"TSLA-EV": "TSLA", "TSLA-RT": "TSLA", "1810-EV": "1810", "300124-M": "300124"}   # 同一公司多列：讀同一份公司檔案


# 個股模型 HTML（tools/company_html 產生）：本專案模型發布到 gh-pages physical_ai/models/<資料夾>/；跨圖公司連 AI 算力地圖的 models/
MODEL_DIR = {"TSLA": "tesla", "6324": "harmonic_drive", "6268": "nabtesco", "2049": "hiwin", "6954": "fanuc", "6506": "yaskawa",
             "WAYMO": "waymo", "TSLA-RT": "tesla_robotaxi",
             "MBLY": "mobileye", "9660": "horizon", "PONY": "pony", "9880": "ubtech", "UNITREE": "unitree", "2590": "geekplus", "SYM": "symbotic", "1316": "nexteer", "6481": "thk", "688017": "leaderdrive", "6273": "smc", "6861": "keyence",
             "6383": "daifuku", "003021": "zhaowei", "WRD": "weride", "6471": "nsk", "NOVT": "novanta", "AUTO": "autostore", "KGX": "kion", "300124": "inovance", "601100": "hengli", "RRX": "regal_rexnord", "603501": "omnivision", "2382.HK": "sunny", "603667": "wuzhou", "603728": "moons", "002050": "sanhua", "601689": "tuopu", "002747": "estun", "2498": "robosense", "HSAI": "hesai",
             "SHA0": "schaeffler", "6594": "nidec", "688322": "orbbec", "002472": "shuanghuan", "9868": "xpeng", "2015": "li_auto", "011070": "lg_innotek", "277810": "rainbow_robotics", "3665": "bizlink", "603596": "bethel", "603662": "keli", "6474": "nachi", "4585": "techman", "454910": "doosan_robotics", "2432": "dobot", "2464": "mirle", "4576": "hiwin_mikro", "1504": "teco", "012330": "hyundai_mobis", "7012": "khi", "006400": "samsung_sdi", "373220": "lges", "OCDO": "ocado", "OUST": "ouster", "3008": "largan", "3406": "gseo", "1536": "hota", "1597": "chieftek", "002896": "zhongda", "603009": "beite", "300580": "bester", "300007": "hanwei",
             # 第五批（2026-12-07）
             "6758": "sony", "BIDU": "baidu", "1211": "byd", "005380": "hyundai_motor", "300750": "catl", "000333": "midea", "6902": "denso",
             # 第六批（2026-12-07）
             "1810": "xiaomi", "002475": "luxshare", "6752": "panasonic", "UBER": "uber"}
# 觀察名單（markets/prices/observe_list.csv；2026-12-19 起）：列保留、標「觀察」；停止每週換價與季報滾入
OBS = {}
_of = os.path.join(ROOT, "markets", "prices", "observe_list.csv")
if os.path.exists(_of):
    import csv as _csv
    OBS = {r["map_ticker"]: f"觀察名單（{r['since']} 起停止每週換價與季報滾入；價格停在 {r['map_close_date']} 收盤）"
           for r in _csv.DictReader(open(_of, encoding="utf-8")) if r["map"] == "實體 AI 地圖"}
CROSS = {"NVDA-C": "NVDA", "2330": "2330", "AMZN": "AMZN", "TER": "TER", "2308": "2308", "2317": "2317", "QCOM": "QCOM"}   # QCOM：2026-12-21 起讀 AI 算力地圖的 qualcomm/ 模型


def model_files():
    M = {}
    for tk, folder in MODEL_DIR.items():
        hs = sorted(glob.glob(os.path.join(ROOT, "physical_ai", folder, "dist", "*.html")))
        if not hs:
            continue
        h = os.path.basename(hs[-1]); m = re.match(r"(\d{4})(\d{2})(\d{2})_(.+)_(v[\d.]+)\.html$", h)
        x = h[:-5] + ".xlsx"
        if not os.path.exists(os.path.join(ROOT, "physical_ai", folder, "dist", x)):
            raise SystemExit(f"{folder}/dist/{h} 沒有同名 xlsx")
        M[tk] = dict(folder=folder, file=h, xlsx=x, title=m.group(4), date=f"{m.group(1)}-{m.group(2)}-{m.group(3)}", ver=m.group(5),
                     url=f"models/{folder}/{h}", local=f"../../{folder}/dist/{h}", home="實體 AI 地圖")
    inv = json.load(open(os.path.join(ROOT, "markets", "invest_map", "dist", "data.json"), encoding="utf-8"))
    for ptk, itk in CROSS.items():
        mm = (inv.get("models") or {}).get(itk)
        if mm:
            M[ptk] = dict(folder=mm["folder"], file=mm["file"], xlsx=mm["xlsx"], title=mm["title"], date=mm["date"], ver=mm["ver"],
                          url=f"../models/{mm['folder']}/{mm['file']}", local=f"../../../{mm['folder']}/dist/{mm['file']}", home="AI 算力地圖")
    sys.path.insert(0, os.path.join(ROOT, "markets", "stock_pages"))
    from pages import reading_pages      # 2026-12-17：有個股閱讀頁者，個股模型分頁改嵌閱讀頁
    RP = reading_pages()
    for k, m in M.items():
        if m["folder"] in RP:
            r = RP[m["folder"]]
            m["read"] = dict(r, url="../" + r["page"], local=f"../../../markets/stock_pages/site/{m['folder']}.html")
    print("個股閱讀頁接上：", sorted(k for k, m in M.items() if "read" in m))
    return M


def pub(o, key=None):
    """出處欄的檔案路徑換成讀者看得懂的名稱；站內連結與檔名欄（models）不動。"""
    if isinstance(o, dict):
        return {k: pub(v, k) for k, v in o.items()}
    if isinstance(o, list):
        return [pub(x, key) for x in o]
    if not isinstance(o, str):
        return o
    o = re.sub(r"(https?://[^\s；）]+)；(?:physical_ai|markets|tools)/[^；）]*", r"\1", o)      # 網址後面接的內部資料檔路徑不公開
    return re.sub(r"；每週換價 [^，；）]*", "；每週換價", public_text(o))


def recalc(path):
    tmp = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, path], check=True, capture_output=True)
    return os.path.join(tmp, os.path.basename(path)), tmp


def table(ws):
    rows = list(ws.iter_rows(values_only=True))
    hdr = rows[0]
    return [dict(zip(hdr, r)) for r in rows[1:] if r[0] is not None]


def main():
    book = sorted(glob.glob(os.path.join(HERE, "dist", "*_實體AI地圖_資料_*.xlsx")), key=lambda p: [int(x) for x in re.search(r"_v([\d.]+)\.xlsx$", p).group(1).split(".")])[-1]   # 版號用數字排序（v0.8.10 > v0.8.9）
    calc, tmp = recalc(book)
    wb = openpyxl.load_workbook(calc, data_only=True)
    shutil.rmtree(tmp, ignore_errors=True)
    errs = [(ws.title, v) for ws in wb for r in ws.iter_rows(values_only=True) for v in r
            if isinstance(v, str) and (v.startswith("#") or v.startswith("Err:"))]
    if errs:
        raise SystemExit(f"活頁簿有錯誤值：{errs[:5]}")
    ver = re.search(r"_(v[\d.]+)\.xlsx$", book).group(1)
    lines = {}
    for r in table(wb["線"]):
        L = lines.setdefault(r["線"], dict(code=r["線"], name=r["線名"], q=r["關鍵問題"], metrics=[]))
        L["metrics"].append(dict(lab=r["指標"], lo=r["低"], base=r["基準"], hi=r["高"], unit=r["單位"] or "", fmt=r["格式"], src=r["出處"], dirn=r["低高怎麼讀"] or "", note=r["補充"] or ""))
    sg = table(wb["次產業"])
    segs = [dict(code=r["代碼"], layer=r["層級"], name=r["次產業"], q=r["關鍵問題"], bom=r["人形 BOM 占比"], bom_src=r["占比出處"], share=r["占比說明"] or "", irr=r["不可替代性（1–3）"],
                 vc=r["價值鏈分量分"], basis=r["依據與標記"], line=r["所屬線"]) for r in sg]
    vals = {}
    for r in table(wb["估值"]):
        tw = r["台股不公開目標價"] == "是"
        vals[r["代號"]] = dict(map=r["主圖"], ccy=r["幣別"], tp=None if tw else r["目標價"], tp_src=None if tw else r["目標價出處"],
                              close=r["收盤"], close_date=str(r["收盤日"])[:10], close_src=r["收盤出處"], up=r["上檔空間"],
                              vtier=r["估值評等"], gate=r["收支關卡（情境 B 合計）"], gate_src=r["收支出處"], tier=r["最終分級"],
                              mpx=r["模型現價"], mpd=r["模型現價日"], mfile=r["模型檔"], tw=tw,
                              dcf_up=r["DCF 上檔"], cmp_up=r["同業法上檔"], dcf_w=r["DCF 權重"], dcf_tier=r["DCF 評等"], cmp_tier=r["同業法評等"], msrc=r["兩法出處"],
                              susp=r["暫停原因"], susp_date=str(r["暫停日期"] or "")[:10], conf=r["把握"], conf_tier=r["檢查時評等"], conf_why=r["把握原因"], conf_date=str(r["檢查日期"] or "")[:10], conf_new=r["檢查後變動"] or "", conf_new_date=str(r["變動日期"] or "")[:10],
                              up_src=f"資料活頁簿 {ver}｜估值頁：目標價 ÷ 收盤 − 1（目標價出處：{r['目標價出處']}）")
        v = vals[r["代號"]]
        v["mflag"] = judge.method_flag(v); v["near"] = r["最終分級"] != "暫停評等" and judge.near_line(v["up"])
        v["conf_moved"] = bool(v["conf"]) and v["conf_tier"] != v["tier"]      # 檢查之後換價，評等已經不同：當時的原因句不再適用，不顯示
        if v["conf_moved"]:
            v["conf_why"] = ""
    segv = {r["代號"]: dict(lo=r["低（情境 C）"], mid=r["中間情境（B）"], wacc=r["折現率"], kind=r["價值口徑"], base=r["三情境加權"], hi=r["高（情境 A）"], unit=r["單位"], note=r["說明"],
                           src=f"{r['出處低']}；{r['出處基準']}；{r['出處高']}；{r['出處中間']}", mfile=r["模型檔"]) for r in table(wb["分部"])}
    pos = []
    for r in table(wb["個股地位"]):
        tk = r["代號"]; k = ALIAS.get(tk, tk)
        v = vals.get(k); s = segv.get(tk)
        cross = "跨圖" in (r["地圖歸屬"] or "")
        tier = v["tier"] if v else ("未上市" if (s or str(r["市場"]).startswith("未上市")) else "未估值")
        pos.append(dict(tk=tk, name=r["公司"], mkt=r["市場"], asia=r["亞太掛牌"] == "是", layer=r["層級"], seg=r["次產業代碼"], segname=r["次產業"],
                        line=r["所屬線"], sub=r["子分類"], imp=r["公司重要性"], posn=r["市場位置"], irr_s=r["不可替代性分"], pos_s=r["市場位置分"],
                        vc_s=r["價值鏈分量分"], score=r["地位分數"], rank=r["排名"], mapnote=r["地圖歸屬"], cross=cross,
                        basis=r["地位依據"], tag=r["標記"], exp=r["實體 AI 營收曝險"], tier=tier, obs=OBS.get(tk, ""), val_key=k if v else None, seg_key=tk if s else None))
    groups = [dict(code=r["組別"], name=r["組名"], q=r["組關鍵問題"], line=str(r["線"]), subs=str(r["次產業代碼"]).split()) for r in table(wb["地圖分組"])]
    g_of = {sc: g["code"] for g in groups for sc in g["subs"]}
    for p in pos:
        p["grp"] = g_of[p["seg"]]
    profiles = load_all(os.path.join(HERE, "profiles"))
    need = {PKEY.get(p["tk"], p["tk"]) for p in pos if not p["cross"]}
    extra = sorted(set(profiles) - need)
    if extra:
        raise SystemExit(f"公司檔案多出不在地圖的代號：{extra}")
    miss_sec = {k: v["missing"] for k, v in profiles.items() if v["missing"]}
    if miss_sec:
        raise SystemExit(f"公司檔案缺章節：{miss_sec}")
    watch = table(wb["觀察名單"])
    tiers = {}
    seen = set()
    for p in pos:
        key = p["val_key"] or p["seg_key"] or p["tk"]
        if key in seen:
            continue
        seen.add(key); tiers[p["tier"]] = tiers.get(p["tier"], 0) + 1
    TH, MK, HC = table(wb["門檻"]), table(wb["市場2030"]), table(wb["人形試算"])
    HC = [dict(key=r["key"], name=r["情形"], prod=r["2026 年相對生產力"], sup=r["2026 年一人看幾台"], year=r["達到門檻年份"], vals={int(k): v for k, v in r.items() if str(k).isdigit()}) for r in HC]
    for t in TH:
        t["line"] = str(t["line"])
    allm = [m for l in lines.values() for m in l["metrics"]]

    def ln(frag):
        hit = [m for m in allm if frag in m["lab"]]
        if len(hit) != 1:
            raise SystemExit(f"導讀要用的指標「{frag}」找到 {len(hit)} 項")
        return hit[0]
    extra = {r["代號"]: r for r in table(wb["補充數字"])}
    lead, concl = judge.texts(TH, MK, HC, ln, int(BUILT[:4]), extra, {r["年"]: r["每付費英里全成本（基準）"] for r in table(wb["Cybercab成本"])})
    for k, t in concl.items():
        lines[k]["concl"] = t
    lead.append(judge.rating_lead(vals))
    best = {}
    for p in sorted(pos, key=lambda p: -p["score"]):
        if p["val_key"]:
            best.setdefault(p["val_key"], re.sub(r"（.*$", "", p["name"]))
    prm = {r["名稱"]: r["值"] for r in table(wb["參數"])}
    data = dict(extra=extra, lead=lead, invest_lead=judge.invest_texts(vals, best), thresholds=TH, market=MK, hum_rough=judge.hum_rough(ln), hum_cases=HC, params=prm, meta=dict(version=ver, book=f"實體 AI 地圖資料活頁簿 {ver}", built=BUILT, close_date=CLOSE_DATE,
                          price_note=f"上市公司用各代號最近一個交易日收盤（最新 {CLOSE_DATE}；Yahoo Finance 日線，每週換價）；上檔空間＝最新一份模型目標價 ÷ 最新收盤 − 1。台股只顯示上檔空間與評等，不顯示目標價。", near=judge.NEAR,
                          tiers=tiers, n_pos=len(pos), n_cross=sum(p["cross"] for p in pos), n_prof=len(profiles), n_prof_need=len(need)),
                lines=list(lines.values()), models=model_files(), groups=groups, pkey=PKEY, profiles=profiles, segments=segs, positions=pos, valuation=vals, segvals=segv, watch=watch)
    data = {k: v if k in ("models", "profiles", "pkey") else pub(v) for k, v in data.items()}
    js = json.dumps(data, ensure_ascii=False, default=str)
    json.dump(data, open(os.path.join(HERE, "dist", "data.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    raw = open(CSS, encoding="utf-8").read()
    a, b = raw.index("/* ===== Nomics 閱讀頁風格（"), raw.index("/* ===== Nomics 閱讀頁風格 結束 ===== */")
    skin = re.sub(r"/\*.*?\*/", "", raw[a:b], flags=re.S)   # 2026-12-17 Nomics 風格覆寫段：放在本頁自有樣式之後，才會蓋過本頁的舊樣式
    css = re.sub(r"/\*.*?\*/", "", raw[raw.index("<style>"):a], flags=re.S)  # 只取樣式（去註解：原檔註解含規格來源）
    tpl = open(os.path.join(HERE, "template.html"), encoding="utf-8").read()
    html = tpl.replace("/*CSS*/", css).replace("</style>", skin + "</style>", 1).replace("/*DATA*/", js.replace("</", "<\\/"))
    open(os.path.join(HERE, "dist", "index.html"), "w", encoding="utf-8").write(html)
    print("index.html", len(html), "tiers", tiers, "跨圖", data["meta"]["n_cross"], "公司檔案", len(profiles), "/", len(need))


if __name__ == "__main__":
    main()
