"""AI 軟體地圖核對（交付前必跑）。
(1) 每家評等、投資建議、加權目標價等於模型成品值（重讀記錄的儲存格，並確認引用的是 dist/ 最新成品）；
(2) 次產業與公司數等於地位活頁簿（LibreOffice 重算後）；單位經濟數字等於重算後成品；
(3) 網頁無外部網址（模型連結為站內相對路徑）、無錯誤值字樣；
(4) 不含個人情境字樣；頁面骨架（lang、charset、viewport、站際切換、不用 .tab）。
用法：python3 software_ai/map/check_map.py   （全部通過結束碼 0）
"""
import csv
import glob
import zipfile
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
sys.path.insert(0, HERE)
FAIL = []


def ok(cond, msg):
    print(("OK   " if cond else "FAIL ") + msg)
    if not cond:
        FAIL.append(msg)


def recalc(path, tmp):
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, path], check=True, capture_output=True)
    return openpyxl.load_workbook(os.path.join(tmp, os.path.basename(path)), data_only=True)


def cellval(path, ref):
    sh, c = ref.split("!")
    return openpyxl.load_workbook(path, data_only=True)[sh][c].value


def main():
    html = open(os.path.join(HERE, "dist", "index.html"), encoding="utf-8").read()
    data = json.load(open(os.path.join(HERE, "dist", "data.json"), encoding="utf-8"))
    ext = json.load(open(os.path.join(HERE, "data", "models_extract.json"), encoding="utf-8"))
    m = re.search(r"const D = (.*?);\nconst DASH", html, re.S)
    ok(m is not None and json.loads(m.group(1)) == data, "index.html 內嵌資料等於 data.json")

    # ---- (1) 模型值 ----
    import extract_models as E
    # 現價幣別對每週收盤檔（2026-12-23：阿里巴巴、SAP 曾沿用相對倍數檔幣別，頁面把港元、歐元標成美元）
    px_file = sorted(glob.glob(os.path.join(ROOT, "software_ai", "data", "px", "closes_*.csv")))[-1]
    with open(px_file, encoding="utf-8-sig") as f:
        px_rows = [(r["幣別"], float(r["收盤價"])) for r in csv.DictReader(f)]
    wrong, seen = [], 0
    for tk, mm in data["models"].items():
        if mm["status"] != "ok" or not mm.get("price"):
            continue
        cand = {c for c, v in px_rows if abs(v / mm["price"]["value"] - 1) < 1e-6}      # 收盤價相同的列
        seen += bool(cand)
        if not mm.get("ccy") or (cand and mm["ccy"] not in cand):
            wrong.append((tk, mm.get("ccy"), sorted(cand)))
    ok(not wrong, f"現價幣別與收盤檔 {os.path.basename(px_file)} 一致（對到 {seen} 家）{wrong if wrong else ''}")
    for tk, mm in data["models"].items():
        x = ext["models"][tk]
        latest = E.latest(x["folder"], "xlsx")
        if mm["status"] != "ok":
            ok(latest is None, f"{tk} 無現行成品且 dist/ 確實沒有（狀態：{mm['status']}）")
            continue
        ok(latest is not None and E.rel(latest[0]) == x["xlsx"], f"{tk} 引用的是 dist/ 最新成品 {x['xlsx'].split('/')[-1]}")
        path = os.path.join(ROOT, x["xlsx"])
        if not os.path.exists(path):
            ok(False, f"{tk} 抽數時的成品已不在（模型剛改版？重跑 extract_models.py 與 build_html.py）")
            continue
        for key, lab in (("tp", "目標價"), ("rec", "投資建議"), ("rating", "評等")):
            o = mm.get(key)
            if o is None:
                ok(False, f"{tk} {key} 缺值")
                continue
            ws = openpyxl.load_workbook(path, data_only=True)[o["cell"].split("!")[0]]
            c = o["cell"].split("!")[1]
            v = ws[c].value
            lbl = str(ws.cell(ws[c].row, 1).value)
            same = (abs(v - o["value"]) < 1e-9) if isinstance(v, (int, float)) else v == o["value"]
            ok(same and lab in lbl, f"{tk} {key}：頁面 {o['value'] if not isinstance(o['value'], float) else round(o['value'], 4)} = 模型 {o['cell']}（{lbl[:22]}）")
        for key in ("dcf", "comp", "upside", "price"):
            o = mm.get(key)
            if o:
                v = cellval(path, o["cell"])
                ok(isinstance(v, (int, float)) and abs(v - o["value"]) < 1e-9, f"{tk} {key} = {o['cell']}")
        if mm.get("rec") and mm.get("rating"):
            ok(mm["rec"]["value"] in ("強力買進", "買進", "中立", "放空", "強力放空", "收支不足"), f"{tk} 投資建議在六級內")

    # ---- (2) 地位活頁簿與單位經濟 ----
    # 需要 LibreOffice 重算；CI 執行環境若沒有 soffice，本段略過並明示（本機建置與發布腳本皆會跑完整版）
    if not shutil.which("soffice"):
        print("SKIP 地位活頁簿與單位經濟重算比對：找不到 soffice（CI 環境）；本機與發布前必跑")
    tmp = tempfile.mkdtemp()
    try:
      if shutil.which("soffice"):
          books = sorted(glob.glob(os.path.join(HERE, "dist", "AI軟體地圖_產業地位_v*.xlsx")))
          ok(os.path.basename(books[-1]) == data["meta"]["position_book"], "地圖使用最新地位活頁簿")
          wb = recalc(books[-1], tmp)
          subs = [r for r in wb["層級與次產業"].iter_rows(min_row=2, values_only=True) if r[0] and r[2] and r[1]]
          ok(len(subs) == len(data["subs"]), f"次產業數 {len(data['subs'])} = 活頁簿 {len(subs)}")
          ok([r[0] for r in subs] == [s["code"] for s in data["subs"]] and [r[2] for r in subs] == [s["name"] for s in data["subs"]], "次產業代碼與名稱順序一致")
          stocks = [r for r in wb["個股地位"].iter_rows(min_row=2, values_only=True) if r[0]]
          ok(len(stocks) == len(data["position"]), f"公司數 {len(data['position'])} = 活頁簿 {len(stocks)}")
          for r, s in zip(subs, data["subs"]):
              n = sum(1 for t in stocks if t[5] == r[0])
              ok(n == s["n"] == len(s["companies"]) == r[11], f"{r[0]} 覆蓋公司數 頁面 {s['n']} = 個股列 {n} = 活頁簿欄 {r[11]}")
          ok(sum(s["n"] for s in data["subs"]) == len(stocks), "各次產業公司數加總 = 個股列數")
          sc = {(t[0], t[5]): t[16] for t in stocks}
          ok(all(abs(sc[(p["tk"], p["sub"])] - p["score"]) < 1e-9 for p in data["position"]), "每列地位分數 = 活頁簿")
          if data["ue"]:
              ueb = recalc(os.path.join(ROOT, "software_ai", "unit_economics", "dist", data["ue"]["file_name"]), tmp)
              bad = 0
              for a in data["ue"]["archetypes"]:
                  for k in ("netr", "gm", "infsh"):
                      for y, o in a.get(k, {}).items():
                          sh, c = o["cell"].split("!")
                          if abs(ueb[sh][c].value - o["value"]) > 1e-9:
                              bad += 1
              for s in data["ue"]["subs"]:
                  for k in ("net", "xfer", "base", "netsh"):
                      for y, o in s.get(k, {}).items():
                          sh, c = o["cell"].split("!")
                          if abs(ueb[sh][c].value - o["value"]) > 1e-9:
                              bad += 1
              ok(bad == 0, "單位經濟頁面數字 = 重算後成品（不符 %d 格）" % bad)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    # ---- (2b) v0.2：每家模型帶出的地位與分級、公司檔案 ----
    pos1 = {}
    for p in data["position"]:
        pos1.setdefault(p["tk"], p)
    pf = data.get("profiles", {})
    for tk, mm in data["models"].items():
        ok(mm["score"] == pos1[tk]["score"] and mm["rank_all"] == pos1[tk]["rank_all"], f"{tk} 地位分數與排名 = 地位表")
        if mm["status"] == "ok":
            ok(mm["tier"] == mm["rec"]["value"], f"{tk} 分級 = 模型投資建議")
            ok(tk in pf and not pf[tk]["missing"], f"{tk} 有公司檔案且章節齊全")
    # ---- (2c) 2026-12-26：導讀、把握、兩種方法、占營收比、單位經濟閉合 ----
    M = {tk: m for tk, m in data["models"].items() if m["status"] == "ok"}
    from collections import Counter
    tier = Counter(m["tier"] for m in M.values())
    buy, sell = tier["強力買進"] + tier["買進"], tier["放空"] + tier["強力放空"]
    ok(buy + sell + tier["中立"] + tier["收支不足"] == len(M), f"評等家數加總 = 有模型家數 {len(M)}")
    dr = lambda u: 1 if u > 0.25 else -1 if u < -0.25 else 0
    kinds, bad = {}, []
    for tk, m in M.items():
        x, y = dr(m["dcf"]["value"] / m["price"]["value"] - 1), dr(m["comp"]["value"] / m["price"]["value"] - 1)
        kinds[tk] = "都是中立" if x == 0 and y == 0 else "方向相同" if x == y else "一買一空" if x == -y else "只有一種有方向"
        if m["methods"]["kind"] != kinds[tk]:
            bad.append(tk)
    ok(not bad, f"兩種方法分類重算相符 {dict(Counter(kinds.values()))}{bad if bad else ''}")
    L3 = data["lead"][2]["t"]
    ok(len(data["lead"]) == 3 and f"買進以上 {buy} 家、放空以下 {sell} 家" in L3, "導讀第三點家數 = 重算")
    too = [len(x["h"] + x["t"]) for x in data["lead"]]
    ok(max(too) <= 150, f"導讀每點不超過 150 字 {too}")
    with open(os.path.join(HERE, "data", "confidence.csv"), encoding="utf-8-sig") as f:
        cf = {r["代號"]: r for r in csv.DictReader(f)}
    ok(all(k in M for k in cf), f"把握程度名單 {len(cf)} 家都在模型內")
    ok(all(re.fullmatch(r"\d{4}-\d\d-\d\d", r["檢查日期"]) and r["把握程度"] in ("可以依據", "還不能判斷") for r in cf.values()), "把握程度皆附檢查日期且分級有效")
    good = [tk for tk, m in M.items() if m["conf"]["level"] == "可以依據"]
    ok(all(cf[tk]["把握程度"] == "可以依據" and cf[tk]["檢查時評等"] == M[tk]["tier"] for tk in good), "「可以依據」只用在檢查後評等沒有改變的公司")
    ok(sum(data["conf_levels"].values()) == len(M) and data["conf_levels"]["可以依據"] == len(good) and f"可以依據的 {len(good)} 家" in L3, "把握三類加總 = 有模型家數，且與導讀一致")
    dirn = [tk for tk, m in M.items() if m["tier"] in ("強力買進", "買進", "放空", "強力放空")]
    seen_n = sum(1 for tk in dirn if tk in cf)
    ok(f"查過 {seen_n} 家" in L3 and (f"另外 {len(dirn) - seen_n} 家還沒查" in L3 or len(dirn) == seen_n) and f"買進與放空共 {len(dirn)} 家：{seen_n} 家查過" in data["conf_note"], f"有方向的 {len(dirn)} 家：已查 {seen_n} 家，導讀與可投資性頁首一致")
    ok(not any(tk in good for tk in dirn) or "都還不能依據" not in L3 + data["conf_note"], "「都還不能依據」只在沒有任何買進或放空可依據時出現")
    bad = []
    for tk, m in M.items():
        a = m.get("ai_net")
        if not a:
            bad.append(tk)
            continue
        w = openpyxl.load_workbook(os.path.join(ROOT, ext["models"][tk]["xlsx"]), data_only=True)
        rd = lambda ref: w[ref.split("!")[0]][ref.split("!")[1]].value
        if any(abs(rd(c) - v) > 1e-9 for c, v in zip(a["cells"], a["values"])) or any(abs(rd(c) - v) > 1e-6 for c, v in zip(a["rev"]["cells"], a["rev"]["values"])) \
                or any(abs(p - v / r) > 1e-12 for p, v, r in zip(m["ai_pct"], a["values"], a["rev"]["values"])) or not a.get("basis"):
            bad.append(tk)
    ok(not bad, f"AI 淨效果占營收：金額與營收 = 模型儲存格、皆有口徑{bad if bad else ''}")
    ok(all(m["ai_pct"][0] >= m["ai_pct"][1] >= m["ai_pct"][2] for m in M.values()), "AI 淨效果 順利 ≥ 基準 ≥ 不如預期")
    for s in data["subs"]:
        v = [M[c["tk"]]["ai_pct"][1] for c in s["companies"] if c["tk"] in M]
        ok((s["b_pos"], s["b_neg"], s["b_flat"]) == (sum(x > 0.01 for x in v), sum(x < -0.01 for x in v), sum(abs(x) <= 0.01 for x in v)) and s["b_pos"] + s["b_neg"] + s["b_flat"] == len(v) and s["question"] and s["answer"] and s["evidence"], f"{s['code']} 有關鍵問題、答案、依據，正、負、接近零家數（±1% 為界）相符")
    # AI 方向標籤：依 direction.py 的規則，由模型讀數與 ai_direction.csv 重算
    import direction as DR
    EV = DR.evidence()
    P1 = {p["tk"]: p for p in data["position"]}
    alias = {"0700-ADS": "0700-GAM"}
    bad = []
    for p in data["position"]:
        base = M[p["tk"]]["ai_pct"][1] if p["tk"] in M else M[alias[p["tk"]]]["ai_pct"][1] if p["tk"] in alias else None
        r = DR.company(base, EV.get(p["tk"]))
        if (p["ai"], p["ai_lean"]) != (r["label"], r["lean"]) or (p["ai"] in ("受益", "侵蝕")) != (base is not None and abs(base) > 0.01 and {"正": 1, "負": -1}.get(EV[p["tk"]]["實績方向"], 0) * base > 0):
            bad.append(p["tk"])
    for s in data["subs"]:
        r = DR.subsector([(P1[c["tk"]]["ai"], M[c["tk"]]["ai_pct"][1]) for c in s["companies"] if c["tk"] in M])
        if (s["ai"], s["ai_lean"]) != (r["label"], r["lean"]):
            bad.append(s["code"])
        if "模型的基準都" in s["answer"] and s["b_pos"] and s["b_neg"] + s["b_flat"]:
            bad.append(s["code"] + "（答案寫「都」但正負不一致）")
    ok(not bad and set(EV) <= set(P1), f"AI 方向：只有模型與實績同向才標受益或侵蝕（公司 {dict(Counter(p['ai'] for p in data['position']))}）{bad if bad else ''}")
    # 頁面顯示的標籤：不得再出現沒說明的「分歧」；與判定、模型讀數、實績方向一致；每列只屬一類
    L = data["ai_labels"]
    want = {("+", "看不出"): "可能受益，尚未證實", ("-", "看不出"): "可能流失，尚未證實", ("+", "正"): "受益", ("-", "負"): "侵蝕", ("-", "正"): "估算流失，但 AI 收入在成長", ("+", "負"): "估算受益，但業務在縮小"}
    bad = []
    for p in data["position"]:
        b = p["ai_base"]
        w = "未評" if b is None else "影響接近零" if abs(b) <= 0.01 else want[("+" if b > 0 else "-", p["ai_ev_dir"])]
        if p["ai_show"] != w or w not in L["co"]:
            bad.append(p["tk"])
    for s in data["subs"]:
        r = [(P1[c["tk"]]["ai"], P1[c["tk"]]["ai_base"]) for c in s["companies"] if c["tk"] in M]
        if (s["ai_show"], s["ai_note"]) != DR.subsector_show(r) or s["ai_show"] not in L["sub"] or (len(r) == 1) != (s["ai_note"] == "只有一家" or s["ai_show"] == "只有一家，無法判斷"):
            bad.append(s["code"])
        if s["ai_show"] == "可能流失，尚未證實" and s["b_neg"] * 2 < len(r):
            bad.append(s["code"] + "（標可能流失但估算為負的不到一半）")
    ok(not bad and all(x in L["cls"] for x in L["co"] + L["sub"]) and "${esc(x.ai)}" not in html, f"顯示標籤 = 模型讀數（±1%）× 實績方向（次產業 {dict(Counter(s['ai_show'] for s in data['subs']))}）{bad if bad else ''}")
    # 導讀第一、二點的家數由模型重算（與標籤同一把尺：±1%）
    sg = lambda x: 1 if x > 0.01 else -1 if x < -0.01 else 0
    grp = lambda codes, k: [sg(M[c["tk"]]["ai_pct"][k]) for s in data["subs"] if s["code"] in codes for c in s["companies"] if c["tk"] in M]
    win = [s["code"] for s in data["subs"] if s["ai"] == "受益"]
    g1, g2 = grp(win, 1), grp(win, 2)
    ok(not win or f"{len(g1)} 家有 {g1.count(1)} 家為正" in data["lead"][0]["t"] and f"情境轉差剩 {g2.count(1)} 家" in data["lead"][0]["t"], "導讀第一點家數 = 重算")
    s1, s2 = grp(("DEV", "CRM", "ERP", "HCM", "WFL", "PRD"), 1), grp(("ITS", "BPO", "AGY"), 1)
    ok(f"前者 {s1.count(-1)}／{len(s1)} 家、後者 {s2.count(-1)}／{len(s2)} 家" in data["lead"][1]["t"], "導讀第二點家數 = 重算")
    with open(os.path.join(HERE, "data", "lead_facts.csv"), encoding="utf-8-sig") as f:
        lf = list(csv.DictReader(f))
    ans = json.dumps([(s["answer"], s["evidence"]) for s in data["subs"]], ensure_ascii=False)
    ok(all(f"{r['說明']} {r['數值']}%" in ans or f"{r['說明']}{r['數值']}%" in ans.replace(" ", "") for r in lf if r["單位"] == "%"), "導讀引用的實績與次產業卡片的依據一致")
    bad = [tk for tk, m in M.items() if abs(cellval(os.path.join(ROOT, ext["models"][tk]["xlsx"]), m["rel_used"]["cell"]) - m["rel_used"]["value"]) > 1e-9]
    ok(not bad, f"同業比較採用的倍數 = 模型儲存格（{len(M)} 家）{bad if bad else ''}")
    U = data["ue"]
    ok(U["it_total2030"]["lo"]["value"] <= U["totals"]["net"]["2030"] <= U["it_total2030"]["hi"]["value"], "只改一個 IT 服務假設的合計區間包含基準")
    ok(all(abs(s["incr"][y]["value"] - s["eros"][y]["value"] - s["inf"][y]["value"] - s["net"][y]["value"]) < 1e-6 for s in U["subs"] for y in U["years"]), "單位經濟：新營收 − 侵蝕 − 推論成本 = 淨效果")
    ok(all(a["sens2030"]["lo"]["value"] <= a["netr"]["2030"]["value"] <= a["sens2030"]["hi"]["value"] for a in U["archetypes"]), "單位經濟區間：低 ≤ 基準 ≤ 高")
    at = Counter(p["model_at"]["k"] for p in data["position"])
    ok(sum(at.values()) == len(data["position"]) and at["own"] == len(M) and f"{len(data['position']) - at['none']}／{len(data['position'])}" in data["kpis"][1]["v"], f"模型位置分類加總 = 列數 {dict(at)}")
    ad = ext["adoptonomics"]
    w = openpyxl.load_workbook(os.path.join(ROOT, ad["file"]), data_only=True)
    ref = ad["median"]["cell"]
    ok(abs(w[ref.split("!")[0]][ref.split("!")[1]].value - U["adopt"]["median"]) < 1e-9, "AI 營收占比中位數 = Adoptonomics 成品")
    vis = json.dumps({k: data[k] for k in ("lead", "kpis", "conf_note", "limits", "dcf_notes", "dcf_spec", "rating_bands")} | {"s": [(s["answer"], s["evidence"], s["question"]) for s in data["subs"]], "c": [m["conf"]["why"] for m in M.values()], "p": [p["basis"] for p in data["position"]]}, ensure_ascii=False)
    ok(not re.search(r"工作單|software_ai/|physical_ai/|AI供應鏈|\.py|\.md", vis), "可見文字不含工作單、檔案路徑與內部專案名")
    # 頁面資料不帶 repo 路徑與內部工作用語（站內連結欄位與外部網址除外）
    def strs(o, key=""):
        if isinstance(o, dict):
            for k, v in o.items():
                yield from strs(v, k)
        elif isinstance(o, list):
            for v in o:
                yield from strs(v, key)
        elif isinstance(o, str) and key not in ("href", "link", "url", "page"):
            yield o
    PATH = re.compile(r"(?<![\w.])(?:software_ai|physical_ai|markets|lines|dist|data|docs|tools|profiles)/[\w.\-]*|\b[\w\-]+\.(?:py|md|csv|json)\b|工作單(?!位)|G\d+ ?口徑|Project ?規則|專案負責人|AI供應鏈")
    page = re.sub(r"<script>.*?</script>|<style>.*?</style>|<!--.*?-->", "", html, flags=re.S)
    leak = [m.group(0) + "｜" + t[max(0, m.start() - 20):m.end() + 20] for t in list(strs(data)) + [page] for m in [PATH.search(re.sub(r"https?://[^\s\"'<>)）]+|href=\"[^\"]*\"", "", t))] if m]
    ok(not leak, f"可見文字與 data.json 不含 repo 路徑、工作單號與內部用語{leak[:6] if leak else ''}")
    # 公司檔案不寫死本圖的地位分數、名次、評等與 AI 方向標籤（頁面上方由資料帶入現值）
    HARD = re.compile(r"地位分數|地圖分數|產業地位[^。]{0,12}\d|次產業[^。|]{0,8}(?:排名?第|第 ?\d+ ?名)|檔中排|AI 方向[^。]{0,6}「|重要性 ?[123]、市場位置|強力買進|強力放空")
    hard = []
    for fn in sorted(glob.glob(os.path.join(HERE, "profiles", "*.md"))):
        for k, line in enumerate(open(fn, encoding="utf-8"), 1):
            if HARD.search(line):
                hard.append(f"{os.path.basename(fn)}:{k}")
    ok(not hard, f"公司檔案不含寫死的地位分數、名次、評等或方向標籤{hard[:8] if hard else ''}")
    TAG = re.compile(r"\[(本專案|外部|Verified|Interested-party|Derived|判斷|Analogy|Assumed|同上)[^\]]*\]")
    left, badlink, badtag = [], [], []
    for tk, d in pf.items():
        parts = list(d["sections"].items()) + [("一句話定位", d["oneliner"])] + [("基本資料", v) for v in d["meta"].values()]
        for sec, h in parts:
            if TAG.search(re.sub(r'data-src="[^"]*"', "", h)):
                left.append((tk, sec))
            if sec != "來源" and re.search(r"<a\s", h):
                badlink.append((tk, sec))
            if re.search(r"<(script|iframe|img|link|style)\b", h, re.I):
                badtag.append((tk, sec))
    ok(not left, f"公司檔案主文無殘留出處標記{left[:5] if left else ''}")
    ok(not badlink, f"公司檔案的外部連結只在「來源」節{badlink[:5] if badlink else ''}")
    ok(not badtag, f"公司檔案不含可執行或外部載入的標籤{badtag[:5] if badtag else ''}")
    pf_text = json.dumps(pf, ensure_ascii=False)
    pf_personal = ["玉山", "Andy", "投資處", "持倉", "可投資", "亞太基金", "強力買進", "強力放空"]   # 「同事」「目標價」在新聞事件中是產品名與賣方動作，不列
    hits = [b for b in pf_personal if b in pf_text]
    ok(not hits, "公司檔案不含個人情境字樣與評等用語" + (f"：命中 {hits}" if hits else ""))
    # 以下 (3)(4) 的外部網址與個人情境檢查對「頁面骨架＋非公司檔案資料」做：公司檔案是外部背景資料，
    # 「來源」節需要可點的出處，內文也會出現「董事長」「持股」等職稱與會計用語，已在上面另行檢查。
    full_html = html
    html = html.replace(json.dumps(data, ensure_ascii=False), json.dumps({k: v for k, v in data.items() if k != "profiles"}, ensure_ascii=False))
    ok("profiles" not in json.loads(re.search(r"const D = (.*?);\nconst DASH", html, re.S).group(1)), "骨架檢查已排除公司檔案資料")

    # ---- (2b) 頁面腳本語法（2026-12-07：模板曾把一行 CSS 誤放進 <script>，check_map 未擋、發布後頁面空白）----
    node = shutil.which("node")
    scripts = re.findall(r"<script[^>]*>(.*?)</script>", full_html, re.S)
    if node:
        bad_js = []
        for i, js in enumerate(scripts):
            with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as tf:
                tf.write(js)
            r = subprocess.run([node, "--check", tf.name], capture_output=True, text=True)
            os.unlink(tf.name)
            if r.returncode != 0:
                bad_js.append((i, (r.stderr.strip().splitlines() or ["?"])[-1][:120]))
        ok(not bad_js, f"頁面腳本語法正確（node --check，{len(scripts)} 段）" + (f"：{bad_js}" if bad_js else ""))
    else:
        ok(False, "頁面腳本語法檢查需要 node（找不到 node，不得略過）")

    # ---- (3) 外部網址與錯誤值 ----
    ok(not re.search(r"https?:|//[a-z0-9.-]+\.[a-z]{2,}", re.sub(r"<!--.*?-->", "", html), re.I), "網頁無外部網址（http／https／協定相對網址；公司檔案「來源」節除外）")
    ok(not re.search(r"<(script|link|img|iframe)[^>]+(src|href)=[\\]?[\"']?(https?:|//)", full_html, re.I), "無外部載入資源（含公司檔案）")
    hrefs = re.findall(r'href="([^"]+)"', html) + re.findall(r"href=\\\"([^\\\"]+)\\\"", html)
    hrefs = [h for h in hrefs if not h.startswith("${")]          # 模板運算式（值由 data.json 的 link 帶入，另於下一項檢查）
    ok(all(h.startswith(("models/", "../", "adoptonomics/")) for h in hrefs), f"連結皆為站內相對路徑（{len(hrefs)} 個 href 於模板，含站際切換）")
    ok(all(not (mm.get("link") and not mm["link"].startswith("models/")) for mm in data["models"].values()), "模型連結皆為 models/<公司>.html")
    ok(not re.search(r"#(DIV/0!|N/A|REF!|VALUE!|NAME\?|NUM!|NULL!)|Err:\d{3}|\bNaN\b|undefined", html), "網頁無 # 錯誤值、NaN、undefined 字樣")
    # ---- (4) 個人情境與骨架 ----
    banned = ["玉山", "基金", "部位", "持倉", "持股", "Andy", "董事長", "投資處", "先驗", "可投資", "同事", "個人"]
    # v0.2：分頁名稱與 AI 算力地圖一致，改用『可投資性』；它是分頁名稱，不是個人情境，比對前排除這一個詞
    hits = [b for b in banned if b in html.replace("可投資性", "")]
    ok(not hits, f"不含個人情境字樣（{'、'.join(banned)}）" + (f"：命中 {hits}" if hits else ""))
    # 個股網頁複本與地圖活頁簿：只查明確的個人情境字樣（「先驗」「持股」在個股文中為方法／會計用語，不列）
    personal = ["玉山", "基金", "部位", "持倉", "Andy", "董事長", "投資處", "可投資", "同事"]
    mdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "dist", "models")
    mh = {}
    for fn in sorted(os.listdir(mdir)) if os.path.isdir(mdir) else []:
        if fn.endswith(".html"):
            t = open(os.path.join(mdir, fn), encoding="utf-8").read()
            h = [b for b in personal if b in t]
            if h: mh[fn] = h
    ok(not mh, "個股網頁複本不含個人情境字樣" + (f"：{mh}" if mh else ""))

    xh = {}
    for xp in glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)), "dist", "*.xlsx")):
        with zipfile.ZipFile(xp) as z:
            t = "".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
        # W2-6（2026-11-20）：活頁簿改為重算後存檔，文字移到 sharedStrings.xml 後本檢查才真的讀得到儲存格文字
        # （openpyxl 直接寫出的檔，中文以字元參照存在工作表 XML 內，下面的字串比對原本比不到）。
        # 「說明」頁既有的『可投資性』頁是指算力地圖的分頁名稱，不是個人情境，排除這一個詞後再比對。
        t = t.replace("『可投資性』頁", "")
        h = [b for b in personal if b in t]
        if h: xh[os.path.basename(xp)] = h
    ok(not xh, "地圖活頁簿不含個人情境字樣" + (f"：{xh}" if xh else ""))
    ok(all(x in html for x in ("產業地圖</button>", "產業地位</button>", "可投資性</button>", "公司檔案</button>", "方法與來源</button>")), "五個分頁名稱與 AI 算力地圖一致（第一個為產業地圖）")
    ok('<html lang="zh-Hant">' in html and '<meta charset="utf-8">' in html and 'name="viewport"' in html, "html lang、charset、viewport")
    sw = re.search(r'<nav class="site-switch".*?</nav>', html, re.S)
    ok(sw is not None and 'href="../"' in sw.group(0) and 'href="../physical_ai/"' in sw.group(0) and "軟體 AI" in sw.group(0) and 'class="tab' not in sw.group(0), "站際切換 算力｜實體 AI｜軟體 AI，未用 .tab")
    print("\n通過" if not FAIL else f"\n未通過：{len(FAIL)} 項")
    sys.exit(1 if FAIL else 0)


if __name__ == "__main__":
    main()
