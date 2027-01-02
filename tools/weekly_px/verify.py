"""每週換價的獨立核對（不讀換價程式的輸出紀錄，只讀成品與收盤檔重算）。

用法：python3 tools/weekly_px/verify.py
檢查：
  A. 有 px_inputs.json 的模型：成品 xlsx 自身現價格＝closes_latest.csv 收盤（同代號）；同業價格與換算格的值
     ＝錨點 × 新收盤 ÷ 錨點收盤（逐格重算，容差 1e-9）。
  B. 成品沒有 STALE、沒有錯誤格（Sens／Coord 快照已重跑）。
  D. 公式換價（sub）：公式裡的錨點數字已換成新收盤；日期標籤與 DATE() 已換成新收盤日。
  E. 收盤隔離：screen.py 隔離的代號（單週變動超過 ±40% 未放行、或缺值）必須沿用上週收盤；只列出、不擋發布
     （Andy 2026-11-30：一檔有問題只隔離那一檔，整週停下只限系統性問題）；收盤日期比最新日期早 7 天以上的代號列出警告。
  C. 地圖 data.json：每家現價＝prices.csv；上檔空間＝目標價 ÷ 現價 − 1；評等依五級邊界（>+50%、>+25%、≥−25%、≥−50%）。
  F. 模型隔離（skip_report.py 寫的 markets/prices/model_skipped.csv；2026-12-19）：換價失敗而沿用上週版本的模型不核 A、B、D，只列出。
  H. 觀察名單（markets/prices/observe_list.csv；2026-12-19）：A、D 改對凍結收盤檔核（價格應停在凍結當週）；
     地圖（AI 算力、實體 AI）上該列的收盤不得晚於列入名單時的收盤日。
  G. 地圖抽數（models_extract.json）每格＝成品現值、檔案＝dist 現行檔；data.json 的 center、model_px＝抽數（2026-12-19）。
  --physical（2026-12-22）：只核實體 AI 個股模型（physical_ai/* 有 px_inputs.json、Tesla 除外）的 A、B、D，收盤用
     tools/physical_px/build_with_px.py 的合併收盤（closes_latest.csv＋physical_ai/map/data/prices.csv，同代號取較新者）；
     由 physical-px 在重算後執行。不加參數時（weekly-px）不核這些模型：它們由 physical-px 在 weekly-px 之後重算，
     weekly-px 當下的 closes_latest.csv 可能比它們用的收盤新或舊（2026-12-22：Mobileye In!E121 QCOM 同業價格因此誤報不符）。
任何一項不符即結束碼 1，並列出不符項；自動發布只在本程式通過時進行。
"""
import csv
import glob
import json
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ERR = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:502", "STALE")


def tier(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


def physical(f):
    return f.startswith("physical_ai/") and f != "physical_ai/tesla"


def main():
    PHYS = "--physical" in sys.argv[1:]
    merged = None
    px = {r["symbol"]: float(r["close"]) for r in csv.DictReader(open(os.path.join(ROOT, "markets/prices/closes_latest.csv"), encoding="utf-8"))}
    import hook as H
    latest = {r["symbol"]: r for r in csv.DictReader(open(os.path.join(ROOT, "markets/prices/closes_latest.csv"), encoding="utf-8"))}
    bad, n = [], 0
    # E. 收盤隔離（screen.py）：被隔離的代號必須沿用上週確認過的收盤；只列出、不擋（Andy 2026-11-30：一檔有問題只隔離那一檔）
    qp = os.path.join(ROOT, "markets/prices/quarantine.csv")
    for r in (csv.DictReader(open(qp, encoding="utf-8")) if os.path.exists(qp) else []):
        s = r["symbol"]
        if s in latest and not (H.same(float(latest[s]["close"]), float(r["kept_close"])) and latest[s]["date"] == r["kept_date"]):
            bad.append(f"隔離代號 {s} 未沿用上週收盤（應為 {r['kept_date']} {r['kept_close']}）")
        print(f"隔離中：{s} 沿用 {r['kept_date']} 收盤 {r['kept_close']}（{r['reason']}）")
    last = max(r["date"] for r in latest.values())
    import datetime as _dt
    stale = [s for s, r in latest.items() if (_dt.date.fromisoformat(last) - _dt.date.fromisoformat(r["date"])).days >= 7]
    if stale:
        print(f"警告：收盤日期早於 {last} 7 天以上（沿用舊收盤）：{', '.join(stale)}")
    # F. 模型隔離：換價失敗、資料夾已還原成上週版本者不核（只列出）
    sp = os.path.join(ROOT, "markets/prices/model_skipped.csv")
    skipped = {r["folder"] for r in (csv.DictReader(open(sp, encoding="utf-8")) if os.path.exists(sp) else [])}
    ps = os.environ.get("PHYSICAL_SKIP")   # tools/physical_px/rebuild_models.sh 隔離的實體 AI 模型（一行一個資料夾名稱）
    if PHYS and ps and os.path.exists(ps):
        skipped |= {f"physical_ai/{x.strip()}" for x in open(ps, encoding="utf-8") if x.strip()}
    for d in sorted(skipped):
        print(f"模型隔離中（沿用上週版本，不核）：{d}")
    for man in sorted(glob.glob(os.path.join(ROOT, "*", "px_inputs.json")) + glob.glob(os.path.join(ROOT, "physical_ai", "*", "px_inputs.json"))):   # physical_ai/tesla：2026-12-18 接入
        m = json.load(open(man, encoding="utf-8"))
        f = m["folder"]
        if f in skipped or physical(f) != PHYS:
            continue
        # 實體 AI 個股模型（Tesla 以外）由 physical-px 在 weekly-px 之後以 physical_ai/map/data/prices.csv 重算並核對
        # （tools/physical_px/rebuild_models.sh），本週 weekly-px 跑的時候還停在上一輪收盤，不在這裡核（2026-12-22）
        if f.startswith("physical_ai/") and f != "physical_ai/tesla":
            continue
        # H. 觀察名單：對凍結收盤核（停止每週換價）
        cf = H.closes_file(f)
        if cf != H.LATEST:
            print(f"觀察名單（價格凍結於 {os.path.relpath(cf, ROOT)}）：{f}")
        elif PHYS:
            if merged is None:
                sys.path.insert(0, os.path.join(ROOT, "tools", "physical_px"))
                from build_with_px import merged_closes
                merged = merged_closes()
            cf = merged
        fl = {r["symbol"]: r for r in csv.DictReader(open(cf, encoding="utf-8"))}
        px = {k: float(r["close"]) for k, r in fl.items()}
        latest = fl
        xs = glob.glob(os.path.join(ROOT, f, "dist", "*.xlsx"))
        if len(xs) != 1:
            bad.append(f"{f}：dist 應有一個 xlsx"); continue
        wb = openpyxl.load_workbook(xs[0], data_only=True)
        wf = openpyxl.load_workbook(xs[0])
        for it in m["items"]:
            if it["kind"] == "sub":
                v = wf[it["sheet"]][it["cell"]].value
                for sb in it["subs"]:
                    s = sb["symbol"]
                    if s in px and not H.same(px[s], sb["anchor_close"]):
                        n += 1
                        if not (isinstance(v, str) and any(H._near(t, px[s] * sb.get("unit", 1)) or float(t) == px[s] * sb.get("unit", 1) for t in H._TOK.findall(v))):
                            bad.append(f"{f} {it['sheet']}!{it['cell']}（{s}）公式未換成新收盤 {px[s]}")
                continue
            if it["kind"] in ("date", "datefn"):
                s = it.get("symbol") or m.get("own_symbol")
                if s in latest and latest[s]["date"] != "2026-11-20":
                    d = latest[s]["date"]
                    v = wf[it["sheet"]][it["cell"]].value
                    want = (f"DATE({int(d[:4])},{int(d[5:7])},{int(d[8:])})" if it["kind"] == "datefn" else (d if len(it["anchor"]) == 10 else d[5:]))
                    if not (isinstance(v, str) and want.replace(" ", "") in v.replace(" ", "")):
                        bad.append(f"{f} {it['sheet']}!{it['cell']} 日期未換成 {d}")
                continue
            if it["kind"] not in ("value", "scale"):
                continue
            s = it["symbol"]
            if s not in px:
                continue
            v = wb[it["sheet"]][it["cell"]].value
            if H.same(px[s], it["anchor_close"]):
                exp = it["anchor"]
            else:
                exp = px[s] if it["kind"] == "value" else it["anchor"] * px[s] / it["anchor_close"]
            n += 1
            if not isinstance(v, (int, float)) or abs(v - exp) > 1e-9 * max(1, abs(exp)):
                bad.append(f"{f} {it['sheet']}!{it['cell']}（{s}）＝{v}，應為 {exp}")
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.strip() in ERR:
                        bad.append(f"{f} {ws.title}!{c.coordinate}＝{c.value}")
    if PHYS:
        print(f"實體 AI 個股模型：核對 {n} 格；不符 {len(bad)}")
        for b in bad:
            print("不符：", b)
        sys.exit(1 if bad else 0)
    # 地圖
    d = json.load(open(os.path.join(ROOT, "markets/invest_map/dist/data.json"), encoding="utf-8"))
    prices = {r["ticker"]: float(r["close"]) for r in csv.DictReader(open(os.path.join(ROOT, "markets/invest_map/data/prices.csv"), encoding="utf-8"))}
    k = 0
    for v in d["valuation"]:
        if v["tk"] not in prices or v.get("center") in (None, "") or not v.get("price"):
            continue
        k += 1
        if abs(v["price"] - prices[v["tk"]]) > 1e-9:
            bad.append(f"地圖 {v['tk']} 現價 {v['price']} ≠ prices.csv {prices[v['tk']]}")
        u = v["center"] / v["price"] - 1
        if abs(u - v["cu"]) > 1e-9:
            bad.append(f"地圖 {v['tk']} 上檔空間 {v['cu']} ≠ {u}")
        if v["vtier"] != tier(u):
            bad.append(f"地圖 {v['tk']} 估值分級 {v['vtier']} ≠ {tier(u)}")
    # H. 觀察名單：兩張地圖上該列的收盤停在列入名單時（不得被每週換價改動）
    obs = H.observe()
    pm = {"AI 算力地圖": ("markets/invest_map/data/prices.csv", "ticker"), "實體 AI 地圖": ("physical_ai/map/data/prices.csv", "tk")}
    for o in obs.values():
        fp, key = pm.get(o["map"], (None, None))
        if not fp:
            continue
        mr = {r[key]: r for r in csv.DictReader(open(os.path.join(ROOT, fp), encoding="utf-8"))}.get(o["map_ticker"])
        if not mr:
            bad.append(f"觀察名單 {o['folder']}：{o['map']} 找不到 {o['map_ticker']}"); continue
        if mr["date"] != o["map_close_date"] or not H.same(float(mr["close"]), float(o["map_close"])):
            bad.append(f"觀察名單 {o['folder']}：{o['map']} 收盤 {mr['date']} {mr['close']} ≠ 凍結值 {o['map_close_date']} {o['map_close']}")
    print(f"觀察名單 {len(obs)} 檔：地圖收盤凍結已核對")
    # G. 地圖抽數對成品（2026-12-19 Gemini S01-858-02：地圖的目標價與現價曾停在舊成品，C 項只核地圖內部一致、抓不到）：
    #    models_extract.json 每個「值＋檔案＋儲存格」都要等於該檔該格現值，且檔案必須是該資料夾 dist 現行唯一的 xlsx；
    #    data.json 的 center、model_px 要等於抽數的 tp、model_px。
    ex = json.load(open(os.path.join(ROOT, "markets/invest_map/data/models_extract.json"), encoding="utf-8"))
    books, nf = {}, 0

    def leaves(o):
        if isinstance(o, dict):
            if "value" in o and "cell" in o and "file" in o:
                yield o
            else:
                for x in o.values():
                    yield from leaves(x)
        elif isinstance(o, list):
            for x in o:
                yield from leaves(x)

    for tk, e in ex.items():
        for lf in leaves(e):
            f = lf["file"]
            fp = os.path.join(ROOT, f)
            if f not in books:
                cur = sorted(glob.glob(os.path.join(os.path.dirname(fp), "*.xlsx")))
                if not os.path.exists(fp):
                    books[f] = None
                    bad.append(f"地圖抽數 {tk}：{f} 不存在（成品已改版，地圖未重抽；現行 {', '.join(os.path.relpath(c, ROOT) for c in cur)}）")
                else:
                    books[f] = openpyxl.load_workbook(fp, data_only=True, read_only=True)
                    if len(cur) == 1 and os.path.abspath(cur[0]) != os.path.abspath(fp):
                        bad.append(f"地圖抽數 {tk}：{f} 不是 dist 現行檔 {os.path.relpath(cur[0], ROOT)}")
            wb = books[f]
            if wb is None or "!" not in str(lf["cell"]):
                continue
            sh, ref = lf["cell"].split("!", 1)
            if sh not in wb.sheetnames or ":" in ref:
                continue
            v, w = wb[sh][ref.replace("$", "")].value, lf["value"]
            nf += 1
            if isinstance(w, (int, float)) and not isinstance(w, bool):
                if not isinstance(v, (int, float)) or abs(v - w) > 1e-9 * max(1, abs(w)):
                    bad.append(f"地圖抽數 {tk} {f} {lf['cell']}：抽數 {w} ≠ 成品 {v}")
            elif v != w:
                bad.append(f"地圖抽數 {tk} {f} {lf['cell']}：抽數 {w!r} ≠ 成品 {v!r}")
    for v in d["valuation"]:
        e = ex.get(v["tk"], {})
        for key, ek in (("center", "tp"), ("model_px", "model_px")):
            w = (e.get(ek) or {}).get("value") if isinstance(e.get(ek), dict) else None
            if isinstance(w, (int, float)) and isinstance(v.get(key), (int, float)) and abs(v[key] - w) > 1e-9 * max(1, abs(w)):
                bad.append(f"地圖 {v['tk']} {key} {v[key]} ≠ 抽數 {ek} {w}")
    print(f"模型輸入格 {n} 格、地圖 {k} 家、地圖抽數 {nf} 格已核對；不符 {len(bad)} 項")
    for b in bad[:60]:
        print("  ", b)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
