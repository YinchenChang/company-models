#!/usr/bin/env python3
"""GPU 時租每週讀數（CoreWeave 每 MW 年收入的追蹤指標；說明見 tools/gpu_rent/README.md）。

每次執行：抓公開讀數 → 在 markets/gpu_rent/history.csv 加一列 → 依 tools/gpu_rent/thresholds.json 判燈號
→ 寫 markets/gpu_rent/status.md；燈號和上一列不同時，另寫 markets/gpu_rent/alert.md（由工作流程開 issue 提醒）。

設計原則：任何一個來源抓不到，只把那一欄留空並記在 note 欄，程式照常結束（exit 0），不擋每週換價。
只用標準函式庫。用法：
  python3 tools/gpu_rent/track.py            # 正式：寫 history.csv、status.md
  python3 tools/gpu_rent/track.py --probe D  # 試抓：把各來源命中處的前後文字寫到資料夾 D，不動 history.csv
  python3 tools/gpu_rent/track.py --selftest # 不連網：用內建樣本測解析與燈號
"""
import csv
import datetime as dt
import html
import json
import os
import re
import sys
import urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
HIST = os.path.join(ROOT, "markets", "gpu_rent", "history.csv")
STATUS = os.path.join(ROOT, "markets", "gpu_rent", "status.md")
ALERT = os.path.join(ROOT, "markets", "gpu_rent", "alert.md")
CFG = os.path.join(ROOT, "tools", "gpu_rent", "thresholds.json")
UA = "Mozilla/5.0 (compatible; weekly-index-reader/1.0)"
COLS = ["date", "ornn_b200", "ornn_b300", "ornn_h200", "ornn_h100", "cw_gb200_od_per_gpu", "cw_gb200_od_raw",
        "permw_gb200_from_ornn", "light_ornn_b200", "light_cw_list", "note"]


def fetch(url, timeout=40):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "text/html,application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read().decode("utf-8", "replace")


def to_text(page):
    """去掉 script／style 與標籤，留下頁面上看得到的文字。"""
    page = re.sub(r"(?is)<(script|style)\b.*?</\1>", " ", page)
    page = re.sub(r"(?s)<[^>]+>", " ", page)
    return re.sub(r"\s+", " ", html.unescape(page))


def parse_ornn(page):
    """Ornn 首頁各指數的現值（美元／GPU 小時）。回傳 {名稱: 值}。"""
    text = to_text(page)
    out = {}
    for name in ("B300", "B200", "H200", "H100"):
        # 例：「B200 $8.52/hr」「B200: $8.52 /hr」「H100 SXM $2.73/hr」
        m = re.search(r"\b" + name + r"\b(?:\s+SXM)?\s*:?\s*\$\s*([0-9]+(?:\.[0-9]+)?)\s*/\s*hr", text)
        if m:
            v = float(m.group(1))
            if 0.2 <= v <= 60:           # 合理範圍外視為解析錯誤
                out[name] = v
    return out


def parse_cw(page):
    """CoreWeave 定價頁 GB200 隨需價。頁面以整台機櫃節點報價（每 4 顆），回傳 (每顆價, 原始報價)。"""
    text = to_text(page)
    for m in re.finditer(r"GB200", text):
        seg = text[m.start(): m.start() + 400]
        p = re.search(r"\$\s*([0-9]{1,3}(?:\.[0-9]{1,2}))", seg)
        if p:
            raw = float(p.group(1))
            per = raw / 4 if raw > 25 else raw   # 每 4 顆報價時換成每顆
            if 2 <= per <= 40:
                return round(per, 2), raw
    return None, None


def light_level(v, green, red):
    if v is None:
        return ""
    return "綠" if v >= green else ("紅" if v < red else "黃")


def last_rows(n=8):
    if not os.path.exists(HIST):
        return []
    with open(HIST, encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))[-n:]


def fnum(s):
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def evaluate(row, prev_rows, cfg):
    """回傳 (燈號 dict, 提醒文字 list)。只在燈號和上一列不同時產生提醒。"""
    t = cfg["ornn_b200"]
    b200 = fnum(row["ornn_b200"])
    lv = light_level(b200, t["green_at_or_above"], t["red_below"])
    if lv == "紅":
        # 紅燈要連續 N 週都低於紅線才成立，否則先列黃
        need = t["red_consecutive_weeks"] - 1
        prev = [fnum(r["ornn_b200"]) for r in prev_rows[-need:]] if need > 0 else []
        if len(prev) < need or any(p is None or p >= t["red_below"] for p in prev):
            lv = "黃"
    cw = fnum(row["cw_gb200_od_per_gpu"])
    cw_prev = next((fnum(r["cw_gb200_od_per_gpu"]) for r in reversed(prev_rows) if fnum(r["cw_gb200_od_per_gpu"])), None)
    cwl = ""
    if cw is not None:
        cwl = "黃" if (cw_prev is None or abs(cw - cw_prev) < 0.005) else ("綠" if cw > cw_prev else "紅")
    alerts = []
    last = prev_rows[-1] if prev_rows else None
    if last and lv and last.get("light_ornn_b200") and lv != last["light_ornn_b200"]:
        alerts.append(f"Ornn B200 隨需指數燈號由「{last['light_ornn_b200']}」變「{lv}」：本週 {b200:.2f} 美元／GPU 小時"
                      f"（上週 {last['ornn_b200']}；綠線 {t['green_at_or_above']}、紅線 {t['red_below']}）。")
    if cwl in ("綠", "紅"):
        alerts.append(f"CoreWeave GB200 隨需牌價{'調漲' if cwl == '綠' else '調降'}：每顆 {cw_prev:.2f} → {cw:.2f} 美元／小時。")
    return {"light_ornn_b200": lv, "light_cw_list": cwl}, alerts


def write_status(row, alerts, cfg):
    k = cfg["usd_m_per_mw_per_usd_hr"]["GB200"]
    L = ["# GPU 時租每週讀數（CoreWeave 每 MW 年收入追蹤指標）", "",
         f"最新一列：{row['date']}（程式自動產生，勿手改；歷史見 history.csv）", "",
         "| 指標 | 讀數 | 燈號 |", "|---|---|---|",
         f"| Ornn B200 隨需指數（美元／GPU 小時） | {row['ornn_b200'] or '抓不到'} | {row['light_ornn_b200'] or '—'} |",
         f"| 換算 GB200 每 MW 年收入（百萬美元；×{k}，全年滿載、未乘計費比例） | {row['permw_gb200_from_ornn'] or '—'} | — |",
         f"| Ornn B300／H200／H100 | {row['ornn_b300'] or '—'}／{row['ornn_h200'] or '—'}／{row['ornn_h100'] or '—'} | — |",
         f"| CoreWeave GB200 隨需牌價（每顆，美元／小時） | {row['cw_gb200_od_per_gpu'] or '抓不到'} | {row['light_cw_list'] or '—'} |", "",
         "注意：隨需指數對到的是短約價，不是 CoreWeave 整體每 MW 年收入（承諾合約占營收 98%）；新價格傳到整體要一到兩年以上。", ""]
    if row["note"]:
        L += [f"本週備註：{row['note']}", ""]
    L += ["本週提醒：" + ("；".join(alerts) if alerts else "無（燈號沒有變）"), ""]
    with open(STATUS, "w", encoding="utf-8") as f:
        f.write("\n".join(L))


def build_row(ornn, cw_per, cw_raw, notes, cfg, date):
    k = cfg["usd_m_per_mw_per_usd_hr"]["GB200"]
    b200 = ornn.get("B200")
    return {"date": date, "ornn_b200": b200 if b200 is not None else "", "ornn_b300": ornn.get("B300", ""),
            "ornn_h200": ornn.get("H200", ""), "ornn_h100": ornn.get("H100", ""),
            "cw_gb200_od_per_gpu": cw_per if cw_per is not None else "", "cw_gb200_od_raw": cw_raw if cw_raw is not None else "",
            "permw_gb200_from_ornn": round(b200 * k, 1) if b200 is not None else "",
            "light_ornn_b200": "", "light_cw_list": "", "note": "；".join(notes)}


def probe(outdir, cfg):
    os.makedirs(outdir, exist_ok=True)
    rep = []
    for name, url, keys in (("ornn", cfg["sources"]["ornn"], ("B200", "B300", "H100")),
                            ("coreweave", cfg["sources"]["coreweave_pricing"], ("GB200",))):
        try:
            page = fetch(url)
            text = to_text(page)
            rep.append(f"## {name} {url}\n原始長度 {len(page)}；文字長度 {len(text)}")
            for k in keys:
                for m in list(re.finditer(k, text))[:6]:
                    rep.append(f"- [{k}@{m.start()}] …{text[max(0, m.start() - 60): m.start() + 200]}…")
            rep.append(f"解析結果：{parse_ornn(page) if name == 'ornn' else parse_cw(page)}")
        except Exception as e:  # noqa: BLE001
            rep.append(f"## {name} {url}\n抓取失敗：{type(e).__name__}: {e}")
    with open(os.path.join(outdir, "probe.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(rep) + "\n")
    print("\n".join(rep))


def selftest(cfg):
    o = parse_ornn("<li>B300 <b>$10.35/hr</b></li><li>B200: $8.52/hr (+0.24%)</li><li>H200 $5.20/hr</li><li>H100 SXM $2.73/hr</li>")
    assert o == {"B300": 10.35, "B200": 8.52, "H200": 5.2, "H100": 2.73}, o
    assert parse_cw("<td>NVIDIA GB200 NVL72</td><td>4</td><td>$55.08</td>") == (13.77, 55.08)
    assert parse_cw("<p>nothing</p>") == (None, None)
    prev = [{"ornn_b200": "8.5", "cw_gb200_od_per_gpu": "13.77", "light_ornn_b200": "綠", "light_cw_list": "黃"}]
    r = build_row({"B200": 7.0}, 13.77, 55.08, [], cfg, "2026-01-01")
    lights, alerts = evaluate(r, prev, cfg)
    assert lights == {"light_ornn_b200": "黃", "light_cw_list": "黃"} and len(alerts) == 1, (lights, alerts)
    r = build_row({"B200": 4.0}, 15.0, 60.0, [], cfg, "2026-01-01")
    lights, alerts = evaluate(r, prev, cfg)          # 只有一週低於紅線：先列黃；牌價調漲
    assert lights == {"light_ornn_b200": "黃", "light_cw_list": "綠"} and len(alerts) == 2, (lights, alerts)
    low = [{"ornn_b200": "4.5", "cw_gb200_od_per_gpu": "", "light_ornn_b200": "黃", "light_cw_list": ""}] * 3
    lights, alerts = evaluate(build_row({"B200": 4.0}, None, None, [], cfg, "x"), low, cfg)
    assert lights["light_ornn_b200"] == "紅" and len(alerts) == 1, (lights, alerts)
    lights, alerts = evaluate(build_row({}, None, None, ["x"], cfg, "x"), prev, cfg)   # 全抓不到：不提醒
    assert lights == {"light_ornn_b200": "", "light_cw_list": ""} and not alerts
    print("selftest 通過")


def main():
    cfg = json.load(open(CFG, encoding="utf-8"))
    if "--selftest" in sys.argv:
        return selftest(cfg)
    if "--probe" in sys.argv:
        return probe(sys.argv[sys.argv.index("--probe") + 1], cfg)
    notes, ornn, cw_per, cw_raw = [], {}, None, None
    try:
        ornn = parse_ornn(fetch(cfg["sources"]["ornn"]))
        if "B200" not in ornn:
            notes.append("Ornn 頁面抓到但解析不到 B200")
    except Exception as e:  # noqa: BLE001
        notes.append(f"Ornn 抓取失敗（{type(e).__name__}）")
    try:
        cw_per, cw_raw = parse_cw(fetch(cfg["sources"]["coreweave_pricing"]))
        if cw_per is None:
            notes.append("CoreWeave 定價頁解析不到 GB200")
    except Exception as e:  # noqa: BLE001
        notes.append(f"CoreWeave 定價頁抓取失敗（{type(e).__name__}）")
    date = os.environ.get("GPU_RENT_DATE") or dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d")
    row = build_row(ornn, cw_per, cw_raw, notes, cfg, date)
    prev = [r for r in last_rows() if r["date"] != date]
    lights, alerts = evaluate(row, prev, cfg)
    row.update(lights)
    os.makedirs(os.path.dirname(HIST), exist_ok=True)
    rows = []
    if os.path.exists(HIST):
        with open(HIST, encoding="utf-8", newline="") as f:
            rows = [r for r in csv.DictReader(f) if r["date"] != date]   # 同一天重跑：覆蓋那一列
    rows.append(row)
    with open(HIST, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=COLS, lineterminator="\n")
        w.writeheader()
        w.writerows(rows)
    write_status(row, alerts, cfg)
    if os.path.exists(ALERT):
        os.remove(ALERT)
    if alerts:
        with open(ALERT, "w", encoding="utf-8") as f:
            f.write(f"GPU 時租追蹤指標跨過門檻（{date}）\n\n" + "\n".join("- " + a for a in alerts)
                    + "\n\n門檻與說明見 tools/gpu_rent/README.md；歷史讀數見 markets/gpu_rent/history.csv。\n")
    print(json.dumps(row, ensure_ascii=False))
    for a in alerts:
        print("::warning::" + a)


if __name__ == "__main__":
    try:
        main()
    except AssertionError:
        raise
    except Exception as e:  # noqa: BLE001  不擋每週換價：任何未預期錯誤都只警告
        print(f"::warning::GPU 時租讀數程式未完成（{type(e).__name__}: {e}），本週沒有新增讀數")
