"""閱讀頁每週換價（2026-12-21，Andy 要求閱讀頁的現價與上檔空間要跟著每週換價更新）。

閱讀頁內文是某一天的快照，不會自動重算。本程式在每頁頁首（</header> 之後）放一個「最新價格」框：最新收盤、目標價、上檔空間、評等。
數字只讀三張地圖的 dist/data.json（每週換價後的結果），所以和地圖一定一致；內文一個字都不改，重跑只換這個框。
模型沒有跟著最新收盤重算時，框內會寫明目標價停在哪一天（同業股價變動還沒進目標價）。
觀察名單（markets/prices/observe_list.csv）與未上市公司不放框。另寫 px_status.csv：每檔的收盤日、模型現價日、是否落後。

每日更新（2026-12-21）：--daily 時，px_daily.csv（daily_px.py 每個交易日抓）比地圖新的收盤優先；目標價仍是每週重算的值。
  只用在網站（gh-pages）的頁面；main 的 site/ 維持每週版，避免每天改 200 個檔、和改版中的 PR 衝突。

用法：python3 markets/stock_pages/refresh_px.py [--daily] [--dir 閱讀頁資料夾]（預設 site/；發布時對 gh-pages 的 stocks/ 用 --dir）
      python3 markets/stock_pages/refresh_px.py --check      只核對框是否等於地圖現值，不符即結束碼 1
"""
import csv, json, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
A, B = "<!--PXNOW-->", "<!--/PXNOW-->"
RCOL = {"強力買進": "#008a17", "買進": "#007a5e", "中立": "#5f6368", "放空": "#b8480f", "強力放空": "#c62f30"}
UNIT = {"USD": "美元", "TWD": "新台幣", "JPY": "日圓", "KRW": "韓元", "CNY": "人民幣", "HKD": "港元", "EUR": "歐元", "CHF": "瑞士法郎",
        "NOK": "挪威克朗", "GBP": "英鎊", "GBp": "便士", "GBX": "便士", "INR": "印度盧比", "SEK": "瑞典克朗"}


def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


def load(p):
    return json.load(open(os.path.join(ROOT, p), encoding="utf-8"))


def quotes():
    """{地圖: {資料夾: (幣別, 收盤, 收盤日, 目標價, 模型現價日, 模型版本, 收支關卡不通過)}}"""
    hw, ph, sw = {}, {}, {}
    d = load("markets/invest_map/dist/data.json")
    ver = {m["folder"]: m["ver"] for m in d["models"].values()}
    for v in d["valuation"]:
        if v.get("center") and v.get("price"):
            hw[v["mfolder"]] = (v["ccy"], v["price"], v["price_date"], v["center"], v.get("model_date"), ver.get(v["mfolder"], ""), False)
    d = load("physical_ai/map/dist/data.json")
    for tk, m in d["models"].items():
        v = d["valuation"].get(tk)
        if v and v.get("tp") and v.get("close"):
            ph[m["folder"]] = (v["ccy"], v["close"], v["close_date"], v["tp"], v.get("mpd"), m["ver"], v.get("tier") == "收支不足")
    d = load("software_ai/map/dist/data.json")
    for m in d["models"].values():
        p, t = m.get("price") or {}, m.get("tp") or {}
        if p.get("value") and t.get("value"):
            sw[m["folder"]] = (m["ccy"], p["value"], p["date"], t["value"], p["date"], m["version"], (m.get("rec") or {}).get("value") == "收支不足")
    return {"AI 算力地圖": hw, "實體 AI 地圖": ph, "AI 軟體地圖": sw}


def with_daily(Q):
    """每日收盤蓋過地圖收盤：只在基準日與基準價仍等於地圖現值、且日期較新時採用（地圖換過價後，舊的每日檔自動失效）。"""
    p = os.path.join(HERE, "px_daily.csv")
    for r in csv.DictReader(open(p, encoding="utf-8")) if os.path.exists(p) else []:
        q = Q[r["map"]].get(r["folder"])
        if q and q[2] == r["base_date"] and abs(q[1] / float(r["base_close"]) - 1) < 1e-9 and r["date"] > q[2]:
            Q[r["map"]][r["folder"]] = (q[0], float(r["close"]), r["date"], *q[3:])
    return Q


def num(x):
    return f"{x:,.0f}" if abs(x) >= 1000 else f"{x:,.1f}" if abs(x) >= 200 else f"{x:,.2f}"


def stale_txt(old, new):
    return f"下方內文寫的評等是「{old}」，換價後已改為「{new}」；內文還沒重寫，其中的評等理由請以本框為準"


def box(q, body_date, body_rating=None):
    ccy, px, day, tp, mday, ver, short = q
    u = tp / px - 1
    r = rating(u)
    up = f"{u * 100:+.1f}%".replace("-", "−")
    un = UNIT.get(ccy, ccy)
    note = []
    if short:
        note.append(f"評等是投資建議：估值面為{r}，但收支關卡不通過，列為收支不足")
    if mday and mday < day:
        note.append(f"目標價是模型用 {mday} 的股價算的（每週重算者下次換價時更新），之後同業股價的變動還沒反映")
    now = "收支不足" if short else r
    if body_rating and body_rating != now:
        note.append(f'<b style="color:#c62f30">{stale_txt(body_rating, now)}</b>')
    if body_date[:10] != day:
        note.append(f"下方內文寫於現價日 {body_date[:10] or '不明'}；現價、上檔空間與評等以本框為準")
    n = f'<div style="font-size:13.5px;color:#5f6368;margin-top:4px">{"；".join(note)}。</div>' if note else ""
    col, show = RCOL["放空" if short else r], "收支不足" if short else r   # 先取出：Python 3.11 的 f-string 不能巢狀同一種引號
    return (f'{A}<div class="pxnow" style="background:#fff;border:1px solid #e6e8eb;border-left:6px solid {col};border-radius:10px;padding:10px 16px;margin:12px 0;line-height:1.6">'
            f'<b>最新價格（自動更新）</b>　收盤 <b>{num(px)}</b> {un}（{day}）｜目標價 <b>{num(tp)}</b> {un}（模型 {ver}）｜'
            f'上檔空間 <b>{up}</b>｜評等 <b style="color:{col}">{show}</b>{n}</div>{B}')


def box_tw(old, new):
    """地圖不列目標價（台股）或暫停評等的公司平常不放框；只有內文評等過時才放提示。"""
    col, show = RCOL["放空" if short else r], "收支不足" if short else r   # 先取出：Python 3.11 的 f-string 不能巢狀同一種引號
    return (f'{A}<div class="pxnow" style="background:#fff;border:1px solid #e6e8eb;border-left:6px solid #c62f30;border-radius:10px;padding:10px 16px;margin:12px 0;line-height:1.6">'
            f'<b>評等（自動更新）：{new}</b><div style="font-size:13.5px;color:#c62f30;margin-top:4px">{stale_txt(old, new)}。</div></div>{B}')


def main():
    from body_facts import body, map_ratings
    args = sys.argv[1:]
    check = "--check" in args
    d = args[args.index("--dir") + 1] if "--dir" in args else os.path.join(HERE, "site")
    default = "--dir" not in args
    Q = with_daily(quotes()) if "--daily" in args else quotes()
    obs = {r["folder"] for r in csv.DictReader(open(os.path.join(ROOT, "markets/prices/observe_list.csv"), encoding="utf-8"))}
    rows, bad, n, M = [], [], 0, map_ratings()
    for m in csv.DictReader(open(os.path.join(HERE, "manifest.csv"), encoding="utf-8")):
        f, fp = m["folder"], os.path.join(d, m["folder"] + ".html")
        q = Q[m["home"]].get(f)
        st = "觀察名單（凍結）" if f in obs else "未上市或無目標價" if not q else "模型落後" if (q[4] or "") < q[2] else "最新"
        if q:
            u = q[3] / q[1] - 1
            rows.append([f, m["name"], m["home"], q[2], q[1], q[4] or "", q[3], round(u, 6), "收支不足" if q[6] else rating(u), m["price_date"], st])
        else:
            rows.append([f, m["name"], m["home"], "", "", "", "", "", "", m["price_date"], st])
        if not os.path.exists(fp):
            if default:
                bad.append(f"{f}：閱讀頁不存在")
            continue
        old = open(fp, encoding="utf-8").read()
        t = re.sub(re.escape(A) + ".*?" + re.escape(B), "", old, flags=re.S)
        if q and f not in obs:
            if t.count("</header>") != 1:
                bad.append(f"{f}：找不到唯一的 </header>"); continue
            t = t.replace("</header>", "</header>" + box(q, m["price_date"], body(t)["rating"]), 1)
            n += 1
        elif not q and f in M and body(t)["rating"] and body(t)["rating"] != M[f][0][0]:
            if t.count("</header>") != 1:
                bad.append(f"{f}：找不到唯一的 </header>"); continue
            t = t.replace("</header>", "</header>" + box_tw(body(t)["rating"], M[f][0][0]), 1)
        if t != old:
            if check:
                bad.append(f"{f}：最新價格框和地圖現值不同（請重跑 refresh_px.py）")
            else:
                open(fp, "w", encoding="utf-8").write(t)
    if default and not check:
        with open(os.path.join(HERE, "px_status.csv"), "w", encoding="utf-8", newline="") as fo:
            w = csv.writer(fo, lineterminator="\n")
            w.writerow(["folder", "name", "map", "close_date", "close", "model_px_date", "tp", "upside", "rating", "page_text_date", "status"])
            w.writerows(rows)
    cnt = {}
    for r in rows:
        cnt[r[-1]] = cnt.get(r[-1], 0) + 1
    print(f"最新價格框 {n} 頁；" + "、".join(f"{k} {v}" for k, v in sorted(cnt.items())))
    for b in bad:
        print("  ", b)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
