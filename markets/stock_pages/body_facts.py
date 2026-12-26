"""閱讀頁內文的評等、目標價、上檔空間，和地圖現值逐檔比對（2026-12-26）。

起因：耐世特、小馬、文遠、極智嘉的頁首價格框已是中立，內文標題還停在換價前的評等。
內文是某一天的快照，目標價會隨同業股價小幅移動；評等不同、目標價差超過 TP_TOL、或讀的模型版本不同，就要重出內文。
check.py --body（發布內文前必跑）不一致即擋下；每週自動換價只換價格框，此時由 refresh_px.py 在框內寫明內文評等已過時。"""
import csv, html, json, os, re

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
TP_TOL = 0.10
RT = "強力買進|買進|中立|放空|強力放空|收支不足|暫停評等"
BOX = re.compile("<!--PXNOW-->.*?<!--/PXNOW-->", re.S)


def body(page):
    """頁面 HTML → {rating, tp, up}；讀的是命題之前的結論區，讀不到的欄位是 None。"""
    t = BOX.sub("", page)
    t = re.sub(r"<!--FIXNOTE-->.*?<!--/FIXNOTE-->|<(style|script|svg)\b.*?</\1>", "", t, flags=re.S)
    t = re.sub(r"[|\s]*\|[|\s]*", "|", html.unescape(re.sub(r"<[^>]+>", "|", t)))
    i = t.find("1　命題")
    t = t[:i] if i > 0 else t[:4000]
    r = re.search(r"\|評等[：:]\s*\|?(" + RT + ")", t) or re.search(r"\|(" + RT + r")\|", t)
    n = lambda m: float(m[1].replace(",", "").replace("−", "-")) if m else None
    return {"rating": r and r[1], "tp": n(re.search(r"\|加權目標價\|([\d,.]+)\|", t)), "up": n(re.search(r"上檔 ([+−-][\d.]+)%", t))}


def map_ratings():
    """{資料夾: (評等, 上檔空間, 目標價或 None, 模型版本)}；實體 AI 的台股在地圖上不列目標價。"""
    from refresh_px import quotes, rating
    out = {}
    for Q in quotes().values():
        for f, q in Q.items():
            u = q[3] / q[1] - 1
            out.setdefault(f, []).append(("收支不足" if q[6] else rating(u), u, q[3], q[5]))
    d = json.load(open(os.path.join(ROOT, "physical_ai/map/dist/data.json"), encoding="utf-8"))
    for tk, m in d["models"].items():
        v = d["valuation"].get(tk)
        if v and (v.get("tp") is None or v.get("tier") == "暫停評等") and v.get("tier") and v.get("up") is not None:
            out[m["folder"]] = [(v["tier"], v["up"], None, m["ver"])]
    return out


def mismatches(site=None):
    """[(資料夾, 名稱, 內文評等, 地圖評等, 原因)]"""
    site, M, bad = site or os.path.join(HERE, "site"), map_ratings(), []
    obs = {r["folder"] for r in csv.DictReader(open(os.path.join(ROOT, "markets/prices/observe_list.csv"), encoding="utf-8"))}
    for m in csv.DictReader(open(os.path.join(HERE, "manifest.csv"), encoding="utf-8")):
        fp = os.path.join(site, m["folder"] + ".html")
        if m["folder"] not in M or not os.path.exists(fp):
            continue
        t = open(fp, encoding="utf-8").read()
        b = body(t)
        no_view = m["folder"] in obs and "不評等" in t  # 觀察名單中寫明不評等的頁面，內文本來就沒有評等
        for r, u, tp, ver in M[m["folder"]]:
            why = []
            if no_view and b["rating"] is None:
                pass
            elif b["rating"] is None:
                why.append("內文讀不到評等")
            elif b["rating"] != r:
                why.append(f"內文評等 {b['rating']}、地圖 {r}（{u:+.1%}）")
            if tp and b["tp"] and abs(b["tp"] / tp - 1) > TP_TOL:
                why.append(f"內文目標價 {b['tp']:,}、地圖 {tp:,.2f}")
            if m["model_version"] and ver and m["model_version"] != ver:
                why.append(f"內文讀模型 {m['model_version']}、地圖讀 {ver}")
            if why:
                bad.append((m["folder"], m["name"], b["rating"], r, "；".join(why)))
    return bad


if __name__ == "__main__":
    for x in mismatches():
        print(*x)
