"""手寫數字檢查器（2026-12-26）：找出閱讀頁裡「寫在產生程式／設定檔、不是讀自模型」且含數字的句子，逐個數字對回登錄清單與模型活頁簿。

做法：用語法樹取出該頁產生程式（含它引用的設定檔）的所有文字常數，留下真的出現在頁面上的；共用元件的樣板文字、以及出現在 8 頁以上的句子不算。
每個數字找同量級、四捨五入相符的格（登錄清單優先，其次活頁簿），再用列名和句子的共同字挑出最像的幾格，記進基線：
  對得到＝有列名也相近的格；疑似＝只有數值相同、列名不相干，或只有一位有效數字，不能當證據；對不到＝公司說法、外部數字、或假設區間，要人工看來源。
換模型後用同一批格重算：基線對得到、現在對不到 → 必改（並列出該格的新值）。
另外不靠數字抓三種過期說法：和現行評等相反的句子（評等已是中立還寫「就變中立」）、差距算成負的句子、寫死的上游版本不是現行版。

用法（repo 根目錄；頁面與登錄清單先用 batch_reissue.py 產到 <夾>）：
  python3 markets/stock_pages/src/check_handwritten.py --all72 --dir /tmp/w/batch --write-baseline    現行模型建基線（src/handwritten_baseline.json）
  python3 markets/stock_pages/src/check_handwritten.py --all72 --dir /tmp/w/batch                     換模型後比對；有必改即結束碼 1
  python3 markets/stock_pages/src/check_handwritten.py wus tsmc --dir /tmp/w/batch --list             逐句列出（含對不到、疑似）
  --md 檔名 另存清單。活頁簿讀 $REPO（預設本 repo）。"""
import argparse, ast, csv, functools, glob, html as H, json, os, re, subprocess, sys, tempfile
from concurrent.futures import ThreadPoolExecutor

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(os.path.dirname(os.path.dirname(HERE))); REPO = os.environ.get("REPO", ROOT)
BASE = os.path.join(HERE, "handwritten_baseline.json")
SHARED = {"lib", "stocklib", "hwfam", "v01", "bk"}      # 樣板文字；上游版本另查
RT = "強力買進|強力放空|買進|中立|放空"
NUM = re.compile(r"(?<![\dA-Za-z.,])([+\-−]?\d[\d,]*(?:\.\d+)?)(\s?%|\s?億|\s?兆|\s?倍)?")
SKIP_AFTER = re.compile(r"\s?(?:年|月|日|個月|季|週|家|種|檔|頁|節|項|位|吋|奈米|次|層|股|個|座|\d|/\d)")
SKIP_BEFORE = re.compile(r"(?:圖|表|第|v|V|FY|CY|Q|H|T|M|L|G|N|×|x|/|-|年|月)\s?$")


def norm(s):
    s = re.sub(r"<[^>]+>", "", s); s = H.unescape(s)
    s = re.sub("[\u2060\u2061\u2062]", "", s); s = re.sub(r"日曆年 ?|FY(?=20\d\d)", "", s)
    return re.sub(r"\s+", "", re.sub(r"(20\d\d)(–20\d\d)? ?年", r"\1\2", s))


@functools.lru_cache(None)
def literals(mod):
    """[(片段原文, 正規化)]：模組裡含數字的文字常數；標籤、換行、句號處切開。"""
    out = []
    for n in ast.walk(ast.parse(open(os.path.join(HERE, mod + ".py"), encoding="utf-8").read())):
        if isinstance(n, ast.Constant) and isinstance(n.value, str) and re.search(r"\d", n.value):
            for x in re.split(r"<[^>]+>|\n|(?<=[。；])", n.value):
                k = norm(x)
                if re.search(r"\d", k) and len(re.findall(r"[\u4e00-\u9fff]", k)) >= 3:
                    out.append((x.strip(), k))
    return out


CLAIM = re.compile(rf"{RT}|看多|看空|(?:高|低)於現價|比(?:樂觀|保守|基準)情境|兩個方法|持平|見頂|倍增|回落|不再成長|最(?:大|低|高)的")


@functools.lru_cache(None)
def claims(mod):
    """不含數字、但講評等或估值高低的手寫句子（數字對不出來，換模型後要人工看）。"""
    out = []
    for n in ast.walk(ast.parse(open(os.path.join(HERE, mod + ".py"), encoding="utf-8").read())):
        if isinstance(n, ast.Constant) and isinstance(n.value, str) and CLAIM.search(n.value):
            for x in re.split(r"<[^>]+>|\n|(?<=[。；])", n.value):
                if CLAIM.search(x) and not re.search(r"\d", x) and len(re.findall(r"[\u4e00-\u9fff]", x)) >= 8:
                    out.append((x.strip(), norm(x)))
    return out


@functools.lru_cache(None)
def modules(mod):
    """產生程式與它引用的 src 模組（共用元件除外）。"""
    seen, todo = set(), [mod]
    while todo:
        m = todo.pop()
        if m in seen or m in SHARED or not os.path.exists(os.path.join(HERE, m + ".py")):
            continue
        seen.add(m); t = open(os.path.join(HERE, m + ".py"), encoding="utf-8").read()
        todo += re.findall(r"^\s*(?:from|import) (\w+)", t, re.M) + re.findall(r'__import__\("(\w+)"\)', t)
    return sorted(seen)


def main_text(t):
    """頁面內文（去掉價格框、修正方塊、觀察框、依讀法一句），一行一句。"""
    t = re.sub(r"<!--(PXNOW|FIXNOTE|RERATE)-->.*?<!--/\1-->", "", t, flags=re.S)
    t = re.sub(r'<div class="obsnote".*?</div>|<b>評等依電力讀法而定：</b>[^<]*|<style.*?</style>|<script.*?</script>|<svg.*?</svg>|<header.*?</header>', "", t, flags=re.S)
    t = re.sub(r"</?(b|span|i|sup|sub|em|strong)\b[^>]*>", "", t)
    return [H.unescape(x).strip() for x in re.split(r"<[^>]+>|(?<=[。；])", t) if x and x.strip()]


def tokens(s):
    """句子裡要核對的數字：[(字面, 值, 小數位, 單位, 是否約數, 是否一位有效數字)]；年份、日期、圖表編號、版本、計數不算。"""
    out = []
    for m in NUM.finditer(s):
        raw, unit = m[1], (m[2] or "").strip()
        if not unit and SKIP_AFTER.match(s[m.end():]) or SKIP_BEFORE.search(s[:m.start()]) and not unit:
            continue
        v = float(raw.replace(",", "").replace("−", "-"))
        if not unit and re.fullmatch(r"(19|20)\d\d", raw):
            continue
        d = len(raw.split(".")[1]) if "." in raw else 0
        sig = len(raw.replace(",", "").replace(".", "").strip("+-−0"))
        out.append((m[0].strip(), abs(v), d, unit, bool(re.search(r"(約|近|逾|超過|左右)\s?$", s[:m.start()])), sig < 2))
    return out


def hit(v, d, unit, approx, c):
    sc = (100,) if unit == "%" else (1, 10, 0.01) if unit in ("億", "兆") else (1,)
    tol = max(0.5 * 10 ** -d * 1.0001, 0.02 * v if approx else 0)
    return any(abs(abs(c) * k - v) <= tol for k in sc)


def pool(f, d):
    """{鍵: (值, 列名)}：登錄清單與活頁簿的全部數值格。鍵用列名而不是列號，模型加列後仍對得上。"""
    P, seen = {}, {}
    def add(k, v, lab):
        seen[k] = seen.get(k, 0) + 1; P[f"{k}#{seen[k]}"] = (v, lab)
    for r in json.load(open(os.path.join(d, f + ".json"), encoding="utf-8")):
        if isinstance(r["value"], (int, float)):
            add(f"清單|{r['fig']}|{r['label']}", float(r["value"]), r["label"])
    xs = sorted(glob.glob(os.path.join(REPO, f, "dist", "*.xlsx")))
    if xs:
        with tempfile.TemporaryDirectory() as tmp:
            subprocess.run([sys.executable, os.path.join(REPO, "tools/textdb/export_cells.py"), xs[-1], "--out", tmp], check=True, capture_output=True)
            R = list(csv.DictReader(open(tmp + "/cells.csv", encoding="utf-8")))
        A = {(r["sheet"], r["cell"][1:]): r["value"].strip() for r in R if re.fullmatch(r"A\d+", r["cell"])}
        for r in R:
            c, i = re.match(r"([A-Z]+)(\d+)", r["cell"]).groups()
            if c != "A" and r["type"] != "s":
                try:
                    v = float(r["value"])
                except ValueError:
                    continue
                lab = A.get((r["sheet"], i), "")
                add(f"{r['sheet']}|{lab[:60] or r['cell']}|{c}", v, lab)
    return P


STOP = {"營收", "成長", "假設", "模型", "目標", "標價", "基準", "情境", "公司", "美元", "億元", "十億", "比較", "以上", "不是", "2026", "2027", "2028", "年的", "列名"}
grams = lambda s: {s[i:i + 2] for i in range(len(s) - 1) if re.fullmatch(r"[\u4e00-\u9fff]{2}|[A-Za-z]{2}", s[i:i + 2])} - STOP


def match(tok, sent, P):
    raw, v, d, unit, ap, weak = tok
    g = grams(sent)
    c = [(len(g & grams(lab)), k.startswith("清單|"), k) for k, (x, lab) in P.items() if hit(v, d, unit, ap, x)]
    if not c:
        return "對不到", []
    best = max(x[0] for x in c)
    if weak or best < 2:
        return "疑似", []
    return "對得到", [k for s, _, k in sorted(c, key=lambda x: (-x[0], not x[1], x[2])) if s == best][:5]


def pages(F, d, cmds):
    """每頁的手寫句：{資料夾: [句子]}。"""
    T = {f: main_text(open(os.path.join(d, f + ".html"), encoding="utf-8").read()) for f in F}
    K = {f: "\n".join(norm(x) for x in T[f]) for f in F}; out, cnt, cl = {}, {}, {}
    for f in F:
        mods = modules(cmds[f].split()[0][:-3])
        ls = {k: x for m in mods for x, k in literals(m) if k in K[f]}; cl[f] = {k: x for m in mods for x, k in claims(m) if k in K[f]}
        for k in [*ls, *cl[f]]:
            cnt[k] = cnt.get(k, 0) + 1
        out[f] = ls
    res = {}
    for f in F:
        ks = [k for k in out[f] if cnt[k] < 8]
        S = []
        for s in T[f]:
            n = norm(s); own = [k for k in ks if k in n]
            if own:
                S.append((s, "｜".join(out[f][k] for k in own)))   # 句子、其中手寫的片段
        res[f] = list(dict.fromkeys(S))
    return T, res, {f: [x for k, x in cl[f].items() if cnt[k] < 8] for f in F}


def stale(T, rate, cur):
    """不靠數字的過期說法：[(類別, 句子)]。"""
    out = []
    for s in T:
        if rate and re.search(rf"(?:就|會|才|直接)(?:變|變成|到|是|降到|升到|回到|降為|升為)?(?<!強力){rate}(?!與|、|的界線|和)", s) and not re.search(rf"[變成到](?:了)?{rate}(?:的目標價|要|是)|仍|都是|也是|還是", s):
            out.append(("和現行評等相反", s))
        if re.search(r"(?:只差|還差|少掉約|超過約|再高|再低|再少|再多|高出|低於約|少|多) ?[-−]\d", s):
            out.append(("差距算成負的", s))
    for s in T:
        for a, v in re.findall(r"(Siliconomics|Wattonomics)[^。；]{0,6}?(v\d+\.\d+(?:\.\d+)?)", s):
            if cur.get(a) and v != cur[a]:
                out.append(("上游版本不是現行版", s)); break
    return list(dict.fromkeys(out))


def upstream():
    p = os.path.join(REPO, "siliconomics/data/CURRENT_SNAPSHOT")
    m = re.search(r"v\d+\.\d+(?:\.\d+)?", open(p, encoding="utf-8").read()) if os.path.exists(p) else None
    return {"Siliconomics": m and re.sub(r"^(v\d+\.\d+)\.0$", r"\1", m[0])}


def hard_numbers():
    """個股程式碼裡寫死的長數值（四位以上有效數字的小數）：換模型後一定過期。"""
    for m in sorted({x for r in csv.DictReader(open(os.path.join(HERE, "batch72.csv"), encoding="utf-8")) for x in modules(r["cmd"].split()[0][:-3])}):
        p = os.path.join(HERE, m + ".py")
        for n in ast.walk(ast.parse(open(p, encoding="utf-8").read())):
            if isinstance(n, ast.Constant) and isinstance(n.value, float) and "e" not in repr(n.value) and len(repr(n.value).replace(".", "").strip("0")) >= 5:
                yield m, n.lineno, n.value


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("folders", nargs="*"); ap.add_argument("--all72", action="store_true"); ap.add_argument("--dir", default="/tmp/w/batch")
    ap.add_argument("--write-baseline", action="store_true"); ap.add_argument("--list", action="store_true"); ap.add_argument("--md")
    A = ap.parse_args(); R = {r["folder"]: r for r in csv.DictReader(open(os.path.join(HERE, "batch72.csv"), encoding="utf-8"))}
    F = list(R); W = set(F if A.all72 else A.folders)       # 樣板判斷要看全部頁，所以一律讀 72 頁的文字
    F = [f for f in F if os.path.exists(f"{A.dir}/{f}.html") and os.path.exists(f"{A.dir}/{f}.json")]
    T, res, CL = pages(F, A.dir, {f: R[f]["cmd"] for f in F}); F = [f for f in F if f in W]
    if W - set(F):
        print("沒有草稿：", "、".join(sorted(W - set(F))))
    with ThreadPoolExecutor(4) as ex:
        PL = dict(zip(F, ex.map(lambda f: pool(f, A.dir), F)))
    old = json.load(open(BASE, encoding="utf-8")) if os.path.exists(BASE) else {}
    base, cur, md, must, tot = {}, upstream(), [], 0, {"對得到": 0, "疑似": 0, "對不到": 0}
    for f in F:
        b, rows, cnt = old.get(f, {}), [], {"對得到": 0, "疑似": 0, "對不到": 0}
        for s, own in res[f]:
            for tok in tokens(own):
                if tok[0] not in own:
                    continue
                k = f"{norm(own)[:80]}|{tok[0]}"; st, ks = match(tok, s, PL[f]); cnt[st] += 1; tot[st] += 1
                base.setdefault(f, {})[k] = {"st": st, "keys": ks, "s": s[:160]}
                if not A.write_baseline and b.get(k, {}).get("st") == "對得到":
                    now = [(x.split("#")[0], PL[f][x][0]) for x in b[k]["keys"] if x in PL[f]]
                    if not any(hit(tok[1], tok[2], tok[3], tok[4], v) for _, v in now):
                        rows.append(("必改", tok[0], s, "；".join(f"{x}＝{v * (100 if tok[3] == '%' else 1):,.4g}{'%' if tok[3] == '%' else ''}" for x, v in now[:3]) or "原本對到的格不見了")); must += 1
                elif not A.write_baseline and st == "對不到" and b.get(k, {}).get("st") == "疑似":
                    rows.append(("要看", tok[0], s, "原本有同值的格，換模型後沒有了"))
                elif A.list or A.md:
                    rows.append((st, tok[0], s, "、".join(x.split("#")[0] for x in ks[:2])))
        rate = next((r["value"] for r in json.load(open(f"{A.dir}/{f}.json", encoding="utf-8")) if r["fig"] == "橫幅" and "投資建議" in r["label"]), "")
        q = stale(T[f], rate, cur); must += sum(1 for c, _ in q if c == "和現行評等相反" or c == "差距算成負的")
        print(f"{f}（{R[f]['company']}，{rate}）：手寫含數字的句子 {len({s for s, _ in res[f]})}；數字 對得到 {cnt['對得到']}、疑似 {cnt['疑似']}、對不到 {cnt['對不到']}" + f"；不含數字的評等或高低說法 {len(CL[f])}" + (f"；過期說法 {len(q)}" if q else ""))
        L = [f"[{a}] {n}　{s[:200]}" + (f"　← {w}" if w else "") for a, n, s, w in rows] + [f"[{c}] {s[:200]}" for c, s in q] + [f"[說法] {x[:200]}" for x in CL[f]]
        for x in L if (A.list or not A.write_baseline) else []:
            if A.list or not x.startswith(("[對", "[疑", "[上游", "[說法")):
                print("   ", x)
        md += [f"\n## {f}（{R[f]['company']}）"] + ["- " + x for x in L]
    print(f"合計 {len(F)} 頁：對得到 {tot['對得到']}、疑似 {tot['疑似']}、對不到 {tot['對不到']}；必改 {must}")
    if A.write_baseline:
        json.dump({**old, **base}, open(BASE, "w", encoding="utf-8"), ensure_ascii=False, indent=0); print("基線寫入", os.path.relpath(BASE, ROOT))
    if A.md:
        md += ["\n## 程式碼裡寫死的長數值"] + [f"- {m}.py:{i}　{v}" for m, i, v in hard_numbers()]
        open(A.md, "w", encoding="utf-8").write("\n".join(md) + "\n")
    sys.exit(1 if must and not A.write_baseline else 0)


if __name__ == "__main__":
    main()
