"""個股閱讀頁批次重出（2026-12-26）：模型換版後，一次重出多檔內文、加「這次改了什麼」方塊、更新 site／ledger／manifest。

名單與產生程式在 batch72.csv（folder, company, code, name, cmd）；不在表內但有 pai_cfg/<資料夾>.py 的用 pai.py。
在 repo 根目錄執行：
  python3 markets/stock_pages/src/batch_reissue.py --all72                         只產草稿到 --out（預設 /tmp/w/batch），不動 site
  python3 markets/stock_pages/src/batch_reissue.py gce nvidia --params p.json --readings 三欄.csv --apply   產頁並寫入 site、ledger、manifest，再換價格框
  python3 markets/stock_pages/src/batch_reissue.py --all72 --verify                可重現性：找出 site 頁當時讀的模型版本重跑，逐句比對
  python3 markets/stock_pages/src/batch_reissue.py wus --sim '{"wus": 80}' --params p.json --readings 三欄.csv --apply   試跑：目標價改成 80，全部寫在 <out>/simroot
順序：模型定稿 → 三張地圖重出（data.json 有新模型版本）→ 本程式 --apply → check.py --body → 發布。

參數檔（JSON；格式見 batch_params_example.json）：
  id      這一批的代號；同一批重跑會沿用第一次記下的「前次」值與版本，不會重複升版
  upstream_note  取代各頁待決事項裡「Wattonomics v0.4.0 的新 GW 已出來…本頁讀的是重建後的模型」那句（約 57 頁共用）
  date    20261227；note 頁首版本說明（最後要保留「從底層資料重做」）
  px_only  {資料夾: {px, tp}}：只更新收盤價（含同業）、上游還沒改時的目標價；給了就把上檔變化拆成股價與上游兩段
  common  上游共用原因（一段）；pages.<資料夾> 可寫 why（逐檔補充，評等改變的必填）、weak（最脆弱的地方）、no_common（不放共用段）、
          no_readings（不加「依讀法而定」一句）、obs_sub（觀察名單說明框 [[舊字, 新字]]）、accept（已人工確認的「需改寫」項目，寫關鍵字）
前次現價、目標價、評等讀目前 site 頁與 ledger；現在的值讀新頁與新 ledger，都不手寫。舊的修正紀錄只留最近一次，收進可展開區。
產生程式印出的「需改寫」＝手寫句子的前提和新數字不合（stocklib.judge）；該檔不會 --apply，改好設定檔或在 accept 註明後再跑。"""
import argparse, csv, difflib, html as H, json, os, re, shutil, subprocess, sys, tempfile
from concurrent.futures import ThreadPoolExecutor
from check_handwritten import main_text, stale

HERE = os.path.dirname(os.path.abspath(__file__)); SP = os.path.dirname(HERE); ROOT = os.path.dirname(os.path.dirname(SP))
VER = re.compile(r"個股閱讀頁 (v\d+\.\d+)（([^）]*)）")
SUB = re.compile(r"｜模型 (v[\d.]+)｜(?:現價日|最新收盤) (\d{4}-\d\d-\d\d)")
RATE = re.compile(r"<b>評等：([^。<（]+)[^。<]*。?[^<]*</b>")
UPNOTE = re.compile(r"Wattonomics v0\.4\.0 的新 GW 已出來，[^<]*?本頁讀的是[^；<]*重建後的模型(?=；)")
ORDER = ["強力放空", "放空", "中立", "買進", "強力買進"]
rd = lambda p: open(p, encoding="utf-8").read()


def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


def num(v):
    return f"{v:,.0f}" if abs(v) >= 1000 else f"{v:,.1f}" if abs(v) >= 100 else f"{v + 1e-9:,.2f}"   # 位數同 rerate_note.py


pc = lambda u: f"{u:+.1%}".replace("-", "−")


def targets():
    return {r["folder"]: r for r in csv.DictReader(open(os.path.join(HERE, "batch72.csv"), encoding="utf-8"))}


def command(f, T):
    if f in T:
        return T[f]["cmd"].split()
    if os.path.exists(os.path.join(HERE, "pai_cfg", f + ".py")):
        return ["pai.py", f]
    if os.path.exists(os.path.join(HERE, f + ".py")):   # 自己有產生程式的（intuit、palantir、paloalto 等）
        return [f + ".py"]
    raise SystemExit(f"{f}：batch72.csv 沒有這檔，也沒有 pai_cfg/{f}.py 或 {f}.py")


def generate(f, cmd, out, repo, env=None):
    """跑產生程式；回傳 (成功, 需改寫清單, 錯誤訊息)。"""
    page, led = os.path.join(out, f + ".html"), os.path.join(out, f + ".json")
    for p in (page, led):
        if os.path.exists(p):
            os.remove(p)
    r = subprocess.run([sys.executable, os.path.join(HERE, cmd[0]), *cmd[1:], page, led], capture_output=True, text=True, cwd=ROOT,   # 延後情境結果檔用相對路徑
                       env={**os.environ, "REPO": repo, "STOCK_LENIENT": "1", **(env or {})})
    todo = [x[4:] for x in r.stderr.splitlines() if x.startswith("需改寫：")]
    ok = r.returncode == 0 and os.path.exists(page) and os.path.exists(led)
    return ok, todo, "" if ok else "\n".join(r.stderr.strip().splitlines()[-4:])


# ───── 讀頁 ─────
def head(L, *labs):
    return next(float(r["value"]) for lab in labs for r in L if r["fig"] == "橫幅" and r["label"].startswith(lab) and isinstance(r["value"], (int, float)))


def facts(t, L):
    """頁面與登錄清單 → 現價、目標價、評等、模型版本、現價日。"""
    mv, d = SUB.search(t).groups()
    lead = t[t.index("重點觀察</h3>"):]
    return {"px": head(L, "最新收盤", "現價", "模型現價"), "tp": head(L, "加權目標價"), "r": RATE.search(lead)[1].strip(), "mver": mv, "d": d}


def old_record(old, d0, ver0):
    """目前 site 頁上最近一次的修正紀錄 → 收合的舊紀錄（更早的不再帶）。"""
    m = re.search(r"<!--RERATE-->(.*?)<!--/RERATE-->", old, re.S) or re.search(r"<!--FIXNOTE-->(.*?)<!--/FIXNOTE-->", old, re.S)
    if not m or "<details" in m[1]:
        return ""
    inner = re.sub(r' data-(batch|prev)="[^"]*"', "", m[1]).strip()
    return f'<!--FIXNOTE--><details class="more"><summary>前一次改版的紀錄（{ver0}；數字都以 {d0} 收盤計，評等是當時的，現在的以頁首為準）</summary>{inner}</details><!--/FIXNOTE-->\n'


def reading_line(r, cur):
    """三種電力讀法的評等 → 一句話；三種相同或沒有完整試算時不寫。r＝三欄 CSV 的一列。"""
    if not r or not r["是否依讀數而定"].startswith("依讀數而定"):
        return "", ""
    if r["新基準評等"] != cur:
        return "", f"三欄 CSV 的新基準評等是 {r['新基準評等']}、本頁是 {cur}，沒有加「依讀法而定」一句（請更新 CSV）"
    lo, hi = r["機房側評等"], r["晶片側評等"]
    mv = lambda x: ("升為" if ORDER.index(x) > ORDER.index(cur) else "降為") + x
    a = f"若採較低讀法（按機房側估），評等會{mv(lo)}" if lo != cur else ""
    b = f"若採較高讀法（按晶片側估），評等會{mv(hi)}" if hi != cur else ""
    if not (a or b):
        return "", ""
    s = "；".join(x for x in (a, b) if x) if a and b else a + "；採較高讀法則不變" if a else b + "；採較低讀法則不變"
    return f"<b>評等依電力讀法而定：</b>2027 年 AI 電力{s}。", ""


def change_box(p0, p1, P, d, meta, xp=None):
    """xp＝只換收盤價（含同業股價）、上游還沒改時的目標價；給了就把上檔的變化拆成「股價」與「上游」兩段。沒有給時，中間列只換自己的股價。"""
    um_tp = xp or p0["tp"]
    u0, um, u1 = p0["tp"] / p0["px"] - 1, um_tp / p1["px"] - 1, p1["tp"] / p1["px"] - 1
    chg, dt = p0["r"] != p1["r"], p1["tp"] / p0["tp"] - 1
    same_px = abs(p1["px"] / p0["px"] - 1) < 1e-9
    rows = [[f"前次內文（{p0['d']}，模型 {p0['mver']}）", num(p0["px"]), num(p0["tp"]), pc(u0), p0["r"]]]
    if xp and (not same_px or abs(xp / p0["tp"] - 1) > 0.0005) or not xp and not same_px:
        rows.append(["只更新股價（含同業）" if xp else "只有自己的股價變", num(p1["px"]), num(um_tp), pc(um), rating(um)])
    rows.append([f"現在（{p1['d']}，模型 {p1['mver']}）", num(p1["px"]), num(p1["tp"]), pc(u1), p1["r"]])
    trs = "".join("<tr>" + "".join(f'<td class="{"n" if 0 < i < 4 else ""}">{H.escape(c)}</td>' for i, c in enumerate(r)) + "</tr>" for r in rows)
    e = lambda s: H.escape(s) if s else ""
    lead = (f"評等由{p0['r']}改為<b>{p1['r']}</b>。" if chg else f"評等維持<b>{p1['r']}</b>。")
    lead += (f"目標價 {num(p1['tp'])}，和前次幾乎相同" if abs(dt) < 0.0005 else f"目標價由 {num(p0['tp'])} 改為 <b>{num(p1['tp'])}</b>（{pc(dt)}）") + f"，上檔空間由 {pc(u0)} 變成 <b>{pc(u1)}</b>。"
    who = "股價（含同業股價）" if xp else "自己的股價"
    if chg and len(rows) == 3:
        lead += f"只更新{who}就會改變評等。" if rating(um) == p1["r"] else f"只更新{who}時評等還是{rating(um)}，是模型的輸入改了才跨過界線。" if rating(um) == p0["r"] else ""
    if xp and abs(u1 - u0) >= 0.01:
        a, b = (um - u0) * 100, (u1 - um) * 100; pt = lambda v: f"{abs(v):.1f} 點"
        lead += (f"上檔{'少' if u1 < u0 else '多'}了 {pt(a + b)}：" + ("幾乎全部來自股價。" if abs(b) < 0.3 else "幾乎全部來自上游改版。" if abs(a) < 0.3 else
                 f"股價占 {pt(a)}，上游改版占 {pt(b)}。" if a * b > 0 else f"股價使它{'多' if a > 0 else '少'} {pt(a)}，上游改版使它{'多' if b > 0 else '少'} {pt(b)}。"))
    why = "" if d.get("no_common") else e(P.get("common", ""))
    edge = min(abs(u1 - b) for b in (0.5, 0.25, -0.25, -0.5))
    return (f'<!--RERATE--><div class="lead" data-batch="{H.escape(P["id"])}" data-prev="{H.escape(json.dumps(meta, ensure_ascii=False))}"><h3>{"評等為什麼變了" if chg else "這次改了什麼"}</h3><p>{lead}</p>'
            + (f"<p><b>上游的原因：</b>{why}</p>" if why else "") + (f"<p><b>這一檔：</b>{e(d['why'])}</p>" if d.get("why") else "")
            + f'<div class="tw"><table><thead><tr><th></th><th class="n">現價</th><th class="n">目標價</th><th class="n">上檔</th><th>評等</th></tr></thead><tbody>{trs}</tbody></table></div>'
            f"<p>現在離最近的評等界線 {edge * 100:.1f} 個百分點。" + (f"<b>最脆弱的地方：</b>{e(d['weak'])}" if d.get("weak") else "") + "</p></div><!--/RERATE-->\n")


def finish(f, root, out, P, readings, man, h):
    """一檔：草稿 → 成品（字串）、manifest 新值、提醒。"""
    d = P.get("pages", {}).get(f, {}); warn = []
    site = os.path.join(root, "site", f + ".html"); old = rd(site)
    t, L = rd(os.path.join(out, f + ".html")), json.load(open(os.path.join(out, f + ".json"), encoding="utf-8"))
    p1 = facts(t, L)
    m = re.search(r'data-batch="([^"]*)" data-prev="([^"]*)"', old) or re.search(r'<!--batch:(.*?):(\{.*?\})-->', old)
    if m and H.unescape(m[1]) == P["id"]:   # 同一批重跑：前次值、版本、舊紀錄都沿用
        p0 = json.loads(H.unescape(m[2])); ver = man[h.index("version")]
        rec = (re.search(r"<!--FIXNOTE-->.*?<!--/FIXNOTE-->\n?", old, re.S) or [""])[0]
    else:
        p0 = facts(old, json.load(open(os.path.join(root, "ledger", f + ".json"), encoding="utf-8")))
        ver0 = man[h.index("version")]; a, b = ver0[1:].split("."); ver = f"v{a}.{int(b) + 1}"
        rec = old_record(old, p0["d"], ver0)
    x = P.get("px_only", {}).get(f); xp = x["tp"] if x and abs(x["px"] / p1["px"] - 1) < 1e-6 else None
    if x and not xp:
        warn.append(f"參數檔 px_only 的現價 {x['px']} 和本頁 {p1['px']} 不同，沒有拆股價與上游")
    if p0["r"] != p1["r"] and not d.get("why"):
        warn.append(f"阻擋：評等由{p0['r']}變成{p1['r']}，參數檔 pages.{f}.why 還沒寫")
    if rating(p1["tp"] / p1["px"] - 1) != p1["r"] and p1["r"] in ORDER:
        warn.append(f"阻擋：頁上評等 {p1['r']} 和目標價算出的 {rating(p1['tp'] / p1['px'] - 1)} 不同")
    obs = re.search(r'<div class="obsnote".*?</div>', old, re.S); since = re.search(r"(\d{4}-\d\d-\d\d) 列入觀察名單", old)
    t = re.sub(r"(資料：)[\w/]*/dist/", r"\1", t) if obs else t
    note = f"從底層資料重做；{since[1]} 列入觀察名單" if obs else P["note"] + (f"；{since[1]} 列入觀察名單" if since else "")
    if obs:   # 觀察名單：保留說明框，框內換模型版本與現價日，並寫這次重出的原因
        b = re.sub(r"現價日 \d{4}-\d\d-\d\d、模型 v[\d.]+，", f"現價日 {p1['d']}、模型 {p1['mver']}，", obs[0])
        for x, y in d.get("obs_sub", []):
            if x not in b and y not in b:
                warn.append(f"阻擋：觀察名單說明框找不到「{x}」")
            b = b if y in b else b.replace(x, y)
        b = re.sub(r"<br><b>這次重出（.*?(?=</div>)", "", b, flags=re.S)
        if "模型評等中立" in b and p1["r"] != "中立":
            warn.append(f"阻擋：觀察名單說明框寫「模型評等中立」，現在是 {p1['r']}（用 obs_sub 改）")
        u0, u1 = p0["tp"] / p0["px"] - 1, p1["tp"] / p1["px"] - 1; D = P["date"]
        s = ("模型版本沒變，" if p0["mver"] == p1["mver"] else f"模型 {p0['mver']} → {p1['mver']}，") + (f"加權目標價 {num(p1['tp'])}、上檔 {pc(u1)}，和前次幾乎相同，" if abs(p1["tp"] / p0["tp"] - 1) < 0.001 and abs(u1 - u0) < 0.001 else f"加權目標價由 {num(p0['tp'])} 變成 {num(p1['tp'])}，上檔由 {pc(u0)} 變成 {pc(u1)}，") + (f"評等仍是{p1['r']}。" if p0["r"] == p1["r"] else f"評等由{p0['r']}改為{p1['r']}。")
        s += ("" if d.get("no_common") else P.get("common", "")) + d.get("why", "")
        b = b[:-len("</div>")] + f"<br><b>這次重出（{D[:4]}-{D[4:6]}-{D[6:]}）</b>：{H.escape(s)}</div><!--batch:{P['id']}:{json.dumps(p0, ensure_ascii=False)}-->"
        assert t.count("</header>") == 1
        t = t.replace("</header>", "</header>" + b, 1)
    else:
        assert t.count("<nav>") == 1
        t = t.replace("<nav>", change_box(p0, p1, P, d, p0, xp) + rec + "<nav>")
    if P.get("upstream_note"):   # 各頁「待決事項」裡那句上游版本說明，一次換掉
        t = UPNOTE.sub(H.escape(P["upstream_note"]), t)
    elif UPNOTE.search(t) and P.get("common"):
        warn.append("頁上還有「Wattonomics v0.4.0 的新 GW 已出來…」的舊上游說明；參數檔給 upstream_note 就會一次換掉")
    warn += [f"阻擋：需改寫　{c}：{s[:120]}" for c, s in stale(main_text(t), p1["r"], {}) if not any(a in s for a in d.get("accept", []))]
    if readings and not d.get("no_readings"):
        s, w = reading_line(readings.get(f), p1["r"])
        warn += [w] if w else []
        if s:
            i = t.index("<li><b>評等：", t.index("重點觀察</h3>")); j = t.index("</li>", i)
            t = t[:j] + s + t[j:]
    t, n = VER.subn(f"個股閱讀頁 {ver}（{note}）", t); assert n >= 1, f
    new = dict(zip(h, man)); new.update(version=ver, date=P["date"], model_version=p1["mver"], price_date=p1["d"], source_file=f"{P['date']}_{new['name']}_個股閱讀頁_{ver}.html")
    t = hide_tp(t)
    return t, [new[k] for k in h], p0, p1, warn


def hide_tp(t):
    """台股頁對外不公開目標價（pai.py 的 notp）：把改版方塊裡以元計的目標價拿掉，只留上檔空間（2026-12-30）。"""
    if "台股不公開目標價" not in t:
        return t
    def box(m):
        b = m[0]
        b = re.sub(r"目標價由 [\d,.]+ 改為 <b>[\d,.]+</b>(（[^）]*）)?，|目標價 [\d,.]+，和前次幾乎相同，", "", b)
        b = re.sub(r"同一收盤價下目標價 [\d,.]+ → [\d,.]+ 元，", "", b)
        b = re.sub(r"目標價只少 [\d.]+ 元，", "目標價幾乎不變，", b)
        if '<th class="n">目標價</th>' in b:
            b = b.replace('<th class="n">目標價</th>', "", 1)
            b = re.sub(r'(<tr><td class="">[^<]*</td><td class="n">[^<]*</td>)<td class="n">[^<]*</td>(<td class="n">[^<]*</td><td class="">[^<]*</td></tr>)', r"\1\2", b)
        return b
    t = re.sub(r"加權目標價由 [\d,.]+ 變成 [\d,.]+，|加權目標價 [\d,.]+、(?=上檔)", "", t)   # 觀察名單說明框（2026-12-31）
    def prev(m):   # 供同一批重跑用的前次值：只留比例（現價＝1），不留目標價
        q = '&quot;' if '&quot;' in m[0] else '"'
        px, tp = (float(re.search(rf"{q}{k}{q}: ([\d.]+)", m[0])[1]) for k in ("px", "tp"))
        return re.sub(rf"({q}tp{q}: )[\d.]+", rf"\g<1>{tp / px:.6f}", re.sub(rf"({q}px{q}: )[\d.]+", r"\g<1>1.0", m[0]))
    t = re.sub(r'data-prev="[^"]*"|<!--batch:.*?-->', prev, t)
    return re.sub(r"<!--(RERATE|FIXNOTE)-->.*?<!--/\1-->", box, t, flags=re.S)


# ───── 逐句比對與可重現性 ─────
def segs(t):
    """內文逐句（含圖上文字與提示）；去掉版本、方塊、價格框、觀察名單說明框。"""
    t = re.sub(r"<!--(PXNOW|FIXNOTE|RERATE)-->.*?<!--/\1-->", "", t, flags=re.S)
    t = re.sub(r'<div class="obsnote".*?</div>|<b>評等依電力讀法而定：</b>[^<]*|<style.*?</style>|<script.*?</script>|<!--batch:.*?-->', "", t, flags=re.S)
    t = re.sub(r"(資料：)[\w/]*/dist/", r"\1", VER.sub("VER", t))
    tips = re.findall(r'data-tip="([^"]*)"', t)
    t = re.sub(r"</?(b|span|i|sup|sub|em|strong)\b[^>]*>", "", t)
    return [H.unescape(x.strip()) for x in re.split(r"<[^>]+>|(?<=[。；])", t) if x and x.strip()] + [H.unescape(x) for x in tips]


def diff(a, b):
    a, b = segs(a), segs(b)
    return [] if a == b else [x for x in difflib.ndiff(a, b) if x[0] in "+-"]


def verify(f, cmd, out, revs=10):
    """先用現在的模型重跑；和 site 不同時，往回找模型各版（git）重跑，直到逐句相同。回傳 (相同的版本, 用現在模型時差幾句, 最接近那版的差異)。"""
    site = rd(os.path.join(SP, "site", f + ".html")); os.makedirs(out, exist_ok=True)
    ok, todo, er = generate(f, cmd, out, ROOT)
    d0 = diff(site, rd(os.path.join(out, f + ".html"))) if ok else ["產生失敗：" + er]
    if not d0:
        return "現在的模型", 0, []
    best = d0
    for c in subprocess.run(["git", "log", f"-{revs}", "--format=%h", "--", f"{f}/dist"], cwd=ROOT, capture_output=True, text=True).stdout.split():
        for rev in (c, c + "^"):
            with tempfile.TemporaryDirectory(prefix="rev_") as tmp:
                a = subprocess.run(["git", "archive", rev, f + "/dist", *(["mrvl/dist"] if f == "lite" else []), "markets/prices", "siliconomics/data", "tools/textdb"], cwd=ROOT, capture_output=True)
                if a.returncode:
                    continue
                subprocess.run(["tar", "x", "-C", tmp], input=a.stdout, check=True)
                o2 = os.path.join(tmp, "out"); os.makedirs(o2)
                if not generate(f, cmd, o2, tmp)[0]:
                    continue
                d = diff(site, rd(os.path.join(o2, f + ".html")))
            if not d:
                return rev, len(d0), []
            best = min(best, d, key=len)
    return "", len(d0), best


# ───── 試跑 ─────
def sim_repo(out, sim):
    """假的 repo：全部連到真的，只換掉活頁簿匯出程式（sim_export.py 依 sim 改目標價）；另備一份可寫入的 site／地圖。"""
    repo, root = os.path.join(out, "simrepo"), os.path.join(out, "simroot")
    for p in (repo, root):
        shutil.rmtree(p, ignore_errors=True)
    os.makedirs(repo + "/tools/textdb")
    for x in os.listdir(ROOT):
        if x not in ("tools", ".git"):
            os.symlink(os.path.join(ROOT, x), os.path.join(repo, x))
    shutil.copy(os.path.join(HERE, "sim_export.py"), repo + "/tools/textdb/export_cells.py")
    sp = root + "/markets/stock_pages"
    os.makedirs(sp)
    for x in ("site", "ledger"):
        shutil.copytree(os.path.join(SP, x), f"{sp}/{x}")
    for x in os.listdir(SP):
        if os.path.isfile(os.path.join(SP, x)):
            shutil.copy(os.path.join(SP, x), sp)
    for x in ("markets/invest_map/dist/data.json", "markets/invest_map/template.html", "physical_ai/map/dist/data.json", "physical_ai/map/dist/index.html",
              "software_ai/map/dist/data.json", "software_ai/map/template.html", "markets/prices/observe_list.csv"):
        os.makedirs(os.path.dirname(f"{root}/{x}"), exist_ok=True); shutil.copy(os.path.join(ROOT, x), f"{root}/{x}")
    p = root + "/markets/invest_map/dist/data.json"; d = json.load(open(p, encoding="utf-8"))
    for v in d["valuation"]:
        if v.get("mfolder") in sim:
            v["center"] = sim[v["mfolder"]]; v["cu"] = v["center"] / v["price"] - 1; v["tier"] = rating(v["cu"])
    json.dump(d, open(p, "w", encoding="utf-8"), ensure_ascii=False)
    p = root + "/physical_ai/map/dist/data.json"; d = json.load(open(p, encoding="utf-8"))
    for tk, m in d["models"].items():
        v = d["valuation"].get(tk)
        if m["folder"] in sim and v and v.get("close"):
            v["up"] = sim[m["folder"]] / v["close"] - 1; v["tier"] = rating(v["up"]); v["tp"] = sim[m["folder"]] if v.get("tp") else v.get("tp")
    json.dump(d, open(p, "w", encoding="utf-8"), ensure_ascii=False)
    return repo, sp


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("folders", nargs="*"); ap.add_argument("--all72", action="store_true"); ap.add_argument("--out", default="/tmp/w/batch"); ap.add_argument("--jobs", type=int, default=os.cpu_count() or 4)
    ap.add_argument("--params"); ap.add_argument("--readings", help="三欄目標價與評等 CSV；給了才加「依讀法而定」一句")
    ap.add_argument("--apply", action="store_true"); ap.add_argument("--verify", action="store_true"); ap.add_argument("--sim", help='{"資料夾": 新目標價} 或 JSON 檔')
    ap.add_argument("--no-px", action="store_true", help="--apply 後不跑 refresh_px.py")
    A = ap.parse_args(); T = targets()
    F = list(T) if A.all72 else A.folders
    if not F:
        ap.error("要給資料夾，或 --all72")
    cmds = {f: command(f, T) for f in F}; os.makedirs(A.out, exist_ok=True)
    if A.verify:
        with ThreadPoolExecutor(A.jobs) as ex:
            res = dict(zip(F, ex.map(lambda f: verify(f, cmds[f], os.path.join(A.out, "verify")), F)))
        for f, (rev, n, d) in res.items():
            print(f"{f}：" + ("一致（現在的模型）" if rev and not n else f"一致（模型版本 {rev}；用現在的模型差 {n} 句，是換價或換版造成）" if rev else f"不能重現，最接近的差 {len(d)} 句"))
            for x in d[:12]:
                print("   ", x[:220])
        bad = [f for f in F if not res[f][0]]
        print(f"可重現 {len(F) - len(bad)}／{len(F)} 檔" + ("；不能重現：" + "、".join(bad) if bad else "")); sys.exit(bool(bad))
    repo, root, env = ROOT, SP, {}
    if A.sim:
        sim = json.loads(rd(A.sim) if os.path.exists(A.sim) else A.sim)
        repo, root = sim_repo(A.out, sim); env = {"STOCK_SIM": json.dumps(sim), "STOCK_SIM_REAL": os.path.join(ROOT, "tools/textdb/export_cells.py")}
    with ThreadPoolExecutor(A.jobs) as ex:
        res = dict(zip(F, ex.map(lambda f: generate(f, cmds[f], A.out, repo, env), F)))
    P = json.load(open(A.params, encoding="utf-8")) if A.params else None
    fail = [f for f in F if not res[f][0]]
    for f in fail:
        print(f"{f}：產生失敗\n    " + res[f][2].replace("\n", "\n    "))
    if not P:
        if A.apply:
            ap.error("--apply 要給 --params")
        for f in F:
            for x in res[f][1]:
                print(f"{f}：需改寫　{x}")
        print(f"草稿 {len(F) - len(fail)}／{len(F)} 檔在 {A.out}"); sys.exit(bool(fail))
    readings = {}
    if A.readings:
        by = {r["code"]: f for f, r in T.items()}
        for r in csv.DictReader(open(A.readings, encoding="utf-8-sig")):
            readings[by.get(r["代號"]) or next((f for f, x in T.items() if x["company"] == r["公司"]), r["公司"])] = r
    mp = os.path.join(root, "manifest.csv"); crlf = b"\r\n" in open(mp, "rb").read(); R = list(csv.reader(open(mp, encoding="utf-8", newline=""))); h = R[0]
    done, held = [], list(fail); os.makedirs(A.out + "/final", exist_ok=True)
    for f in F:
        if f in fail:
            continue
        i = next(i for i, r in enumerate(R) if r[0] == f); acc = P.get("pages", {}).get(f, {}).get("accept", [])
        try:
            t, row, p0, p1, warn = finish(f, root, A.out, P, readings, R[i], h)
        except (AssertionError, StopIteration, TypeError, ValueError) as ex_:
            print(f"{f}：收尾失敗 {type(ex_).__name__} {ex_}"); held.append(f); continue
        warn = ["阻擋：需改寫　" + x for x in res[f][1] if not any(a in x for a in acc)] + warn
        open(f"{A.out}/final/{f}.html", "w", encoding="utf-8").write(t)
        blk = any(w.startswith("阻擋") for w in warn)
        print(f"{f}：{R[i][h.index('version')]} → {row[h.index('version')]}，{num(p0['tp'])} → {num(p1['tp'])}（{pc(p1['tp'] / p1['px'] - 1)}），{p0['r']}" + (f" → {p1['r']}" if p0["r"] != p1["r"] else "（不變）") + ("　未寫入" if blk and A.apply else ""))
        for w in warn:
            print("    " + w)
        if blk:
            held.append(f); continue
        if A.apply:
            open(os.path.join(root, "site", f + ".html"), "w", encoding="utf-8").write(t)
            shutil.copy(os.path.join(A.out, f + ".json"), os.path.join(root, "ledger", f + ".json")); R[i] = row
        done.append(f)
    if A.apply and done:
        with open(mp, "w", encoding="utf-8", newline="") as fo:
            csv.writer(fo, lineterminator="\r\n" if crlf else "\n").writerows(R)
        if not A.no_px:
            r = subprocess.run([sys.executable, os.path.join(root, "refresh_px.py")], capture_output=True, text=True); print(r.stdout.strip().splitlines()[0] if r.stdout else r.stderr[-400:])
    print(f"{'寫入' if A.apply else '可寫入'} {len(done)} 檔（{root}）；擋下 {len(held)} 檔" + ("：" + "、".join(held) if held else "") + f"；成品預覽在 {A.out}/final"); sys.exit(bool(held))


if __name__ == "__main__":
    main()
