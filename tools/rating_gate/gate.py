"""評等發布前的檢查關卡（只報告；不改模型、評等、地圖）。

每檔四項檢查，任何一項「攔下」→ 結論「待查」：
  0 價格是否更新完整（px_audit.py）
  1 撐住評等的假設，是不是在公司自己的實績之外借來或假設的，而且和實績差很多
  2 價格、目標價、股數是不是同一個口徑（股票分割、過期）
  3 換一種方法重算，評等方向會不會變
門檻與理由在 thresholds.csv。讀不到資料的項目寫「無法判定」，不當成通過。

用法：python3 tools/rating_gate/gate.py [--out 結果.csv] [--only 資料夾 …] [--strict]      --strict：有「待查」就以非 0 結束
      python3 tools/rating_gate/gate.py --base <commit>      只查相對該 commit 有改到的模型（PR 用），輸出 Markdown
      python3 tools/rating_gate/gate.py --list 名單.csv      檢查任何買賣清單的價格口徑（欄位：代號,現價[,價格上限][,目標價]）
"""
import csv, os, re, subprocess, sys

import facts as X
import px_audit as A

T = {r["name"]: float(r["value"]) for r in X.rd(os.path.join(X.HERE, "thresholds.csv"))}
SIDE = {"強力買進": 1, "買進": 1, "中立": 0, "放空": -1, "強力放空": -1, "收支不足": 0}
NAMES = ("價格", "假設", "口徑", "方法")
BLOCK, WARN, OK, NA = "攔下", "提醒", "通過", "無法判定"
pct = lambda x: f"{x:+.0%}".replace("-", "−") if abs(x) >= 0.1 else f"{x:+.1%}".replace("-", "−")


def short(name):
    """去掉說明用的括號；括號前太短就整個保留。"""
    n = re.sub(r"（.*", "", name)
    return n if len(n) >= 4 else name


def splits():
    s = {}
    for r in X.rd(os.path.join(X.HERE, "data", "splits.csv")):
        s.setdefault(r["symbol"], []).append((r["date"], float(r["ratio"])))
    return s


def top(res):
    """有攔下的理由時只寫攔下的，提醒級的不混進來。"""
    return [r for r in res if r[0] == BLOCK] or res


# ---------- 1 假設 ----------
def growth_band(a, g, side):
    """模型明年成長 g 相對已實現成長 a，落在歷年實績範圍外多遠：2＝攔下線外、1＝提醒線外、0＝範圍內。只看有利於該評等的方向。"""
    if abs(g - a) < T["g_min"]:
        return 0
    if a >= 0.10:
        r = g / a
        if side < 0:
            return 2 if r < T["g_lo_block"] else 1 if r < T["g_lo_warn"] else 0
        return 2 if r > T["g_hi_block"] else 1 if r > T["g_hi_warn"] else 0
    d = g - a
    if side < 0:
        return 1 if d < T["gd_lo_block"] else 0
    return 2 if d > T["gd_hi_block"] else 1 if d > T["gd_hi_warn"] else 0


def bearing(f, kd):
    """撐住評等的假設：單項取高低值會改評等，或同類合計變動達門檻，或根本沒測過敏感度。"""
    d = [x for x in f["drivers"] if x["kind"] == kd]
    un, big = [x for x in d if x["swing"] is None], [x for x in d if (x["swing"] or 0) >= T["swing_one"]]
    return sorted((big if any(x["flip"] for x in big) or sum(x["swing"] for x in big) >= T["swing"] else []) or un, key=lambda x: (-(x["swing"] or 0), "成長率" not in x["name"], not re.search("年增|成長", x["name"])))


def check_assumption(f):
    s = SIDE.get(f["rating"], 0)
    if f.get("g_alts"):      # 最近一季與累計都有時，取對評等較寬的那個，避免單季起伏造成誤攔
        f["g_act"], f["g_src"] = (min if s < 0 else max)(f["g_alts"])
    if f["g_model"] is None or f["g_act"] is None:
        return NA, "讀不到營收成長"
    if s == 0:
        return OK, "沒有買賣方向，不查成長假設"
    res = []
    d, b = bearing(f, "營收"), growth_band(f["g_act"], f["g_model"], s)
    gap = f"模型 FY{f['fy'] + 1} 營收成長 {pct(f['g_model'])}，對照 {pct(f['g_act'])}（{f['g_src']}）"
    if b and f["runrate"] and f["g_act"] >= 0.3:
        gap += f"；明年營收只比 {f['runrate_q']} 年化{'高' if f['rev'][f['fy'] + 1] >= f['runrate'] else '低'} {abs(f['rev'][f['fy'] + 1] / f['runrate'] - 1):.0%}"
    if b:
        if d:
            bor = [x for x in d if x["borrowed"]]
            xs = (bor or d)[:3]
            how = "敏感度表裡找不到這一項" if xs[0]["swing"] is None else f"取高低值，目標價變動最多 {xs[0]['swing']:.0%}"
            why = f"{gap}；用到{'借用或類比的' if bor else '沒有實證的'}假設" + "、".join(f"「{short(x['name'])}」（{x['key']}，{x['tag'].split('（')[0]}）" for x in xs) + f"，{how}"
            res.append((BLOCK if b == 2 or bor else WARN, why))
        else:
            res.append((WARN, f"{gap}；差距大，但推動營收的不是本檔的借用或假設值（多由上游模型帶入），要回上游查"))
    if f["m_act"] is not None and f["m_model"] is not None and f["m_act"] > 0:
        dm, dd = f["m_model"] - f["m_act"], bearing(f, "利益率")
        if (s > 0 and dm > T["m_hi"]) or (s < 0 and dm < T["m_lo"]):
            t = f"模型營業利益率由 {f['m_act']:.1%} 到 {f['m_model']:.1%}，變動大於歷年九成的實績"
            bd = [x for x in dd if x["borrowed"] and x["swing"]]
            res.append((BLOCK, f"{t}；用到借用或類比的假設「{short(bd[0]['name'])}」（{bd[0]['key']}）") if bd else (WARN, t + "，要查原因"))
    if not res:
        return OK, ""
    return (BLOCK if any(r[0] == BLOCK for r in res) else WARN), "；".join(r[1] for r in top(res))


# ---------- 2 口徑 ----------
def split_diag(px, last, sp, since=None):
    """px 除以某次（或連續幾次）分割後是否就對上最新收盤。"""
    k = 1.0
    for d, r in sorted(sp, reverse=True):
        k *= r
        if r > 1.15 and abs(px / k / last - 1) <= T["split_tol"]:
            return f"{px:g} 是 {d} 一拆{r:g} 之前的價格，換算後約 {px / k:,.0f}"
    return None


def check_basis(f, ref, sp):
    if not f["px"]:
        return NA, "沒有現價"
    res = []
    if ref:
        last_d, last = max(ref.items())
        if abs(f["px"] / last - 1) > T["px_jump"]:
            res.append((BLOCK, split_diag(f["px"], last, sp) or f"現價 {f['px']:g}（{f['px_date']}）與 {last_d} 收盤 {last:g} 差 {pct(f['px'] / last - 1)}"))
        for d, r in sp:
            if f["model_date"] and f["model_date"] < d and r > 1.15:
                res.append((BLOCK, f"{d} 一拆{r:g}，模型現價日 {f['model_date']} 在分割之前"))
    for y, r in f["sh_jump"]:
        near = [(d, k) for d, k in sp if k > 1.15 and min(abs(r / k - 1), abs(r * k - 1)) < 0.05]
        if near:
            res.append((BLOCK, f"FY{y} 隱含股數是前一年的 {r:.2f} 倍，恰等於 {near[0][0]} 的分割比例，每股數字可能混用分割前後"))
        elif r > 1.4 or r < 0.71:
            res.append((WARN, f"FY{y} 隱含股數是前一年的 {r:.1f} 倍，請確認是增資或轉換，不是口徑混用"))
    if not ref:
        return (max(res) if res else (NA, "沒有對照收盤"))
    if not res:
        return OK, ""
    return (BLOCK if any(r[0] == BLOCK for r in res) else WARN), "；".join(dict.fromkeys(r[1] for r in res))


# ---------- 3 第二種方法 ----------
def second_method(f):
    """用公司自己的實績推明年營收，利益率與倍數不動：目標價 × 新營收 ÷ 模型營收。只當絆線，不是新的目標價。"""
    n, a = f["fy"], f["g_act"]
    r1, r0 = f["rev"].get(n + 1), f["rev"].get(n)
    if a is None or not r1 or not r0:
        return None
    g = T["persist"] * max(min(a, T["g_cap"]), -0.3)
    if a >= 0.3 and f["runrate"]:
        y, q = int(f["runrate_q"][2:6]), int(f["runrate_q"][-1])
        r2 = f["runrate"] * (1 + g) ** (n + 1.5 - y - (q - 0.5) / 4)       # 從最近一季的季中推到明年年中
    else:
        r2 = r0 * (1 + g)
    return f["tp"] * r2 / r1, r2


def check_method(f):
    if not f["px"]:
        return NA, "沒有目標價", None
    s, res, px = SIDE.get(f["rating"], 0), [], f["px"]
    m = second_method(f)
    if m:
        r2 = X.rating(m[0] / px - 1)
        if s and SIDE[r2] != s and abs(m[0] / f["tp"] - 1) >= T["m2_gap" if "實績" in f["g_src"] else "m2_gap_est"]:
            res.append((BLOCK, f"改用公司目前成長（{pct(f['g_act'])}，{f['g_src']}）推算明年營收，目標價由 {f['tp']:,.0f} 變 {m[0]:,.0f}，評等變{r2}"))
    if f["dcf"]:
        a, b = X.rating(f["dcf"] / px - 1), X.rating(f["comp"] / px - 1)
        t = f"現金流折現單獨看是{a}（{pct(f['dcf'] / px - 1)}），同業倍數單獨看是{b}（{pct(f['comp'] / px - 1)}）"
        if SIDE[a] * SIDE[b] < 0:
            res.append((BLOCK if s else WARN, t + "，方向相反"))
        elif s and min(SIDE[a] * s, SIDE[b] * s) <= 0:
            res.append((BLOCK if f["rating"].startswith("強力") else WARN, t + "，只有一種方法單獨看會得到同方向的評等"))
    if not res:
        return (OK, "", m) if f["dcf"] else (NA, "只讀得到加總後的目標價，讀不到兩種估值各自的結果", m)
    return (BLOCK if any(r[0] == BLOCK for r in res) else WARN), "；".join(r[1] for r in top(res)), m


def run(F, site=None):
    C, S, sp = A.closes(), A.symbols(), splits()
    P, meta = A.audit(F, site)
    obs = {(r["map"], r["folder"]) for r in X.rd(os.path.join(X.ROOT, "markets/prices/observe_list.csv"))}
    out = []
    for f, p in zip(F, P):
        r = dict(p, frozen=(f["map"], f["folder"]) in obs)
        r["c0"], r["w0"] = {"正常": OK, "凍結": OK, "不適用": NA}.get(p["status"], BLOCK if re.search("錯|過期|不一致", p["status"]) else WARN), p["reason"]
        r["c1"], r["w1"] = check_assumption(f) if f["px"] else (NA, "沒有評等")
        r["c2"], r["w2"] = check_basis(f, C.get(S(f)), sp.get(S(f), []))
        r["c3"], r["w3"], m = check_method(f)
        r["tp2"] = m[0] if m else None
        cs = [r["c0"], r["c1"], r["c2"], r["c3"]]
        r["verdict"] = "不適用" if not f["px"] else "待查" if BLOCK in cs else "有提醒" if WARN in cs else "通過" if NA not in cs else "部分無法判定"
        out.append(r)
    return out, meta


def check_list(path):
    """買賣清單：每個價格欄位都要和最新收盤同一口徑。"""
    C, sp, sym = A.closes(), splits(), {}
    S = A.symbols()
    for u in X.universe():
        f = dict(map=u[0], folder=u[1], key=X.PREFIX[u[0]] + u[1], tk=u[3], ccy=u[5][0] if u[5] else None)
        for k in (S(f), u[3]):
            if k:
                sym[k.upper()] = S(f)
    bad = 0
    for r in X.rd(path):
        s = sym.get(r["代號"].upper().replace(" JP", ".T").replace(" US", "").strip()) or sym.get(r["代號"].split()[0].upper())
        if s not in C:
            print(f"{r['代號']}｜{NA}｜沒有對照收盤"); bad += 1; continue
        d, last = max(C[s].items())
        msg = []
        px = float(r["現價"])
        if abs(px / last - 1) > T["px_jump"]:
            msg.append((BLOCK, f"現價 {px:g} 與 {d} 收盤 {last:g} 差 {pct(px / last - 1)}：" + (split_diag(px, last, sp.get(s, [])) or "口徑不同或過期")))
        elif abs(px / last - 1) > T["list_warn"]:
            msg.append((WARN, f"現價 {px:g} 與 {d} 收盤 {last:g} 差 {pct(px / last - 1)}，要換價"))
        for col in ("價格上限", "目標價"):
            v = float(r.get(col) or 0)
            if v and msg and msg[0][0] == BLOCK:
                msg.append((BLOCK, f"{col} {v:g} 是最新收盤的 {v / last:.1f} 倍，與現價同樣要換算"))
        c = BLOCK if any(m[0] == BLOCK for m in msg) else WARN if msg else OK
        bad += c == BLOCK
        print(f"{r['代號']}｜{c}｜" + "；".join(m[1] for m in msg))
    return bad


def main():
    a = sys.argv[1:]
    if "--list" in a:
        sys.exit(1 if check_list(a[a.index("--list") + 1]) else 0)
    keys = [x for x in a[a.index("--only") + 1:] if not x.startswith("--")] if "--only" in a else None
    if "--base" in a:
        ch = subprocess.run(["git", "-c", "core.quotepath=off", "diff", "--name-only", a[a.index("--base") + 1] + "...HEAD"], cwd=X.ROOT, capture_output=True, text=True, check=True).stdout.split()
        keys = [k for k in (X.PREFIX[u[0]] + u[1] for u in X.universe()) if any(c.startswith((k + "/dist/", k + "/data/")) for c in ch)]
        if not keys:
            print("這個 PR 沒有改到任何評等的模型。"); return
        out, meta = run(X.all_facts(keys))
        print(f"## 評等發布前檢查（只報告，不擋合併）\n\n對照收盤到 {meta['asof']}。「待查」表示至少一項攔下，查清楚之前不要引用這個評等。\n\n|個股|評等|結論|原因|\n|---|---|---|---|")
        for r in out:
            print(f"|{r['name']}|{r['rating']}|{r['verdict']}|" + "<br>".join(f"{n}（{r['c' + c]}）：{r['w' + c]}" for c, n in zip("0123", NAMES) if r["c" + c] in (BLOCK, WARN, NA)) + "|")
        return
    out, meta = run(X.all_facts(keys))
    miss = sorted(set(keys or ()) - {r["key"] for r in out})
    if miss:      # 地圖資料還指向舊檔名時會讀不到；不可看起來像通過
        print("沒有檢查到（地圖資料找不到這個模型的現行檔，先重抽地圖）：" + "、".join(miss))
    import collections
    print(meta, dict(collections.Counter(r["verdict"] for r in out)))
    for r in out:
        if r["verdict"] == "待查":
            print(f"{r['key']}｜{r['rating']}｜" + "｜".join(f"{n}：{r['w' + c]}" for c, n in zip("0123", NAMES) if r["c" + c] == BLOCK))
    if "--out" in a:
        tw = lambda r: r["map"] == "實體 AI 地圖" and r["ccy"] == "TWD"      # 台股依地圖規格不公開目標價
        with open(a[a.index("--out") + 1], "w", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, list(out[0]), lineterminator="\n"); w.writeheader()
            for r in out:
                w.writerow({**r, "tp": "", "tp2": "", "w3": re.sub(r"目標價由.*?，評等", "評等", r["w3"])} if tw(r) else r)
    sys.exit(1 if "--strict" in a and any(r["verdict"] == "待查" for r in out) else 0)


if __name__ == "__main__":
    main()
