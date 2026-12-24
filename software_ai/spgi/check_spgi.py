#!/usr/bin/env python3
"""S&P Global 個股模型 v0.1 專屬核對：
無 #錯誤；各頁「檢查：」「核對：」列為零；情境權重合計 1；落差分解與上檔歸因合計相符；
加權目標價、上檔空間、評等與收支關卡以程式重算後與成品相同（輸出值＝程式值）；
In 頁基準值＝輸入表（data/inputs/in.csv）；三情境 AI 淨效果分化（A＞B＞C）；Tokenomics 快照版本與診斷段存在；
非公開情境字樣掃描（字樣清單不放進 repo：由環境變數 BANNED_WORDS_FILE 指定的檔案讀，一行一詞）。
用法：python3 check_spgi.py <成品 xlsx> [rowmap.json] [其他要掃描字樣的文字檔 ...]"""
import csv, json, os, sys
import openpyxl
x = sys.argv[1]
RM = sys.argv[2] if len(sys.argv) > 2 and sys.argv[2].endswith(".json") else None
extra = sys.argv[3:] if RM else sys.argv[2:]
HERE = os.path.dirname(os.path.abspath(__file__))
wb = openpyxl.load_workbook(x, data_only=True)
fail = []; n_ok = 0
def ok(cond, msg):
    global n_ok
    if cond: n_ok += 1
    else: fail.append(msg)
num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
# 1. 錯誤值
bad = [f"{ws.title}!{c.coordinate} {c.value}" for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
ok(not bad, "錯誤值格：" + "；".join(bad[:5]))
# 2. 檢查列為零
nchk = 0
for ws in wb:
    if ws.title in ("Sens", "README", "Sources"): continue
    for row in ws.iter_rows():
        a = row[0].value
        if isinstance(a, str) and a.startswith(("檢查：", "核對：")):
            vals = [c.value for c in row[1:] if num(c.value)]
            nchk += 1
            ok(all(abs(v) < 0.05 for v in vals), f"{ws.title}!A{row[0].row}「{a[:30]}」非零：{[v for v in vals if abs(v) >= 0.05][:4]}")
ok(nchk >= 8, f"檢查列太少（{nchk}）")
# 3. 程式重算：加權目標價、上檔空間、評等、收支關卡
V, In = wb["Val"], wb["In"]
def find(ws, text, col=1):
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").startswith(text): return r
    fail.append(f"找不到列：{ws.title} {text}"); return None
IR = {In.cell(r, 1).value: r for r in range(1, In.max_row + 1) if In.cell(r, 1).value}
inn = lambda k: In.cell(IR[k], 5).value
vb = lambda t, c=2: V.cell(find(V, t), c).value
px, dcf, comp, tp, up = vb("現價"), vb("DCF 目標價"), vb("Comparable 目標價"), vb("加權目標價"), vb("上檔空間")
w = inn("w_dcf")
ok(abs(w * dcf + (1 - w) * comp - tp) < 1e-6, f"加權目標價 {tp} ≠ 程式重算 {w * dcf + (1 - w) * comp}")
ok(abs(tp / px - 1 - up) < 1e-9, f"上檔空間 {up} ≠ 程式重算 {tp / px - 1}")
r = find(V, "情境權重 A／B／C")
wts = [V.cell(r, c).value for c in (3, 4, 5)]
ok(abs(sum(wts) - 1) < 1e-9, f"情境權重合計 {sum(wts)}")
r = find(V, "情境加權目標價（各情境")
ok(abs(sum(wt * V.cell(r, c).value for wt, c in zip(wts, (3, 4, 5))) - tp) < 1e-6, "情境加權目標價與加權目標價不符")
def rating(u):
    return "強力買進" if u > .5 else "買進" if u > .25 else "強力放空" if u < -.5 else "放空" if u < -.25 else "中立"
vrec = vb("估值評等")
ok(vrec == rating(up), f"估值評等 {vrec} ≠ 程式判定 {rating(up)}")
gate = vb("入不敷出判定用")
rec = vb("投資建議")
exp = "收支不足" if (gate < 0 and rating(up) in ("買進", "強力買進")) else rating(up)
ok(rec == exp, f"投資建議 {rec} ≠ 程式判定 {exp}")
# 收支關卡：PL 情境 B FY2026–FY2030 的 fcfl 加總
P = wb["PL"]
if RM:
    rm = json.load(open(RM, encoding="utf-8"))
    rb = rm["PR"]["B"]["fcfl"]
    g2 = sum(P.cell(rb, c).value for c in range(5, 10))
    ok(abs(g2 - gate) < 1e-6, f"收支關卡 {gate} ≠ PL 情境 B FY2026–FY2030 加總 {g2}")
    hdr = [P.cell(rm["PR"]["B"]["hdr"], c).value for c in (5, 9)] if "hdr" in rm["PR"]["B"] else None
    if hdr: ok(str(hdr[0]).startswith("FY2026") and str(hdr[1]).startswith("FY2030"), f"收支關卡欄位年度 {hdr}")
# 4. 落差分解與上檔歸因
ok(abs(vb("股票薪酬：") + vb("槓桿與淨債務：") + vb("倍數與口徑殘差") - vb("落差合計")) < 1e-6, "落差分解合計不符")
ok(abs(vb("DCF 貢獻") + vb("未調整 Comparable 貢獻") + vb("相對倍數調整貢獻") - up) < 1e-9, "上檔歸因合計不符")
# 5. 命題讀數分化
r = find(V, "AI 淨效果 FY2032E")
a, b, c = (V.cell(r, k).value for k in (3, 4, 5))
ok(a > b > c, f"AI 淨效果三情境未分化 {a} {b} {c}")
r = find(V, "Market Intelligence FY2032E 營收相對無 AI")
a, b, c = (V.cell(r, k).value for k in (3, 4, 5))
ok(a > b > c, f"MI 相對對照路徑三情境未分化 {a} {b} {c}")
# 6. In 頁基準值＝輸入表
rows = list(csv.DictReader(open(os.path.join(HERE, "data", "inputs", "in.csv"), encoding="utf-8")))
nin = 0
for row in rows:
    k = row["name"]
    if k not in IR: fail.append(f"輸入表鍵 {k} 不在 In 頁"); continue
    e = In.cell(IR[k], 5).value
    try: cv = float(row["value"])
    except ValueError: continue
    nin += 1
    ok(num(e) and abs(e - cv) <= 1e-9 * max(1, abs(cv)), f"In 頁 {k}＝{e} ≠ 輸入表 {cv}")
ok(nin >= 40, f"輸入表可比對列太少（{nin}）")
# 7. 快照版本與診斷
snap = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.5.json"), encoding="utf-8"))["source"]["version"]
ok(snap in str(wb["README"]["A1"].value), "README 未記 Tokenomics 快照版本")
ok("合理性關卡診斷" in str(wb["README"]["A30"].value), "README 缺合理性關卡診斷")
md = open(os.path.join(HERE, "README.md"), encoding="utf-8").read()
ok("終值自洽" in md and "<!-- g3-diag:start -->" in md, "README.md 診斷段缺終值自洽")
ok("%.2f" % tp in md, "README.md 未出現本版加權目標價 %.2f（診斷段未更新）" % tp)
# 7b. 閱讀頁登錄清單（markets/stock_pages/ledger/spgi.json）：來源為單一儲存格者，數值必須等於成品同一格
import re as _re
LG = os.path.join(HERE, "..", "..", "markets", "stock_pages", "ledger", "spgi.json")
nlg = 0
_led = json.load(open(LG, encoding="utf-8")) if os.path.exists(LG) else None
_lpx = next((e["value"] for e in _led or [] if e.get("source") == "Val!B5"), None)      # 閱讀頁寫作時的模型現價
if _led and num(_lpx) and abs(_lpx - wb["Val"]["B5"].value) > 1e-9:
    # 每週換價只重建成品；閱讀頁內文是寫作日的快照，頁首價格框另由 refresh_px.py 更新。現價不同就不逐格比對（2026-12-25）
    print(f"提示：閱讀頁寫於現價 {_lpx}，成品已換價至 {wb['Val']['B5'].value}，略過閱讀頁逐格比對")
elif _led is not None:
    for e in _led:
        m = _re.fullmatch(r"([A-Za-z]+)!([A-Z]{1,3}[0-9]+)", str(e.get("source", "")))
        if not m or m.group(1) not in wb.sheetnames: continue
        cv = wb[m.group(1)][m.group(2)].value
        nlg += 1
        if num(e["value"]) and num(cv):
            ok(abs(e["value"] - cv) <= 1e-9 * max(1, abs(cv)), f"閱讀頁 {e['label'][:20]}＝{e['value']} ≠ 成品 {e['source']}＝{cv}")
        else:
            ok(str(e["value"]).strip() == str(cv).strip() or cv is None and e["value"] in (None, ""), f"閱讀頁 {e['label'][:20]} 文字 ≠ 成品 {e['source']}")
    ok(nlg >= 50, f"閱讀頁登錄清單可比對格太少（{nlg}）")
else:
    print("提示：閱讀頁登錄清單不存在，略過閱讀頁比對")
# 8. 非公開情境字樣
_bf = os.environ.get("BANNED_WORDS_FILE")
BANNED = [w_.strip() for w_ in open(_bf, encoding="utf-8") if w_.strip()] if _bf and os.path.exists(_bf) else []
if not BANNED: print("提示：未設 BANNED_WORDS_FILE，略過非公開情境字樣掃描")
hits = []
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                hits += [f"{ws.title}!{c.coordinate}「{w_}」" for w_ in BANNED if w_ in c.value]
texts = [os.path.join(dp, f) for dp, _, fs in os.walk(HERE) for f in fs if f.endswith((".py", ".md", ".csv", ".json", ".sh", ".html", ".txt")) and "__pycache__" not in dp] + extra
for p in texts:
    if not os.path.exists(p): fail.append(f"找不到要掃描的檔案 {p}"); continue
    s = open(p, encoding="utf-8", errors="ignore").read()
    hits += [f"{os.path.relpath(p, HERE)}「{w_}」" for w_ in BANNED if w_ in s]
ok(not hits, "禁用字樣：" + "；".join(hits[:8]))
print("S&P Global 專屬核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項") + f"（通過 {n_ok} 項；檢查列 {nchk}；輸入表比對 {nin} 列；閱讀頁比對 {nlg} 格；掃描文字檔 {len(texts)} 個）")
for f in fail[:20]: print("  -", f)
sys.exit(1 if fail else 0)
