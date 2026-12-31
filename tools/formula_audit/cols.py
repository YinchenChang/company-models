"""檢查 G：引用錯欄（同一列裡某一年引用到別的年度）。

兩種結果：
  outliers  同一列、同樣寫法的公式，多數年度都引用「同年」（或固定差一年），只有某一年差得不一樣。不符會擋。
  shifts    某一年的公式單獨一種寫法（例如 2028 年用 g_28），無法和同列比；若它引用的列完全沒有同年度那一格，
            且不是「前一年 → 本年」這種正常的滾動，就列出來給人讀（提醒，和 reviewed.csv 比對）。
年度由每張表最近的表頭列讀出；讀不到年度的欄、以及用 $ 固定欄的引用不檢查。
"""
import collections
import re

from openpyxl.utils import column_index_from_string as colno, get_column_letter as letter

REF = re.compile(r"(?:'([^']+)'!|([A-Za-z_\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff]*)!)?(\$?)([A-Z]{1,2})(\$?)(\d+)(?![\d(A-Za-z_])")
YEAR = re.compile(r"^(?:FY|CY|會計年度 ?)?(20\d\d)(?:[AEF]|年|財年|（.{0,14}）| ?YE)*$")
QTR = [(re.compile(r"(20\d\d) ?[QＱ]([1-4])"), 0), (re.compile(r"F?Q([1-4])[ -]?(?:FY|CY|')?(20\d\d|\d\d)(?!\d)"), 1), (re.compile(r"(?<!\d)([1-4])Q(20\d\d|\d\d)(?!\d)"), 1)]
# 用到前一年數字屬正常的列：增量、滾動餘額、以期初餘額計息、折舊滾動等
ROLL = re.compile("增量|年增|YoY|成長|增加|變動|淨流入|年序|期初|遞延|新增|增幅|發放|股利|利息|折舊|攤銷|平均|股數|權益|現金|檢查|買回|回購|投入資本|ROIC|淨額|庫存|預付|舉債|債務|累計|EPS")


def period(x):
    if isinstance(x, (int, float)) and not isinstance(x, bool) and x == int(x) and 2015 <= x <= 2045: return ("Y", int(x))
    if not isinstance(x, str) or len(x) > 24: return None
    x = x.strip(); m = YEAR.match(x)
    if m: return ("Y", int(m[1]))
    for rx, o in QTR:
        m = rx.search(x)
        if m:
            y, q = (m[1], m[2]) if o == 0 else (m[2], m[1]); y = int(y); y += 2000 if y < 100 else 0
            return ("Q", y + (int(q) - 1) / 4)
    return ("X", 0) if re.search(r"20\d\d|[12]H\d\d|FY\d\d", x) else None


def headers(rows):
    """每一列適用的表頭：欄 → 年度。同一列出現重複年度的不當表頭。"""
    out = []; cur = {}
    for row in rows:
        p = {j: period(x) for j, x in enumerate(row) if j}; f = [v for v in p.values() if v and v[0] != "X"]
        if sum(v is not None for v in p.values()) >= 3 and len(f) >= 2 and len(set(f)) == len(f): cur = {j: v for j, v in p.items() if v and v[0] != "X"}
        out.append(cur)
    return out


def clean(rows, i):
    x = rows[i][0] if rows[i] else None
    if (x is None or re.fullmatch(r"[A-Z]{1,3}\d*", str(x))) and len(rows[i]) > 1 and isinstance(rows[i][1], str) and not rows[i][1].startswith("="): x = rows[i][1]   # A 欄是代號時用 B 欄的名稱
    x = re.sub(r"情境 ?[ABC]｜?", "", str(x or "—")); return re.sub(r"（.*|＝.*|\(.*|20\d\d|FY|CY|[ 　＋+−－]", "", x)[:10]


def check(d, forms):
    """d＝{頁: 值}，forms＝{頁: 公式}。回傳（outliers, shifts, 檢查的儲存格數）。"""
    H = {s: headers(v) for s, v in d.items()}; out = []; shifts = {}; n = 0
    for s, rows in forms.items():
        if s in ("README", "Sources") or "Sens" in s or (s.startswith("Rev") and "DCF" in s): continue
        for i, row in enumerate(rows):
            h = H[s][i] if i < len(H[s]) else {}; cells = {}
            y = period(d[s][i][0]) if i < len(d[s]) and d[s][i] else None
            if y and y[0] == "Y": h = dict.fromkeys(range(1, len(row)), y)   # 直排的表：年度在列名
            for j, x in enumerate(row):
                if j not in h or not (isinstance(x, str) and x.startswith("=")): continue
                refs = []
                def f(m):
                    t = m[1] or m[2] or s
                    if m.start() and x[m.start() - 1].isalnum(): return m[0]
                    a, b = int(m[6]) - 1, colno(m[4]) - 1
                    if m[3] or t not in H or a >= len(H[t]) or b not in H[t][a]: return "@" + t + m[4] + m[6]
                    u = H[t][a][b]; refs.append((t, a, round(u[1] - h[j][1], 2) if u[0] == h[j][0] else None, u[1])); return f"<{t}{a}>"
                cells[j] = (re.sub(r"20\d\d", "Y", REF.sub(f, x)), refs, x)
            n += len(cells)
            by = collections.defaultdict(list)
            for j, c in cells.items(): by[c[0]].append(j)
            for js in by.values():
                if len(js) < 3: continue
                for p in range(len(cells[js[0]][1])):
                    off = {j: cells[j][1][p][2] for j in js}; ab = {j: cells[j][1][p][3] for j in js}
                    if None in off.values() or len(set(off.values())) == 1 or len(set(ab.values())) == 1: continue
                    top, cnt = collections.Counter(off.values()).most_common(1)[0]; ta, ca = collections.Counter(ab.values()).most_common(1)[0]
                    t, a = cells[js[0]][1][p][:2]
                    for j in js:
                        if (ab[j] != ta) if ca > cnt else (off[j] != top): out.append((f"{s}!{letter(j + 1)}{i + 1}", clean(d[s], i), clean(d[t], a), off[j], top))
            for j, c in cells.items():
                g = collections.defaultdict(set)
                for t, a, o, _ in c[1]: g[(t, a)].add(o)
                for (t, a), o in g.items():
                    if None in o or 0 in o: continue
                    x, y = clean(d[s], i), clean(d[t], a)
                    if all(z < 0 for z in o) and (ROLL.search(str(d[s][i][0]) + str(d[t][a][0])) or (x == y and o <= {-1, -.25})): continue
                    shifts.setdefault(f"{x}←{y}｜" + ",".join(f"{z:+g}" for z in sorted(o)), f"{s}!{letter(j + 1)}{i + 1}")
    return out, shifts, n
