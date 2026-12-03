#!/usr/bin/env python3
"""每週換價後，比較換價前後的成品（xlsx 的快取值），列出：
  1. 數值有變的格數（依工作表）；
  2. 「寫死文字」候選：換價前後文字完全相同、卻含有「換價前的頭條數字」的字串格。
     頭條數字＝現價、DCF／Comparable／加權目標價、上檔空間（由 software_ai/map/extract_models.py 同一套擷取邏輯以外，
     這裡直接取：凡是換價後數值有變、且舊值在舊檔任一字串格出現過的數字）。
     這些格在換價後仍顯示舊數字：要嘛是版本沿革（歷史紀錄，應標明日期），要嘛是該改成公式組字的現況敘述。

用法：python3 px_diff.py <舊.xlsx> <新.xlsx> [--json out.json] [--max 40]
只讀快取值（data_only），不重算。"""
import argparse, json, re, sys
import openpyxl


def load(p):
    wb = openpyxl.load_workbook(p, data_only=True)
    d = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    d[(ws.title, c.coordinate)] = c.value
    return d


def fmts(v):
    """一個數值可能在文字裡出現的寫法（保守：至少 4 個有效字元）。"""
    out = set()
    a = abs(v)
    if a >= 1000:
        out |= {f"{a:,.0f}", f"{a:,.2f}", f"{a:.0f}", f"{a:,.1f}"}
    elif a >= 10:
        out |= {f"{a:.2f}", f"{a:.1f}"} if a < 1000 else set()
    elif a >= 1:
        out |= {f"{a:.2f}", f"{a:.3f}"}
    if 0.001 <= a < 5:      # 可能是比例：以百分比寫
        out |= {f"{a*100:.1f}%", f"{a*100:.2f}%"}
    return {s for s in out if len(re.sub(r"[^0-9]", "", s)) >= 3}


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("old"); ap.add_argument("new"); ap.add_argument("--json"); ap.add_argument("--max", type=int, default=40); ap.add_argument("--headline", help="只用這些舊的頭條數字比對（逗號分隔：現價、DCF、Comparable、加權目標價、上檔空間）")
    A = ap.parse_args()
    O, N = load(A.old), load(A.new)
    num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
    changed = {k: (O[k], N[k]) for k in O if k in N and num(O[k]) and num(N[k]) and abs(O[k] - N[k]) > 1e-9 * max(1, abs(O[k]))}
    by_sheet = {}
    for (s, _), _v in changed.items():
        by_sheet[s] = by_sheet.get(s, 0) + 1
    only_old = [k for k in O if k not in N]; only_new = [k for k in N if k not in O]
    str_changed = [k for k in O if k in N and isinstance(O[k], str) and isinstance(N[k], str) and O[k] != N[k]]
    str_same = {k: O[k] for k in O if k in N and isinstance(O[k], str) and O[k] == N[k] and len(O[k]) >= 8}
    # 舊數字 → 寫法；排除新舊寫法相同者（四捨五入後看不出差別）
    tokens = {}
    if A.headline:
        for x in A.headline.split(","):
            if x.strip() not in ("", "None"):
                for t in fmts(float(x)):
                    tokens.setdefault(t, []).append(("headline", x))
    else:
        for k, (o, n) in changed.items():
            for t in fmts(o) - fmts(n):
                tokens.setdefault(t, []).append(k)
    cands = []
    for k, txt in str_same.items():
        hit = sorted({t for t in tokens if re.search(r"(?<![0-9.,])" + re.escape(t) + r"(?![0-9])", txt)}, key=len, reverse=True)
        # 只留較可信者：含小數點或千分位或百分號的寫法
        hit = [t for t in hit if ("." in t or "," in t or "%" in t)]
        if hit:
            cands.append({"sheet": k[0], "cell": k[1], "tokens": hit[:8], "text": txt[:160]})
    res = {"old": A.old, "new": A.new, "numeric_changed": len(changed), "by_sheet": by_sheet, "cells_only_old": len(only_old), "cells_only_new": len(only_new),
           "string_changed": len(str_changed), "stale_text_candidates": cands}
    if A.json:
        json.dump(res, open(A.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"數值有變 {len(changed)} 格：{by_sheet}；文字有變 {len(str_changed)} 格；只在舊檔 {len(only_old)}、只在新檔 {len(only_new)} 格")
    print(f"寫死文字候選 {len(cands)} 格")
    for c in cands[:A.max]:
        print(f"  {c['sheet']}!{c['cell']} {c['tokens'][:4]}｜{c['text'][:110]}")


if __name__ == "__main__":
    main()
