#!/usr/bin/env python3
"""每週自動發布的範圍關卡（專案負責人 2026-12-02 同意 AI供應鏈 來訊「每週換價與近期重點自動化」並附此條件）。

常設授權只涵蓋「價格與近期重點」。AI供應鏈 每週寫入 software_ai/map/profiles/ 的「## 近期重大事件」後，
以 publish_software_map.sh 發布時（環境變數 SOFTWARE_MAP_SCOPE=events），先比對「即將發布的 dist/data.json」
與「站上 gh-pages software_ai/index.html 內嵌資料」：
  去掉各公司檔案的「近期重大事件」一節後，其餘內容必須完全相同；
  meta.built（頁首日期）與 meta.extract_date（擷取日）不比。
有任何其他差異（新公司、版本號、目標價、評等、公司檔案其他節、版面資料……）＝實質改版，需專案負責人點名「發布」，本關卡擋下。

2026-12-03 增訂（Gemini S01-741-01）：publish_software_map.sh 會無條件覆寫站上 software_ai/index.html 外殼與 models/*.html，
所以只比對內嵌資料不夠。加上 --site 後另外比對兩項，任一不同也擋下：
  (1) index.html 外殼：把內嵌資料（const D = {...}）挖掉後，即將發布的 dist/index.html 須與站上逐位元相同（版面、樣式、程式）；
  (2) 模型頁：即將發布的 models/<公司>.html（檔名清單與內容）須與站上 software_ai/models/ 逐位元相同。
每週授權只涵蓋公司檔案的「近期重大事件」，不含版面與模型頁；模型改版或版面調整一律需專案負責人點名。

2026-12-26 增訂：每週寫入事件時必然帶出的兩種差異也放行，其餘照擋。
  (1) 公司檔案「來源」一節在末尾新增出處：站上原有各列須逐字不變，新增列須是「<https 連結標題>（日期）」的格式；
      改動、刪除、插入或重排舊出處仍擋下；
  (2) 小數末位差異：新舊兩值都是小數，且相對誤差不超過 1e-12（重建時的浮點誤差）；整數、文字、布林值仍須完全相同。
公司檔案 notes（出處標記）裡的「近期重大事件」是該節的一部分，與 sections 同樣不比。

用法：
  python3 software_ai/map/publish_scope_gate.py <站上 index.html> [<dist/data.json>] [--site <站上 software_ai 目錄> [--root <repo 根目錄>]]
  不加 --site 只比對內嵌資料（舊行為，僅供單獨檢查資料用）；publish_software_map.sh 一律加 --site。
結束碼：0＝只差近期重大事件（與上述兩種差異），可發布；3＝有其他差異，不得以每週授權發布；1＝讀不到資料。
只用 Python 標準函式庫。
"""
import copy
import json
import math
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
EVENTS = "近期重大事件"
SOURCES = "來源"
IGNORE_META = ("built", "extract_date")
FLOAT_REL_TOL = 1e-12   # 只容許重建時的浮點末位誤差
NEW_SOURCE_ROWS = re.compile(r'(?:<li><a href="https://[^"<>\s]+" target="_blank" rel="noopener">[^<>]+</a>（[^<>]+）</li>)+')


def normalize(d):
    d = copy.deepcopy(d)
    for k in IGNORE_META:
        d.get("meta", {}).pop(k, None)
    for p in (d.get("profiles") or {}).values():
        for part in ("sections", "notes"):
            if isinstance(p, dict) and isinstance(p.get(part), dict):
                p[part].pop(EVENTS, None)
    return d


def only_new_sources(old, new):
    """「來源」一節是否只在末尾新增出處列（舊內容逐字不變）。"""
    end = "</ol>"
    if not (isinstance(old, str) and isinstance(new, str) and old.endswith("</li>" + end) and new.endswith(end)):
        return False
    keep = old[:-len(end)]
    return new.startswith(keep) and NEW_SOURCE_ROWS.fullmatch(new[len(keep):-len(end)]) is not None


def accept_new_sources(old, new):
    """把只新增出處的「來源」一節改回站上內容（就地修改 new，兩者皆為 normalize 後的副本）；回傳有新增的公司代號。"""
    out = []
    for k, p in (new.get("profiles") or {}).items():
        q = (old.get("profiles") or {}).get(k)
        a = q.get("sections") if isinstance(q, dict) else None
        b = p.get("sections") if isinstance(p, dict) else None
        if isinstance(a, dict) and isinstance(b, dict) and only_new_sources(a.get(SOURCES), b.get(SOURCES)):
            b[SOURCES] = a[SOURCES]
            out.append(k)
    return out


def same_value(a, b):
    """相同，或兩者都是小數且只差浮點末位。"""
    return a == b or (type(a) is float and type(b) is float and math.isclose(a, b, rel_tol=FLOAT_REL_TOL, abs_tol=0.0))


def diff_paths(a, b, path="", out=None, limit=20):
    out = [] if out is None else out
    if len(out) >= limit:
        return out
    if isinstance(a, dict) and isinstance(b, dict):
        for k in sorted(set(a) | set(b), key=str):
            if k not in a or k not in b:
                out.append(f"{path}/{k}（{'只在新版' if k not in a else '只在站上'}）")
            else:
                diff_paths(a[k], b[k], f"{path}/{k}", out, limit)
            if len(out) >= limit:
                break
    elif isinstance(a, list) and isinstance(b, list) and len(a) == len(b):
        for i, (x, y) in enumerate(zip(a, b)):
            diff_paths(x, y, f"{path}[{i}]", out, limit)
    elif not same_value(a, b):
        out.append(path or "/")
    return out


def split_shell(html):
    """回傳（外殼, 內嵌資料物件）；外殼＝把 const D = 後面的 JSON 換成固定記號。"""
    key = "const D = "
    i = html.find(key)
    if i < 0:
        raise ValueError("index.html 找不到內嵌資料（const D = ...）")
    obj, n = json.JSONDecoder().raw_decode(html[i + len(key):])
    return html[:i + len(key)] + "\x00DATA\x00" + html[i + len(key) + n:], obj


def shell_diff(online_html, new_html):
    """外殼不同時回傳說明字串清單；相同回傳空清單。"""
    a, _ = split_shell(online_html)
    b, _ = split_shell(new_html)
    if a == b:
        return []
    la, lb = a.splitlines(), b.splitlines()
    k = next((i for i, (x, y) in enumerate(zip(la, lb)) if x != y), min(len(la), len(lb)))
    return [f"index.html 外殼（版面、樣式、程式）與站上不同：第一處差異在第 {k + 1} 行（站上 {len(la)} 行、新版 {len(lb)} 行）"]


def planned_models(root, data):
    """即將發布的模型頁：{站上相對檔名（models/x.html）: repo 內來源檔絕對路徑}；與 publish_software_map.sh 同一套取法。"""
    x = json.load(open(os.path.join(root, "software_ai", "map", "data", "models_extract.json"), encoding="utf-8"))["models"]
    return {m["link"]: os.path.join(root, x[tk]["html"]["file"]) for tk, m in (data.get("models") or {}).items() if m.get("link")}


def models_diff(site_dir, plan, limit=20):
    out = []
    mdir = os.path.join(site_dir, "models")
    online = {"models/" + f for f in os.listdir(mdir)} if os.path.isdir(mdir) else set()
    for rel in sorted(set(plan) - online):
        out.append(f"{rel}（只在新版）")
    for rel in sorted(online - set(plan)):
        out.append(f"{rel}（只在站上，發布會刪除）")
    for rel in sorted(set(plan) & online):
        try:
            same = open(plan[rel], "rb").read() == open(os.path.join(site_dir, rel), "rb").read()
        except OSError as e:
            out.append(f"{rel}（讀不到：{e}）")
            continue
        if not same:
            out.append(f"{rel}（內容與站上不同）")
    return out[:limit]


def main(argv):
    args = list(argv[1:])
    site = root = None
    for opt in ("--site", "--root"):
        if opt in args:
            i = args.index(opt)
            if i + 1 >= len(args):
                print(f"停止：{opt} 後面要接路徑", file=sys.stderr)
                return 1
            val = args[i + 1]
            del args[i:i + 2]
            site, root = (val, root) if opt == "--site" else (site, val)
    if not args:
        print(__doc__)
        return 1
    root = root or os.path.dirname(os.path.dirname(HERE))
    data_path = args[1] if len(args) > 1 else os.path.join(HERE, "dist", "data.json")
    try:
        online_html = open(args[0], encoding="utf-8").read()
        _, old = split_shell(online_html)
        new = json.load(open(data_path, encoding="utf-8"))
        extra = []
        if site is not None:
            new_html = open(os.path.join(os.path.dirname(os.path.abspath(data_path)), "index.html"), encoding="utf-8").read()
            _, emb = split_shell(new_html)
            if emb != new:
                extra.append("dist/index.html 的內嵌資料與 dist/data.json 不一致（先重跑 build_html.py）")
            extra += shell_diff(online_html, new_html)
            extra += models_diff(site, planned_models(root, new))
    except (OSError, ValueError, KeyError) as e:
        print(f"停止：{e}", file=sys.stderr)
        return 1
    a, b = normalize(old), normalize(new)
    srcs = accept_new_sources(a, b)
    d = ([] if a == b else diff_paths(a, b))
    if not d and not extra:
        n = sum(1 for k, p in (new.get("profiles") or {}).items()
                if (p.get("sections") or {}).get(EVENTS) != ((old.get("profiles") or {}).get(k, {}).get("sections") or {}).get(EVENTS))
        scope = "內嵌資料、index.html 外殼、模型頁" if site is not None else "內嵌資料（未加 --site，沒有比對外殼與模型頁）"
        print(f"範圍檢查通過（{scope}）：與站上只差「{EVENTS}」（{n} 家有變動）"
              f"、新增出處（{len(srcs)} 家）與小數末位差異，可依每週授權發布。")
        return 0
    print(f"範圍檢查未過：除「{EVENTS}」、新增出處與小數末位差異外，與站上不同。這是實質改版，需專案負責人點名「發布」：", file=sys.stderr)
    if d:
        print(f"  內嵌資料（列前 {len(d)} 處）：", file=sys.stderr)
        for x in d:
            print(f"    {x}", file=sys.stderr)
    if extra:
        print(f"  外殼與模型頁（{len(extra)} 處）：", file=sys.stderr)
        for x in extra:
            print(f"    {x}", file=sys.stderr)
    return 3


if __name__ == "__main__":
    sys.exit(main(sys.argv))
