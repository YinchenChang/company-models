#!/usr/bin/env python3
"""每週自動發布的範圍關卡（專案負責人 2026-12-02 同意 AI供應鏈 來訊「每週換價與近期重點自動化」並附此條件）。

常設授權只涵蓋「價格與近期重點」。AI供應鏈 每週寫入 software_ai/map/profiles/ 的「## 近期重大事件」後，
以 publish_software_map.sh 發布時（環境變數 SOFTWARE_MAP_SCOPE=events），先比對「即將發布的 dist/data.json」
與「站上 gh-pages software_ai/index.html 內嵌資料」：
  去掉各公司檔案的「近期重大事件」一節後，其餘內容必須完全相同；
  meta.built（頁首日期）與 meta.extract_date（擷取日）不比。
有任何其他差異（新公司、版本號、目標價、評等、公司檔案其他節、版面資料……）＝實質改版，需專案負責人點名「發布」，本關卡擋下。

用法：
  python3 software_ai/map/check_publish_scope.py <站上 index.html> [<dist/data.json>]
結束碼：0＝只差近期重大事件，可發布；3＝有其他差異，不得以每週授權發布；1＝讀不到資料。
只用 Python 標準函式庫。
"""
import copy
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
EVENTS = "近期重大事件"
IGNORE_META = ("built", "extract_date")


def online_data(html_path):
    s = open(html_path, encoding="utf-8").read()
    key = "const D = "
    i = s.find(key)
    if i < 0:
        raise ValueError("站上 index.html 找不到內嵌資料（const D = ...）")
    obj, _ = json.JSONDecoder().raw_decode(s[i + len(key):])
    return obj


def normalize(d):
    d = copy.deepcopy(d)
    for k in IGNORE_META:
        d.get("meta", {}).pop(k, None)
    for p in (d.get("profiles") or {}).values():
        if isinstance(p, dict) and isinstance(p.get("sections"), dict):
            p["sections"].pop(EVENTS, None)
    return d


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
    elif a != b:
        out.append(path or "/")
    return out


def main(argv):
    if len(argv) < 2:
        print(__doc__)
        return 1
    try:
        old = online_data(argv[1])
        new = json.load(open(argv[2] if len(argv) > 2 else os.path.join(HERE, "dist", "data.json"), encoding="utf-8"))
    except (OSError, ValueError) as e:
        print(f"停止：{e}", file=sys.stderr)
        return 1
    a, b = normalize(old), normalize(new)
    if a == b:
        n = sum(1 for k, p in (new.get("profiles") or {}).items()
                if (p.get("sections") or {}).get(EVENTS) != ((old.get("profiles") or {}).get(k, {}).get("sections") or {}).get(EVENTS))
        print(f"範圍檢查通過：與站上只差「{EVENTS}」（{n} 家有變動），可依每週授權發布。")
        return 0
    d = diff_paths(a, b)
    print(f"範圍檢查未過：除「{EVENTS}」外與站上不同（列前 {len(d)} 處）。這是實質改版，需專案負責人點名「發布」：", file=sys.stderr)
    for x in d:
        print(f"  {x}", file=sys.stderr)
    return 3


if __name__ == "__main__":
    sys.exit(main(sys.argv))
