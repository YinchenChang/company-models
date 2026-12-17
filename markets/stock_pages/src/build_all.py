"""重跑全部個股閱讀頁到 out4/，再依各頁讀的資料狀態改寫頁首版本說明並升版。
用法（在 company-models 根目錄）：python3 /home/user/stockpages/build_all.py"""
import json, os, re, subprocess, sys
SP = "/home/user/stockpages"
MAN = [l.split() for l in open("/tmp/x/manifest.txt", encoding="utf8") if l.strip()]
OLD = {n: f for n, o, f, h in json.load(open("/tmp/x/deliver.json"))}
OLD.update({"Tesla": "20261216_Tesla_個股閱讀頁_v1.1.html", "智譜": "20261216_智譜_個股閱讀頁_v1.0.html"})
SKIP = {"tencent", "dell"}                       # 沒有必修、內容未變
NOUP = {"wpg", "vis"}                    # 模型不讀上游產業量
NOTRE = {"amzn", "msft", "googl", "openai", "anthropic", "nebius", "spacex"}   # 模型還沒改讀 v0.4.0
STALE = {"avc", "emc", "guc", "tuc", "auras"}   # 模型檔名與內部版本文字未隨 12-16 重建更新
REB = "本頁讀的是重建後的模型（重建紀錄見 company-models commit 1589edf；模型檔名與內部版本文字沒有跟著更新）"
TXT = {
    "A": "12-16 改讀 Siliconomics v0.23 下修後重建的模型，下修依據 Wattonomics v0.4.0",
    "B": "12-16 檢查：這個模型還沒改讀 Wattonomics v0.4.0，頁上數字未反映下修",
    "C": "這個模型不讀上游的產業量，Wattonomics 下修不影響本頁",
    "coreweave": "圖 2 改讀 Wattonomics v0.4.0 快照；模型的量是自設假設，未隨下修改動",
    "tesla": "這檔的量不是資料中心 GW，不受 Wattonomics 下修影響",
    "zhipu": "資料中心層讀數只作對照、仍是舊快照，Wattonomics 下修未納入",
    "stale": "12-16 改讀 Siliconomics v0.23 下修後重建的模型（模型檔名與內部版本文字沒有跟著更新），下修依據 Wattonomics v0.4.0",
    "avc": "12-16 改讀 Siliconomics v0.23 下修後重建的模型（模型檔名與內部版本文字沒有跟著更新），下修依據 Wattonomics v0.4.0",
}
out = []
for key, name, typ in MAN:
    if key in SKIP:
        continue
    html, led = f"{SP}/out4/{key}.html", f"{SP}/out4/{key}_ledger.json"
    cmd = ["python3", f"{SP}/{key}.py", html, led] if typ == "own" else ["python3", f"{SP}/{typ}.py", key, html, led]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode:
        sys.exit(f"{key} 失敗：{r.stderr[-600:]}")
    t = open(html, encoding="utf8").read()
    cat = key if key in TXT else "stale" if key in STALE else "C" if key in NOUP else "B" if key in NOTRE else "A"
    m = re.search(r"_v1\.(\d)\.html$", OLD[name])
    ver = f"v1.{int(m.group(1)) + 1}"
    t2, n = re.subn(r"個股閱讀頁 v1\.\d（從底層資料重做）", f"個股閱讀頁 {ver}（從底層資料重做；{TXT[cat]}）", t)
    assert n >= 1, (key, n)
    if key in STALE:
        t2, n2 = re.subn(r"本頁讀的是重建後的模型(?!（重建紀錄)", REB, t2)
        assert n2 >= 1, (key, "REB", n2)
    assert "改讀 Wattonomics v0.4.0 下修後的資料" not in t2
    fn = f"20261217_{name}_個股閱讀頁_{ver}.html"
    open(f"{SP}/out4/{fn}", "w", encoding="utf8").write(t2)
    out.append((key, name, OLD[name], fn, cat))
    print(key, name, cat, fn, r.stdout.strip().splitlines()[-1])
json.dump(out, open("/tmp/x/deliver2.json", "w"), ensure_ascii=False, indent=0)
