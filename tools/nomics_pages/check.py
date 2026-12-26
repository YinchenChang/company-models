"""核對：從底層資料重新產生五張 Nomics 閱讀頁，逐位元組比對 repo 內的成品（site/）與數字登錄清單（ledger/）。
不一致＝底層資料或產生程式改了、成品沒跟著重產；處理方式見 README「資料改了之後」。
產生程式讀的 Siliconomics、Wattonomics 快照落後於現行版本時也算未通過。Tokenomics 在另一個 repo，由 data/SOURCE.md 記錄版本。
用法：python3 tools/nomics_pages/check.py"""
import filecmp, json, os, re, sys, tempfile
from pages import HERE, PAGES, ROOT, build

tmp = tempfile.mkdtemp()
build(os.path.join(tmp, "site"), os.path.join(tmp, "ledger"))
bad = []
for name, folder in PAGES:
    for a, b in ((os.path.join("site", folder, "index.html"),) * 2, (os.path.join("ledger", name + ".json"),) * 2):
        new, old = os.path.join(tmp, a), os.path.join(HERE, b)
        if not os.path.exists(old):
            bad.append(f"{b}：repo 內沒有這個檔")
        elif not filecmp.cmp(new, old, shallow=False):
            bad.append(f"{b}：重新產生的結果與 repo 內的成品不同")
    n = len(json.load(open(os.path.join(tmp, "ledger", name + ".json"), encoding="utf-8")))
    print(f"{name}：登錄數字 {n} 個")

# 「本頁最後更新」不得早於該頁所讀模型的日期（模型換版而沒改 lib.UPDATED 時擋下）
for name, _ in PAGES:
    led = json.load(open(os.path.join(tmp, "ledger", name + ".json"), encoding="utf-8"))
    up = [e["value"] for e in led if e["fig"] == "頁首" and e["label"] == "本頁最後更新"]
    mds = [e["value"].split("｜")[1] for e in led if e["fig"] == "頁首" and e["label"].endswith("模型版本與日期")]
    if len(up) != 1 or not mds:
        bad.append(f"{name}：頁首缺模型版本或本頁最後更新日期")
    elif up[0] < max(mds):
        bad.append(f"{name}：本頁最後更新 {up[0]} 早於所讀模型日期 {max(mds)}；改 lib.py 的 UPDATED")

# 公開檔字樣：頁面、登錄清單、產生程式與說明不寫人名（公開 repo、公開網站；決策者寫「專案負責人」）
BANNED = ("Andy",)
pub = [os.path.join(HERE, "site", folder, "index.html") for _, folder in PAGES] + [os.path.join(HERE, "ledger", name + ".json") for name, _ in PAGES]
pub += [os.path.join(HERE, f) for f in os.listdir(HERE) if f.endswith((".py", ".md", ".sh")) and f != "check.py"]
for p in pub:
    if os.path.exists(p):
        t = open(p, encoding="utf-8").read()
        for w in BANNED:
            if w in t:
                bad.append(f"{os.path.relpath(p, HERE)}：公開檔出現「{w}」")

# 頁面讀的快照必須是現行版（曾有兩頁落後模型兩版而只印提醒，所以改成擋下）
for layer in ("siliconomics", "wattonomics"):
    src = open(os.path.join(HERE, layer + ".py"), encoding="utf-8").read()
    current = os.path.basename(open(os.path.join(ROOT, layer, "data", "CURRENT_SNAPSHOT"), encoding="utf-8").read().split()[0])
    old = {m for m in re.findall(layer + r"_snapshot_v[0-9.]+\.json", src) if m != current}
    if old:
        bad.append(f"{layer} 閱讀頁讀的是 {'、'.join(sorted(old))}，現行快照是 {current}：改讀現行版並重看每句敘述")

if bad:
    print("未通過：")
    for b in bad:
        print("  " + b)
    print("處理：python3 tools/nomics_pages/build.py 重產，依 README 做獨立核對後一併提交。")
    sys.exit(1)
print(f"通過：{len(PAGES)} 頁與登錄清單都與 repo 內的成品逐位元組相同。")
