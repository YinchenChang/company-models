# 同業（與本公司）未來 12 個月共識每股盈餘 → 前瞻 P/E（2026-12-24）：data/peer_eps.csv 擁有盈餘；
# 錨點倍數＝錨點收盤 ÷ 盈餘（px_inputs.json 同值），之後由 tools/weekly_px/hook.py 換成最新收盤。
import csv, json, os
HERE = os.path.dirname(os.path.abspath(__file__))
def apply(wb):
    E = {r["symbol"]: r for r in csv.DictReader(open(os.path.join(HERE, "data", "peer_eps.csv"), encoding="utf-8"))}
    for it in json.load(open(os.path.join(HERE, "px_inputs.json"), encoding="utf-8"))["items"]:
        r = E.get(it.get("symbol"))
        if it["kind"] != "scale" or r is None:
            continue
        v = it["anchor_close"] / float(r["ntm_eps"])
        assert abs(v / it["anchor"] - 1) < 1e-12, (it, v)
        ws, c = wb[it["sheet"]], it["cell"]
        ws[c].value = v; ws[c].number_format = "0.0"
        ws[("E" if it["sheet"] == "Val" else "I") + c[1:]].value = f"最新收盤 ÷ 未來 12 個月共識每股盈餘 {float(r['ntm_eps']):,}（{r['source']}；{r['source_url'].replace('https://', '')}）；取代前版以舊報價日倍數連乘換算的做法"
